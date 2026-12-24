"""EQ attachment inventory and redacted evidence extraction.

Match explicit document IDs and surface page-traceable OCR/text candidates for
human review. Never emit raw document text, real monetary values, client names,
or local paths in reports, and never treat unconfirmed candidates as verified.
"""

from collections import defaultdict
from datetime import date
from decimal import Decimal, InvalidOperation
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata


# Sheet, reference column, header row, header label.
LAYOUT = {
    "EQ3": ("固定资产增加细节测试", "O", 4, "备注"),
    "EQ4": ("固定资产减少细节测试", "M", 4, "备注"),
    "EQ7-1": ("房屋建筑物权证查验记录", "Q", 4, "权证复印件索引"),
    "EQ7-2": ("车辆权证查验记录", "L", 5, "权证复印件索引"),
}
REF = re.compile(r"(EQ3|EQ4|EQ7-1|EQ7-2)-[1-9][0-9]{0,5}(?![A-Z0-9-])")
FORMATS = {".pdf", ".jpg", ".jpeg", ".png"}

_DOC_TYPE_PATTERNS = (
    ("登记证", re.compile(r"机动车登记证书|登记证书")),
    ("行驶证", re.compile(r"机动车行驶证|行驶证")),
    ("房产证", re.compile(r"不动产权证书|房屋所有权证|不动产权证|房产证")),
    ("发票", re.compile(r"增值税专用发票|增值税普通发票|电子发票|统一发票|发票")),
    ("凭证", re.compile(r"记账凭证|付款凭证|转账凭证|收款凭证")),
    ("合同", re.compile(r"购销合同|买卖合同|采购合同|销售合同|转让协议|处置协议|合同")),
)
_DATE_RE = re.compile(
    r"(?<!\d)((?:199|20[0-9])\d)(?:[-/.年])(0?[1-9]|1[0-2])(?:[-/.月])(0?[1-9]|[12]\d|3[01])日?(?!\d)"
)
_VOUCHER_RE = re.compile(
    r"(?<![登备])(记|银|现|转|收|付|凭)(?:(?:字)?[-#第]0*([1-9]\d{0,5})号?|字0*([1-9]\d{0,5})号?|0*([1-9]\d{0,5})号)(?!\d)"
)
_AMOUNT_LABELED_RE = re.compile(
    r"(?:金额|价税合计|合计|总计|原值|入账价值|不含税金额|税价合计|人民币|¥|￥)[：:]*([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?)"
)
_AMOUNT_DECIMAL_RE = re.compile(
    r"(?<![\d.])([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)\.\d{2})(?!\d)"
)
_PAGE_DECL_RE = re.compile(r"(?:第\s*\d+\s*/\s*(\d+)\s*页|共\s*(\d+)\s*页)")
_AMOUNT_HEADER_HINTS = ("金额", "原值", "入账", "价款", "净值", "成本", "价税合计")
_NON_AMOUNT_HEADER_HINTS = ("数量", "编号", "日期", "年限", "比例", "率", "序号", "备注", "索引", "名称")


def _normal(text):
    return unicodedata.normalize("NFKC", str(text)).strip().upper().replace("–", "-")


def _hash_value(field, canonical):
    return sha256(f"{field}:{canonical}".encode("utf-8")).hexdigest()[:12]


def _normalize_ocr_text(text):
    if not text:
        return ""
    norm = unicodedata.normalize("NFKC", str(text))
    # Collapse spaces commonly inserted between CJK chars/digits by WinRT OCR.
    compact = re.sub(r"\s+", "", norm)
    # Normalize common OCR dash confusions between digits or after voucher prefixes.
    compact = re.sub(r"(?<=\d)[一—–－](?=\d)", "-", compact)
    compact = re.sub(r"(?<=[记银现转收付凭])[一—–－](?=\d)", "-", compact)
    compact = compact.replace("，", ",").replace("．", ".").replace("。", ".")
    return compact


def _parse_cents(raw):
    text = str(raw).strip().replace(",", "").replace("¥", "").replace("￥", "")
    if not text:
        return None
    try:
        dec = Decimal(text)
    except InvalidOperation:
        return None
    if not dec.is_finite():
        return None
    scaled = dec * 100
    if scaled != scaled.to_integral_value():
        return None
    val = int(scaled)
    if abs(val) >= 10**14:
        return None
    return val


def _normalize_voucher(text):
    compact = _normalize_ocr_text(text)
    m = _VOUCHER_RE.search(compact)
    if not m:
        return None
    num = m.group(2) or m.group(3) or m.group(4)
    return f"{m.group(1)}-{int(num)}"


def extract_fields_from_text(text):
    """Extract normalized candidate fields from one page's text.

    Returns canonical values in memory only; callers MUST hash/redact them
    before emitting any report.
    """
    compact = _normalize_ocr_text(text)
    found = {
        "dates": [],
        "vouchers": [],
        "amounts": [],
        "docTypes": [],
        "declaredTotalPages": None,
        "charCount": len(compact),
    }
    if not compact:
        return found

    seen_dates = set()
    for m in _DATE_RE.finditer(compact):
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            iso = date(y, mo, d).isoformat()
        except ValueError:
            continue
        if iso not in seen_dates:
            seen_dates.add(iso)
            found["dates"].append((iso, "high"))

    seen_vouchers = set()
    for m in _VOUCHER_RE.finditer(compact):
        num = m.group(2) or m.group(3) or m.group(4)
        canonical = f"{m.group(1)}-{int(num)}"
        if canonical not in seen_vouchers:
            seen_vouchers.add(canonical)
            found["vouchers"].append((canonical, "high"))

    seen_amounts = {}
    for m in _AMOUNT_LABELED_RE.finditer(compact):
        val = _parse_cents(m.group(1))
        if val is not None and val != 0:
            seen_amounts[val] = "high"
    for m in _AMOUNT_DECIMAL_RE.finditer(compact):
        val = _parse_cents(m.group(1))
        if val is not None and val != 0 and val not in seen_amounts:
            seen_amounts[val] = "medium"
    for val, conf in seen_amounts.items():
        found["amounts"].append((val, conf))

    for category, pattern in _DOC_TYPE_PATTERNS:
        if pattern.search(compact):
            found["docTypes"].append((category, "high"))

    decl_max = 0
    for m in _PAGE_DECL_RE.finditer(compact):
        raw_n = m.group(1) or m.group(2)
        if raw_n:
            n = int(raw_n)
            if 1 <= n <= 500 and n > decl_max:
                decl_max = n
    if decl_max:
        found["declaredTotalPages"] = decl_max
    return found


def _files(source):
    if source.is_dir():
        for p in sorted(source.rglob("*")):
            if p.suffix.lower() in FORMATS and p.is_file():
                if p.is_symlink() or not p.resolve().is_relative_to(source.resolve()):
                    raise ValueError("unexpected link")
                yield p, p.read_bytes
        return
    if source.suffix.lower() != ".rar" or not source.is_file():
        raise ValueError("expected directory or RAR")
    exe = shutil.which("7z") or "C:/Program Files/7-Zip/7z.exe"

    def run(*args):
        return subprocess.run([exe, *args], stdin=subprocess.DEVNULL, capture_output=True,
                              timeout=60, check=True).stdout

    listing = run("l", "-ba", "-slt", "-p-", "-sccUTF-8", "--", str(source)).decode("utf8")
    names = set()
    for line in listing.splitlines():
        if not line.startswith("Path = "):
            continue
        name = line[7:]
        p = Path(name.replace("\\", "/"))
        if p.suffix.lower() in FORMATS:
            if name in names:
                raise ValueError("duplicate archive path")
            names.add(name)
            # Read just this member to stdout. No paths from the archive are written.
            yield p, lambda n=name: run("e", "-p-", "-so", "-bsp0", "-spd", "--", str(source), n)


def _valid_signature(suffix, data):
    if suffix == ".pdf":
        return data.startswith(b"%PDF-") and b"%%EOF" in data[-1024:]
    if suffix == ".png":
        return data.startswith(b"\x89PNG\r\n\x1a\n") and data.endswith(b"IEND\xaeB\x60\x82")
    return data.startswith(b"\xff\xd8\xff") and b"\xff\xd9" in data[3:]


def _winrt_process_pages(suffix, data, *, action="render-hashes"):
    """Offline Windows WinRT PDF renderer / OCR fallback (zero external install)."""
    if os.name != "nt":
        return None
    ps_script = Path(__file__).with_name("eq_ocr.ps1")
    ps_exe = shutil.which("powershell") or shutil.which("pwsh")
    if not ps_script.is_file() or not ps_exe:
        return None
    if suffix == ".pdf" and not data.startswith(b"%PDF-"):
        return None
    tmp_path = None
    try:
        with tempfile.NamedTemporaryFile(prefix="eq-ocr-", suffix=suffix, delete=False) as fh:
            fh.write(data)
            tmp_path = Path(fh.name)
        proc = subprocess.run(
            [
                ps_exe, "-NoProfile", "-ExecutionPolicy", "Bypass",
                "-File", str(ps_script),
                "-Action", action,
                "-InputPath", str(tmp_path),
            ],
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=90,
            check=True,
        )
        parsed = json.loads(proc.stdout.strip())
        if isinstance(parsed, dict) and parsed.get("ok") is True:
            return parsed
        return None
    except (OSError, ValueError, subprocess.SubprocessError):
        return None
    finally:
        if tmp_path is not None:
            try:
                tmp_path.unlink()
            except OSError:
                pass


def _photo_pages(data):
    """Compare rendered thumbnails, not PDF objects or raw camera metadata."""
    exe = shutil.which("pdftoppm")
    if exe:
        try:
            output = subprocess.run([exe, "-scale-to", "512", "-gray", "-"], input=data,
                                    capture_output=True, check=True, timeout=60).stdout
        except (OSError, subprocess.SubprocessError):
            return {"checked": False, "reason": "render_failed"}
        images = defaultdict(list)
        header = re.compile(rb"P5\s+(\d+)\s+(\d+)\s+255\r?\n")
        pos = pages = 0
        while pos < len(output):
            match = header.match(output, pos)
            if not match:
                return {"checked": False, "reason": "invalid_render"}
            end = match.end() + int(match[1]) * int(match[2])
            if end <= match.end() or end > len(output):
                return {"checked": False, "reason": "invalid_render"}
            pages += 1
            images[sha256(output[pos:end]).digest()].append(pages)
            pos = end
        return {"checked": bool(pages), "pages": pages, "distinctRenders": len(images),
                "repeatedPages": [v for v in images.values() if len(v) > 1]}

    # Fallback to offline WinRT renderer on Windows when pdftoppm is absent.
    winrt = _winrt_process_pages(".pdf", data, action="render-hashes")
    if winrt is None:
        return {"checked": False, "reason": "pdftoppm_missing"}
    images = defaultdict(list)
    pages_list = winrt.get("pages") or []
    valid_pages = 0
    for item in pages_list:
        h = item.get("renderHash")
        pno = item.get("page")
        if h and isinstance(pno, int):
            valid_pages += 1
            images[h].append(pno)
    return {
        "checked": bool(valid_pages),
        "pages": int(winrt.get("totalPages") or valid_pages),
        "distinctRenders": len(images),
        "repeatedPages": [v for v in images.values() if len(v) > 1],
    }


def _winrt_process_batch(items, *, action="ocr"):
    """Batch-process multiple files in one PowerShell/WinRT session to avoid per-file cold starts."""
    if os.name != "nt" or not items:
        return None
    ps_script = Path(__file__).with_name("eq_ocr.ps1")
    ps_exe = shutil.which("powershell") or shutil.which("pwsh")
    if not ps_script.is_file() or not ps_exe:
        return None
    with tempfile.TemporaryDirectory(prefix="eq-ocr-batch-") as tmp:
        root = Path(tmp)
        manifest = []
        for idx, rec in enumerate(items):
            suffix = rec["suffix"]
            data = rec["data"]
            if suffix == ".pdf" and not data.startswith(b"%PDF-"):
                continue
            fpath = root / f"item_{idx:03d}{suffix}"
            fpath.write_bytes(data)
            manifest.append({"fileId": rec["fileId"], "path": str(fpath)})
        if not manifest:
            return {}
        mpath = root / "manifest.json"
        mpath.write_text(json.dumps(manifest, ensure_ascii=False), encoding="utf-8")
        try:
            proc = subprocess.run(
                [
                    ps_exe, "-NoProfile", "-ExecutionPolicy", "Bypass",
                    "-File", str(ps_script),
                    "-Action", action,
                    "-BatchManifestPath", str(mpath),
                ],
                stdin=subprocess.DEVNULL,
                capture_output=True,
                text=True,
                encoding="utf-8",
                timeout=max(120, 30 * len(manifest)),
                check=True,
            )
            parsed = json.loads(proc.stdout.strip())
            if isinstance(parsed, dict) and parsed.get("ok") is True and isinstance(parsed.get("results"), dict):
                return parsed["results"]
            return None
        except (OSError, ValueError, subprocess.SubprocessError):
            return None


def _default_page_extractor(suffix, data, file_id, ref, role):
    """Return page records: [{'page': int, 'text': str, 'renderHash': str, ...}]."""
    winrt = _winrt_process_pages(suffix, data, action="ocr")
    if winrt is None:
        return {
            "ok": False,
            "reason": "ocr_unavailable",
            "totalPages": 1 if suffix != ".pdf" else None,
            "pages": [],
        }
    return {
        "ok": True,
        "engine": winrt.get("engine", "winrt"),
        "totalPages": winrt.get("totalPages"),
        "truncated": bool(winrt.get("truncated")),
        "pages": winrt.get("pages") or [],
    }


def _analyze_extracted_files(records, groups, items, failures, photo_checks, page_extractor):
    """Build redacted page-traceable candidates and 4 review buckets.

    Also returns an internal in-memory lookup (never serialized into reports)
    for sheet cross-checks in check_scans().
    """
    extractor = page_extractor or _default_page_extractor
    batch_cache = None
    if page_extractor is None:
        valid_recs = [r for r in records if r["validSignature"]]
        if len(valid_recs) > 1:
            batch_cache = _winrt_process_batch(valid_recs, action="ocr")
    candidates = []
    review = {
        "conflicts": [],
        "duplicates": [],
        "missingPages": [],
        "lowConfidence": [],
    }
    # Memory-only canonical values keyed by ref (never returned to JSON).
    memory_by_ref = defaultdict(lambda: {
        "amounts": set(),
        "vouchers": set(),
        "dates": set(),
        "docTypes": set(),
        "fileIds": [],
        "pages": [],
    })
    render_hash_index = defaultdict(list)  # renderHash -> [(fileId, ref, page)]
    vouchers_by_ref = defaultdict(lambda: defaultdict(list))  # ref -> voucher -> [(fileId, page)]
    doctypes_by_ref_role = defaultdict(lambda: defaultdict(list))  # (ref, role) -> docType -> [(fileId, page)]

    for rec in records:
        file_id = rec["fileId"]
        ref = rec["ref"]
        role = rec["role"]
        suffix = rec["suffix"]
        data = rec["data"]
        prefix = ref.rsplit("-", 1)[0]
        mem = memory_by_ref[ref]
        if file_id not in mem["fileIds"]:
            mem["fileIds"].append(file_id)

        if not rec["validSignature"]:
            review["lowConfidence"].append({
                "type": "eq_evidence_low_confidence",
                "ref": ref,
                "fileId": file_id,
                "page": 1,
                "field": "document",
                "reason": "invalid_file_signature",
                "confirmed": False,
            })
            continue

        if batch_cache is not None and file_id in batch_cache:
            extracted = batch_cache[file_id] or {}
        else:
            extracted = extractor(suffix, data, file_id, ref, role) or {}
        pages = extracted.get("pages") or []
        total_pages = extracted.get("totalPages")
        if ref in items:
            items[ref].setdefault("fileIds", []).append(file_id)
            items[ref]["pages"] = items[ref].get("pages", 0) + (
                int(total_pages) if isinstance(total_pages, int) else len(pages)
            )

        if not extracted.get("ok"):
            review["lowConfidence"].append({
                "type": "eq_evidence_low_confidence",
                "ref": ref,
                "fileId": file_id,
                "page": 1,
                "field": "document",
                "reason": str(extracted.get("reason") or "extract_failed"),
                "confirmed": False,
            })
            continue

        if (isinstance(total_pages, int) and total_pages <= 0) or not pages:
            issue = {
                "type": "eq_evidence_missing_pages",
                "ref": ref,
                "fileId": file_id,
                "expectedPages": total_pages,
                "actualPages": len(pages),
                "reason": "zero_rendered_pages",
            }
            review["missingPages"].append(issue)
            failures.append(issue)
            continue

        actual_ok_pages = 0
        declared_max_pages = 0
        page_hashes_local = defaultdict(list)
        ref_found_fields = set()

        for p_item in pages:
            pno = int(p_item.get("page") or 0)
            if pno <= 0:
                continue
            if p_item.get("error"):
                issue = {
                    "type": "eq_evidence_missing_pages",
                    "ref": ref,
                    "fileId": file_id,
                    "page": pno,
                    "reason": "page_render_error",
                }
                review["missingPages"].append(issue)
                failures.append(issue)
                continue
            actual_ok_pages += 1
            mem["pages"].append((file_id, pno))

            rhash = p_item.get("renderHash")
            if rhash:
                page_hashes_local[rhash].append(pno)
                render_hash_index[rhash].append((file_id, ref, pno))

            if p_item.get("ocrOk") is False:
                review["lowConfidence"].append({
                    "type": "eq_evidence_low_confidence",
                    "ref": ref,
                    "fileId": file_id,
                    "page": pno,
                    "field": "document",
                    "reason": str(p_item.get("reason") or "ocr_failed"),
                    "confirmed": False,
                })
                continue

            fields = extract_fields_from_text(p_item.get("text") or "")
            if fields["charCount"] < 4:
                review["lowConfidence"].append({
                    "type": "eq_evidence_low_confidence",
                    "ref": ref,
                    "fileId": file_id,
                    "page": pno,
                    "field": "document",
                    "reason": "blank_or_unreadable_page",
                    "confirmed": False,
                })
                continue

            if fields["declaredTotalPages"] and fields["declaredTotalPages"] > declared_max_pages:
                declared_max_pages = fields["declaredTotalPages"]

            for iso, conf in fields["dates"]:
                ref_found_fields.add("date")
                mem["dates"].add(iso)
                candidates.append({
                    "ref": ref, "fileId": file_id, "page": pno,
                    "field": "date", "confidence": conf, "confirmed": False,
                    "valueHash": _hash_value("date", iso),
                })
            for vno, conf in fields["vouchers"]:
                ref_found_fields.add("voucher_no")
                mem["vouchers"].add(vno)
                vouchers_by_ref[ref][vno].append((file_id, pno))
                candidates.append({
                    "ref": ref, "fileId": file_id, "page": pno,
                    "field": "voucher_no", "confidence": conf, "confirmed": False,
                    "valueHash": _hash_value("voucher_no", vno),
                })
            for amt_cents, conf in fields["amounts"]:
                ref_found_fields.add("amount")
                mem["amounts"].add(amt_cents)
                candidates.append({
                    "ref": ref, "fileId": file_id, "page": pno,
                    "field": "amount", "confidence": conf, "confirmed": False,
                    "valueHash": _hash_value("amount", str(amt_cents)),
                })
            for category, conf in fields["docTypes"]:
                ref_found_fields.add("doc_type")
                mem["docTypes"].add(category)
                doctypes_by_ref_role[(ref, role)][category].append((file_id, pno))
                candidates.append({
                    "ref": ref, "fileId": file_id, "page": pno,
                    "field": "doc_type", "category": category,
                    "confidence": conf, "confirmed": False,
                    "valueHash": _hash_value("doc_type", category),
                })

        # Missing pages: truncated / declared page count exceeds actual pages.
        if isinstance(total_pages, int) and not extracted.get("truncated") and actual_ok_pages < total_pages:
            issue = {
                "type": "eq_evidence_missing_pages",
                "ref": ref,
                "fileId": file_id,
                "expectedPages": total_pages,
                "actualPages": actual_ok_pages,
                "reason": "rendered_fewer_than_total",
            }
            review["missingPages"].append(issue)
            failures.append(issue)
        if declared_max_pages and actual_ok_pages < declared_max_pages:
            issue = {
                "type": "eq_evidence_missing_pages",
                "ref": ref,
                "fileId": file_id,
                "expectedPages": declared_max_pages,
                "actualPages": actual_ok_pages,
                "reason": "declared_page_count_exceeds_actual",
            }
            review["missingPages"].append(issue)
            failures.append(issue)

        # In-file repeated pages on indexed attachments.
        local_dups = [sorted(pnos) for pnos in page_hashes_local.values() if len(pnos) > 1]
        if local_dups:
            dup_issue = {
                "type": "eq_evidence_repeated_pages",
                "ref": ref,
                "fileId": file_id,
                "repeatedPages": local_dups,
                "message": "同一附件内存在重复页面，请核实证据完整性。",
            }
            review["duplicates"].append(dup_issue)
            failures.append(dup_issue)

        # Wrong doc type checks (错证).
        found_cats = set(doctypes_by_ref_role[(ref, role)].keys())
        if prefix == "EQ7-2" and role in ("登记证", "行驶证"):
            other = "行驶证" if role == "登记证" else "登记证"
            if other in found_cats and role not in found_cats:
                issue = {
                    "type": "eq_evidence_wrong_doc_type",
                    "ref": ref,
                    "fileId": file_id,
                    "expectedDocType": role,
                    "detectedDocTypes": sorted(found_cats),
                    "message": "车辆权证附件正文证件类型与文件名标注不符。",
                }
                review["conflicts"].append(issue)
                failures.append(issue)
            elif found_cats and role not in found_cats:
                issue = {
                    "type": "eq_evidence_wrong_doc_type",
                    "ref": ref,
                    "fileId": file_id,
                    "expectedDocType": role,
                    "detectedDocTypes": sorted(found_cats),
                    "message": "车辆权证附件未识别到对应权证类型。",
                }
                review["conflicts"].append(issue)
                failures.append(issue)
        elif prefix == "EQ7-1" and found_cats and "房产证" not in found_cats:
            if found_cats & {"登记证", "行驶证"}:
                issue = {
                    "type": "eq_evidence_wrong_doc_type",
                    "ref": ref,
                    "fileId": file_id,
                    "expectedDocType": "房产证",
                    "detectedDocTypes": sorted(found_cats),
                    "message": "房屋权证附件疑似混入车辆证件，请核对原件。",
                }
                review["conflicts"].append(issue)
                failures.append(issue)

        # Missing expected key fields -> lowConfidence (not auto-filled).
        expected_fields = ("date", "voucher_no", "amount") if prefix in ("EQ3", "EQ4") else ("doc_type",)
        for field_name in expected_fields:
            if field_name not in ref_found_fields:
                review["lowConfidence"].append({
                    "type": "eq_evidence_low_confidence",
                    "ref": ref,
                    "fileId": file_id,
                    "page": 1,
                    "field": field_name,
                    "reason": "field_not_detected",
                    "confirmed": False,
                })

    # Cross-file repeated rendered pages across indexed attachments.
    for hits in render_hash_index.values():
        distinct_files = sorted({fid for fid, _, _ in hits})
        if len(distinct_files) > 1:
            refs_hit = sorted({r for _, r, _ in hits})
            dup_issue = {
                "type": "eq_evidence_repeated_pages",
                "refs": refs_hit,
                "fileIds": distinct_files,
                "pages": [{"fileId": fid, "ref": r, "page": pno} for fid, r, pno in hits],
                "message": "不同附件间存在重复渲染页，请核实是否共用同一扫描页。",
            }
            review["duplicates"].append(dup_issue)
            failures.append(dup_issue)

    # Mirror existing whole-file identical failures and missing dual-cert roles into review buckets.
    for f in list(failures):
        ftype = f.get("type")
        if ftype == "eq_scan_identical":
            review["duplicates"].append(dict(f))
        elif ftype == "eq_scan_file_count":
            expected_roles = set(f.get("expected") or [])
            found_roles = set(f.get("found") or [])
            missing_roles = sorted(expected_roles - found_roles)
            entry = dict(f)
            if missing_roles:
                entry["missingRoles"] = missing_roles
            review["missingPages"].append(entry)

    # Mirror inventory photoChecks repeated pages into duplicates bucket.
    for photo in photo_checks:
        if photo.get("checked") and photo.get("repeatedPages"):
            review["duplicates"].append({
                "type": "eq_photo_repeated_pages",
                "fileId": photo.get("fileId"),
                "fileNumber": photo.get("fileNumber"),
                "repeatedPages": photo["repeatedPages"],
                "message": "盘点照片存在重复画面，请核实独立证据数量。",
            })

    # Intra-ref multiple conflicting voucher numbers (in EQ3/EQ4).
    for ref, vmap in sorted(vouchers_by_ref.items()):
        if len(vmap) > 1:
            pages_involved = sorted({(fid, pno) for locs in vmap.values() for fid, pno in locs})
            conflict = {
                "type": "eq_evidence_field_conflict",
                "ref": ref,
                "field": "voucher_no",
                "distinctCount": len(vmap),
                "locations": [{"fileId": fid, "page": pno} for fid, pno in pages_involved],
                "message": "同一附件索引识别到多个不同凭证号，请人工复核。",
            }
            review["conflicts"].append(conflict)
            failures.append(conflict)

    return candidates, review, memory_by_ref


def _inventory_internal(source, *, photos=False, extract=False, page_extractor=None):
    groups, hashes = defaultdict(list), defaultdict(list)
    failures = []
    count = unindexed = 0
    photo_checks = []
    indexed_records = []
    for path, read in _files(Path(source).expanduser()):
        count += 1
        file_id = f"F{count:03d}"
        stem = _normal(path.stem)
        match = REF.match(stem)
        if not match or REF.search(stem, match.end()):
            unindexed += 1
            if photos and "盘点照片" in stem and path.suffix.lower() == ".pdf":
                photo_checks.append({"fileNumber": count, "fileId": file_id, **_photo_pages(read())})
            if re.match(r"EQ\s*\d", stem):
                failures.append({"type": "eq_scan_ambiguous_id", "fileNumber": count, "fileId": file_id})
            continue
        ref, prefix = match[0], match[1]
        roles = [kind for kind in ("登记证", "行驶证") if kind in stem]
        role = (roles[0] if len(roles) == 1 else "?") if prefix == "EQ7-2" else "附件"
        groups[ref].append(role)
        data = read()
        valid_sig = _valid_signature(path.suffix.lower(), data)
        if not valid_sig:
            failures.append({"type": "eq_scan_format", "ref": ref, "fileId": file_id})
        hashes[sha256(data).digest()].append(ref)
        if extract:
            indexed_records.append({
                "fileId": file_id,
                "ref": ref,
                "role": role,
                "suffix": path.suffix.lower(),
                "data": data,
                "validSignature": valid_sig,
            })

    items = {}
    for ref, roles in sorted(groups.items()):
        prefix = ref.rsplit("-", 1)[0]
        sheet, col, row, header = LAYOUT[prefix]
        items[ref] = {"sheet": sheet, "column": col, "headerRow": row, "header": header}
        wanted = ["登记证", "行驶证"] if prefix == "EQ7-2" else ["附件"]
        if sorted(roles) != wanted:
            failures.append({"type": "eq_scan_file_count", "ref": ref, "expected": wanted,
                             "found": sorted(roles)})
    for refs in hashes.values():
        if len(refs) > 1:
            failures.append({"type": "eq_scan_identical", "refs": sorted(refs),
                             "message": "附件内容相同，请核实是否共用同一证据。"})
    if not items:
        failures.append({"type": "eq_scan_no_index"})

    payload = {
        "files": count,
        "unindexed": unindexed,
        "items": items,
        "failures": failures,
        "photoChecks": photo_checks,
    }
    memory_by_ref = {}
    if extract:
        candidates, review, memory_by_ref = _analyze_extracted_files(
            indexed_records, groups, items, failures, photo_checks, page_extractor
        )
        payload["evidenceCandidates"] = candidates
        payload["evidenceReview"] = review
    return payload, memory_by_ref


def inventory(source, *, photos=False, extract=False, page_extractor=None):
    payload, _ = _inventory_internal(
        source, photos=photos, extract=extract, page_extractor=page_extractor
    )
    return payload


def _find_amount_columns(rows, header_row):
    """Find candidate amount column indices on EQ3/EQ4 detail sheets."""
    cols = []
    for r_idx in (header_row - 1, header_row):
        if 0 <= r_idx < len(rows):
            for c_idx, val in enumerate(rows[r_idx]):
                text = str(val or "").strip()
                if not text:
                    continue
                if any(bad in text for bad in _NON_AMOUNT_HEADER_HINTS):
                    continue
                if any(hint in text for hint in _AMOUNT_HEADER_HINTS):
                    if c_idx not in cols:
                        cols.append(c_idx)
    return cols


def check_scans(source, grids, failures, warnings, *, extract=False, page_extractor=None):
    try:
        result, memory_by_ref = _inventory_internal(
            source, photos=True, extract=extract, page_extractor=page_extractor
        )
    except (OSError, ValueError, subprocess.SubprocessError):
        failures.append({"type": "eq_scan_read", "message": "无法读取附件目录或 RAR，请核对文件及 7-Zip。"})
        return {"checked": True, "passed": False}
    issues = result["failures"]
    review = result.get("evidenceReview")
    seen = set()
    for prefix, (sheet, col, header_row, header) in LAYOUT.items():
        if sheet not in grids:
            continue
        rows = grids[sheet]
        j = ord(col) - ord("A")
        if len(rows) < header_row or len(rows[header_row - 1]) <= j or rows[header_row - 1][j] != header:
            issues.append({"type": "eq_scan_layout", "sheet": sheet})
            continue
        amount_cols = _find_amount_columns(rows, header_row) if (extract and prefix in ("EQ3", "EQ4")) else []
        for i, row in enumerate(rows[5:], 6):
            value = _normal(row[j]) if len(row) > j else ""
            if not re.search(r"EQ\s*\d", value):
                continue
            location = {"sheet": sheet, "cell": f"{col}{i}"}
            match = REF.fullmatch(value)
            if not match or match[1] != prefix:
                issues.append({"type": "eq_scan_wrong_index", **location})
                continue
            identifier = row[1 if col in ("O", "M") else 0]
            if not str(identifier or "").strip() or _normal(identifier) in ("合计", "小计"):
                issues.append({"type": "eq_scan_missing_row", **location})
            if value in seen:
                issues.append({"type": "eq_scan_repeated_index", "ref": value, **location})
            if value not in result["items"]:
                issues.append({"type": "eq_scan_missing", "ref": value, **location})
            seen.add(value)

            # Redacted cross-check between sheet row and extracted evidence (memory-only values).
            if extract and value in memory_by_ref and prefix in ("EQ3", "EQ4"):
                mem = memory_by_ref[value]
                # 1) Voucher cross-check
                row_voucher = _normalize_voucher(identifier)
                if row_voucher and mem["vouchers"] and row_voucher not in mem["vouchers"]:
                    conflict = {
                        "type": "eq_evidence_voucher_mismatch",
                        "ref": value,
                        "sheet": sheet,
                        "cell": f"B{i}",
                        "fileIds": list(mem["fileIds"]),
                        "locations": [{"fileId": fid, "page": pno} for fid, pno in mem["pages"]],
                        "message": "底稿凭证编号与附件识别到的凭证号不符，请人工核对原件。",
                    }
                    issues.append(conflict)
                    if review is not None:
                        review["conflicts"].append(conflict)
                # 2) Amount cross-check (错额)
                if amount_cols and mem["amounts"]:
                    row_amounts = []
                    for c_idx in amount_cols:
                        if c_idx < len(row) and row[c_idx] not in (None, ""):
                            cents_val = _parse_cents(row[c_idx])
                            if cents_val is not None and cents_val != 0:
                                row_amounts.append((c_idx, abs(cents_val)))
                    if row_amounts:
                        extracted_abs = {abs(a) for a in mem["amounts"]}
                        if not any(amt in extracted_abs for _, amt in row_amounts):
                            first_col_letter = chr(ord("A") + row_amounts[0][0]) if row_amounts[0][0] < 26 else "?"
                            conflict = {
                                "type": "eq_evidence_amount_mismatch",
                                "ref": value,
                                "sheet": sheet,
                                "cell": f"{first_col_letter}{i}",
                                "fileIds": list(mem["fileIds"]),
                                "locations": [{"fileId": fid, "page": pno} for fid, pno in mem["pages"]],
                                "message": "底稿金额与附件识别到的候选金额不符，请人工核对原件。",
                            }
                            issues.append(conflict)
                            if review is not None:
                                review["conflicts"].append(conflict)

    for ref in sorted(result["items"].keys() - seen):
        issues.append({"type": "eq_scan_unreferenced", "ref": ref})
    for photo in result["photoChecks"]:
        if not photo["checked"]:
            warnings.append({"type": "eq_photo_unchecked", **photo})
        elif photo["repeatedPages"]:
            warnings.append({"type": "eq_photo_repeated_pages", **photo,
                             "message": "盘点照片有重复画面，请核实独立证据数量。"})
    if review is not None and review["lowConfidence"]:
        warnings.append({
            "type": "eq_evidence_low_confidence_present",
            "count": len(review["lowConfidence"]),
            "message": "存在低置信度或未检出关键字段的附件页面，未确认值不自动写入，请人工复核。",
        })
    failures.extend(issues)
    summary = {
        "checked": True,
        "passed": not issues,
        "files": result["files"],
        "unindexed": result["unindexed"],
        "indexes": len(result["items"]),
        "photoChecks": result["photoChecks"],
        "matched": len(seen & result["items"].keys()),
        "contentsVerified": False,
    }
    if extract:
        summary["evidenceCandidates"] = result.get("evidenceCandidates", [])
        summary["evidenceReview"] = review
    return summary


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="EQ attachment inventory (redacted).")
    parser.add_argument("source", help="Directory or RAR archive containing EQ scans.")
    parser.add_argument("--photos", action="store_true", help="Check inventory photo PDFs for repeated pages.")
    parser.add_argument("--extract", action="store_true", help="Extract redacted page-traceable evidence candidates.")
    cli_args = parser.parse_args()
    try:
        print(json.dumps(
            inventory(cli_args.source, photos=cli_args.photos, extract=cli_args.extract),
            ensure_ascii=False,
        ))
    except Exception as exc:
        print(json.dumps({
            "ok": False,
            "errorType": type(exc).__name__,
            "message": "无法读取或解析扫描件目录/RAR，请核对文件及依赖。",
        }, ensure_ascii=False))
        sys.exit(2)
