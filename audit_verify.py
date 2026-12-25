#!/usr/bin/env python3
"""
高速底稿自动验收门禁脚本（audit_verify.py）
使用流式读取 + 纯内存网格扫描 + 模板 SHA-256 指纹缓存复用 + verify-batch 并行验收，
覆盖底稿交付前门禁：公式保真、VBA 保留、错误值扫描、SUM 截断防线、
占位符/旧年份/空行未来日期扫描、Decimal 分级勾平核对、可选 --recalc。
"""

from __future__ import annotations

import datetime
import hashlib
import json
import math
import os
import re
import sys
import threading
import time
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from io import BytesIO
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

_orjson = None
_orjson_loaded = False


def _get_orjson() -> Any:
    global _orjson, _orjson_loaded
    if not _orjson_loaded:
        _orjson_loaded = True
        try:
            import orjson as _mod  # type: ignore

            _orjson = _mod
        except Exception:
            _orjson = None
    return _orjson

_xlsx_fast = None
_xlsx_fast_loaded = False
_xlsx_fast_lock = threading.Lock()


def _get_xlsx_fast() -> Any:
    global _xlsx_fast, _xlsx_fast_loaded
    if not _xlsx_fast_loaded:
        with _xlsx_fast_lock:
            if not _xlsx_fast_loaded:
                try:
                    import xlsx_fast as _mod  # type: ignore

                    _xlsx_fast = _mod
                except Exception:
                    _xlsx_fast = None
                finally:
                    _xlsx_fast_loaded = True
    return _xlsx_fast


_COL_LETTERS = {chr(65 + i): i + 1 for i in range(26)}


def column_index_from_string(col: str) -> int:
    error_msg = f"'{col}' is not a valid column name. Column names are from A to ZZZ"
    if not isinstance(col, str) or len(col) > 3:
        raise ValueError(error_msg)
    idx = 0
    power = 1
    for letter in reversed(col.upper()):
        pos = _COL_LETTERS.get(letter)
        if pos is None:
            raise ValueError(error_msg)
        idx += pos * power
        power *= 26
    if not 0 < idx < 18279:
        raise ValueError(error_msg)
    return idx


def get_column_letter(col_idx: int) -> str:
    if not 1 <= col_idx <= 18278:
        raise ValueError(f"Invalid column index {col_idx}")
    result = []
    while col_idx:
        col_idx, remainder = divmod(col_idx, 26)
        if not remainder:
            col_idx -= 1
            remainder = 26
        result.append(chr(64 + remainder))
    return "".join(reversed(result))


if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

ERROR_TOKENS = {"#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"}

PLACEHOLDER_PATTERNS = [
    ("XXXX", re.compile(r"(?<![A-Za-z0-9])X{4,}(?![A-Za-z0-9])", re.IGNORECASE)),
    ("20XX/XX日期", re.compile(r"(?:20XX|XX年|XX月|XX日)", re.IGNORECASE)),
    ("撰写要求", re.compile(r"撰写要求")),
    ("示例占位", re.compile(r"示例|样例")),
    ("填写占位", re.compile(r"请填写|填写说明|填写具体|待补充|组合\d+\s*[（(]填写")),
    ("例示行", re.compile(r"(?:^|[（(【\s])例[:：]")),
]
# 单次预筛：任一占位符模式命中时才逐个回查标签，避免每个文本格跑 6 次正则
PLACEHOLDER_PREFILTER_RE = re.compile(
    r"(?<![A-Za-z0-9])[Xx]{4,}(?![A-Za-z0-9])|20[Xx]{2}|[Xx]{2}年|[Xx]{2}月|[Xx]{2}日|撰写要求|示例|样例|请填写|填写说明|填写具体|待补充|组合\d+\s*[（(]填写|(?:^|[（(【\s])例[:：]"
)

TOTAL_LABEL_RE = re.compile(r"(?:合计|小计|总计|共计|累计)")
HEADER_WORD_RE = re.compile(r"^(?:序号|编号|项目名称|客户名称|供应商名称|单位名称|名称|日期|金额|余额|期初|期末|借方|贷方|摘要)$")
HEADER_WORDS = frozenset(
    ("序号", "编号", "项目名称", "客户名称", "供应商名称", "单位名称", "名称", "日期", "金额", "余额", "期初", "期末", "借方", "贷方", "摘要")
)
HEADER_CLEAN_RE = re.compile(r"[\s\u3000:：（）()]+")
SUM_RANGE_RE = re.compile(r"(\$?[A-Z]{1,3}\$?\d+)\s*:\s*(\$?[A-Z]{1,3}\$?\d+)", re.IGNORECASE)
SUM_SINGLE_REF_RE = re.compile(r"(?<![!A-Za-z0-9_])\$?([A-Z]{1,3})\$?(\d+)(?!\s*:)(?![A-Za-z0-9_(\"])")
CELL_COORD_RE = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+)$", re.IGNORECASE)
ISO_DATE_RE = re.compile(r"^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?$")
# 公式文本中可能出现的、需要先隔离的片段：
# 1) 双引号字符串字面量（"" 为转义）；
# 2) 单引号工作表名（'' 为转义），仅匹配其后紧跟 ! 的片段。
# 两者用同一个正则一次剥离，避免单引号被先剥双引号后的残留文字干扰。
EXCEL_FORMULA_QUOTED_RE = re.compile(
    r'"(?:[^"]|"")*"'
    r"|'(?:[^']|'')*'(?=!)"
)
EXCEL_ERR_IN_FORMULA_RE = re.compile(
    r"#REF!|#NAME\?|#VALUE!|#DIV/0!|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!",
    re.IGNORECASE,
)

EXCEL_BATCH_PS1 = Path(__file__).resolve().parent / "excel_batch.ps1"
EXCEL_DAEMON_CLIENT_PY = Path(__file__).resolve().parent / "excel_daemon_client.py"


def _excel_daemon_enabled() -> bool:
    value = os.environ.get("WORKPAPER_EXCEL_DAEMON", "")
    return value.strip().lower() in ("1", "true", "yes", "on")


def _load_excel_daemon_client() -> Any:
    try:
        import excel_daemon_client  # type: ignore

        return excel_daemon_client
    except Exception:
        return None


def _daemon_failure_detail(payload: Any, action: str) -> str:
    try:
        text = json.dumps(payload, ensure_ascii=False)
    except Exception:
        text = str(payload)
    return text.strip()[:400] or f"{action} 守护进程返回失败"


def formula_text(val: Any) -> Optional[str]:
    if isinstance(val, str):
        return val if val.startswith("=") else None
    if val is not None and getattr(val, "text", None) is not None:
        # openpyxl 数组公式对象才带 .text；仅在真正出现时识别，避免启动即导入 openpyxl
        if any(c.__name__ == "ArrayFormula" for c in type(val).__mro__):
            return val.text
    return None


def parse_decimal_exact(val: Any) -> Optional[Decimal]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, Decimal):
        return val if val.is_finite() else None
    if isinstance(val, int):
        return Decimal(val)
    if isinstance(val, float):
        if not math.isfinite(val):
            return None
        d = Decimal(str(val))
        exp = d.as_tuple().exponent
        if isinstance(exp, int) and -exp > 6:
            d = d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        return d
    s = str(val).strip()
    if not s:
        return None
    if re.fullmatch(r"[-—–－]+", s):
        return Decimal("0")
    s = re.sub(r"[\s\u3000¥￥$,，]", "", s)
    s = re.sub(r"(元|人民币|rmb)", "", s, flags=re.IGNORECASE)
    s = s.replace("（", "(").replace("）", ")").replace("－", "-")
    neg = False
    if re.fullmatch(r"\(.*\)", s):
        neg = True
        s = s[1:-1]
    if s.startswith("-"):
        neg = not neg
        s = s[1:]
    try:
        d = Decimal(s)
        return -d if neg else d
    except InvalidOperation:
        return None


def quantize_cent(d: Decimal) -> Decimal:
    return d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def parse_value_date(v: Any) -> Optional[datetime.date]:
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if isinstance(v, str):
        s = v.strip()
        if not s or not s[0].isdigit():
            return None
        m = ISO_DATE_RE.match(s)
        if m:
            try:
                return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                return None
    return None


def _file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        while True:
            chunk = fh.read(1024 * 1024)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest()


def _default_fp_cache_dir() -> Optional[Path]:
    env_dir = os.environ.get("WORKPAPER_VERIFIER_CACHE", "").strip()
    if env_dir:
        return Path(env_dir)
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        return Path(local_app_data) / "workpaper-verifier" / "fingerprints"
    xdg_cache = os.environ.get("XDG_CACHE_HOME")
    if xdg_cache:
        return Path(xdg_cache) / "workpaper-verifier" / "fingerprints"
    try:
        return Path.home() / ".cache" / "workpaper-verifier" / "fingerprints"
    except Exception:
        return None


def _load_grids_readonly(path: Path, data_only: bool) -> Tuple[List[str], Dict[str, List[List[Any]]]]:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=data_only)
    try:
        names = list(wb.sheetnames)
        grids: Dict[str, List[List[Any]]] = {}
        for sname in names:
            ws = wb[sname]
            grids[sname] = [list(row) for row in ws.iter_rows(values_only=True)]
        return names, grids
    finally:
        wb.close()


def _grid_val(grid: Any, r1: int, c1: int) -> Any:
    if isinstance(grid, dict):
        return grid.get((r1, c1))
    ri = r1 - 1
    if ri < 0 or ri >= len(grid):
        return None
    row = grid[ri]
    ci = c1 - 1
    if ci < 0 or ci >= len(row):
        return None
    return row[ci]


def _grid_dims(grid: Any) -> Tuple[int, int]:
    if isinstance(grid, dict):
        if not grid:
            return 0, 0
        max_r = 0
        max_c = 0
        for rr, cc in grid.keys():
            if rr > max_r:
                max_r = rr
            if cc > max_c:
                max_c = cc
        return max_r, max_c
    max_r = len(grid)
    max_c = 0
    for row in grid:
        if len(row) > max_c:
            max_c = len(row)
    return max_r, max_c


# ---------------- 1. 模板公式与宏保真比对（复用 SHA-256 指纹缓存或流式读取） ----------------


def _template_cache_file(
    tpl_path: Path,
    cache_dir: Optional[Path] = None,
    template_sha: Optional[str] = None,
) -> Optional[Path]:
    cd = cache_dir if cache_dir is not None else _default_fp_cache_dir()
    if cd is None:
        return None
    sha = template_sha if template_sha is not None else _file_sha256(tpl_path)
    return cd / f"{sha}.json"


def _load_template_formulas_map(
    tpl_path: Path | BytesIO,
    cache_dir: Optional[Path] = None,
    template_sha: Optional[str] = None,
) -> Tuple[List[str], Dict[str, List[Any]], bool]:
    """返回 (sheetnames, { sheet: [(row1, col1, formula), ...] }, used_cache)。"""
    cfile = None if isinstance(tpl_path, BytesIO) else _template_cache_file(
        tpl_path, cache_dir, template_sha=template_sha
    )
    if cfile is not None and cfile.exists():
        try:
            orj = _get_orjson()
            if orj is not None:
                cached = orj.loads(cfile.read_bytes())
            else:
                import json

                cached = json.loads(cfile.read_text(encoding="utf-8"))
            sheets = cached.get("sheets")
            if isinstance(sheets, list):
                names: List[str] = []
                fmap: Dict[str, List[Tuple[int, int, str]]] = {}
                for s in sheets:
                    sn = s["name"]
                    names.append(sn)
                    if "formulaTuples" in s:
                        # orjson 已将行/列/公式解析为 int/str；直接复用列表省去 27 万次元组重打包
                        fmap[sn] = s["formulaTuples"]
                    else:
                        fmap[sn] = [(int(fc["row"]), int(fc["col"]), str(fc["formula"])) for fc in s.get("formulaCells", [])]
                return names, fmap, True
        except Exception:
            pass

    xf = _get_xlsx_fast()
    if xf is not None:
        try:
            names, fmap = xf.read_workbook_formulas_sparse(tpl_path)
            if names:
                return names, fmap, False
        except Exception:
            pass

    names, grids = _load_grids_readonly(tpl_path, data_only=False)
    fmap = {}
    for sn in names:
        items: List[Tuple[int, int, str]] = []
        for r_idx, row in enumerate(grids[sn]):
            for c_idx, val in enumerate(row):
                ft = formula_text(val)
                if ft is not None:
                    items.append((r_idx + 1, c_idx + 1, ft))
        fmap[sn] = items
    return names, fmap, False


class _BatchTemplates:
    """Share cold formula maps only within a serial or threaded batch."""

    snapshot_limit = 16 * 1024 * 1024

    def __init__(self):
        self.remaining = 32 * 1024 * 1024
        self.maps = {}
        self.locks = {}
        self.guard = threading.Lock()

    def snapshot(self, path):
        if path.suffix.lower() not in (".xlsx", ".xlsm") or path.stat().st_size > self.snapshot_limit:
            return None
        with path.open("rb") as fh:
            content = fh.read(self.snapshot_limit + 1)
        return content if len(content) <= self.snapshot_limit else None

    def load(self, digest, content):
        # Different templates can parse concurrently. A failed parse is never cached.
        with self.guard:
            lock = self.locks.setdefault(digest, threading.Lock())
        with lock:
            with self.guard:
                cached = self.maps.get(digest)
            if cached is not None:
                return cached
            parsed = _load_template_formulas_map(BytesIO(content))
            names, formulas, _ = parsed
            size = 512 + sum(256 + sys.getsizeof(name) for name in names)
            for items in formulas.values():
                size += sys.getsizeof(items) + sum(144 + sys.getsizeof(f) for _, _, f in items)
            with self.guard:
                if size <= self.remaining:
                    self.maps[digest] = parsed
                    self.remaining -= size
            return parsed


def check_template_preservation(
    tpl_path: Path,
    del_names: List[str],
    del_f_grids: Dict[str, List[List[Any]]],
    failures: List[Dict[str, Any]],
    warnings: List[Dict[str, Any]],
    cache_dir: Optional[Path] = None,
    preloaded: Optional[Tuple[List[str], Dict[str, List[Any]], bool]] = None,
    template_sha: Optional[str] = None,
) -> Dict[str, Any]:
    if preloaded is not None:
        tpl_names, tpl_fmap, used_cache = preloaded
    else:
        tpl_names, tpl_fmap, used_cache = _load_template_formulas_map(
            tpl_path, cache_dir=cache_dir, template_sha=template_sha
        )
    del_name_set = set(del_names)
    tpl_formulas = 0
    lost_count = 0

    for sname in tpl_names:
        items = tpl_fmap.get(sname, [])
        if sname not in del_name_set:
            sheet_f_count = len(items)
            tpl_formulas += sheet_f_count
            lost_count += sheet_f_count
            failures.append(
                {
                    "type": "template_sheet_deleted",
                    "sheet": sname,
                    "location": sname,
                    "message": f"模板工作表「{sname}」在交付副本中被删除（含 {sheet_f_count} 个公式）",
                }
            )
            continue

        grid_df = del_f_grids[sname]
        is_sparse_grid = isinstance(grid_df, dict)
        for r, c, tf in items:
            tpl_formulas += 1
            if is_sparse_grid:
                df_val = grid_df.get((r, c))
                df = df_val
            elif 1 <= r <= len(grid_df):
                row_df = grid_df[r - 1]
                df_val = row_df[c - 1] if 1 <= c <= len(row_df) else None
                df = formula_text(df_val)
            else:
                df_val = None
                df = None
            if df is None:
                lost_count += 1
                coord = f"{get_column_letter(c)}{r}"
                failures.append(
                    {
                        "type": "formula_overwritten_or_deleted",
                        "sheet": sname,
                        "cell": coord,
                        "location": f"{sname}!{coord}",
                        "templateFormula": tf,
                        "deliveredValue": None if df_val is None else str(df_val),
                        "message": f"{sname}!{coord} 原模板公式 {tf} 被覆盖或删除（交付值为 {df_val!r}）",
                    }
                )
            elif df != tf:
                coord = f"{get_column_letter(c)}{r}"
                warnings.append(
                    {
                        "type": "formula_modified",
                        "sheet": sname,
                        "cell": coord,
                        "location": f"{sname}!{coord}",
                        "templateFormula": tf,
                        "deliveredFormula": df,
                        "message": f"{sname}!{coord} 公式文本发生变化：{tf} -> {df}",
                    }
                )

    return {
        "checked": True,
        "passed": lost_count == 0 and not any(f["type"] == "template_sheet_deleted" for f in failures),
        "templateFormulaCount": tpl_formulas,
        "failureCount": lost_count,
        "templateCacheHit": used_cache,
    }


def check_vba_preservation(
    del_path: Path,
    tpl_path: Optional[Path],
    failures: List[Dict[str, Any]],
) -> Dict[str, Any]:
    import zipfile

    need_vba = del_path.suffix.lower() == ".xlsm"
    if tpl_path and tpl_path.suffix.lower() == ".xlsm":
        with zipfile.ZipFile(tpl_path, "r") as tz:
            if any(n.lower() == "xl/vbaproject.bin" for n in tz.namelist()):
                need_vba = True

    if not need_vba:
        return {"checked": False, "passed": True, "hasVbaProject": None}

    with zipfile.ZipFile(del_path, "r") as dz:
        has_vba = any(n.lower() == "xl/vbaproject.bin" for n in dz.namelist())
    if not has_vba:
        failures.append(
            {
                "type": "vba_macro_missing",
                "location": del_path.name,
                "message": "交付文件缺少 xl/vbaProject.bin，宏代码（VBA）已丢失",
            }
        )
    return {"checked": True, "passed": has_vba, "hasVbaProject": has_vba}


# ---------------- 2-4. 单遍内存网格联合扫描（错误值 + SUM截断 + 占位符/旧年份/未来日期） ----------------


def _row_header_break(
    grid_d: List[List[Any]],
    grid_f: List[List[Any]],
    r: int,
    max_c: int,
) -> bool:
    sparse_f = isinstance(grid_f, dict)
    row_d = grid_d[r - 1] if 1 <= r <= len(grid_d) else []
    row_d_len = len(row_d)
    row_f = None
    if not sparse_f:
        row_f = grid_f[r - 1] if 1 <= r <= len(grid_f) else []
    header_hits = 0
    for c in range(1, min(max_c, 20) + 1):
        val = row_d[c - 1] if c <= row_d_len else None
        if val is None:
            if sparse_f:
                val = grid_f.get((r, c))
            else:
                val = row_f[c - 1] if c <= len(row_f) else None
        if val is None or isinstance(val, (int, float, Decimal, datetime.date, datetime.datetime)):
            continue
        s = HEADER_CLEAN_RE.sub("", str(val))
        if not s:
            continue
        if len(s) <= 16 and "计" in s and TOTAL_LABEL_RE.search(s):
            return True
        if s in HEADER_WORDS:
            header_hits += 1
            if header_hits >= 2:
                break
    if header_hits >= 2:
        return True
    return False


_DASH_PLACEHOLDER_RE = re.compile(r"^[-—–－]+$")
_SINGLE_COL_RANGE_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+):\$?([A-Za-z]{1,3})\$?(\d+)$")
_MEMO_OR_NEW_SECTION_RE = re.compile(r"^(?:其中|加|减)[：:]")
_CHINESE_NUM_HEADING_RE = re.compile(r"^([一二三四五六七八九十]+)、")
_RECON_LABEL_RE = re.compile(r"^(?:与.+核对|.+与.+核对|核对差异|勾稽核对)$")


def _row_label_texts(grid_d: List[List[Any]], grid_f: Any, r: int) -> List[str]:
    texts: List[str] = []
    rd = grid_d[r - 1] if 1 <= r <= len(grid_d) else []
    for c in (1, 2):
        val = rd[c - 1] if c - 1 < len(rd) else None
        if val is None and isinstance(grid_f, dict):
            val = grid_f.get((r, c))
        if isinstance(val, str):
            s = val.strip()
            if s.startswith("="):
                continue
            if s:
                texts.append(s)
    return texts


def _is_semantic_section_break(
    grid_d: List[List[Any]],
    grid_f: Any,
    summary_r: int,
    scan_r: int,
    max_cov_r: int,
) -> bool:
    """Break only on provably distinct accounting boundaries:
    1) Explicit reconciliation rows (e.g. '与披露1核对', '成本与明细表核对', '核对差异');
    2) Chinese numeral top-level heading transition (e.g. '一、...' stops at '二、...');
    3) Explicit '其中：'/'加：'/'减：' memo or new P&L section immediately after a covered row.
    """
    scan_labels = _row_label_texts(grid_d, grid_f, scan_r)
    if not scan_labels:
        return False
    for lbl in scan_labels:
        if _RECON_LABEL_RE.fullmatch(lbl):
            return True
    sum_labels = _row_label_texts(grid_d, grid_f, summary_r)
    sum_nums = {
        m.group(1)
        for lbl in sum_labels
        for m in (_CHINESE_NUM_HEADING_RE.match(lbl),)
        if m
    }
    if sum_nums:
        for lbl in scan_labels:
            m = _CHINESE_NUM_HEADING_RE.match(lbl)
            if m and m.group(1) not in sum_nums:
                return True
    if scan_r == max_cov_r + 1:
        for lbl in scan_labels:
            if _MEMO_OR_NEW_SECTION_RE.match(lbl):
                return True
    return False


_RECON_SUM_CHECK_RE = re.compile(
    r"""(?i)^=\s*IF\s*\([^,<>!=]+\s*(?:>=|<=|=|<>)\s*(?:ROUND\s*\(\s*)?SUM\s*\(""",
)
_RECON_ZERO_DIFF_RE = re.compile(
    r"""(?i)^=\s*IF\s*\(([^,]+)=\s*0\s*,\s*(?:TRUE|"G"|"S"|"∧"|"OK")""",
)


def _is_reconciliation_sum_formula(ft: str) -> bool:
    """Return True iff ft is an explicit IF(lhs cmp SUM(...), ...) check formula
    rather than a vertical subtotal (e.g. FF 披露2!B21 social-insurance check)."""
    return bool(ft and _RECON_SUM_CHECK_RE.match(ft.strip()))


def _is_reconciled_control_row(
    scan_r: int,
    summary_r: int,
    col: int,
    sname: str,
    grid_f: Any,
    is_sparse_f: bool,
    f_by_row: Dict[int, Dict[int, str]],
) -> bool:
    """Return True iff scan_r is a cross-sheet control formula and the row right
    below it is an IF(lhs=0, TRUE/'G'/...) check subtracting summary_r from scan_r."""
    cand_ft = _get_formula_text_at(grid_f, is_sparse_f, f_by_row, scan_r, col)
    if not cand_ft or "!" not in cand_ft:
        return False
    check_ft = _get_formula_text_at(grid_f, is_sparse_f, f_by_row, scan_r + 1, col)
    if not check_ft:
        return False
    m = _RECON_ZERO_DIFF_RE.match(check_ft.strip())
    if not m:
        return False
    cond = m.group(1)
    if "-" not in cond:
        return False
    singles, _ = _extract_same_sheet_static_refs("=" + cond, sname)
    ref_set = set(singles)
    return (scan_r, col) in ref_set and (summary_r, col) in ref_set


def _is_covered_by_child_sum(
    scan_r: int,
    cov_rows: Set[int],
    add_children: Dict[int, Set[int]],
    max_nodes: int = 512,
) -> bool:
    """Return True iff scan_r is already transitively included as a pure positive
    addend inside one of cov_rows (including scan_r would provably double-count)."""
    visited: Set[int] = set()
    stack: List[int] = [u for u in cov_rows if u in add_children]
    nodes = 0
    while stack and nodes < max_nodes:
        u = stack.pop()
        if u in visited:
            continue
        visited.add(u)
        nodes += 1
        children = add_children.get(u)
        if not children:
            continue
        if scan_r in children:
            return True
        for ch in children:
            if ch not in visited and ch in add_children:
                stack.append(ch)
    return False


def _is_explicit_plus_term_in_covered(
    scan_r: int,
    target_col: int,
    cov_rows: Set[int],
    sname: str,
    grid_f: Any,
    is_sparse_f: bool,
    f_by_row: Dict[int, Dict[int, str]],
) -> bool:
    """Return True iff some row in cov_rows is a pure top-level '+' chain
    (no top-level '-', '*', '/') containing an exact single-cell ref to (scan_r, target_col)."""
    col_let = get_column_letter(target_col).upper()
    target_re = re.compile(rf"^\$?{re.escape(col_let)}\$?{scan_r}$", re.IGNORECASE)
    for u in cov_rows:
        ft = _get_formula_text_at(grid_f, is_sparse_f, f_by_row, u, target_col)
        if not ft or not ft.startswith("="):
            continue
        body = ft[1:].strip()
        terms: List[str] = []
        depth = 0
        in_quote = False
        start = 0
        invalid = False
        for idx, ch in enumerate(body):
            if ch == '"':
                in_quote = not in_quote
            elif not in_quote:
                if ch == "(":
                    depth += 1
                elif ch == ")":
                    depth -= 1
                    if depth < 0:
                        invalid = True
                        break
                elif depth == 0:
                    if ch == "+":
                        terms.append(body[start:idx].strip())
                        start = idx + 1
                    elif ch in "-*/":
                        invalid = True
                        break
        if invalid or depth != 0:
            continue
        terms.append(body[start:].strip())
        if len(terms) < 2:
            continue
        for term in terms:
            if target_re.fullmatch(term):
                return True
    return False


def _split_top_level_args(body: str) -> List[str]:
    parts: List[str] = []
    depth = 0
    in_quote = False
    start = 0
    for idx, ch in enumerate(body):
        if ch == '"':
            in_quote = not in_quote
        elif not in_quote:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "," and depth == 0:
                parts.append(body[start:idx].strip())
                start = idx + 1
    parts.append(body[start:].strip())
    return parts


def _is_sumif_subset_of_covered(ft: str, target_col: int, cov_rows: Set[int]) -> bool:
    """Return True iff ft is a pure SUMIF/SUMIFS whose same-sheet sum_range
    is a strict same-column subset of cov_rows (provably derived subtotal)."""
    if not ft or not cov_rows:
        return False
    expr = ft.strip()
    if expr.startswith("="):
        expr = expr[1:].strip()
    # Unwrap at most one outer ROUND(inner, digits)
    m_round = re.fullmatch(r"(?i)ROUND\((.*)\)", expr)
    if m_round:
        r_args = _split_top_level_args(m_round.group(1))
        if len(r_args) != 2:
            return False
        expr = r_args[0].strip()
    m_fn = re.fullmatch(r"(?i)(SUMIF|SUMIFS)\((.*)\)", expr)
    if not m_fn:
        return False
    fn = m_fn.group(1).upper()
    args = _split_top_level_args(m_fn.group(2))
    if fn == "SUMIF":
        if len(args) == 3:
            sum_arg = args[2]
        elif len(args) == 2:
            sum_arg = args[0]
        else:
            return False
    else:
        if len(args) < 3 or len(args) % 2 == 0:
            return False
        sum_arg = args[0]
    if "!" in sum_arg:
        return False
    rm = _SINGLE_COL_RANGE_RE.fullmatch(sum_arg.strip())
    if not rm:
        return False
    c1 = _col_letter_to_idx_fast(rm.group(1).upper())
    c2 = _col_letter_to_idx_fast(rm.group(3).upper())
    if c1 != target_col or c2 != target_col:
        return False
    lo_r, hi_r = min(int(rm.group(2)), int(rm.group(4))), max(int(rm.group(2)), int(rm.group(4)))
    return all(rr in cov_rows for rr in range(lo_r, hi_r + 1))


def _is_row_section_break(
    grid_d: List[List[Any]],
    grid_f: List[List[Any]],
    r: int,
    target_col: int,
    max_c: int,
    header_cache: Optional[Dict[int, bool]] = None,
) -> bool:
    sparse_f = isinstance(grid_f, dict)
    if sparse_f:
        f_target = grid_f.get((r, target_col))
        ft = f_target
    else:
        f_target = _grid_val(grid_f, r, target_col)
        ft = formula_text(f_target)
    if ft and ("SUM(" in ft.upper() or "SUBTOTAL(" in ft.upper()):
        return True

    if header_cache is None:
        has_header_break = _row_header_break(grid_d, grid_f, r, max_c)
    else:
        cached_header_break = header_cache.get(r)
        if cached_header_break is None:
            cached_header_break = _row_header_break(grid_d, grid_f, r, max_c)
            header_cache[r] = cached_header_break
        has_header_break = cached_header_break
    if has_header_break:
        return True

    row_d = grid_d[r - 1] if 1 <= r <= len(grid_d) else []
    row_d_len = len(row_d)
    t_val = row_d[target_col - 1] if 1 <= target_col <= row_d_len else None
    if isinstance(t_val, str) and t_val.strip() and (
        _DASH_PLACEHOLDER_RE.fullmatch(t_val.strip()) or parse_decimal_exact(t_val) is None
    ):
        if ft is None:
            return True
    return False


def _has_numeric_or_detail_formula(grid_d: List[List[Any]], grid_f: List[List[Any]], r: int, c: int) -> bool:
    if isinstance(grid_f, dict):
        ft = grid_f.get((r, c))
    else:
        f_val = _grid_val(grid_f, r, c)
        ft = formula_text(f_val)
    if ft is not None:
        u = ft.upper()
        return ("SUM(" not in u) and ("SUBTOTAL(" not in u)
    if isinstance(grid_d, dict):
        val = grid_d.get((r, c))
    else:
        val = _grid_val(grid_d, r, c)
    if val is None or isinstance(val, bool):
        return False
    if isinstance(val, (int, float, Decimal)):
        return True
    if isinstance(val, str):
        s = val.strip()
        if s and not _DASH_PLACEHOLDER_RE.fullmatch(s) and parse_decimal_exact(s) is not None:
            return True
    return False


def _compute_row_substantive(
    grid_d: List[List[Any]],
    grid_f: Any,
    f_by_row: Dict[int, Dict[int, str]],
    is_sparse_f: bool,
    max_r: int,
    max_r_d: int,
    max_r_f: int,
    d_row_lens: List[int],
) -> Tuple[List[bool], int]:
    """仅在确实出现基准日未来日期时调用，避免无命中工作簿白扫全部行。"""
    row_has_substantive = [False] * (max_r + 1)
    last_substantive_row = 0
    for r in range(1, max_r + 1):
        rd = grid_d[r - 1] if r - 1 < max_r_d else []
        rd_len = d_row_lens[r] if r <= max_r_d else 0
        rf_map = f_by_row.get(r) if is_sparse_f else None
        rf = None if is_sparse_f else (grid_f[r - 1] if r - 1 < max_r_f else [])
        has_sub = False
        if is_sparse_f:
            for c in range(1, rd_len + 1):
                vd = rd[c - 1]
                ov = vd if vd is not None else (rf_map.get(c) if rf_map else None)
                if ov is None or parse_value_date(ov) is not None:
                    continue
                if c == 1 and isinstance(ov, (int, float)):
                    continue
                if str(ov).strip() != "":
                    has_sub = True
                    break
            if not has_sub and rf_map:
                for c, ov in rf_map.items():
                    if c <= rd_len or ov is None or parse_value_date(ov) is not None:
                        continue
                    if str(ov).strip() != "":
                        has_sub = True
                        break
        else:
            assert rf is not None
            for c in range(1, max(rd_len, len(rf)) + 1):
                vd = rd[c - 1] if c - 1 < rd_len else None
                ov = vd if vd is not None else (rf[c - 1] if c - 1 < len(rf) else None)
                if ov is None or parse_value_date(ov) is not None:
                    continue
                if c == 1 and isinstance(ov, (int, float)):
                    continue
                if str(ov).strip() != "":
                    has_sub = True
                    break
        if has_sub:
            row_has_substantive[r] = True
            last_substantive_row = r
    return row_has_substantive, last_substantive_row


_MAX_XLSX_ROW = 1048576
_MAX_XLSX_COL = 16384
_SAME_SHEET_CELL_AT_RE = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d+)")
_MAX_SAME_COL_RANGE_ROWS = 100000


def _parse_same_sheet_cell_ref_at(s: str, pos: int) -> Optional[Tuple[int, int, int]]:
    """单遍词法扫描辅助：在 pos 处解析一个不含表前缀的单元格引用，返回 (row, col, end)。"""
    m = _SAME_SHEET_CELL_AT_RE.match(s, pos)
    if not m:
        return None
    end = m.end()
    if end < len(s):
        nxt = s[end]
        if nxt.isalnum() or nxt in "_$(![.":
            return None
    col = _col_letter_to_idx_fast(m.group(1).upper())
    row = int(m.group(2))
    if col < 1 or col > _MAX_XLSX_COL or row < 1 or row > _MAX_XLSX_ROW:
        return None
    return row, col, end


def _scan_sheet_word(s: str, pos: int) -> Tuple[str, int]:
    j = pos
    n = len(s)
    while j < n:
        ch = s[j]
        if ch.isalnum() or ch in "_.":
            j += 1
        else:
            break
    return s[pos:j], j


def _skip_sheet_ref_token(s: str, pos: int) -> int:
    """跳过跨表/外部引用 `Sheet!A1:B2` 中的引用部分（pos 指向 `!` 之后）。"""
    n = len(s)
    ref = _parse_same_sheet_cell_ref_at(s, pos)
    if ref is not None:
        _, _, end = ref
        j = end
        while j < n and s[j].isspace():
            j += 1
        if j < n and s[j] == ":":
            k = j + 1
            while k < n and s[k].isspace():
                k += 1
            ref2 = _parse_same_sheet_cell_ref_at(s, k)
            if ref2 is not None:
                return ref2[2]
        return end
    if pos < n and (s[pos].isalpha() or s[pos] == "_"):
        _, end = _scan_sheet_word(s, pos)
        return end
    return pos + 1


def _extract_same_sheet_static_refs(
    ft: str, sname: str
) -> Tuple[List[Tuple[int, int]], List[Tuple[int, int, int, int]]]:
    """单遍词法扫描公式中的同表静态引用。

    跳过双引号字符串字面量、外部工作簿引用 [...]、函数名以及跨表引用；
    仅保留引用表名等于当前 sname（含单引号表名与 '' 转义）的单元格/区域引用。
    INDIRECT/OFFSET 的字符串参数因此不会产出虚假静态依赖。
    """
    singles: List[Tuple[int, int]] = []
    ranges: List[Tuple[int, int, int, int]] = []
    if not isinstance(ft, str):
        return singles, ranges
    s = ft
    n = len(s)
    i = 1 if s.startswith("=") else 0
    sn_cf = str(sname).casefold()

    while i < n:
        ch = s[i]
        if ch == '"':
            i += 1
            while i < n:
                if s[i] == '"':
                    if i + 1 < n and s[i + 1] == '"':
                        i += 2
                        continue
                    i += 1
                    break
                i += 1
            continue
        if ch == "[":
            j = s.find("]", i + 1)
            if j == -1:
                break
            i = j + 1
            if i < n and (s[i].isalpha() or s[i] == "_"):
                _, wend = _scan_sheet_word(s, i)
                if wend < n and s[wend] == "!":
                    i = _skip_sheet_ref_token(s, wend + 1)
            continue
        if ch == "'":
            j = i + 1
            chars: List[str] = []
            closed = False
            while j < n:
                if s[j] == "'":
                    if j + 1 < n and s[j + 1] == "'":
                        chars.append("'")
                        j += 2
                        continue
                    j += 1
                    closed = True
                    break
                chars.append(s[j])
                j += 1
            if not closed:
                break
            sheet_name = "".join(chars)
            if j < n and s[j] == "!":
                is_same = (
                    "[" not in sheet_name
                    and "]" not in sheet_name
                    and sheet_name.casefold() == sn_cf
                )
                if is_same:
                    i = j + 1
                    continue
                i = _skip_sheet_ref_token(s, j + 1)
                continue
            i = j
            continue
        ref = _parse_same_sheet_cell_ref_at(s, i)
        if ref is not None:
            r1, c1, end = ref
            j = end
            while j < n and s[j].isspace():
                j += 1
            if j < n and s[j] == ":":
                k = j + 1
                while k < n and s[k].isspace():
                    k += 1
                ref2 = _parse_same_sheet_cell_ref_at(s, k)
                if ref2 is not None:
                    r2, c2, end2 = ref2
                    ranges.append((min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)))
                    i = end2
                    continue
            singles.append((r1, c1))
            i = end
            continue
        if ch.isalpha() or ch == "_":
            word, wend = _scan_sheet_word(s, i)
            j = wend
            while j < n and s[j].isspace():
                j += 1
            if j < n and s[j] == "!":
                if word.casefold() == sn_cf:
                    i = j + 1
                    continue
                i = _skip_sheet_ref_token(s, j + 1)
                continue
            if j < n and s[j] == "(":
                # 函数名：跳过名称，保留括号继续扫描参数
                i = wend
                continue
            i = wend
            continue
        if ch == "!":
            # 兜底：任何未被识别为同表的跨表感叹号，跳过其后的单元格/区域引用
            i = _skip_sheet_ref_token(s, i + 1)
            continue
        i += 1
    return singles, ranges


def _get_formula_text_at(
    grid_f: Any,
    is_sparse_f: bool,
    f_by_row: Dict[int, Dict[int, str]],
    r: int,
    c: int,
) -> Optional[str]:
    if is_sparse_f:
        row_map = f_by_row.get(r)
        if not row_map:
            return None
        return row_map.get(c)
    return formula_text(_grid_val(grid_f, r, c))


def _cell_depends_on_same_sheet(
    start_rc: Tuple[int, int],
    target_rc: Tuple[int, int],
    sname: str,
    grid_f: Any,
    is_sparse_f: bool,
    f_by_row: Dict[int, Dict[int, str]],
    max_nodes: int = 512,
) -> bool:
    """判断候选公式格 start_rc 是否直接/间接依赖同表 SUM 格 target_rc。"""
    if start_rc == target_rc:
        return False
    if _get_formula_text_at(grid_f, is_sparse_f, f_by_row, start_rc[0], start_rc[1]) is None:
        return False
    target_r, target_c = target_rc
    visited: Set[Tuple[int, int]] = {start_rc}
    stack: List[Tuple[int, int]] = [start_rc]
    nodes = 0
    scanned_range_cells = 0
    range_cell_cap = 20000

    while stack and nodes < max_nodes:
        cur = stack.pop()
        nodes += 1
        ft = _get_formula_text_at(grid_f, is_sparse_f, f_by_row, cur[0], cur[1])
        if not ft:
            continue
        singles, ranges = _extract_same_sheet_static_refs(ft, sname)
        for ref in singles:
            if ref == target_rc:
                return True
            if ref not in visited and len(visited) < max_nodes:
                if _get_formula_text_at(grid_f, is_sparse_f, f_by_row, ref[0], ref[1]) is not None:
                    visited.add(ref)
                    stack.append(ref)
        for r1, c1, r2, c2 in ranges:
            if r1 <= target_r <= r2 and c1 <= target_c <= c2:
                return True
            if is_sparse_f:
                if not f_by_row:
                    continue
                for rr, cmap in f_by_row.items():
                    if rr < r1 or rr > r2:
                        continue
                    for cc in cmap.keys():
                        if c1 <= cc <= c2:
                            cand = (rr, cc)
                            if cand not in visited and len(visited) < max_nodes:
                                visited.add(cand)
                                stack.append(cand)
            else:
                max_r_edge = min(r2, len(grid_f))
                for rr in range(r1, max_r_edge + 1):
                    row = grid_f[rr - 1]
                    max_c_edge = min(c2, len(row))
                    for cc in range(c1, max_c_edge + 1):
                        scanned_range_cells += 1
                        if scanned_range_cells > range_cell_cap:
                            break
                        if formula_text(row[cc - 1]) is not None:
                            cand = (rr, cc)
                            if cand not in visited and len(visited) < max_nodes:
                                visited.add(cand)
                                stack.append(cand)
                    if scanned_range_cells > range_cell_cap:
                        break
    return False


class _AdditiveParseError(Exception):
    pass


class _PositiveAdditiveParser:
    """小型递归下降解析器：仅接受纯正向加总公式。"""

    def __init__(self, text: str, sname: str, col_idx: int) -> None:
        self.s = text
        self.n = len(text)
        self.pos = 0
        self.sname_cf = str(sname).casefold()
        self.col_idx = col_idx

    def _error(self) -> _AdditiveParseError:
        return _AdditiveParseError("invalid pure positive additive formula")

    def _skip_ws(self) -> None:
        while self.pos < self.n and self.s[self.pos] in " \t\r\n":
            self.pos += 1

    def _peek(self) -> str:
        return self.s[self.pos] if self.pos < self.n else ""

    def _scan_identifier(self) -> str:
        start = self.pos
        while self.pos < self.n:
            ch = self.s[self.pos]
            if ch.isalnum() or ch in "_.":
                self.pos += 1
            else:
                break
        return self.s[start:self.pos]

    def parse(self) -> Set[int]:
        rows = self._parse_additive()
        self._skip_ws()
        if self.pos != self.n:
            raise self._error()
        return rows

    def _parse_additive(self) -> Set[int]:
        self._skip_ws()
        while self._peek() == "+":
            self.pos += 1
            self._skip_ws()
        rows = self._parse_term()
        while True:
            self._skip_ws()
            if self._peek() == "+":
                self.pos += 1
                rows |= self._parse_term()
            else:
                break
        return rows

    def _parse_term(self) -> Set[int]:
        self._skip_ws()
        ch = self._peek()
        if not ch:
            raise self._error()
        if ch == "(":
            self.pos += 1
            rows = self._parse_additive()
            self._skip_ws()
            if self._peek() != ")":
                raise self._error()
            self.pos += 1
            return rows
        if ch.isalpha() or ch == "_":
            save = self.pos
            word = self._scan_identifier()
            self._skip_ws()
            if self._peek() == "(":
                self.pos += 1
                return self._parse_function(word)
            self.pos = save
            return self._parse_ref_operand(allow_range=False)
        if ch == "'" or ch == "$":
            return self._parse_ref_operand(allow_range=False)
        raise self._error()

    def _parse_function(self, name: str) -> Set[int]:
        uname = name.upper()
        if uname == "SUM":
            return self._parse_ref_args()
        if uname == "SUBTOTAL":
            return self._parse_subtotal_args()
        if uname == "ROUND":
            return self._parse_round_args()
        raise self._error()

    def _parse_ref_args(self) -> Set[int]:
        rows: Set[int] = set()
        count = 0
        while True:
            self._skip_ws()
            if self._peek() == ")":
                if count < 1:
                    raise self._error()
                self.pos += 1
                return rows
            if not self._peek():
                raise self._error()
            rows |= self._parse_ref_operand()
            count += 1
            self._skip_ws()
            ch = self._peek()
            if ch in (",", "+"):
                self.pos += 1
                continue
            if ch == ")":
                self.pos += 1
                return rows
            raise self._error()

    def _parse_subtotal_args(self) -> Set[int]:
        self._skip_ws()
        start = self.pos
        while self.pos < self.n and self.s[self.pos].isdigit():
            self.pos += 1
        code = self.s[start:self.pos]
        if code not in ("9", "109"):
            raise self._error()
        self._skip_ws()
        if self._peek() != ",":
            raise self._error()
        self.pos += 1
        return self._parse_ref_args()

    def _parse_round_args(self) -> Set[int]:
        rows = self._parse_additive()
        self._skip_ws()
        if self._peek() != ",":
            raise self._error()
        self.pos += 1
        self._skip_ws()
        start = self.pos
        while self.pos < self.n and self.s[self.pos].isdigit():
            self.pos += 1
        if self.pos == start:
            raise self._error()
        self._skip_ws()
        if self._peek() != ")":
            raise self._error()
        self.pos += 1
        return rows

    def _consume_sheet_prefix(self) -> None:
        ch = self._peek()
        if ch == "'":
            j = self.pos + 1
            chars: List[str] = []
            closed = False
            while j < self.n:
                if self.s[j] == "'":
                    if j + 1 < self.n and self.s[j + 1] == "'":
                        chars.append("'")
                        j += 2
                        continue
                    j += 1
                    closed = True
                    break
                chars.append(self.s[j])
                j += 1
            if not closed:
                raise self._error()
            k = j
            while k < self.n and self.s[k] in " \t\r\n":
                k += 1
            if k >= self.n or self.s[k] != "!":
                raise self._error()
            name = "".join(chars)
            if "[" in name or "]" in name or name.casefold() != self.sname_cf:
                raise self._error()
            self.pos = k + 1
            return
        if ch.isalpha() or ch == "_":
            save = self.pos
            word = self._scan_identifier()
            k = self.pos
            while k < self.n and self.s[k] in " \t\r\n":
                k += 1
            if k < self.n and self.s[k] == "!":
                if word.casefold() != self.sname_cf:
                    raise self._error()
                self.pos = k + 1
                return
            self.pos = save

    def _parse_cell_ref(self) -> Tuple[int, int]:
        self._skip_ws()
        ref = _parse_same_sheet_cell_ref_at(self.s, self.pos)
        if ref is None:
            raise self._error()
        row, col, end = ref
        if col != self.col_idx:
            raise self._error()
        self.pos = end
        return row, col

    def _parse_ref_operand(self, *, allow_range: bool = True) -> Set[int]:
        self._skip_ws()
        self._consume_sheet_prefix()
        self._skip_ws()
        r1, c1 = self._parse_cell_ref()
        self._skip_ws()
        if allow_range and self._peek() == ":":
            self.pos += 1
            self._skip_ws()
            r2, c2 = self._parse_cell_ref()
            if c2 != c1:
                raise self._error()
            lo, hi = (r1, r2) if r1 <= r2 else (r2, r1)
            if hi - lo + 1 > _MAX_SAME_COL_RANGE_ROWS:
                raise self._error()
            return set(range(lo, hi + 1))
        return {r1}


def _parse_pure_positive_additive_same_col(
    ft: str, sname: str, col_idx: int
) -> Optional[Set[int]]:
    """解析同表同列纯正向加总公式；不合法/含减法、乘除、常量等一律返回 None。"""
    if not isinstance(ft, str) or not ft.startswith("="):
        return None
    try:
        return _PositiveAdditiveParser(ft[1:], sname, col_idx).parse()
    except (_AdditiveParseError, RecursionError):
        return None


def _build_positive_additive_maps(
    grid_f: Any,
    is_sparse_f: bool,
    f_by_row: Dict[int, Dict[int, str]],
    sname: str,
    col_idx: int,
) -> Tuple[Dict[int, Set[int]], Dict[int, List[int]]]:
    add_children: Dict[int, Set[int]] = {}
    add_parents: Dict[int, List[int]] = {}
    if is_sparse_f:
        for rr, cmap in f_by_row.items():
            ft = cmap.get(col_idx)
            if ft is None:
                continue
            rows = _parse_pure_positive_additive_same_col(ft, sname, col_idx)
            if rows is None:
                continue
            add_children[rr] = rows
            for child in rows:
                add_parents.setdefault(child, []).append(rr)
    else:
        for ri, row in enumerate(grid_f, start=1):
            if col_idx - 1 >= len(row):
                continue
            ft = formula_text(row[col_idx - 1])
            if ft is None:
                continue
            rows = _parse_pure_positive_additive_same_col(ft, sname, col_idx)
            if rows is None:
                continue
            add_children[ri] = rows
            for child in rows:
                add_parents.setdefault(child, []).append(ri)
    return add_children, add_parents


def _is_strict_nonoverlap_sibling(
    scan_r: int,
    r: int,
    cov_rows: Set[int],
    add_children: Dict[int, Set[int]],
    add_parents: Dict[int, List[int]],
    max_nodes: int = 512,
) -> bool:
    """证明 scan_r 是 r 的严格无重叠正向加总父节点的兄弟项（并入 r 必重复汇总）。"""
    visited: Set[int] = {r}
    frontier: List[Tuple[int, Set[int], Set[int]]] = [(r, set(cov_rows), {r})]
    nodes = 0
    while frontier and nodes < max_nodes:
        u, covered_below, chain = frontier.pop()
        nodes += 1
        for p in add_parents.get(u, ()):
            if p == r or p in visited:
                continue
            children_p = add_children.get(p)
            if not children_p:
                continue
            if not children_p.isdisjoint(covered_below):
                continue
            visited.add(p)
            if (
                scan_r in children_p
                and scan_r != u
                and scan_r not in chain
                and scan_r != p
            ):
                return True
            frontier.append((p, covered_below | children_p, chain | {p}))
    return False


def scan_delivered_sheets(
    sheetnames: List[str],
    d_grids: Dict[str, List[List[Any]]],
    f_grids: Dict[str, Any],
    allow_placeholders: bool,
    stale_years: List[int],
    cutoff_date: Optional[datetime.date],
    failures: List[Dict[str, Any]],
    warnings: List[Dict[str, Any]],
) -> Dict[str, Any]:
    err_count = 0
    seen_errors: Set[Tuple[str, str]] = set()
    sum_count = 0
    truncated_count = 0
    placeholder_hits = 0
    stale_hits = 0
    future_date_hits = 0

    stale_year_set = set(stale_years)
    stale_min_year: Optional[float] = min(stale_year_set) if stale_year_set else None
    stale_max_year: Optional[float] = max(stale_year_set) if stale_year_set else None
    stale_year_strs = [(sy, str(sy)) for sy in stale_years]
    stale_formula_res = [
        (sy, str(sy), re.compile(rf'(?:DATE\s*\(\s*{sy}\b|"(?:[^"]*?(?<!\d){sy}(?!\d)[^"]*?)")'))
        for sy in stale_years
    ]
    stale_text_res = [(sy, str(sy), re.compile(rf"(?<!\d){sy}(?!\d)")) for sy in stale_years]
    col_letter_cache: List[str] = [""]

    def _col_letter(ci: int) -> str:
        while len(col_letter_cache) <= ci:
            col_letter_cache.append(get_column_letter(len(col_letter_cache)))
        return col_letter_cache[ci]

    for sname in sheetnames:
        grid_d = d_grids[sname]
        grid_f = f_grids[sname]
        is_sparse_f = isinstance(grid_f, dict)
        max_r_d, max_c_d = _grid_dims(grid_d)
        max_r_f, max_c_f = _grid_dims(grid_f)
        max_r = max(max_r_d, max_r_f)
        max_c = max(max_c_d, max_c_f)
        eq_depreciation = (
            sname == "固定资产折旧测算表（1）"
            and _grid_val(grid_d, 5, 2) == "资产名称"
            and _grid_val(grid_d, 5, 5) == "审定原值"
        )
        row_header_cache: Dict[int, bool] = {}
        additive_maps_by_col: Dict[int, Tuple[Dict[int, Set[int]], Dict[int, List[int]]]] = {}

        f_by_row: Dict[int, Dict[int, str]] = {}
        f_row_max_col: Dict[int, int] = {}
        if is_sparse_f and grid_f:
            for (fr, fc), fval in grid_f.items():
                f_by_row.setdefault(fr, {})[fc] = fval
                if fc > f_row_max_col.get(fr, 0):
                    f_row_max_col[fr] = fc

        # calamine 行尾常带大量 None 占位；先算出每行有效长度，扫描时跳过尾部空白列
        d_row_lens: List[int] = [0] * (max_r_d + 1)
        for ri, row_d in enumerate(grid_d, start=1):
            ln = len(row_d)
            while ln and row_d[ln - 1] is None:
                ln -= 1
            d_row_lens[ri] = ln

        last_substantive_row = 0
        row_has_substantive: Optional[List[bool]] = None

        for r in range(1, max_r + 1):
            rd = grid_d[r - 1] if r - 1 < max_r_d else []
            rd_len = d_row_lens[r] if r <= max_r_d else 0
            if is_sparse_f:
                rf_map = f_by_row.get(r)
                if rd_len == 0 and not rf_map:
                    continue
                if rf_map:
                    if f_row_max_col.get(r, 0) > rd_len:
                        col_iter = sorted(set(range(1, rd_len + 1)) | set(rf_map.keys()))
                    else:
                        col_iter = range(1, rd_len + 1)
                else:
                    col_iter = range(1, rd_len + 1)
            else:
                rf = grid_f[r - 1] if r - 1 < max_r_f else []
                col_iter = range(1, max(rd_len, len(rf)) + 1)

            for c in col_iter:
                val_d = rd[c - 1] if c - 1 < rd_len else None
                if is_sparse_f:
                    val_f = rf_map.get(c) if rf_map else None
                else:
                    val_f = rf[c - 1] if c - 1 < len(rf) else None
                if val_d is None and val_f is None:
                    continue

                coord: Optional[str] = None
                if val_f is None:
                    ft = None
                elif is_sparse_f:
                    ft = val_f  # 稀疏公式表内非空值必为公式文本
                else:
                    ft = formula_text(val_f)

                # 2. Excel 错误值扫描（先做 O(1) 字符检查，避免无 '#' 公式跑 regex）
                is_err = False
                err_txt = ""
                err_source = ""
                if isinstance(val_d, str) and "#" in val_d:
                    up_d = val_d.strip().upper()
                    if up_d in ERROR_TOKENS:
                        is_err = True
                        err_txt = up_d
                        err_source = "cached_value"
                if not is_err and ft is not None and "#" in ft:
                    unquoted_e = (
                        EXCEL_FORMULA_QUOTED_RE.sub("", ft)
                        if ("'" in ft or '"' in ft)
                        else ft
                    )
                    m_err = EXCEL_ERR_IN_FORMULA_RE.search(unquoted_e)
                    if m_err:
                        is_err = True
                        err_txt = m_err.group(0).upper()
                        err_source = "formula_text"
                if is_err:
                    coord = coord or f"{_col_letter(c)}{r}"
                    if (sname, coord) not in seen_errors:
                        seen_errors.add((sname, coord))
                        err_count += 1
                        failures.append(
                            {
                                "type": "excel_error",
                                "sheet": sname,
                                "cell": coord,
                                "location": f"{sname}!{coord}",
                                "errorValue": err_txt,
                                "errorSource": err_source,
                                "message": f"{sname}!{coord} 存在 Excel 错误值 {err_txt}",
                            }
                        )

                # 3. SUM / SUBTOTAL 截断检查（FAIL-011；聚合多参数 SUM 同一列全部覆盖行，消除财报跳行小计误报）
                if ft is not None and not _is_reconciliation_sum_formula(ft):
                    upper_ft = ft.upper()
                    if "SUM(" in upper_ft or "SUBTOTAL(" in upper_ft:
                        unquoted = re.sub(r'"(?:[^"]|"")*"', "", ft) if '"' in ft else ft
                        # 先收集本公式同列所有显式引用的行号（含单个单元格与区间）
                        covered_by_col: Dict[int, Set[int]] = {}
                        for sm in SUM_SINGLE_REF_RE.finditer(unquoted):
                            sc = _col_letter_to_idx_fast(sm.group(1))
                            covered_by_col.setdefault(sc, set()).add(int(sm.group(2)))
                        ranges_by_col: Dict[int, List[Tuple[str, int, int]]] = {}
                        for m in SUM_RANGE_RE.finditer(unquoted):
                            prefix_ctx = unquoted[max(0, m.start() - 1):m.start()]
                            if prefix_ctx == "!":
                                continue
                            m1 = CELL_COORD_RE.match(m.group(1))
                            m2 = CELL_COORD_RE.match(m.group(2))
                            if not m1 or not m2:
                                continue
                            cl1 = m1.group(1).upper()
                            c1 = _col_letter_to_idx_fast(cl1)
                            c2 = _col_letter_to_idx_fast(m2.group(1).upper())
                            r1 = int(m1.group(2))
                            r2 = int(m2.group(2))
                            if c1 != c2:
                                continue
                            lo_r, hi_r = min(r1, r2), max(r1, r2)
                            ranges_by_col.setdefault(c1, []).append((cl1, lo_r, hi_r))
                            cov = covered_by_col.setdefault(c1, set())
                            for rr in range(lo_r, hi_r + 1):
                                cov.add(rr)

                        for target_col, rlist in ranges_by_col.items():
                            sum_count += len(rlist)
                            cov_rows = covered_by_col[target_col]
                            max_cov_r = max(cov_rows)
                            min_cov_r = min(cov_rows)
                            # 仅以该列被覆盖的最末行向外扫描未覆盖连续数据行（跳过多参数显式挑选的跳行小计）
                            cl_lbl = rlist[-1][0]
                            rep_lo, rep_hi = rlist[-1][1], rlist[-1][2]
                            missed_rows: List[int] = []
                            if r > max_cov_r:
                                # EQ 的折旧总计应覆盖第 6 行起的资产，包括首段及分段 SUM 之间的明细。
                                if (eq_depreciation and c == target_col and c in (5, 6, 10, 15, 16, 17, 18, 19)
                                        and _grid_val(grid_d, r, 1) == "合计"):
                                    included = _parse_pure_positive_additive_same_col(ft, sname, c)
                                    if included:
                                        missed_rows.extend(
                                            i for i in range(6, max_cov_r)
                                            if i not in included
                                            and (_grid_val(grid_d, i, 2) or _grid_val(grid_f, i, 2))
                                            and _has_numeric_or_detail_formula(grid_d, grid_f, i, c)
                                        )
                                for scan_r in range(max_cov_r + 1, r):
                                    if scan_r in cov_rows:
                                        continue
                                    if _is_row_section_break(grid_d, grid_f, scan_r, target_col, max_c, row_header_cache):
                                        break
                                    if c == target_col and _has_numeric_or_detail_formula(grid_d, grid_f, scan_r, target_col):
                                        maps = additive_maps_by_col.get(target_col)
                                        if maps is None:
                                            maps = _build_positive_additive_maps(
                                                grid_f, is_sparse_f, f_by_row, sname, target_col
                                            )
                                            additive_maps_by_col[target_col] = maps
                                        if _is_covered_by_child_sum(scan_r, cov_rows, maps[0]):
                                            continue
                                        if _is_explicit_plus_term_in_covered(
                                            scan_r, target_col, cov_rows, sname, grid_f, is_sparse_f, f_by_row
                                        ):
                                            continue
                                    if c == target_col and _is_reconciled_control_row(
                                        scan_r, r, c, sname, grid_f, is_sparse_f, f_by_row
                                    ):
                                        break
                                    if _is_semantic_section_break(grid_d, grid_f, r, scan_r, max_cov_r):
                                        break
                                    if _has_numeric_or_detail_formula(grid_d, grid_f, scan_r, target_col):
                                        candidate_ft = _get_formula_text_at(
                                            grid_f, is_sparse_f, f_by_row, scan_r, target_col
                                        )
                                        if candidate_ft is not None and (
                                            _cell_depends_on_same_sheet(
                                                (scan_r, target_col),
                                                (r, c),
                                                sname,
                                                grid_f,
                                                is_sparse_f,
                                                f_by_row,
                                            )
                                            or _is_sumif_subset_of_covered(
                                                candidate_ft, target_col, cov_rows
                                            )
                                        ):
                                            continue
                                        if c == target_col:
                                            maps = additive_maps_by_col.get(target_col)
                                            if maps is None:
                                                maps = _build_positive_additive_maps(
                                                    grid_f, is_sparse_f, f_by_row, sname, target_col
                                                )
                                                additive_maps_by_col[target_col] = maps
                                            if _is_strict_nonoverlap_sibling(
                                                scan_r, r, cov_rows, maps[0], maps[1]
                                            ):
                                                continue
                                        missed_rows.append(scan_r)
                            elif r < min_cov_r:
                                for scan_r in range(max_cov_r + 1, max_r + 1):
                                    if scan_r in cov_rows:
                                        continue
                                    if _is_row_section_break(grid_d, grid_f, scan_r, target_col, max_c, row_header_cache):
                                        break
                                    if c == target_col and _has_numeric_or_detail_formula(grid_d, grid_f, scan_r, target_col):
                                        maps = additive_maps_by_col.get(target_col)
                                        if maps is None:
                                            maps = _build_positive_additive_maps(
                                                grid_f, is_sparse_f, f_by_row, sname, target_col
                                            )
                                            additive_maps_by_col[target_col] = maps
                                        if _is_covered_by_child_sum(scan_r, cov_rows, maps[0]):
                                            continue
                                        if _is_explicit_plus_term_in_covered(
                                            scan_r, target_col, cov_rows, sname, grid_f, is_sparse_f, f_by_row
                                        ):
                                            continue
                                    if c == target_col and _is_reconciled_control_row(
                                        scan_r, r, c, sname, grid_f, is_sparse_f, f_by_row
                                    ):
                                        break
                                    if _is_semantic_section_break(grid_d, grid_f, r, scan_r, max_cov_r):
                                        break
                                    if _has_numeric_or_detail_formula(grid_d, grid_f, scan_r, target_col):
                                        candidate_ft = _get_formula_text_at(
                                            grid_f, is_sparse_f, f_by_row, scan_r, target_col
                                        )
                                        if candidate_ft is not None and (
                                            _cell_depends_on_same_sheet(
                                                (scan_r, target_col),
                                                (r, c),
                                                sname,
                                                grid_f,
                                                is_sparse_f,
                                                f_by_row,
                                            )
                                            or _is_sumif_subset_of_covered(
                                                candidate_ft, target_col, cov_rows
                                            )
                                        ):
                                            break
                                        if c == target_col:
                                            maps = additive_maps_by_col.get(target_col)
                                            if maps is None:
                                                maps = _build_positive_additive_maps(
                                                    grid_f, is_sparse_f, f_by_row, sname, target_col
                                                )
                                                additive_maps_by_col[target_col] = maps
                                            if _is_strict_nonoverlap_sibling(
                                                scan_r, r, cov_rows, maps[0], maps[1]
                                            ):
                                                break
                                        missed_rows.append(scan_r)
                                    else:
                                        break
                            if missed_rows:
                                coord = coord or f"{_col_letter(c)}{r}"
                                truncated_count += 1
                                last_data_row = max(missed_rows)
                                failures.append(
                                    {
                                        "type": "sum_range_truncated",
                                        "sheet": sname,
                                        "cell": coord,
                                        "location": f"{sname}!{coord}",
                                        "formula": ft,
                                        "sumRange": f"{cl_lbl}{rep_lo}:{cl_lbl}{rep_hi}",
                                        "lastDataRow": last_data_row,
                                        "missedRows": missed_rows,
                                        "message": (
                                            f"{sname}!{coord} 公式 {ft} 未覆盖 {len(missed_rows)} 行明细，首个漏计行为第 {missed_rows[0]} 行"
                                            if missed_rows[0] < max_cov_r else
                                            f"{sname}!{coord} 公式 {ft} 仅覆盖至第 {max_cov_r} 行，漏计下方连续数据行（末行第 {last_data_row} 行）"
                                        ),
                                    }
                                )

                # 4. 占位符 / 硬编码旧年份 / 空白区未来日期扫描
                raw_val = val_d if val_d is not None else (None if ft is not None else val_f)
                if not allow_placeholders and isinstance(raw_val, str) and raw_val:
                    if PLACEHOLDER_PREFILTER_RE.search(raw_val):
                        txt = raw_val.strip()
                        for label, pat in PLACEHOLDER_PATTERNS:
                            if pat.search(txt):
                                coord = coord or f"{_col_letter(c)}{r}"
                                placeholder_hits += 1
                                failures.append(
                                    {
                                        "type": "placeholder_residual",
                                        "sheet": sname,
                                        "cell": coord,
                                        "location": f"{sname}!{coord}",
                                        "pattern": label,
                                        "value": txt[:80],
                                        "message": f"{sname}!{coord} 残留模板占位符（{label}）：{txt[:40]}",
                                    }
                                )
                                break

                if stale_years:
                    hit_year: Optional[int] = None
                    if ft is not None:
                        for sy, sy_s, pat_f in stale_formula_res:
                            if sy_s in ft and pat_f.search(ft):
                                hit_year = sy
                                break
                    else:
                        if isinstance(val_d, (datetime.datetime, datetime.date)):
                            if val_d.year in stale_year_set:
                                hit_year = val_d.year
                        elif isinstance(raw_val, (int, float)) and not isinstance(raw_val, bool):
                            if (
                                stale_min_year is not None
                                and stale_min_year <= raw_val <= stale_max_year
                                and raw_val == int(raw_val)
                            ):
                                iv = int(raw_val)
                                if iv in stale_year_set:
                                    hit_year = iv
                        elif isinstance(raw_val, str) and raw_val.strip():
                            # 年份字符串预筛：绝大多数文本/公式不含旧年份，直接跳过日期解析与正则
                            if len(stale_year_strs) == 1:
                                has_year_text = stale_year_strs[0][1] in raw_val
                            else:
                                has_year_text = any(sy_s in raw_val for _, sy_s in stale_year_strs)
                            if has_year_text:
                                d_parsed = parse_value_date(val_d)
                                if d_parsed is not None and d_parsed.year in stale_year_set:
                                    hit_year = d_parsed.year
                                else:
                                    for sy, sy_s, pat_t in stale_text_res:
                                        if sy_s in raw_val and pat_t.search(raw_val):
                                            hit_year = sy
                                            break
                    if hit_year is not None:
                        coord = coord or f"{_col_letter(c)}{r}"
                        stale_hits += 1
                        failures.append(
                            {
                                "type": "stale_year_residual",
                                "sheet": sname,
                                "cell": coord,
                                "location": f"{sname}!{coord}",
                                "staleYear": hit_year,
                                "value": str(raw_val if raw_val is not None else ft)[:80],
                                "message": f"{sname}!{coord} 存在硬编码旧年份 {hit_year} 残留",
                            }
                        )

                if cutoff_date is not None:
                    d_val = None
                    if isinstance(val_d, (datetime.datetime, datetime.date)) or (
                        isinstance(val_d, str)
                        and val_d
                        and (val_d[0].isdigit() or val_d[0].isspace())
                    ):
                        d_val = parse_value_date(val_d)
                    if d_val is not None and d_val > cutoff_date:
                        coord = coord or f"{_col_letter(c)}{r}"
                        if row_has_substantive is None:
                            row_has_substantive, last_substantive_row = _compute_row_substantive(
                                grid_d, grid_f, f_by_row, is_sparse_f, max_r, max_r_d, max_r_f, d_row_lens
                            )
                        if r > last_substantive_row or not row_has_substantive[r]:
                            future_date_hits += 1
                            failures.append(
                                {
                                    "type": "blank_zone_future_date",
                                    "sheet": sname,
                                    "cell": coord,
                                    "location": f"{sname}!{coord}",
                                    "date": d_val.isoformat(),
                                    "cutoff": cutoff_date.isoformat(),
                                    "message": f"{sname}!{coord} 空白区误拖入基准日({cutoff_date.isoformat()})之后的未来日期 {d_val.isoformat()}",
                                }
                            )
                        else:
                            warnings.append(
                                {
                                    "type": "future_date_in_data_row",
                                    "sheet": sname,
                                    "cell": coord,
                                    "location": f"{sname}!{coord}",
                                    "date": d_val.isoformat(),
                                    "cutoff": cutoff_date.isoformat(),
                                    "message": f"{sname}!{coord} 数据行存在基准日({cutoff_date.isoformat()})之后日期 {d_val.isoformat()}（请确认是否属期后业务）",
                                }
                            )

    return {
        "excelErrors": {"checked": True, "passed": err_count == 0, "errorCount": err_count},
        "sumRanges": {"checked": True, "passed": truncated_count == 0, "sumFormulaCount": sum_count, "truncatedCount": truncated_count},
        "placeholders": {"checked": not allow_placeholders, "passed": placeholder_hits == 0, "hitCount": placeholder_hits},
        "staleYear": {"checked": len(stale_years) > 0, "passed": stale_hits == 0, "years": stale_years, "hitCount": stale_hits},
        "cutoffTrailingDates": {
            "checked": cutoff_date is not None,
            "passed": future_date_hits == 0,
            "cutoff": cutoff_date.isoformat() if cutoff_date else None,
            "hitCount": future_date_hits,
        },
    }


# ---------------- 5. Tieout JSON 精确到分核平 ----------------


def eval_tieout_ref(d_grids: Dict[str, List[List[Any]]], ref: Any, default_sheet: Optional[str] = None) -> Tuple[Optional[Decimal], str, Optional[str]]:
    if isinstance(ref, (int, float, Decimal)) or (isinstance(ref, str) and "!" not in ref and not re.match(r"^[A-Za-z]{1,3}\d+(?::[A-Za-z]{1,3}\d+)?$", ref.strip())):
        d = parse_decimal_exact(ref)
        if d is not None:
            return quantize_cent(d), str(d), None

    sheet_name = default_sheet
    coord_spec = None
    cells_list = None

    if isinstance(ref, str):
        s = ref.strip()
        if "!" in s:
            sheet_name, coord_spec = s.split("!", 1)
            sheet_name = sheet_name.strip().strip("'\"")
        else:
            coord_spec = s
    elif isinstance(ref, dict):
        sheet_name = ref.get("sheet", default_sheet)
        if "cells" in ref:
            cells_list = ref["cells"]
        elif "range" in ref:
            coord_spec = ref["range"]
        elif "cell" in ref:
            coord_spec = ref["cell"]
        elif "target" in ref:
            return eval_tieout_ref(d_grids, ref["target"], default_sheet=sheet_name)
        elif "expected" in ref:
            d = parse_decimal_exact(ref["expected"])
            return (quantize_cent(d), str(d), None) if d is not None else (None, str(ref), "expected 值无法解析")
    else:
        return None, str(ref), "无法识别的引用结构"

    if cells_list is not None:
        total = Decimal("0.00")
        for sub in cells_list:
            v, _, err = eval_tieout_ref(d_grids, sub, default_sheet=sheet_name)
            if err:
                return None, str(cells_list), err
            total += v or Decimal("0.00")
        return quantize_cent(total), f"sum({len(cells_list)} cells)", None

    if not sheet_name or sheet_name not in d_grids:
        return None, f"{sheet_name}!{coord_spec}", f"找不到工作表：{sheet_name}"
    grid = d_grids[sheet_name]
    coord_spec = str(coord_spec or "").strip().replace("$", "")

    if ":" in coord_spec:
        m = SUM_RANGE_RE.match(coord_spec)
        if not m:
            return None, f"{sheet_name}!{coord_spec}", f"非法区域引用：{coord_spec}"
        m1 = CELL_COORD_RE.match(m.group(1))
        m2 = CELL_COORD_RE.match(m.group(2))
        assert m1 and m2
        c1, r1 = column_index_from_string(m1.group(1).upper()), int(m1.group(2))
        c2, r2 = column_index_from_string(m2.group(1).upper()), int(m2.group(2))
        total = Decimal("0.00")
        for r in range(min(r1, r2), max(r1, r2) + 1):
            for c in range(min(c1, c2), max(c1, c2) + 1):
                raw_v = _grid_val(grid, r, c)
                if raw_v is None or str(raw_v).strip() == "":
                    continue
                d = parse_decimal_exact(raw_v)
                if d is None:
                    return None, f"{sheet_name}!{coord_spec}", f"{sheet_name}!{get_column_letter(c)}{r} 值为 {raw_v!r}，无法按数字求平"
                total += d
        return quantize_cent(total), f"{sheet_name}!{coord_spec}", None

    m_single = CELL_COORD_RE.match(coord_spec)
    if not m_single:
        return None, f"{sheet_name}!{coord_spec}", f"非法单元格引用：{coord_spec}"
    col_i = column_index_from_string(m_single.group(1).upper())
    row_i = int(m_single.group(2))
    raw_v = _grid_val(grid, row_i, col_i)
    d = parse_decimal_exact(raw_v)
    if d is None:
        return None, f"{sheet_name}!{coord_spec}", f"{sheet_name}!{coord_spec} 值为 {raw_v!r}（空或非数字，无法勾平）"
    return quantize_cent(d), f"{sheet_name}!{coord_spec}", None


def check_tieout(
    d_grids: Dict[str, List[List[Any]]],
    tieout_path: Path,
    failures: List[Dict[str, Any]],
) -> Dict[str, Any]:
    import json

    raw = json.loads(tieout_path.read_text(encoding="utf-8"))
    rules = raw if isinstance(raw, list) else (raw.get("checks") or raw.get("rules") or [])
    fail_cnt = 0

    for idx, rule in enumerate(rules):
        name = rule.get("name") or f"tieout_rule_{idx + 1}"
        tol_raw = rule.get("tolerance", "0.00")
        tol = quantize_cent(parse_decimal_exact(tol_raw) or Decimal("0.00"))
        default_sheet = rule.get("sheet")

        if "terms" in rule:
            total = Decimal("0.00")
            err_msg = None
            for term in rule["terms"]:
                sign = Decimal(str(term.get("sign", 1)))
                val, _, err = eval_tieout_ref(d_grids, term, default_sheet=default_sheet)
                if err:
                    err_msg = err
                    break
                total += sign * (val or Decimal("0.00"))
            exp_val = quantize_cent(parse_decimal_exact(rule.get("expected", "0.00")) or Decimal("0.00"))
            if err_msg:
                fail_cnt += 1
                failures.append({"type": "tieout_error", "name": name, "location": name, "message": err_msg})
                continue
            diff = quantize_cent(total - exp_val)
            if abs(diff) > tol:
                fail_cnt += 1
                failures.append(
                    {
                        "type": "tieout_mismatch",
                        "name": name,
                        "location": name,
                        "actual": str(quantize_cent(total)),
                        "expected": str(exp_val),
                        "diff": str(diff),
                        "tolerance": str(tol),
                        "message": f"勾平校验「{name}」未平：实际 {quantize_cent(total)} != 预期 {exp_val}，差额 {diff}",
                    }
                )
            continue

        left_spec = rule.get("left")
        right_spec = rule.get("right")
        if left_spec is None:
            left_spec = {k: rule[k] for k in ("sheet", "cell", "range", "target", "cells") if k in rule}
        if right_spec is None and "expected" in rule:
            right_spec = rule["expected"]

        l_val, l_lbl, l_err = eval_tieout_ref(d_grids, left_spec, default_sheet=default_sheet)
        r_val, r_lbl, r_err = eval_tieout_ref(d_grids, right_spec, default_sheet=default_sheet)
        if l_err or r_err or l_val is None or r_val is None:
            fail_cnt += 1
            failures.append(
                {
                    "type": "tieout_error",
                    "name": name,
                    "location": l_lbl,
                    "message": l_err or r_err or "勾平比对读取失败",
                }
            )
            continue
        diff = quantize_cent(l_val - r_val)
        if abs(diff) > tol:
            fail_cnt += 1
            failures.append(
                {
                    "type": "tieout_mismatch",
                    "name": name,
                    "location": f"{l_lbl} vs {r_lbl}",
                    "leftValue": str(l_val),
                    "rightValue": str(r_val),
                    "diff": str(diff),
                    "tolerance": str(tol),
                    "message": f"勾平校验「{name}」未平：{l_lbl}({l_val}) != {r_lbl}({r_val})，差额 {diff}",
                }
            )

    return {
        "checked": True,
        "passed": fail_cnt == 0,
        "ruleCount": len(rules),
        "failureCount": fail_cnt,
    }


def _recalc_with_excel(del_path: Path) -> Tuple[bool, str]:
    import subprocess

    if _excel_daemon_enabled():
        try:
            client = _load_excel_daemon_client()
            if client is not None:
                code, payload = client.run_recalc(str(del_path.resolve()), skip_formula_audit=False)
                if code == 0:
                    return True, "ok"
                if code == 1:
                    return False, _daemon_failure_detail(payload, "recalc")
        except Exception:
            pass

    if not EXCEL_BATCH_PS1.exists():
        return False, f"找不到重算脚本：{EXCEL_BATCH_PS1}"
    proc = subprocess.run(
        [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(EXCEL_BATCH_PS1),
            "-Action",
            "recalc",
            "-WorkbookPath",
            str(del_path.resolve()),
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="ignore",
        timeout=180,
    )
    if proc.returncode != 0:
        detail = (proc.stdout or proc.stderr or "").strip()[:400]
        return False, detail or f"recalc 返回非零退出码 {proc.returncode}"
    return True, "ok"


# ---------------- CLI 主流程 ----------------


def _parse_stale_years(raw_list: Optional[List[str]]) -> List[int]:
    stale_years: List[int] = []
    if raw_list:
        for item in raw_list:
            for tok in re.split(r"[,，\s]+", str(item).strip()):
                if tok:
                    stale_years.append(int(tok))
    return stale_years


_COL_IDX_CACHE: Dict[str, int] = {}


def _col_letter_to_idx_fast(col_s: str) -> int:
    ci = _COL_IDX_CACHE.get(col_s)
    if ci is None:
        val = 0
        for ch in col_s:
            val = val * 26 + (ord(ch) - 64)
        _COL_IDX_CACHE[col_s] = val
        return val
    return ci


def _recalc_batch_with_excel(paths: List[Path], skip_audit: bool = True) -> Tuple[bool, str]:
    import subprocess

    if not paths:
        return True, "ok"
    if _excel_daemon_enabled():
        try:
            client = _load_excel_daemon_client()
            if client is not None:
                code, payload = client.run_recalc_batch_paths(
                    [p.resolve() for p in paths],
                    skip_formula_audit=skip_audit,
                )
                if code == 0:
                    return True, "ok"
                if code == 1:
                    return False, _daemon_failure_detail(payload, "recalc-batch")
        except Exception:
            pass
    if not EXCEL_BATCH_PS1.exists():
        return False, f"找不到重算脚本：{EXCEL_BATCH_PS1}"
    import tempfile
    import json

    fd, manifest_name = tempfile.mkstemp(prefix="recalc_batch_", suffix=".json")
    manifest_p = Path(manifest_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            json.dump({"workbooks": [str(p.resolve()) for p in paths]}, fh, ensure_ascii=False)
        cmd = [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(EXCEL_BATCH_PS1),
            "-Action",
            "recalc-batch",
            "-ManifestPath",
            str(manifest_p),
        ]
        if skip_audit:
            cmd.append("-SkipFormulaAudit")
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            timeout=max(180, len(paths) * 60),
        )
        if proc.returncode != 0:
            detail = (proc.stdout or proc.stderr or "").strip()[:400]
            return False, detail or f"recalc-batch 返回非零退出码 {proc.returncode}"
        return True, "ok"
    finally:
        try:
            manifest_p.unlink(missing_ok=True)
        except Exception:
            pass


def _load_delivered_fast(del_path: Path) -> Tuple[List[str], Dict[str, List[List[Any]]], Dict[str, Any]]:
    xf = _get_xlsx_fast()
    if xf is not None:
        try:
            sheetnames, d_grids, f_sparse, _ = xf.read_workbook_values_and_sparse(
                del_path, need_formulas=True, trim_trailing_empty=True
            )
            if sheetnames:
                return sheetnames, d_grids, f_sparse
        except Exception:
            pass
    del_names_f, del_f_grids = _load_grids_readonly(del_path, data_only=False)
    del_names_d, del_d_grids = _load_grids_readonly(del_path, data_only=True)
    return (del_names_f if del_names_f else del_names_d), del_d_grids, del_f_grids


_GROUP_PIPELINE_MIN_XML_BYTES = 5 * 1024 * 1024
_GROUP_PIPELINE_MIN_SHEETS = 32
_GROUP_PIPELINE_MAX_SHEET_BYTES = 4 * 1024 * 1024


def _read_scan_group_worker(task: Tuple[str, List[str], List[int], Optional[str], bool]) -> Dict[str, Any]:
    """并行验收 worker：单进程内完成一组工作表的 calamine 读值、XML 公式解析与扫描。"""
    import zipfile

    path_s, group_names, stale_years, cutoff_iso, allow_placeholders = task
    path = Path(path_s)
    xf = _get_xlsx_fast()
    if xf is None or getattr(xf, "CalamineWorkbook", None) is None:
        raise RuntimeError("xlsx_fast/calamine unavailable")
    cwb = xf.CalamineWorkbook.from_path(str(path))
    try:
        d_grids: Dict[str, List[List[Any]]] = {}
        for sn in group_names:
            raw_rows = cwb.get_sheet_by_name(sn).to_python(skip_empty_area=False)
            d_grids[sn] = xf._normalize_calamine_grid(raw_rows, trim_trailing_empty=True)
    finally:
        close_fn = getattr(cwb, "close", None)
        if close_fn is not None:
            close_fn()

    f_sparse: Dict[str, Dict[Tuple[int, int], str]] = {sn: {} for sn in group_names}
    with zipfile.ZipFile(path, "r") as zf:
        entries, _ = xf._resolve_sheet_xml_map(zf)
        xml_map = {sn: xp for sn, _state, xp in entries}
        for sn in group_names:
            xp = xml_map.get(sn)
            if not xp:
                continue
            raw = zf.read(xp)
            want_f = (b"<f>" in raw) or (b"<f " in raw)
            want_e = (b't="e"' in raw) or (b"t='e'" in raw)
            if not want_f and not want_e:
                continue
            fm, em, has_arr = xf._extract_formulas_and_errors_from_xml(raw, want_formulas=want_f, want_errors=want_e)
            if has_arr:
                fm = xf._openpyxl_read_sheets_formulas(path, [sn]).get(sn, fm)
            if want_f or has_arr:
                f_sparse[sn] = fm
            if em:
                grid = d_grids[sn]
                for (r1, c1), etxt in em.items():
                    if etxt:
                        xf._ensure_cell_in_grid(grid, r1, c1, etxt)

    failures: List[Dict[str, Any]] = []
    warnings: List[Dict[str, Any]] = []
    cutoff_date = datetime.date.fromisoformat(cutoff_iso) if cutoff_iso else None
    scan_res = scan_delivered_sheets(
        group_names,
        d_grids,
        f_sparse,
        allow_placeholders=allow_placeholders,
        stale_years=stale_years,
        cutoff_date=cutoff_date,
        failures=failures,
        warnings=warnings,
    )
    return {
        "sheets": list(group_names),
        "f_sparse": f_sparse,
        "failures": failures,
        "warnings": warnings,
        "scan": scan_res,
    }


def _try_group_pipeline(
    del_path: Path,
    stale_years: List[int],
    cutoff_date: Optional[datetime.date],
    allow_placeholders: bool,
) -> Optional[
    Tuple[
        List[str],
        Dict[str, Dict[Tuple[int, int], str]],
        Dict[str, Any],
        List[Dict[str, Any]],
        List[Dict[str, Any]],
    ]
]:
    """
    较大底稿（总 XML ≥5MB、工作表 ≥32 且无超大单表）把读值、公式解析、扫描按 LPT 装箱分给若干进程一次完成。
    返回 (sheetnames, f_sparse, scan_checks, scan_failures, scan_warnings)；不满足条件或任何异常返回 None 走原路径。
    """
    import zipfile

    xf = _get_xlsx_fast()
    if xf is None or getattr(xf, "CalamineWorkbook", None) is None:
        return None
    if getattr(xf, "_MP_DISABLED", False) or threading.current_thread() is not threading.main_thread():
        return None
    if del_path.suffix.lower() not in (".xlsx", ".xlsm"):
        return None
    try:
        with zipfile.ZipFile(del_path, "r") as zf:
            entries, _ = xf._resolve_sheet_xml_map(zf)
            if not entries:
                return None
            sizes: Dict[str, int] = {}
            for sn, _state, xp in entries:
                try:
                    sizes[sn] = zf.getinfo(xp).file_size
                except KeyError:
                    sizes[sn] = 0
        total_bytes = sum(sizes.values())
        if total_bytes < _GROUP_PIPELINE_MIN_XML_BYTES:
            return None
        if len(entries) < _GROUP_PIPELINE_MIN_SHEETS:
            return None
        max_sheet_bytes = max(sizes.values()) if sizes else 0
        if max_sheet_bytes > _GROUP_PIPELINE_MAX_SHEET_BYTES:
            return _try_giant_pipeline(del_path, stale_years, cutoff_date, allow_placeholders)
        cwb = xf.CalamineWorkbook.from_path(str(del_path))
        try:
            sheetnames = list(cwb.sheet_names)
        finally:
            close_fn = getattr(cwb, "close", None)
            if close_fn is not None:
                close_fn()
        if len(sheetnames) < 2:
            return None
        env_raw = os.environ.get("XLSX_FAST_WORKERS", "").strip()
        if env_raw:
            try:
                forced_workers = int(env_raw)
            except ValueError:
                forced_workers = 1
            if forced_workers <= 1:
                return None
            workers = min(forced_workers, len(sheetnames))
        elif total_bytes >= 12 * 1024 * 1024:
            workers = xf._resolve_mp_workers(len(sheetnames), total_bytes)
            if workers <= 1:
                return None
            workers = min(workers, len(sheetnames))
        else:
            # 5–12MB 的中等底稿（如 R3）：6 个 worker，避免 12 进程 spawn/import 反噬
            cpu = os.cpu_count() or 1
            workers = max(2, min(6, cpu, len(sheetnames) // 40 or 1))

        # LPT 装箱：大表优先扔进当前 XML 体积最小的组，减小最慢 worker 的解析尾巴
        groups: List[List[str]] = [[] for _ in range(workers)]
        group_bytes = [0] * workers
        for sn in sorted(sheetnames, key=lambda s: sizes.get(s, 0), reverse=True):
            idx = min(range(workers), key=lambda i: (group_bytes[i], i))
            groups[idx].append(sn)
            group_bytes[idx] += sizes.get(sn, 0)
        groups = [g for g in groups if g]
        if len(groups) < 2:
            return None
        cutoff_iso = cutoff_date.isoformat() if cutoff_date else None
        tasks = [
            (str(del_path), g, list(stale_years), cutoff_iso, bool(allow_placeholders))
            for g in groups
        ]
        import concurrent.futures

        with concurrent.futures.ProcessPoolExecutor(max_workers=workers) as ex:
            outs = list(ex.map(_read_scan_group_worker, tasks, chunksize=1))

        ordered_names: List[str] = []
        merged_f: Dict[str, Dict[Tuple[int, int], str]] = {}
        failures_by_sheet: Dict[str, List[Dict[str, Any]]] = {sn: [] for sn in sheetnames}
        warnings_by_sheet: Dict[str, List[Dict[str, Any]]] = {sn: [] for sn in sheetnames}
        err_count = sum_count = trunc_count = ph_count = stale_count = future_count = 0
        for out in outs:
            ordered_names.extend(out["sheets"])
            merged_f.update(out["f_sparse"])
            for item in out["failures"]:
                failures_by_sheet[item["sheet"]].append(item)
            for item in out["warnings"]:
                warnings_by_sheet[item["sheet"]].append(item)
            sc = out["scan"]
            err_count += int(sc["excelErrors"]["errorCount"])
            sum_count += int(sc["sumRanges"]["sumFormulaCount"])
            trunc_count += int(sc["sumRanges"]["truncatedCount"])
            ph_count += int(sc["placeholders"]["hitCount"])
            stale_count += int(sc["staleYear"]["hitCount"])
            future_count += int(sc["cutoffTrailingDates"]["hitCount"])
        if len(ordered_names) != len(sheetnames) or set(ordered_names) != set(sheetnames):
            return None
        scan_failures: List[Dict[str, Any]] = []
        scan_warnings: List[Dict[str, Any]] = []
        for sn in sheetnames:
            scan_failures.extend(failures_by_sheet[sn])
            scan_warnings.extend(warnings_by_sheet[sn])
        scan_checks = {
            "excelErrors": {"checked": True, "passed": err_count == 0, "errorCount": err_count},
            "sumRanges": {
                "checked": True,
                "passed": trunc_count == 0,
                "sumFormulaCount": sum_count,
                "truncatedCount": trunc_count,
            },
            "placeholders": {
                "checked": not allow_placeholders,
                "passed": ph_count == 0,
                "hitCount": ph_count,
            },
            "staleYear": {
                "checked": len(stale_years) > 0,
                "passed": stale_count == 0,
                "years": list(stale_years),
                "hitCount": stale_count,
            },
            "cutoffTrailingDates": {
                "checked": cutoff_date is not None,
                "passed": future_count == 0,
                "cutoff": cutoff_date.isoformat() if cutoff_date else None,
                "hitCount": future_count,
            },
        }
        return sheetnames, merged_f, scan_checks, scan_failures, scan_warnings
    except Exception:
        return None


def _try_giant_pipeline(
    del_path: Path,
    stale_years: List[int],
    cutoff_date: Optional[datetime.date],
    allow_placeholders: bool,
) -> Optional[
    Tuple[
        List[str],
        Dict[str, Dict[Tuple[int, int], str]],
        Dict[str, Any],
        List[Dict[str, Any]],
        List[Dict[str, Any]],
    ]
]:
    """
    含超大单表的底稿（如 R2）：超大表按现有分块器拆给多个 worker 只解析公式/错误，
    普通表按 LPT 装箱交给另一批 worker 一次完成读值+解析+扫描；父进程在 worker 跑时
    读取超大表 calamine 值，合并分块公式后在父进程扫描该表，并按原表序合并结果。
    """
    import zipfile

    xf = _get_xlsx_fast()
    if xf is None or getattr(xf, "CalamineWorkbook", None) is None:
        return None
    if threading.current_thread() is not threading.main_thread():
        return None
    if getattr(xf, "_MP_DISABLED", False):
        return None
    if del_path.suffix.lower() not in (".xlsx", ".xlsm"):
        return None
    cwb = None
    ex = None
    try:
        with zipfile.ZipFile(del_path, "r") as zf:
            entries, _ = xf._resolve_sheet_xml_map(zf)
            if not entries:
                return None
            xml_map = {sn: xp for sn, _state, xp in entries}
            sizes: Dict[str, int] = {}
            for sn, xp in xml_map.items():
                try:
                    sizes[sn] = zf.getinfo(xp).file_size
                except KeyError:
                    sizes[sn] = 0
            total_bytes = sum(sizes.values())
            if total_bytes < _GROUP_PIPELINE_MIN_XML_BYTES:
                return None
            max_sheet_bytes = max(sizes.values()) if sizes else 0
            if max_sheet_bytes <= _GROUP_PIPELINE_MAX_SHEET_BYTES:
                return None

            cwb = xf.CalamineWorkbook.from_path(str(del_path))
            sheetnames = list(cwb.sheet_names)
            giant_names = [sn for sn in sheetnames if sizes.get(sn, 0) > _GROUP_PIPELINE_MAX_SHEET_BYTES]
            if not giant_names:
                return None
            giant_set = set(giant_names)
            regular_names = [sn for sn in sheetnames if sn not in giant_set]

            chunk_tasks: List[Tuple[str, int, bytes, bool, bool, Optional[List[Tuple[int, int, str, str]]]]] = []
            for sn in giant_names:
                xp = xml_map.get(sn)
                if not xp:
                    return None
                raw = zf.read(xp)
                if b't="array"' in raw or b"t='array'" in raw:
                    # 数组公式工作簿交给原路径的 openpyxl 回退，保证与旧行为一致
                    return None
                split = xf._split_sheet_xml_chunks(raw)
                if split is None:
                    return None
                masters, chunks = split
                want_f = (b"<f>" in raw) or (b"<f " in raw)
                want_e = (b't="e"' in raw) or (b"t='e'" in raw)
                for cid, chunk_raw in enumerate(chunks):
                    chunk_tasks.append((sn, cid, chunk_raw, want_f, want_e, masters))
            if not chunk_tasks:
                return None

        env_raw = os.environ.get("XLSX_FAST_WORKERS", "").strip()
        if env_raw:
            try:
                env_workers = int(env_raw)
            except ValueError:
                env_workers = 1
            if env_workers <= 1:
                return None
            desired_workers = env_workers
        else:
            desired_workers = max(4, min(12, os.cpu_count() or 4))

        groups: List[List[str]] = []
        if regular_names:
            reg_workers = max(1, desired_workers - len(chunk_tasks))
            reg_workers = min(reg_workers, len(regular_names))
            groups = [[] for _ in range(reg_workers)]
            group_bytes = [0] * reg_workers
            for sn in sorted(regular_names, key=lambda s: sizes.get(s, 0), reverse=True):
                idx = min(range(reg_workers), key=lambda i: (group_bytes[i], i))
                groups[idx].append(sn)
                group_bytes[idx] += sizes.get(sn, 0)
            groups = [g for g in groups if g]
        total_tasks = len(chunk_tasks) + len(groups)
        pool_workers = min(desired_workers, total_tasks)
        if pool_workers < 1:
            return None

        cutoff_iso = cutoff_date.isoformat() if cutoff_date else None
        import concurrent.futures

        ex = concurrent.futures.ProcessPoolExecutor(max_workers=pool_workers)
        chunk_futures = {
            ex.submit(xf._read_sheet_worker, t): (t[0], t[1]) for t in chunk_tasks
        }
        group_futures = [
            ex.submit(
                _read_scan_group_worker,
                (str(del_path), g, list(stale_years), cutoff_iso, bool(allow_placeholders)),
            )
            for g in groups
        ]

        # 父进程读超大表值，与 worker 的 XML 解析/普通表扫描并行
        giant_grids: Dict[str, List[List[Any]]] = {}
        try:
            for sn in giant_names:
                raw_rows = cwb.get_sheet_by_name(sn).to_python(skip_empty_area=False)
                giant_grids[sn] = xf._normalize_calamine_grid(raw_rows, trim_trailing_empty=True)
        finally:
            close_fn = getattr(cwb, "close", None)
            if close_fn is not None:
                close_fn()
            cwb = None

        # 先收齐超大表分块；executor 保持存活，普通表 worker 继续跑
        chunk_results: Dict[str, List[Tuple[int, Dict[Tuple[int, int], str], Dict[Tuple[int, int], str], bool]]] = {
            sn: [] for sn in giant_names
        }
        for fut, (sn, cid) in chunk_futures.items():
            res_sn, res_cid, fm, em, has_arr = fut.result()
            if res_sn != sn or int(res_cid) != int(cid) or has_arr:
                return None
            chunk_results[sn].append((int(cid), fm, em, has_arr))

        # 在父进程合并并扫描超大表；普通表 worker 此时仍在并行执行
        merged_f: Dict[str, Dict[Tuple[int, int], str]] = {}
        failures_by_sheet: Dict[str, List[Dict[str, Any]]] = {sn: [] for sn in sheetnames}
        warnings_by_sheet: Dict[str, List[Dict[str, Any]]] = {sn: [] for sn in sheetnames}
        err_count = sum_count = trunc_count = ph_count = stale_count = future_count = 0

        # 合并超大表分块公式/错误并扫描
        for sn in giant_names:
            chunks_sorted = sorted(chunk_results[sn], key=lambda item: item[0])
            if [item[0] for item in chunks_sorted] != list(range(len(chunks_sorted))):
                return None
            fm: Dict[Tuple[int, int], str] = {}
            em: Dict[Tuple[int, int], str] = {}
            for _cid, fm_part, em_part, _has_arr in chunks_sorted:
                fm.update(fm_part)
                em.update(em_part)
            merged_f[sn] = fm
            grid = giant_grids[sn]
            for (r1, c1), etxt in em.items():
                if etxt:
                    xf._ensure_cell_in_grid(grid, r1, c1, etxt)
            giant_failures: List[Dict[str, Any]] = []
            giant_warnings: List[Dict[str, Any]] = []
            giant_scan = scan_delivered_sheets(
                [sn],
                {sn: grid},
                {sn: fm},
                allow_placeholders=bool(allow_placeholders),
                stale_years=list(stale_years),
                cutoff_date=cutoff_date,
                failures=giant_failures,
                warnings=giant_warnings,
            )
            failures_by_sheet[sn].extend(giant_failures)
            warnings_by_sheet[sn].extend(giant_warnings)
            err_count += int(giant_scan["excelErrors"]["errorCount"])
            sum_count += int(giant_scan["sumRanges"]["sumFormulaCount"])
            trunc_count += int(giant_scan["sumRanges"]["truncatedCount"])
            ph_count += int(giant_scan["placeholders"]["hitCount"])
            stale_count += int(giant_scan["staleYear"]["hitCount"])
            future_count += int(giant_scan["cutoffTrailingDates"]["hitCount"])

        ordered_names = list(giant_names)
        for fut in group_futures:
            out = fut.result()
            ordered_names.extend(out["sheets"])
            merged_f.update(out["f_sparse"])
            for item in out["failures"]:
                failures_by_sheet[item["sheet"]].append(item)
            for item in out["warnings"]:
                warnings_by_sheet[item["sheet"]].append(item)
            sc = out["scan"]
            err_count += int(sc["excelErrors"]["errorCount"])
            sum_count += int(sc["sumRanges"]["sumFormulaCount"])
            trunc_count += int(sc["sumRanges"]["truncatedCount"])
            ph_count += int(sc["placeholders"]["hitCount"])
            stale_count += int(sc["staleYear"]["hitCount"])
            future_count += int(sc["cutoffTrailingDates"]["hitCount"])
        if len(ordered_names) != len(sheetnames) or set(ordered_names) != set(sheetnames):
            return None
        scan_failures: List[Dict[str, Any]] = []
        scan_warnings: List[Dict[str, Any]] = []
        for sn in sheetnames:
            scan_failures.extend(failures_by_sheet[sn])
            scan_warnings.extend(warnings_by_sheet[sn])
        scan_checks = {
            "excelErrors": {"checked": True, "passed": err_count == 0, "errorCount": err_count},
            "sumRanges": {
                "checked": True,
                "passed": trunc_count == 0,
                "sumFormulaCount": sum_count,
                "truncatedCount": trunc_count,
            },
            "placeholders": {
                "checked": not allow_placeholders,
                "passed": ph_count == 0,
                "hitCount": ph_count,
            },
            "staleYear": {
                "checked": len(stale_years) > 0,
                "passed": stale_count == 0,
                "years": list(stale_years),
                "hitCount": stale_count,
            },
            "cutoffTrailingDates": {
                "checked": cutoff_date is not None,
                "passed": future_count == 0,
                "cutoff": cutoff_date.isoformat() if cutoff_date else None,
                "hitCount": future_count,
            },
        }
        return sheetnames, merged_f, scan_checks, scan_failures, scan_warnings
    except Exception:
        return None
    finally:
        if ex is not None:
            ex.shutdown(wait=True, cancel_futures=True)
        if cwb is not None:
            close_fn = getattr(cwb, "close", None)
            if close_fn is not None:
                close_fn()


def _record_recalc(checks, failures, path, ok, detail):
    """A requested recalc is required evidence, even when cached values look valid."""
    checks["recalc"] = {"checked": True, "passed": ok, "detail": detail}
    if not ok:
        failures.append({"type": "recalc_failed", "location": str(path),
                         "message": f"Excel 重算未确认成功：{detail}"})


def verify_one(
    delivered: str,
    template: Optional[str] = None,
    stale_years: Optional[List[int]] = None,
    cutoff: Optional[str] = None,
    tieout: Optional[str] = None,
    allow_placeholders: bool = False,
    recalc: bool = False,
    cache_dir: Optional[Path] = None,
    *,
    _templates: Optional[_BatchTemplates] = None,
    eq_scans: Optional[str] = None,
    eq_extract: bool = False,
) -> Dict[str, Any]:
    del_path = Path(delivered)
    if not del_path.exists():
        return {
            "passed": False,
            "delivered": str(del_path),
            "checks": {},
            "failures": [{"type": "file_missing", "location": str(del_path), "message": f"交付文件不存在：{del_path}"}],
            "warnings": [],
        }

    tpl_path = Path(template) if template else None
    if tpl_path and not tpl_path.exists():
        return {
            "passed": False,
            "delivered": str(del_path),
            "template": str(tpl_path),
            "checks": {},
            "failures": [{"type": "template_missing", "location": str(tpl_path), "message": f"模板文件不存在：{tpl_path}"}],
            "warnings": [],
        }

    failures: List[Dict[str, Any]] = []
    warnings: List[Dict[str, Any]] = []
    checks: Dict[str, Any] = {}

    if recalc:
        ok_rec, msg_rec = _recalc_with_excel(del_path)
        _record_recalc(checks, failures, del_path, ok_rec, msg_rec)

    cutoff_date: Optional[datetime.date] = datetime.date.fromisoformat(str(cutoff).strip()) if cutoff else None

    # 模板 SHA-256 只计算一次，缓存文件定位与模板公式解析共用同一摘要，避免同一文件重复哈希
    tpl_cache_enabled = (
        (cache_dir if cache_dir is not None else _default_fp_cache_dir()) is not None
    )
    tpl_sha: Optional[str] = None
    snapshot = None
    if tpl_path and tpl_cache_enabled:
        if _templates is not None:
            snapshot = _templates.snapshot(tpl_path)
        # Always hash the exact bytes to be parsed, including on a repeated path.
        if snapshot is not None:
            tpl_sha = hashlib.sha256(snapshot).hexdigest()
        else:
            try:
                tpl_sha = _file_sha256(tpl_path)
            except Exception:
                tpl_sha = None

    # 交付文件与模板是同一物理文件且无模板缓存时，交付公式即模板公式，省去冷路径再读一次模板
    skip_template_load = False
    if tpl_path:
        try:
            if os.path.samefile(del_path, tpl_path):
                tpl_cache_file_probe = _template_cache_file(
                    tpl_path, cache_dir, template_sha=tpl_sha
                )
                if tpl_cache_file_probe is None or not tpl_cache_file_probe.exists():
                    skip_template_load = True
        except Exception:
            skip_template_load = False

    # 命中模板缓存时，把缓存反序列化与交付底稿读取并行；缓存未命中不抢先扫模板，避免冷路径重复读
    tpl_preload_thread: Optional[threading.Thread] = None
    tpl_preload_box: List[Tuple[List[str], Dict[str, List[Any]], bool]] = []
    if tpl_path and not skip_template_load:
        try:
            tpl_cache_file = _template_cache_file(
                tpl_path, cache_dir, template_sha=tpl_sha
            )
        except Exception:
            tpl_cache_file = None
        if tpl_cache_file is not None and tpl_cache_file.exists():
            def _preload_tpl() -> None:
                try:
                    tpl_preload_box.append(
                        _load_template_formulas_map(
                            tpl_path, cache_dir=cache_dir, template_sha=tpl_sha
                        )
                    )
                except Exception:
                    pass

            tpl_preload_thread = threading.Thread(target=_preload_tpl, name="tpl-cache-preload", daemon=True)
            tpl_preload_thread.start()

    pipeline_result = None
    if not tieout and eq_scans is None:
        pipeline_result = _try_group_pipeline(
            del_path,
            stale_years or [],
            cutoff_date,
            bool(allow_placeholders),
        )
    if pipeline_result is not None:
        sheetnames, del_f_grids, pipeline_scan, pipeline_failures, pipeline_warnings = pipeline_result
        del_d_grids: Optional[Dict[str, List[List[Any]]]] = None
    else:
        sheetnames, del_d_grids, del_f_grids = _load_delivered_fast(del_path)
    tpl_preloaded: Optional[Tuple[List[str], Dict[str, List[Any]], bool]] = None
    if tpl_preload_thread is not None:
        tpl_preload_thread.join()
        if tpl_preload_box:
            tpl_preloaded = tpl_preload_box[0]
    elif not skip_template_load and snapshot is not None:
        tpl_preloaded = _templates.load(tpl_sha, snapshot)

    if tpl_path:
        if skip_template_load:
            tpl_formula_count = 0
            for grid in del_f_grids.values():
                if isinstance(grid, dict):
                    tpl_formula_count += len(grid)
                else:
                    for row in grid:
                        for val in row:
                            if formula_text(val) is not None:
                                tpl_formula_count += 1
            checks["formulaPreservation"] = {
                "checked": True,
                "passed": True,
                "templateFormulaCount": tpl_formula_count,
                "failureCount": 0,
                "templateCacheHit": False,
            }
        else:
            checks["formulaPreservation"] = check_template_preservation(
                tpl_path,
                sheetnames,
                del_f_grids,
                failures,
                warnings,
                cache_dir=cache_dir,
                preloaded=tpl_preloaded,
                template_sha=tpl_sha,
            )
    else:
        checks["formulaPreservation"] = {"checked": False, "passed": True, "templateFormulaCount": 0, "failureCount": 0}

    checks["vbaMacro"] = check_vba_preservation(del_path, tpl_path, failures)
    if pipeline_result is not None:
        failures.extend(pipeline_failures)
        warnings.extend(pipeline_warnings)
        checks.update(pipeline_scan)
    else:
        scan_res = scan_delivered_sheets(
            sheetnames,
            del_d_grids,
            del_f_grids,
            allow_placeholders=bool(allow_placeholders),
            stale_years=stale_years or [],
            cutoff_date=cutoff_date,
            failures=failures,
            warnings=warnings,
        )
        checks.update(scan_res)

    if eq_scans is not None:
        from eq_scans import check_scans

        checks["eqScans"] = check_scans(
            eq_scans, del_d_grids, failures, warnings, extract=eq_extract
        )

    if tieout:
        tieout_path = Path(tieout)
        if not tieout_path.exists():
            failures.append({"type": "tieout_file_missing", "location": str(tieout_path), "message": f"核平文件不存在：{tieout_path}"})
            checks["tieout"] = {"checked": True, "passed": False, "ruleCount": 0, "failureCount": 1}
        else:
            checks["tieout"] = check_tieout(del_d_grids, tieout_path, failures)
    else:
        checks["tieout"] = {"checked": False, "passed": True, "ruleCount": 0, "failureCount": 0}

    return {
        "passed": len(failures) == 0,
        "delivered": str(del_path.resolve()),
        "template": str(tpl_path.resolve()) if tpl_path else None,
        "checks": checks,
        "failures": failures,
        "warnings": warnings,
    }


def run_verify(args: argparse.Namespace) -> Dict[str, Any]:
    cache_dir = Path(args.cache_dir) if getattr(args, "cache_dir", None) else None
    return verify_one(
        delivered=args.delivered,
        template=args.template,
        stale_years=_parse_stale_years(args.stale_year),
        cutoff=args.cutoff,
        tieout=args.tieout,
        eq_scans=getattr(args, "eq_scans", None),
        eq_extract=bool(getattr(args, "eq_extract", False)),
        allow_placeholders=bool(args.allow_placeholders),
        recalc=bool(getattr(args, "recalc", False)),
        cache_dir=cache_dir,
    )


def _verify_batch_error_result(delivered: Any, template: Any, exc: Exception) -> Dict[str, Any]:
    """verify-batch 单 job 异常隔离：返回与正常结果同形的失败对象，不阻断其余文件。"""
    msg = str(exc)
    return {
        "delivered": str(delivered) if delivered is not None else "",
        "template": str(template) if template else None,
        "passed": False,
        "exitCode": 1,
        "error": msg,
        "checks": {},
        "failures": [{"type": "verify_error", "message": msg}],
        "warnings": [],
    }


def _verify_batch_one(
    delivered: str,
    template: Optional[str] = None,
    stale_years: Optional[List[int]] = None,
    cutoff: Optional[str] = None,
    tieout: Optional[str] = None,
    allow_placeholders: bool = False,
    cache_dir: Optional[Path] = None,
    _templates: Optional[_BatchTemplates] = None,
) -> Dict[str, Any]:
    """verify-batch 的单文件入口：缺失路径或读取异常都隔离为 verify_error。"""
    try:
        if not Path(delivered).exists():
            raise FileNotFoundError(f"交付文件不存在：{delivered}")
        return verify_one(
            delivered=delivered,
            template=template,
            stale_years=stale_years,
            cutoff=cutoff,
            tieout=tieout,
            allow_placeholders=bool(allow_placeholders),
            recalc=False,
            cache_dir=cache_dir,
            _templates=_templates,
        )
    except Exception as exc:
        return _verify_batch_error_result(delivered, template, exc)


def _verify_job_worker(job: Dict[str, Any]) -> Dict[str, Any]:
    """verify-batch 的进程池入口：单文件串行验收（禁用内部多进程，避免嵌套开池）。"""
    xf = _get_xlsx_fast()
    if xf is not None and hasattr(xf, "set_mp_disabled"):
        xf.set_mp_disabled(True)
    return _verify_batch_one(**job)


def _load_verify_jobs(args: argparse.Namespace) -> List[Dict[str, Any]]:
    """Validate before opening Excel. Resolve CLI defaults once for all executors."""
    if bool(args.manifest) == bool(args.dir):
        raise ValueError("verify-batch 需要且仅可指定一个 --dir 或 --manifest")
    if args.manifest:
        raw = json.loads(Path(args.manifest).read_text(encoding="utf-8-sig"))
        items = raw.get("jobs") if isinstance(raw, dict) else raw
    else:
        folder = Path(args.dir)
        if not folder.is_dir():
            raise FileNotFoundError(f"找不到目录：{folder}")
        items = [{"delivered": str(fp)} for fp in sorted(folder.iterdir())
                 if fp.is_file() and fp.suffix.lower() in (".xlsx", ".xlsm")
                 and not fp.name.startswith("~$")]
    if not isinstance(items, list) or not items:
        raise ValueError("verify-batch 没有待审核文件，jobs 必须是非空数组")

    jobs = []
    default_years = _parse_stale_years(args.stale_year)
    for index, item in enumerate(items):
        if not isinstance(item, dict):
            raise ValueError(f"jobs[{index}] 必须是对象")
        for key in ("delivered", "template", "cacheDir", "tieout", "cutoff"):
            value = item.get(key)
            if value is None and key != "delivered":
                continue
            if not isinstance(value, str) or not value.strip():
                raise ValueError(f"jobs[{index}].{key} 必须是非空字符串")
        allow = item.get("allowPlaceholders", args.allow_placeholders)
        if not isinstance(allow, bool):
            raise ValueError(f"jobs[{index}].allowPlaceholders 必须是布尔值")
        years = item.get("staleYears", default_years)
        if not isinstance(years, list):
            raise ValueError(f"jobs[{index}].staleYears 必须是数组")
        cache = item.get("cacheDir") or getattr(args, "cache_dir", None)
        jobs.append({
            "delivered": item["delivered"], "template": item.get("template"),
            "stale_years": _parse_stale_years(years),
            "cutoff": item.get("cutoff", args.cutoff), "tieout": item.get("tieout", args.tieout),
            "allow_placeholders": allow, "cache_dir": Path(cache) if cache else None,
        })
    return jobs


def _run_verify_jobs(jobs, workers):
    import concurrent.futures

    templates = _BatchTemplates() if sum(bool(j.get("template")) for j in jobs) > 1 else None

    def run(job):
        return _verify_batch_one(**job, _templates=templates)

    if workers == 1:
        return [run(job) for job in jobs]
    mode = (os.environ.get("AUDIT_VERIFY_BATCH_MODE") or "auto").strip().lower()
    if mode == "auto":
        size = 0
        for job in jobs:
            try:
                size += Path(job["delivered"]).stat().st_size
            except OSError:
                continue
            if size >= 3 * 1024 * 1024:
                mode = "process"
                break
    if mode == "process":
        try:
            with concurrent.futures.ProcessPoolExecutor(max_workers=workers) as pool:
                return list(pool.map(_verify_job_worker, jobs))
        except Exception:
            # Preserve the threaded fallback on hosts without a usable process pool.
            pass
    with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as pool:
        return list(pool.map(run, jobs))


def _batch_summary(results):
    """Report issues and unchecked scope, leaving full evidence to --full-results."""
    issues = []
    unchecked = {}
    for index, result in enumerate(results):
        skipped = tuple(sorted(k for k, check in result["checks"].items()
                               if check.get("checked") is not True))
        if skipped:
            unchecked.setdefault(skipped, []).append(index)
        if result["passed"] and not result["warnings"] and not result["failures"]:
            continue
        issue = {"index": index, "delivered": result["delivered"], "passed": result["passed"]}
        for key, count in (("failures", "failureCount"), ("warnings", "warningCount")):
            entries = result[key]
            issue[count] = len(entries)
            if entries:
                issue[key] = [
                    {k: entry[k] for k in ("type", "location") if k in entry}
                    for entry in entries[:10]
                ]
        issues.append(issue)
    return {
        "issues": issues,
        "unchecked": [{"checks": list(names), "indexes": indexes}
                      for names, indexes in unchecked.items()],
    }


def run_verify_batch(args: argparse.Namespace) -> Dict[str, Any]:
    t0 = time.perf_counter()
    jobs = _load_verify_jobs(args)
    workers = max(1, min(int(args.max_workers or 4), len(jobs)))
    batch_recalc_info = None
    if getattr(args, "recalc", False):
        targets = list(dict.fromkeys(Path(j["delivered"]).resolve() for j in jobs
                                     if Path(j["delivered"]).is_file()))
        ok, detail = _recalc_batch_with_excel(targets)
        batch_recalc_info = {"checked": True, "passed": ok, "count": len(targets), "detail": detail}

    results = _run_verify_jobs(jobs, workers)
    if batch_recalc_info is not None:
        # Excel returns only a group verdict. Never certify a stale cache as a success.
        for result in results:
            if any(f["type"] in ("verify_error", "file_missing") for f in result["failures"]):
                continue
            _record_recalc(result["checks"], result["failures"], result["delivered"], ok, detail)
            if not ok:
                result["passed"] = False

    passed_cnt = sum(1 for r in results if r["passed"])
    failed_cnt = len(results) - passed_cnt
    elapsed_ms = int((time.perf_counter() - t0) * 1000)

    out_payload: Dict[str, Any] = {
        "passed": failed_cnt == 0,
        "command": "verify-batch",
        "total": len(results),
        "passedCount": passed_cnt,
        "failedCount": failed_cnt,
        "elapsedMs": elapsed_ms,
    }
    if batch_recalc_info is not None:
        out_payload["recalcBatch"] = batch_recalc_info
    if getattr(args, "summary", False):
        out_payload.update(_batch_summary(results))
        if batch_recalc_info is not None:
            batch_recalc_info.pop("detail")
        return out_payload

    if getattr(args, "full_results", False):
        output_results: List[Dict[str, Any]] = []
        for r in results:
            entry = dict(r)
            entry["exitCode"] = 0 if r.get("passed") else 1
            output_results.append(entry)
    else:
        output_results = [
            {
                "delivered": r["delivered"],
                "passed": r["passed"],
                "failureCount": len(r["failures"]),
                "warningCount": len(r["warnings"]),
                "failures": r["failures"][:10],
            }
            for r in results
        ]
    out_payload["results"] = output_results
    return out_payload


def build_parser() -> argparse.ArgumentParser:
    import argparse

    parser = argparse.ArgumentParser(description="高速底稿自动验收门禁脚本（流式 + 缓存 + 批并行）")
    sub = parser.add_subparsers(dest="command", required=True)

    p_ver = sub.add_parser("verify", help="对照 01_底稿验收检查单.md 执行交付前门禁校验")
    p_ver.add_argument("--delivered", required=True, help="交付底稿 xlsx/xlsm 路径（必选）")
    p_ver.add_argument("--template", help="原始空白模板 xlsx/xlsm 路径（可选，优先命中指纹缓存）")
    p_ver.add_argument("--stale-year", action="append", help="待拦截硬编码旧年份，如 2024（可重复或逗号分隔）")
    p_ver.add_argument("--cutoff", help="基准日 YYYY-MM-DD，拦截数据区后空白区误拖未来日期")
    p_ver.add_argument("--tieout", help="Decimal 分级核平规则 JSON 文件路径")
    p_ver.add_argument("--allow-placeholders", action="store_true", help="允许残留占位符（默认拦截 XXXX/撰写要求/示例）")
    p_ver.add_argument("--eq-scans", help="EQ 扫描件目录或 RAR，检查附件索引、双证配对与重复内容")
    p_ver.add_argument("--eq-extract", action="store_true", help="与 --eq-scans 联用，离线抽取脱敏候选字段并与底稿核对错证/错额/缺页")
    p_ver.add_argument("--recalc", action="store_true", help="校验前先调用 excel_batch.ps1 -Action recalc 触发 Excel 全表重算")
    p_ver.add_argument("--cache-dir", help="模板指纹缓存目录（可选）")
    p_ver.add_argument("--check-hygiene", action="store_true", help="额外扫描外链、隐藏/深度隐藏工作表及易失性函数（NOW/TODAY/RAND/INDIRECT/OFFSET）")
    p_ver.add_argument("--sarif", help="可选，将 failures/warnings 导出为 SARIF 2.1.0 文件")

    p_bat = sub.add_parser("verify-batch", help="并行批量验收整批或整目录底稿")
    p_bat.add_argument("--dir", help="待验收底稿目录（自动扫 .xlsx/.xlsm）")
    p_bat.add_argument("--manifest", help="批量验收清单 JSON 文件路径")
    p_bat.add_argument("--stale-year", action="append", help="默认旧年份拦截")
    p_bat.add_argument("--cutoff", help="默认基准日 YYYY-MM-DD")
    p_bat.add_argument("--tieout", help="默认核平规则 JSON")
    p_bat.add_argument("--allow-placeholders", action="store_true", help="允许残留占位符")
    p_bat.add_argument("--recalc", action="store_true", help="批验收前在单个 Excel COM 会话内统一重算全部工作簿")
    p_bat.add_argument("--max-workers", type=int, default=4, help="并发数（默认 4；大批量自动用多进程，小批量用线程）")
    p_bat.add_argument("--cache-dir", help="模板指纹缓存目录（可选）")
    output = p_bat.add_mutually_exclusive_group()
    output.add_argument("--summary", action="store_true", help="单行 JSON，仅列异常任务、各类前 10 项定位和未检查范围")
    output.add_argument("--full-results", action="store_true", help="返回每个 job 的完整验证明细（含 checks/failures/warnings 与 exitCode）")
    return parser


def _print_json_result(res: Any, *, compact: bool = False) -> None:
    """stdout 输出统一格式化 JSON；orjson 可用时 C 速序列化，失败自动回退 stdlib。"""
    orj = _get_orjson()
    if orj is not None:
        try:
            sys.stdout.write(orj.dumps(res, option=0 if compact else orj.OPT_INDENT_2).decode("utf-8"))
            sys.stdout.write("\n")
            return
        except Exception:
            pass
    import json

    opts = {"separators": (",", ":")} if compact else {"indent": 2}
    print(json.dumps(res, ensure_ascii=False, **opts))


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    try:
        if args.command == "verify":
            res = run_verify(args)
            if getattr(args, "check_hygiene", False):
                from hygiene_check import check_workbook_hygiene

                hygiene = check_workbook_hygiene(args.delivered)
                res.setdefault("checks", {})["hygiene"] = hygiene
                if hygiene["externalLinks"]["count"]:
                    res.setdefault("warnings", []).append({
                        "type": "external_links",
                        "message": f"检测到 {hygiene['externalLinks']['count']} 个外部工作簿链接",
                    })
                if hygiene["hiddenSheets"]["count"]:
                    res.setdefault("warnings", []).append({
                        "type": "hidden_sheets",
                        "message": f"检测到 {hygiene['hiddenSheets']['count']} 张隐藏/深度隐藏工作表",
                    })
                if hygiene["volatileFormulas"]["count"]:
                    res.setdefault("warnings", []).append({
                        "type": "volatile_formulas",
                        "message": f"检测到 {hygiene['volatileFormulas']['count']} 个易失性公式（NOW/TODAY/RAND/INDIRECT/OFFSET）",
                    })
                if hygiene["circularReferences"]["count"]:
                    res.setdefault("warnings", []).append({
                        "type": "circular_references",
                        "location": hygiene["circularReferences"]["samples"][0]["location"],
                        "message": f"检测到 {hygiene['circularReferences']['count']} 处同表循环引用",
                    })
                if hygiene["hardcodedInFormulaColumns"]["count"]:
                    first_hc = hygiene["hardcodedInFormulaColumns"]["samples"][0]
                    res.setdefault("warnings", []).append({
                        "type": "hardcoded_in_formula_column",
                        "location": f"{first_hc['sheet']}!{first_hc['cell']}",
                        "message": f"检测到 {hygiene['hardcodedInFormulaColumns']['count']} 处公式列中疑似硬编码数值",
                    })
            if getattr(args, "sarif", None):
                from hygiene_check import result_to_sarif

                sarif_path = Path(args.sarif)
                sarif_path.parent.mkdir(parents=True, exist_ok=True)
                sarif_path.write_text(
                    json.dumps(result_to_sarif(res, args.delivered), ensure_ascii=False, indent=2) + "\n",
                    encoding="utf-8",
                )
            _print_json_result(res)
            return 0 if res["passed"] else 1
        if args.command == "verify-batch":
            res = run_verify_batch(args)
            _print_json_result(res, compact=args.summary)
            return 0 if res["passed"] else 1
        raise ValueError(f"未知子命令：{args.command}")
    except Exception as exc:
        _print_json_result({
            "passed": False,
            "checks": {},
            "failures": [{"type": "runtime_error", "message": str(exc)}],
            "warnings": [],
        }, compact=getattr(args, "summary", False))
        return 1


if __name__ == "__main__":
    sys.exit(main())
