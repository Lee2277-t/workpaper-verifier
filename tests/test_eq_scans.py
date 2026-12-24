import struct
import tempfile
import unittest
import zlib
from unittest.mock import patch
from pathlib import Path

import openpyxl

import audit_verify


def _png_bytes(rgb: tuple[int, int, int]) -> bytes:
    """Build a minimal valid 1x1 RGB PNG using only stdlib zlib/struct."""
    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    idat = zlib.compress(b"\x00" + bytes(rgb))
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", idat) + chunk(b"IEND", b"")


def _make_workbook(path: Path, fa_index: str = "EQ3-1", car_index: str = "EQ7-2-1") -> None:
    wb = openpyxl.Workbook()
    ws_fa = wb.active
    ws_fa.title = "固定资产增加细节测试"
    ws_fa["B4"] = "凭证编号"
    ws_fa["O4"] = "备注"
    ws_fa["B6"] = "记-001"
    ws_fa["O6"] = fa_index

    ws_car = wb.create_sheet("车辆权证查验记录")
    ws_car["A5"] = "车辆品牌/型号规格"
    ws_car["L5"] = "权证复印件索引"
    ws_car["A6"] = "测试车型"
    ws_car["L6"] = car_index
    wb.save(path)


class TestEqScans(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.xlsx = self.root / "workpaper.xlsx"
        self.scans = self.root / "scans"
        self.scans.mkdir()
        self.png1 = _png_bytes((1, 0, 0))
        self.png2 = _png_bytes((0, 1, 0))
        self.png3 = _png_bytes((0, 0, 1))

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def _write_default_scans(self) -> None:
        (self.scans / "EQ3-1 固定资产增加.png").write_bytes(self.png1)
        (self.scans / "EQ7-2-1登记证.png").write_bytes(self.png2)
        (self.scans / "EQ7-2-1行驶证.png").write_bytes(self.png3)

    def _verify(self) -> dict:
        return audit_verify.verify_one(
            delivered=str(self.xlsx),
            stale_years=[],
            cutoff=None,
            eq_scans=str(self.scans),
        )

    def _assert_eq_scans(self, res: dict, expected: bool) -> None:
        self.assertIs(res["checks"]["eqScans"]["passed"], expected)
        self.assertIs(res["passed"], expected)

    def test_success(self) -> None:
        _make_workbook(self.xlsx)
        self._write_default_scans()
        self._assert_eq_scans(self._verify(), True)

    def test_photo_repetitions_are_warnings(self):
        _make_workbook(self.xlsx)
        self._write_default_scans()
        (self.scans / "盘点照片.pdf").write_bytes(b"synthetic")
        first = b"P5\n2 1\n255\n\x00\n"
        second = b"P5\n2 1\n255\n\x00\x00"
        with patch("eq_scans.shutil.which", return_value="pdftoppm"), patch("eq_scans.subprocess.run") as run:
            run.return_value.stdout = first + second + first
            result = self._verify()
        self._assert_eq_scans(result, True)
        report = result["checks"]["eqScans"]["photoChecks"][0]
        self.assertEqual((report["pages"], report["distinctRenders"], report["repeatedPages"]),
                         (3, 2, [[1, 3]]))
        self.assertIn("eq_photo_repeated_pages", [w["type"] for w in result["warnings"]])
        with patch("eq_scans.shutil.which", return_value=None):
            result = self._verify()
        self.assertIn("eq_photo_unchecked", [w["type"] for w in result["warnings"]])

    def test_missing_one_vehicle_cert(self) -> None:
        _make_workbook(self.xlsx)
        (self.scans / "EQ3-1 固定资产增加.png").write_bytes(self.png1)
        (self.scans / "EQ7-2-1登记证.png").write_bytes(self.png2)
        self._assert_eq_scans(self._verify(), False)

    def test_two_registration_certs(self) -> None:
        _make_workbook(self.xlsx)
        self._write_default_scans()
        (self.scans / "EQ7-2-1登记证2.png").write_bytes(_png_bytes((1, 1, 0)))
        self._assert_eq_scans(self._verify(), False)

    def test_duplicate_image_content(self) -> None:
        _make_workbook(self.xlsx)
        (self.scans / "EQ3-1 固定资产增加.png").write_bytes(self.png1)
        (self.scans / "EQ7-2-1登记证.png").write_bytes(self.png2)
        (self.scans / "EQ7-2-1行驶证.png").write_bytes(self.png2)
        self._assert_eq_scans(self._verify(), False)

    def test_index_mismatch_with_sheet(self) -> None:
        _make_workbook(self.xlsx, fa_index="EQ7-2-1", car_index="EQ3-1")
        self._write_default_scans()
        self._assert_eq_scans(self._verify(), False)

    def test_index_without_file(self) -> None:
        _make_workbook(self.xlsx)
        (self.scans / "EQ7-2-1登记证.png").write_bytes(self.png2)
        (self.scans / "EQ7-2-1行驶证.png").write_bytes(self.png3)
        self._assert_eq_scans(self._verify(), False)

    def test_file_without_index(self) -> None:
        _make_workbook(self.xlsx)
        self._write_default_scans()
        (self.scans / "EQ3-10 增加.png").write_bytes(_png_bytes((0, 1, 1)))
        result = self._verify()
        self._assert_eq_scans(result, False)
        self.assertIn("eq_scan_unreferenced", [f["type"] for f in result["failures"]])

    def test_bad_image_and_repeat_reference(self) -> None:
        _make_workbook(self.xlsx)
        self._write_default_scans()
        (self.scans / "EQ3-1 固定资产增加.png").write_bytes(b"invalid")
        wb = openpyxl.load_workbook(self.xlsx)
        wb.active["O7"] = "EQ3-1"
        wb.save(self.xlsx)
        wb.close()
        result = self._verify()
        self._assert_eq_scans(result, False)
        errors = {f["type"] for f in result["failures"]}
        self.assertTrue({"eq_scan_format", "eq_scan_missing_row", "eq_scan_repeated_index"} <= errors)

    def test_unsupported_index(self) -> None:
        _make_workbook(self.xlsx)
        self._write_default_scans()
        (self.scans / "EQ9-9 固定资产增加.png").write_bytes(_png_bytes((0, 1, 1)))
        self._assert_eq_scans(self._verify(), False)


class TestEqEvidenceExtraction(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.xlsx = self.root / "workpaper.xlsx"
        self.scans = self.root / "scans"
        self.scans.mkdir()
        self.png1 = _png_bytes((11, 22, 33))
        self.png2 = _png_bytes((44, 55, 66))
        self.png3 = _png_bytes((77, 88, 99))
        self.png4 = _png_bytes((12, 34, 56))

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def _make_detailed_workbook(self, *, amount: float = 12345.67, voucher: str = "记-008") -> None:
        wb = openpyxl.Workbook()
        ws_fa = wb.active
        ws_fa.title = "固定资产增加细节测试"
        ws_fa["B4"] = "凭证编号"
        ws_fa["G4"] = "入账金额"
        ws_fa["O4"] = "备注"
        ws_fa["B6"] = voucher
        ws_fa["G6"] = amount
        ws_fa["O6"] = "EQ3-1"

        ws_car = wb.create_sheet("车辆权证查验记录")
        ws_car["A5"] = "车辆品牌/型号规格"
        ws_car["L5"] = "权证复印件索引"
        ws_car["A6"] = "合成测试车"
        ws_car["L6"] = "EQ7-2-1"
        wb.save(self.xlsx)

    def _write_standard_scans(self) -> None:
        (self.scans / "EQ3-1 固定资产增加.png").write_bytes(self.png1)
        (self.scans / "EQ7-2-1登记证.png").write_bytes(self.png2)
        (self.scans / "EQ7-2-1行驶证.png").write_bytes(self.png3)

    def _run_extract_check(self, extractor):
        import eq_scans

        wb = openpyxl.load_workbook(self.xlsx, data_only=True)
        grids = {
            name: [[cell.value for cell in row] for row in wb[name].iter_rows()]
            for name in wb.sheetnames
        }
        wb.close()
        failures, warnings = [], []
        summary = eq_scans.check_scans(
            str(self.scans), grids, failures, warnings, extract=True, page_extractor=extractor
        )
        return summary, failures, warnings

    def test_candidates_traceable_to_file_and_page_and_redacted(self) -> None:
        import json

        self._make_detailed_workbook(amount=12345.67, voucher="记-008")
        self._write_standard_scans()

        def fake_extractor(suffix, data, file_id, ref, role):
            if ref == "EQ3-1":
                return {
                    "ok": True, "totalPages": 2, "truncated": False,
                    "pages": [
                        {"page": 1, "renderHash": "h-eq3-p1", "ocrOk": True,
                         "text": "某某秘密公司 记账凭证 2025年12月31日 记-008 价税合计 12,345.67"},
                        {"page": 2, "renderHash": "h-eq3-p2", "ocrOk": True,
                         "text": "增值税专用发票 金额 12345.67 第2/2页"},
                    ],
                }
            if role == "登记证":
                return {
                    "ok": True, "totalPages": 1, "truncated": False,
                    "pages": [{"page": 1, "renderHash": "h-djz-1", "ocrOk": True,
                               "text": "中华人民共和国机动车登记证书 车牌号保密"}],
                }
            return {
                "ok": True, "totalPages": 1, "truncated": False,
                "pages": [{"page": 1, "renderHash": "h-xsz-1", "ocrOk": True,
                           "text": "中华人民共和国机动车行驶证 车主保密"}],
            }

        summary, failures, warnings = self._run_extract_check(fake_extractor)
        self.assertTrue(summary["passed"], failures)
        self.assertFalse(summary["contentsVerified"])
        cands = summary["evidenceCandidates"]
        self.assertTrue(cands)
        fields_seen = {c["field"] for c in cands}
        self.assertTrue({"date", "voucher_no", "amount", "doc_type"} <= fields_seen)
        for cand in cands:
            self.assertRegex(cand["fileId"], r"^F\d{3}$")
            self.assertIsInstance(cand["page"], int)
            self.assertGreaterEqual(cand["page"], 1)
            self.assertIs(cand["confirmed"], False)
            self.assertEqual(len(cand["valueHash"]), 12)

        # Redaction invariant: no raw OCR text, no real amount/date/voucher, no local path.
        dumped = json.dumps({"summary": summary, "failures": failures, "warnings": warnings}, ensure_ascii=False)
        for secret in ("某某秘密公司", "12345.67", "12,345.67", "2025-12-31", "记-008", "车牌号保密", str(self.scans)):
            self.assertNotIn(secret, dumped)

    def test_wrong_doc_type_counterexample(self) -> None:
        self._make_detailed_workbook()
        self._write_standard_scans()

        def fake_extractor(suffix, data, file_id, ref, role):
            if ref == "EQ3-1":
                return {
                    "ok": True, "totalPages": 1, "truncated": False,
                    "pages": [{"page": 1, "renderHash": "h1", "ocrOk": True,
                               "text": "2025-12-31 记-008 金额 12345.67"}],
                }
            # Counterexample: file named 行驶证 actually contains 机动车登记证书!
            return {
                "ok": True, "totalPages": 1, "truncated": False,
                "pages": [{"page": 1, "renderHash": f"h-{role}", "ocrOk": True,
                           "text": "中华人民共和国机动车登记证书"}],
            }

        summary, failures, _ = self._run_extract_check(fake_extractor)
        self.assertFalse(summary["passed"])
        self.assertIn("eq_evidence_wrong_doc_type", [f["type"] for f in failures])
        self.assertIn("eq_evidence_wrong_doc_type", [c["type"] for c in summary["evidenceReview"]["conflicts"]])

    def test_wrong_amount_and_voucher_counterexamples(self) -> None:
        import json

        # Sheet has 99999.99 and 记-999, but scan has 12345.67 and 记-008.
        self._make_detailed_workbook(amount=99999.99, voucher="记-999")
        self._write_standard_scans()

        def fake_extractor(suffix, data, file_id, ref, role):
            if ref == "EQ3-1":
                return {
                    "ok": True, "totalPages": 1, "truncated": False,
                    "pages": [{"page": 1, "renderHash": "h1", "ocrOk": True,
                               "text": "2025-12-31 记-008 金额 12345.67"}],
                }
            return {
                "ok": True, "totalPages": 1, "truncated": False,
                "pages": [{"page": 1, "renderHash": f"h-{role}", "ocrOk": True, "text": f"机动车{role}"}],
            }

        summary, failures, _ = self._run_extract_check(fake_extractor)
        self.assertFalse(summary["passed"])
        ftypes = {f["type"] for f in failures}
        self.assertTrue({"eq_evidence_amount_mismatch", "eq_evidence_voucher_mismatch"} <= ftypes)
        ctypes = {c["type"] for c in summary["evidenceReview"]["conflicts"]}
        self.assertTrue({"eq_evidence_amount_mismatch", "eq_evidence_voucher_mismatch"} <= ctypes)
        dumped = json.dumps({"summary": summary, "failures": failures}, ensure_ascii=False)
        for secret in ("99999.99", "12345.67", "记-999", "记-008"):
            self.assertNotIn(secret, dumped)

    def test_missing_dual_cert_and_missing_pages_counterexamples(self) -> None:
        self._make_detailed_workbook()
        (self.scans / "EQ3-1 固定资产增加.png").write_bytes(self.png1)
        (self.scans / "EQ7-2-1登记证.png").write_bytes(self.png2)
        # Missing 行驶证 AND EQ3-1 declares 共3页 while only 1 page rendered.

        def fake_extractor(suffix, data, file_id, ref, role):
            if ref == "EQ3-1":
                return {
                    "ok": True, "totalPages": 1, "truncated": False,
                    "pages": [{"page": 1, "renderHash": "h1", "ocrOk": True,
                               "text": "2025-12-31 记-008 金额 12345.67 第1/3页"}],
                }
            return {
                "ok": True, "totalPages": 1, "truncated": False,
                "pages": [{"page": 1, "renderHash": "h2", "ocrOk": True, "text": "机动车登记证书"}],
            }

        summary, failures, _ = self._run_extract_check(fake_extractor)
        self.assertFalse(summary["passed"])
        missing_bucket = summary["evidenceReview"]["missingPages"]
        mtypes = {m["type"] for m in missing_bucket}
        self.assertTrue({"eq_evidence_missing_pages", "eq_scan_file_count"} <= mtypes)
        dual = [m for m in missing_bucket if m["type"] == "eq_scan_file_count"][0]
        self.assertEqual(dual.get("missingRoles"), ["行驶证"])

    def test_repeated_pages_and_low_confidence_counterexamples(self) -> None:
        self._make_detailed_workbook()
        self._write_standard_scans()

        def fake_extractor(suffix, data, file_id, ref, role):
            if ref == "EQ3-1":
                # Page 1 and page 2 share identical renderHash; page 3 is blank (lowConfidence).
                return {
                    "ok": True, "totalPages": 3, "truncated": False,
                    "pages": [
                        {"page": 1, "renderHash": "dup-hash", "ocrOk": True,
                         "text": "2025-12-31 记-008 金额 12345.67"},
                        {"page": 2, "renderHash": "dup-hash", "ocrOk": True,
                         "text": "2025-12-31 记-008 金额 12345.67"},
                        {"page": 3, "renderHash": "blank-hash", "ocrOk": True, "text": ""},
                    ],
                }
            if role == "登记证":
                return {
                    "ok": True, "totalPages": 1, "truncated": False,
                    "pages": [{"page": 1, "renderHash": "shared-across-files", "ocrOk": True,
                               "text": "机动车登记证书"}],
                }
            return {
                "ok": True, "totalPages": 1, "truncated": False,
                "pages": [{"page": 1, "renderHash": "shared-across-files", "ocrOk": True,
                           "text": "机动车行驶证"}],
            }

        summary, failures, warnings = self._run_extract_check(fake_extractor)
        self.assertFalse(summary["passed"])
        dup_bucket = summary["evidenceReview"]["duplicates"]
        self.assertGreaterEqual(len(dup_bucket), 2)
        self.assertTrue(all(d["type"] == "eq_evidence_repeated_pages" for d in dup_bucket))
        self.assertTrue(summary["evidenceReview"]["lowConfidence"])
        self.assertIn("eq_evidence_low_confidence_present", [w["type"] for w in warnings])

    def test_multi_voucher_conflict_counterexample(self) -> None:
        self._make_detailed_workbook()
        self._write_standard_scans()

        def fake_extractor(suffix, data, file_id, ref, role):
            if ref == "EQ3-1":
                return {
                    "ok": True, "totalPages": 2, "truncated": False,
                    "pages": [
                        {"page": 1, "renderHash": "p1", "ocrOk": True, "text": "2025-12-31 记-008 金额 12345.67"},
                        {"page": 2, "renderHash": "p2", "ocrOk": True, "text": "2025-12-31 记-009 金额 12345.67"},
                    ],
                }
            return {
                "ok": True, "totalPages": 1, "truncated": False,
                "pages": [{"page": 1, "renderHash": f"h-{role}", "ocrOk": True, "text": f"机动车{role}"}],
            }

        summary, failures, _ = self._run_extract_check(fake_extractor)
        self.assertFalse(summary["passed"])
        self.assertIn("eq_evidence_field_conflict", [f["type"] for f in failures])
        self.assertIn("eq_evidence_field_conflict", [c["type"] for c in summary["evidenceReview"]["conflicts"]])

    def test_winrt_ocr_auto_rotates_90_degree_image_redacted(self) -> None:
        import json
        import os
        import shutil
        import subprocess
        import eq_scans

        if os.name != "nt" or not (shutil.which("powershell") or shutil.which("pwsh")):
            self.skipTest("Windows WinRT OCR 仅在 Windows 环境运行")

        rot_png = self.scans / "EQ3-1 旋转测试.png"
        # Render a clear Chinese voucher image rotated 270 deg (so Clockwise90Degrees restores upright)
        ps_code = (
            "Add-Type -AssemblyName System.Drawing; "
            "$b = New-Object System.Drawing.Bitmap(640, 180); "
            "$g = [System.Drawing.Graphics]::FromImage($b); "
            "$g.Clear([System.Drawing.Color]::White); "
            "$f = New-Object System.Drawing.Font('Microsoft YaHei', 20); "
            "$g.DrawString('2025-12-31 记-008 金额 12,345.67', $f, [System.Drawing.Brushes]::Black, 10, 60); "
            "$g.Dispose(); "
            "$b.RotateFlip([System.Drawing.RotateFlipType]::Rotate270FlipNone); "
            f"$b.Save('{str(rot_png)}', [System.Drawing.Imaging.ImageFormat]::Png); "
            "$b.Dispose()"
        )
        subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_code],
            check=True, capture_output=True, timeout=30,
        )
        inv = eq_scans.inventory(str(self.scans), extract=True)
        cands = inv.get("evidenceCandidates") or []
        fields = {c["field"] for c in cands}
        self.assertTrue({"date", "amount"} <= fields, f"Rotated OCR missed expected fields: {inv}")
        dumped = json.dumps(inv, ensure_ascii=False)
        for secret in ("12345.67", "12,345.67", "2025-12-31", "记-008"):
            self.assertNotIn(secret, dumped)


if __name__ == "__main__":
    unittest.main()
