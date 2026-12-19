import datetime
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import openpyxl


TESTS_DIR = Path(__file__).resolve().parent
TOOLS_DIR = TESTS_DIR.parent
VERIFY_PY = TOOLS_DIR / "audit_verify.py"



def run_py(script: Path, args: list[str], extra_env: dict[str, str] | None = None) -> tuple[int, dict]:
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    if extra_env:
        env.update(extra_env)
    proc = subprocess.run(
        [sys.executable, str(script), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        env=env,
    )
    try:
        payload = json.loads(proc.stdout)
    except json.JSONDecodeError as exc:
        raise AssertionError(
            f"Script {script.name} did not emit valid JSON.\nrc={proc.returncode}\nstdout={proc.stdout}\nstderr={proc.stderr}"
        ) from exc
    return proc.returncode, payload


def make_xlsm_copy(src_xlsx: Path, dst_xlsm: Path, include_vba: bool = True) -> None:
    """用标准 zip 包合成最小合法 .xlsm 夹具（含或不含 xl/vbaProject.bin）。"""
    with zipfile.ZipFile(src_xlsx, "r") as zin, zipfile.ZipFile(dst_xlsm, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                text = text.replace(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                )
                data = text.encode("utf-8")
            zout.writestr(item, data)
        if include_vba:
            zout.writestr("xl/vbaProject.bin", b"SYNTHETIC_VBA_PROJECT_BINARY")


def inject_cached_formula_error(xlsx_path: Path, sheet_index_1based: int, cell_coord: str, formula: str, err_val: str) -> None:
    """在 xlsx XML 中模拟 Excel 保存的带错误缓存结果（data_only=True 可直接读出 #REF!）。"""
    sheet_entry = f"xl/worksheets/sheet{sheet_index_1based}.xml"
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        items = {item.filename: zin.read(item.filename) for item in zin.infolist()}

    xml_bytes = items[sheet_entry]
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", ns)
    root = ET.fromstring(xml_bytes)
    updated = False
    for c_el in root.findall(f".//{{{ns}}}c"):
        if c_el.get("r") == cell_coord:
            c_el.set("t", "e")
            for child in list(c_el):
                c_el.remove(child)
            f_el = ET.SubElement(c_el, f"{{{ns}}}f")
            f_el.text = formula.lstrip("=")
            v_el = ET.SubElement(c_el, f"{{{ns}}}v")
            v_el.text = err_val
            updated = True
            break
    assert updated, f"Cell {cell_coord} not found in {sheet_entry}"
    items[sheet_entry] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(xlsx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for fname, content in items.items():
            zout.writestr(fname, content)


class TestWorkpaperVerifier(unittest.TestCase):
    def test_xlsx_fast_multiprocess_parity(self):
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            wb_path = tdir / "mp_parity.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "明细表"
            ws.append(["序号", "客户", "期初", "借方", "贷方", "期末"])
            for r in range(2, 40):
                ws.append([r - 1, f"客户{r}", 1.25 * r, 2.5, 0.75, f"=C{r}+D{r}-E{r}"])
            ws.append(["合计", None, "=SUM(C2:C39)", "=SUM(D2:D39)", "=SUM(E2:E39)", "=SUM(F2:F39)"])
            ws2 = wb.create_sheet("附注")
            ws2.append(["项目", "金额"])
            ws2.append(["合计", "='明细表'!F40"])
            wb.save(wb_path)

            sys.path.insert(0, str(TOOLS_DIR))
            import xlsx_fast

            old_env = os.environ.get("XLSX_FAST_WORKERS")
            try:
                os.environ["XLSX_FAST_WORKERS"] = "1"
                fp_serial = xlsx_fast.fingerprint_template_fast(wb_path, "parity-sha")
                rw_serial = xlsx_fast.read_workbook_values_and_sparse(wb_path, need_formulas=True)
                fs_serial = xlsx_fast.read_workbook_formulas_sparse(wb_path)

                os.environ["XLSX_FAST_WORKERS"] = "2"
                fp_mp = xlsx_fast.fingerprint_template_fast(wb_path, "parity-sha")
                rw_mp = xlsx_fast.read_workbook_values_and_sparse(wb_path, need_formulas=True)
                fs_mp = xlsx_fast.read_workbook_formulas_sparse(wb_path)
            finally:
                if old_env is None:
                    os.environ.pop("XLSX_FAST_WORKERS", None)
                else:
                    os.environ["XLSX_FAST_WORKERS"] = old_env

            self.assertEqual(fp_serial, fp_mp)
            self.assertEqual(rw_serial, rw_mp)
            self.assertEqual(fs_serial, fs_mp)

            prev_env = os.environ.pop("XLSX_FAST_WORKERS", None)
            try:
                self.assertEqual(xlsx_fast._resolve_mp_workers(31, 20_000_000), 1)
                self.assertEqual(xlsx_fast._resolve_mp_workers(32, 11_000_000), 1)
                self.assertGreater(xlsx_fast._resolve_mp_workers(32, 13_000_000), 1)
                w43 = xlsx_fast._resolve_mp_workers(43, 20_000_000)
                w297 = xlsx_fast._resolve_mp_workers(297, 25_000_000)
                self.assertGreaterEqual(w43, 2)
                self.assertGreaterEqual(w297, w43)
                self.assertLessEqual(w297, 12)
            finally:
                if prev_env is not None:
                    os.environ["XLSX_FAST_WORKERS"] = prev_env

    def test_xlsx_fast_large_sheet_split_keeps_shared_formulas(self):
        sys.path.insert(0, str(TOOLS_DIR))
        import xlsx_fast

        raw = (
            b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
            b'<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">B1+1</f><v>2</v></c>'
            b'<c r="B1"><v>1</v></c></row>'
            b'<row r="2"><c r="A2"><f t="shared" si="0"/><v>3</v></c><c r="B2"><v>2</v></c></row>'
            b'<row r="3"><c r="A3"><f t="shared" si="0"/><v>4</v></c><c r="B3"><v>3</v></c></row>'
            b"</sheetData></worksheet>"
        )
        old_target = xlsx_fast._MP_SPLIT_TARGET_BYTES
        old_max = xlsx_fast._MP_SPLIT_MAX_CHUNKS
        try:
            xlsx_fast._MP_SPLIT_TARGET_BYTES = 1
            xlsx_fast._MP_SPLIT_MAX_CHUNKS = 4
            split = xlsx_fast._split_sheet_xml_chunks(raw)
            self.assertIsNotNone(split)
            masters, chunks = split
            self.assertGreaterEqual(len(chunks), 2)
            self.assertEqual(masters, [(1, 1, "0", "B1+1")])
            merged_f: dict = {}
            merged_e: dict = {}
            has_array = False
            for chunk in chunks:
                fm, em, ha = xlsx_fast._extract_formulas_and_errors_from_xml(
                    chunk, want_formulas=True, want_errors=True, initial_shared_masters=masters
                )
                merged_f.update(fm)
                merged_e.update(em)
                has_array = has_array or ha
            expected = xlsx_fast._extract_formulas_and_errors_from_xml(raw, True, True)
            self.assertEqual((merged_f, merged_e, has_array), expected)
            self.assertEqual(merged_f[(2, 1)], "=B2+1")
            self.assertEqual(merged_f[(3, 1)], "=B3+1")
        finally:
            xlsx_fast._MP_SPLIT_TARGET_BYTES = old_target
            xlsx_fast._MP_SPLIT_MAX_CHUNKS = old_max

    def test_verify_group_pipeline_matches_normal_scan(self):
        sys.path.insert(0, str(TOOLS_DIR))
        import audit_verify
        import xlsx_fast

        with tempfile.TemporaryDirectory() as tmp:
            wb_path = Path(tmp) / "group_pipeline.xlsx"
            wb = openpyxl.Workbook()
            for si in range(4):
                ws = wb.active if si == 0 else wb.create_sheet()
                ws.title = f"表{si + 1}"
                ws.append(["项目", "金额"])
                ws.append(["甲", 10 + si])
                ws.append(["乙", 20 + si])
                ws.append(["合计", f"=SUM(B2:B3)"])
                if si == 0:
                    ws.append(["占位", "XXXX"])
                    ws.append(["年份", "2025年"])
                    ws.append(["日期", datetime.date(2027, 1, 1)])
            wb.save(wb_path)

            normal_names, normal_grids, normal_f = audit_verify._load_delivered_fast(wb_path)
            normal_failures: list = []
            normal_warnings: list = []
            normal_scan = audit_verify.scan_delivered_sheets(
                normal_names,
                normal_grids,
                normal_f,
                allow_placeholders=False,
                stale_years=[2025],
                cutoff_date=datetime.date(2026, 12, 31),
                failures=normal_failures,
                warnings=normal_warnings,
            )

            old_min = audit_verify._GROUP_PIPELINE_MIN_XML_BYTES
            old_sheets = audit_verify._GROUP_PIPELINE_MIN_SHEETS
            old_max = audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES
            old_resolver = xlsx_fast._resolve_mp_workers
            try:
                audit_verify._GROUP_PIPELINE_MIN_XML_BYTES = 1
                audit_verify._GROUP_PIPELINE_MIN_SHEETS = 1
                audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES = 1024 * 1024 * 1024
                xlsx_fast._resolve_mp_workers = lambda *args: 2
                result = audit_verify._try_group_pipeline(
                    wb_path, [2025], datetime.date(2026, 12, 31), False
                )
            finally:
                audit_verify._GROUP_PIPELINE_MIN_XML_BYTES = old_min
                audit_verify._GROUP_PIPELINE_MIN_SHEETS = old_sheets
                audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES = old_max
                xlsx_fast._resolve_mp_workers = old_resolver

            self.assertIsNotNone(result)
            names, f_sparse, scan_checks, failures, warnings = result
            self.assertEqual(names, normal_names)
            self.assertEqual(f_sparse, normal_f)
            self.assertEqual(scan_checks, normal_scan)
            self.assertEqual(failures, normal_failures)
            self.assertEqual(warnings, normal_warnings)

    def test_verify_giant_sheet_pipeline_matches_normal_scan(self):
        sys.path.insert(0, str(TOOLS_DIR))
        import audit_verify
        import xlsx_fast

        with tempfile.TemporaryDirectory() as tmp:
            wb_path = Path(tmp) / "giant_pipeline.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "巨大表"
            ws.append(["项目", "金额", "备注", "公式"])
            for i in range(2, 402):
                ws.append([f"行{i}", i, "说明", f"=B{i}*2"])
            ws.append(["占位", "XXXX", "年份", "2025年"])
            ws.append(["日期", datetime.date(2027, 1, 1), "截断", "=SUM(B2:B3)"])
            for si in range(2):
                reg = wb.create_sheet(f"小表{si + 1}")
                reg.append(["项目", "金额"])
                reg.append(["甲", 10 + si])
                reg.append(["乙", 20 + si])
                reg.append(["合计", "=SUM(B2:B3)"])
            wb.save(wb_path)

            old_env = os.environ.pop("XLSX_FAST_WORKERS", None)
            try:
                normal_names, normal_grids, normal_f = audit_verify._load_delivered_fast(wb_path)
                normal_failures: list = []
                normal_warnings: list = []
                normal_scan = audit_verify.scan_delivered_sheets(
                    normal_names,
                    normal_grids,
                    normal_f,
                    allow_placeholders=False,
                    stale_years=[2025],
                    cutoff_date=datetime.date(2026, 12, 31),
                    failures=normal_failures,
                    warnings=normal_warnings,
                )
            finally:
                if old_env is not None:
                    os.environ["XLSX_FAST_WORKERS"] = old_env

            old_min = audit_verify._GROUP_PIPELINE_MIN_XML_BYTES
            old_sheets = audit_verify._GROUP_PIPELINE_MIN_SHEETS
            old_max = audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES
            old_target = xlsx_fast._MP_SPLIT_TARGET_BYTES
            old_chunks = xlsx_fast._MP_SPLIT_MAX_CHUNKS
            try:
                audit_verify._GROUP_PIPELINE_MIN_XML_BYTES = 1
                audit_verify._GROUP_PIPELINE_MIN_SHEETS = 1
                audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES = 5000
                xlsx_fast._MP_SPLIT_TARGET_BYTES = 5000
                xlsx_fast._MP_SPLIT_MAX_CHUNKS = 4
                os.environ["XLSX_FAST_WORKERS"] = "4"
                result = audit_verify._try_group_pipeline(
                    wb_path, [2025], datetime.date(2026, 12, 31), False
                )
            finally:
                audit_verify._GROUP_PIPELINE_MIN_XML_BYTES = old_min
                audit_verify._GROUP_PIPELINE_MIN_SHEETS = old_sheets
                audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES = old_max
                xlsx_fast._MP_SPLIT_TARGET_BYTES = old_target
                xlsx_fast._MP_SPLIT_MAX_CHUNKS = old_chunks
                if old_env is None:
                    os.environ.pop("XLSX_FAST_WORKERS", None)
                else:
                    os.environ["XLSX_FAST_WORKERS"] = old_env

            self.assertIsNotNone(result)
            names, f_sparse, scan_checks, failures, warnings = result
            self.assertEqual(names, normal_names)
            self.assertEqual(f_sparse, normal_f)
            self.assertEqual(scan_checks, normal_scan)
            self.assertEqual(failures, normal_failures)
            self.assertEqual(warnings, normal_warnings)

    def test_verify_same_file_without_template_cache_reuses_delivered_formulas(self):
        sys.path.insert(0, str(TOOLS_DIR))
        import audit_verify

        with tempfile.TemporaryDirectory() as tmp:
            wb_path = Path(tmp) / "same_file.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "数据"
            ws.append(["项目", "金额"])
            ws.append(["甲", 10])
            ws.append(["乙", 20])
            ws.append(["合计", "=SUM(B2:B3)"])
            ws2 = wb.create_sheet("汇总")
            ws2.append(["引用", "=数据!B4"])
            ws2.append(["再算", "=B2*2"])
            wb.save(wb_path)

            res = audit_verify.verify_one(
                delivered=str(wb_path),
                template=str(wb_path),
                stale_years=[],
                cutoff=None,
                cache_dir=Path(tmp) / "empty_cache",
            )
            self.assertEqual(
                res["checks"]["formulaPreservation"],
                {
                    "checked": True,
                    "passed": True,
                    "templateFormulaCount": 3,
                    "failureCount": 0,
                    "templateCacheHit": False,
                },
            )
            self.assertFalse(
                any(str(f.get("type", "")).startswith("template_") for f in res["failures"])
            )

    def test_verify_happy_path_and_xlsm_vba_preservation(self):
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            tpl_xlsx = tdir / "tpl.xlsx"
            del_xlsx = tdir / "delivered.xlsx"
            tpl_xlsm = tdir / "tpl.xlsm"
            del_xlsm_ok = tdir / "del_ok.xlsm"
            del_xlsm_bad = tdir / "del_bad.xlsm"
            tieout_json = tdir / "tieout.json"

            def build_book(path: Path, fill_data: bool) -> None:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "应收账款"
                ws.append(["2025年12月31日 应收账款明细表"])
                ws.append(["序号", "客户名称", "期初", "本期借方", "期末"])
                ws.append([1, "甲公司" if fill_data else None, 100.10 if fill_data else None, 0.20 if fill_data else None, "=C3+D3"])
                ws.append([2, "乙公司" if fill_data else None, 200.00 if fill_data else None, 50.00 if fill_data else None, "=C4+D4"])
                ws.append(["合计", None, "=SUM(C3:C4)", "=SUM(D3:D4)", "=SUM(E3:E4)"])
                ws2 = wb.create_sheet("审定表")
                ws2.append(["项目", "审定数"])
                ws2.append(["应收账款", 350.30 if fill_data else None])
                wb.save(path)

            build_book(tpl_xlsx, fill_data=False)
            build_book(del_xlsx, fill_data=True)
            make_xlsm_copy(tpl_xlsx, tpl_xlsm, include_vba=True)
            make_xlsm_copy(del_xlsx, del_xlsm_ok, include_vba=True)
            make_xlsm_copy(del_xlsx, del_xlsm_bad, include_vba=False)

            tieout_json.write_text(
                json.dumps(
                    {
                        "checks": [
                            {
                                "name": "明细期初加借方等于审定期末",
                                "terms": [
                                    {"sheet": "应收账款", "range": "C3:C4", "sign": 1},
                                    {"sheet": "应收账款", "range": "D3:D4", "sign": 1},
                                    {"sheet": "审定表", "cell": "B2", "sign": -1},
                                ],
                                "expected": "0.00",
                            }
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            rc_ok, res_ok = run_py(
                VERIFY_PY,
                [
                    "verify",
                    "--delivered", str(del_xlsm_ok),
                    "--template", str(tpl_xlsm),
                    "--stale-year", "2024",
                    "--cutoff", "2025-12-31",
                    "--tieout", str(tieout_json),
                ],
            )
            self.assertEqual(rc_ok, 0, f"Unexpected verify failure: {res_ok}")
            self.assertTrue(res_ok["passed"])
            self.assertTrue(res_ok["checks"]["vbaMacro"]["hasVbaProject"])
            self.assertTrue(res_ok["checks"]["tieout"]["passed"])

            rc_bad, res_bad = run_py(
                VERIFY_PY,
                ["verify", "--delivered", str(del_xlsm_bad), "--template", str(tpl_xlsm)],
            )
            self.assertEqual(rc_bad, 1)
            self.assertFalse(res_bad["passed"])
            self.assertTrue(any(f["type"] == "vba_macro_missing" for f in res_bad["failures"]))

    def test_verify_catches_all_injected_traps(self):
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            tpl_path = tdir / "tpl.xlsx"
            bad_path = tdir / "bad_delivered.xlsx"
            tieout_path = tdir / "tieout.json"

            # 原始模板
            wb_t = openpyxl.Workbook()
            ws_t = wb_t.active
            ws_t.title = "明细"
            ws_t.append(["标题"])
            ws_t.append(["2025年12月31日"])
            ws_t.append(["序号", "日期", "客户名称", "金额", "审定值"])
            ws_t.append([1, None, None, None, "=D4"])
            ws_t.append([2, None, None, None, "=D5"])
            ws_t.append([3, None, None, None, "=D6"])
            ws_t.append(["合计", None, None, "=SUM(D4:D6)", "=SUM(E4:E6)"])
            wb_t.save(tpl_path)

            # 注入全部陷阱的交付文件：
            # 1) E4 公式被覆盖为死数 100
            # 2) SUM(D4:D5) 截断漏计第 6 行数据
            # 3) F4 含 Excel 缓存 #REF! 错误
            # 4) A2 残留旧年份 2024
            # 5) C5 残留占位符 "XXXX公司"、C6 残留 "撰写要求：补充"、C7 残留 "示例行"
            # 6) 空白区第 9-10 行误拖未来日期 2026-01-01 / 2026-01-02
            # 7) Tieout 差 0.01
            wb_b = openpyxl.Workbook()
            ws_b = wb_b.active
            ws_b.title = "明细"
            ws_b.append(["明细表"])
            ws_b.append(["2024年12月31日"])  # 旧年份陷阱
            ws_b.append(["序号", "日期", "客户名称", "金额", "审定值", "联动"])
            ws_b.append([1, datetime.date(2025, 12, 1), "甲公司", 100.00, 100.00, "=1/0"])  # E4 死数，F4 稍后注入 #REF!
            ws_b.append([2, datetime.date(2025, 12, 15), "XXXX公司", 200.00, "=D5", None])
            ws_b.append([3, datetime.date(2025, 12, 31), "撰写要求：示例补充", 300.00, "=D6", None])
            ws_b.append(["合计", None, None, "=SUM(D4:D5)", "=SUM(E4:E6)", None])  # SUM 截断（漏第 6 行）
            ws_b.append([None, None, None, None, None, None])
            ws_b.append([4, datetime.date(2026, 1, 1), None, None, None, None])  # 空白区误拖未来日期
            ws_b.append([None, "2026-01-02", None, None, None, None])  # 空白区误拖未来日期
            wb_b.save(bad_path)

            inject_cached_formula_error(bad_path, 1, "F4", "A1/0", "#REF!")

            tieout_path.write_text(
                json.dumps(
                    [
                        {
                            "name": "明细D4:D6合计应为600.01",
                            "sheet": "明细",
                            "range": "D4:D6",
                            "expected": "600.01",
                        }
                    ],
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            rc, res = run_py(
                VERIFY_PY,
                [
                    "verify",
                    "--delivered", str(bad_path),
                    "--template", str(tpl_path),
                    "--stale-year", "2024",
                    "--cutoff", "2025-12-31",
                    "--tieout", str(tieout_path),
                ],
            )
            self.assertEqual(rc, 1)
            self.assertFalse(res["passed"])

            failure_types = {f["type"] for f in res["failures"]}
            self.assertIn("formula_overwritten_or_deleted", failure_types)
            self.assertIn("sum_range_truncated", failure_types)
            self.assertIn("excel_error", failure_types)
            self.assertIn("stale_year_residual", failure_types)
            self.assertIn("placeholder_residual", failure_types)
            self.assertIn("blank_zone_future_date", failure_types)
            self.assertIn("tieout_mismatch", failure_types)

            # 精确位置核查
            f_locs = {f.get("location") for f in res["failures"] if f["type"] == "formula_overwritten_or_deleted"}
            self.assertIn("明细!E4", f_locs)

            sum_fail = next(f for f in res["failures"] if f["type"] == "sum_range_truncated")
            self.assertEqual(sum_fail["location"], "明细!D7")
            self.assertEqual(sum_fail["lastDataRow"], 6)
            self.assertEqual(sum_fail["missedRows"], [6])

            err_fail = next(f for f in res["failures"] if f["type"] == "excel_error")
            self.assertEqual(err_fail["location"], "明细!F4")
            self.assertEqual(err_fail["errorValue"], "#REF!")

            tie_fail = next(f for f in res["failures"] if f["type"] == "tieout_mismatch")
            self.assertEqual(tie_fail["diff"], "-0.01")

            # 测试 --allow-placeholders 确实放行占位符但保留其余故障
            rc2, res2 = run_py(
                VERIFY_PY,
                ["verify", "--delivered", str(bad_path), "--allow-placeholders"],
            )
            self.assertEqual(rc2, 1)
            self.assertFalse(any(f["type"] == "placeholder_residual" for f in res2["failures"]))

    def test_xlsx_fast_patch_shared_formula_and_error_overlay(self):
        sys.path.insert(0, str(TOOLS_DIR))
        import xlsx_fast

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            tpl_path = tdir / "patch_tpl.xlsx"
            out_path = tdir / "patch_out.xlsx"
            manifest_path = tdir / "updates.json"

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "明细表"
            ws.append(["编码", "名称", "期初", "借方", "期末"])
            ws.append([None, None, None, None, "=C2+D2"])
            ws.append([None, None, None, None, "=C3+D3"])
            ws.append(["合计", None, "=SUM(C2:C3)", "=SUM(D2:D3)", "=SUM(E2:E3)"])
            wb.save(tpl_path)

            # 注入 t="e" 缓存错误验证 calamine 空串覆盖防线
            bad_err_path = tdir / "err_overlay.xlsx"
            shutil.copy2(tpl_path, bad_err_path)
            inject_cached_formula_error(bad_err_path, 1, "E2", "C2/0", "#DIV/0!")
            _, d_grids, f_sparse, _ = xlsx_fast.read_workbook_values_and_sparse(bad_err_path, need_formulas=True)
            self.assertEqual(d_grids["明细表"][1][4], "#DIV/0!")
            self.assertEqual(f_sparse["明细表"][(2, 5)], "=C2/0")

            # shared formula 平移防回归（绝对引用/相对引用/字符串字面量/函数名）
            shifted = xlsx_fast._shift_shared_formula('IF(A2="B2",$C$1+D2+SUM(E2:F2),0)', 2, 7, 5, 8, {})
            self.assertEqual(shifted, '=IF(B5="B2",$C$1+E5+SUM(F5:G5),0)')

            # patch 写入：保前导零 + Decimal 数值原串 + 拦截公式格覆盖
            manifest_path.write_text(
                json.dumps(
                    {
                        "明细表": [
                            {"cell": "A2", "value": "000123", "text": True},
                            {"cell": "B2", "value": "甲公司"},
                            {"cell": "C2", "value": "100.10"},
                            {"cell": "D2", "value": "0.20"},
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            rc, res = run_py(
                TOOLS_DIR / "xlsx_fast.py",
                ["patch", "--template", str(tpl_path), "--output", str(out_path), "--manifest", str(manifest_path)],
            )
            self.assertEqual(rc, 0, f"patch failed: {res}")
            self.assertEqual(res["writtenCells"], 4)
            _, dg2, fs2, _ = xlsx_fast.read_workbook_values_and_sparse(out_path, need_formulas=True)
            self.assertEqual(dg2["明细表"][1][0], "000123")
            self.assertEqual(dg2["明细表"][1][1], "甲公司")
            self.assertAlmostEqual(float(dg2["明细表"][1][2]), 100.10, places=6)
            self.assertEqual(fs2["明细表"][(2, 5)], "=C2+D2")

            # 覆盖公式格必须被拒绝
            bad_manifest = tdir / "bad_updates.json"
            bad_manifest.write_text(json.dumps({"明细表": [{"cell": "E2", "value": "999"}]}), encoding="utf-8")
            rc_bad, res_bad = run_py(
                TOOLS_DIR / "xlsx_fast.py",
                ["patch", "--template", str(tpl_path), "--output", str(tdir / "nope.xlsx"), "--manifest", str(bad_manifest)],
            )
            self.assertEqual(rc_bad, 1)
            self.assertFalse(res_bad["ok"])
            self.assertIn("公式", res_bad["error"])

    def test_verify_multi_arg_sum_no_false_positive_but_catches_tail(self):
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            ok_path = tdir / "multi_sum_ok.xlsx"
            bad_path = tdir / "multi_sum_bad.xlsx"

            # 合法跳行小计：=SUM(D3:D4,D6,D8:D9) 在第 10 行 -> 不得误报 sum_range_truncated
            wb_ok = openpyxl.Workbook()
            ws_ok = wb_ok.active
            ws_ok.title = "附注"
            ws_ok.append(["项目", "列B", "列C", "金额"])
            ws_ok.append(["明细", "", "", ""])
            ws_ok.append(["项1", "", "", 10])
            ws_ok.append(["项2", "", "", 20])
            ws_ok.append(["小计A", "", "", "=D3+D4"])
            ws_ok.append(["项3", "", "", 30])
            ws_ok.append(["说明行", "", "", 40])
            ws_ok.append(["项4", "", "", 50])
            ws_ok.append(["项5", "", "", 60])
            ws_ok.append(["总计", "", "", "=SUM(D3:D4,D6,D8:D9)"])
            wb_ok.save(ok_path)

            rc_ok, res_ok = run_py(VERIFY_PY, ["verify", "--delivered", str(ok_path)])
            self.assertEqual(rc_ok, 0, f"False positive on multi-arg SUM: {res_ok}")
            self.assertEqual(res_ok["checks"]["sumRanges"]["truncatedCount"], 0)

            # 尾行漏加：在总计上方多了一行第 10 行未纳入 SUM，总计移到第 11 行 -> 必须拦截
            wb_bad = openpyxl.Workbook()
            ws_bad = wb_bad.active
            ws_bad.title = "附注"
            ws_bad.append(["项目", "列B", "列C", "金额"])
            ws_bad.append(["明细", "", "", ""])
            ws_bad.append(["项1", "", "", 10])
            ws_bad.append(["项2", "", "", 20])
            ws_bad.append(["小计A", "", "", "=D3+D4"])
            ws_bad.append(["项3", "", "", 30])
            ws_bad.append(["遗漏尾行", "", "", 99])
            ws_bad.append(["总计", "", "", "=SUM(D3:D4,D6)"])
            wb_bad.save(bad_path)

            rc_bad, res_bad = run_py(VERIFY_PY, ["verify", "--delivered", str(bad_path)])
            self.assertEqual(rc_bad, 1)
            trunc = [f for f in res_bad["failures"] if f["type"] == "sum_range_truncated"]
            self.assertEqual(len(trunc), 1)
            self.assertEqual(trunc[0]["missedRows"], [7])

    def test_verify_batch_dir_smoke(self):
        with tempfile.TemporaryDirectory() as tmp:
            wb_dir = Path(tmp)
            for idx, name in enumerate(("底稿A.xlsx", "底稿B.xlsx")):
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "明细表"
                ws.append(["项目", "金额"])
                ws.append(["甲", 10 + idx])
                ws.append(["乙", 20 + idx])
                ws.append(["合计", "=SUM(B2:B3)"])
                wb.save(wb_dir / name)

            rc, res = run_py(
                VERIFY_PY,
                [
                    "verify-batch",
                    "--dir",
                    str(wb_dir),
                    "--max-workers",
                    "2",
                    "--stale-year",
                    "2025",
                    "--cutoff",
                    "2026-12-31",
                ],
            )
            self.assertEqual(rc, 0)
            self.assertTrue(res["passed"])
            self.assertEqual(res["total"], 2)
            self.assertEqual(res["passedCount"], 2)
            self.assertEqual(res["failedCount"], 0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
