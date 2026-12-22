"""R2 阶段 excel_error 扫描边界与 errorSource 元数据回归测试。

所有工作簿均由 openpyxl 在临时目录动态生成，不含真实客户数据。
本文件锁定两类边界：

1. 公式文本里的双引号字符串、单引号工作表名不得被误判为 Excel 错误值；
2. 真实坏引用、JE 条件分支中的潜在坏引用、SUMIF 坏 criteria 仍必须被拦截，
   且失败项按来源区分 errorSource = cached_value / formula_text。
"""

from __future__ import annotations

import os
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl


TESTS_DIR = Path(__file__).resolve().parent
TOOLS_DIR = TESTS_DIR.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import audit_verify


CASE_SHEET = "错误案例"
SHEET_XML = "xl/worksheets/sheet2.xml"
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _overwrite_cell_xml(
    xlsx_path: Path,
    sheet_xml: str,
    coord: str,
    *,
    formula: Optional[str] = None,
    cached: Optional[str] = None,
    cell_type: Optional[str] = None,
) -> None:
    """直接改写工作表 XML，模拟 Excel 保存的缓存值 / 错误缓存。"""
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        items = {item.filename: zin.read(item.filename) for item in zin.infolist()}

    ET.register_namespace("", NS)
    root = ET.fromstring(items[sheet_xml])
    updated = False
    for c_el in root.findall(f".//{{{NS}}}c"):
        if c_el.get("r") != coord:
            continue
        if cell_type is None:
            c_el.attrib.pop("t", None)
        else:
            c_el.set("t", cell_type)
        for child in list(c_el):
            c_el.remove(child)
        if formula is not None:
            f_el = ET.SubElement(c_el, f"{{{NS}}}f")
            f_el.text = formula.lstrip("=")
        if cached is not None:
            v_el = ET.SubElement(c_el, f"{{{NS}}}v")
            v_el.text = cached
        updated = True
        break
    assert updated, f"Cell {coord} not found in {sheet_xml}"

    items[sheet_xml] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(xlsx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for fname, content in items.items():
            zout.writestr(fname, content)


def _build_all_cases_book(path: Path) -> None:
    """构造包含全部边界与真实坏引用情形的工作簿。"""
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Sheet1"
    data["A1"] = 1
    data["A2"] = 2
    data["A3"] = 3

    ws = wb.create_sheet(CASE_SHEET)
    # 双引号字符串字面量（含 "" 转义）——不得误报
    ws["A1"] = '="#REF!"'
    ws["B1"] = '=IF(A1=1,"a""#REF!""b",0)'
    # 单引号工作表名（含 '' 转义）——不得误报
    ws["A2"] = "='#REF! 表'!A1"
    ws["B2"] = "='O''Brien #REF! 表'!A1"
    # 混合公式：工作表名之外的坏引用必须命中
    ws["A3"] = "='#REF! 表'!A1+#REF!"
    ws["B3"] = "='#REF! 表'!#REF!"
    # 跨表坏引用
    ws["A4"] = "=SUM(Sheet1!#REF!)"
    # JE 条件分支中的潜在坏引用：A5 缓存正常值，B5 无缓存
    ws["A5"] = '=IF(F35="是",INDEX((#REF!),1,1)," ")'
    ws["B5"] = '=IF(F35="是",INDEX((#REF!),1,1)," ")'
    # SUMIF 坏 criteria，缓存为 0
    ws["A6"] = "=SUMIF(A1:A3,#REF!,B1:B3)"
    # 实际错误缓存：A7 无公式缓存 #REF!，B7 公式算出 #REF!
    ws["A7"] = "cached error placeholder"
    ws["B7"] = "=A1/0"
    # 公式内 #SPILL! / #CALC!
    ws["A8"] = "=IFERROR(#SPILL!,0)"
    ws["B8"] = "=IFERROR(#CALC!,0)"
    wb.save(path)

    _overwrite_cell_xml(
        path,
        SHEET_XML,
        "A5",
        formula='IF(F35="是",INDEX((#REF!),1,1)," ")',
        cached="OK",
        cell_type="str",
    )
    _overwrite_cell_xml(
        path,
        SHEET_XML,
        "A6",
        formula="SUMIF(A1:A3,#REF!,B1:B3)",
        cached="0",
        cell_type=None,
    )
    _overwrite_cell_xml(
        path,
        SHEET_XML,
        "A7",
        formula=None,
        cached="#REF!",
        cell_type="e",
    )
    _overwrite_cell_xml(
        path,
        SHEET_XML,
        "B7",
        formula="A1/0",
        cached="#REF!",
        cell_type="e",
    )


def _scan_workbook(
    path: Path,
) -> Tuple[List[str], Dict[str, List[List[Any]]], Dict[str, Any], List[Dict[str, Any]], List[Dict[str, Any]]]:
    names, grids, formulas = audit_verify._load_delivered_fast(path)
    failures: List[Dict[str, Any]] = []
    warnings: List[Dict[str, Any]] = []
    scan = audit_verify.scan_delivered_sheets(
        names,
        grids,
        formulas,
        allow_placeholders=False,
        stale_years=[],
        cutoff_date=None,
        failures=failures,
        warnings=warnings,
    )
    return names, grids, formulas, scan, failures, warnings


class TestBrokenRefErrors(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.path = Path(self._tmp.name) / "broken_ref_cases.xlsx"
        _build_all_cases_book(self.path)
        (
            self.names,
            self.grids,
            self.formulas,
            self.scan,
            self.failures,
            self.warnings,
        ) = _scan_workbook(self.path)
        self.errs = {
            f["location"]: f for f in self.failures if f.get("type") == "excel_error"
        }

    def _location(self, coord: str) -> str:
        return f"{CASE_SHEET}!{coord}"

    def _assert_not_error(self, *coords: str) -> None:
        for coord in coords:
            self.assertNotIn(
                self._location(coord),
                self.errs,
                f"{coord} 不应报 excel_error，实际: {self.errs.get(self._location(coord))}",
            )

    def _assert_error(self, coord: str, error_value: str, source: str) -> None:
        loc = self._location(coord)
        failure = self.errs.get(loc)
        self.assertIsNotNone(
            failure,
            f"{loc} 必须报 excel_error，实际错误项: {self.errs}",
        )
        assert failure is not None
        self.assertEqual(failure["type"], "excel_error")
        self.assertEqual(failure["errorValue"], error_value)
        self.assertEqual(failure["errorSource"], source)
        self.assertFalse(self.scan["excelErrors"]["passed"])
        self.assertEqual(self.scan["excelErrors"]["errorCount"], len(self.errs))

    def test_double_quoted_literals_not_reported(self) -> None:
        self._assert_not_error("A1", "B1")

    def test_single_quoted_sheet_names_not_reported(self) -> None:
        self._assert_not_error("A2", "B2")

    def test_mixed_formula_real_refs_detected(self) -> None:
        self._assert_error("A3", "#REF!", "formula_text")
        self._assert_error("B3", "#REF!", "formula_text")

    def test_cross_sheet_bad_reference_detected(self) -> None:
        self._assert_error("A4", "#REF!", "formula_text")

    def test_je_conditional_branch_detected_as_formula_text(self) -> None:
        # A5 有正常缓存值，B5 无缓存值；两者都必须拦截且标记公式文本来源
        self._assert_error("A5", "#REF!", "formula_text")
        self._assert_error("B5", "#REF!", "formula_text")

    def test_sumif_bad_criteria_detected_as_formula_text(self) -> None:
        self._assert_error("A6", "#REF!", "formula_text")

    def test_cached_error_cells_detected_as_cached_value(self) -> None:
        # A7 无公式、仅缓存 #REF!；B7 公式计算出 #REF!
        self._assert_error("A7", "#REF!", "cached_value")
        self._assert_error("B7", "#REF!", "cached_value")

    def test_spill_and_calc_detected_in_formula(self) -> None:
        self._assert_error("A8", "#SPILL!", "formula_text")
        self._assert_error("B8", "#CALC!", "formula_text")

    def test_full_inventory_matches_expected(self) -> None:
        expected = {
            self._location(coord)
            for coord in ("A3", "B3", "A4", "A5", "B5", "A6", "A7", "B7", "A8", "B8")
        }
        self.assertEqual(set(self.errs), expected)
        self.assertFalse(self.scan["excelErrors"]["passed"])
        self.assertEqual(self.scan["excelErrors"]["errorCount"], len(expected))
        for failure in self.errs.values():
            self.assertEqual(failure["type"], "excel_error")
            self.assertIn(failure["errorSource"], ("cached_value", "formula_text"))

    def test_error_regex_covers_error_tokens(self) -> None:
        for token in sorted(audit_verify.ERROR_TOKENS):
            for variant in (token, token.lower()):
                self.assertIsNotNone(
                    audit_verify.EXCEL_ERR_IN_FORMULA_RE.search(f"=1+{variant}"),
                    f"EXCEL_ERR_IN_FORMULA_RE 未覆盖 {variant}",
                )

    def test_group_pipeline_matches_normal_scan_on_all_cases(self) -> None:
        import xlsx_fast

        old_env = os.environ.pop("XLSX_FAST_WORKERS", None)
        old_min = audit_verify._GROUP_PIPELINE_MIN_XML_BYTES
        old_sheets = audit_verify._GROUP_PIPELINE_MIN_SHEETS
        old_max = audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES
        old_resolver = xlsx_fast._resolve_mp_workers
        try:
            audit_verify._GROUP_PIPELINE_MIN_XML_BYTES = 1
            audit_verify._GROUP_PIPELINE_MIN_SHEETS = 1
            audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES = 1024 * 1024 * 1024
            xlsx_fast._resolve_mp_workers = lambda *args: 2
            result = audit_verify._try_group_pipeline(self.path, [], None, False)
        finally:
            audit_verify._GROUP_PIPELINE_MIN_XML_BYTES = old_min
            audit_verify._GROUP_PIPELINE_MIN_SHEETS = old_sheets
            audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES = old_max
            xlsx_fast._resolve_mp_workers = old_resolver
            if old_env is not None:
                os.environ["XLSX_FAST_WORKERS"] = old_env

        self.assertIsNotNone(result)
        assert result is not None
        names, f_sparse, scan_checks, failures, warnings = result
        self.assertEqual(names, self.names)
        self.assertEqual(f_sparse, self.formulas)
        self.assertEqual(scan_checks, self.scan)
        self.assertEqual(failures, self.failures)
        self.assertEqual(warnings, self.warnings)


if __name__ == "__main__":
    unittest.main(verbosity=2)
