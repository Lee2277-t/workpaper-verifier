"""R1 阶段 sum_range_truncated 合成夹具回归测试。

所有工作簿均由 openpyxl 在临时目录动态生成，不含任何真实客户数据。
夹具只保留原模板（EY 商誉审定表 / HN 基本每股收益 / KA 递延所得税资产测算表）
的最小行标签与公式结构，用来锁定真实审计语义：

- 有效结构（无漏计）不应触发 sum_range_truncated；
- 真实漏计一条明细的变体必须触发，且 missedRows 包含被漏计行。
"""

from __future__ import annotations

import os
import re
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any, Dict, Iterable, List, Tuple

import openpyxl


TESTS_DIR = Path(__file__).resolve().parent
TOOLS_DIR = TESTS_DIR.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import audit_verify


def _set(cells: Dict[str, Any], coord: str, value: Any) -> None:
    cells[coord] = value


def _build_workbook(path: Path, sheets: Iterable[Tuple[str, Dict[str, Any]]]) -> None:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, cells in sheets:
        ws = wb.create_sheet(title)
        for coord, value in cells.items():
            ws[coord] = value
    wb.save(path)


def _verify(path: Path) -> Dict[str, Any]:
    # 当前 audit_verify.py 的公开验收入口是 verify_one；只做 SUM 截断相关扫描，
    # 不传模板 / 旧年份 / 基准日，避免无关检查干扰断言。
    return audit_verify.verify_one(delivered=str(path), stale_years=[], cutoff=None)


def _run_verify(sheets: Iterable[Tuple[str, Dict[str, Any]]]) -> Dict[str, Any]:
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "synthetic.xlsx"
        _build_workbook(path, sheets)
        return _verify(path)


def _truncated(result: Dict[str, Any]) -> List[Dict[str, Any]]:
    return [f for f in result.get("failures", []) if f.get("type") == "sum_range_truncated"]


def _assert_no_truncation(test: unittest.TestCase, result: Dict[str, Any]) -> None:
    hits = _truncated(result)
    test.assertEqual(
        hits,
        [],
        msg="无漏计的有效结构不应触发 sum_range_truncated，实际: " + repr(hits),
    )
    test.assertEqual(result["checks"]["sumRanges"]["truncatedCount"], 0)


def _assert_missed(
    test: unittest.TestCase,
    result: Dict[str, Any],
    sheet: str,
    cell: str,
    missed_row: int,
) -> None:
    hits = [
        f
        for f in _truncated(result)
        if f.get("sheet") == sheet and f.get("cell") == cell
    ]
    test.assertTrue(
        hits,
        msg=f"{sheet}!{cell} 应触发 sum_range_truncated，实际 failures={_truncated(result)}",
    )
    missed: set[int] = set()
    for hit in hits:
        missed.update(int(r) for r in hit.get("missedRows", []))
    test.assertIn(
        missed_row,
        missed,
        msg=f"{sheet}!{cell} 的 missedRows 应包含漏计行 {missed_row}，实际 {sorted(missed)}",
    )


# ---------------------------------------------------------------------------
# 1) EY 商誉审定表型：第 9 行 SUM 在上方，第 12 行账面价值反向依赖第 9 行
# ---------------------------------------------------------------------------


def _ey_cells(*, extra_detail: bool) -> Dict[str, Any]:
    c: Dict[str, Any] = {}
    _set(c, "A1", "商誉审定表（合成夹具）")
    _set(c, "A4", "项目")
    _set(c, "D4", "未审数")
    _set(c, "A8", "一、原始金额（账面原值）")
    _set(c, "D8", 100)
    _set(c, "A9", "二、减值准备")
    _set(c, "D9", "=SUM(D10:D11)")
    _set(c, "A10", "商誉减值明细A")
    _set(c, "D10", 30)
    _set(c, "A11", "商誉减值明细B")
    _set(c, "D11", 20)
    if extra_detail:
        _set(c, "A12", "商誉减值明细C（真实新增明细）")
        _set(c, "D12", 30)
        _set(c, "A13", "三、账面价值")
        _set(c, "D13", "=D8-D9")
    else:
        _set(c, "A12", "三、账面价值")
        _set(c, "D12", "=D8-D9")
    return c


# ---------------------------------------------------------------------------
# 2) HN 基本每股收益型：C29/D29 复合公式 + 第 28 行报告期月份数参数行
# ---------------------------------------------------------------------------


def _hn_cells(*, extra_detail: bool) -> Dict[str, Any]:
    c: Dict[str, Any] = {}
    _set(c, "A1", "基本每股收益（合成夹具）")
    _set(c, "A14", "计算发行在外的普通股加权平均数：")
    _set(c, "A15", "期初股份总数")
    _set(c, "C15", 1000)
    _set(c, "D15", 1000)
    _set(c, "A16", "报告期因公积金转增股本或股票股利分配等增加的股份数")
    _set(c, "C16", 0)
    _set(c, "D16", 0)
    _set(c, "A17", "报告期因发行限制性股票而增加的股份数")
    _set(c, "C17", 0)
    _set(c, "D17", 0)
    _set(c, "A18", "发行限制性股票增加股份下一月份起至报告期年末的月份数")
    _set(c, "A19", "报告期因同一控制下企业合并而发行的股份数")
    _set(c, "C19", 100)
    _set(c, "D19", 100)
    _set(c, "A20", "因同一控制下企业合并而发行新股增加股份下一月份起至报告期年末的月份数")
    _set(c, "A21", "报告期因发行新股或债转股等增加的股份数")
    _set(c, "C21", 200)
    _set(c, "D21", 200)
    _set(c, "A22", "发行新股或债转股等增加股份下一月份起至报告期年末的月份数")
    _set(c, "A23", "报告期因回购限制性股票而减少的股份数")
    _set(c, "C23", 0)
    _set(c, "D23", 0)
    _set(c, "A24", "回购限制性股票减少股份下一月份起至报告期年末的月份数")
    _set(c, "A25", "报告期因回购等减少的股份数")
    _set(c, "C25", 0)
    _set(c, "D25", 0)
    _set(c, "A26", "减少股份下一月份起至报告期年末的月份数")
    _set(c, "A27", "报告期缩股数")
    _set(c, "C27", 0)
    _set(c, "D27", 0)
    if extra_detail:
        # 真实同口径明细行（股份数）插在“报告期月份数”之前，未被 SUM(C15:C17) 覆盖
        _set(c, "A28", "报告期因发行限制性股票而增加的股份数（真实新增明细）")
        _set(c, "C28", 50)
        _set(c, "D28", 50)
    month_row = 29 if extra_detail else 28
    _set(c, f"A{month_row}", "报告期月份数")
    _set(c, f"B{month_row}", 22)
    _set(c, f"C{month_row}", 12)
    _set(c, f"D{month_row}", 12)
    total_row = month_row + 1
    _set(c, f"A{total_row}", "期末股份总数")
    _set(c, f"B{total_row}", 23)
    _set(c, f"C{total_row}", "=SUM(C15:C17)+C19+C21-C23-C25-C27")
    _set(c, f"D{total_row}", "=SUM(D15:D17)+D19+D21-D23-D25-D27")
    return c


# ---------------------------------------------------------------------------
# 3) KA 递延所得税资产测算表型：24/25 行嵌套组计 + 26-38 明细 + 39 行合计
# ---------------------------------------------------------------------------

KA_SHEETS = (
    "递延所得税资产测算表（期末）",
    "递延所得税资产测算表（期初）",
)


def _ka_cells(*, extra_detail: bool) -> Dict[str, Any]:
    c: Dict[str, Any] = {}
    shift = 1 if extra_detail else 0
    _set(c, "A1", "递延所得税资产测算表（合成夹具）")
    _set(c, "A4", "项目")
    _set(c, "B4", "期末未审数①")
    _set(c, "C4", "账面价值②")
    _set(c, "D4", "计税基础③")
    _set(c, "E4", "可抵扣差异④")
    _set(c, "F4", "未确认递延所得税资产的可抵扣差异")

    # 一、资产账面价值小于计税基础项目（6-23 行，完整保留真实分层结构）
    _set(c, "A6", "一、资产账面价值小于计税基础项目")
    _set(c, "A7", "1、与减值准备相关的资产类科目")
    _set(c, "A16", "2、与公允价值负向变动相关的资产类科目")
    _set(c, "A21", "3、资产账面价值小于计税基础的其他项目")
    for col in "BCDEFH":
        _set(c, f"{col}6", f"=+{col}7+{col}16+{col}21")
        _set(c, f"{col}7", f"=SUM({col}8:{col}15)")
        _set(c, f"{col}16", f"=SUM({col}17:{col}20)")
        _set(c, f"{col}21", f"=SUM({col}22:{col}23)")

    labels_8_15 = (
        "应收账款",
        "其他应收款",
        "长期应收款",
        "存货",
        "长期股权投资",
        "固定资产",
        "无形资产",
        "…….",
    )
    for row, label in enumerate(labels_8_15, start=8):
        _set(c, f"A{row}", label)
        _set(c, f"E{row}", f"=D{row}-C{row}")
        _set(c, f"H{row}", f"=E{row}-F{row}")

    labels_17_20 = (
        "交易性金融资产",
        "可供出售金融资产",
        "投资性房地产（公允价值计量）",
        "…….",
    )
    for row, label in enumerate(labels_17_20, start=17):
        _set(c, f"A{row}", label)
        _set(c, f"E{row}", f"=D{row}-C{row}")
        _set(c, f"H{row}", f"=E{row}-F{row}")

    for row in (22, 23):
        _set(c, f"A{row}", "…….")
        _set(c, f"E{row}", f"=D{row}-C{row}")
        _set(c, f"H{row}", f"=E{row}-F{row}")

    # 二、负债账面价值大于计税基础项目（24 行组计 / 25 行薪酬小计）
    _set(c, "A24", "二、负债账面价值大于计税基础项目")
    _set(c, "A25", "1、与薪酬相关的负债类科目")
    for col in "BCDEFH":
        _set(c, f"{col}24", f"={col}25+SUM({col}{29 + shift}:{col}{33 + shift})")
        # 变体中薪酬小计仍停留在 26:28，故意漏掉新增的第 29 行
        _set(c, f"{col}25", f"=SUM({col}26:{col}28)")

    labels_26_28 = (
        "计提未发放的工资",
        "可以结转以后年度税前扣除的职教经费",
        "…….",
    )
    for row, label in enumerate(labels_26_28, start=26):
        _set(c, f"A{row}", label)
        _set(c, f"E{row}", f"=D{row}-C{row}")
        _set(c, f"H{row}", f"=E{row}-F{row}")

    if extra_detail:
        # 薪酬小计组末尾新增的真实明细行；E/H 差额公式，其他列无值
        _set(c, "A29", "可以结转以后年度税前扣除的职工教育经费（真实新增明细）")
        _set(c, "E29", "=D29-C29")
        _set(c, "H29", "=E29-F29")

    labels_29_33 = (
        "2、预计负债",
        "3、预提的尚未支付的费用",
        "4、可以结转以后年度税前扣除的广告宣传费",
        "5、…….",
        "…….",
    )
    for row, label in zip(range(29, 34), labels_29_33):
        rr = row + shift
        _set(c, f"A{rr}", label)
        _set(c, f"E{rr}", f"=D{rr}-C{rr}")
        _set(c, f"H{rr}", f"=E{rr}-F{rr}")

    labels_34_38 = (
        "三、税前可弥补亏损",
        "四、……",
        "五、……",
        "六、……",
        "七、……",
    )
    for row, label in zip(range(34, 39), labels_34_38):
        rr = row + shift
        _set(c, f"A{rr}", label)
        _set(c, f"E{rr}", f"=D{rr}-C{rr}")
        _set(c, f"H{rr}", f"=E{rr}-F{rr}")

    # 第 39 行合计（变体中整体下移到第 40 行）
    total_row = 39 + shift
    _set(c, f"A{total_row}", "合计")
    for col in "BCDEFH":
        refs = ["6", "24"] + [str(r + shift) for r in range(34, 39)]
        _set(c, f"{col}{total_row}", "=" + "+".join(f"{col}{r}" for r in refs))
    return c


def _ka_cells_e24_missing_row34() -> Dict[str, Any]:
    """KA 原结构在第 33 行后插入一条真实明细（第 34 行），后续行整体下移一行。

    E24/H24 的 `=SUM(...29:33)` 未随之下延，因此第 34 行必须被拦截为漏计；
    E25/H25 的新增明细本不在其范围内或被父级加总覆盖，不得误报。
    """
    base = _ka_cells(extra_detail=False)
    shifted: Dict[str, Any] = {}
    for coord, val in base.items():
        m = re.fullmatch(r"([A-Z]+)(\d+)", coord)
        assert m is not None
        col, row = m.group(1), int(m.group(2))
        new_row = row + 1 if row >= 34 else row
        shifted[f"{col}{new_row}"] = val
    for coord in list(shifted.keys()):
        m = re.fullmatch(r"([A-Z]+)(\d+)", coord)
        assert m is not None
        row = int(m.group(2))
        val = shifted[coord]
        if not (isinstance(val, str) and val.startswith("=")):
            continue
        if 35 <= row <= 39:
            old_row = row - 1
            shifted[coord] = re.sub(rf"(?<=[A-Z]){old_row}(?!\d)", str(row), val)
        elif row == 40:
            shifted[coord] = re.sub(
                r"(?<=[A-Z])(\d+)",
                lambda mm: str(int(mm.group(1)) + 1)
                if 34 <= int(mm.group(1)) <= 38
                else mm.group(1),
                val,
            )
    shifted["A34"] = "其他与负债相关的真实新增明细"
    shifted["E34"] = "=D34-C34"
    shifted["H34"] = "=E34-F34"
    return shifted


class TestSumRangeCases(unittest.TestCase):
    # ---- 1) EY 商誉型成对样本 ----
    def test_ey_original_structure_no_false_positive(self):
        res = _run_verify([("商誉审定表", _ey_cells(extra_detail=False))])
        _assert_no_truncation(self, res)

    def test_ey_variant_missing_detail_row_detected(self):
        res = _run_verify([("商誉审定表", _ey_cells(extra_detail=True))])
        _assert_missed(self, res, "商誉审定表", "D9", 12)
        hits = [
            f
            for f in _truncated(res)
            if f.get("sheet") == "商誉审定表" and f.get("cell") == "D9"
        ]
        self.assertTrue(hits)
        for hit in hits:
            self.assertEqual(hit.get("missedRows"), [12])

    # ---- 2) HN 基本每股收益型成对样本 ----
    def test_hn_untyped_month_constant_still_intercepted(self):
        res = _run_verify([("基本每股收益", _hn_cells(extra_detail=False))])
        # 第 28 行仅为无类型常量（报告期月份数/参数），没有纯公式代数证明可豁免，
        # 必须继续保留拦截，防止未来误加关键词/常量放行破坏审核严谨性。
        _assert_missed(self, res, "基本每股收益", "C29", 28)
        _assert_missed(self, res, "基本每股收益", "D29", 28)

    def test_hn_variant_missing_detail_row_detected(self):
        res = _run_verify([("基本每股收益", _hn_cells(extra_detail=True))])
        _assert_missed(self, res, "基本每股收益", "C30", 28)
        _assert_missed(self, res, "基本每股收益", "D30", 28)

    # ---- 3) KA 递延所得税资产型成对样本 ----
    def test_ka_original_structure_no_false_positive(self):
        res = _run_verify([(title, _ka_cells(extra_detail=False)) for title in KA_SHEETS])
        _assert_no_truncation(self, res)

    def test_ka_variant_missing_detail_row_detected(self):
        res = _run_verify([(title, _ka_cells(extra_detail=True)) for title in KA_SHEETS])
        for title in KA_SHEETS:
            truncated = [f for f in _truncated(res) if f.get("sheet") == title]
            self.assertEqual({f.get("cell") for f in truncated}, {"E25", "H25"})
            for cell in ("E25", "H25"):
                _assert_missed(self, res, title, cell, 29)
                hits = [f for f in truncated if f.get("cell") == cell]
                self.assertTrue(hits)
                for hit in hits:
                    self.assertEqual(hit.get("missedRows"), [29])
            for parent_cell in ("E24", "H24"):
                self.assertFalse(
                    [f for f in truncated if f.get("cell") == parent_cell],
                    msg=f"{title}!{parent_cell} 不应误报，实际 {truncated}",
                )

    def test_ka_parent_group_missing_row34_detected(self):
        res = _run_verify(
            [(title, _ka_cells_e24_missing_row34()) for title in KA_SHEETS]
        )
        for title in KA_SHEETS:
            truncated = [f for f in _truncated(res) if f.get("sheet") == title]
            self.assertEqual({f.get("cell") for f in truncated}, {"E24", "H24"})
            for cell in ("E24", "H24"):
                _assert_missed(self, res, title, cell, 34)
                hits = [f for f in truncated if f.get("cell") == cell]
                self.assertTrue(hits)
                for hit in hits:
                    self.assertEqual(hit.get("missedRows"), [34])
            for salary_cell in ("E25", "H25"):
                self.assertFalse(
                    [f for f in truncated if f.get("cell") == salary_cell],
                    msg=f"{title}!{salary_cell} 不应误报，实际 {truncated}",
                )

    # ---- 4) 多参数跳行 SUM(D5:D6,D8:D9) ----
    def test_multi_arg_sum_skipped_rows_no_false_positive(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D1": "金额",
            "A5": "明细1",
            "D5": 10,
            "A6": "明细2",
            "D6": 20,
            "A7": "（跳行说明，不参与合计）",
            "A8": "明细3",
            "D8": 30,
            "A9": "明细4",
            "D9": 40,
            "A11": "合计",
            "D11": "=SUM(D5:D6,D8:D9)",
        }
        res = _run_verify([("附注", cells)])
        _assert_no_truncation(self, res)

    def test_multi_arg_sum_tail_detail_detected(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D1": "金额",
            "A5": "明细1",
            "D5": 10,
            "A6": "明细2",
            "D6": 20,
            "A7": "（跳行说明，不参与合计）",
            "A8": "明细3",
            "D8": 30,
            "A9": "明细4",
            "D9": 40,
            "A10": "遗漏明细5（真实新增明细）",
            "D10": 99,
            "A11": "合计",
            "D11": "=SUM(D5:D6,D8:D9)",
        }
        res = _run_verify([("附注", cells)])
        _assert_missed(self, res, "附注", "D11", 10)

    # ---- 5) 空行 / 分组标题分隔的相邻组（SUM 在上方与下方两种方向） ----
    def test_blank_separated_groups_sum_above_no_false_positive(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D1": "金额",
            "A3": "一组小计",
            "D3": "=SUM(D4:D5)",
            "A4": "一组明细1",
            "D4": 10,
            "A5": "一组明细2",
            "D5": 20,
            # 第 6 行空行 + 第 7 行分组标题隔离相邻组
            "A7": "二、其他项目",
            "A8": "二组明细1",
            "D8": 100,
            "A9": "二组明细2",
            "D9": 200,
        }
        res = _run_verify([("明细", cells)])
        _assert_no_truncation(self, res)

    def test_blank_separated_groups_sum_below_no_false_positive(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D1": "金额",
            "A3": "一组明细1",
            "D3": 10,
            "A4": "一组明细2",
            "D4": 20,
            "A5": "一组小计",
            "D5": "=SUM(D3:D4)",
            # 第 6 行空行隔离相邻两组
            "A8": "二组明细1",
            "D8": 100,
            "A9": "二组明细2",
            "D9": 200,
            "A10": "二组小计",
            "D10": "=SUM(D8:D9)",
        }
        res = _run_verify([("明细", cells)])
        _assert_no_truncation(self, res)

    def test_blank_row_inside_bottom_sum_table_catches_omitted_row(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D1": "金额",
            "A3": "明细1",
            "D3": 10,
            "A4": "明细2",
            "D4": 20,
            # 第 5 行空行不应让下方 SUM 停止向上扫描
            "A6": "漏计明细3",
            "D6": 50,
            "A7": "明细小计",
            "D7": "=SUM(D3:D4)",
        }
        res = _run_verify([("明细", cells)])
        _assert_missed(self, res, "明细", "D7", 6)

    def test_same_group_adjacent_detail_sum_above_detected(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D1": "金额",
            "A3": "一组小计",
            "D3": "=SUM(D4:D5)",
            "A4": "一组明细1",
            "D4": 10,
            "A5": "一组明细2",
            "D5": 20,
            "A6": "一组明细3（同组真实新增明细）",
            "D6": 30,
            "A8": "二、其他项目",
            "A9": "二组明细1",
            "D9": 100,
            "A10": "二组明细2",
            "D10": 200,
        }
        res = _run_verify([("明细", cells)])
        _assert_missed(self, res, "明细", "D3", 6)

    def test_same_group_adjacent_detail_sum_below_detected(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D1": "金额",
            "A2": "一、与薪酬相关的负债（明细）",
            "A3": "计提未发放的工资",
            "D3": 10,
            "A4": "可以结转以后年度税前扣除的职教经费",
            "D4": 20,
            "A5": "同组真实新增明细",
            "D5": 30,
            "A6": "薪酬相关负债小计",
            "D6": "=SUM(D3:D4)",
            "A8": "二、其他项目",
            "A9": "其他项目-预计负债",
            "D9": 50,
        }
        res = _run_verify([("明细", cells)])
        _assert_missed(self, res, "明细", "D6", 5)

    # ---- 6) 间接依赖链（同列多级派生）与真漏算对比 ----
    def test_indirect_dependency_chain_no_false_positive(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D1": "金额",
            "A8": "一、原始金额",
            "D8": 100,
            "A9": "二、减值准备",
            "D9": "=SUM(D10:D11)",
            "A10": "减值明细1",
            "D10": 10,
            "A11": "减值明细2",
            "D11": 20,
            # 多级间接依赖：D12 -> D13 -> D14 -> D9
            "A12": "调整后金额一",
            "D12": "=D13",
            "A13": "调整后金额二",
            "D13": "=D14",
            "A14": "三、账面价值",
            "D14": "=D8-D9",
        }
        res = _run_verify([("明细", cells)])
        _assert_no_truncation(self, res)

    def test_indirect_dependency_chain_with_real_missed_detail_detected(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D1": "金额",
            "A8": "一、原始金额",
            "D8": 100,
            "A9": "二、减值准备",
            "D9": "=SUM(D10:D11)",
            "A10": "减值明细1",
            "D10": 10,
            "A11": "减值明细2",
            "D11": 20,
            "A12": "减值明细3（真实新增明细）",
            "D12": 30,
            # 依赖链：D13 -> D14 -> D15 -> D9
            "A13": "调整后金额一",
            "D13": "=D14",
            "A14": "调整后金额二",
            "D14": "=D15",
            "A15": "三、账面价值",
            "D15": "=D8-D9",
        }
        res = _run_verify([("明细", cells)])
        _assert_missed(self, res, "明细", "D9", 12)
        hits = [
            f
            for f in _truncated(res)
            if f.get("sheet") == "明细" and f.get("cell") == "D9"
        ]
        self.assertTrue(hits)
        for hit in hits:
            self.assertEqual(hit.get("missedRows"), [12])

    # ---- 7) 反例回归：没有纯公式代数证明时不得豁免真实漏计 ----
    def test_g1_non_sum_formula_detail_missing_detected(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D1": "金额",
            "A3": "小计",
            "D3": "=SUM(D4:D5)",
            "A4": "明细1",
            "D4": 10,
            "A5": "明细2",
            "D5": 20,
            "A6": "明细3（非 SUM 公式）",
            "B6": 15,
            "D6": "=B6*2",
        }
        res = _run_verify([("附注", cells)])
        _assert_missed(self, res, "附注", "D3", 6)

    def test_g4_positive_sum_without_parent_summary_catches_tail(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "B1": "金额",
            "A5": "小计",
            "B5": "=B6+SUM(B8:B9)",
            "A6": "明细1",
            "B6": 10,
            "A8": "明细2",
            "B8": 20,
            "A9": "明细3",
            "B9": 30,
            "A10": "明细4（真实新增）",
            "B10": 99,
        }
        res = _run_verify([("附注", cells)])
        _assert_missed(self, res, "附注", "B5", 10)

    def test_g5_downstream_ratio_formula_does_not_exempt_missed_detail(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "B1": "金额",
            "A2": "小计",
            "B2": "=SUM(B3:B3)",
            "A3": "明细1",
            "B3": 10,
            "A4": "漏计明细2",
            "B4": 30,
            "A5": "比率",
            "B5": "=IF(B2>0,B4/B2,0)",
        }
        res = _run_verify([("附注", cells)])
        _assert_missed(self, res, "附注", "B2", 4)

    def test_g6_month_label_real_detail_still_intercepted(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D1": "金额",
            "A2": "小计",
            "D2": "=SUM(D3:D3)",
            "A3": "明细1",
            "D3": 10,
            "A4": "报告期月份数（真实新增明细）",
            "D4": 12,
        }
        res = _run_verify([("附注", cells)])
        _assert_missed(self, res, "附注", "D2", 4)

    def test_g8_string_literal_not_treated_as_cycle_dependency(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "A5": "=SUM(A6:A6)",
            "A6": 10,
            "A7": '=100+IF("A5"="x",0,0)',
        }
        res = _run_verify([("附注", cells)])
        _assert_missed(self, res, "附注", "A5", 7)

    def test_indirect_string_reference_not_static_dependency(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "D9": "=SUM(D10:D10)",
            "D10": 10,
            "D11": '=INDIRECT("D9")+1',
        }
        res = _run_verify([("附注", cells)])
        _assert_missed(self, res, "附注", "D9", 11)

    def test_g9_independent_review_sum_does_not_exempt_main_missing_detail(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "B1": "金额",
            "A2": "明细1",
            "B2": 10,
            "A3": "明细2",
            "B3": 20,
            "A4": "明细3（漏计）",
            "B4": 30,
            "A5": "主表小计",
            "B5": "=SUM(B2:B3)",
            "A6": "独立复核汇总",
            "B6": "=SUM(B2:B4)",
        }
        res = _run_verify([("附注", cells)])
        _assert_missed(self, res, "附注", "B5", 4)

    def test_subtraction_check_formula_does_not_exempt_missing_detail(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "B1": "金额",
            "A2": "明细1",
            "B2": 10,
            "A3": "明细2",
            "B3": 20,
            "A4": "漏计明细3",
            "B4": 30,
            "A5": "小计",
            "B5": "=SUM(B2:B3)",
            "A10": "减法核对",
            "B10": "=B5-B4",
        }
        res = _run_verify([("附注", cells)])
        _assert_missed(self, res, "附注", "B5", 4)

    def test_overlapping_parent_sum_does_not_exempt_missing_detail(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "B1": "金额",
            "A5": "小计",
            "B5": "=SUM(B6:B7)",
            "A6": "明细1",
            "B6": 10,
            "A7": "明细2",
            "B7": 20,
            "A8": "漏计明细3",
            "B8": 30,
            "A10": "重叠汇总",
            "B10": "=SUM(B5:B9)",
        }
        res = _run_verify([("附注", cells)])
        _assert_missed(self, res, "附注", "B5", 8)

    def test_mixed_derived_cycle_candidate_catches_only_real_missed_row(self):
        cells: Dict[str, Any] = {
            "A1": "项目",
            "A8": "一、原始金额",
            "D8": 100,
            "A9": "二、减值准备",
            "D9": "=SUM(D10:D11)",
            "A10": "明细1",
            "D10": 10,
            "A11": "明细2",
            "D11": 20,
            "A12": "真实漏计明细",
            "D12": 30,
            "A13": "三、账面价值",
            "D13": "=D8-D9",
        }
        res = _run_verify([("附注", cells)])
        _assert_missed(self, res, "附注", "D9", 12)
        hits = [
            f
            for f in _truncated(res)
            if f.get("sheet") == "附注" and f.get("cell") == "D9"
        ]
        self.assertTrue(hits)
        for hit in hits:
            self.assertEqual(hit.get("missedRows"), [12])

    def test_group_pipeline_matches_normal_scan_on_ey_ka_workbook(self):
        with tempfile.TemporaryDirectory() as tmp:
            wb_path = Path(tmp) / "ey_ka_pipeline.xlsx"
            _build_workbook(
                wb_path,
                [
                    ("商誉审定表", _ey_cells(extra_detail=True)),
                    (KA_SHEETS[0], _ka_cells(extra_detail=True)),
                    (KA_SHEETS[1], _ka_cells(extra_detail=True)),
                ],
            )

            normal_names, normal_grids, normal_f = (
                audit_verify._load_delivered_fast(wb_path)
            )
            normal_failures: List[Dict[str, Any]] = []
            normal_warnings: List[Dict[str, Any]] = []
            normal_scan = audit_verify.scan_delivered_sheets(
                normal_names,
                normal_grids,
                normal_f,
                allow_placeholders=False,
                stale_years=[],
                cutoff_date=None,
                failures=normal_failures,
                warnings=normal_warnings,
            )

            old_env = os.environ.pop("XLSX_FAST_WORKERS", None)
            old_min = audit_verify._GROUP_PIPELINE_MIN_XML_BYTES
            old_sheets = audit_verify._GROUP_PIPELINE_MIN_SHEETS
            old_max = audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES
            import xlsx_fast

            old_resolver = xlsx_fast._resolve_mp_workers
            try:
                audit_verify._GROUP_PIPELINE_MIN_XML_BYTES = 1
                audit_verify._GROUP_PIPELINE_MIN_SHEETS = 1
                audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES = 1024 * 1024 * 1024
                xlsx_fast._resolve_mp_workers = lambda *args: 2
                result = audit_verify._try_group_pipeline(wb_path, [], None, False)
            finally:
                audit_verify._GROUP_PIPELINE_MIN_XML_BYTES = old_min
                audit_verify._GROUP_PIPELINE_MIN_SHEETS = old_sheets
                audit_verify._GROUP_PIPELINE_MAX_SHEET_BYTES = old_max
                xlsx_fast._resolve_mp_workers = old_resolver
                if old_env is not None:
                    os.environ["XLSX_FAST_WORKERS"] = old_env

            self.assertIsNotNone(result)
            names, f_sparse, scan_checks, failures, warnings = result
            self.assertEqual(names, normal_names)
            self.assertEqual(f_sparse, normal_f)
            self.assertEqual(scan_checks, normal_scan)
            self.assertEqual(failures, normal_failures)
            self.assertEqual(warnings, normal_warnings)

    def test_dash_placeholder_is_section_break_not_missed_detail(self):
        """EU pattern: pure dash '—' is non-numeric text ignored by Excel SUM."""
        cells: Dict[str, Any] = {
            "A1": "项目", "B1": "公允价值变动",
            "A10": "公允价值变动", "B10": "=ROUND(SUM(B11:B12),2)",
            "A11": "明细1", "B11": 100,
            "A12": "明细2", "B12": 200,
            "A13": "账面价值", "B13": "—",
        }
        res = _run_verify([("明细表", cells)])
        self.assertEqual([f for f in res["failures"] if f.get("type") == "sum_range_truncated"], [])

        # Counterexample: if B13 holds a real numeric value (even 0 or 50), MUST intercept.
        cells_num = dict(cells, B13=50)
        res_num = _run_verify([("明细表", cells_num)])
        _assert_missed(self, res_num, "明细表", "B10", 13)

    def test_sumif_subset_of_covered_rows_exempted_but_non_subset_intercepted(self):
        """EI3 pattern vs KF pattern: SUMIF whose sum_range is strictly inside
        cov_rows is a provable derived subtotal; SUMIFS outside cov_rows is NOT."""
        # EI3 pattern: F10 sums F13:F15; F16/F17 are SUMIF over F13:F15 -> provably derived.
        ei3_cells: Dict[str, Any] = {
            "D12": "类型", "F12": "借方", "G12": "贷方",
            "F10": '=IF(SUM(F13:F15)=SUM(G13:G15),"借贷平衡",SUM(F13:F15)-SUM(G13:G15))',
            "D13": "重分类", "F13": 100, "G13": 100,
            "D14": "审计调整", "F14": 200, "G14": 200,
            "D15": "重分类", "F15": 50, "G15": 50,
            "D16": "重分类", "F16": "=SUMIF($D$13:$D$15,$D$16,F13:F15)", "G16": "=SUMIF($D$13:$D$15,$D$16,G13:G15)",
            "D17": "审计调整", "F17": "=SUMIF($D$13:$D$15,$D$17,F13:F15)", "G17": "=SUMIF($D$13:$D$15,$D$17,G13:G15)",
        }
        res_ei3 = _run_verify([("调整分录汇总", ei3_cells)])
        self.assertEqual([f for f in res_ei3["failures"] if f.get("type") == "sum_range_truncated"], [])

        # KF counterexample: F18 sums ONLY F16:F16, missing sibling F17 whose sum_range is F13:F15 (not in {16}).
        kf_cells = dict(ei3_cells)
        kf_cells["F10"] = "平衡"
        kf_cells["F18"] = "=ROUND(SUM(F16:F16)-SUM(G16:G16),2)"
        res_kf = _run_verify([("调整分录汇总", kf_cells)])
        _assert_missed(self, res_kf, "调整分录汇总", "F18", 17)

    def test_child_sum_covered_rows_exempted_but_uncovered_sibling_caught(self):
        """EC/ED/KE pattern: B22=ROUND(SUM(B23:B25),2) already contains B23:B25,
        so B26=ROUND(SUM(B21:B22),2) must NOT flag B23:B25, while missing B27 IS caught."""
        cells: Dict[str, Any] = {
            "A21": "单项计提", "B21": 100,
            "A22": "按组合计提", "B22": "=ROUND(SUM(B23:B25),2)",
            "A23": "其中：组合1", "B23": 10,
            "A24": "组合2", "B24": 20,
            "A25": "组合3", "B25": 30,
            "A26": "合计", "B26": "=ROUND(SUM(B21:B22),2)",
        }
        res_ok = _run_verify([("坏账准备", cells)])
        _assert_no_truncation(self, res_ok)

        cells_bad = dict(cells)
        cells_bad["A26"] = "其他组合"
        cells_bad["B26"] = 40
        cells_bad["A27"] = "合计"
        cells_bad["B27"] = "=ROUND(SUM(B21:B22),2)"
        res_bad = _run_verify([("坏账准备", cells_bad)])
        _assert_missed(self, res_bad, "坏账准备", "B27", 26)

    def test_explicit_plus_term_covered_exempted_but_minus_intercepted(self):
        """EI1 old pattern: B11 = SUMIF(...)+B12 covers B12; subtraction -B12 MUST NOT exempt."""
        cells: Dict[str, Any] = {
            "A10": "存货A", "B10": 100,
            "A11": "其他", "B11": "=SUMIF($A$1:$A$2,$A11,$B$1:$B$2)+B12",
            "A12": "土地储备", "B12": 50,
            "A13": "合计", "B13": "=ROUND(SUM(B10:B11),2)",
        }
        res_ok = _run_verify([("披露1", cells)])
        _assert_no_truncation(self, res_ok)

        cells_sub = dict(cells, B11="=SUMIF($A$1:$A$2,$A11,$B$1:$B$2)-B12", A12="未覆盖明细")
        res_sub = _run_verify([("披露1", cells_sub)])
        _assert_missed(self, res_sub, "披露1", "B13", 12)

    def test_semantic_section_breaks_and_counterexamples(self):
        """Reconciliation rows, Chinese numeral heading shifts, and memo '其中：'/'加：' break cleanly."""
        # 1) Chinese numeral heading transition: 一、... stops at 二、...
        sec_cells: Dict[str, Any] = {
            "B6": "一、账面余额合计", "C6": "=SUM(C7:C8)",
            "B7": "明细A", "C7": 100,
            "B8": "明细B", "C8": 200,
            "B9": "二、坏账准备", "C9": 30,
        }
        _assert_no_truncation(self, _run_verify([("审定表", sec_cells)]))
        # Counterexample: grand total '合计' MUST NOT stop at '二、坏账准备' if unlabeled?
        # Here C6 labeled '合计' does NOT start with '一、', so C9 IS caught as missed row.
        grand_cells = dict(sec_cells, B6="合计")
        _assert_missed(self, _run_verify([("审定表", grand_cells)]), "审定表", "C6", 9)

        # 2) Reconciliation row after bottom-total stops cleanly
        recon_cells: Dict[str, Any] = {
            "B3": "小计", "C3": "=ROUND(SUM(C4:C5),2)",
            "B4": "项目A", "C4": 10,
            "B5": "项目B", "C5": 20,
            "B6": "与披露1核对", "C6": 30,
        }
        _assert_no_truncation(self, _run_verify([("披露2", recon_cells)]))

        # 3) '其中：' memo row immediately after covered row stops cleanly
        memo_cells: Dict[str, Any] = {
            "B6": "递延所得税费用", "H6": 10,
            "B7": "当期所得税费用", "H7": 20,
            "B8": "其中：本期应纳", "H8": 15,
            "B9": "合计", "H9": "=ROUND(SUM(H6:H7),2)",
        }
        _assert_no_truncation(self, _run_verify([("所得税审定表", memo_cells)]))
        # Counterexample: ordinary detail row between H7 and H9 MUST still be caught
        missed_cells = dict(memo_cells, B8="附加调整费用")
        _assert_missed(self, _run_verify([("所得税审定表", missed_cells)]), "所得税审定表", "H9", 8)

    def test_sum_plus_args_and_reconciliation_checks_with_counterexamples(self):
        """EH old SUM(E33+E34+E40), FF IF(B4>=SUM(B5:B10),TRUE,...), and EB new cross-sheet control row."""
        # 1) EH old: E41=ROUND(SUM(E33+E34+E40),2) makes E40 a non-overlapping sibling of E34
        eh_cells: Dict[str, Any] = {
            "D33": "单项", "E33": 10,
            "D34": "组合合计", "E34": "=SUM(E35:E39)",
            "D35": "c1", "E35": 1, "D36": "c2", "E36": 2,
            "D37": "c3", "E37": 3, "D38": "c4", "E38": 4, "D39": "c5", "E39": 5,
            "D40": "组合6", "E40": 6,
            "D41": "合计", "E41": "=ROUND(SUM(E33+E34+E40),2)",
        }
        _assert_no_truncation(self, _run_verify([("明细表", eh_cells)]))
        # Counterexample: if E41 omits E40, E34 MUST catch E40
        eh_bad = dict(eh_cells, E41="=ROUND(SUM(E33+E34),2)")
        _assert_missed(self, _run_verify([("明细表", eh_bad)]), "明细表", "E34", 40)

        # 2) FF 披露2!B21: IF(B4>=SUM(B5:B10),TRUE,B4-SUM(B5:B10)) is a sanity check, not a column total
        ff_cells: Dict[str, Any] = {
            "A4": "社保", "B4": 100,
            "A5": "医疗", "B5": 50,
            "A6": "工伤", "B6": 20,
            "A7": "公积金", "B7": 30,
            "A8": "核对", "B8": "=IF(B4>=SUM(B5:B6),TRUE,B4-SUM(B5:B6))",
        }
        _assert_no_truncation(self, _run_verify([("披露2", ff_cells)]))

        # 3) EB new 披露4!K9: cross-sheet control line checked by K16=IF(K15-K3-K9=0,TRUE,...)
        eb_cells: Dict[str, Any] = {
            "A3": "分类小计", "K3": 10,
            "A9": "指定小计", "K9": "=ROUND(SUM(K10:K11),2)",
            "A10": "a", "K10": 20, "A11": "b", "K11": 30,
            "K12": "=披露2!D3+披露2!D9",
            "K13": "=IF(K12-K3-K9=0,TRUE,K12-K3-K9)",
        }
        _assert_no_truncation(self, _run_verify([("披露4", eb_cells)]))
        # Counterexample: same-sheet line without cross-sheet control check MUST still be caught
        eb_bad = dict(eb_cells, K12="=K10+K11")
        _assert_missed(self, _run_verify([("披露4", eb_bad)]), "披露4", "K9", 12)


if __name__ == "__main__":
    unittest.main(verbosity=2)
