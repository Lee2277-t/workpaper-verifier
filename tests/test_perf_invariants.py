"""R4 阶段性能不变式测试：同一模板在 verify_one 中只做一次 SHA-256。"""

from __future__ import annotations

import copy
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any, Dict
from unittest import mock

import openpyxl

TESTS_DIR = Path(__file__).resolve().parent
TOOLS_DIR = TESTS_DIR.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import audit_verify


def _build_template(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细表"
    ws["A1"] = "项目"
    ws["B1"] = "金额"
    ws["A2"] = "收入"
    ws["B2"] = 100
    ws["A3"] = "成本"
    ws["B3"] = 50
    ws["A4"] = "合计"
    ws["B4"] = "=B2+B3"
    wb.save(path)


def _cache_payload() -> str:
    return json.dumps(
        {"sheets": [{"name": "明细表", "formulaTuples": [[4, 2, "=B2+B3"]]}]},
        ensure_ascii=False,
    )


def _normalize_checks(result: Dict[str, Any]) -> Dict[str, Any]:
    checks = copy.deepcopy(result["checks"])
    fp = checks.get("formulaPreservation")
    if isinstance(fp, dict):
        fp.pop("templateCacheHit", None)
    return checks


class TestVerifyOneTemplateHashInvariant(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = Path(self._tmp.name)
        self.tpl = self.tmp / "template.xlsx"
        _build_template(self.tpl)
        self.cache_dir = self.tmp / "cache"
        self.cache_dir.mkdir()

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def _delivered_copy(self, name: str = "delivered.xlsx") -> Path:
        dst = self.tmp / name
        shutil.copyfile(self.tpl, dst)
        return dst

    def _count_hash_calls(self, delivered: Path, cache_dir: Path):
        orig = audit_verify._file_sha256
        with mock.patch.object(audit_verify, "_file_sha256", side_effect=orig) as mocked:
            result = audit_verify.verify_one(
                delivered=str(delivered),
                template=str(self.tpl),
                cache_dir=cache_dir,
            )
        return result, mocked

    def test_cache_miss_hashes_template_once(self) -> None:
        delivered = self._delivered_copy()
        result, mocked = self._count_hash_calls(delivered, self.cache_dir)
        self.assertEqual(mocked.call_count, 1)
        self.assertTrue(result["passed"])
        self.assertEqual(result["failures"], [])
        self.assertEqual(result["warnings"], [])
        fp = result["checks"]["formulaPreservation"]
        self.assertTrue(fp["passed"])
        self.assertFalse(fp["templateCacheHit"])
        self.assertEqual(fp["templateFormulaCount"], 1)
        self.assertEqual(fp["failureCount"], 0)

    def test_cache_hit_hashes_template_once(self) -> None:
        sha = audit_verify._file_sha256(self.tpl)
        (self.cache_dir / f"{sha}.json").write_text(
            _cache_payload(), encoding="utf-8"
        )
        delivered = self._delivered_copy()
        result, mocked = self._count_hash_calls(delivered, self.cache_dir)
        self.assertEqual(mocked.call_count, 1)
        self.assertTrue(result["passed"])
        self.assertEqual(result["failures"], [])
        fp = result["checks"]["formulaPreservation"]
        self.assertTrue(fp["passed"])
        self.assertTrue(fp["templateCacheHit"])
        self.assertEqual(fp["templateFormulaCount"], 1)
        self.assertEqual(fp["failureCount"], 0)

    def test_samefile_no_cache_hashes_template_once(self) -> None:
        result, mocked = self._count_hash_calls(self.tpl, self.cache_dir)
        self.assertEqual(mocked.call_count, 1)
        self.assertTrue(result["passed"])
        self.assertEqual(result["failures"], [])

    def test_cache_hit_and_miss_produce_identical_contract(self) -> None:
        delivered = self._delivered_copy()
        miss_result, _ = self._count_hash_calls(delivered, self.cache_dir)

        sha = audit_verify._file_sha256(self.tpl)
        cache_file = self.cache_dir / f"{sha}.json"
        cache_file.write_text(_cache_payload(), encoding="utf-8")
        hit_result, _ = self._count_hash_calls(delivered, self.cache_dir)

        self.assertEqual(miss_result["passed"], hit_result["passed"])
        self.assertTrue(miss_result["passed"])
        self.assertEqual(miss_result["failures"], hit_result["failures"])
        self.assertEqual(miss_result["warnings"], hit_result["warnings"])
        self.assertEqual(
            _normalize_checks(miss_result), _normalize_checks(hit_result)
        )

    def test_overwritten_formula_contract_unchanged(self) -> None:
        delivered = self._delivered_copy("broken.xlsx")
        wb = openpyxl.load_workbook(delivered)
        wb["明细表"]["B4"] = 70
        wb.save(delivered)

        result, mocked = self._count_hash_calls(delivered, self.cache_dir)
        self.assertEqual(mocked.call_count, 1)
        self.assertFalse(result["passed"])
        hits = [
            f
            for f in result["failures"]
            if f.get("type") == "formula_overwritten_or_deleted"
        ]
        self.assertEqual(len(hits), 1)
        hit = hits[0]
        self.assertEqual(hit["sheet"], "明细表")
        self.assertEqual(hit["cell"], "B4")
        self.assertEqual(hit["location"], "明细表!B4")
        self.assertEqual(hit["templateFormula"], "=B2+B3")
        fp = result["checks"]["formulaPreservation"]
        self.assertFalse(fp["passed"])
        self.assertEqual(fp["failureCount"], 1)
        self.assertEqual(fp["templateFormulaCount"], 1)

        sha = audit_verify._file_sha256(self.tpl)
        (self.cache_dir / f"{sha}.json").write_text(
            _cache_payload(), encoding="utf-8"
        )
        hit_result, hit_mocked = self._count_hash_calls(delivered, self.cache_dir)
        self.assertEqual(hit_mocked.call_count, 1)
        self.assertEqual(result["passed"], hit_result["passed"])
        self.assertEqual(result["failures"], hit_result["failures"])
        self.assertEqual(
            _normalize_checks(result), _normalize_checks(hit_result)
        )

    def test_helpers_accept_template_sha_backward_compatibly(self) -> None:
        sha = audit_verify._file_sha256(self.tpl)

        orig = audit_verify._file_sha256
        with mock.patch.object(audit_verify, "_file_sha256", side_effect=orig) as mocked:
            path_without = audit_verify._template_cache_file(self.tpl, self.cache_dir)
            path_with = audit_verify._template_cache_file(
                self.tpl, self.cache_dir, template_sha=sha
            )
        self.assertEqual(path_without, path_with)
        self.assertEqual(mocked.call_count, 1)  # 仅未传摘要时回退计算

        with mock.patch.object(audit_verify, "_file_sha256", side_effect=orig) as mocked:
            loaded_without = audit_verify._load_template_formulas_map(
                self.tpl, self.cache_dir
            )
            calls_without = mocked.call_count
            loaded_with = audit_verify._load_template_formulas_map(
                self.tpl, self.cache_dir, template_sha=sha
            )
            calls_with = mocked.call_count
        self.assertEqual(loaded_without, loaded_with)
        self.assertEqual(calls_without, 1)
        self.assertEqual(calls_with, calls_without)

        (self.cache_dir / f"{sha}.json").write_text(
            _cache_payload(), encoding="utf-8"
        )
        with mock.patch.object(audit_verify, "_file_sha256", side_effect=orig) as mocked:
            cached = audit_verify._load_template_formulas_map(
                self.tpl, self.cache_dir, template_sha=sha
            )
        self.assertEqual(mocked.call_count, 0)
        self.assertTrue(cached[2])
        self.assertEqual(cached[1]["明细表"], [[4, 2, "=B2+B3"]])


if __name__ == "__main__":
    unittest.main()
