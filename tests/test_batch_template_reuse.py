"""合成回归：verify-batch 复用同内容模板，每批只解析一次且不写缓存。"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import openpyxl

TESTS_DIR = Path(__file__).resolve().parent
TOOLS_DIR = TESTS_DIR.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import audit_verify


def _save_workbook(path: Path, total=None) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细表"
    ws.append(["项目", "金额"])
    ws.append(["甲", 10])
    ws.append(["乙", 20])
    ws.append(["合计", total if total is not None else "=SUM(B2:B3)"])
    wb.save(path)
    wb.close()


class TestBatchTemplateReuse(unittest.TestCase):
    def test_batch_parses_same_content_template_once_and_keeps_cache_empty(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template_a, template_b = root / "模板A.xlsx", root / "模板B.xlsx"
            _save_workbook(template_a)
            shutil.copyfile(template_a, template_b)
            good, bad = root / "正确.xlsx", root / "删公式.xlsx"
            shutil.copyfile(template_a, good)
            _save_workbook(bad, total=30)
            cache_dir = root / "cache"
            cache_dir.mkdir()
            specs = [(good, template_a), (bad, template_b), (good, root / "不存在.xlsx")]
            expected = [
                audit_verify.verify_one(delivered=str(d), template=str(t), stale_years=[],
                                        allow_placeholders=False, cache_dir=cache_dir)
                for d, t in specs
            ]
            self.assertEqual([r["passed"] for r in expected], [True, False, False])
            jobs = [
                {"delivered": str(d), "template": str(t), "stale_years": [],
                 "allow_placeholders": False, "cache_dir": cache_dir}
                for d, t in specs
            ]
            for workers in (1, 4):
                with self.subTest(workers=workers), mock.patch.dict(
                    os.environ, {"AUDIT_VERIFY_BATCH_MODE": "thread"}
                ), mock.patch.object(
                    audit_verify,
                    "_load_template_formulas_map",
                    wraps=audit_verify._load_template_formulas_map,
                ) as loader:
                    results = audit_verify._run_verify_jobs(jobs, workers)
                    self.assertEqual(loader.call_count, 1)
                    self.assertEqual(
                        [r["delivered"] for r in results],
                        [r["delivered"] for r in expected],
                    )
                    self.assertEqual(results, expected)
                    self.assertFalse(any(cache_dir.iterdir()))


if __name__ == "__main__":
    unittest.main(verbosity=2)
