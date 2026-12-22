"""契约测试：显式重算的失败/成功语义与 verify-batch manifest 校验。

所有工作簿均为临时目录内的小型合成文件；重算入口全程 mock，不启动 Excel。
"""

from __future__ import annotations

import json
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


class BatchContractTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.first = self.workbook("first")
        self.second = self.workbook("second")
        self.jobs = [{"delivered": str(path)} for path in (self.first, self.second)]

    def workbook(self, name, label="甲"):
        path = self.root / f"{name}.xlsx"
        book = openpyxl.Workbook()
        book.active.append(["项目", "金额"])
        book.active.append([label, 10])
        book.active.append(["乙", 20])
        book.active.append(["合计", "=SUM(B2:B3)"])
        book.save(path)
        book.close()
        return path

    def batch(self, payload, *, full=True):
        manifest = self.root / "jobs.json"
        manifest.write_text(json.dumps(payload), encoding="utf8")
        argv = ["verify-batch", "--manifest", str(manifest), "--recalc", "--max-workers", "1"]
        if full:
            argv.append("--full-results")
        return audit_verify.run_verify_batch(audit_verify.build_parser().parse_args(argv))

    def assertRecalc(self, result, ok):
        self.assertIs(result["passed"], ok)
        check = result["checks"]["recalc"]
        self.assertTrue(check["checked"])
        self.assertIs(check["passed"], ok)
        self.assertEqual("recalc_failed" in [f["type"] for f in result["failures"]], not ok)

    def check_single(self, ok):
        with mock.patch.object(audit_verify, "_recalc_with_excel",
                               return_value=(ok, "ok" if ok else "offline")) as recalc:
            result = audit_verify.verify_one(str(self.first), recalc=True)
        recalc.assert_called_once()
        self.assertRecalc(result, ok)

    def test_explicit_recalc_failure_blocks_and_reports_recalc_failed(self):
        self.check_single(False)

    def test_successful_recalc_passes_and_runs_once(self):
        self.check_single(True)

    @mock.patch.object(audit_verify, "_recalc_batch_with_excel", return_value=(False, "offline"))
    def test_batch_recalc_failure_fails_existing_items_and_keeps_missing_verify_error(self, recalc):
        jobs = self.jobs + [{"delivered": str(self.root / "missing.xlsx")}]
        output = self.batch({"jobs": jobs})
        recalc.assert_called_once_with([self.first.resolve(), self.second.resolve()])
        self.assertFalse(output["passed"])
        self.assertEqual(output["failedCount"], 3)
        for entry in output["results"][:2]:
            self.assertRecalc(entry, False)
            self.assertEqual(entry["exitCode"], 1)
        missing = output["results"][2]
        self.assertFalse(missing["passed"])
        self.assertEqual(missing["exitCode"], 1)
        self.assertEqual(missing["failures"][0]["type"], "verify_error")

    @mock.patch.object(audit_verify, "_recalc_batch_with_excel", return_value=(True, "ok"))
    def test_batch_recalc_success_passes_and_runs_once(self, recalc):
        # Two rules may target the same workbook. Recalculate it once, verify both jobs.
        output = self.batch(self.jobs + self.jobs[:1])
        recalc.assert_called_once_with([self.first.resolve(), self.second.resolve()])
        self.assertTrue(output["passed"])
        self.assertEqual(output["recalcBatch"]["count"], 2)
        self.assertEqual((output["passedCount"], output["failedCount"]), (3, 0))
        for entry in output["results"]:
            self.assertRecalc(entry, True)
            self.assertEqual(entry["exitCode"], 0)

    @mock.patch.object(audit_verify, "_recalc_batch_with_excel", return_value=(False, "offline"))
    def test_compact_output_cannot_hide_recalc_failure(self, recalc):
        output = self.batch(self.jobs, full=False)
        self.assertFalse(output["passed"])
        for item in output["results"]:
            self.assertFalse(item["passed"])
            self.assertIn("recalc_failed", [f["type"] for f in item["failures"]])

    @mock.patch.object(audit_verify, "_recalc_batch_with_excel")
    @mock.patch.object(audit_verify, "verify_one")
    def test_allow_placeholders_string_is_rejected_before_recalc(self, verify, recalc):
        self.jobs[1]["allowPlaceholders"] = "false"
        with self.assertRaises(ValueError):
            self.batch(self.jobs)
        recalc.assert_not_called()
        verify.assert_not_called()

    @mock.patch.object(audit_verify, "_recalc_batch_with_excel", return_value=(True, "ok"))
    def test_allow_placeholders_explicit_booleans_are_honored(self, recalc):
        path = self.workbook("placeholder", "XXXX")
        output = self.batch([{"delivered": str(path), "allowPlaceholders": allow}
                             for allow in (True, False)])
        self.assertFalse(output["passed"])
        for item, allowed in zip(output["results"], (True, False)):
            self.assertIs(item["passed"], allowed)
            hits = [f["type"] for f in item["failures"]]
            self.assertEqual("placeholder_residual" in hits, not allowed)

    @mock.patch.object(audit_verify, "_recalc_batch_with_excel")
    def test_invalid_manifest_shapes_raise_value_error(self, recalc):
        for item in ({"jobs": []}, [], {}, "bad", ["bad"], [None], [{}],
                     [{"delivered": ""}], [{"delivered": "ok.xlsx", "staleYears": "2024"}]):
            with self.subTest(item=item), self.assertRaises(ValueError):
                self.batch(item)
        recalc.assert_not_called()


if __name__ == "__main__":
    unittest.main()
