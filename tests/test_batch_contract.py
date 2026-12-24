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

    def test_replaced_template_is_rechecked_and_bad_reads_are_not_shared(self):
        template = self.workbook("changing")
        shared = audit_verify._BatchTemplates()
        params = dict(delivered=str(self.first), template=str(template),
                      cache_dir=self.root / "empty", _templates=shared)
        with mock.patch.object(audit_verify, "_load_template_formulas_map",
                               side_effect=ValueError("failed parse")):
            failed = audit_verify._verify_batch_one(**params)
        self.assertEqual(failed["failures"][0]["type"], "verify_error")
        self.assertTrue(audit_verify._verify_batch_one(**params)["passed"])

        # Same path, different formula positions. Never inherit a prior decision.
        book = openpyxl.load_workbook(template)
        book.active["A4"] = "=1+1"
        book.save(template)
        book.close()
        changed = audit_verify._verify_batch_one(**params)
        self.assertFalse(changed["passed"])
        self.assertEqual(changed["failures"][0]["location"], "Sheet!A4")

    def test_one_job_can_use_disk_cache_while_another_is_cold(self):
        warm = self.root / "warm"
        warm.mkdir()
        fingerprint = audit_verify._template_cache_file(self.first, warm)
        fingerprint.write_text(json.dumps({"sheets": [
            {"name": "Sheet", "formulaTuples": [[4, 2, "=SUM(B2:B3)"]]}
        ]}), encoding="utf8")
        before = fingerprint.read_bytes()
        jobs = [dict(delivered=str(self.second), template=str(self.first), cache_dir=d)
                for d in (self.root / "cold", warm, self.root / "cold")]
        results = audit_verify._run_verify_jobs(jobs, 1)
        self.assertTrue(all(r["passed"] for r in results))
        self.assertEqual([r["checks"]["formulaPreservation"]["templateCacheHit"]
                          for r in results], [False, True, False])
        self.assertEqual(fingerprint.read_bytes(), before)

    def test_limits_and_openpyxl_fallback_preserve_checks(self):
        job = dict(delivered=str(self.second), template=str(self.first), cache_dir=self.root)
        expected = audit_verify.verify_one(**job)
        with mock.patch.object(audit_verify, "_get_xlsx_fast", return_value=None):
            for limit in ("remaining", "snapshot_limit", None):
                shared = audit_verify._BatchTemplates()
                if limit:
                    setattr(shared, limit, 0)
                with self.subTest(limit=limit):
                    for _ in range(2):
                        self.assertEqual(audit_verify.verify_one(**job, _templates=shared), expected)
                    self.assertEqual(len(shared.maps), 0 if limit else 1)

    def test_summary_keeps_warnings_error_locations_and_skipped_checks(self):
        changed = self.workbook("changed")
        book = openpyxl.load_workbook(changed)
        book.active["B4"] = "=B2+B3"
        book.save(changed)
        book.close()
        bad = self.workbook("bad")
        book = openpyxl.load_workbook(bad)
        book.active["B4"] = 30
        book.save(bad)
        book.close()
        jobs = [{"delivered": str(p), "template": str(self.first)}
                for p in (self.second, changed, bad)]
        manifest = self.root / "jobs.json"
        manifest.write_text(json.dumps(jobs), encoding="utf8")
        args = audit_verify.build_parser().parse_args(
            ["verify-batch", "--manifest", str(manifest), "--summary"])
        result = audit_verify.run_verify_batch(args)
        self.assertEqual((result["passedCount"], result["failedCount"]), (2, 1))
        self.assertNotIn("results", result)
        self.assertEqual([item["index"] for item in result["issues"]], [1, 2])
        warning, failure = result["issues"]
        self.assertTrue(warning["passed"])
        self.assertEqual(warning["warnings"], [{"type": "formula_modified", "location": "Sheet!B4"}])
        self.assertFalse(failure["passed"])
        self.assertEqual(failure["failures"][0]["location"], "Sheet!B4")
        self.assertEqual(result["unchecked"][0]["indexes"], [0, 1, 2])
        self.assertIn("tieout", result["unchecked"][0]["checks"])
        self.assertNotIn("=SUM", json.dumps(result))

    @mock.patch.object(audit_verify, "_recalc_batch_with_excel", return_value=(False, "detail"))
    def test_summary_does_not_hide_recalc_failure_or_truncation(self, recalc):
        args = audit_verify.build_parser().parse_args(
            ["verify-batch", "--dir", str(self.root), "--summary", "--recalc"])
        result = audit_verify.run_verify_batch(args)
        self.assertFalse(result["passed"])
        self.assertEqual(result["recalcBatch"], {"checked": True, "passed": False, "count": 2})
        self.assertEqual(len(result["issues"]), 2)
        self.assertEqual(result["issues"][0]["failures"][0]["type"], "recalc_failed")
        row = dict(passed=False, delivered="a", checks={}, warnings=[],
                   failures=[{"type": "error", "location": str(i)} for i in range(13)])
        issue = audit_verify._batch_summary([row])["issues"][0]
        self.assertEqual((issue["failureCount"], len(issue["failures"])), (13, 10))


if __name__ == "__main__":
    unittest.main()
