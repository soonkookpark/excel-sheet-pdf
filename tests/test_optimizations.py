"""Cache/progress regression tests using real PDFs and a deterministic Excel double.

Run with python -m unittest discover -s tests -p test_optimizations.py.
Native Excel behavior remains covered by integration.py.
"""
import hashlib
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

import fitz

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import Api


class OptimizationTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory(prefix="sheetpdf-cache-test-")
        self.root = Path(self.directory.name)
        self.source = self.root / "sample.xlsx"
        self.source.write_bytes(b"source version one")
        self.api = Api()
        self.calls = []
        self.snapshots = []
        self.fail_export = False
        self.mutate_export = False
        self.clock = None
        self.api._excel = self.fake_excel
        self.record = self.api.load_paths([str(self.source)])[0]
        self.assertNotIn("error", self.record)
        self.calls.clear()
        self.snapshots.clear()

    def tearDown(self):
        self.api.cleanup()
        self.directory.cleanup()

    def fake_excel(self, path, action, names=None, destination=None):
        self.calls.append((action, tuple(names or [])))
        self.snapshots.append(self.api.get_status())
        if self.clock is not None:
            self.clock[0] += 3
        if action == "inspect":
            return [
                {"name": "Summary", "visible": True},
                {"name": "Details", "visible": True},
                {"name": "Hidden", "visible": False},
            ]
        if self.fail_export:
            Path(destination).write_bytes(b"partial output")
            raise ValueError("simulated Excel failure")
        with fitz.open() as pdf:
            for name in names:
                page = pdf.new_page(width=240, height=240)
                page.insert_text((20, 30), name)
            pdf.save(destination)
        if self.mutate_export:
            self.change_source()
        return True

    def change_source(self):
        prior = self.source.stat()
        self.source.write_bytes(self.source.read_bytes() + b" changed")
        os.utime(self.source, ns=(prior.st_atime_ns, prior.st_mtime_ns + 2_000_000_000))

    def preview(self, names):
        result = self.api.preview(self.record["id"], names)
        self.assertNotIn("error", result)
        self.assertNotIn("error", result["page"])
        return result

    def test_same_selection_in_different_order_reuses_original_order_pdf(self):
        first = self.preview(["Details", "Summary"])
        second = self.preview(["Summary", "Details"])
        self.assertEqual(len(self.calls), 1)
        self.assertEqual(first["pages"], 2)
        self.assertEqual(first["token"], second["token"])
        with fitz.open(self.api._previews[first["token"]]) as pdf:
            self.assertEqual([p.get_text().strip() for p in pdf], ["Summary", "Details"])

    def test_different_selection_has_its_own_pdf(self):
        summary = self.preview(["Summary"])
        details = self.preview(["Details"])
        self.assertEqual(len(self.calls), 2)
        self.assertNotEqual(summary["token"], details["token"])
        self.preview(["Summary"])
        self.assertEqual(len(self.calls), 2)

    def test_source_change_invalidates_cached_pdf(self):
        first = self.preview(["Summary"])
        old_pdf = self.api._previews[first["token"]]
        self.change_source()
        second = self.preview(["Summary"])
        self.assertEqual(len(self.calls), 2)
        self.assertNotEqual(first["token"], second["token"])
        self.assertFalse(old_pdf.exists())

    def test_source_change_during_export_cannot_be_reused_as_new_version(self):
        self.mutate_export = True
        first = self.api.preview(self.record["id"], ["Summary"])
        self.mutate_export = False
        self.preview(["Summary"])
        self.assertEqual(len(self.calls), 2, first)

    def test_removing_file_deletes_preview_files_and_expires_token(self):
        first = self.preview(["Summary"])
        second = self.preview(["Details"])
        paths = [self.api._previews[result["token"]] for result in (first, second)]
        self.api.remove_file(self.record["id"])
        self.assertTrue(all(not path.exists() for path in paths))
        self.assertIn("error", self.api.preview_page(first["token"], 0))

    def test_count_limit_evicts_least_recently_used_file(self):
        self.api._preview_limit = 2
        summary = self.preview(["Summary"])
        details = self.preview(["Details"])
        details_path = self.api._previews[details["token"]]
        self.preview(["Summary"])
        self.preview(["Summary", "Details"])
        self.assertEqual(len(list(self.api._temp.glob("*.pdf"))), 2)
        self.assertFalse(details_path.exists())
        self.assertIn("error", self.api.preview_page(details["token"], 0))
        self.assertNotIn("error", self.api.preview_page(summary["token"], 0))

    def test_byte_budget_evicts_older_files(self):
        first = self.preview(["Summary"])
        old_path = self.api._previews[first["token"]]
        self.api._preview_bytes_limit = old_path.stat().st_size + 100
        second = self.preview(["Details"])
        self.assertFalse(old_path.exists())
        paths = list(self.api._temp.glob("*.pdf"))
        self.assertEqual(len(paths), 1)
        self.assertLessEqual(sum(path.stat().st_size for path in paths), self.api._preview_bytes_limit)
        self.assertNotIn("error", self.api.preview_page(second["token"], 0))

    def test_oversized_preview_is_displayable_but_does_not_accumulate(self):
        self.api._preview_bytes_limit = 1
        first = self.preview(["Summary"])
        old_path = self.api._previews[first["token"]]
        second = self.preview(["Summary"])
        self.assertEqual(len(self.calls), 2)
        self.assertFalse(old_path.exists())
        self.assertEqual(len(list(self.api._temp.glob("*.pdf"))), 1)
        self.assertNotIn("error", self.api.preview_page(second["token"], 0))

    def test_cached_batch_export_preserves_collision_and_source(self):
        preview = self.preview(["Summary", "Details"])
        expected = self.api._previews[preview["token"]].read_bytes()
        source_hash = hashlib.sha256(self.source.read_bytes()).digest()
        output = self.root / "output"
        output.mkdir()
        existing = output / "sample.pdf"
        existing.write_bytes(b"already here")
        result = self.api.export_batch([
            {"id": self.record["id"], "sheets": ["Details", "Summary"]}
        ], str(output))["results"][0]
        self.assertNotIn("error", result)
        self.assertEqual(len(self.calls), 1)
        self.assertEqual(result["name"], "sample (2).pdf")
        self.assertEqual(Path(result["path"]).read_bytes(), expected)
        self.assertEqual(existing.read_bytes(), b"already here")
        self.assertEqual(hashlib.sha256(self.source.read_bytes()).digest(), source_hash)
        self.assertFalse(list(output.glob(".sheet-pdf-*")))

    def test_failed_preview_leaves_no_partial_pdf(self):
        self.fail_export = True
        before = set(self.api._temp.rglob("*.pdf"))
        result = self.api.preview(self.record["id"], ["Summary"])
        self.assertIn("error", result)
        self.assertEqual(set(self.api._temp.rglob("*.pdf")), before)
        self.fail_export = False
        self.preview(["Summary"])
        self.assertEqual(len(self.calls), 2)

    def test_failed_batch_cleans_output_and_continues(self):
        output = self.root / "output"
        output.mkdir()
        result = self.api.export_batch([
            {"id": self.record["id"], "sheets": ["Hidden"]},
            {"id": self.record["id"], "sheets": ["Summary"]},
        ], str(output))
        self.assertIn("error", result["results"][0])
        self.assertNotIn("error", result["results"][1])
        self.assertEqual([p.name for p in output.iterdir()], ["sample.pdf"])
        status = self.api.get_status()
        self.assertFalse(status["active"])
        self.assertEqual([row["state"] for row in status["rows"]], ["실패", "완료"])
        self.assertTrue(status["rows"][0]["detail"])
        self.assertTrue(self.snapshots[0]["active"])

    def test_import_final_progress_keeps_elapsed_and_errors(self):
        another = self.root / "another.xlsx"
        another.write_bytes(b"another file")
        self.clock = [100.0]
        with patch("app.time.monotonic", side_effect=lambda: self.clock[0]):
            results = self.api.load_paths([str(another), str(self.root / "missing.xlsx")])
            status = self.api.get_status()
            self.clock[0] += 100
            later = self.api.get_status()
        self.assertNotIn("error", results[0])
        self.assertIn("error", results[1])
        self.assertFalse(status["active"])
        self.assertEqual([row["state"] for row in status["rows"]], ["완료", "실패"])
        self.assertGreaterEqual(status["elapsed"], 3)
        self.assertEqual(status["elapsed"], later["elapsed"])
        self.assertTrue(self.snapshots[0]["active"])

    def test_export_final_progress_keeps_elapsed(self):
        output = self.root / "output"
        output.mkdir()
        self.clock = [200.0]
        with patch("app.time.monotonic", side_effect=lambda: self.clock[0]):
            result = self.api.export_batch([
                {"id": self.record["id"], "sheets": ["Summary"]}
            ], str(output))
            status = self.api.get_status()
            self.clock[0] += 100
            later = self.api.get_status()
        self.assertNotIn("error", result["results"][0])
        self.assertFalse(status["active"])
        self.assertEqual(status["rows"][0]["state"], "완료")
        self.assertGreaterEqual(status["elapsed"], 3)
        self.assertEqual(status["elapsed"], later["elapsed"])
        self.assertTrue(self.snapshots[0]["active"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
