from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from src.cleaner import clean_import_file
from src.exporter import export_csv, export_xlsx, scan_folders
from src.importer import read_import_file
from src.models import FileRecord, ValidationStatus
from src.renamer import rename_files
from src.reporter import save_report
from src.transaction import execute_rollback, find_latest_transaction, mark_rolled_back, rollback_records, save_transaction
from src.validator import changed_extension_records, normalize_records_to_original_extension, resolve_existing_source_path, validate_records, windows_filename_error


class CoreTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        (self.root / "A" / "Nested").mkdir(parents=True)
        (self.root / "B").mkdir()
        (self.root / "A" / "one.pdf").write_text("1", encoding="utf-8")
        (self.root / "A" / "Nested" / "two.pdf").write_text("2", encoding="utf-8")
        (self.root / "B" / "three.txt").write_text("3", encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def test_recursive_scan_returns_name_without_extension(self):
        rows = scan_folders([str(self.root)])
        self.assertEqual(len(rows), 3)
        self.assertIn((str(self.root / "A"), "one", ".pdf"), rows)
        self.assertIn((str(self.root / "A" / "Nested"), "two", ".pdf"), rows)

    def test_export_xlsx_uses_separate_extension_column(self):
        out = self.root / "files.xlsx"
        rows = scan_folders([str(self.root)])
        export_xlsx(rows, str(out))
        wb = load_workbook(out, read_only=True, data_only=True)
        ws = wb.active
        values = list(ws.values)
        wb.close()
        self.assertEqual(values[0], ("File Path", "File Name", "New File Name", "Extension"))
        first_data = values[1]
        self.assertEqual(first_data[1], first_data[2])
        self.assertFalse(str(first_data[1]).endswith(".pdf"))
        self.assertEqual(first_data[3], ".pdf")

        imported = read_import_file(str(out))
        self.assertEqual(len(imported), 3)
        self.assertEqual(imported[0].file_name, imported[0].new_file_name)
        self.assertEqual(imported[0].extension, Path("one.pdf").suffix)
        self.assertTrue(imported[0].source_full_path.endswith(".pdf"))

    def test_export_csv_roundtrip_without_extensions_in_b_or_c(self):
        out = self.root / "files.csv"
        rows = scan_folders([str(self.root)])
        export_csv(rows, str(out))
        imported = read_import_file(str(out))
        self.assertEqual(len(imported), 3)
        for record in imported:
            self.assertNotIn(record.extension, record.file_name)
            self.assertNotIn(record.extension, record.new_file_name)

    def test_ready_and_rename_and_transaction_rollback(self):
        p = self.root / "A" / "one.pdf"
        record = FileRecord(str(p.parent), "one", "one-renamed", ".pdf", 2)
        results, summary = validate_records([record])
        self.assertTrue(summary.can_rename)
        self.assertEqual(results[0].status, ValidationStatus.READY)
        report = rename_files(results)
        self.assertEqual(report.successful, 1)
        self.assertFalse(p.exists())
        self.assertTrue((p.parent / "one-renamed.pdf").exists())

        import_file = self.root / "files.xlsx"
        export_xlsx([(str(p.parent), "one", ".pdf")], str(import_file))
        tx_path = save_transaction(str(import_file), report, str(self.root))
        self.assertIsNotNone(tx_path)
        found = find_latest_transaction(str(import_file))
        self.assertIsNotNone(found)
        rollback_results = rollback_records(str(import_file), found[0], found[1])
        self.assertEqual(rollback_results[0].status, ValidationStatus.READY)
        rollback_report = execute_rollback(rollback_results)
        self.assertEqual(rollback_report.successful, 1)
        self.assertTrue((p.parent / "one.pdf").exists())
        self.assertFalse((p.parent / "one-renamed.pdf").exists())

    def test_duplicate_target_conflict(self):
        p1 = self.root / "A" / "one.pdf"
        p2 = self.root / "A" / "second.pdf"
        p2.write_text("2", encoding="utf-8")
        records = [
            FileRecord(str(p1.parent), "one", "same", ".pdf", 2),
            FileRecord(str(p2.parent), "second", "same", ".pdf", 3),
        ]
        results, summary = validate_records(records)
        self.assertEqual(summary.conflicts, 2)
        self.assertFalse(summary.can_rename)
        self.assertTrue(all(r.status == ValidationStatus.CONFLICT for r in results))

    def test_existing_target_conflict(self):
        source = self.root / "A" / "one.pdf"
        target = self.root / "A" / "existing.pdf"
        target.write_text("x", encoding="utf-8")
        record = FileRecord(str(source.parent), "one", "existing", ".pdf", 2)
        results, summary = validate_records([record])
        self.assertEqual(results[0].status, ValidationStatus.CONFLICT)
        self.assertFalse(summary.can_rename)

    def test_invalid_windows_name(self):
        for bad in ["A|105", "name?", "bad. ", "CON", ""]:
            self.assertIsNotNone(windows_filename_error(bad))
        self.assertIsNone(windows_filename_error("ARCH-A101"))


    def test_source_resolution_handles_case_difference(self):
        record = FileRecord(str(self.root / "A"), "ONE", "ONE-JPN", ".PDF", 2)
        resolved = resolve_existing_source_path(record)
        self.assertIsNotNone(resolved)
        self.assertEqual(resolved.name, "one.pdf")
        results, summary = validate_records([record])
        self.assertEqual(results[0].status, ValidationStatus.READY)
        self.assertTrue(summary.can_rename)
        report = rename_files(results)
        self.assertEqual(report.successful, 1)
        self.assertTrue((self.root / "A" / "ONE-JPN.PDF").exists())

    def test_source_resolution_handles_hidden_unicode_and_whitespace_variants(self):
        actual = self.root / "A" / "04 Raaton Ko Chori Chori.mp3"
        actual.write_text("audio", encoding="utf-8")
        record = FileRecord(
            str(actual.parent),
            "04\u00a0Raaton  Ko Chori Chori",
            "04 Raaton Ko Chori Chori JPN",
            ".mp3\u200b",
            2,
        )
        resolved = resolve_existing_source_path(record)
        self.assertIsNotNone(resolved)
        self.assertEqual(resolved.name, actual.name)


    def test_filename_cleaner_replaces_invalid_characters_and_trims_endings(self):
        source = self.root / "input.csv"
        export_csv([(str(self.root / "A"), "one", ".pdf")], str(source))
        text = source.read_text(encoding="utf-8-sig")
        text = text.replace("one,one,.pdf", "one,one/Two. , .pdf")
        source.write_text(text, encoding="utf-8-sig")
        cleaned, stats = clean_import_file(str(source))
        self.assertEqual(stats["changed"], 1)
        cleaned_text = Path(cleaned).read_text(encoding="utf-8-sig")
        self.assertIn("one - Two, .pdf", cleaned_text)

    def test_filename_cleaner_preserves_unicode_and_valid_characters(self):
        source = self.root / "input_unicode.csv"
        export_csv([(str(self.root / "A"), "one", ".pdf")], str(source))
        import csv
        with open(source, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(["File Path", "File Name", "New File Name", "Extension"])
            writer.writerow([str(self.root / "A"), "one", "ドア パネル_01 - A", ".pdf"])
        cleaned, stats = clean_import_file(str(source))
        self.assertEqual(stats["changed"], 0)
        out = Path(cleaned).read_text(encoding="utf-8-sig")
        self.assertIn("ドア パネル_01 - A", out)

    def test_help_manual_is_bundled_in_project(self):
        help_file = Path(__file__).resolve().parents[1] / "docs" / "manual.html"
        self.assertTrue(help_file.exists())
        self.assertIn("File Renaming Utility 1.2", help_file.read_text(encoding="utf-8"))

    def test_changed_column_d_can_be_accepted_using_actual_source_extension(self):
        changed_record = FileRecord(str(self.root / "A"), "one", "one-JPN", ".dwg", 2)
        changed = changed_extension_records([changed_record])
        self.assertEqual(len(changed), 1)
        normalized = normalize_records_to_original_extension([changed_record])[0]
        self.assertEqual(normalized.new_file_name, "one-JPN")
        self.assertEqual(normalized.extension, ".pdf")
        self.assertTrue(normalized.source_full_path.endswith("one.pdf"))
        self.assertTrue(normalized.target_full_path.endswith("one-JPN.pdf"))


if __name__ == "__main__":
    unittest.main()

# Regression checks for Excel/Windows hidden-character and whitespace variants.
