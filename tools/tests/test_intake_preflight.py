"""Synthetic regressions for read-only intake; no business fixtures or values."""
from pathlib import Path
import io
import json
import os
import struct
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch
import zipfile

import msoffcrypto
from openpyxl import Workbook
from PIL import Image
import pymupdf

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import intake_preflight as intake


class IntakeTests(unittest.TestCase):
    def setUp(self):
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to the session directory")
        self.temp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.temp.name)
        self.source = self.root / "input"
        self.source.mkdir()

    def tearDown(self):
        self.temp.cleanup()

    def workbook(self, filename="示例段第一批.xlsx"):
        wb = Workbook()
        ws = wb.active
        ws.title = "XX"
        ws.append(["示例段第二批", None, None, None, None, None])
        ws.append(["地号", "姓名", "身份证号", "手机号", "面积（亩）", "金额（万元）"])
        # Generate a synthetic checksum-valid identity without a literal number.
        prefix = "1" * 17
        weights = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
        identity = prefix + "10X98765432"[sum(int(a)*b for a,b in zip(prefix,weights)) % 11]
        ws.append(["SYN-1", "合成对象", identity, "1" + "38" + "0" * 8, 2, 3])
        ws.append(["SYN-2", "合成对象", "1" * 18, None, 4, 5])
        ws.append(["合计", None, None, None, "=SUM(E3:E4)", "=SUM(F3:F3)"])
        ws.append(["小计"])
        ws["G3"] = "=3*F3"
        ws.row_dimensions[4].hidden = True
        ws.auto_filter.ref = "A2:F4"
        ws.auto_filter.add_filter_column(0, ["SYN-1"])
        ws.merge_cells("B3:B4")
        path = self.source / filename
        wb.save(path)
        wb.close()
        return path

    def pdf(self, name, labels):
        doc = pymupdf.open()
        for label in labels:
            page = doc.new_page(width=300, height=400)
            if label:
                page.insert_text((30, 60), label)
        path = self.source / name
        doc.save(path)
        doc.close()
        return path

    def test_excel_full_facts_merged_hidden_units_and_formulas(self):
        path = self.workbook()
        before = intake.digest(path)
        facts = intake.inspect_excel(path, path.name)
        self.assertEqual(before, intake.digest(path))
        sheet = facts["sheets"][0]
        self.assertEqual(sheet["hidden_rows"], [4])
        self.assertEqual(sheet["metrics"]["F"]["hidden_known_yuan"], "50000")
        self.assertEqual(sheet["metrics"]["E"]["hidden_known_sum"], "4")
        self.assertEqual(sheet["records"]["name"][0]["value"], "合成对象")
        self.assertEqual(sheet["record_counts"]["name"]["occurrences"], 1)
        codes = {f["code"] for f in facts["findings"]}
        self.assertTrue({"SHEET_PLACEHOLDER", "BATCH_METADATA_CONFLICT", "EMPTY_TOTAL_ROW", "FORMULA_RANGE_INCONSISTENT", "HARDCODED_MULTIPLIER", "IDENTITY_INVALID_OR_PRECISION_LOST", "AUTO_FILTER"}.issubset(codes))

    def test_uncached_formulas_are_not_zero(self):
        path = self.workbook()
        from openpyxl import load_workbook
        wb = load_workbook(path)
        wb.active["F4"] = "=F3*2"
        wb.save(path)
        wb.close()
        sheet = intake.inspect_excel(path, path.name)["sheets"][0]
        self.assertFalse(sheet["metrics"]["F"]["hidden_sum_complete"])
        self.assertEqual(sheet["metrics"]["F"]["hidden_unknown_formula_cells"], ["F4"])

    def test_signature_footer_is_not_an_identity_or_phone(self):
        path = self.workbook()
        from openpyxl import load_workbook
        wb = load_workbook(path)
        wb.active["C7"] = "审核签字盖章"
        wb.active["D7"] = "年    月    日"
        wb.save(path)
        wb.close()
        sheet = intake.inspect_excel(path, path.name)["sheets"][0]
        self.assertEqual(sheet["record_counts"]["identity"]["occurrences"], 2)
        self.assertEqual(sheet["record_counts"]["phone"]["occurrences"], 1)

    def test_default_password_decrypt_in_memory(self):
        path = self.workbook()
        plain = path.read_bytes()
        encrypted = io.BytesIO()
        msoffcrypto.OfficeFile(io.BytesIO(plain)).encrypt("VelvetSweatshop", encrypted)
        protected = self.source / "protected.xls"
        protected.write_bytes(encrypted.getvalue())
        before = intake.digest(protected)
        facts = intake.inspect_excel(protected, protected.name)
        self.assertTrue(facts["default_password_decrypted"])
        self.assertEqual(before, intake.digest(protected))
        self.assertEqual(len(facts["sheets"]), 1)

    def test_wrong_password_is_reported_and_other_files_continue(self):
        path = self.workbook()
        encrypted = io.BytesIO()
        msoffcrypto.OfficeFile(io.BytesIO(path.read_bytes())).encrypt("synthetic-password", encrypted)
        (self.source / "protected.xlsx").write_bytes(encrypted.getvalue())
        report = intake.run(self.source, self.root / "report")
        self.assertEqual(report["status"], "incomplete")
        self.assertEqual(report["summary"]["excel_files"], 1)
        self.assertEqual(report["summary"]["excel_unread"], 1)

    def test_identity_checksum_and_numeric_precision(self):
        self.assertFalse(intake.valid_identity("1" * 18))
        self.assertFalse(intake.valid_identity("short"))
        path = self.workbook()
        self.assertTrue(intake.inspect_excel(path, path.name)["sheets"][0]["records"]["identity"][0]["checksum_valid"])

    def test_village_declarations_conflict(self):
        path = self.workbook()
        from openpyxl import load_workbook
        wb = load_workbook(path)
        wb.active["A1"] = "被征地集体：合成甲村  村（居）委会：合成乙村委会"
        wb.save(path)
        wb.close()
        self.assertIn("VILLAGE_HEADER_INTERNAL_CONFLICT", {f["code"] for f in intake.inspect_excel(path,path.name)["findings"]})

    def test_pdf_physical_blank_duplicates_and_index(self):
        self.pdf("a.pdf", ["synthetic content A", None, "synthetic content A"])
        self.pdf("b.pdf", ["synthetic content A", "different content B"])
        report = intake.run(self.source, self.root / "report")
        self.assertEqual(report["summary"]["physical_pages"], 5)
        self.assertEqual(report["summary"]["blank_pages"], 1)
        self.assertEqual(report["summary"]["within_document_duplicates"], 1)
        self.assertEqual(report["summary"]["cross_document_duplicates"], 1)
        self.assertEqual(report["summary"]["rendered_pages"], 3)
        self.assertIsNone(report["pages"][3]["render"])
        self.assertEqual(report["pages"][3]["duplicate"]["physical_page"], 1)
        self.assertTrue((self.root / "report/preflight_report.md").exists())
        self.assertTrue(report["source_unchanged"])

    def test_pdf_text_keeps_faint_content_page(self):
        doc = pymupdf.open()
        page = doc.new_page()
        page.insert_text((20,20), "faint", color=(0.95,0.95,0.95), fontsize=3)
        doc.save(self.source / "faint.pdf")
        doc.close()
        report = intake.run(self.source, self.root / "out")
        self.assertFalse(report["pages"][0]["blank_candidate"])

    def test_near_hash_match_is_never_suppressed(self):
        self.pdf("a.pdf", ["content A"])
        self.pdf("b.pdf", ["content B"])
        with patch.object(intake, "duplicate_match", return_value=({"page_id":"prior", "file":"a.pdf", "physical_page":1}, "similar_candidate")):
            report = intake.run(self.source, self.root / "out")
        self.assertEqual(report["summary"]["rendered_pages"], 2)

    def test_zip_readonly_and_nested(self):
        self.pdf("a.pdf", ["content"])
        nested = io.BytesIO()
        with zipfile.ZipFile(nested, "w") as z:
            z.writestr("note.txt", "synthetic")
        archive = self.root / "input.zip"
        with zipfile.ZipFile(archive, "w") as z:
            z.write(self.source / "a.pdf", "a.pdf")
            z.writestr("nested.zip", nested.getvalue())
        before = intake.digest(archive)
        report = intake.run(archive, self.root / "out", self.root / "extract")
        self.assertEqual(before, intake.digest(archive))
        self.assertEqual(report["summary"]["physical_pages"], 1)
        self.assertTrue((self.root / "extract/nested.zip.contents/note.txt").is_file())

    def test_zip_traversal_absolute_and_windows_drive_refused(self):
        for n, member in enumerate(("../escape.txt", "/absolute.txt", "C" + ":/escape.txt", "..\\escape.txt")):
            archive = self.root / f"unsafe-{n}.zip"
            with zipfile.ZipFile(archive, "w") as z:
                z.writestr(member, "synthetic")
            with self.assertRaises(ValueError):
                intake.safe_extract(archive, self.root / f"extract-{n}")
        self.assertFalse((self.root / "escape.txt").exists())

    def test_zip_member_collision_refused(self):
        archive = self.root / "collision.zip"
        with zipfile.ZipFile(archive, "w") as z:
            z.writestr("a.txt", "a")
            z.writestr("A.txt", "b")
        if os.name == "nt":
            with self.assertRaises(FileExistsError):
                intake.safe_extract(archive, self.root / "extract")

    def test_output_inside_source_or_existing_refused(self):
        with self.assertRaises(ValueError):
            intake.run(self.source, self.source / "output")
        (self.root / "input-other").mkdir()
        with self.assertRaises(FileExistsError):
            intake.run(self.source, self.root / "input-other")

    def test_ocr_number_lengths_and_digit_position(self):
        bank = "7" * 17
        phone = "1" + "38" + "0" * 8
        a = intake.extract_identifiers("银行账号：" + bank + "\n电话：" + phone, "p1")
        b = intake.extract_identifiers("银行账号：" + bank + "7\n电话：" + phone[:6] + "1" + phone[7:], "p2")
        findings = intake.identifier_conflicts(a + b)
        self.assertIn("IDENTIFIER_LENGTH_CONFLICT", {f["code"] for f in findings})
        changed = next(f for f in findings if f["code"] == "IDENTIFIER_DIGIT_CONFLICT")
        self.assertEqual(changed["different_positions"], [7])

    def test_unrelated_numbers_not_grouped(self):
        a = intake.extract_identifiers("银行账号：" + "7" * 17, "p1")
        b = intake.extract_identifiers("银行账号：" + "8" * 17, "p2")
        self.assertEqual(intake.identifier_conflicts(a+b), [])

    def test_ocr_unavailable_failure_and_timeout(self):
        with patch.object(intake.shutil, "which", return_value=None):
            self.assertEqual(intake.ocr_text(self.root / "page.png", 1)["status"], "unavailable")
        with patch.object(intake.shutil, "which", return_value="synthetic-ocr"), patch.object(intake.subprocess, "Popen", side_effect=intake.subprocess.TimeoutExpired("synthetic-ocr",1)):
            self.assertEqual(intake.ocr_text(self.root / "page.png", 1)["status"], "timeout")

    def test_owned_ocr_process_tree_is_stopped_at_timeout(self):
        process = Mock()
        process.pid = 12345
        process.communicate.side_effect = [intake.subprocess.TimeoutExpired("synthetic-ocr", 1), ("", "")]
        with patch.object(intake.shutil, "which", return_value="synthetic-ocr"), patch.object(intake.subprocess, "Popen", return_value=process), patch.object(intake.subprocess, "run") as kill:
            self.assertEqual(intake.ocr_text(self.root / "page.png", 1)["status"], "timeout")
            if os.name == "nt":
                self.assertEqual(kill.call_args.args[0], ["taskkill", "/PID", str(process.pid), "/T", "/F"])
            else:
                process.kill.assert_called_once()

    @unittest.skipUnless(os.name == "nt", "Windows launcher contract")
    def test_cmd_ocr_launcher_and_text_parser(self):
        command = self.root / "synthetic-ocr.cmd"
        command.write_text("@echo off\necho   0.99 synthetic text  [x1-2 y3-4]\n", encoding="ascii")
        result = intake.ocr_text(self.root / "page.png", 3, str(command))
        self.assertEqual(result["status"], "ok")
        self.assertEqual(result["text"], "synthetic text")


if __name__ == "__main__":
    unittest.main()
