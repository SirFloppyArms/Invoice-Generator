"""End-to-end tests: templates, paths, deletion, and the rendered PDF."""
import io
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / ".source"))
sys.path.insert(0, str(ROOT / "examples"))

import invoice_generator  # noqa: E402
from billing import InvoiceError  # noqa: E402
from build_sample_workbook import build  # noqa: E402
from template_manager import TemplateManager, load_clinic  # noqa: E402


def run_main(args):
    buffer = io.StringIO()
    with redirect_stdout(buffer):
        code = invoice_generator.main(args)
    return code, buffer.getvalue()


def _classic_workbook(path, rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "TEST"
    headers = ["Date", "MB HEALTH", "WCB", "TOTAL", "x 20%", "Private", "x 80%", "Amount due"]
    for column, header in enumerate(headers, start=1):
        sheet.cell(1, column, header)
    for index, (when, amount) in enumerate(rows, start=2):
        sheet.cell(index, 1, when)
        sheet.cell(index, 2, amount * 5)
        sheet.cell(index, 3, 0)
        sheet.cell(index, 4, amount * 5)
        sheet.cell(index, 5, amount)
        sheet.cell(index, 6, 0)
        sheet.cell(index, 7, 0)
        sheet.cell(index, 8, amount)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def _template(folder, filename="TEST.txt", name="Dr. Test", abbrev="TT"):
    folder.mkdir(parents=True, exist_ok=True)
    (folder / filename).write_text(
        "\n".join([
            "[Doctor]",
            f"name = {name}",
            f"abb = {abbrev}",
            "",
            "[Fields]",
            "mb_health = MB Health Billings",
            "wcb = WCB Billings",
            "overhead_pct = Physician Overhead Fees (20%)",
            "private = Private Billings",
            "private_credit = Private Billings Overhead Credit (80%)",
            "amount_due = Amount Due",
            "",
        ]),
        encoding="utf-8",
    )


class TemplateTests(unittest.TestCase):
    def test_real_templates_parse_and_clinic_file_is_not_a_doctor(self):
        templates = invoice_generator.load_templates(ROOT / "templates")
        self.assertNotIn("CLINIC", templates)
        self.assertIn("SALTER", templates)
        self.assertIn("BUCHEL", templates)
        self.assertEqual(templates["SALTER"].get_abbreviation(), "BSO")
        self.assertEqual(templates["BUCHEL"].find_display_name(), "Dr. T. Buchel")
        clinic = load_clinic(ROOT / "templates")
        self.assertEqual(clinic.minimum_invoice, __import__("decimal").Decimal("150.00"))
        self.assertEqual(clinic.phone, "204-615-8550")
        self.assertEqual(clinic.tax_number, "")
        self.assertEqual(clinic.payment_terms, "")

    def test_bom_and_missing_abbreviation(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "BOM.txt"
            path.write_bytes(
                "\ufeff[Doctor]\nname = Dr. BOM\nabb = BB\n\n[Fields]\namount_due = Amount Due\n".encode("utf-8")
            )
            manager = TemplateManager(str(path))
            self.assertEqual(manager.doctor_name, "Dr. BOM")
            path.write_text("[Doctor]\nname = Dr. Nobody\n\n[Fields]\namount_due = Amount Due\n", encoding="utf-8")
            with self.assertRaises(InvoiceError):
                TemplateManager(str(path))

    def test_duplicate_field_is_rejected(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "DUP.txt"
            path.write_text(
                "[Doctor]\nname = Dr. Dup\nabb = DD\n\n[Fields]\n"
                "amount_due = Amount Due\namount_due = Again\n",
                encoding="utf-8",
            )
            with self.assertRaises(InvoiceError):
                TemplateManager(str(path))


class CommandTests(unittest.TestCase):
    def test_date_is_required_when_not_interactive(self):
        code, output = run_main(["--no-prompt"])
        self.assertEqual(code, 1)
        self.assertIn("2026-01-31", output)

    def test_several_workbooks_are_listed_instead_of_picking_one(self):
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            for name in (
                "Kingsbury Family Medical Centre January.xlsx",
                "Kingsbury Family Medical Centre Backup.xlsx",
            ):
                Workbook().save(folder / name)
            previous = Path.cwd()
            try:
                __import__("os").chdir(folder)
                code, output = run_main(["--date", "2026-01-31", "--no-prompt", "--templates", str(ROOT / "templates")])
            finally:
                __import__("os").chdir(previous)
        self.assertEqual(code, 1)
        self.assertIn("More than one workbook", output)
        self.assertIn("Backup", output)

    def test_small_periods_are_swept_into_the_large_invoice_once(self):
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            master = folder / "Clinic Book.xlsx"
            _classic_workbook(master, [
                (datetime(2025, 10, 31), 30),
                (datetime(2025, 11, 30), 40),
                (datetime(2025, 12, 31), 200),
            ])
            templates = folder / "templates"
            _template(templates)
            output = folder / "out put"
            code, text = run_main([
                "--date", "2025-12-31",
                "--master", str(master),
                "--templates", str(templates),
                "--output-dir", str(output),
                "--no-prompt",
            ])
            self.assertEqual(code, 0, text)
            pdfs = list(output.rglob("*.pdf"))
            self.assertEqual(len(pdfs), 1)
            self.assertIn(" ", pdfs[0].parent.name)
            rendered = _pdf_text(pdfs[0])
            self.assertIn("TT-20251231", rendered)
            self.assertIn("$270.00", rendered)
            self.assertIn("October 31, 2025 to December 31, 2025", rendered)
            self.assertIn("Not specified", rendered)
            self.assertEqual(_overlaps(pdfs[0]), [])

            again, again_text = run_main([
                "--date", "2025-10-31",
                "--master", str(master),
                "--templates", str(templates),
                "--output-dir", str(output),
                "--no-prompt",
            ])
            self.assertEqual(again, 0, again_text)
            self.assertIn("already part of the invoice", again_text)
            self.assertEqual(len(list(output.rglob("*.pdf"))), 1)

    def test_paths_with_spaces_and_replacing_an_existing_pdf(self):
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder) / "My Invoices"
            folder.mkdir()
            master = folder / "Kingsbury Family Medical Centre Master Template.xlsx"
            build(master)
            output = folder / "pdf out"
            args = [
                "--date", "2026-01-31",
                "--master", str(master),
                "--templates", str(ROOT / "templates"),
                "--output-dir", str(output),
                "--no-prompt",
            ]
            code, text = run_main(args)
            self.assertEqual(code, 0, text)
            self.assertIn("11 invoice", text)
            self.assertNotIn("no template", text.lower())
            buchel = next(output.rglob("TB Jan 31 26.pdf"))
            salter = next(output.rglob("BSO Jan 31 26.pdf"))
            sawa = next(output.rglob("GS Jan 31 26.pdf"))
            buchel_text = _pdf_text(buchel)
            self.assertIn("TB-20260131", buchel_text)
            self.assertIn("MB Health (Mid month)", buchel_text)
            self.assertIn("($30.00)", buchel_text)
            self.assertIn("$160.00", buchel_text)
            self.assertIn("$1,800.00", buchel_text)
            self.assertIn("December 31, 2025 to January 31, 2026", buchel_text)
            self.assertNotIn("November", buchel_text)
            self.assertNotIn("-$", buchel_text)
            salter_text = _pdf_text(salter)
            self.assertIn("BSO-20260131", salter_text)
            self.assertIn("Dr. B. Salter-Oliver", salter_text)
            self.assertIn("($300.00)", salter_text)
            self.assertIn("$2,350.00", salter_text)
            self.assertIn("$2,500.00", salter_text)
            sawa_text = _pdf_text(sawa)
            self.assertIn("($400.00)", sawa_text)
            self.assertIn("$1,600.00", sawa_text)
            self.assertIn("not added into the amount due", sawa_text)
            for pdf in (buchel, salter, sawa):
                self.assertEqual(_overlaps(pdf), [], pdf.name)
            second, second_text = run_main(args)
            self.assertEqual(second, 0, second_text)
            self.assertIn("replaced the existing file", second_text)
            self.assertTrue(buchel.read_bytes().startswith(b"%PDF"))

    def test_refuses_to_delete_a_workbook_outside_the_working_folder(self):
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            master = folder / "book.xlsx"
            _classic_workbook(master, [(datetime(2026, 1, 31), 200)])
            work = folder / "work here"
            work.mkdir()
            templates = folder / "templates"
            _template(templates)
            previous = Path.cwd()
            try:
                __import__("os").chdir(work)
                code, text = run_main([
                    "--date", "2026-01-31",
                    "--master", str(master),
                    "--templates", str(templates),
                    "--output-dir", str(work),
                    "--no-prompt",
                    "--delete-master",
                ])
            finally:
                __import__("os").chdir(previous)
            self.assertEqual(code, 1, text)
            self.assertTrue(master.is_file())
            self.assertIn("outside", text.lower())

    def test_deletes_only_when_asked_and_the_file_is_in_the_working_folder(self):
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            master = folder / "Kingsbury Family Medical Centre Master Template.xlsx"
            _classic_workbook(master, [(datetime(2026, 1, 31), 200)])
            templates = folder / "templates"
            _template(templates)
            previous = Path.cwd()
            try:
                __import__("os").chdir(folder)
                kept, _ = run_main([
                    "--date", "2026-01-31",
                    "--templates", str(templates),
                    "--output-dir", str(folder / "out"),
                    "--no-prompt",
                ])
                self.assertEqual(kept, 0)
                self.assertTrue(master.is_file())
                deleted, text = run_main([
                    "--date", "2026-01-31",
                    "--templates", str(templates),
                    "--output-dir", str(folder / "out"),
                    "--no-prompt",
                    "--delete-master",
                ])
            finally:
                __import__("os").chdir(previous)
        self.assertEqual(deleted, 0, text)
        self.assertFalse(master.exists())


def _pdf_text(path):
    import pymupdf
    document = pymupdf.open(path)
    return "\n".join(page.get_text() for page in document)


def _overlaps(path):
    import pymupdf
    document = pymupdf.open(path)
    problems = []
    for page in document:
        words = page.get_text("words")
        for index, left in enumerate(words):
            if left[0] < 32 or left[2] > page.rect.width - 32:
                problems.append(("edge", left[4], left[0], left[2]))
            for right in words[index + 1:]:
                overlap_x = min(left[2], right[2]) - max(left[0], right[0])
                overlap_y = min(left[3], right[3]) - max(left[1], right[1])
                if overlap_x > 0.8 and overlap_y > 1.5:
                    problems.append((left[4], right[4], round(overlap_x, 2), round(overlap_y, 2)))
    return problems


if __name__ == "__main__":
    unittest.main()
