"""Tests for workbook reading: odd cells, merged headers, and doctor matching."""
import sys
import unittest
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / ".source"))

from billing import InvoiceError  # noqa: E402
from excel_extractor import DoctorBillingExtractor  # noqa: E402


def _save(workbook, folder, name="book.xlsx"):
    path = Path(folder) / name
    workbook.save(path)
    return path


def _classic(folder, sheet_name="SAWA", money="$1,234.56", when="2026-01-31", amount="1600"):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_name
    sheet["A1"] = "Dr. Example - Fiscal Year Nov 1, 2025 to Oct 31, 2026"
    headers = {
        2: " Date ",
        3: "mb health",
        4: "WCB",
        5: "TOTAL",
        6: "x 20%",
        7: "Private",
        8: "x 80%",
        9: "Amount due",
    }
    for column, header in headers.items():
        sheet.cell(3, column, header)
    sheet["B4"] = when
    sheet["C4"] = money
    sheet["D4"] = 0
    sheet["E4"] = 1234.56
    sheet["F4"] = 200
    sheet["G4"] = 0
    sheet["H4"] = 0
    sheet["I4"] = amount
    return _save(workbook, folder)


class ExtractorTests(unittest.TestCase):
    def test_string_money_string_date_and_loose_headers(self):
        with self._tmp() as folder:
            path = _classic(folder)
            extractor = DoctorBillingExtractor(str(path))
            try:
                entries = extractor.raw_entries("SAWA")
            finally:
                extractor.close()
        self.assertEqual(len(entries), 1)
        self.assertEqual(entries[0]["date"].isoformat(), "2026-01-31")
        self.assertEqual(entries[0]["mb_health"], Decimal("1234.56"))
        self.assertEqual(entries[0]["format"], "classic")

    def test_sheet_name_case_and_swapped_columns(self):
        with self._tmp() as folder:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "sawa"
            # Date is not in column A, and MB Health is to its right.
            sheet["E3"] = "Date"
            sheet["A3"] = "Amount due"
            sheet["C3"] = "MB HEALTH"
            sheet["E4"] = datetime(2026, 1, 31)
            sheet["C4"] = 800
            sheet["A4"] = 160
            path = _save(workbook, folder)
            extractor = DoctorBillingExtractor(str(path))
            try:
                entry = extractor.raw_entries("SAWA")[0]
            finally:
                extractor.close()
        self.assertEqual(entry["mb_health"], Decimal("800.00"))
        self.assertEqual(entry["amount_due"], Decimal("160.00"))

    def test_merged_header_is_visible_on_the_header_row(self):
        with self._tmp() as folder:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "SAWA"
            sheet.merge_cells("C2:C3")
            sheet["C2"] = "MB HEALTH"
            sheet["B3"] = "Date"
            sheet["D3"] = "WCB"
            sheet["F3"] = "x 20%"
            sheet["G3"] = "Private"
            sheet["H3"] = "x 80%"
            sheet["I3"] = "Amount due"
            sheet["B4"] = datetime(2026, 1, 31)
            sheet["C4"] = 1000
            sheet["D4"] = 0
            sheet["F4"] = 200
            sheet["G4"] = 0
            sheet["H4"] = 0
            sheet["I4"] = 200
            path = _save(workbook, folder)
            extractor = DoctorBillingExtractor(str(path))
            try:
                entry = extractor.raw_entries("SAWA")[0]
            finally:
                extractor.close()
        self.assertEqual(entry["mb_health"], Decimal("1000.00"))

    def test_garbage_amount_names_the_cell(self):
        with self._tmp() as folder:
            path = _classic(folder, amount="n/a")
            extractor = DoctorBillingExtractor(str(path))
            try:
                with self.assertRaises(InvoiceError) as caught:
                    extractor.raw_entries("SAWA")
            finally:
                extractor.close()
        message = str(caught.exception)
        self.assertIn("I4", message)
        self.assertIn("n/a", message)

    def test_uncached_formula_is_not_treated_as_zero(self):
        with self._tmp() as folder:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "SAWA"
            for column, header in enumerate(
                ["Date", "MB HEALTH", "WCB", "TOTAL", "x 20%", "Private", "x 80%", "Amount due"],
                start=1,
            ):
                sheet.cell(1, column, header)
            sheet["A2"] = datetime(2026, 1, 31)
            sheet["B2"] = 1000
            sheet["C2"] = 0
            sheet["D2"] = 1000
            sheet["E2"] = 200
            sheet["F2"] = 50
            sheet["G2"] = 40
            sheet["H2"] = "=E2-G2"
            path = _save(workbook, folder)
            extractor = DoctorBillingExtractor(str(path))
            try:
                entry = extractor.raw_entries("SAWA")[0]
            finally:
                extractor.close()
        self.assertIsNone(entry["amount_due"])
        self.assertTrue(any("formula" in warning.lower() for warning in entry["warnings"]))
        self.assertIn("H2", " ".join(entry["warnings"]))

    def test_blank_date_column_is_skipped_and_duplicate_dates_fail(self):
        with self._tmp() as folder:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Owners OH 2027"
            sheet["A1"] = "BUCHEL"
            sheet["C2"] = datetime(2026, 1, 31)
            sheet["D2"] = datetime(2026, 2, 28)  # header only; amounts left blank
            sheet["E2"] = datetime(2026, 1, 31)  # same date as column C, with its own amounts
            labels = [
                (3, "Mid month", "MB Health", 10),
                (4, None, "WCB", 0),
                (5, "Month end", "MB Health", 10),
                (6, None, "WCB", 0),
                (7, None, "Private billings", 0),
                (8, None, "Total earnings", 20),
                (9, None, "Flat overhead", 200),
                (10, None, "OH minus private", 200),
            ]
            for row, side, label, amount in labels:
                if side:
                    sheet.cell(row, 1, side)
                sheet.cell(row, 2, label)
                sheet.cell(row, 3, amount)
                sheet.cell(row, 5, amount)
            path = _save(workbook, folder)
            extractor = DoctorBillingExtractor(str(path))
            try:
                with self.assertRaises(InvoiceError) as caught:
                    extractor.raw_entries("BUCHEL")
            finally:
                extractor.close()
        self.assertIn("two amounts", str(caught.exception).lower())

    def test_blank_column_is_not_a_zero_dollar_period(self):
        with self._tmp() as folder:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Owners OH future year"
            sheet["A1"] = "Dr. J. Law"
            sheet["C2"] = "2026-01-31"
            sheet["D2"] = datetime(2026, 2, 28)
            sheet["A3"] = "Mid month"
            sheet["B3"] = "MB Health"
            sheet["C3"] = "$100.00"
            sheet["A5"] = "Month end"
            sheet["B5"] = "MB Health"
            sheet["C5"] = 50
            sheet["B7"] = "Private billings"
            sheet["C7"] = 0
            sheet["B8"] = "Total earnings"
            sheet["C8"] = 150
            sheet["B9"] = "Flat overhead"
            sheet["C9"] = "(25.00)"  # already stored as a credit-like negative; kept as entered
            sheet["B10"] = "OH minus private"
            sheet["C10"] = 200
            path = _save(workbook, folder)
            extractor = DoctorBillingExtractor(str(path))
            try:
                entries = extractor.raw_entries("LAW")
                message = extractor.explain_missing_date("LAW", datetime(2026, 2, 28).date())
            finally:
                extractor.close()
        self.assertEqual([entry["date"].isoformat() for entry in entries], ["2026-01-31"])
        self.assertEqual(entries[0]["mid_month_mb"], Decimal("100.00"))
        self.assertEqual(entries[0]["flat_overhead"], Decimal("-25.00"))
        self.assertIn("blank", message.lower())

    def test_law_does_not_read_lafournaise(self):
        with self._tmp() as folder:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Owners OH"
            row = 1
            for name, flat in (("LAFOURNAISE", 900), ("LAW", 225)):
                sheet.cell(row, 1, name)
                sheet.cell(row + 1, 3, datetime(2026, 1, 31))
                sheet.cell(row + 2, 1, "Mid month")
                sheet.cell(row + 2, 2, "MB Health")
                sheet.cell(row + 2, 3, 1)
                sheet.cell(row + 3, 2, "WCB")
                sheet.cell(row + 4, 1, "Month end")
                sheet.cell(row + 4, 2, "MB Health")
                sheet.cell(row + 5, 2, "WCB")
                sheet.cell(row + 6, 2, "Private billings")
                sheet.cell(row + 7, 2, "Total earnings")
                sheet.cell(row + 8, 2, "Flat overhead")
                sheet.cell(row + 8, 3, flat)
                sheet.cell(row + 9, 2, "OH minus private")
                sheet.cell(row + 9, 3, flat)
                row += 12
            path = _save(workbook, folder)
            extractor = DoctorBillingExtractor(str(path))
            try:
                law = extractor.raw_entries("LAW")[0]
                other = extractor.raw_entries("LAFOURNAISE")[0]
                notes = extractor.unmatched_billing({"LAW", "LAFOURNAISE"})
            finally:
                extractor.close()
        self.assertEqual(law["flat_overhead"], Decimal("225.00"))
        self.assertEqual(other["flat_overhead"], Decimal("900.00"))
        self.assertEqual(notes, [])

    def test_extra_billing_sheet_is_reported_and_notes_are_not(self):
        with self._tmp() as folder:
            workbook = Workbook()
            notes = workbook.active
            notes.title = "Notes"
            notes["A1"] = "Synthetic. No patient data."
            ghost = workbook.create_sheet("GHOST")
            ghost["A1"] = "Date"
            ghost["B1"] = "MB HEALTH"
            ghost["A2"] = datetime(2026, 1, 31)
            ghost["B2"] = 10
            path = _save(workbook, folder)
            extractor = DoctorBillingExtractor(str(path))
            try:
                notes_found = extractor.unmatched_billing(set())
            finally:
                extractor.close()
        self.assertEqual(len(notes_found), 1)
        self.assertIn("GHOST", notes_found[0])
        self.assertNotIn("Notes", notes_found[0])

    def _tmp(self):
        return __import__("tempfile").TemporaryDirectory()


if __name__ == "__main__":
    unittest.main()
