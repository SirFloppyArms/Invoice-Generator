"""Tests for money, dates, grouping, and invoice math."""
import sys
import unittest
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / ".source"))

from billing import (  # noqa: E402
    FieldSpec,
    InvoiceError,
    PeriodAmount,
    finalize_entry,
    format_currency,
    get_amount_due,
    group_containing,
    group_periods,
    invoice_filename,
    invoice_number,
    merge_entries,
    money_round,
    output_folder_name,
    parse_date,
    parse_money,
    reconcile,
    user_date,
)


SC_FIELDS = [
    FieldSpec("mb_health", "MB Health Billings"),
    FieldSpec("ics", "Indirect Clinical Services (ICS)"),
    FieldSpec("abpp_dc", "Age based panel payments (ABPP) & FM+ Disease clusters (DC)"),
    FieldSpec("mb_health_minus", "MB Health Billings (minus ICS, ABPP & DC)"),
    FieldSpec("wcb", "WCB Billings"),
    FieldSpec("overhead_25", "Overhead on MB Health (minus ICS, ABPP, & DC) & WCB billings (25%)"),
    FieldSpec("overhead_15", "Overhead on ABPP & DC (15%)"),
    FieldSpec("private", "Private Billings"),
    FieldSpec("private_credit", "Private Billings Overhead Credit (75%)"),
    FieldSpec("amount_due", "Amount Due"),
]

CLASSIC_FIELDS = [
    FieldSpec("mb_health", "MB Health Billings"),
    FieldSpec("wcb", "WCB Billings"),
    FieldSpec("overhead_pct", "Physician Overhead Fees (20%)"),
    FieldSpec("private", "Private Billings"),
    FieldSpec("private_credit", "Private Billings Overhead Credit (80%)"),
    FieldSpec("amount_due", "Amount Due"),
]

OWNERS_FIELDS = [
    FieldSpec("mid_month_mb", "MB Health (Mid month)"),
    FieldSpec("mid_month_wcb", "WCB (Mid month)"),
    FieldSpec("month_end_mb", "MB Health (Month end)"),
    FieldSpec("month_end_wcb", "WCB (Month end)"),
    FieldSpec("private", "Private Billings"),
    FieldSpec("total_earnings", "Total Earnings"),
    FieldSpec("flat_overhead", "Flat Overhead"),
    FieldSpec("oh_minus_private", "Private Billings Collected by KFMC"),
    FieldSpec("total_overhead", "Amount Due"),
]


class MoneyTests(unittest.TestCase):
    def test_half_up_and_sign(self):
        self.assertEqual(money_round(Decimal("1.005")), Decimal("1.01"))
        self.assertEqual(money_round(Decimal("1.004")), Decimal("1.00"))
        self.assertEqual(money_round(Decimal("-1.005")), Decimal("-1.01"))
        self.assertEqual(money_round(Decimal("2.525")), Decimal("2.53"))

    def test_float_artifact_rounds_to_the_cent_a_person_expects(self):
        self.assertEqual(parse_money(100.09999999999999), Decimal("100.10"))
        self.assertEqual(parse_money(149.995), Decimal("150.00"))
        self.assertEqual(parse_money(149.994), Decimal("149.99"))

    def test_currency_text(self):
        self.assertEqual(parse_money("$1,234.56"), Decimal("1234.56"))
        self.assertEqual(parse_money("-$1,234.56"), Decimal("-1234.56"))
        self.assertEqual(parse_money("($1,234.56)"), Decimal("-1234.56"))
        self.assertEqual(parse_money("1,234.56-"), Decimal("-1234.56"))
        self.assertEqual(parse_money("  \u00a0$50.00 "), Decimal("50.00"))
        self.assertIsNone(parse_money(None))
        self.assertIsNone(parse_money(""))
        self.assertIsNone(parse_money("   "))

    def test_rejects_garbage_instead_of_zero(self):
        for value in ("n/a", "12%", "#REF!", "#DIV/0!", datetime(2026, 1, 31)):
            with self.assertRaises(InvoiceError):
                parse_money(value)

    def test_accounting_format(self):
        self.assertEqual(format_currency(Decimal("160")), "$160.00")
        self.assertEqual(format_currency(Decimal("-30")), "($30.00)")
        self.assertEqual(format_currency(Decimal("0")), "$0.00")
        self.assertEqual(format_currency(Decimal("1234.5")), "$1,234.50")


class DateTests(unittest.TestCase):
    def test_accepts_the_shapes_excel_actually_stores(self):
        expected = date(2026, 1, 31)
        serial = (expected - date(1899, 12, 30)).days
        self.assertEqual(parse_date(datetime(2026, 1, 31, 15, 30)), expected)
        self.assertEqual(parse_date(expected), expected)
        self.assertEqual(parse_date(serial), expected)
        self.assertEqual(parse_date(float(serial)), expected)
        self.assertEqual(parse_date("2026-01-31"), expected)
        self.assertEqual(parse_date("2026-01-31 00:00:00"), expected)
        self.assertEqual(parse_date("31 Jan 2026"), expected)
        self.assertEqual(parse_date("January 31, 2026"), expected)
        self.assertIsNone(parse_date(""))
        self.assertIsNone(parse_date(None))
        self.assertIsNone(parse_date("not a date"))
        self.assertIsNone(parse_date("Total"))

    def test_slash_dates(self):
        self.assertEqual(parse_date("01/02/2026"), date(2026, 1, 2))
        self.assertEqual(parse_date("13/01/2026"), date(2026, 1, 13))

    def test_prompt_requires_an_unambiguous_date(self):
        self.assertEqual(user_date("2026-01-31"), date(2026, 1, 31))
        self.assertEqual(user_date("January 31, 2026"), date(2026, 1, 31))
        with self.assertRaises(InvoiceError):
            user_date("")
        with self.assertRaises(InvoiceError):
            user_date("01/31/2026")
        with self.assertRaises(InvoiceError):
            user_date("tomorrow")


class GroupingTests(unittest.TestCase):
    def _periods(self, pairs):
        return [PeriodAmount(when, Decimal(amount)) for when, amount in pairs]

    def test_small_periods_attach_to_the_next_invoice_including_a_large_one(self):
        # The old code invoiced $200 alone and left $30 and $40 unbilled.
        # A partial carry-forward invoiced $40 + $200 and still dropped $30.
        groups = group_periods(self._periods([
            (date(2025, 10, 31), "30"),
            (date(2025, 11, 30), "40"),
            (date(2025, 12, 31), "200"),
        ]))
        self.assertEqual(len(groups), 1)
        self.assertTrue(groups[0].closed)
        self.assertEqual(groups[0].close_date, date(2025, 12, 31))
        self.assertEqual(groups[0].total, Decimal("270.00"))
        self.assertEqual(
            [period.when for period in groups[0].periods],
            [date(2025, 10, 31), date(2025, 11, 30), date(2025, 12, 31)],
        )

    def test_crossing_the_minimum_closes_and_does_not_keep_taking(self):
        groups = group_periods(self._periods([
            (date(2025, 11, 30), "80"),
            (date(2025, 12, 31), "80"),
            (date(2026, 1, 31), "40"),
        ]))
        self.assertEqual(len(groups), 2)
        self.assertTrue(groups[0].closed)
        self.assertEqual(groups[0].total, Decimal("160.00"))
        self.assertEqual(groups[0].close_date, date(2025, 12, 31))
        self.assertFalse(groups[1].closed)
        self.assertEqual(groups[1].total, Decimal("40.00"))

    def test_a_large_period_is_a_boundary_the_next_balance_does_not_cross(self):
        groups = group_periods(self._periods([
            (date(2025, 11, 30), "200"),
            (date(2025, 12, 31), "60"),
            (date(2026, 1, 31), "70"),
        ]))
        self.assertEqual(groups[0].total, Decimal("200.00"))
        self.assertTrue(groups[0].closed)
        self.assertFalse(groups[1].closed)
        self.assertEqual(groups[1].total, Decimal("130.00"))

    def test_exact_minimum_is_enough(self):
        groups = group_periods(self._periods([(date(2026, 1, 31), "150.00")]))
        self.assertTrue(groups[0].closed)
        self.assertEqual(groups[0].total, Decimal("150.00"))

    def test_duplicate_dates_are_rejected(self):
        with self.assertRaises(InvoiceError):
            group_periods(self._periods([
                (date(2026, 1, 31), "10"),
                (date(2026, 1, 31), "20"),
            ]))

    def test_asking_for_an_earlier_member_finds_the_closed_invoice(self):
        groups = group_periods(self._periods([
            (date(2025, 11, 30), "80"),
            (date(2025, 12, 31), "80"),
        ]))
        group = group_containing(groups, date(2025, 11, 30))
        self.assertEqual(group.close_date, date(2025, 12, 31))
        self.assertNotEqual(group.close_date, date(2025, 11, 30))


class InvoiceMathTests(unittest.TestCase):
    def test_salter_formula_rounds_each_component_before_adding(self):
        raw = {
            "format": "sc",
            "date": date(2026, 1, 31),
            "mb_health": Decimal("10.10"),
            "ics": Decimal("0"),
            "wcb": Decimal("0"),
            "age": Decimal("0"),
            "disease": Decimal("0"),
            "private": Decimal("0"),
            "warnings": [],
        }
        entry = finalize_entry(raw, SC_FIELDS)
        # 10.10 * 25% = 2.525, which rounds half-up to 2.53, not 2.52.
        self.assertEqual(entry["overhead_25"], Decimal("2.53"))
        self.assertEqual(entry["overhead_15"], Decimal("0.00"))
        self.assertEqual(entry["private_credit"], Decimal("0.00"))
        self.assertEqual(entry["amount_due"], Decimal("2.53"))

        second = finalize_entry(dict(raw, date=date(2026, 2, 28)), SC_FIELDS)
        merged = merge_entries([entry, second])
        reconcile(merged, SC_FIELDS)
        # Rounding each period then adding (2.53 + 2.53) is 5.06.
        # Rounding after adding the bases (20.20 * 25% = 5.05) would short the doctor a cent.
        self.assertEqual(merged["overhead_25"], Decimal("5.06"))
        self.assertEqual(merged["amount_due"], Decimal("5.06"))
        self.assertEqual(merged["adjustment"], Decimal("0.00"))

    def test_known_salter_example(self):
        entry = finalize_entry({
            "format": "sc",
            "date": date(2026, 1, 31),
            "mb_health": Decimal("10000"),
            "ics": Decimal("1000"),
            "age": Decimal("400"),
            "disease": Decimal("600"),
            "wcb": Decimal("2000"),
            "private": Decimal("400"),
            "warnings": [],
        }, SC_FIELDS)
        self.assertEqual(entry["abpp_dc"], Decimal("1000.00"))
        self.assertEqual(entry["mb_health_minus"], Decimal("8000.00"))
        self.assertEqual(entry["overhead_25"], Decimal("2500.00"))
        self.assertEqual(entry["overhead_15"], Decimal("150.00"))
        self.assertEqual(entry["private_credit"], Decimal("-300.00"))
        self.assertEqual(get_amount_due(entry), Decimal("2350.00"))
        self.assertEqual(entry["adjustment"], Decimal("0.00"))

    def test_credit_is_a_deduction_and_workbook_total_wins(self):
        entry = finalize_entry({
            "format": "classic",
            "date": date(2026, 1, 31),
            "mb_health": Decimal("8000"),
            "wcb": Decimal("2000"),
            "total": Decimal("10000"),
            "overhead_pct": Decimal("2000"),
            "private": Decimal("500"),
            "private_credit": Decimal("400"),
            "amount_due": Decimal("1600"),
            "warnings": [],
        }, CLASSIC_FIELDS)
        self.assertEqual(entry["private_credit"], Decimal("-400.00"))
        self.assertEqual(entry["amount_due"], Decimal("1600.00"))
        self.assertEqual(entry["adjustment"], Decimal("0.00"))

    def test_disagreement_becomes_an_adjustment_instead_of_a_silent_total(self):
        entry = finalize_entry({
            "format": "owners",
            "date": date(2026, 1, 31),
            "mid_month_mb": Decimal("100"),
            "mid_month_wcb": Decimal("0"),
            "month_end_mb": Decimal("0"),
            "month_end_wcb": Decimal("0"),
            "private": Decimal("10"),
            "total_earnings": Decimal("110"),
            "flat_overhead": Decimal("100"),
            "owners_net": Decimal("95"),  # flat minus private would be 90
            "warnings": [],
        }, OWNERS_FIELDS)
        self.assertEqual(entry["oh_minus_private"], Decimal("-10.00"))
        self.assertEqual(entry["amount_due"], Decimal("95.00"))
        self.assertEqual(entry["adjustment"], Decimal("5.00"))
        charges = entry["flat_overhead"]
        self.assertEqual(
            charges + entry["oh_minus_private"] + entry["adjustment"],
            entry["amount_due"],
        )

    def test_missing_rate_and_missing_amount_is_an_error(self):
        fields = [
            FieldSpec("overhead_25", "Overhead with no rate written down"),
            FieldSpec("overhead_15", "Lower overhead"),
            FieldSpec("private_credit", "Credit"),
            FieldSpec("amount_due", "Amount Due"),
        ]
        with self.assertRaises(InvoiceError):
            finalize_entry({
                "format": "sc",
                "date": date(2026, 1, 31),
                "mb_health": Decimal("100"),
                "warnings": [],
            }, fields)

    def test_workbook_overhead_is_kept_when_it_disagrees_with_the_template_rate(self):
        entry = finalize_entry({
            "format": "sc",
            "date": date(2026, 1, 31),
            "mb_health": Decimal("1000"),
            "ics": Decimal("0"),
            "wcb": Decimal("0"),
            "private": Decimal("0"),
            "overhead_25": Decimal("999"),
            "overhead_15": Decimal("0"),
            "private_credit": Decimal("0"),
            "amount_due": Decimal("999"),
            "warnings": [],
        }, SC_FIELDS)
        self.assertEqual(entry["overhead_25"], Decimal("999.00"))
        self.assertTrue(any("workbook" in warning.lower() for warning in entry["warnings"]))

    def test_merge_adds_cents_and_does_not_require_every_key(self):
        first = {"date": date(2026, 1, 1), "format": "classic", "amount_due": Decimal("10.10"),
                 "overhead_pct": Decimal("10.10"), "warnings": ["same"], "adjustment": Decimal("0")}
        second = {"date": date(2026, 2, 1), "format": "classic", "amount_due": Decimal("10.20"),
                  "overhead_pct": Decimal("10.20"), "private_credit": Decimal("-1.00"),
                  "warnings": ["same", "only second"], "adjustment": Decimal("0")}
        merged = merge_entries([first, second])
        self.assertEqual(merged["amount_due"], Decimal("20.30"))
        self.assertEqual(merged["overhead_pct"], Decimal("20.30"))
        self.assertEqual(merged["private_credit"], Decimal("-1.00"))
        self.assertEqual(merged["warnings"], ["same", "only second"])
        self.assertEqual(merged["adjustment"], Decimal("0.00"))

    def test_names_and_filenames(self):
        when = date(2026, 1, 31)
        self.assertEqual(invoice_number("tb", when), "TB-20260131")
        self.assertEqual(invoice_filename("TB", when), "TB Jan 31 26.pdf")
        self.assertEqual(output_folder_name(when), "Jan 31 26 OH")
        self.assertEqual(invoice_filename("BSO", date(2026, 2, 8)), "BSO Feb 8 26.pdf")


if __name__ == "__main__":
    unittest.main()
