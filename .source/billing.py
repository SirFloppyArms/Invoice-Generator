"""Money, dates, and the rules for which periods go on an invoice.

Dollar amounts are Decimal values rounded half-up to the cent. That keeps
the printed lines, the amount due, and the $150 threshold on the same numbers.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Mapping, Sequence


class InvoiceError(Exception):
    """A problem the person running the tool can fix."""


MONEY = Decimal("0.01")
THRESHOLD_DEFAULT = Decimal("150.00")
# Excel's day 1 is 1900-01-01, and it treats 1900 as a leap year.
# For dates after 1899-12-30 the serial is days since that date.
EXCEL_EPOCH = date(1899, 12, 30)

CHARGE_KEYS = frozenset({
    "overhead_pct",
    "overhead_25",
    "overhead_15",
    "flat_overhead",
})
CREDIT_KEYS = frozenset({
    "private_credit",
    "oh_minus_private",
})
TOTAL_KEYS = frozenset({
    "amount_due",
    "total_overhead",
})
REFERENCE_KEYS = frozenset({
    "mb_health",
    "wcb",
    "total",
    "ics",
    "abpp_dc",
    "mb_health_minus",
    "mid_month_mb",
    "mid_month_wcb",
    "month_end_mb",
    "month_end_wcb",
    "private",
    "total_earnings",
    "age",
    "disease",
})


@dataclass(frozen=True)
class FieldSpec:
    """One line the doctor's template wants on the invoice."""

    key: str
    label: str


def money_round(amount) -> Decimal:
    """Round half-up to the cent. The sign is applied after rounding."""
    if isinstance(amount, bool) or amount is None:
        raise InvoiceError(f"Expected a dollar amount, found {amount!r}.")
    if isinstance(amount, float):
        if amount != amount or amount in (float("inf"), float("-inf")):
            raise InvoiceError(f"Expected a dollar amount, found {amount!r}.")
        amount = Decimal(str(amount))
    elif isinstance(amount, int):
        amount = Decimal(amount)
    elif isinstance(amount, str):
        amount = Decimal(amount)
    elif not isinstance(amount, Decimal):
        raise InvoiceError(f"Expected a dollar amount, found {type(amount).__name__}.")
    negative = amount < 0
    rounded = abs(amount).quantize(MONEY, rounding=ROUND_HALF_UP)
    return -rounded if negative else rounded


def format_currency(amount: Decimal) -> str:
    """Accounting format: $1,234.56 or ($1,234.56)."""
    rounded = money_round(amount)
    body = f"${abs(rounded):,.2f}"
    if rounded < 0:
        return f"({body})"
    return body


def parse_money(value):
    """Parse a workbook cell.

    Returns None when the cell is blank. Raises InvoiceError when the cell
    has something that is not a dollar amount.
    """
    if value is None:
        return None
    if isinstance(value, str):
        text = value.replace("\u00a0", "").replace(" ", "").strip()
        if not text:
            return None
        if text.startswith("#"):
            raise InvoiceError(f"the cell contains the Excel error {text}")
        negative = False
        if text[0] == "(" and text[-1] == ")":
            negative = True
            text = text[1:-1].strip()
        if text.endswith("-"):
            negative = not negative
            text = text[:-1].strip()
        upper = text.upper()
        if upper.endswith("CR"):
            negative = not negative
            text = text[:-2].strip()
        elif upper.endswith("DR"):
            text = text[:-2].strip()
        if text.startswith("+"):
            text = text[1:].strip()
        if text.startswith("-"):
            negative = not negative
            text = text[1:].strip()
        text = text.replace("$", "").replace(",", "")
        if not text:
            return None
        if text.endswith("%"):
            raise InvoiceError(f"found a percentage ({value!r}) where a dollar amount was expected")
        try:
            amount = Decimal(text)
        except (InvalidOperation, ValueError) as exc:
            raise InvoiceError(f"cannot read {value!r} as a dollar amount") from exc
        if negative:
            amount = -amount
        return money_round(amount)
    if isinstance(value, datetime):
        raise InvoiceError("found a date where a dollar amount was expected")
    if isinstance(value, date):
        raise InvoiceError("found a date where a dollar amount was expected")
    if isinstance(value, (int, float, Decimal)):
        return money_round(value)
    raise InvoiceError(f"cannot read {value!r} as a dollar amount")


def parse_date(value):
    """Parse a workbook date. Returns None when the cell is not a date."""
    if value is None or value is False or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = float(value)
        if 20000 <= number <= 80000:
            return EXCEL_EPOCH + timedelta(days=int(number))
        return None
    if not isinstance(value, str):
        return None
    text = value.strip()
    if not text:
        return None
    for fmt in (
        "%Y-%m-%d",
        "%Y-%m-%d %H:%M:%S",
        "%Y/%m/%d",
        "%d-%b-%Y",
        "%d-%b-%y",
        "%b %d, %Y",
        "%B %d, %Y",
        "%b %d %Y",
        "%B %d %Y",
        "%d %b %Y",
        "%d %B %Y",
    ):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    slash = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{2,4})", text)
    if slash:
        first, second, year = (int(part) for part in slash.groups())
        if year < 100:
            year += 2000
        month, day = first, second
        # If the first number cannot be a month, the cell is day/month/year.
        if first > 12 and second <= 12:
            month, day = second, first
        try:
            return date(year, month, day)
        except ValueError:
            return None
    return None


def slash_date_is_ambiguous(value) -> bool:
    if not isinstance(value, str):
        return False
    match = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{2,4})", value.strip())
    if not match:
        return False
    first, second = int(match.group(1)), int(match.group(2))
    return first <= 12 and second <= 12


def user_date(text: str) -> date:
    """Parse a date typed at the prompt. Requires an explicit, unambiguous date."""
    text = (text or "").strip()
    if not text:
        raise InvoiceError("Enter a date like 2026-01-31.")
    for fmt in (
        "%Y-%m-%d",
        "%Y/%m/%d",
        "%b %d, %Y",
        "%B %d, %Y",
        "%b %d %Y",
        "%B %d %Y",
        "%d %b %Y",
        "%d %B %Y",
    ):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise InvoiceError("Use a date like 2026-01-31.")


def format_long_date(when: date) -> str:
    return f"{when.strftime('%B')} {when.day}, {when.year}"


def invoice_number(abbrev: str, when: date) -> str:
    clean = re.sub(r"[^A-Za-z0-9]", "", abbrev or "").upper()
    if not clean:
        raise InvoiceError("The doctor template is missing an abbreviation.")
    return f"{clean}-{when:%Y%m%d}"


def invoice_filename(abbrev: str, when: date) -> str:
    clean = (abbrev or "").strip()
    if not clean:
        raise InvoiceError("The doctor template is missing an abbreviation.")
    return f"{clean} {when:%b} {when.day} {when:%y}.pdf"


def output_folder_name(when: date) -> str:
    return f"{when:%b} {when.day} {when:%y} OH"


def rate_from_label(label: str):
    match = re.search(r"(\d+(?:\.\d+)?)\s*%", label or "")
    if not match:
        return None
    return Decimal(match.group(1)) / Decimal("100")


def _rate_for(fields: Sequence[FieldSpec], key: str):
    for spec in fields:
        if spec.key == key:
            return rate_from_label(spec.label)
    return None


def _took(raw: Mapping, key: str):
    """A rounded amount, or None when the column or cell has no number."""
    if key not in raw or raw[key] is None:
        return None
    return money_round(raw[key])


def _zero(raw: Mapping, key: str) -> Decimal:
    value = _took(raw, key)
    return Decimal("0.00") if value is None else value


def negate_credit(amount: Decimal) -> Decimal:
    """Credit columns store the amount to subtract. Show it as a deduction."""
    return money_round(-amount)


@dataclass(frozen=True)
class PeriodAmount:
    when: date
    amount_due: Decimal


@dataclass(frozen=True)
class InvoiceGroup:
    """One invoice, or a balance that is still under the minimum."""

    periods: tuple
    closed: bool

    @property
    def total(self) -> Decimal:
        return money_round(sum((period.amount_due for period in self.periods), Decimal("0.00")))

    @property
    def close_date(self):
        if not self.closed or not self.periods:
            return None
        return self.periods[-1].when


def group_periods(periods: Sequence[PeriodAmount], threshold: Decimal = THRESHOLD_DEFAULT) -> list:
    """Group periods so each one is billed at most once.

    Walk from oldest to newest. Amounts under the minimum are held. They are
    attached to the next invoice: either the date whose own amount is already
    at the minimum, or the date that pushes the held total up to the minimum.
    A later invoice does not go back across one that has already closed.
    """
    threshold = money_round(threshold)
    if threshold < 0:
        raise InvoiceError("The minimum invoice amount cannot be negative.")
    ordered = sorted(periods, key=lambda period: period.when)
    seen = set()
    for period in ordered:
        if period.when in seen:
            raise InvoiceError(
                f"{format_long_date(period.when)} appears more than once for this doctor."
            )
        seen.add(period.when)

    groups = []
    bucket = []
    total = Decimal("0.00")
    for period in ordered:
        bucket.append(period)
        total = money_round(total + period.amount_due)
        if period.amount_due >= threshold or total >= threshold:
            groups.append(InvoiceGroup(tuple(bucket), True))
            bucket = []
            total = Decimal("0.00")
    if bucket:
        groups.append(InvoiceGroup(tuple(bucket), False))
    return groups


def group_containing(groups: Sequence[InvoiceGroup], when: date):
    for group in groups:
        if any(period.when == when for period in group.periods):
            return group
    return None


def finalize_entry(raw: Mapping, fields: Sequence[FieldSpec]) -> dict:
    """Turn one workbook period into the dollar amounts the template can print."""
    layout = raw.get("format")
    warnings = list(raw.get("warnings") or [])
    if layout == "owners":
        entry = _finalize_owners(raw, warnings)
    elif layout == "sc":
        entry = _finalize_sc(raw, fields, warnings)
    elif layout == "classic":
        entry = _finalize_classic(raw, fields, warnings)
    else:
        raise InvoiceError(f"Unknown billing layout {layout!r}.")
    entry["date"] = raw["date"]
    entry["format"] = layout
    entry["warnings"] = warnings
    reconcile(entry, fields)
    return entry


def _finalize_owners(raw: Mapping, warnings: list) -> dict:
    entry = {
        "mid_month_mb": _zero(raw, "mid_month_mb"),
        "mid_month_wcb": _zero(raw, "mid_month_wcb"),
        "month_end_mb": _zero(raw, "month_end_mb"),
        "month_end_wcb": _zero(raw, "month_end_wcb"),
        "private": _zero(raw, "private"),
        "total_earnings": _zero(raw, "total_earnings"),
        "flat_overhead": _zero(raw, "flat_overhead"),
    }
    parts = money_round(
        entry["mid_month_mb"]
        + entry["mid_month_wcb"]
        + entry["month_end_mb"]
        + entry["month_end_wcb"]
        + entry["private"]
    )
    if _took(raw, "total_earnings") is not None and entry["total_earnings"] != parts:
        warnings.append(
            f"Total earnings {format_currency(entry['total_earnings'])} does not equal "
            f"the billing lines ({format_currency(parts)})."
        )
    entry["oh_minus_private"] = negate_credit(entry["private"])
    computed = money_round(entry["flat_overhead"] + entry["oh_minus_private"])
    net = _took(raw, "owners_net")
    if net is None:
        warnings.append(
            "No 'OH minus private' total was found. Amount due is flat overhead minus private billings."
        )
        amount = computed
    else:
        amount = net
    entry["total_overhead"] = amount
    entry["amount_due"] = amount
    return entry


def _finalize_sc(raw: Mapping, fields: Sequence[FieldSpec], warnings: list) -> dict:
    mb = _zero(raw, "mb_health")
    ics = _zero(raw, "ics")
    wcb = _zero(raw, "wcb")
    private = _zero(raw, "private")
    age = _zero(raw, "age")
    disease = _zero(raw, "disease")

    abpp = _took(raw, "abpp_dc")
    summed_abpp = money_round(age + disease)
    if abpp is None:
        abpp = summed_abpp
    elif abpp != summed_abpp and (_took(raw, "age") is not None or _took(raw, "disease") is not None):
        warnings.append(
            f"ABPP and disease clusters are {format_currency(abpp)} in the workbook "
            f"and {format_currency(summed_abpp)} from Age plus disease clusters. "
            "The workbook figure was kept."
        )

    mb_minus = _took(raw, "mb_health_minus")
    computed_minus = money_round(mb - ics - abpp)
    if mb_minus is None:
        mb_minus = computed_minus
    elif mb_minus != computed_minus:
        warnings.append(
            f"MB Health after ICS, ABPP, and disease clusters is {format_currency(mb_minus)} "
            f"in the workbook and {format_currency(computed_minus)} from the lines. "
            "The workbook figure was kept."
        )

    overhead_25 = _component(
        raw, warnings, "overhead_25",
        _percent_amount(mb_minus + wcb, _rate_for(fields, "overhead_25")),
        "the higher overhead rate",
    )
    overhead_15 = _component(
        raw, warnings, "overhead_15",
        _percent_amount(abpp, _rate_for(fields, "overhead_15")),
        "the lower overhead rate",
    )
    credit = _component(
        raw, warnings, "private_credit",
        _percent_amount(private, _rate_for(fields, "private_credit")),
        "the private-billing credit",
    )
    computed_due = money_round(overhead_25 + overhead_15 - credit)
    amount = _took(raw, "amount_due")
    if amount is None:
        amount = computed_due
        if "amount_due" in raw:
            warnings.append("The amount-due cell was empty. It was calculated from the overhead lines.")
    return {
        "mb_health": mb,
        "ics": ics,
        "abpp_dc": abpp,
        "mb_health_minus": mb_minus,
        "wcb": wcb,
        "overhead_25": overhead_25,
        "overhead_15": overhead_15,
        "private": private,
        "private_credit": negate_credit(credit),
        "amount_due": amount,
    }


def _finalize_classic(raw: Mapping, fields: Sequence[FieldSpec], warnings: list) -> dict:
    mb = _zero(raw, "mb_health")
    wcb = _zero(raw, "wcb")
    private = _zero(raw, "private")
    summed = money_round(mb + wcb)
    total = _took(raw, "total")
    if total is None:
        total = summed
    elif total != summed:
        warnings.append(
            f"TOTAL is {format_currency(total)} but MB Health plus WCB is {format_currency(summed)}. "
            "The workbook total was kept."
        )

    overhead = _took(raw, "overhead_pct")
    rate = _rate_for(fields, "overhead_pct")
    calculated_overhead = _percent_amount(total, rate)
    if overhead is None:
        if calculated_overhead is None:
            raise InvoiceError(
                "This sheet has no overhead amount. Add an overhead column, or put a rate "
                "such as (20%) on the overhead line in the doctor's template."
            )
        overhead = calculated_overhead
        warnings.append("Overhead was calculated from the rate in the template because the workbook cell was empty.")
    elif calculated_overhead is not None and overhead != calculated_overhead:
        warnings.append(
            f"Overhead is {format_currency(overhead)} in the workbook and "
            f"{format_currency(calculated_overhead)} at the template rate. The workbook figure was kept."
        )

    credit = _took(raw, "private_credit")
    credit_rate = _rate_for(fields, "private_credit")
    calculated_credit = _percent_amount(private, credit_rate)
    if credit is None:
        if calculated_credit is None:
            credit = Decimal("0.00")
            warnings.append("No private-billing credit was found. Using $0.00.")
        else:
            credit = calculated_credit
            warnings.append(
                "The private-billing credit was calculated from the rate in the template "
                "because the workbook cell was empty."
            )
    elif calculated_credit is not None and credit != calculated_credit:
        warnings.append(
            f"The private-billing credit is {format_currency(credit)} in the workbook and "
            f"{format_currency(calculated_credit)} at the template rate. The workbook figure was kept."
        )

    computed_due = money_round(overhead - credit)
    amount = _took(raw, "amount_due")
    if amount is None:
        amount = computed_due
        warnings.append(
            "Amount due was calculated as overhead minus the private-billing credit "
            "because the workbook cell was empty."
        )
    return {
        "mb_health": mb,
        "wcb": wcb,
        "total": total,
        "overhead_pct": overhead,
        "private": private,
        "private_credit": negate_credit(credit),
        "amount_due": amount,
    }


def _percent_amount(base: Decimal, rate):
    if rate is None:
        return None
    return money_round(base * rate)


def _component(raw: Mapping, warnings: list, key: str, calculated, label: str) -> Decimal:
    given = _took(raw, key)
    if given is not None:
        if calculated is not None and given != calculated:
            warnings.append(
                f"{label.capitalize()} is {format_currency(given)} in the workbook and "
                f"{format_currency(calculated)} from the template rate. The workbook figure was kept."
            )
        return given
    if calculated is None:
        raise InvoiceError(
            f"Cannot fill {label}. Add the amount to the workbook, or add a rate "
            "such as (25%) to that line in the doctor's template."
        )
    if key in raw:
        # The column exists but this cell was blank or an unsaved formula.
        warnings.append(f"{label.capitalize()} was calculated from the template rate because the cell was empty.")
    return calculated


def reconcile(entry: dict, fields: Sequence[FieldSpec]) -> Decimal:
    """Set entry['adjustment'] so the lines that will be printed equal amount due.

    The workbook amount due is what gets billed. The adjustment is the gap
    between that figure and the charge and credit lines the template shows.
    """
    shown = {spec.key for spec in fields}
    charges = sum(
        (entry[key] for key in CHARGE_KEYS if key in shown and isinstance(entry.get(key), Decimal)),
        Decimal("0.00"),
    )
    credits = sum(
        (entry[key] for key in CREDIT_KEYS if key in shown and isinstance(entry.get(key), Decimal)),
        Decimal("0.00"),
    )
    expected = money_round(charges + credits)
    adjustment = money_round(entry["amount_due"] - expected)
    entry["adjustment"] = adjustment
    return adjustment


def merge_entries(entries: Sequence[dict]) -> dict:
    """Add dollar fields across periods. Rates are not included, so they cannot be summed."""
    if not entries:
        raise InvoiceError("There are no billing periods to combine.")
    if len(entries) == 1:
        merged = dict(entries[0])
        merged["warnings"] = list(entries[0].get("warnings") or [])
        return merged

    merged = {
        "date": entries[-1]["date"],
        "format": entries[0].get("format"),
        "warnings": [],
    }
    money_keys = set()
    for entry in entries:
        for key, value in entry.items():
            if key == "adjustment":
                continue
            if isinstance(value, Decimal):
                money_keys.add(key)
    for key in sorted(money_keys):
        total = Decimal("0.00")
        for entry in entries:
            value = entry.get(key, Decimal("0.00"))
            if value is None:
                value = Decimal("0.00")
            if not isinstance(value, Decimal):
                raise InvoiceError(f"Cannot add '{key}' across periods because it is not a dollar amount.")
            total += value
        merged[key] = money_round(total)

    seen = set()
    for entry in entries:
        for warning in entry.get("warnings") or []:
            if warning in seen:
                continue
            seen.add(warning)
            merged["warnings"].append(warning)
    merged["adjustment"] = Decimal("0.00")
    return merged


def get_amount_due(entry: Mapping) -> Decimal:
    amount = entry.get("amount_due")
    if not isinstance(amount, Decimal):
        raise InvoiceError("This billing period has no amount due.")
    return amount


def adjustment_warning(entry: Mapping) -> str:
    return (
        f"The printed charge and credit lines add up to "
        f"{format_currency(entry['amount_due'] - entry['adjustment'])}, but the workbook "
        f"amount due is {format_currency(entry['amount_due'])}. An adjustment of "
        f"{format_currency(entry['adjustment'])} was added so the invoice matches the workbook."
    )
