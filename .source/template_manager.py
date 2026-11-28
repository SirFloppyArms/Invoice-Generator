"""Read the doctor templates and describe one invoice for the PDF."""
from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Sequence

from billing import (
    CHARGE_KEYS,
    CREDIT_KEYS,
    THRESHOLD_DEFAULT,
    TOTAL_KEYS,
    FieldSpec,
    InvoiceError,
    format_currency,
    format_long_date,
    invoice_number,
)


# These are the clinic details the previous PDF already printed. They are
# used only when templates/clinic.txt does not include a value.
DEFAULT_ADDRESS = "Unit 7-1099 Kingsbury Ave., Winnipeg, Manitoba, R2P 2P9"
DEFAULT_PHONE = "204-615-8550"
DEFAULT_FAX = "204-615-8089"
DEFAULT_TITLE = "Manitoba Health Billings & Overhead Fees"


@dataclass
class ClinicInfo:
    name: str = "Kingsbury Family Medical Centre"
    address: str = DEFAULT_ADDRESS
    phone: str = DEFAULT_PHONE
    fax: str = DEFAULT_FAX
    tax_number: str = ""
    payment_terms: str = ""
    title: str = DEFAULT_TITLE
    minimum_invoice: Decimal = THRESHOLD_DEFAULT


class TemplateManager:
    """One doctor's text template."""

    def __init__(self, template_path: str):
        self.template_path = str(template_path)
        self.path = Path(template_path)
        self.doctor_name = ""
        self.doctor_abb = ""
        self.fields: list[FieldSpec] = []
        self._parse()

    def _parse(self) -> None:
        try:
            content = self.path.read_text(encoding="utf-8-sig")
        except OSError as exc:
            raise InvoiceError(f"Could not read {self.path.name}: {exc}") from exc

        sections = _sections(content)
        if "doctor" not in sections:
            raise InvoiceError(f"{self.path.name} is missing a [Doctor] section.")
        if "fields" not in sections:
            raise InvoiceError(f"{self.path.name} is missing a [Fields] section.")

        doctor = dict(_pairs(sections["doctor"]))
        self.doctor_name = doctor.get("name", "").strip()
        self.doctor_abb = doctor.get("abb", "").strip()
        if not self.doctor_name:
            raise InvoiceError(f"{self.path.name} needs a line like: name = Dr. A. Example")
        if not self.doctor_abb:
            raise InvoiceError(f"{self.path.name} needs a line like: abb = AE")

        seen = set()
        for key, label in _pairs(sections["fields"]):
            if not key:
                raise InvoiceError(f"{self.path.name} has a field with a blank name.")
            if key in seen:
                raise InvoiceError(f"{self.path.name} lists '{key}' more than once.")
            if not label:
                raise InvoiceError(f"{self.path.name} field '{key}' needs a label after the equals sign.")
            seen.add(key)
            self.fields.append(FieldSpec(key, label))
        if not self.fields:
            raise InvoiceError(f"{self.path.name} has no lines under [Fields].")
        if not any(spec.key in TOTAL_KEYS for spec in self.fields):
            raise InvoiceError(
                f"{self.path.name} needs an amount-due line "
                "(amount_due = ... or total_overhead = ...)."
            )

    def find_display_name(self, last_name: str = "") -> str:
        return self.doctor_name or f"Dr. {last_name.title()}"

    def get_abbreviation(self) -> str:
        return self.doctor_abb

    def fill_template(
        self,
        output_path,
        invoice_date,
        doctor_display_name: str,
        values: dict,
        start_date=None,
        period_dates: Sequence | None = None,
        clinic: ClinicInfo | None = None,
        header_path: str | None = None,
    ) -> dict:
        """Build the description the PDF renderer draws. output_path is unused."""
        del output_path
        clinic = clinic or ClinicInfo()
        dates = list(period_dates) if period_dates else [invoice_date]
        if start_date is not None and start_date not in dates:
            dates = [start_date, *dates]
        dates = sorted(set(dates))
        start = dates[0]
        end = dates[-1]
        if start == end:
            period_display = format_long_date(end)
            combined = None
        else:
            period_display = f"{format_long_date(start)} to {format_long_date(end)}"
            listed = ", ".join(format_long_date(item) for item in dates)
            combined = (
                f"This invoice combines {len(dates)} billing periods held until the total "
                f"reached {format_currency(clinic.minimum_invoice)}: {listed}."
            )

        return {
            "doctor_name": doctor_display_name,
            "doctor_abbrev": self.doctor_abb,
            "invoice_number": invoice_number(self.doctor_abb, invoice_date),
            "invoice_date_display": format_long_date(invoice_date),
            "period_display": period_display,
            "combined_note": combined,
            "sections": _line_sections(self.fields, values),
            "summary": _summary(self.fields, values),
            "amount_due": values["amount_due"],
            "amount_due_label": _total_label(self.fields),
            "clinic": {
                "name": clinic.name,
                "address": clinic.address,
                "phone": clinic.phone,
                "fax": clinic.fax,
                "tax_number": clinic.tax_number,
                "payment_terms": clinic.payment_terms,
                "title": clinic.title,
            },
            "header_path": header_path,
            "warnings": list(values.get("warnings") or []),
        }


def load_clinic(templates_dir: Path) -> ClinicInfo:
    """Read templates/clinic.txt. Missing values keep the historical clinic details."""
    path = Path(templates_dir) / "clinic.txt"
    clinic = ClinicInfo()
    if not path.is_file():
        return clinic
    try:
        content = path.read_text(encoding="utf-8-sig")
    except OSError as exc:
        raise InvoiceError(f"Could not read {path.name}: {exc}") from exc
    sections = _sections(content)
    body = sections.get("clinic")
    if body is None:
        raise InvoiceError("templates/clinic.txt needs a [Clinic] section.")
    values = {key: label for key, label in _pairs(body)}
    if "name" in values and values["name"].strip():
        clinic.name = values["name"].strip()
    if "address" in values:
        clinic.address = values["address"].strip() or DEFAULT_ADDRESS
    if "phone" in values:
        clinic.phone = values["phone"].strip() or DEFAULT_PHONE
    if "fax" in values:
        clinic.fax = values["fax"].strip() or DEFAULT_FAX
    if "title" in values and values["title"].strip():
        clinic.title = values["title"].strip()
    # Blank means "print Not specified". Do not invent a number or terms.
    clinic.tax_number = values.get("tax_number", "").strip()
    clinic.payment_terms = values.get("payment_terms", "").strip()
    if "minimum_invoice" in values and values["minimum_invoice"].strip():
        from billing import parse_money
        parsed = parse_money(values["minimum_invoice"].strip())
        if parsed is None:
            raise InvoiceError("minimum_invoice in templates/clinic.txt is blank.")
        if parsed < 0:
            raise InvoiceError("minimum_invoice in templates/clinic.txt cannot be negative.")
        clinic.minimum_invoice = parsed
    return clinic


def _sections(content: str) -> dict:
    found = {}
    current = None
    for line in content.splitlines():
        stripped = line.strip()
        header = re.fullmatch(r"\[([^\[\]]+)\]", stripped)
        if header:
            current = header.group(1).strip().casefold()
            found.setdefault(current, [])
            continue
        if current is not None:
            found[current].append(line)
    return found


def _pairs(lines: Sequence[str]) -> list:
    pairs = []
    for line in lines:
        body = line.split("#", 1)[0].strip()
        if not body or "=" not in body:
            continue
        key, value = body.split("=", 1)
        pairs.append((key.strip(), value.strip()))
    return pairs


def _total_label(fields: Sequence[FieldSpec]) -> str:
    for spec in fields:
        if spec.key in TOTAL_KEYS:
            return spec.label
    return "Amount due"


def _line_sections(fields: Sequence[FieldSpec], values: dict) -> list:
    reference = []
    overhead = []
    for spec in fields:
        if spec.key in TOTAL_KEYS:
            continue
        amount = values.get(spec.key)
        if not isinstance(amount, Decimal):
            continue
        row = {"label": spec.label, "amount": amount}
        if spec.key in CHARGE_KEYS or spec.key in CREDIT_KEYS:
            overhead.append(row)
        else:
            reference.append(row)
    adjustment = values.get("adjustment") or Decimal("0.00")
    if adjustment != 0:
        overhead.append({
            "label": "Adjustment to match the workbook total",
            "amount": adjustment,
        })

    sections = []
    if reference:
        sections.append({
            "title": "Billings for reference",
            "note": "These figures are not added into the amount due.",
            "rows": reference,
        })
    if overhead:
        sections.append({
            "title": "Overhead calculation",
            "note": None,
            "rows": overhead,
        })
    return sections


def _summary(fields: Sequence[FieldSpec], values: dict) -> list:
    shown = {spec.key for spec in fields}
    charges = sum(
        (values[key] for key in CHARGE_KEYS if key in shown and isinstance(values.get(key), Decimal)),
        Decimal("0.00"),
    )
    credits = sum(
        (values[key] for key in CREDIT_KEYS if key in shown and isinstance(values.get(key), Decimal)),
        Decimal("0.00"),
    )
    adjustment = values.get("adjustment") or Decimal("0.00")
    rows = []
    if charges != 0 or any(key in shown for key in CHARGE_KEYS):
        rows.append({"label": "Overhead fees", "amount": charges, "emphasis": False})
    if credits != 0:
        label = "Less credits" if credits < 0 else "Credits"
        rows.append({"label": label, "amount": credits, "emphasis": False})
    if adjustment != 0:
        rows.append({"label": "Adjustment", "amount": adjustment, "emphasis": False})
    rows.append({
        "label": _total_label(fields),
        "amount": values["amount_due"],
        "emphasis": True,
    })
    return rows
