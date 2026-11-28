"""Read doctor billing periods from the clinic workbook.

Three layouts are recognized from the sheet itself:

* Owners OH: one sheet whose name contains "Owners OH", with a block per doctor.
* Salter/Collister: a sheet named for the doctor with Date, MB Health, and ICS columns.
* Classic: a sheet named for the doctor with Date and MB Health (or Amount due) columns.

Headers are matched by meaning, not by column letter. Merged cells are read
from the cell that holds the value. Currency text and Excel date serials are
accepted. A formula with no saved result is reported; it is not turned into $0.
"""
from __future__ import annotations

import re
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from billing import InvoiceError, format_long_date, parse_date, slash_date_is_ambiguous


MAX_ROWS = 3000
MAX_COLS = 40
METRIC_TOKENS = {
    "mid", "month", "end", "total", "private", "overhead", "date", "health",
    "wcb", "fiscal", "year", "amount", "due", "owners", "flat", "ics", "age",
    "disease", "summary", "billings", "mb", "oh", "minus", "earnings", "clusters",
    "cluster", "notes", "note",
}
SKIP_SHEET_NAMES = {
    "notes", "note", "readme", "read me", "sheet1", "sheet2", "sheet3",
}


class DoctorBillingExtractor:
    """Load a workbook once and pull each doctor's periods out of it."""

    def __init__(self, excel_path: str):
        self.excel_path = str(excel_path)
        self.path = Path(excel_path)
        try:
            self.values = load_workbook(self.path, data_only=True)
        except Exception as exc:
            raise InvoiceError(
                f"Could not open '{self.path.name}'. Close it in Excel if it is open, "
                f"and make sure it is an .xlsx file.\n{exc}"
            ) from exc
        try:
            self.formulas = load_workbook(self.path, data_only=False)
        except Exception:
            self.formulas = None
        self._cache = {}
        self._blank_dates = {}

    def close(self) -> None:
        self.values.close()
        if self.formulas is not None:
            self.formulas.close()

    def raw_entries(self, doctor_key: str) -> list:
        key = doctor_key.strip().upper()
        if key not in self._cache:
            entries, blanks = self._load(key)
            self._cache[key] = entries
            self._blank_dates[key] = blanks
        return self._cache[key]

    def explain_missing_date(self, doctor_key: str, when) -> str:
        key = doctor_key.strip().upper()
        entries = self.raw_entries(key)
        available = ", ".join(format_long_date(item["date"]) for item in entries) or "none"
        message = f"No amounts for {key} on {format_long_date(when)}. Dates with amounts: {available}."
        if when in self._blank_dates.get(key, []):
            message += f" {format_long_date(when)} is on the sheet, but every amount cell on it is blank."
        return message

    def unmatched_billing(self, template_keys: set) -> list:
        """Billing sheets or doctor blocks that have no template file."""
        known = {_sheet_key(key) for key in template_keys}
        known_tokens = {key.strip().upper() for key in template_keys}
        notes = []
        for name in self.values.sheetnames:
            if _is_owners_sheet(name) or name.casefold().strip() in SKIP_SHEET_NAMES:
                continue
            grid = self._grid(self.values[name])
            if not _has_billing_header(grid):
                continue
            if _sheet_key(name) not in known:
                notes.append(f"Sheet '{name}' looks like a billing sheet but has no template file.")
        for sheet in self._owners_worksheets():
            grid = self._grid(sheet)
            for row in range(1, grid.max_row + 1):
                if not _looks_like_doctor_header(grid, row):
                    continue
                label = _header_label(grid, row)
                key = _doctor_token(label)
                if key and key not in known_tokens:
                    notes.append(
                        f"'{label}' on sheet '{sheet.title}' has no template file "
                        f"(expected templates/{key}.txt)."
                    )
        return notes

    def _load(self, key: str):
        sheet = self._find_doctor_sheet(key)
        if sheet is not None:
            grid = self._grid(sheet)
            if _has_ics_header(grid):
                return _read_table(grid, "sc", sheet.title, key)
            if _has_billing_header(grid):
                return _read_table(grid, "classic", sheet.title, key)

        collected = []
        blanks = []
        found_section = False
        for owners in self._owners_worksheets():
            grid = self._grid(owners)
            entries, sheet_blanks, found = _read_owners(grid, key, owners.title)
            if found:
                found_section = True
                collected.extend(entries)
                blanks.extend(sheet_blanks)
        if found_section:
            return _unique_dates(collected, key), blanks

        if sheet is not None:
            raise InvoiceError(
                f"Sheet '{sheet.title}' is named for {key} but has no billing table. "
                "It needs a header row with Date and MB Health, or a block on the Owners OH sheet."
            )
        names = ", ".join(self.values.sheetnames) or "(none)"
        raise InvoiceError(f"No sheet or Owners OH block for {key}. Sheets in the workbook: {names}.")

    def _find_doctor_sheet(self, key: str):
        target = _sheet_key(key)
        for name in self.values.sheetnames:
            if _is_owners_sheet(name):
                continue
            if _sheet_key(name) == target:
                return self.values[name]
        return None

    def _owners_worksheets(self) -> list:
        return [self.values[name] for name in self.values.sheetnames if _is_owners_sheet(name)]

    def _grid(self, worksheet):
        formula_sheet = None
        if self.formulas is not None and worksheet.title in self.formulas.sheetnames:
            formula_sheet = self.formulas[worksheet.title]
        return _Grid(worksheet, formula_sheet)


class _Grid:
    def __init__(self, worksheet, formula_sheet):
        self.ws = worksheet
        self.formula_ws = formula_sheet
        self.merges = _merge_map(worksheet)
        self.formula_merges = _merge_map(formula_sheet) if formula_sheet is not None else {}
        actual_rows = worksheet.max_row or 1
        self.truncated = actual_rows > MAX_ROWS
        self.max_row = min(actual_rows, MAX_ROWS)
        self.max_col = min(max(worksheet.max_column or 1, 1), MAX_COLS)

    def raw(self, row: int, col: int):
        return _merged_value(self.ws, self.merges, row, col)

    def formula(self, row: int, col: int):
        if self.formula_ws is None:
            return None
        value = _merged_value(self.formula_ws, self.formula_merges, row, col)
        if isinstance(value, str) and value.startswith("="):
            return value
        return None

    def money(self, row: int, col: int, warnings: list, label: str):
        value = self.raw(row, col)
        formula = self.formula(row, col)
        where = f"{label} cell {get_column_letter(col)}{row}"
        if value is None and formula:
            warnings.append(
                f"{where} is a formula ({formula}) with no saved result. "
                "Open the workbook in Excel and save it so the result is stored. "
                "A calculated amount is used where the template rate makes that possible."
            )
            return None
        try:
            from billing import parse_money
            return parse_money(value)
        except InvoiceError as exc:
            raise InvoiceError(f"Sheet '{self.ws.title}' {where}: {exc}") from exc


def _merge_map(worksheet) -> dict:
    found = {}
    merged = getattr(worksheet, "merged_cells", None)
    if not merged:
        return found
    for span in merged.ranges:
        value = worksheet.cell(span.min_row, span.min_col).value
        for row in range(span.min_row, span.max_row + 1):
            for col in range(span.min_col, span.max_col + 1):
                found[(row, col)] = value
    return found


def _merged_value(worksheet, merges: dict, row: int, col: int):
    if (row, col) in merges:
        return merges[(row, col)]
    return worksheet.cell(row, col).value


def _normalize(value) -> str:
    if value is None:
        return ""
    text = str(value).replace("\u00a0", " ").replace("\n", " ").casefold()
    text = re.sub(r"[^a-z0-9%+]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _sheet_key(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", name.casefold())


def _is_owners_sheet(name: str) -> bool:
    return re.search(r"owners\s*oh", name, re.IGNORECASE) is not None


def _row_texts(grid: _Grid, row: int) -> dict:
    texts = {}
    for col in range(1, grid.max_col + 1):
        value = grid.raw(row, col)
        if value is not None and str(value).strip():
            texts[col] = str(value).strip()
    return texts


def _is_header_row(texts: dict) -> bool:
    norms = [_normalize(value) for value in texts.values()]
    has_date = any(item == "date" or item.startswith("date ") for item in norms)
    has_money = any(
        item in {"mb health", "ics", "wcb", "amount due", "private"} or "health" in item
        for item in norms
    )
    return has_date and has_money


def _has_billing_header(grid: _Grid) -> bool:
    for row in range(1, grid.max_row + 1):
        if _is_header_row(_row_texts(grid, row)):
            return True
    return False


def _has_ics_header(grid: _Grid) -> bool:
    for row in range(1, grid.max_row + 1):
        texts = _row_texts(grid, row)
        if not _is_header_row(texts):
            continue
        if any(_normalize(value) == "ics" or "indirect clinical" in _normalize(value) for value in texts.values()):
            return True
    return False


def _classify_header(header: str, layout: str):
    norm = _normalize(header)
    if not norm:
        return None
    if norm == "date" or norm.startswith("date "):
        return "date"
    direct = {
        "mb health": "mb_health",
        "mbhealth": "mb_health",
        "manitoba health": "mb_health",
        "wcb": "wcb",
        "workers compensation": "wcb",
        "total": "total",
        "private": "private",
        "private billings": "private",
        "amount due": "amount_due",
        "amount owing": "amount_due",
        "ics": "ics",
        "indirect clinical services": "ics",
        "age": "age",
        "disease clusters": "disease",
        "disease cluster": "disease",
        "abpp": "abpp_dc",
        "abpp dc": "abpp_dc",
    }
    if norm in direct:
        return direct[norm]
    if "disease" in norm:
        return "disease"
    if "overhead" in norm and "credit" in norm:
        return "private_credit"
    if "amount" in norm and "due" in norm:
        return "amount_due"
    match = re.fullmatch(r"x?\s*(\d+(?:\.\d+)?)\s*%", norm)
    if not match:
        return None
    percent = Decimal(match.group(1))
    if layout == "sc":
        if percent == Decimal("15"):
            return "overhead_15"
        if percent == Decimal("25"):
            return "overhead_25"
        if percent in (Decimal("75"), Decimal("80")):
            return "private_credit"
        return None
    if percent in (Decimal("15"), Decimal("20"), Decimal("25")):
        return "overhead_pct"
    if percent in (Decimal("75"), Decimal("80")):
        return "private_credit"
    return None


def _map_columns(texts: dict, layout: str, sheet_name: str, row: int) -> dict:
    columns = {}
    for col, header in texts.items():
        kind = _classify_header(header, layout)
        if kind is None:
            continue
        if kind in columns:
            raise InvoiceError(
                f"Sheet '{sheet_name}' row {row} has two '{header}' columns "
                f"({get_column_letter(columns[kind])} and {get_column_letter(col)}). "
                "Keep one."
            )
        columns[kind] = col
    if "date" not in columns:
        found = ", ".join(texts.values()) or "(none)"
        raise InvoiceError(
            f"Sheet '{sheet_name}' row {row} has no Date column. Headers found: {found}."
        )
    return columns


def _read_table(grid: _Grid, layout: str, sheet_name: str, doctor_key: str):
    columns = None
    entries = []
    blanks = []
    base_warnings = []
    if grid.truncated:
        base_warnings.append(
            f"Sheet '{sheet_name}' is very long. Only the first {MAX_ROWS} rows were read."
        )
    sheet_warnings = list(base_warnings)

    for row in range(1, grid.max_row + 1):
        texts = _row_texts(grid, row)
        if _is_header_row(texts):
            columns = _map_columns(texts, layout, sheet_name, row)
            sheet_warnings = list(base_warnings)
            sheet_warnings.extend(_missing_column_warnings(columns, layout, sheet_name))
            continue
        if columns is None:
            continue
        date_value = grid.raw(row, columns["date"])
        when = parse_date(date_value)
        if when is None:
            continue
        warnings = list(sheet_warnings)
        if slash_date_is_ambiguous(date_value):
            warnings.append(
                f"The date in {get_column_letter(columns['date'])}{row} was read as "
                f"{format_long_date(when)} (month/day/year). Use a real Excel date or YYYY-MM-DD "
                "if that is not what you meant."
            )
        raw = {"format": layout, "date": when, "warnings": warnings}
        any_amount = False
        any_formula = False
        for key, col in columns.items():
            if key == "date":
                continue
            amount = grid.money(row, col, warnings, key.replace("_", " "))
            raw[key] = amount
            if amount is not None:
                any_amount = True
            if grid.formula(row, col):
                any_formula = True
        if not any_amount and not any_formula:
            blanks.append(when)
            continue
        entries.append(raw)

    if not entries and not blanks:
        raise InvoiceError(
            f"Sheet '{sheet_name}' has a billing header but no dated amounts for {doctor_key}."
        )
    return _unique_dates(entries, doctor_key), blanks


def _missing_column_warnings(columns: dict, layout: str, sheet_name: str) -> list:
    warnings = []
    expected = {
        "classic": [("mb_health", "MB Health"), ("wcb", "WCB"), ("private", "Private")],
        "sc": [("mb_health", "MB Health"), ("ics", "ICS"), ("wcb", "WCB"), ("private", "Private")],
    }
    for key, label in expected.get(layout, []):
        if key not in columns:
            warnings.append(f"Sheet '{sheet_name}' has no {label} column. Those amounts are $0.00.")
    if layout == "sc" and "age" not in columns and "disease" not in columns and "abpp_dc" not in columns:
        warnings.append(
            f"Sheet '{sheet_name}' has no Age or disease-cluster column. "
            "The lower overhead rate uses $0.00."
        )
    return warnings


def _unique_dates(entries: list, doctor_key: str):
    ordered = sorted(entries, key=lambda item: item["date"])
    seen = {}
    for entry in ordered:
        when = entry["date"]
        if when in seen:
            raise InvoiceError(
                f"{doctor_key} has two amounts for {format_long_date(when)}. "
                "Remove the duplicate row or column before invoicing."
            )
        seen[when] = entry
    return ordered


def _doctor_token(value) -> str:
    if value is None:
        return ""
    words = [
        token for token in re.findall(r"[A-Za-z0-9]+", str(value))
        if token.casefold() not in {"dr", "doctor"}
    ]
    return words[-1].upper() if words else ""


def _name_matches(value, doctor_key: str) -> bool:
    if value is None:
        return False
    key = doctor_key.casefold()
    tokens = re.findall(r"[a-z0-9]+", str(value).casefold())
    if key in tokens:
        return True
    return "".join(tokens) == key


def _header_label(grid: _Grid, row: int):
    for col in (1, 2):
        value = grid.raw(row, col)
        if isinstance(value, str) and value.strip():
            return value
    return None


def _looks_like_doctor_header(grid: _Grid, row: int) -> bool:
    value = _header_label(grid, row)
    if value is None:
        return False
    tokens = re.findall(r"[A-Za-z]+", str(value))
    if not tokens or len(tokens) > 6:
        return False
    if any(token.casefold() in METRIC_TOKENS for token in tokens):
        return False
    if _date_count(grid, row) >= 1:
        return False
    for look in range(row + 1, min(row + 6, grid.max_row + 1)):
        if _date_count(grid, look) >= 1:
            return True
    return False


def _date_count(grid: _Grid, row: int) -> int:
    count = 0
    for col in range(1, grid.max_col + 1):
        if parse_date(grid.raw(row, col)) is not None:
            count += 1
    return count


def _date_columns(grid: _Grid, row: int) -> list:
    found = []
    started = False
    gap = 0
    for col in range(1, grid.max_col + 1):
        when = parse_date(grid.raw(row, col))
        if when is None:
            if started:
                gap += 1
                if gap >= 2:
                    break
            continue
        started = True
        gap = 0
        found.append((col, when))
    return found


def _read_owners(grid: _Grid, doctor_key: str, sheet_name: str):
    entries = []
    blanks = []
    found = False
    row = 1
    while row <= grid.max_row:
        if _looks_like_doctor_header(grid, row) and _name_matches(_header_label(grid, row), doctor_key):
            found = True
            block, block_blanks, next_row = _read_owners_block(grid, row, doctor_key, sheet_name)
            entries.extend(block)
            blanks.extend(block_blanks)
            row = next_row
            continue
        row += 1
    return entries, blanks, found


def _read_owners_block(grid: _Grid, header_row: int, doctor_key: str, sheet_name: str):
    date_row = None
    for look in range(header_row + 1, min(header_row + 6, grid.max_row + 1)):
        if _date_count(grid, look) >= 1 and not _looks_like_doctor_header(grid, look):
            date_row = look
            break
    if date_row is None:
        raise InvoiceError(
            f"Found {doctor_key} on sheet '{sheet_name}' at row {header_row}, "
            "but no row of dates underneath."
        )
    columns = _date_columns(grid, date_row)
    if not columns:
        raise InvoiceError(f"Found {doctor_key} on sheet '{sheet_name}', but none of the dates could be read.")

    field_rows = {}
    section = None
    warnings = []
    row = date_row + 1
    empty_run = 0
    while row <= grid.max_row and row <= date_row + 20:
        if _looks_like_doctor_header(grid, row) and not _name_matches(_header_label(grid, row), doctor_key):
            break
        label_a = grid.raw(row, 1)
        label_b = grid.raw(row, 2)
        if _is_blank(label_a) and _is_blank(label_b):
            empty_run += 1
            if empty_run >= 3:
                break
            row += 1
            continue
        empty_run = 0
        section, field = _owners_field(label_a, label_b, section)
        if field:
            if field in field_rows:
                warnings.append(
                    f"Sheet '{sheet_name}' has two '{field.replace('_', ' ')}' rows for {doctor_key}. "
                    f"Using row {field_rows[field]}."
                )
            else:
                field_rows[field] = row
        elif _normalize(label_b) or _normalize(label_a):
            label = str(label_b or label_a).strip()
            if "health" in _normalize(label) or _normalize(label) == "wcb":
                warnings.append(
                    f"Row {row} on '{sheet_name}' ({label}) is not under a Mid month or Month end label, "
                    "so it was skipped."
                )
        row += 1
    next_row = row

    if not field_rows:
        raise InvoiceError(
            f"Found dates for {doctor_key} on '{sheet_name}' but no billing rows under them. "
            "Expected labels such as MB Health, Flat overhead, and OH minus private."
        )
    for key, label in (
        ("mid_month_mb", "Mid-month MB Health"),
        ("mid_month_wcb", "Mid-month WCB"),
        ("month_end_mb", "Month-end MB Health"),
        ("month_end_wcb", "Month-end WCB"),
        ("private", "Private billings"),
        ("total_earnings", "Total earnings"),
        ("flat_overhead", "Flat overhead"),
        ("owners_net", "OH minus private"),
    ):
        if key not in field_rows:
            warnings.append(f"No '{label}' row was found for {doctor_key} on '{sheet_name}'. Using $0.00.")

    entries = []
    blanks = []
    for col, when in columns:
        raw = {"format": "owners", "date": when, "warnings": list(warnings)}
        if slash_date_is_ambiguous(grid.raw(date_row, col)):
            raw["warnings"].append(
                f"The date in {get_column_letter(col)}{date_row} was read as {format_long_date(when)} "
                "(month/day/year). Use a real Excel date or YYYY-MM-DD if that is not what you meant."
            )
        any_amount = False
        any_formula = False
        for key, field_row in field_rows.items():
            amount = grid.money(field_row, col, raw["warnings"], key.replace("_", " "))
            raw[key] = amount
            if amount is not None:
                any_amount = True
            if grid.formula(field_row, col):
                any_formula = True
        if not any_amount and not any_formula:
            blanks.append(when)
            continue
        entries.append(raw)
    return entries, blanks, next_row


def _owners_field(label_a, label_b, section):
    text_a = _normalize(label_a)
    text_b = _normalize(label_b)
    if "mid" in text_a and "month" in text_a:
        section = "mid"
    elif "month" in text_a and "end" in text_a:
        section = "end"
    label = text_b or text_a
    return section, _owners_metric(label, section)


def _owners_metric(label: str, section):
    if not label:
        return None
    if "flat" in label or label in {"overhead", "flat oh"}:
        return "flat_overhead"
    if "minus" in label or "amount due" in label or "amount owing" in label:
        return "owners_net"
    if "total" in label:
        return "total_earnings"
    if "private" in label:
        return "private"
    if "wcb" in label or "workers" in label:
        if section == "mid":
            return "mid_month_wcb"
        if section == "end":
            return "month_end_wcb"
        return None
    if "health" in label or label == "mb":
        if section == "mid":
            return "mid_month_mb"
        if section == "end":
            return "month_end_mb"
        return None
    return None


def _is_blank(value) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())
