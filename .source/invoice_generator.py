#!/usr/bin/env python3
"""Generate one overhead invoice PDF per doctor from the clinic workbook."""
from __future__ import annotations

import argparse
import os
import sys
import tempfile
import traceback
from datetime import datetime
from pathlib import Path

from billing import (
    InvoiceError,
    PeriodAmount,
    adjustment_warning,
    format_currency,
    format_long_date,
    get_amount_due,
    group_containing,
    group_periods,
    invoice_filename,
    merge_entries,
    output_folder_name,
    reconcile,
    user_date,
    finalize_entry,
)
from excel_extractor import DoctorBillingExtractor
from excel_to_pdf import ExcelToPDFConverter
from template_manager import ClinicInfo, TemplateManager, load_clinic


CANONICAL_WORKBOOK = "Kingsbury Family Medical Centre Master Template.xlsx"


class Colors:
    """ANSI colours, turned off when stdout is not a terminal."""

    def __init__(self):
        enabled = sys.stdout.isatty()
        self.CYAN = "\033[96m" if enabled else ""
        self.GREEN = "\033[92m" if enabled else ""
        self.YELLOW = "\033[93m" if enabled else ""
        self.RED = "\033[91m" if enabled else ""
        self.BLUE = "\033[94m" if enabled else ""
        self.RESET = "\033[0m" if enabled else ""
        self.BOLD = "\033[1m" if enabled else ""


def print_header(colors: Colors) -> None:
    print()
    print(f"{colors.BOLD}{colors.CYAN}KFMC INVOICE GENERATOR{colors.RESET}")
    print()


def find_master(base_dir: Path, explicit: str | None) -> Path:
    if explicit:
        path = Path(explicit).expanduser()
        if not path.is_file():
            raise InvoiceError(f"Workbook not found:\n  {path}")
        if path.name.startswith("~$"):
            raise InvoiceError(f"'{path.name}' is an Excel lock file. Choose the workbook itself.")
        if path.suffix.lower() != ".xlsx":
            raise InvoiceError(f"'{path.name}' is not an .xlsx workbook.")
        return path

    canonical = base_dir / CANONICAL_WORKBOOK
    if canonical.is_file():
        return canonical
    matches = sorted(
        path for path in base_dir.iterdir()
        if path.is_file()
        and path.suffix.lower() == ".xlsx"
        and not path.name.startswith("~$")
        and path.name.casefold().startswith("kingsbury family medical centre")
    )
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        listed = "\n".join(f"  {path.name}" for path in matches)
        raise InvoiceError(
            "More than one workbook in this folder starts with "
            "'Kingsbury Family Medical Centre'. Leave one of them here, or pass --master.\n"
            + listed
        )
    raise InvoiceError(
        f"Could not find '{CANONICAL_WORKBOOK}' in\n  {base_dir}\n"
        "Put the workbook in the same folder as Invoice Generator.command and run it again."
    )


def load_templates(folder: Path) -> dict:
    if not folder.is_dir():
        raise InvoiceError(f"Templates folder not found:\n  {folder}")
    found = {}
    abbreviations = {}
    for path in sorted(folder.glob("*.txt")):
        if path.name.startswith(".") or path.name.startswith("~$"):
            continue
        if path.stem.casefold() in {"clinic", "readme", "read me"}:
            continue
        manager = TemplateManager(str(path))
        key = path.stem.strip().upper()
        if key in found:
            raise InvoiceError(f"Two templates are named for {key}: {found[key].path.name} and {path.name}.")
        abbreviation = manager.get_abbreviation().upper()
        if abbreviation in abbreviations:
            raise InvoiceError(
                f"{path.name} uses abbreviation {manager.get_abbreviation()}, "
                f"which is already used by {abbreviations[abbreviation]}."
            )
        abbreviations[abbreviation] = path.name
        found[key] = manager
    if not found:
        raise InvoiceError(f"No doctor templates (*.txt) were found in\n  {folder}")
    return found


def prompt_date(colors: Colors):
    while True:
        try:
            typed = input(f"{colors.BLUE}Enter billing date (YYYY-MM-DD): {colors.RESET}")
        except EOFError as exc:
            raise InvoiceError("No billing date was entered.") from exc
        typed = typed.strip()
        if not typed:
            print(f"{colors.YELLOW}Enter a date like 2026-01-31.{colors.RESET}")
            continue
        try:
            return user_date(typed)
        except InvoiceError as exc:
            print(f"{colors.RED}{exc}{colors.RESET}")


def resolve_date(args, colors: Colors):
    if args.date:
        return user_date(args.date)
    if args.no_prompt or not sys.stdin.isatty():
        raise InvoiceError("Pass the billing date as --date YYYY-MM-DD. Example: --date 2026-01-31")
    return prompt_date(colors)


def _log_failure(log_path: Path, doctor_key: str, exc: BaseException) -> None:
    try:
        log_path.parent.mkdir(parents=True, exist_ok=True)
        with log_path.open("a", encoding="utf-8") as handle:
            handle.write(f"\n--- {datetime.now().isoformat(timespec='seconds')} {doctor_key} ---\n")
            traceback.print_exception(type(exc), exc, exc.__traceback__, file=handle)
    except OSError:
        pass


def _write_pdf(converter: ExcelToPDFConverter, filled: dict, destination: Path) -> bool:
    """Write via a temporary file so a crash cannot leave a half-written invoice.

    Returns True when an existing invoice was replaced.
    """
    destination.parent.mkdir(parents=True, exist_ok=True)
    replaced = destination.exists()
    handle = tempfile.NamedTemporaryFile(
        prefix=".invoice-",
        suffix=".pdf",
        dir=destination.parent,
        delete=False,
    )
    temporary = Path(handle.name)
    handle.close()
    try:
        converter.convert_template_to_pdf(filled, str(temporary))
        os.replace(temporary, destination)
    except Exception:
        temporary.unlink(missing_ok=True)
        raise
    return replaced


def _prepare_invoice(extractor, template: TemplateManager, doctor_key: str, invoice_date, clinic: ClinicInfo):
    raw_entries = extractor.raw_entries(doctor_key)
    if not raw_entries:
        raise InvoiceError(extractor.explain_missing_date(doctor_key, invoice_date))
    finalized = [finalize_entry(raw, template.fields) for raw in raw_entries]
    groups = group_periods(
        [PeriodAmount(entry["date"], get_amount_due(entry)) for entry in finalized],
        clinic.minimum_invoice,
    )
    group = group_containing(groups, invoice_date)
    if group is None:
        raise InvoiceError(extractor.explain_missing_date(doctor_key, invoice_date))
    if not group.closed:
        waiting = "; ".join(
            f"{format_long_date(period.when)} ({format_currency(period.amount_due)})"
            for period in group.periods
        )
        return (
            "skip",
            f"balance {format_currency(group.total)} is under the "
            f"{format_currency(clinic.minimum_invoice)} minimum. "
            f"It will be added to a later invoice. Waiting: {waiting}.",
        )
    if group.close_date != invoice_date:
        return (
            "skip",
            f"{format_long_date(invoice_date)} is already part of the invoice dated "
            f"{format_long_date(group.close_date)}. No second invoice was created.",
        )

    selected_dates = {period.when for period in group.periods}
    chosen = sorted(
        (entry for entry in finalized if entry["date"] in selected_dates),
        key=lambda entry: entry["date"],
    )
    merged = merge_entries(chosen)
    reconcile(merged, template.fields)
    if merged.get("adjustment"):
        warning = adjustment_warning(merged)
        if warning not in merged["warnings"]:
            merged["warnings"].append(warning)
    return ("invoice", merged, [entry["date"] for entry in chosen])


def _inside(path: Path, folder: Path) -> bool:
    try:
        path.resolve().relative_to(folder.resolve())
    except ValueError:
        return False
    return True


def delete_master(master: Path, base_dir: Path) -> None:
    resolved = master.resolve()
    if not _inside(resolved, base_dir):
        raise InvoiceError(
            f"Not deleting {resolved}. It is outside the working folder ({base_dir.resolve()})."
        )
    if not resolved.is_file():
        raise InvoiceError(f"Not deleting {resolved}. It is not a file.")
    try:
        resolved.unlink()
    except OSError as exc:
        raise InvoiceError(f"Could not delete {resolved}. {exc}") from exc


def _confirm_delete(master: Path, colors: Colors) -> bool:
    print()
    print(f"{colors.YELLOW}Delete the master workbook?{colors.RESET}")
    print(f"  {master.resolve()}")
    print("Press Enter to keep it. Type y to delete it.")
    try:
        answer = input(f"{colors.YELLOW}> {colors.RESET}")
    except EOFError:
        print("Kept the workbook.")
        return False
    if answer.strip().lower() == "y":
        return True
    print("Kept the workbook.")
    return False


def run(argv=None) -> int:
    colors = Colors()
    parser = argparse.ArgumentParser(description="Generate Kingsbury overhead invoices.")
    parser.add_argument("--date", help="Billing date (YYYY-MM-DD). It must be a date in the workbook.")
    parser.add_argument("--master", help="Path to the .xlsx workbook.")
    parser.add_argument("--templates", help="Folder of doctor templates. Defaults to ./templates.")
    parser.add_argument("--output-dir", help="Where to create the invoice folder. Defaults to the current folder.")
    parser.add_argument(
        "--no-prompt",
        action="store_true",
        help="Do not ask questions. The workbook is kept unless --delete-master is also set.",
    )
    parser.add_argument(
        "--delete-master",
        action="store_true",
        help="Delete the workbook after a run with no errors. Refused if the file is outside the working folder.",
    )
    args = parser.parse_args(argv)

    base_dir = Path.cwd()
    output_dir = Path(args.output_dir).expanduser() if args.output_dir else base_dir
    templates_dir = Path(args.templates).expanduser() if args.templates else base_dir / "templates"

    print_header(colors)
    invoice_date = resolve_date(args, colors)
    master = find_master(base_dir, args.master)
    templates = load_templates(templates_dir)
    clinic = load_clinic(templates_dir)
    header = templates_dir / "header.png"
    header_path = str(header) if header.is_file() else None
    if header_path is None:
        print(f"{colors.YELLOW}No letterhead at {header}. Invoices will use the clinic name as text.{colors.RESET}")

    invoice_dir = output_dir / output_folder_name(invoice_date)
    if invoice_dir.exists() and not invoice_dir.is_dir():
        raise InvoiceError(f"{invoice_dir} exists and is not a folder.")
    log_path = output_dir / "invoice_errors.log"

    print(f"Workbook: {master.resolve()}")
    print(f"Billing date: {format_long_date(invoice_date)}")
    print(f"\n{colors.BOLD}Generating invoices...{colors.RESET}\n")

    extractor = DoctorBillingExtractor(str(master))
    converter = ExcelToPDFConverter()
    generated = []
    skipped = []
    failed = []
    try:
        for note in extractor.unmatched_billing(set(templates)):
            print(f"  {colors.YELLOW}! {note}{colors.RESET}")
        ordered = sorted(templates.items(), key=lambda item: item[1].find_display_name().casefold())
        for doctor_key, template in ordered:
            display = template.find_display_name(doctor_key)
            try:
                outcome = _prepare_invoice(extractor, template, doctor_key, invoice_date, clinic)
                if outcome[0] == "skip":
                    skipped.append(doctor_key)
                    print(f"  {colors.YELLOW}skip{colors.RESET} {display}: {outcome[1]}")
                    continue
                merged = outcome[1]
                period_dates = outcome[2]
                filled = template.fill_template(
                    None,
                    invoice_date,
                    display,
                    merged,
                    period_dates=period_dates,
                    clinic=clinic,
                    header_path=header_path,
                )
                destination = invoice_dir / invoice_filename(template.get_abbreviation(), invoice_date)
                replaced = _write_pdf(converter, filled, destination)
                generated.append(destination)
                period = filled["period_display"]
                print(
                    f"  {colors.GREEN}ok{colors.RESET} {display}: "
                    f"{colors.BOLD}{destination.name}{colors.RESET} "
                    f"({format_currency(merged['amount_due'])}, {period}, {filled['invoice_number']})"
                )
                if replaced:
                    print(f"      replaced the existing file")
                for warning in merged.get("warnings") or []:
                    print(f"      {colors.YELLOW}{warning}{colors.RESET}")
            except InvoiceError as exc:
                failed.append(doctor_key)
                print(f"  {colors.RED}failed{colors.RESET} {display}: {exc}")
                _log_failure(log_path, doctor_key, exc)
            except Exception as exc:
                failed.append(doctor_key)
                print(f"  {colors.RED}failed{colors.RESET} {display}: unexpected error: {exc}")
                print(f"      Details were saved to {log_path}")
                _log_failure(log_path, doctor_key, exc)
    finally:
        extractor.close()

    print()
    print(
        f"{colors.GREEN}{len(generated)} invoice(s) written{colors.RESET}"
        f"  {colors.YELLOW}{len(skipped)} skipped{colors.RESET}"
        f"  {colors.RED}{len(failed)} failed{colors.RESET}"
    )
    if generated:
        print(f"Saved in: {invoice_dir.resolve()}")
    if failed:
        print(f"The workbook was kept because {len(failed)} doctor(s) failed. Fix those and run again.")
        return 2

    if args.delete_master:
        delete_master(master, base_dir)
        print(f"Deleted {master.resolve()}")
    elif args.no_prompt or not sys.stdin.isatty():
        pass
    elif _confirm_delete(master, colors):
        delete_master(master, base_dir)
        print(f"Deleted {master.resolve()}")
    return 0


def main(argv=None) -> int:
    colors = Colors()
    try:
        return run(argv)
    except InvoiceError as exc:
        print(f"{colors.RED}{exc}{colors.RESET}")
        return 1
    except KeyboardInterrupt:
        print("\nCancelled.")
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
