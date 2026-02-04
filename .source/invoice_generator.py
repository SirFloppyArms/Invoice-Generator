#!/usr/bin/env python3
"""
Main executable script for invoice generation.
"""
import os
import sys
from datetime import datetime
from dateutil import parser as date_parser

from excel_extractor import DoctorBillingExtractor
from template_manager import TemplateManager
from excel_to_pdf import ExcelToPDFConverter


# ANSI Color codes
class Colors:
    HEADER = '\033[95m'
    BLUE = '\033[94m'
    CYAN = '\033[96m'
    GREEN = '\033[92m'
    YELLOW = '\033[93m'
    RED = '\033[91m'
    WHITE = '\033[97m'
    RESET = '\033[0m'
    BOLD = '\033[1m'


def print_header():
    """Print a nice header for the application."""
    print("\n")
    print(f"{Colors.BOLD}{Colors.CYAN}╔════════════════════════════════════════╗{Colors.RESET}")
    print(f"{Colors.BOLD}{Colors.CYAN}║   KFMC INVOICE GENERATOR               ║{Colors.RESET}")
    print(f"{Colors.BOLD}{Colors.CYAN}╚════════════════════════════════════════╝{Colors.RESET}")
    print()


def prompt_for_date() -> datetime.date:
    while True:
        user_input = input(f"{Colors.BLUE}Enter invoice date (YYYY-MM-DD): {Colors.RESET}").strip()
        if not user_input:
            return datetime.now().date()
        try:
            return date_parser.parse(user_input).date()
        except (ValueError, TypeError):
            print(f"{Colors.RED}Invalid date format. Please try again (e.g., 2026-01-15).{Colors.RESET}")


def find_master_file(base_dir: str) -> str:
    # First check in base_dir
    target = os.path.join(base_dir, "Kingsbury Family Medical Centre Master Template.xlsx")
    if os.path.exists(target):
        return target

    # fallback to any file that starts with Kingsbury Family Medical Centre in base_dir
    for name in os.listdir(base_dir):
        if name.lower().startswith("kingsbury family medical centre") and name.lower().endswith(".xlsx"):
            return os.path.join(base_dir, name)
    
    # Check parent directory as fallback
    parent_dir = os.path.dirname(base_dir)
    if parent_dir != base_dir:
        target = os.path.join(parent_dir, "Kingsbury Family Medical Centre Master Template.xlsx")
        if os.path.exists(target):
            # Copy it to current directory for use
            import shutil
            dest = os.path.join(base_dir, "Kingsbury Family Medical Centre Master Template.xlsx")
            try:
                shutil.copy2(target, dest)
                return dest
            except:
                pass
        
        # Check for any Kingsbury Family Medical Centre file in parent
        try:
            for name in os.listdir(parent_dir):
                if name.lower().startswith("kingsbury family medical centre") and name.lower().endswith(".xlsx"):
                    dest = os.path.join(base_dir, name)
                    import shutil
                    shutil.copy2(os.path.join(parent_dir, name), dest)
                    return dest
        except:
            pass
    
    return ""


def get_templates(templates_dir: str) -> dict:
    templates = {}
    for name in os.listdir(templates_dir):
        # Look for .txt files now instead of .xlsx
        if not name.lower().endswith(".txt"):
            continue
        if name.startswith("~$") or name.startswith("."):
            continue
        doctor_key = os.path.splitext(name)[0].strip()
        templates[doctor_key.upper()] = os.path.join(templates_dir, name)
    return templates


def get_base_dir() -> str:
    # Just use the current working directory (where the .command is run from)
    return os.getcwd()


def resolve_templates_dir(base_dir: str) -> str:
    external = os.path.join(base_dir, "templates")
    if os.path.isdir(external):
        return external
    if hasattr(sys, '_MEIPASS'):
        bundled = os.path.join(sys._MEIPASS, "templates")
        if os.path.isdir(bundled):
            return bundled
    return external


def main() -> None:
    print_header()
    
    base_dir = get_base_dir()
    templates_dir = resolve_templates_dir(base_dir)

    if not os.path.isdir(templates_dir):
        print(f"{Colors.RED}✗ Templates folder not found: {templates_dir}{Colors.RESET}")
        input(f"{Colors.YELLOW}Press Enter to exit...{Colors.RESET}")
        sys.exit(1)

    master_file = find_master_file(base_dir)
    if not master_file:
        print(f"{Colors.RED}✗ Could not find 'Kingsbury Family Medical Centre Master Template.xlsx' in this folder.{Colors.RESET}")
        input(f"{Colors.YELLOW}Press Enter to exit...{Colors.RESET}")
        sys.exit(1)

    invoice_date = prompt_for_date()
    
    # Create invoices directory with date-based name (e.g., Jan 31 26 OH)
    month_name = invoice_date.strftime('%b')
    day = invoice_date.strftime('%d').lstrip('0')
    year_2digit = invoice_date.strftime('%y')
    invoices_dir = os.path.join(base_dir, f"{month_name} {day} {year_2digit} OH")
    os.makedirs(invoices_dir, exist_ok=True)
    templates = get_templates(templates_dir)

    if not templates:
        print(f"{Colors.RED}✗ No template files found in templates folder.{Colors.RESET}")
        input(f"{Colors.YELLOW}Press Enter to exit...{Colors.RESET}")
        sys.exit(1)

    print(f"\n{Colors.BOLD}{Colors.CYAN}Generating invoices...{Colors.RESET}\n")
    extractor = DoctorBillingExtractor(master_file)
    converter = ExcelToPDFConverter()

    generated = []
    skipped = []
    
    for doctor_key, template_path in templates.items():
        try:
            # Get all available dates for this doctor
            all_dates = extractor.get_all_dates_for_doctor(doctor_key)
            
            # Find the position of our target date
            if invoice_date not in all_dates:
                raise ValueError(f"Date {invoice_date.strftime('%Y-%m-%d')} not found for {doctor_key}")
            
            target_index = all_dates.index(invoice_date)
            
            # Collect entries to accumulate (working backwards from target date)
            entries_to_merge = []
            accumulated_dates = []
            
            for i in range(target_index, -1, -1):
                check_date = all_dates[i]
                
                # Get data for this date
                if doctor_key.upper() in extractor.sc_format_doctors:
                    data = extractor.find_entry_by_date_salter_collister(doctor_key, check_date)
                elif doctor_key.upper() in extractor.new_format_doctors:
                    data = extractor.find_entry_by_date_new_format(doctor_key, check_date)
                else:
                    data = extractor.find_entry_by_date(doctor_key, check_date)

                entry_amount = extractor.get_amount_due(data)

                # If the first (target) entry is already >= $150, invoice just that
                if not entries_to_merge and entry_amount >= 150.0:
                    entries_to_merge.insert(0, data)
                    accumulated_dates.insert(0, check_date)
                    current_total = entry_amount
                    break

                # If we hit a >= $150 entry while accumulating smaller ones, stop
                if entry_amount >= 150.0:
                    break
                
                entries_to_merge.insert(0, data)
                accumulated_dates.insert(0, check_date)
                
                # Calculate current accumulated total
                if len(entries_to_merge) == 1:
                    current_total = extractor.get_amount_due(data)
                else:
                    merged = extractor.merge_entries(entries_to_merge)
                    current_total = extractor.get_amount_due(merged)
                
                # If we've reached $150 or more, stop accumulating
                if current_total >= 150.0:
                    break
            
            # Check if we should generate an invoice
            final_merged = extractor.merge_entries(entries_to_merge)
            final_amount = extractor.get_amount_due(final_merged)
            
            if final_amount < 150.0:
                skipped.append((doctor_key, invoice_date, final_amount))
                print(f"  {Colors.YELLOW}⊘{Colors.RESET} {Colors.WHITE}{doctor_key}{Colors.RESET}: Amount ${final_amount:.2f} below $150 threshold - skipped")
                continue
            
            # Merge entries and prepare data
            values = final_merged['entry']
            values['overhead_label'] = final_merged['overhead_label']
            values['credit_label'] = final_merged['credit_label']

            template_manager = TemplateManager(template_path)
            doctor_display_name = template_manager.find_display_name(final_merged['doctor_name'])
            doctor_abb = template_manager.get_abbreviation()

            # Get filled template data with date range if applicable
            start_date = accumulated_dates[0] if len(accumulated_dates) > 1 else None
            filled_data = template_manager.fill_template(None, invoice_date, doctor_display_name, values, start_date)

            # Generate PDF with format: YR Jan 31 26.pdf
            month_name = invoice_date.strftime('%b')
            day = invoice_date.strftime('%d').lstrip('0')  # Remove leading zero
            year_2digit = invoice_date.strftime('%y')
            pdf_filename = f"{doctor_abb} {month_name} {day} {year_2digit}.pdf"
            pdf_path = os.path.join(invoices_dir, pdf_filename)
            converter.convert_template_to_pdf(filled_data, pdf_path)
            
            generated.append(pdf_path)

            date_info = f"{accumulated_dates[0].strftime('%b %d')} - {invoice_date.strftime('%b %d')}" if len(accumulated_dates) > 1 else invoice_date.strftime('%b %d')
            print(f"  {Colors.GREEN}✓{Colors.RESET} {Colors.WHITE}{doctor_display_name}{Colors.RESET}: {Colors.BOLD}{os.path.basename(pdf_path)}{Colors.RESET} (${final_amount:.2f}, {date_info})")
        except Exception as exc:
            print(f"  {Colors.RED}✗{Colors.RESET} {Colors.WHITE}{doctor_key}{Colors.RESET}: {Colors.RED}{exc}{Colors.RESET}")

    extractor.close()

    print(f"\n{Colors.CYAN}{'─' * 40}{Colors.RESET}")
    
    if skipped:
        print(f"{Colors.YELLOW}⊘ {len(skipped)} invoice(s) skipped (below $150 threshold){Colors.RESET}")
    
    # Ask whether to delete master file after processing
    while True:
        delete_choice = input(f"{Colors.YELLOW}Delete master template file? (y/n): {Colors.RESET}").strip().lower()
        if delete_choice in ("y", "n"):
            break
        print(f"{Colors.RED}Please enter 'y' or 'n'.{Colors.RESET}")

    if delete_choice == "y":
        try:
            os.remove(master_file)
            print(f"{Colors.GREEN}✓ Master file cleaned up{Colors.RESET}")
        except OSError:
            print(f"{Colors.YELLOW}⚠ Could not delete master file. Please remove it manually.{Colors.RESET}")

    print(f"\n{Colors.BOLD}{Colors.GREEN}✓ Success! {len(generated)} PDF(s) created.{Colors.RESET}")
    print(f"{Colors.CYAN}Saved in: {invoices_dir}{Colors.RESET}")
    print(f"\n{Colors.CYAN}{'─' * 40}{Colors.RESET}\n")
    input(f"{Colors.YELLOW}Press Enter to exit...{Colors.RESET}")


if __name__ == "__main__":
    main()
