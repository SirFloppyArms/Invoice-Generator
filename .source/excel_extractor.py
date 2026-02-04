#!/usr/bin/env python3
"""
Excel data extractor for doctor billing information by date.
"""
from datetime import datetime, date
from typing import Dict, Any, Optional, List
from openpyxl import load_workbook


class DoctorBillingExtractor:
    """Extract billing data for a doctor on a specific date."""

    def __init__(self, excel_path: str):
        self.excel_path = excel_path
        self.workbook = load_workbook(excel_path, data_only=True)
        # List of doctors that use the new "Owners OH" format
        self.new_format_doctors = ['GLAZNER', 'LAW', 'HEINRICHS', 'BUCHEL', 'MCCANNELL', 'OLIVIER', 'LAFOURNAISE']
        # List of doctors that use the Salter/Collister overhead format
        self.sc_format_doctors = ['COLLISTER', 'SALTER']

    def find_entry_by_date(self, sheet_name: str, target_date: date) -> Dict[str, Any]:
        """
        Find a billing row for a given doctor sheet and target date.

        Args:
            sheet_name: Name of the sheet (e.g., "SAWA")
            target_date: date to match (YYYY-MM-DD)

        Returns:
            Dictionary with row data and metadata.
        """
        ws = self.workbook[sheet_name]

        fiscal_year_rows = self._find_fiscal_year_rows(ws)
        if not fiscal_year_rows:
            raise ValueError(f"No fiscal year tables found in sheet '{sheet_name}'")

        available_dates: List[date] = []

        for header_row, header_text in fiscal_year_rows:
            column_header_row = self._find_column_header_row(ws, header_row)
            if not column_header_row:
                continue

            columns = self._get_columns(ws, column_header_row)
            date_col = columns.get('Date', 2)

            overhead_label = '20%'
            if 'x 25%' in columns:
                overhead_label = '25%'
            elif 'x 20%' in columns:
                overhead_label = '20%'

            credit_label = '80%'
            if 'x 75%' in columns:
                credit_label = '75%'
            elif 'x 80%' in columns:
                credit_label = '80%'

            doctor_name = self._get_doctor_name(header_text)

            for row_idx in range(column_header_row + 1, ws.max_row + 1):
                first_cell = ws.cell(row_idx, 1).value
                if first_cell and 'Fiscal Year' in str(first_cell):
                    break

                cell_value = ws.cell(row_idx, date_col).value
                if not cell_value:
                    continue

                row_date = self._parse_date(cell_value)
                if not row_date:
                    continue

                available_dates.append(row_date)

                if row_date != target_date:
                    continue

                row_data = {
                    'date': row_date,
                    'mb_health': self._get_float(ws, row_idx, columns.get('MB HEALTH', 3)),
                    'wcb': self._get_float(ws, row_idx, columns.get('WCB', 4)),
                    'total': self._get_float(ws, row_idx, columns.get('TOTAL', 5)),
                    'overhead_pct': self._get_float(ws, row_idx, columns.get('x 20%', columns.get('x 25%', 6))),
                    'private': self._get_float(ws, row_idx, columns.get('Private', 7)),
                    'private_credit': self._get_float(ws, row_idx, columns.get('x 80%', columns.get('x 75%', 8))),
                    'amount_due': self._get_float(ws, row_idx, columns.get('Amount due', 9)),
                }

                return {
                    'doctor_name': doctor_name,
                    'fiscal_year': header_text,
                    'entry': row_data,
                    'overhead_label': overhead_label,
                    'credit_label': credit_label,
                }

        if available_dates:
            formatted = ', '.join(sorted({d.strftime('%Y-%m-%d') for d in available_dates}))
            raise ValueError(
                f"No entry found for {target_date.strftime('%Y-%m-%d')} in sheet '{sheet_name}'. "
                f"Available dates: {formatted}"
            )

        raise ValueError(f"No dated entries found in sheet '{sheet_name}'")

    def find_entry_by_date_new_format(self, doctor_name: str, target_date: date) -> Dict[str, Any]:
        """
        Find a billing row for doctors in the new 'Owners OH year ended Oct 31, 26' format.
        
        Args:
            doctor_name: Name of the doctor (e.g., "HEINRICHS", "LAW")
            target_date: date to match (YYYY-MM-DD)
            
        Returns:
            Dictionary with row data for the new format.
        """
        # Always use the 'Owners OH year ended Oct 31, 26' sheet for new format doctors
        sheet_name = 'Owners OH year ended Oct 31, 26'
        ws = self.workbook[sheet_name]
        
        # Find the doctor's section by looking for their name in column A
        doctor_row = None
        for row_idx in range(1, ws.max_row + 1):
            cell_value = ws.cell(row_idx, 1).value
            if cell_value and isinstance(cell_value, str) and doctor_name.upper() in cell_value.upper():
                doctor_row = row_idx
                break
        
        if not doctor_row:
            raise ValueError(f"Could not find section for '{doctor_name}' in sheet '{sheet_name}'")
        
        # Find the date row (should be next row after doctor name, or skip blank rows)
        date_row = None
        for row_idx in range(doctor_row + 1, min(doctor_row + 5, ws.max_row + 1)):
            # Check row 4 for dates (dates are in columns C onwards)
            cell_value = ws.cell(row_idx, 3).value  # Column C
            if isinstance(cell_value, datetime):
                date_row = row_idx
                break
        
        if not date_row:
            raise ValueError(f"Could not find date row for '{doctor_name}' in sheet '{sheet_name}'")
        
        # Find which column has the target date
        target_col = None
        available_dates = []
        for col_idx in range(3, 16):  # Check columns C through O (dates are typically in C to N)
            cell_value = ws.cell(date_row, col_idx).value
            if isinstance(cell_value, datetime):
                cell_date = cell_value.date()
                available_dates.append(cell_date)
                if cell_date == target_date:
                    target_col = col_idx
                    break
        
        if not target_col:
            formatted = ', '.join(sorted({d.strftime('%Y-%m-%d') for d in available_dates}))
            raise ValueError(
                f"No entry found for {target_date.strftime('%Y-%m-%d')} for '{doctor_name}'. "
                f"Available dates: {formatted}"
            )
        
        # Extract data from the structured rows below the date row
        # Row structure (relative to date_row):
        # date_row + 1: Mid month | MB Health
        # date_row + 2: (blank)   | WCB
        # date_row + 3: Month end | MB Health
        # date_row + 4: (blank)   | WCB
        # date_row + 5: (blank)   | Private billings
        # date_row + 6: (blank)   | Total earnings
        # date_row + 7: (blank)   | Flat overhead (OH)
        # date_row + 8: (blank)   | OH minus private
        
        mid_month_mb = self._get_float(ws, date_row + 1, target_col)
        mid_month_wcb = self._get_float(ws, date_row + 2, target_col)
        month_end_mb = self._get_float(ws, date_row + 3, target_col)
        month_end_wcb = self._get_float(ws, date_row + 4, target_col)
        private = self._get_float(ws, date_row + 5, target_col)
        total_earnings = self._get_float(ws, date_row + 6, target_col)
        flat_overhead = self._get_float(ws, date_row + 7, target_col)
        oh_minus_private = self._get_float(ws, date_row + 8, target_col)
        
        row_data = {
            'date': target_date,
            'mid_month_mb': mid_month_mb,
            'mid_month_wcb': mid_month_wcb,
            'month_end_mb': month_end_mb,
            'month_end_wcb': month_end_wcb,
            'private': private,
            'total_earnings': total_earnings,
            'flat_overhead': flat_overhead,
            'oh_minus_private': oh_minus_private,
            'total_overhead': oh_minus_private,  # Total overhead is same as OH minus private in this format
        }
        
        return {
            'doctor_name': doctor_name,
            'fiscal_year': 'Year ended October 31, 2026',
            'entry': row_data,
            'overhead_label': 'Flat OH',
            'credit_label': 'Private Collected',
        }

    def find_entry_by_date_salter_collister(self, sheet_name: str, target_date: date) -> Dict[str, Any]:
        """
        Extract data for Salter/Collister using overhead formulas.

        Args:
            sheet_name: Sheet name ("COLLISTER" or "SALTER")
            target_date: date to match (YYYY-MM-DD)

        Returns:
            Dictionary with computed overhead values.
        """
        ws = self.workbook[sheet_name]

        header_rows: List[int] = []
        for row_idx in range(1, ws.max_row + 1):
            first_cell = ws.cell(row_idx, 1).value
            second_cell = ws.cell(row_idx, 2).value
            third_cell = ws.cell(row_idx, 3).value
            if str(first_cell).strip().lower() == 'date' and str(second_cell).strip().upper() == 'MB HEALTH' and str(third_cell).strip().upper() == 'ICS':
                header_rows.append(row_idx)

        if not header_rows:
            raise ValueError(f"Could not find header row for '{sheet_name}'")

        available_dates: List[date] = []

        for header_row in header_rows:
            columns = self._get_columns(ws, header_row)
            for row_idx in range(header_row + 1, ws.max_row + 1):
                first_cell = ws.cell(row_idx, 1).value
                second_cell = ws.cell(row_idx, 2).value
                third_cell = ws.cell(row_idx, 3).value

                if str(first_cell).strip().lower() == 'date' and str(second_cell).strip().upper() == 'MB HEALTH' and str(third_cell).strip().upper() == 'ICS':
                    break
                if first_cell and isinstance(first_cell, str) and ('Total' in first_cell or 'Dr.' in first_cell):
                    break

                cell_value = ws.cell(row_idx, columns.get('Date', 1)).value
                if not cell_value:
                    continue

                row_date = self._parse_date(cell_value)
                if not row_date:
                    continue

                available_dates.append(row_date)
                if row_date != target_date:
                    continue

                mb_health = self._get_float(ws, row_idx, columns.get('MB HEALTH', 2))
                ics = self._get_float(ws, row_idx, columns.get('ICS', 3))
                wcb = self._get_float(ws, row_idx, columns.get('WCB', 4))
                private = self._get_float(ws, row_idx, columns.get('Private', 7))
                age_col = columns.get('Age')
                disease_col = columns.get('Disease clusters')
                age = self._get_float(ws, row_idx, age_col) if age_col else 0.0
                disease = self._get_float(ws, row_idx, disease_col) if disease_col else 0.0

                abpp_dc = age + disease
                mb_health_minus = mb_health - ics - abpp_dc
                overhead_25 = (mb_health_minus + wcb) * 0.25
                overhead_15 = abpp_dc * 0.15
                private_credit = private * 0.75
                amount_due = overhead_25 + overhead_15 - private_credit

                row_data = {
                    'date': row_date,
                    'mb_health': mb_health,
                    'ics': ics,
                    'abpp_dc': abpp_dc,
                    'mb_health_minus': mb_health_minus,
                    'wcb': wcb,
                    'overhead_25': overhead_25,
                    'overhead_15': overhead_15,
                    'private': private,
                    'private_credit': private_credit,
                    'amount_due': amount_due,
                }

                return {
                    'doctor_name': sheet_name.title(),
                    'fiscal_year': 'Fiscal Year Nov 1, 2025 to Oct 31, 2026',
                    'entry': row_data,
                    'overhead_label': '25%',
                    'credit_label': '75%',
                }

        if available_dates:
            formatted = ', '.join(sorted({d.strftime('%Y-%m-%d') for d in available_dates}))
            raise ValueError(
                f"No entry found for {target_date.strftime('%Y-%m-%d')} in sheet '{sheet_name}'. "
                f"Available dates: {formatted}"
            )

        raise ValueError(f"No dated entries found in sheet '{sheet_name}'")

    def _find_fiscal_year_rows(self, ws) -> List[tuple]:
        rows = []
        for row_idx in range(1, ws.max_row + 1):
            for col_idx in range(1, min(ws.max_column + 1, 10)):
                value = ws.cell(row_idx, col_idx).value
                if value and 'Fiscal Year' in str(value):
                    rows.append((row_idx, str(value)))
                    break
        return rows

    def _find_column_header_row(self, ws, header_row: int) -> Optional[int]:
        for row_idx in range(header_row, min(header_row + 10, ws.max_row + 1)):
            for col_idx in (1, 2):
                value = ws.cell(row_idx, col_idx).value
                if value and 'Date' in str(value):
                    return row_idx
        return None

    def _get_columns(self, ws, column_header_row: int) -> Dict[str, int]:
        columns: Dict[str, int] = {}
        for col_idx in range(1, min(ws.max_column + 1, 20)):
            header = ws.cell(column_header_row, col_idx).value
            if header:
                columns[str(header).strip()] = col_idx
        return columns

    def _get_doctor_name(self, header_text: str) -> str:
        return header_text.split(' - ')[0].replace('Dr. ', '').strip()

    def _parse_date(self, value) -> Optional[date]:
        if isinstance(value, datetime):
            return value.date()
        if isinstance(value, date):
            return value
        if isinstance(value, str):
            for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d'):
                try:
                    return datetime.strptime(value, fmt).date()
                except ValueError:
                    continue
        return None

    def _get_float(self, ws, row: int, col: int) -> float:
        value = ws.cell(row, col).value
        if value in (None, ''):
            return 0.0
        try:
            return float(value)
        except (ValueError, TypeError):
            return 0.0

    def get_all_dates_for_doctor(self, doctor_key: str) -> List[date]:
        """
        Get all available dates for a doctor across all formats.
        
        Args:
            doctor_key: Doctor sheet name (e.g., "SAWA", "LAW", "COLLISTER")
            
        Returns:
            Sorted list of all available dates for this doctor
        """
        available_dates = []
        
        if doctor_key.upper() in self.sc_format_doctors:
            # Salter/Collister format
            ws = self.workbook[doctor_key]
            header_rows: List[int] = []
            for row_idx in range(1, ws.max_row + 1):
                first_cell = ws.cell(row_idx, 1).value
                second_cell = ws.cell(row_idx, 2).value
                third_cell = ws.cell(row_idx, 3).value
                if str(first_cell).strip().lower() == 'date' and str(second_cell).strip().upper() == 'MB HEALTH' and str(third_cell).strip().upper() == 'ICS':
                    header_rows.append(row_idx)
            
            for header_row in header_rows:
                columns = self._get_columns(ws, header_row)
                for row_idx in range(header_row + 1, ws.max_row + 1):
                    first_cell = ws.cell(row_idx, 1).value
                    second_cell = ws.cell(row_idx, 2).value
                    third_cell = ws.cell(row_idx, 3).value
                    if str(first_cell).strip().lower() == 'date' and str(second_cell).strip().upper() == 'MB HEALTH' and str(third_cell).strip().upper() == 'ICS':
                        break
                    if first_cell and isinstance(first_cell, str) and ('Total' in first_cell or 'Dr.' in first_cell):
                        break
                    cell_value = ws.cell(row_idx, columns.get('Date', 1)).value
                    if not cell_value:
                        continue
                    row_date = self._parse_date(cell_value)
                    if row_date:
                        available_dates.append(row_date)
                        
        elif doctor_key.upper() in self.new_format_doctors:
            # New "Owners OH" format
            sheet_name = 'Owners OH year ended Oct 31, 26'
            ws = self.workbook[sheet_name]
            
            doctor_row = None
            for row_idx in range(1, ws.max_row + 1):
                cell_value = ws.cell(row_idx, 1).value
                if cell_value and isinstance(cell_value, str) and doctor_key.upper() in cell_value.upper():
                    doctor_row = row_idx
                    break
            
            if doctor_row:
                date_row = None
                for row_idx in range(doctor_row + 1, min(doctor_row + 5, ws.max_row + 1)):
                    cell_value = ws.cell(row_idx, 3).value
                    if isinstance(cell_value, datetime):
                        date_row = row_idx
                        break
                
                if date_row:
                    for col_idx in range(3, 16):
                        cell_value = ws.cell(date_row, col_idx).value
                        if isinstance(cell_value, datetime):
                            available_dates.append(cell_value.date())
        else:
            # Old format
            ws = self.workbook[doctor_key]
            fiscal_year_rows = self._find_fiscal_year_rows(ws)
            
            for header_row, header_text in fiscal_year_rows:
                column_header_row = self._find_column_header_row(ws, header_row)
                if not column_header_row:
                    continue
                columns = self._get_columns(ws, column_header_row)
                date_col = columns.get('Date', 2)
                
                for row_idx in range(column_header_row + 1, ws.max_row + 1):
                    first_cell = ws.cell(row_idx, 1).value
                    if first_cell and 'Fiscal Year' in str(first_cell):
                        break
                    cell_value = ws.cell(row_idx, date_col).value
                    if not cell_value:
                        continue
                    row_date = self._parse_date(cell_value)
                    if row_date:
                        available_dates.append(row_date)
        
        return sorted(set(available_dates))

    def get_amount_due(self, entry_data: Dict[str, Any]) -> float:
        """
        Extract the amount due from entry data, regardless of format.
        
        Args:
            entry_data: Entry dictionary returned by find_entry_by_date*
            
        Returns:
            Amount due as float
        """
        entry = entry_data['entry']
        if 'amount_due' in entry:
            return entry['amount_due']
        elif 'total_overhead' in entry:
            return entry['total_overhead']
        return 0.0

    def merge_entries(self, entries: List[Dict[str, Any]]) -> Dict[str, Any]:
        """
        Merge multiple entries into one, summing all numeric fields.
        
        Args:
            entries: List of entry dictionaries to merge
            
        Returns:
            Merged entry dictionary
        """
        if not entries:
            raise ValueError("Cannot merge empty list of entries")
        
        if len(entries) == 1:
            return entries[0]
        
        # Use first entry as base
        merged = {
            'doctor_name': entries[0]['doctor_name'],
            'fiscal_year': entries[0]['fiscal_year'],
            'overhead_label': entries[0]['overhead_label'],
            'credit_label': entries[0]['credit_label'],
            'entry': {}
        }
        
        # Build a union of all keys across entries
        all_keys = set()
        for entry in entries:
            all_keys.update(entry['entry'].keys())

        merged_entry = {}
        for key in all_keys:
            if key == 'date':
                # For date, we'll handle this separately
                continue

            # Determine if the key is numeric in any entry
            is_numeric = any(isinstance(e['entry'].get(key, None), (int, float)) for e in entries)
            if is_numeric:
                merged_entry[key] = sum(e['entry'].get(key, 0.0) for e in entries)
            else:
                # Keep first non-numeric value encountered
                for e in entries:
                    if key in e['entry']:
                        merged_entry[key] = e['entry'][key]
                        break
        
        # Set the date as the last date in the sequence
        merged_entry['date'] = entries[-1]['entry']['date']
        merged['entry'] = merged_entry
        
        return merged

    def close(self) -> None:
        self.workbook.close()
