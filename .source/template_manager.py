#!/usr/bin/env python3
"""
Template manager for text-based invoice templates.
Reads template files and prepares data for PDF generation based on defined fields.
"""
import os
import re
from datetime import date
from typing import Dict, Any


class TemplateManager:
    """Manages text-based invoice templates with customizable fields."""
    
    def __init__(self, template_path: str):
        """
        Initialize with path to text template file.
        
        Args:
            template_path: Path to the .txt template file
        """
        self.template_path = template_path
        self.doctor_name = None
        self.doctor_abb = None
        self.fields = {}  # field_key -> display_label
        self._parse_template()
    
    def _parse_template(self):
        """Parse the text template file to extract doctor name, abbreviation, and field definitions."""
        with open(self.template_path, 'r', encoding='utf-8') as f:
            content = f.read()
        
        # Parse [Doctor] section
        doctor_match = re.search(r'\[Doctor\]\s*\n\s*name\s*=\s*(.+)', content)
        if doctor_match:
            self.doctor_name = doctor_match.group(1).strip()
        
        # Parse abbreviation
        abb_match = re.search(r'\[Doctor\](.*?)\[Fields\]', content, re.DOTALL)
        if abb_match:
            abb_line_match = re.search(r'abb\s*=\s*(.+)', abb_match.group(1))
            if abb_line_match:
                self.doctor_abb = abb_line_match.group(1).strip()
        
        # Parse [Fields] section
        fields_section = re.search(r'\[Fields\](.*?)(?:\n\[|$)', content, re.DOTALL)
        if fields_section:
            fields_text = fields_section.group(1)
            for line in fields_text.split('\n'):
                # Skip comments and empty lines
                line = line.split('#')[0].strip()
                if not line or '=' not in line:
                    continue
                
                key, label = line.split('=', 1)
                self.fields[key.strip()] = label.strip()
    
    def find_display_name(self, last_name: str) -> str:
        """Extract display name from template or use last name."""
        return self.doctor_name if self.doctor_name else f"Dr. {last_name.title()}"
    
    def get_abbreviation(self) -> str:
        """Get the doctor abbreviation from template."""
        return self.doctor_abb if self.doctor_abb else "???"
    
    def fill_template(self, output_path: str, invoice_date, doctor_display_name: str, values: dict, start_date=None) -> dict:
        """
        Prepare template data for PDF generation based on template field definitions.
        
        Args:
            output_path: Not used (kept for compatibility)
            invoice_date: Date object for the invoice (end date if range)
            doctor_display_name: Display name for the doctor
            values: Dictionary with billing values from Excel
            start_date: Optional start date for date range
            
        Returns:
            Dictionary with line items for PDF generation
        """
        # Format the date or date range
        if start_date and start_date != invoice_date:
            formatted_date = f"{start_date.strftime('%B %d, %Y')} - {invoice_date.strftime('%B %d, %Y')}"
        else:
            formatted_date = invoice_date.strftime('%B %d, %Y')
        
        template_data = {
            'doctor_name': doctor_display_name,
            'date': formatted_date,
            'line_items': []  # List of dictionaries with label, value, is_total
        }

        def format_currency(amount) -> str:
            if isinstance(amount, (int, float)):
                if amount < 0:
                    return f"-${abs(amount):,.2f}"
                return f"${amount:,.2f}"
            return str(amount)

        # New format (Owners OH) handling with sections
        if 'mid_month_mb' in values or 'month_end_mb' in values:
            private_value = values.get('private', 0.0) or 0.0
            template_data['sections'] = [
                {
                    'title': 'Billing Details:',
                    'items': [
                        {'label': 'Mid Month', 'is_heading': True},
                        {'label': 'MB Health', 'value': format_currency(values.get('mid_month_mb', 0.0))},
                        {'label': 'WCB', 'value': format_currency(values.get('mid_month_wcb', 0.0))},
                        {'label': 'Month End', 'is_heading': True},
                        {'label': 'MB Health', 'value': format_currency(values.get('month_end_mb', 0.0))},
                        {'label': 'WCB', 'value': format_currency(values.get('month_end_wcb', 0.0))},
                        {'label': 'Private Billings', 'value': format_currency(private_value)},
                        {'label': 'Total Earnings', 'value': format_currency(values.get('total_earnings', 0.0))},
                    ],
                },
                {
                    'title': 'Overhead Due:',
                    'items': [
                        {'label': 'Flat Overhead', 'value': format_currency(values.get('flat_overhead', 0.0))},
                        {
                            'label': 'Private Billings Collected by KFMC',
                            'value': format_currency(-abs(private_value)),
                        },
                    ],
                },
            ]

            template_data['total_item'] = {
                'label': 'Amount Due',
                'value': format_currency(values.get('total_overhead', 0.0)),
            }
            return template_data
        
        # Build line items based on template field definitions
        for field_key, display_label in self.fields.items():
            if field_key in values:
                value = values[field_key]
                # Format the value
                formatted_value = format_currency(value)
                
                template_data['line_items'].append({
                    'label': display_label,
                    'value': formatted_value,
                    'is_total': field_key in ('amount_due', 'total_overhead')
                })
        
        return template_data

