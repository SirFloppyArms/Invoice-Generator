#!/usr/bin/env python3
"""
PDF generator from text template data.
Uses pure Python (ReportLab) to create professional PDFs - no external software needed.
"""
import os
from reportlab.lib.pagesizes import letter
from reportlab.lib.units import inch
from reportlab.pdfgen import canvas
from reportlab.lib import colors
from PIL import Image


class ExcelToPDFConverter:
    """Generate professional PDFs from template data."""
    
    def __init__(self):
        pass
    
    def convert_template_to_pdf(self, template_data: dict, output_pdf_path: str, excel_path: str = None) -> str:
        """
        Generate PDF from template data.
        
        Args:
            template_data: Dictionary with invoice data
            output_pdf_path: Path where the PDF should be saved
            excel_path: Not used (kept for compatibility)
            
        Returns:
            Path to the generated PDF
        """
        # Ensure output directory exists
        output_dir = os.path.dirname(output_pdf_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir, exist_ok=True)
        
        # Create PDF
        c = canvas.Canvas(output_pdf_path, pagesize=letter)
        page_width, page_height = letter
        
        # Draw the invoice
        self._draw_invoice(c, template_data, page_width, page_height)
        
        # Save and return
        c.save()
        return output_pdf_path
    
    def _draw_invoice(self, c, data, page_width, page_height):
        """Draw the complete invoice on the PDF canvas."""
        
        # Margins
        margin_left = 0.75 * inch
        margin_right = page_width - 0.75 * inch
        current_y = page_height - 0.75 * inch
        
        # Try to find and draw header image (centered)
        header_path = self._find_header_image()
        if header_path:
            try:
                img = Image.open(header_path)
                img_width = 6.5 * inch
                img_height = (img_width / img.width) * img.height
                # Center the image horizontally
                img_x = (page_width - img_width) / 2
                c.drawImage(header_path, img_x, current_y - img_height, 
                           width=img_width, height=img_height, preserveAspectRatio=True)
                current_y -= (img_height + 0.4 * inch)
            except:
                current_y -= 0.2 * inch
        
        # Title
        c.setFont("Helvetica-Bold", 18)
        c.drawString(margin_left, current_y, "Manitoba Health Billings & Overhead Fees")
        current_y -= 0.5 * inch
        
        # Doctor name and date
        c.setFont("Helvetica-Bold", 12)
        c.drawString(margin_left, current_y, data['doctor_name'])
        current_y -= 0.25 * inch
        
        c.setFont("Helvetica", 10)
        c.drawString(margin_left, current_y, f"{data['date']}")
        current_y -= 0.5 * inch
        
        line_height = 0.25 * inch
        total_item = None

        if data.get('sections'):
            for section in data['sections']:
                c.setFont("Helvetica-Bold", 11)
                c.drawString(margin_left, current_y, section['title'])
                current_y -= 0.3 * inch

                c.setFont("Helvetica", 10)
                for item in section.get('items', []):
                    if item.get('is_heading'):
                        c.setFont("Helvetica-Bold", 10)
                        c.drawString(margin_left + 0.2 * inch, current_y, item['label'])
                        current_y -= line_height
                        c.setFont("Helvetica", 10)
                        continue

                    label = item['label']
                    value = item['value']
                    c.drawString(margin_left + 0.4 * inch, current_y, label)
                    c.drawRightString(margin_right, current_y, value)
                    current_y -= line_height

                current_y -= 0.1 * inch

            total_item = data.get('total_item')
        else:
            # Billing details section
            c.setFont("Helvetica-Bold", 11)
            c.drawString(margin_left, current_y, "Billing Details:")
            current_y -= 0.3 * inch

            c.setFont("Helvetica", 10)

            # Line items from template
            for item in data.get('line_items', []):
                # Save the total for later (to display in box)
                if item.get('is_total'):
                    total_item = item
                    continue

                # Regular line item
                label = item['label']
                value = item['value']

                # Add blank line if label is empty
                if not label:
                    current_y -= line_height
                    continue

                c.drawString(margin_left + 0.2 * inch, current_y, label)
                c.drawRightString(margin_right, current_y, value)
                current_y -= line_height
        
        # Total amount due (boxed)
        if total_item:
            current_y -= 0.3 * inch
            box_height = 0.5 * inch
            box_width = 2.5 * inch
            box_x = margin_right - box_width
            box_y = current_y - box_height
            
            # Draw box
            c.setLineWidth(2)
            c.setStrokeColor(colors.black)
            c.rect(box_x, box_y, box_width, box_height, stroke=1, fill=0)
            
            # Draw total
            c.setFont("Helvetica-Bold", 14)
            text_y = box_y + (box_height - 14) / 2
            c.drawString(box_x + 0.1 * inch, text_y, f"{total_item['label']}:")
            c.drawRightString(box_x + box_width - 0.1 * inch, text_y, total_item['value'])
        
        # Draw footer with contact information
        footer_top_y = 0.7 * inch
        c.setFont("Helvetica", 9)
        
        # Address line (centered)
        address_text = "Unit 7-1099 Kingsbury Ave., Winnipeg, Manitoba, R2P 2P9"
        c.drawCentredString(page_width / 2, footer_top_y, address_text)
        
        # Phone and Fax line (centered)
        contact_text = "Phone: 204-615-8550          Fax: 204-615-8089"
        c.drawCentredString(page_width / 2, footer_top_y - 0.2 * inch, contact_text)
    
    def _find_header_image(self):
        """Find header.png in templates folder."""
        try:
            # Try to find templates folder
            script_dir = os.path.dirname(os.path.abspath(__file__))
            parent_dir = os.path.dirname(script_dir)
            header_path = os.path.join(parent_dir, 'templates', 'header.png')
            if os.path.exists(header_path):
                return header_path
        except:
            pass
        return None
