"""Draw one invoice PDF from the description produced by the template."""
from __future__ import annotations

import os
import tempfile
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    HRFlowable,
    Image,
    KeepTogether,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from billing import format_currency


NAVY = colors.HexColor("#1B3A4B")
INK = colors.HexColor("#1C1C1C")
MUTED = colors.HexColor("#5C6B73")
RULE = colors.HexColor("#D5DDE2")
SECTION = colors.HexColor("#E6EEF2")
WHITE = colors.white

_FONTS = None


def _fonts() -> dict:
    """Liberation Sans when the machine has it, otherwise the built-in Helvetica."""
    global _FONTS
    if _FONTS is not None:
        return _FONTS
    regular = Path("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf")
    bold = Path("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf")
    italic = Path("/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf")
    if regular.is_file() and bold.is_file() and italic.is_file():
        pdfmetrics.registerFont(TTFont("Inv", str(regular)))
        pdfmetrics.registerFont(TTFont("Inv-Bold", str(bold)))
        pdfmetrics.registerFont(TTFont("Inv-Italic", str(italic)))
        _FONTS = {"regular": "Inv", "bold": "Inv-Bold", "italic": "Inv-Italic"}
    else:
        _FONTS = {
            "regular": "Helvetica",
            "bold": "Helvetica-Bold",
            "italic": "Helvetica-Oblique",
        }
    return _FONTS


def _xml(text: str) -> str:
    return (
        str(text)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def _specified(value: str) -> str:
    text = (value or "").strip()
    return text if text else "Not specified"


class ExcelToPDFConverter:
    """Write the invoice PDF. The name is kept from the original tool."""

    def convert_template_to_pdf(self, template_data: dict, output_pdf_path: str, excel_path: str = None) -> str:
        del excel_path
        output = Path(output_pdf_path)
        output.parent.mkdir(parents=True, exist_ok=True)
        header_file = _flatten_header(template_data.get("header_path"))
        try:
            _build(template_data, output, header_file)
        finally:
            if header_file:
                try:
                    os.remove(header_file)
                except OSError:
                    pass
        return str(output)


def _flatten_header(path):
    """ReportLab paints a transparent PNG on black. Flatten the letterhead onto white."""
    if not path or not Path(path).is_file():
        return None
    try:
        from PIL import Image as PilImage
    except ImportError:
        return str(path)
    image = PilImage.open(path)
    if image.mode == "RGBA":
        # The letterhead file has the same transparency on every pixel.
        # Dropping that alpha keeps the grey the previous invoices used.
        image = PilImage.merge("RGB", image.split()[:3])
    else:
        image = image.convert("RGB")
    handle = tempfile.NamedTemporaryFile(suffix=".png", delete=False)
    image.save(handle.name, "PNG")
    handle.close()
    return handle.name


def _build(data: dict, output: Path, header_file) -> None:
    fonts = _fonts()
    clinic = data["clinic"]
    styles = _styles(fonts)
    content_width = letter[0] - 1.4 * inch

    def draw_footer(canvas, doc):
        canvas.saveState()
        y = 0.40 * inch
        canvas.setStrokeColor(NAVY)
        canvas.setLineWidth(1)
        canvas.line(0.7 * inch, y + 18, letter[0] - 0.7 * inch, y + 18)
        canvas.setFillColor(MUTED)
        canvas.setFont(fonts["regular"], 8)
        canvas.drawCentredString(letter[0] / 2, y + 6, clinic["address"])
        canvas.drawCentredString(
            letter[0] / 2,
            y - 6,
            f"Phone: {clinic['phone']}      Fax: {clinic['fax']}",
        )
        canvas.drawRightString(letter[0] - 0.7 * inch, y - 6, f"Page {doc.page}")
        canvas.restoreState()

    story = []
    if header_file:
        story.append(_header_image(header_file, content_width))
        story.append(Spacer(1, 8))
    else:
        story.append(Paragraph(_xml(clinic["name"]), styles["clinic"]))
        story.append(Spacer(1, 6))

    story.append(Paragraph(_xml(clinic["address"]), styles["center_muted"]))
    story.append(Paragraph(
        f"Phone: {_xml(clinic['phone'])}&nbsp;&nbsp;&nbsp;&nbsp;Fax: {_xml(clinic['fax'])}",
        styles["center_muted"],
    ))
    story.append(Spacer(1, 12))
    story.append(Paragraph("INVOICE", styles["eyebrow"]))
    story.append(Paragraph(_xml(clinic["title"]), styles["title"]))
    story.append(Spacer(1, 8))
    story.append(_meta_table(data, styles, content_width))
    story.append(HRFlowable(width="100%", thickness=1, color=NAVY, spaceBefore=8, spaceAfter=8))

    if data.get("combined_note"):
        story.append(Paragraph(_xml(data["combined_note"]), styles["note"]))
        story.append(Spacer(1, 8))

    story.append(_items_table(data, styles, content_width))
    story.append(Spacer(1, 12))
    closing = [
        _summary_table(data, styles, content_width),
        Spacer(1, 14),
        _notes_block(data, styles, content_width),
    ]
    story.append(KeepTogether(closing))

    document = SimpleDocTemplate(
        str(output),
        pagesize=letter,
        leftMargin=0.7 * inch,
        rightMargin=0.7 * inch,
        topMargin=0.48 * inch,
        bottomMargin=0.78 * inch,
        title=f"Invoice {data['invoice_number']}",
        author=clinic["name"],
    )
    document.build(story, onFirstPage=draw_footer, onLaterPages=draw_footer)


def _styles(fonts: dict) -> dict:
    regular = fonts["regular"]
    bold = fonts["bold"]
    italic = fonts["italic"]
    return {
        "clinic": ParagraphStyle(
            "clinic", fontName=bold, fontSize=14, leading=18, textColor=NAVY, alignment=TA_CENTER,
        ),
        "center_muted": ParagraphStyle(
            "center_muted", fontName=regular, fontSize=8.5, leading=11, textColor=MUTED, alignment=TA_CENTER,
        ),
        "eyebrow": ParagraphStyle(
            "eyebrow", fontName=bold, fontSize=11, leading=13, textColor=NAVY, alignment=TA_LEFT,
        ),
        "title": ParagraphStyle(
            "title", fontName=regular, fontSize=10, leading=13, textColor=INK, alignment=TA_LEFT,
        ),
        "meta_label": ParagraphStyle(
            "meta_label", fontName=regular, fontSize=9, leading=12, textColor=MUTED,
        ),
        "meta_value": ParagraphStyle(
            "meta_value", fontName=bold, fontSize=10, leading=13, textColor=INK,
        ),
        "note": ParagraphStyle(
            "note", fontName=italic, fontSize=8.5, leading=11, textColor=MUTED,
        ),
        "header": ParagraphStyle(
            "header", fontName=bold, fontSize=9, leading=12, textColor=WHITE,
        ),
        "header_right": ParagraphStyle(
            "header_right", fontName=bold, fontSize=9, leading=12, textColor=WHITE, alignment=TA_RIGHT,
        ),
        "section": ParagraphStyle(
            "section", fontName=bold, fontSize=9, leading=12, textColor=NAVY,
        ),
        "body": ParagraphStyle(
            "body", fontName=regular, fontSize=9.5, leading=12, textColor=INK,
        ),
        "amount": ParagraphStyle(
            "amount", fontName=regular, fontSize=9.5, leading=12, textColor=INK, alignment=TA_RIGHT,
        ),
        "sum_label": ParagraphStyle(
            "sum_label", fontName=regular, fontSize=9, leading=12, textColor=INK,
        ),
        "sum_amount": ParagraphStyle(
            "sum_amount", fontName=regular, fontSize=9, leading=12, textColor=INK, alignment=TA_RIGHT,
        ),
        "total_label": ParagraphStyle(
            "total_label", fontName=bold, fontSize=11, leading=14, textColor=WHITE,
        ),
        "total_amount": ParagraphStyle(
            "total_amount", fontName=bold, fontSize=11, leading=14, textColor=WHITE, alignment=TA_RIGHT,
        ),
        "terms_label": ParagraphStyle(
            "terms_label", fontName=bold, fontSize=8, leading=11, textColor=MUTED,
        ),
        "terms": ParagraphStyle(
            "terms", fontName=regular, fontSize=9, leading=12, textColor=INK,
        ),
    }


def _header_image(path: str, content_width: float):
    from PIL import Image as PilImage
    with PilImage.open(path) as image:
        aspect = image.height / float(image.width)
    width = content_width
    height = width * aspect
    max_height = 1.15 * inch
    if height > max_height:
        height = max_height
        width = height / aspect
    flowable = Image(path, width=width, height=height)
    flowable.hAlign = "CENTER"
    return flowable


def _meta_table(data: dict, styles: dict, content_width: float):
    rows = [
        [Paragraph("Invoice number", styles["meta_label"]), Paragraph(_xml(data["invoice_number"]), styles["meta_value"])],
        [Paragraph("Invoice date", styles["meta_label"]), Paragraph(_xml(data["invoice_date_display"]), styles["meta_value"])],
        [Paragraph("Billing period", styles["meta_label"]), Paragraph(_xml(data["period_display"]), styles["meta_value"])],
        [Paragraph("Bill to", styles["meta_label"]), Paragraph(_xml(data["doctor_name"]), styles["meta_value"])],
    ]
    table = Table(rows, colWidths=[1.35 * inch, content_width - 1.35 * inch])
    table.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
    ]))
    return table


def _items_table(data: dict, styles: dict, content_width: float):
    amount_width = 1.55 * inch
    label_width = content_width - amount_width
    rows = [[
        Paragraph("Description", styles["header"]),
        Paragraph("Amount", styles["header_right"]),
    ]]
    section_rows = []
    note_rows = []
    for section in data.get("sections") or []:
        rows.append([Paragraph(_xml(section["title"]), styles["section"]), ""])
        section_rows.append(len(rows) - 1)
        if section.get("note"):
            rows.append([Paragraph(_xml(section["note"]), styles["note"]), ""])
            note_rows.append(len(rows) - 1)
        for item in section.get("rows") or []:
            rows.append([
                Paragraph(_xml(item["label"]), styles["body"]),
                Paragraph(_xml(format_currency(item["amount"])), styles["amount"]),
            ])

    table = Table(rows, colWidths=[label_width, amount_width], repeatRows=1)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), WHITE),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LINEBELOW", (0, 0), (-1, -2), 0.3, RULE),
        ("BOX", (0, 0), (-1, -1), 0.8, NAVY),
        ("BACKGROUND", (0, 1), (-1, -1), colors.white),
    ]
    for index in section_rows:
        style.append(("SPAN", (0, index), (1, index)))
        style.append(("BACKGROUND", (0, index), (-1, index), SECTION))
        style.append(("TOPPADDING", (0, index), (-1, index), 6))
        style.append(("BOTTOMPADDING", (0, index), (-1, index), 4))
    for index in note_rows:
        style.append(("SPAN", (0, index), (1, index)))
        style.append(("TOPPADDING", (0, index), (-1, index), 1))
        style.append(("BOTTOMPADDING", (0, index), (-1, index), 4))
        style.append(("BACKGROUND", (0, index), (-1, index), colors.white))
    table.setStyle(TableStyle(style))
    return table


def _summary_table(data: dict, styles: dict, content_width: float):
    summary_width = 3.5 * inch
    label_width = 1.9 * inch
    amount_width = summary_width - label_width
    rows = []
    emphasis_at = []
    for index, item in enumerate(data.get("summary") or []):
        if item.get("emphasis"):
            rows.append([
                Paragraph(_xml(item["label"]), styles["total_label"]),
                Paragraph(_xml(format_currency(item["amount"])), styles["total_amount"]),
            ])
            emphasis_at.append(index)
        else:
            rows.append([
                Paragraph(_xml(item["label"]), styles["sum_label"]),
                Paragraph(_xml(format_currency(item["amount"])), styles["sum_amount"]),
            ])
    inner = Table(rows, colWidths=[label_width, amount_width])
    commands = [
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("BOX", (0, 0), (-1, -1), 0.8, NAVY),
        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
        ("LINEABOVE", (0, 0), (-1, -2), 0.3, RULE),
    ]
    for index in emphasis_at:
        commands.append(("BACKGROUND", (0, index), (-1, index), NAVY))
        commands.append(("TOPPADDING", (0, index), (-1, index), 7))
        commands.append(("BOTTOMPADDING", (0, index), (-1, index), 7))
    inner.setStyle(TableStyle(commands))
    wrapper = Table(
        [["", inner]],
        colWidths=[content_width - summary_width, summary_width],
    )
    wrapper.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ("ALIGN", (1, 0), (1, 0), "RIGHT"),
    ]))
    return wrapper


def _notes_block(data: dict, styles: dict, content_width: float):
    clinic = data["clinic"]
    rows = [[
        Paragraph("PAYMENT TERMS", styles["terms_label"]),
        Paragraph(_xml(_specified(clinic.get("payment_terms"))), styles["terms"]),
    ], [
        Paragraph("TAX REGISTRATION", styles["terms_label"]),
        Paragraph(_xml(_specified(clinic.get("tax_number"))), styles["terms"]),
    ]]
    table = Table(rows, colWidths=[1.55 * inch, content_width - 1.55 * inch])
    table.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F7F9FA")),
        ("BOX", (0, 0), (-1, -1), 0.4, RULE),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LINEBELOW", (0, 0), (-1, -2), 0.3, RULE),
    ]))
    return table
