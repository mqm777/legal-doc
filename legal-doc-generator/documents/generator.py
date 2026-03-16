"""Генерация документов в форматах DOCX и PDF."""

import io
from jinja2 import Template
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from fpdf import FPDF


def render_text(template_str: str, data: dict) -> str:
    """Подставляет данные в текстовый шаблон."""
    tpl = Template(template_str)
    return tpl.render(**data)


def generate_docx(template_str: str, data: dict, title: str) -> io.BytesIO:
    """Генерирует DOCX-документ."""
    text = render_text(template_str, data)
    doc = Document()

    style = doc.styles["Normal"]
    font = style.font
    font.name = "Times New Roman"
    font.size = Pt(12)

    for section in doc.sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(3)
        section.right_margin = Cm(1.5)

    for line in text.strip().split("\n"):
        stripped = line.strip()
        para = doc.add_paragraph()

        if stripped and stripped == stripped.upper() and len(stripped) > 3:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = para.add_run(stripped)
            run.bold = True
            run.font.size = Pt(14)
        elif stripped.startswith("г. ") or stripped.startswith("от "):
            para.add_run(line.rstrip())
        else:
            para.add_run(line.rstrip())

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def generate_pdf(template_str: str, data: dict, title: str) -> io.BytesIO:
    """Генерирует PDF-документ через fpdf2."""
    text = render_text(template_str, data)

    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=20)
    pdf.add_page()
    pdf.set_margins(30, 20, 15)

    # fpdf2 has built-in Unicode support via add_font with uni=True
    # Use the built-in Helvetica for now, but we need a Unicode font for Russian
    # fpdf2 ships with DejaVuSans
    pdf.add_font("DejaVu", "", "DejaVuSans.ttf", uni=True)
    pdf.add_font("DejaVu", "B", "DejaVuSans-Bold.ttf", uni=True)

    for line in text.strip().split("\n"):
        stripped = line.strip()

        if stripped and stripped == stripped.upper() and len(stripped) > 3:
            pdf.set_font("DejaVu", "B", 14)
            pdf.cell(0, 8, stripped, new_x="LMARGIN", new_y="NEXT", align="C")
            pdf.ln(2)
        elif not stripped:
            pdf.ln(4)
        else:
            pdf.set_font("DejaVu", "", 11)
            pdf.multi_cell(0, 6, line.rstrip())

    buf = io.BytesIO(pdf.output())
    buf.seek(0)
    return buf
