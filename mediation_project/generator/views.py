from django.shortcuts import render

# Create your views here.
# generator/views.py

from django.http import HttpResponse
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io

def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    
    border_styles = {
        'top': kwargs.get('top'),
        'bottom': kwargs.get('bottom'),
        'left': kwargs.get('left'),
        'right': kwargs.get('right')
    }
    
    for side, style in border_styles.items():
        if style:
            border = OxmlElement(f'w:{side}')
            border.set(qn('w:val'), style['val'])
            border.set(qn('w:sz'), str(style['sz']))
            border.set(qn('w:color'), style['color'])
            border.set(qn('w:space'), '0')
            tcBorders.append(border)
    
    tcPr.append(tcBorders)

def generate_docx():
    doc = Document()

    # Set margins
    doc.sections[0].top_margin = Inches(0.7)
    doc.sections[0].bottom_margin = Inches(0.7)
    doc.sections[0].left_margin = Inches(0.8)
    doc.sections[0].right_margin = Inches(0.8)

    # === TITLE SECTION ===
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("FORM ‘A’\nMEDIATION APPLICATION FORM\n[REFER RULE 3(1)]")
    run.bold = True
    run.font.size = Pt(14)

    subtitle = doc.add_paragraph("Mumbai District Legal Services Authority\nCity Civil Court, Mumbai")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.runs[0].bold = True
    subtitle.runs[0].font.size = Pt(12)

    doc.add_paragraph()  # Space

    # === MAIN TABLE FOR DETAILS OF PARTIES ===
    table = doc.add_table(rows=0, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.allow_autofit = True

    # Column widths
    table.columns[0].width = Inches(0.8)
    table.columns[1].width = Inches(2.5)
    table.columns[2].width = Inches(4.0)

    # Header: DETAILS OF PARTIES
    row = table.add_row().cells
    merged_cell = row[0].merge(row[2])
    p = merged_cell.add_paragraph("DETAILS OF PARTIES:")
    p.runs[0].bold = True
    p.runs[0].font.size = Pt(12)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    merged_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Applicant - 1
    row = table.add_row().cells
    row[0].text = "1"
    row[0].paragraphs[0].runs[0].bold = True
    row[1].text = "Name of Applicant"
    row[1].paragraphs[0].runs[0].bold = True
    row[2].text = "{{client_name}}"
    for cell in row:
        cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP

    # Sub-row: Address and contact details
    row = table.add_row().cells
    row[0].text = ""
    merged = row[1].merge(row[2])
    merged.text = "Address and contact details of Applicant"
    merged.paragraphs[0].runs[0].italic = True

    # Address subsection
    row = table.add_row().cells
    row[0].text = "1"
    row[1].text = "Address"
    row[2].text = ""
    row[1].paragraphs[0].runs[0].bold = True
    row[0].paragraphs[0].runs[0].bold = True  # Make the inner "1" bold too

    # Registered Address
    row = table.add_row().cells
    row[0].text = ""
    row[1].text = "REGISTERED ADDRESS:"
    row[2].text = "{{branch_address}}"
    row[1].paragraphs[0].runs[0].bold = True

    # Correspondence Address
    row = table.add_row().cells
    row[0].text = ""
    row[1].text = "CORRESPONDENCE BRANCH ADDRESS:"
    row[2].text = "{{branch_address}}"
    row[1].paragraphs[0].runs[0].bold = True

    # Telephone No.
    row = table.add_row().cells
    row[0].text = ""
    row[1].text = "Telephone No."
    row[2].text = "{{mobile}}"
    row[1].paragraphs[0].runs[0].bold = True

    # Mobile No.
    row = table.add_row().cells
    row[0].text = ""
    row[1].text = "Mobile No."
    row[2].text = ""

    # Email ID
    row = table.add_row().cells
    row[0].text = ""
    row[1].text = "Email ID"
    row[2].text = "info@kslegal.co.in"
    row[1].paragraphs[0].runs[0].bold = True

    # Opposite Party - 2
    row = table.add_row().cells
    row[0].text = "2"
    row[0].paragraphs[0].runs[0].bold = True
    merged = row[1].merge(row[2])
    merged.text = "Name, Address and Contact details of Opposite Party:"
    merged.paragraphs[0].runs[0].bold = True

    # Sub label
    row = table.add_row().cells
    row[0].text = ""
    merged = row[1].merge(row[2])
    merged.text = "Address and contact details of Defendant/s"
    merged.paragraphs[0].runs[0].italic = True

    # Name
    row = table.add_row().cells
    row[0].text = ""
    row[1].text = "Name"
    row[2].text = "{{customer_name}}"
    row[1].paragraphs[0].runs[0].bold = True

    # Address
    row = table.add_row().cells
    row[0].text = ""
    row[1].text = "Address"
    row[2].text = ""

    # Registered Address (Opposite Party)
    row = table.add_row().cells
    row[0].text = ""
    row[1].text = "REGISTERED ADDRESS:"
    row[2].text = "{% if address1 and address1 != \"\" %}{{address1}} {% else %} ________________ {% endif %}"
    row[1].paragraphs[0].runs[0].bold = True

    # Correspondence Address
    row = table.add_row().cells
    row[0].text = ""
    row[1].text = "CORRESPONDENCE ADDRESS:"
    row[2].text = "{% if address1 and address1 != \"\" %}{{address1}} {% else %} ________________ {% endif %}"
    row[1].paragraphs[0].runs[0].bold = True

    # Telephone, Mobile, Email
    for label in ["Telephone No.", "Mobile No.", "Email ID"]:
        row = table.add_row().cells
        row[0].text = ""
        row[1].text = label
        row[2].text = ""
        if label != "Mobile No.":
            row[1].paragraphs[0].runs[0].bold = True

    # Apply borders to all cells in main table
    for row in table.rows:
        for cell in row.cells:
            set_cell_border(cell,
                top={"sz": 8, "val": "single", "color": "000000"},
                bottom={"sz": 8, "val": "single", "color": "000000"},
                left={"sz": 8, "val": "single", "color": "000000"},
                right={"sz": 8, "val": "single", "color": "000000"}
            )

    doc.add_paragraph()

    # === DETAILS OF DISPUTE TABLE ===
    dispute_table = doc.add_table(rows=3, cols=1)
    dispute_table.style = "Table Grid"

    # Row 1
    cell = dispute_table.rows[0].cells[0]
    cell.text = "DETAILS OF DISPUTE:"
    cell.paragraphs[0].runs[0].bold = True
    cell.paragraphs[0].runs[0].font.size = Pt(12)

    # Row 2
    cell = dispute_table.rows[1].cells[0]
    p = cell.add_paragraph("THE COMM. COURTS (PRE-INSTITUTION………SETTLEMENT) RULES,2018")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].bold = True

    # Row 3
    cell = dispute_table.rows[2].cells[0]
    p = cell.add_paragraph("Nature of disputes as per section 2(1)(c) of the Commercial Courts Act, 2015 (4 of 2016):")
    p.runs[0].bold = True

    # Extra blank lines at the end
    doc.add_paragraph("\n\n\n\n")

    return doc

def home(request):
    return render(request, 'generator/home.html')

def download(request):
    doc = generate_docx()

    # Save to memory buffer
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)

    # Send as download
    response = HttpResponse(
        buffer,
        content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )
    response['Content-Disposition'] = 'attachment; filename="Mediation_Application_Form_A.docx"'
    return response