from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# Create document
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

# Set column widths (approximate)
table.columns[0].width = Inches(0.8)   # Number column (1, 2)
table.columns[1].width = Inches(2.5)   # Label column
table.columns[2].width = Inches(4.0)   # Value column

# Helper function to set cell borders (thin lines)
def set_cell_border(cell, **kwargs):
    """
    Set borders for a table cell with proper string values
    """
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
            border.set(qn('w:sz'), str(style['sz']))        # ← Key fix: str()
            border.set(qn('w:color'), style['color'])
            border.set(qn('w:space'), '0')
            tcBorders.append(border)
    
    tcPr.append(tcBorders)

# Row 1: DETAILS OF PARTIES header (merged across 3 columns)
row = table.add_row().cells
merged_cell = row[0].merge(row[2])
p = merged_cell.add_paragraph("DETAILS OF PARTIES:")
p.runs[0].bold = True
p.runs[0].font.size = Pt(12)
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
merged_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

# Applicant Section - Number 1
row = table.add_row().cells
row[0].text = "1"
row[0].paragraphs[0].runs[0].bold = True
row[1].text = "Name of Applicant"
row[1].paragraphs[0].runs[0].bold = True
row[2].text = "{{client_name}}"
for cell in row:
    cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP

# Sub-row: Address and contact details of Applicant (merged label)
row = table.add_row().cells
row[0].text = ""
row[1].merge(row[2]).text = "Address and contact details of Applicant"
row[1].paragraphs[0].runs[0].italic = True

# Address subsection
row = table.add_row().cells
row[0].text = "1"
row[1].text = "Address"
row[2].text = ""
for cell in row[1:]:
    cell.paragraphs[0].runs[0].bold = True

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

# Opposite Party - Number 2
row = table.add_row().cells
row[0].text = "2"
row[0].paragraphs[0].runs[0].bold = True
row[1].merge(row[2]).text = "Name, Address and Contact details of Opposite Party:"
row[1].paragraphs[0].runs[0].bold = True

# Sub label
row = table.add_row().cells
row[0].text = ""
row[1].merge(row[2]).text = "Address and contact details of Defendant/s"
row[1].paragraphs[0].runs[0].italic = True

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

# Registered Address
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

# Telephone, Mobile, Email (empty)
for label in ["Telephone No.", "Mobile No.", "Email ID"]:
    row = table.add_row().cells
    row[0].text = ""
    row[1].text = label
    row[2].text = ""
    if label != "Mobile No.":  # Only bold first and last
        row[1].paragraphs[0].runs[0].bold = True

# Apply thin borders to all cells
for row in table.rows:
    for cell in row.cells:
        set_cell_border(cell,
            top={"sz": 8, "val": "single", "color": "000000"},
            bottom={"sz": 8, "val": "single", "color": "000000"},
            left={"sz": 8, "val": "single", "color": "000000"},
            right={"sz": 8, "val": "single", "color": "000000"}
        )

doc.add_paragraph()  # Space before next section

# === DETAILS OF DISPUTE TABLE ===
dispute_table = doc.add_table(rows=3, cols=1)
dispute_table.style = "Table Grid"

cell = dispute_table.rows[0].cells[0]
cell.text = "DETAILS OF DISPUTE:"
cell.paragraphs[0].runs[0].bold = True
cell.paragraphs[0].runs[0].font.size = Pt(12)

cell = dispute_table.rows[1].cells[0]
p = cell.add_paragraph("THE COMM. COURTS (PRE-INSTITUTION………SETTLEMENT) RULES,2018")
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.runs[0].bold = True

cell = dispute_table.rows[2].cells[0]
p = cell.add_paragraph("Nature of disputes as per section 2(1)(c) of the Commercial Courts Act, 2015 (4 of 2016):")
p.runs[0].bold = True

# Add some blank space below for writing
doc.add_paragraph("\n\n\n\n")

# Save the document
doc.save("Mediation_Application_Form_A.docx")
print("Perfect replica Word document created: Mediation_Application_Form_A.docx")