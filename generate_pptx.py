#!/usr/bin/env python3
"""
Generate TAM_SAM_SOM.pptx - a professional market analysis slide
with dark background and white text in a single-table layout.

Requirements: python-pptx (pip install python-pptx)
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

# Create presentation with 16:9 widescreen
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Use blank layout
blank_layout = prs.slide_layouts[6]
slide = prs.slides.add_slide(blank_layout)

# Set dark background
background = slide.background
fill = background.fill
fill.solid()
fill.fore_color.rgb = RGBColor(0x0D, 0x11, 0x17)

# Add title
from pptx.util import Inches, Pt
title_left = Inches(0.4)
title_top = Inches(0.25)
title_width = Inches(12.5)
title_height = Inches(0.6)

title_box = slide.shapes.add_textbox(title_left, title_top, title_width, title_height)
tf = title_box.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = "Single-table view \u2014 TAM \u00b7 SAM \u00b7 SOM (USD)"
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
p.alignment = PP_ALIGN.LEFT

# Table data
headers = [
    "Vertical",
    "TAM (global)",
    "SAM (Phase-1 = 25% of TAM)",
    "SOM (3-yr; Conservative /\nBase / Aggressive)",
    "Primary model",
]

rows_data = [
    [
        "Global HRTech +\nRecruitment Software",
        "$40B \u2013 $60B\n(Mordor Intelligence)",
        "$10B \u2013 $15B",
        "$5M\u2013$75M / $25M\u2013$375M /\n$50M\u2013$750M\n(0.05% / 0.25% / 0.5% of SAM)",
        "B2B",
    ],
    [
        "ATS Software",
        "$2.5B \u2013 $3.6B\n(Apps Run The World)",
        "$625M \u2013 $900M",
        "$312.5k\u2013$450k / $1.56M\u2013$4.5M /\n$3.125M\u2013$4.5M",
        "B2B",
    ],
    [
        "Video Interviewing",
        "$0.5B \u2013 $1.2B\n(verifiedmarketrep...)",
        "$125M \u2013 $300M",
        "$62.5k\u2013$150k / $312.5k\u2013$750k /\n$625k\u2013$1.5M",
        "B2B (primary) +\nB2C acquisition\nfunnel",
    ],
    [
        "Talent Assessment",
        "$6.5B \u2013 $25B\n(reports vary;\nconservative\u2013broad)\n(marketmindpartne... +1)",
        "$1.625B \u2013 $6.25B",
        "$812.5k\u2013$3.125M /\n$4.06M\u2013$15.625M /\n$8.125M\u2013$31.25M",
        "B2B (assessments)\n+ B2C (career tests)",
    ],
    [
        "Career Coaching &\nEmployability",
        "$9.8B \u2013 $13.6B\n(Credence Research +1)",
        "$2.45B \u2013 $3.4B",
        "$1.225M\u2013$1.7M /\n$6.125M\u2013$17M /\n$12.25M\u2013$34M",
        "B2C + B2B\n(L&D / employer\nprograms)",
    ],
]

num_rows = len(rows_data) + 1  # +1 for header
num_cols = len(headers)

# Table position and size
table_left = Inches(0.3)
table_top = Inches(0.95)
table_width = Inches(12.7)
table_height = Inches(6.2)

table_shape = slide.shapes.add_table(num_rows, num_cols, table_left, table_top, table_width, table_height)
table = table_shape.table

# Set column widths
col_widths = [Inches(2.2), Inches(2.4), Inches(2.2), Inches(3.8), Inches(2.1)]
for i, width in enumerate(col_widths):
    table.columns[i].width = width

# Style helper
def style_cell(cell, text, font_size=Pt(8), bold=False, is_header=False):
    cell.text = ""
    tf = cell.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(4)
    tf.margin_right = Pt(4)
    tf.margin_top = Pt(3)
    tf.margin_bottom = Pt(3)

    # Set vertical alignment to middle
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = tf.paragraphs[0]
    # Handle multi-line text
    lines = text.split("\n")
    p.text = lines[0]
    for line in lines[1:]:
        new_p = tf.add_paragraph()
        new_p.text = line
        new_p.font.size = font_size
        new_p.font.bold = bold
        new_p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        new_p.alignment = PP_ALIGN.LEFT

    # Style the first paragraph
    p.font.size = font_size
    p.font.bold = bold
    p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p.alignment = PP_ALIGN.LEFT

    # Set cell background
    tcPr = cell._tc.get_or_add_tcPr()
    solidFill = tcPr.makeelement(qn("a:solidFill"), {})
    srgbClr = solidFill.makeelement(qn("a:srgbClr"), {"val": "1A2332" if is_header else "0D1117"})
    solidFill.append(srgbClr)
    tcPr.append(solidFill)


# Style header row
for col_idx, header_text in enumerate(headers):
    cell = table.cell(0, col_idx)
    style_cell(cell, header_text, font_size=Pt(9), bold=True, is_header=True)

# Style data rows
for row_idx, row_data in enumerate(rows_data):
    for col_idx, cell_text in enumerate(row_data):
        cell = table.cell(row_idx + 1, col_idx)
        style_cell(cell, cell_text, font_size=Pt(8), bold=False, is_header=False)

# Set table borders to subtle gray lines
def set_cell_border(cell, color="3D4450", width=Pt(0.5)):
    """Set thin borders on a cell."""
    tcPr = cell._tc.get_or_add_tcPr()

    for border_name in ["a:lnL", "a:lnR", "a:lnT", "a:lnB"]:
        ln = tcPr.makeelement(qn(border_name), {"w": str(int(width))})
        solidFill = ln.makeelement(qn("a:solidFill"), {})
        srgbClr = solidFill.makeelement(qn("a:srgbClr"), {"val": color})
        solidFill.append(srgbClr)
        ln.append(solidFill)
        tcPr.append(ln)


# Apply borders to all cells
for row_idx in range(num_rows):
    for col_idx in range(num_cols):
        cell = table.cell(row_idx, col_idx)
        set_cell_border(cell)

# Remove default table style to avoid white background overrides
tbl = table._tbl
tblPr = tbl.tblPr
# Remove tblStyle element if present
for child in list(tblPr):
    if child.tag == qn("a:tblStyle") or child.tag.endswith("}tblStyle"):
        tblPr.remove(child)
# Set no-band, no-first-row styling
tblPr.set("bandRow", "0")
tblPr.set("bandCol", "0")
tblPr.set("firstRow", "0")
tblPr.set("lastRow", "0")
tblPr.set("firstCol", "0")
tblPr.set("lastCol", "0")

# Save
output_path = "TAM_SAM_SOM.pptx"
prs.save(output_path)
print(f"Presentation saved to {output_path}")
