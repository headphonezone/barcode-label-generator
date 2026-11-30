"""
Builds the Spare 24L label sheet (see spare_label_builder.py) as a Word
.docx -- same geometry as the PDF, built the same way as the 21L MRP sheet:
a fixed-layout table whose rows are exactly one label pitch high, so it
prints from Word on the die-cuts without drifting.

Text labels are real, editable Word text; uploaded artwork is placed as a
picture. The text size is chosen up front with the PDF builder's fit logic
(Arial and reportlab's Helvetica share metrics), leaving a small safety
margin because Word never shrinks text to fit and clips what overflows an
exact-height row.
"""

import io

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from PIL import Image

from label_builder import PAGE_WIDTH_MM, PAGE_HEIGHT_MM, _set_no_spacing, _FastPicInserter
from mrp_docx_builder import (
    _fixed_layout, _set_table_borders, _zero_table_offsets, _set_cell_margins_mm, _set_cell_border,
)
from spare_label_builder import (
    ARTWORK_PAD_MM, TOP_MARGIN_MM, SIDE_MARGIN_MM, LABEL_WIDTH_MM, LABEL_HEIGHT_MM, HORIZONTAL_PITCH_MM,
    VERTICAL_PITCH_MM, COLS_ACROSS, ROWS_DOWN, LABELS_PER_PAGE, PAD_X_MM, PAD_Y_MM,
    LINE_FACTOR, LINE_GAP_PT, BRAND_PT, MODEL_PT, FEATURE_PT, fit_layout,
)

GAP_WIDTH_MM = max(0.0, HORIZONTAL_PITCH_MM - LABEL_WIDTH_MM)  # gap between columns
# label columns are every STEP-th table column; with no gap there are no gap columns
COL_STEP = 2 if GAP_WIDTH_MM > 0.01 else 1
TABLE_COLS = COLS_ACROSS * COL_STEP - (COL_STEP - 1)
FONT = "Arial"
# room kept free in the label so Word's slightly different line breaking
# can't push the last line out of the exact-height row
WORD_TRIM_W_MM = 1.0
WORD_TRIM_H_MM = 1.0
# an inline picture's line is a little taller than the picture itself, so
# artwork never gets closer than this to the die-cut edge in Word
MIN_ARTWORK_PAD_MM = 1.0
TINY_PT = 1                                                  # font size of picture-only paragraphs


def _set_mark_size(paragraph, pt):
    """Size of the paragraph mark -- keeps a picture's line from growing by a default-size descent."""
    pPr = paragraph._p.get_or_add_pPr()
    rPr = pPr.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        pPr.append(rPr)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(pt * 2)))
    rPr.append(sz)


def _shrink_paragraph(paragraph):
    """Make a paragraph (page break / the one Word needs after a table) ~1 pt high.
    The 8 rows leave only ~13 mm below the table, so a default-size one spills a blank page."""
    _set_no_spacing(paragraph)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    paragraph.paragraph_format.line_spacing = Pt(TINY_PT)
    _set_mark_size(paragraph, TINY_PT)


def _fill_text_label(cell, info):
    parts_fit, _, _ = fit_layout(info, WORD_TRIM_W_MM, WORD_TRIM_H_MM)
    # recover the scale fit_layout settled on from the first paragraph's font size
    base = {"brand": (BRAND_PT, True), "model": (MODEL_PT, True), "feature": (FEATURE_PT, False)}
    keys = [k for k in ("brand", "model", "feature") if str(info.get(k, "")).strip()]
    scale = parts_fit[0][0].style.fontSize / base[keys[0]][0]

    first = True
    for key in keys:
        pt, bold = base[key]
        size = pt * scale
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_no_spacing(p)
        pf = p.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(round(size * LINE_FACTOR * 4) / 4)
        if not first:
            pf.space_before = Pt(LINE_GAP_PT * scale)
        lines = str(info[key]).strip().split("\n")
        for i, line in enumerate(lines):
            run = p.add_run(line)
            run.font.name = FONT
            run.font.size = Pt(size)
            run.font.bold = bold
            if i < len(lines) - 1:
                run.add_break()
        first = False


def _fill_artwork_label(cell, info, pic_inserter, pad_mm):
    img = Image.open(io.BytesIO(info["image"]))
    iw, ih = img.size
    pad_mm = max(pad_mm, MIN_ARTWORK_PAD_MM)
    box_w = LABEL_WIDTH_MM - 2 * pad_mm
    box_h = LABEL_HEIGHT_MM - 2 * pad_mm
    scale = min(box_w / iw, box_h / ih)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_no_spacing(p)   # single spacing: an exact line shorter than the picture would crop it
    _set_mark_size(p, TINY_PT)
    pic_inserter.add_picture(p, io.BytesIO(info["image"]), Mm(iw * scale), Mm(ih * scale))
    for run in p.runs:
        run.font.size = Pt(TINY_PT)


def _fill_label(cell, info, pic_inserter, artwork_pad_mm):
    # Content is centred in the row; build_spare_label_docx shifts the table up
    # by half the row/label height difference so that centre is the label box's.
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    if "image" in info:
        _set_cell_margins_mm(cell)   # artwork is positioned by its own pad
        _fill_artwork_label(cell, info, pic_inserter, artwork_pad_mm)
    else:
        # No top/bottom cell margin: in an exact-height row Word still adds it to the
        # row, growing every text row by ~1.5 mm so the grid drifted down the page.
        # Content is centred in the row anyway.
        _set_cell_margins_mm(cell, left=PAD_X_MM, right=PAD_X_MM)
        _fill_text_label(cell, info)


def _new_sheet_table(document, vertical_pitch_mm, show_outlines):
    """One page: 8 rows x (label[, gap, label, gap, label]), each row one pitch high."""
    table = document.add_table(rows=ROWS_DOWN, cols=TABLE_COLS)
    table.autofit = False
    _fixed_layout(table)
    _set_table_borders(table, val="nil")
    _zero_table_offsets(table)
    widths = [Mm(LABEL_WIDTH_MM) if i % COL_STEP == 0 else Mm(GAP_WIDTH_MM)
              for i in range(TABLE_COLS)]
    for i, col in enumerate(table.columns):
        col.width = widths[i]
    for row in table.rows:
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        row.height = Mm(vertical_pitch_mm)
        for i, cell in enumerate(row.cells):
            cell.width = widths[i]
            _set_cell_margins_mm(cell)
            _set_no_spacing(cell.paragraphs[0])
            if show_outlines and i % COL_STEP == 0:
                _set_cell_border(cell)
    return table


def build_spare_label_docx(entries, start_position=1, top_margin_mm=TOP_MARGIN_MM,
                           left_margin_mm=SIDE_MARGIN_MM,
                           vertical_pitch_mm=VERTICAL_PITCH_MM,
                           show_outlines=False,
                           artwork_pad_mm=ARTWORK_PAD_MM) -> io.BytesIO:
    """Same arguments as spare_label_builder.build_spare_label_pdf; returns a .docx (BytesIO)."""
    document = docx.Document()
    # Word 2010 mode (python-docx's template) pulls each table left by its
    # first cell's padding; mode 15 keeps the grid on the margin.
    for cs in document.settings.element.iter(qn("w:compatSetting")):
        if cs.get(qn("w:name")) == "compatibilityMode":
            cs.set(qn("w:val"), "15")
    section = document.sections[0]
    section.page_width = Mm(PAGE_WIDTH_MM)
    section.page_height = Mm(PAGE_HEIGHT_MM)
    # top_margin_mm is where the label box starts; rows are one pitch high and
    # content is centred in them, so start the table half the extra height higher
    section.top_margin = Mm(max(0.0, top_margin_mm - max(0.0, vertical_pitch_mm - LABEL_HEIGHT_MM) / 2))
    section.bottom_margin = Mm(0)
    section.left_margin = Mm(left_margin_mm)
    section.right_margin = Mm(max(0.0, PAGE_WIDTH_MM - left_margin_mm
                                  - (COLS_ACROSS - 1) * HORIZONTAL_PITCH_MM - LABEL_WIDTH_MM))
    section.header_distance = Mm(0)
    section.footer_distance = Mm(0)

    pic_inserter = _FastPicInserter(document)

    slot = max(1, int(start_position)) - 1     # first slot used on page 1
    idx, total = 0, len(entries)
    first_page = True
    while first_page or idx < total:
        if not first_page:
            document.add_page_break()
            _shrink_paragraph(document.paragraphs[-1])
        table = _new_sheet_table(document, vertical_pitch_mm, show_outlines)
        while slot < LABELS_PER_PAGE and idx < total:
            row, col = divmod(slot, COLS_ACROSS)
            _fill_label(table.rows[row].cells[col * COL_STEP], entries[idx], pic_inserter,
                        artwork_pad_mm)
            slot += 1
            idx += 1
        slot = 0
        first_page = False

    # Word needs a paragraph after the last table and adds a default-size one
    # if none exists, which spills a blank page when the sheet is full -- add a tiny one
    _shrink_paragraph(document.add_paragraph())

    out = io.BytesIO()
    document.save(out)
    out.seek(0)
    return out
