"""
Builds "Spare" labels on 24-up A4 sheets (64 mm wide, 3 across x 8 down,
24 per page) as a PDF. A label is either plain text typed in by hand
(Brand, Model and Feature, no barcode) or an uploaded artwork -- a PDF or
image of the finished label, cropped to its content and scaled to fit.

Text is shrunk until it fits inside the label and centred both ways. Only as many labels as requested are drawn, so a partly used sheet can
be fed back in -- use start_position to skip labels already peeled off.
"""

import hashlib
import io
from xml.sax.saxutils import escape

import pymupdf
from PIL import Image, ImageOps
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph

from label_builder import PAGE_WIDTH_MM, PAGE_HEIGHT_MM

# ---- Label geometry (24-up A4 sheet; margins adjustable in the app) ----
# Vertical values are calibrated from a photo of a real printed sheet: at the
# nominal 34 mm the rows drifted ~1.6 mm further down per row (about 5%, so
# row 8 landed ~11 mm low, and row 1 ~1.4 mm low). The pitch is therefore
# 34 / 1.05 and the top margin 1.4 mm smaller. Horizontal values are as measured.
TOP_MARGIN_MM = 11.1
SIDE_MARGIN_MM = 6.0
LABEL_WIDTH_MM = 64.0
LABEL_HEIGHT_MM = 32.4
HORIZONTAL_PITCH_MM = 67.0
VERTICAL_PITCH_MM = 32.4
COLS_ACROSS = 3
ROWS_DOWN = 8
LABELS_PER_PAGE = COLS_ACROSS * ROWS_DOWN  # 24

# ---- Text layout inside one label ----
PAD_X_MM = 2.0
PAD_Y_MM = 1.5
LINE_FACTOR = 1.2
LINE_GAP_PT = 2.0               # space between brand / model / feature
# (font, size in pt) at full scale; the whole block is scaled down to fit
BRAND_FONT, BRAND_PT = "Helvetica-Bold", 14.0
MODEL_FONT, MODEL_PT = "Helvetica-Bold", 11.0
FEATURE_FONT, FEATURE_PT = "Helvetica", 9.0
MIN_SCALE = 0.6
SCALE_STEP = 0.05

# ---- Uploaded artwork ----
ARTWORK_DPI = 300               # PDF pages are rasterised at this resolution
ARTWORK_PAD_MM = 2.0            # default clear space between the artwork and the die-cut edge
BLANK_THRESHOLD = 247           # pixels lighter than this (0-255) count as paper
MAX_PDF_PAGES = 20


def _crop_to_content(img):
    """Trim the white margin around the artwork; None if the image is blank."""
    img = img.convert("RGBA")
    flat = Image.new("RGB", img.size, "white")
    flat.paste(img, mask=img.getchannel("A"))
    ink = ImageOps.invert(flat.convert("L")).point(lambda v: 255 if v > 255 - BLANK_THRESHOLD else 0)
    box = ink.getbbox()
    return flat.crop(box) if box else None


def prepare_artwork(data, filename):
    """
    Turn an uploaded PDF (every page) or image into label artwork.
    Returns a list of {"name", "image" (PNG bytes), "image_key"}, one per page,
    each cropped to its content. Blank pages are skipped.
    """
    if filename.lower().endswith(".pdf"):
        with pymupdf.open(stream=data, filetype="pdf") as doc:
            if len(doc) > MAX_PDF_PAGES:
                raise ValueError(f"{filename} has {len(doc)} pages (max {MAX_PDF_PAGES}).")
            pages = []
            for page in doc:
                pix = page.get_pixmap(dpi=ARTWORK_DPI, alpha=False)
                pages.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
    else:
        pages = [Image.open(io.BytesIO(data))]

    stem = filename.rsplit(".", 1)[0]
    out = []
    for n, page in enumerate(pages, 1):
        cropped = _crop_to_content(page)
        if cropped is None:
            continue
        buf = io.BytesIO()
        cropped.save(buf, "PNG")
        png = buf.getvalue()
        out.append({"name": stem if len(pages) == 1 else f"{stem} (page {n})",
                    "image": png, "image_key": hashlib.md5(png).hexdigest()})
    return out


def _paragraph(text, font, size_pt):
    style = ParagraphStyle("spare", fontName=font, fontSize=size_pt,
                           leading=size_pt * LINE_FACTOR, alignment=1)
    return Paragraph(escape(str(text).strip()).replace("\n", "<br/>"), style)


def _layout(info, scale, trim_w_mm=0.0):
    """Paragraphs for the label's non-empty fields at this scale, with their heights."""
    width = (LABEL_WIDTH_MM - 2 * PAD_X_MM - trim_w_mm) * mm
    parts = []
    for key, font, pt in (("brand", BRAND_FONT, BRAND_PT),
                          ("model", MODEL_FONT, MODEL_PT),
                          ("feature", FEATURE_FONT, FEATURE_PT)):
        if str(info.get(key, "")).strip():
            para = _paragraph(info[key], font, pt * scale)
            _, h = para.wrap(width, 1000 * mm)
            parts.append((para, h))
    total = sum(h for _, h in parts) + LINE_GAP_PT * max(0, len(parts) - 1) * scale
    return parts, total


def fit_layout(info, trim_w_mm=0.0, trim_h_mm=0.0):
    """Largest scale whose text block fits the label. Returns (parts, total_height_pt, fits).
    trim_*: extra room to leave free (the Word builder keeps a safety margin)."""
    avail = (LABEL_HEIGHT_MM - 2 * PAD_Y_MM - trim_h_mm) * mm
    scale = 1.0
    while True:
        parts, total = _layout(info, scale, trim_w_mm)
        if total <= avail:
            return parts, total, True
        if scale - SCALE_STEP < MIN_SCALE - 1e-9:
            return parts, total, False
        scale -= SCALE_STEP


def label_overflows(info):
    """True if this label's text can't fit even at the smallest allowed size."""
    return "image" not in info and not fit_layout(info)[2]


def _draw_artwork(c, x0, y_top, reader, pad_mm):
    """Artwork scaled to fit the label (aspect ratio kept), centred."""
    iw, ih = reader.getSize()
    box_w = (LABEL_WIDTH_MM - 2 * pad_mm) * mm
    box_h = (LABEL_HEIGHT_MM - 2 * pad_mm) * mm
    scale = min(box_w / iw, box_h / ih)
    w, h = iw * scale, ih * scale
    c.drawImage(reader, x0 + (LABEL_WIDTH_MM * mm - w) / 2,
                y_top - (LABEL_HEIGHT_MM * mm + h) / 2, width=w, height=h)


def _draw_label(c, x0, y_top, info, readers, artwork_pad_mm):
    if "image" in info:
        key = info["image_key"]
        if key not in readers:
            readers[key] = ImageReader(io.BytesIO(info["image"]))
        _draw_artwork(c, x0, y_top, readers[key], artwork_pad_mm)
        return
    parts, total, _ = fit_layout(info)
    y = y_top - max(PAD_Y_MM * mm, (LABEL_HEIGHT_MM * mm - total) / 2)
    for i, (para, h) in enumerate(parts):
        if i:
            y -= LINE_GAP_PT
        para.drawOn(c, x0 + PAD_X_MM * mm, y - h)
        y -= h


def _draw_outlines(c, top_margin_mm, left_margin_mm, vertical_pitch_mm):
    """Thin grey outline of all 24 die-cut positions -- for test prints on plain paper."""
    c.saveState()
    c.setStrokeColor(colors.HexColor("#9E9E9E"))
    c.setLineWidth(0.25)
    for slot in range(LABELS_PER_PAGE):
        row, col = divmod(slot, COLS_ACROSS)
        x0 = left_margin_mm * mm + col * HORIZONTAL_PITCH_MM * mm
        y_top = (PAGE_HEIGHT_MM - top_margin_mm) * mm - row * vertical_pitch_mm * mm
        c.roundRect(x0, y_top - LABEL_HEIGHT_MM * mm, LABEL_WIDTH_MM * mm,
                    LABEL_HEIGHT_MM * mm, 2 * mm)
    c.restoreState()


def build_spare_label_pdf(entries, start_position=1, top_margin_mm=TOP_MARGIN_MM,
                          left_margin_mm=SIDE_MARGIN_MM,
                          vertical_pitch_mm=VERTICAL_PITCH_MM,
                          show_outlines=False,
                          artwork_pad_mm=ARTWORK_PAD_MM) -> io.BytesIO:
    """
    entries: list of dicts, one per sticker (quantity already expanded).
             Text labels: brand, model, feature. Artwork labels: image
             (PNG bytes) and image_key.
    start_position: 1-based label slot on the first page to start printing at.
    show_outlines: draw the 24 label outlines (test print on plain paper only).
    artwork_pad_mm: clear space kept between uploaded artwork and the label edge.
    Returns an in-memory PDF (BytesIO).
    """
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(PAGE_WIDTH_MM * mm, PAGE_HEIGHT_MM * mm))

    outline = lambda: show_outlines and _draw_outlines(c, top_margin_mm, left_margin_mm,
                                                       vertical_pitch_mm)
    outline()
    readers = {}
    slot = max(1, int(start_position)) - 1
    for info in entries:
        if slot == LABELS_PER_PAGE:
            c.showPage()
            outline()
            slot = 0
        row, col = divmod(slot, COLS_ACROSS)
        x0 = left_margin_mm * mm + col * HORIZONTAL_PITCH_MM * mm
        y_top = (PAGE_HEIGHT_MM - top_margin_mm) * mm - row * vertical_pitch_mm * mm
        _draw_label(c, x0, y_top, info, readers, artwork_pad_mm)
        slot += 1

    c.showPage()
    c.save()
    buf.seek(0)
    return buf


def expand_spare_entries(items):
    """items: list of label dicts each with a 'qty' key -> flat list, one per sticker."""
    expanded = []
    for item in items:
        expanded.extend([item] * int(item["qty"]))
    return expanded
