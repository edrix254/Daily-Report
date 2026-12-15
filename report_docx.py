"""
report_docx.py
==============
Builds the daily site report as a Word (.docx) file, laid out like the sample report:

    cover page -> INTRODUCTION -> numbered activities (description + photo grid) -> SUMMARY OF TODAY'S ACTIVITIES
    -> MATERIALS RECEIVED (note, photos, cumulative table) -> Workers -> Machines on site -> Site Instructions
    -> General site issues -> Weather -> Site safety -> Accidents and Incidences

Photo grids: two photos per row, a new row only when there are more photos, every photo cut to the same size and
centred in its bordered cell, "Figure n: caption" directly under it (the caption block is centred in the cell,
the caption text inside it is left aligned).
"""

import io
import os

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, Pt, RGBColor
from PIL import Image, ImageOps

import report_data as rd

HERE = os.path.dirname(os.path.abspath(__file__))
FONT = "Times New Roman"
COVER_FONT = "SimSun"
C, L = WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT

TEXT_W_TW = 9026                      # A4 with 1" margins, in twips
TEXT_W_IN = TEXT_W_TW / 1440
COVER_LINE_SPACING = 1.5              # the sample uses 2.0 and the cover spills onto a second page; 1.5 keeps it on one

# photo frames (inches): every photo in the report is cut to the same frame
FRAMES = {"Portrait (3:4)": (2.1, 2.8), "Landscape (4:3)": (2.8, 2.1)}
CAPTION_BLUE = RGBColor(0x44, 0x54, 0x6A)          # colour of the sample's Caption style
CELL_MAR_TW = 120                                  # cell padding used in the sample's photo tables


# ------------------------------------------------------------------ low-level helpers
def _font(run, size=12, bold=None, italic=None, color=None, name=FONT, underline=None, sup=False):
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rpr.rFonts.set(qn("w:eastAsia"), name)
    rpr.rFonts.set(qn("w:cs"), name)
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if underline is not None:
        run.underline = underline
    if color is not None:
        run.font.color.rgb = color
    if sup:
        run.font.superscript = True


def _fmt(p, align=None, before=0, after=0, keep_next=False, line=None):
    pf = p.paragraph_format
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    if line is not None:
        pf.line_spacing = line
    if align is not None:
        p.alignment = align
    if keep_next:
        pf.keep_with_next = True


def _field(par, code, size=9, name="Calibri", cached="1", italic=None, color=None):
    """A Word field (SEQ Figure ...). Each part is its own run so the font applies to the displayed number."""
    for kind in ("begin", "code", "separate", "text", "end"):
        if kind in ("begin", "separate", "end"):
            e = OxmlElement("w:fldChar")
            e.set(qn("w:fldCharType"), kind)
        elif kind == "code":
            e = OxmlElement("w:instrText")
            e.set(qn("xml:space"), "preserve")
            e.text = f" {code} "
        else:
            e = OxmlElement("w:t")
            e.text = cached
        r = par.add_run()
        _font(r, size, name=name, italic=italic, color=color)
        r._r.append(e)


def _border_bottom(p, val="single", sz=8):
    pPr = p._p.get_or_add_pPr()
    b = OxmlElement("w:pBdr")
    e = OxmlElement("w:bottom")
    for k, v in (("val", val), ("sz", str(sz)), ("space", "1"), ("color", "auto")):
        e.set(qn(f"w:{k}"), v)
    b.append(e)
    pPr.insert_element_before(b, "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:spacing", "w:ind", "w:jc", "w:rPr")


def _table(doc, widths_tw, center=False, cell_mar=None):
    """A bordered fixed-width table with the given column widths (twips)."""
    t = doc.add_table(rows=0, cols=len(widths_tw))
    t.style = "Table Grid"
    t.autofit = False
    t.alignment = WD_TABLE_ALIGNMENT.CENTER if center else WD_TABLE_ALIGNMENT.LEFT
    tblPr = t._tbl.tblPr
    for old in tblPr.findall(qn("w:tblW")):
        tblPr.remove(old)
    w = OxmlElement("w:tblW")
    w.set(qn("w:w"), str(sum(widths_tw)))
    w.set(qn("w:type"), "dxa")
    tblPr.append(w)
    _reorder_tblPr(tblPr)
    if cell_mar:
        mar = OxmlElement("w:tblCellMar")
        for side in ("top", "left", "bottom", "right"):
            e = OxmlElement(f"w:{side}")
            e.set(qn("w:w"), str(cell_mar))
            e.set(qn("w:type"), "dxa")
            mar.append(e)
        look = tblPr.find(qn("w:tblLook"))
        if look is not None:
            look.addprevious(mar)
        else:
            tblPr.append(mar)
    for gc, wd in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths_tw):
        gc.set(qn("w:w"), str(wd))
    return t


_TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW",
                "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook"]


def _reorder_tblPr(tblPr):
    kids = list(tblPr)
    kids.sort(key=lambda e: _TBLPR_ORDER.index(e.tag.split("}")[1]) if e.tag.split("}")[1] in _TBLPR_ORDER else 99)
    for k in kids:
        tblPr.remove(k)
    for k in kids:
        tblPr.append(k)


def _add_row(t, widths_tw, header=False, cant_split=True):
    row = t.add_row()
    trPr = row._tr.get_or_add_trPr()
    if cant_split:
        trPr.append(OxmlElement("w:cantSplit"))
    if header:
        trPr.append(OxmlElement("w:tblHeader"))
    for c, wd in zip(row.cells, widths_tw):
        c.width = Emu(wd * 635)
    return row


def _cell_text(cell, text, size=11, bold=False, align=L, valign=None):
    cell.text = ""
    lines = str(text).split("\n") if text != "" else [""]
    for i, line in enumerate(lines):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        _fmt(p, align, 1, 1, line=1.0)
        if line:
            _font(p.add_run(line), size, bold)
    if valign is not None:
        cell.vertical_alignment = valign


def _para(doc, text="", size=12, bold=None, underline=None, italic=None, align=L, before=0, after=8, keep_next=False,
          line=None, page_break_before=False):
    p = doc.add_paragraph()
    _fmt(p, align, before, after, keep_next, line)
    if page_break_before:
        p.paragraph_format.page_break_before = True
    if text:
        _font(p.add_run(text), size, bold, italic, underline=underline)
    return p


def _heading(doc, text, before=10, page_break_before=False):
    """Bold + underlined section heading, as in the sample ('INTRODUCTION:', 'Workers:', 'Weather.' ...)."""
    return _para(doc, text, bold=True, underline=True, before=before, after=4, keep_next=True,
                 page_break_before=page_break_before)


def _lines(doc, text, after=0, bullets=True, keep_last=False):
    """A block of typed text: each line a paragraph; lines starting with '-', '*' or '•' become bullets.
    keep_last: the last line stays on the same page as whatever follows (the photo grid)."""
    items = [x.strip() for x in str(text or "").split("\n") if x.strip()]
    for k, s in enumerate(items):
        last = keep_last and k == len(items) - 1
        if bullets and s[:1] in "-*•" and len(s) > 1 and s[1] in " \t":
            p = doc.add_paragraph(style="List Bullet")
            _fmt(p, L, 0, 2, keep_next=last, line=1.0)
            _font(p.add_run(s[1:].strip()), 12)
        else:
            _para(doc, s, after=after if after else 4, keep_next=last)


def _spacer(doc, pts=4):
    p = doc.add_paragraph()
    _fmt(p, L, 0, 0)
    p.paragraph_format.line_spacing = Pt(pts)
    return p


# ------------------------------------------------------------------ photos
class Figures:
    """Running figure number for the whole report."""
    def __init__(self):
        self.n = 0

    def next(self):
        self.n += 1
        return self.n


def prepare_photo(raw, frame, fit="crop", px=1200):
    """Same-size picture for every photo: upright (EXIF), then either centre-cropped to fill the frame
    or fitted whole on a white background."""
    fw, fh = frame
    size = (px, round(px * fh / fw)) if fw >= fh else (round(px * fw / fh), px)
    img = ImageOps.exif_transpose(Image.open(io.BytesIO(raw))).convert("RGB")
    if fit == "crop":
        img = ImageOps.fit(img, size, method=Image.LANCZOS, centering=(0.5, 0.5))
    else:
        img = ImageOps.contain(img, size, method=Image.LANCZOS)
        canvas = Image.new("RGB", size, "white")
        canvas.paste(img, ((size[0] - img.width) // 2, (size[1] - img.height) // 2))
        img = canvas
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=85)
    buf.seek(0)
    return buf


def _photo_cell(cell, raw, caption, number, frame, fit, col_w_in):
    cell.text = ""
    fw, fh = frame
    p = cell.paragraphs[0]
    _fmt(p, C, 2, 4, keep_next=True, line=1.0)
    p.add_run().add_picture(prepare_photo(raw, frame, fit), width=Inches(fw), height=Inches(fh))
    # caption: the block (as wide as the photo) is centred in the cell; the text inside it is left aligned
    cp = cell.add_paragraph()
    _fmt(cp, L, 0, 2, line=1.0)
    inner = col_w_in - 2 * CELL_MAR_TW / 1440
    side = max((inner - fw) / 2, 0)
    cp.paragraph_format.left_indent = Inches(side)
    cp.paragraph_format.right_indent = Inches(side)
    _font(cp.add_run("Figure "), 9, italic=True, color=CAPTION_BLUE, name="Calibri")
    _field(cp, "SEQ Figure \\* ARABIC", size=9, cached=str(number), italic=True, color=CAPTION_BLUE)
    _font(cp.add_run(f": {caption}"), 9, italic=True, color=CAPTION_BLUE, name="Calibri")


def photo_grid(doc, photos, figs, frame, fit, single_centered=False):
    """photos: [(bytes, caption)].  Two per row; a new row is added only when there are more photos.
    single_centered: one photo alone goes in one centred cell (as the weather photo in the sample)."""
    if not photos:
        return
    if single_centered and len(photos) == 1:
        widths, center = [TEXT_W_TW // 2], True
    else:
        widths, center = [TEXT_W_TW // 2, TEXT_W_TW // 2], False
    t = _table(doc, widths, center=center, cell_mar=CELL_MAR_TW)
    per = len(widths)
    for start in range(0, len(photos), per):
        row = _add_row(t, widths)
        for ci in range(per):
            cell = row.cells[ci]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            if start + ci < len(photos):
                raw, cap = photos[start + ci]
                _photo_cell(cell, raw, cap, figs.next(), frame, fit, widths[ci] / 1440)
            else:
                cell.text = ""
    _spacer(doc, 6)


# ------------------------------------------------------------------ the report
def build_report(st, photos, materials, logo_bytes=None, frame="Portrait (3:4)", fit="crop"):
    """
    st        form state (report_data.default_state() layout)
    photos    {"activities": [[(bytes, caption), ...] per activity], "materials": [...], "machines": [...],
               "instructions": [...], "weather": [...]}
    materials the complete materials table: every earlier delivery followed by today's (report_data.merged_materials)
    Returns the .docx as bytes.
    """
    frame_in = FRAMES.get(frame, FRAMES["Portrait (3:4)"])
    figs = Figures()
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Emu(7560310), Emu(10692130)          # A4
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Inches(1)

    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = FONT, Pt(12)
    normal.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.158
    doc.core_properties.title = "Daily Site Report"
    doc.core_properties.author = st["cover"].get("contractor", "") or "Site report"

    cv = st["cover"]
    d = st["date"]

    # ------------------------------------------------ cover page
    def cover(text="", size=18, align=C, page_break_before=False):
        p = doc.add_paragraph()
        _fmt(p, align, 0, 0, line=COVER_LINE_SPACING)
        if text:
            _font(p.add_run(text), size, True, name=COVER_FONT)
        return p

    cover(f"DAY {st['day_no']}{cv['title_suffix']}", 16)

    dd, suf, my = rd.cover_date_parts(d)
    p = cover(size=18)
    if st.get("show_weekday"):
        _font(p.add_run(d.strftime("%A").upper() + ", "), 18, True, name=COVER_FONT)
    _font(p.add_run(dd), 18, True, name=COVER_FONT)
    _font(p.add_run(suf), 18, True, name=COVER_FONT, sup=True)
    _font(p.add_run(" " + my), 18, True, name=COVER_FONT)
    _border_bottom(p)

    cover("BY", 18)
    cover(cv["contractor"], 20)
    lp = cover()
    if logo_bytes:
        _fmt(lp, C, 6, 6, line=1.0)
        lp.add_run().add_picture(io.BytesIO(logo_bytes), width=Inches(2.3))
    cover("FOR", 20)
    cover(cv["project"], 18)
    cover(cv["location"], 18)
    cover("BY", 18)
    cover(cv["client"], 18)
    cover(cv["client_address"], 18)

    # ------------------------------------------------ introduction
    acts = [a for a in st["activities"] if (a.get("title") or "").strip()]
    _heading(doc, "INTRODUCTION:", before=0, page_break_before=True)
    _para(doc, "The day’s activities;", after=4)
    if acts:
        for a in acts:
            p = doc.add_paragraph(style="List Bullet")
            _fmt(p, L, 0, 2, line=1.0)
            _font(p.add_run(a["title"].strip()), 12)
    else:
        _para(doc, "None.", after=4)

    # ------------------------------------------------ numbered activities
    act_photos = photos.get("activities", [])
    for i, a in enumerate(acts):
        p = _para(doc, before=12, after=4, keep_next=True, page_break_before=(i == 0))
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.first_line_indent = Inches(-0.25)
        p.paragraph_format.tab_stops.add_tab_stop(Inches(0.25), WD_TAB_ALIGNMENT.LEFT)
        _font(p.add_run(f"{i + 1}.\t"), 12, bold=True)
        _font(p.add_run(a["title"].strip().upper()), 12, bold=True, underline=True)
        idx = a.get("_index", i)
        grp = act_photos[idx] if idx < len(act_photos) else []
        _lines(doc, a.get("desc", ""), after=6, keep_last=bool(grp))
        photo_grid(doc, grp, figs, frame_in, fit)

    # ------------------------------------------------ summary
    _heading(doc, "SUMMARY OF TODAY’S ACTIVITIES:", before=14)
    if acts:
        for a in acts:
            p = doc.add_paragraph(style="List Bullet")
            _fmt(p, L, 0, 0, line=1.0)
            _font(p.add_run(a["title"].strip()), 12)
    else:
        _para(doc, "None.", after=0)

    # ------------------------------------------------ materials received
    _heading(doc, "MATERIALS RECEIVED", before=0, page_break_before=True)
    today_rows = [m for m in materials if m.get("src") == d.isoformat()]
    note = (st.get("materials_note") or "").strip()
    if note:
        _lines(doc, note, after=4)
    elif not today_rows and not photos.get("materials"):
        _para(doc, "No materials were received on site today.", after=4)
    photo_grid(doc, photos.get("materials", []), figs, frame_in, fit)

    widths = [1400, 1500, 1900, 1350, 1450, 1426]
    t = _table(doc, widths)
    hr = _add_row(t, widths, header=True)
    for c, h in zip(hr.cells, rd.MAT_LABELS):
        _cell_text(c, h, 10.5, True)
    groups = rd.group_dates(materials)
    for shown, e in groups:
        r = _add_row(t, widths)
        vals = [shown, e["material"], e["description"], e["quantity"], e["time"], e["remarks"]]
        for ci, (c, v) in enumerate(zip(r.cells, vals)):
            _cell_text(c, v, 11, bold=(ci == 0), valign=WD_ALIGN_VERTICAL.BOTTOM)
    if not groups:
        r = _add_row(t, widths)
        for c in r.cells:
            _cell_text(c, "", 11)
    _spacer(doc, 10)

    # ------------------------------------------------ workers
    workers = [w for w in st["workers"] if (w.get("category") or "").strip()]
    total = sum(int(w.get("number") or 0) for w in workers)
    _heading(doc, "Workers:", before=6)
    _para(doc, f"The total number of workers on site was {total}", after=6)
    ww = [4203, 3161]
    t = _table(doc, ww)
    hr = _add_row(t, ww, header=True)
    _cell_text(hr.cells[0], "WORKERS", 12, True)
    _cell_text(hr.cells[1], "NUMBER", 12, True)
    for w in workers:
        r = _add_row(t, ww)
        _cell_text(r.cells[0], w["category"].strip(), 12)
        _cell_text(r.cells[1], str(int(w.get("number") or 0)), 12)
    r = _add_row(t, ww)
    _cell_text(r.cells[0], "TOTAL", 12, True)
    _cell_text(r.cells[1], str(total), 12, True)
    _spacer(doc, 8)

    # ------------------------------------------------ machines, instructions, issues, weather, safety, incidents
    def block(title, text, photo_list, none_text="None", single=False, text_after_photos=False):
        _heading(doc, title, before=8)
        txt = (text or "").strip()
        if txt and not text_after_photos:
            _lines(doc, txt)
        photo_grid(doc, photo_list, figs, frame_in, fit, single_centered=single)
        if txt and text_after_photos:
            _lines(doc, txt)
        if not txt and not photo_list and none_text:
            _para(doc, none_text, after=0)

    block("Machines on site.", st.get("machines_text"), photos.get("machines", []))
    block("Site Instructions.", st.get("instructions_text"), photos.get("instructions", []))
    block("General site issues.", st.get("issues"), [], none_text="None")
    block("Weather.", st.get("weather_text"), photos.get("weather", []), none_text="", single=True,
          text_after_photos=True)
    block("Site safety.", st.get("safety"), [], none_text="")
    block("Accidents and Incidences.", st.get("incidents"), [], none_text="None.")

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def report_filename(st):
    return f"Day {st['day_no']} - Site report - {st['date'].strftime('%d-%m-%Y')}.docx"
