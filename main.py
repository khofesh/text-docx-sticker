#!/usr/bin/env python3
"""
make_stickers.py - print names onto a 3 x 4 sticker sheet, as a .docx

Usage
-----
    python make_stickers.py names.txt                  # -> names_stickers.docx
    python make_stickers.py names.txt -o out.docx
    python make_stickers.py --calibrate -o calib.docx  # outlines + numbers, print on plain paper first

names.txt: one name per line.
    - blank lines and lines starting with '#' are ignored
    - "Ahmad Fauzi | Kelas 5A" -> '|' forces a line break inside one sticker
    - long names are shrunk to fit and/or wrapped onto two lines automatically

Useful options
    --start 5       first sheet is partly used: begin at sticker #5 (row-major order)
    --copies 3      print every name 3 times
    --upper         UPPERCASE everything
    --max-size 24   biggest font size (pt);  --min-size 8 warns if a name needs to go below it
    --font "Calibri" --no-bold
    --page a4|a5|letter|sheet   paper size in the docx (default: sheet = exact sheet size)
    --offset-x 0.1 --offset-y -0.05   nudge everything (cm) after a test print
    --grid          draw label outlines (alignment testing)

Sheet geometry lives in SHEET below (cm). Measure your sheet and edit it once.
Requires: python-docx (pip install python-docx). Pillow is optional (more accurate font fitting).
"""
import argparse
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

try:
    from PIL import ImageFont
except ImportError:  # Pillow is optional
    ImageFont = None

# --------------------------------------------------------------------------
# Sheet geometry in cm. ESTIMATED from photos - verify with a ruler and edit!
# --------------------------------------------------------------------------
SHEET = dict(
    cols=3,
    rows=4,
    label_w=6.2,      # width of one sticker
    label_h=3.1,      # height of one sticker
    gap_x=0.25,       # horizontal gap between stickers
    gap_y=0.25,       # vertical gap between stickers
    margin_left=0.4,  # sheet edge -> first sticker
    margin_top=0.2,
    sheet_w=20.0,     # whole backing sheet
    sheet_h=13.6,
)
PADDING_CM = 0.2      # keep text this far from the sticker edge
LINE_FACTOR = 1.17    # line height / font size (Arial single spacing ~1.15)
WIDTH_SAFETY = 0.97   # Word's rendering vs. our measurement

PAGES = {  # (width, height) cm, landscape
    "a4": (29.7, 21.0),
    "a5": (21.0, 14.8),
    "letter": (27.94, 21.59),
}


# --------------------------------------------------------------------------
# Text measuring / font fitting
# --------------------------------------------------------------------------
class Measurer:
    """Width of text in em units, so size_pt = available_pt / width_em."""

    REF = 1000

    def __init__(self, bold, font_file=None):
        self.font = None
        self.bold = bold
        if ImageFont is None:
            return
        names = [font_file] if font_file else (
            ["arialbd.ttf", "Arial Bold.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf"]
            if bold else
            ["arial.ttf", "Arial.ttf", "LiberationSans-Regular.ttf", "DejaVuSans.ttf"]
        )
        for n in names:
            try:
                self.font = ImageFont.truetype(n, self.REF)
                break
            except OSError:
                continue

    def width_em(self, text):
        if self.font:
            return self.font.getlength(text) / self.REF
        return len(text) * (0.62 if self.bold else 0.57)  # rough fallback


def layouts(text):
    """Candidate line splits for one name."""
    if "|" in text:
        return [[p.strip() for p in text.split("|") if p.strip()]]
    out = [[text]]
    words = text.split()
    if len(words) >= 2:
        best = None
        for i in range(1, len(words)):
            a, b = " ".join(words[:i]), " ".join(words[i:])
            score = max(len(a), len(b))
            if best is None or score < best[0]:
                best = (score, [a, b])
        out.append(best[1])
    return out


def fit(text, m, max_pt, avail_w_pt, avail_h_pt):
    """Return (lines, size_pt) with the biggest font that fits."""
    results = []
    for lines in layouts(text):
        w_em = max(m.width_em(l) for l in lines) or 1
        size = min(max_pt,
                   avail_w_pt * WIDTH_SAFETY / w_em,
                   avail_h_pt / (len(lines) * LINE_FACTOR))
        results.append((lines, size))
    single = results[0]
    best = max(results, key=lambda r: r[1])
    # prefer one line unless wrapping makes the text clearly bigger
    if len(results) > 1 and best is not single and best[1] < single[1] * 1.25:
        best = single
    lines, size = best
    size = int(size * 2) / 2  # Word uses half-points
    return lines, size


# --------------------------------------------------------------------------
# docx helpers
# --------------------------------------------------------------------------
def twips(cm):
    return int(round(cm / 2.54 * 1440))


def tiny_paragraph(p):
    """Make a paragraph take (almost) no vertical space."""
    pf = p.paragraph_format
    pf.space_before = pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(1)
    pPr = p._p.get_or_add_pPr()
    rPr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "2")
    rPr.append(sz)
    pPr.append(rPr)


def set_table_props(table, total_w_cm):
    tblPr = table._tbl.tblPr
    for child in list(tblPr):
        tblPr.remove(child)
    w = OxmlElement("w:tblW")
    w.set(qn("w:w"), str(twips(total_w_cm)))
    w.set(qn("w:type"), "dxa")
    ind = OxmlElement("w:tblInd")
    ind.set(qn("w:w"), "0")
    ind.set(qn("w:type"), "dxa")
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    mar = OxmlElement("w:tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:w"), "0")
        e.set(qn("w:type"), "dxa")
        mar.append(e)
    look = OxmlElement("w:tblLook")
    look.set(qn("w:val"), "0000")
    for e in (w, ind, layout, mar, look):  # schema order
        tblPr.append(e)


def outline_cell(cell, color="888888", sz=4):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), color)
        borders.append(e)
    tcPr.append(borders)


def write_label(cell, lines, size_pt, font, bold):
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    for i, line in enumerate(lines):
        run = p.add_run(line)
        run.bold = bold
        run.font.size = Pt(size_pt)
        run.font.name = font
        rPr = run._r.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rFonts.set(qn(attr), font)
        if i < len(lines) - 1:
            run.add_break()


def build_table(doc, g, slots, font, bold, grid):
    """slots: list of (lines, size) or None, length cols*rows."""
    ncols, nrows = g["cols"], g["rows"]
    tcols, trows = ncols * 2 - 1, nrows * 2 - 1
    col_w = [g["label_w"] if c % 2 == 0 else g["gap_x"] for c in range(tcols)]
    row_h = [g["label_h"] if r % 2 == 0 else g["gap_y"] for r in range(trows)]

    table = doc.add_table(rows=trows, cols=tcols)
    table.autofit = False
    set_table_props(table, sum(col_w))
    for c, w in enumerate(col_w):
        table.columns[c].width = Cm(w)

    for r, row in enumerate(table.rows):
        row.height = Cm(row_h[r])
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        for c, cell in enumerate(row.cells):
            cell.width = Cm(col_w[c])
            is_label = (r % 2 == 0) and (c % 2 == 0)
            if is_label and grid:
                outline_cell(cell)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if not is_label:
                tiny_paragraph(cell.paragraphs[0])
                continue
            slot = slots[(r // 2) * ncols + (c // 2)]
            if slot:
                write_label(cell, slot[0], slot[1], font, bold)
            else:
                tiny_paragraph(cell.paragraphs[0])
    return table, sum(row_h)


def setup_section(doc, page_w, page_h, left, top):
    s = doc.sections[0]
    s.orientation = WD_ORIENT.LANDSCAPE if page_w > page_h else WD_ORIENT.PORTRAIT
    s.page_width, s.page_height = Cm(page_w), Cm(page_h)
    s.left_margin, s.top_margin = Cm(left), Cm(top)
    s.right_margin = s.bottom_margin = Cm(0)
    s.header_distance = s.footer_distance = Cm(0)


# --------------------------------------------------------------------------
# main
# --------------------------------------------------------------------------
def read_names(path, upper):
    names = []
    for raw in Path(path).read_text(encoding="utf-8-sig").splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        names.append(line.upper() if upper else line)
    return names


def main():
    ap = argparse.ArgumentParser(description="Names (txt) -> sticker sheet (docx)")
    ap.add_argument("input", nargs="?", help="text file, one name per line")
    ap.add_argument("-o", "--output")
    ap.add_argument("--start", type=int, default=1, help="first sticker to use on page 1 (1-12)")
    ap.add_argument("--copies", type=int, default=1)
    ap.add_argument("--upper", action="store_true")
    ap.add_argument("--font", default="Arial")
    ap.add_argument("--font-file", help="TTF path used only for measuring text width")
    ap.add_argument("--no-bold", action="store_true")
    ap.add_argument("--max-size", type=float, default=24)
    ap.add_argument("--min-size", type=float, default=8)
    ap.add_argument("--page", default="sheet", help="sheet | a4 | a5 | letter")
    ap.add_argument("--offset-x", type=float, default=0.0, help="cm, + moves right")
    ap.add_argument("--offset-y", type=float, default=0.0, help="cm, + moves down")
    ap.add_argument("--grid", action="store_true", help="draw sticker outlines")
    ap.add_argument("--calibrate", action="store_true", help="outline-only test page")
    for k, v in SHEET.items():
        ap.add_argument("--" + k.replace("_", "-"), type=type(v), default=v)
    a = ap.parse_args()

    g = {k: getattr(a, k) for k in SHEET}
    per_page = g["cols"] * g["rows"]
    bold = not a.no_bold

    if a.calibrate:
        names = [f"{i + 1}|{g['label_w']} x {g['label_h']} cm" for i in range(per_page)]
        a.grid, a.start, a.copies = True, 1, 1
        out_default = "calibration.docx"
    else:
        if not a.input:
            ap.error("input file required (or use --calibrate)")
        names = read_names(a.input, a.upper)
        out_default = str(Path(a.input).with_name(Path(a.input).stem + "_stickers.docx"))
    if not names:
        sys.exit("No names found in input.")
    if not 1 <= a.start <= per_page:
        ap.error(f"--start must be 1..{per_page}")
    names = [n for n in names for _ in range(a.copies)]
    out = a.output or out_default

    # --- fit text ---
    m = Measurer(bold, a.font_file)
    if m.font is None:
        print("note: no TrueType font found for measuring; using rough estimate "
              "(install Pillow / pass --font-file for better fitting)", file=sys.stderr)
    avail_w = (g["label_w"] - 2 * PADDING_CM) / 2.54 * 72
    avail_h = (g["label_h"] - 2 * PADDING_CM) / 2.54 * 72
    fitted, small = [], []
    for n in names:
        lines, size = fit(n, m, a.max_size, avail_w, avail_h)
        if size < a.min_size:
            small.append((n, size))
        fitted.append((lines, size))

    # --- paginate (blank slots before --start on page 1) ---
    slots = [None] * (a.start - 1) + fitted
    pages = [slots[i:i + per_page] for i in range(0, len(slots), per_page)]
    pages[-1] += [None] * (per_page - len(pages[-1]))

    # --- page geometry ---
    if a.page == "sheet":
        page_w, page_h = g["sheet_w"], g["sheet_h"]
    elif a.page in PAGES:
        page_w, page_h = PAGES[a.page]
    else:
        ap.error("--page must be sheet, a4, a5 or letter")
    left = g["margin_left"] + a.offset_x
    top = g["margin_top"] + a.offset_y
    if min(left, top) < 0:
        ap.error("offsets push the grid off the page")

    doc = Document()
    setup_section(doc, page_w, page_h, left, top)
    doc.styles["Normal"].font.name = a.font

    table_h = None
    for i, slot_page in enumerate(pages):
        _, table_h = build_table(doc, g, slot_page, a.font, bold, a.grid)
        if i < len(pages) - 1:
            doc.add_section(WD_SECTION.NEW_PAGE)   # tiny paragraph ending this page
            tiny_paragraph(doc.paragraphs[-1])
        else:
            tiny_paragraph(doc.add_paragraph())    # Word needs a paragraph after a table
    if top + table_h > page_h - 0.05:
        print(f"warning: grid ({top + table_h:.2f} cm) does not fit on the page "
              f"({page_h:.2f} cm); the sheet may spill onto an extra page", file=sys.stderr)

    doc.save(out)
    used = len(fitted)
    print(f"{used} sticker(s) on {len(pages)} page(s) -> {out}")
    for n, s in small:
        print(f"warning: '{n}' needed {s}pt (< {a.min_size}pt); consider '|' to split it", file=sys.stderr)


if __name__ == "__main__":
    main()
