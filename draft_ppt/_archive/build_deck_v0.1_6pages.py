# -*- coding: utf-8 -*-
"""SMMG3810 roadshow deck v0.1: six content slides, built in one pass.

Slides are in English; speaker notes are bilingual (EN script + CN guide).
Layout rules follow "PPT风格规范与交接说明.md" (13.333 x 7.5 in, white ground,
four muted colours, 30/21/18/14 pt, grey dashed slots).

    python build_deck.py            -> SMMG3810_roadshow_v0.1.pptx + self-check
"""
import os
import re
import sys

from lxml import etree
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

BASE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(BASE, "assets")
OUT = os.path.join(BASE, "SMMG3810_roadshow_v0.1.pptx")

# ---- palette: four muted colours + slot greys + white ---------------------
NAVY = RGBColor(0x24, 0x36, 0x4A)
RED = RGBColor(0x78, 0x3E, 0x42)
GOLD = RGBColor(0x74, 0x5C, 0x36)
GREEN = RGBColor(0x35, 0x54, 0x49)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SLOT_FILL = RGBColor(0xF1, 0xF2, 0xF3)
SLOT_LINE = RGBColor(0x73, 0x7B, 0x84)
SLOT_TEXT = RGBColor(0x46, 0x51, 0x5B)
INK = RGBColor(0x1A, 0x1A, 0x1A)      # speaker notes only, never on a slide

PALETTE = {"24364A", "783E42", "745C36", "355449", "FFFFFF",
           "F1F2F3", "737B84", "46515B"}

TOTAL_SLIDES = 6
SECONDS_PER_SLIDE = 55

_REC = []      # one Rec per text frame, for the Arial text-fit check
_KEEP = []     # proxies that must stay alive


class Rec(object):
    def __init__(self, w, h, label):
        self.w, self.h, self.label = w, h, label
        self.paras = []


class PRec(object):
    def __init__(self, p, spacing, before):
        self.p, self.spacing, self.before = p, spacing, before
        self.segs = []


class Txt(object):
    """Live text frame plus its fit record (text boxes and table cells)."""

    def __init__(self, shape, tf, w, h, label):
        self.shape, self.tf = shape, tf
        self.rec = Rec(w, h, label)
        _REC.append(self.rec)
        _KEEP.append(self)


_MARK = re.compile(r"(_\{[^}]*\}|\^\{[^}]*\})")


def plain(text):
    """'R_{hs}' -> 'Rhs' (for width checks and plain-text searches)."""
    return _MARK.sub(lambda m: m.group(0)[2:-1], text)


# ---- fonts -----------------------------------------------------------------
_FONTS = {}


def _font(size, bold):
    key = (int(round(size * 4)), bool(bold))
    if key not in _FONTS:
        _FONTS[key] = ImageFont.truetype(
            os.path.join("C:/Windows/Fonts", "arialbd.ttf" if bold else "arial.ttf"),
            key[0])
    return _FONTS[key]


def _w(text, size, bold):
    return _font(size, bold).getlength(text) / 4.0 / 72.0


def set_run_font(run_, size, color=NAVY, bold=False, latin="Arial",
                 ea="Microsoft YaHei"):
    f = run_.font
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = color
    f.name = latin
    rPr = run_._r.get_or_add_rPr()
    for tag, face in (("a:ea", ea), ("a:cs", latin)):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)


# ---- text helpers ----------------------------------------------------------
def add_text(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP, margins=(0, 0, 0, 0),
             name=None, label=None):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    tf.vertical_anchor = anchor
    if name:
        shape.name = name
    t = Txt(shape, tf, w - margins[0] - margins[1], h - margins[2] - margins[3],
            label or name or "")
    return t


def para(h, first=False, align=PP_ALIGN.LEFT, before=0, spacing=1.0):
    p = h.tf.paragraphs[0] if first else h.tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(before)
    p.space_after = Pt(0)
    p.line_spacing = spacing
    pr = PRec(p, spacing, before)
    h.rec.paras.append(pr)
    return pr


def run(pr, text, size=18, color=NAVY, bold=False):
    """'_{x}' marks a subscript, '^{x}' a superscript."""
    for seg in _MARK.split(text):
        if not seg:
            continue
        baseline = None
        if len(seg) > 3 and seg[1] == "{" and seg[-1] == "}":
            baseline = -25000 if seg[0] == "_" else 30000
            seg = seg[2:-1]
        r = pr.p.add_run()
        r.text = seg
        set_run_font(r, size, color, bold)
        if baseline is not None:
            r.font._rPr.set("baseline", str(baseline))
    pr.segs.append((plain(text), size, bold))


# ---- shape helpers ---------------------------------------------------------
def add_rect(slide, x, y, w, h, fill=WHITE, line=NAVY, line_w=0.75, dash=None,
             name=None):
    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(line_w)
        if dash is not None:
            sp.line.dash_style = dash
    sp.shadow.inherit = False
    if name:
        sp.name = name
    return sp


def add_rule(slide, x, y, w, color=NAVY, name=None, h=0.018):
    return add_rect(slide, x, y, w, h, fill=color, line=None, name=name)


def add_arrow(slide, x, y, w, h, color=NAVY, name=None):
    sp = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = color
    sp.line.fill.background()
    sp.shadow.inherit = False
    if name:
        sp.name = name
    return sp


def add_picture_fit(slide, path, bx, by, bw, bh, name):
    """Insert a picture undistorted, centred in the box, with no cropping."""
    iw, ih = Image.open(path).size
    s = min(bw / iw, bh / ih)
    w, h = iw * s, ih * s
    pic = slide.shapes.add_picture(path, Inches(bx + (bw - w) / 2),
                                   Inches(by + (bh - h) / 2), Inches(w), Inches(h))
    pic.name = name
    return pic


def add_slot(slide, x, y, w, h, name, main, helper=None):
    """Grey dashed placeholder; the shape name is the slot ID."""
    add_rect(slide, x, y, w, h, fill=SLOT_FILL, line=SLOT_LINE, line_w=1.0,
             dash=MSO_LINE_DASH_STYLE.DASH, name=name)
    t = add_text(slide, x + 0.16, y + 0.10, w - 0.32, h - 0.20,
                 anchor=MSO_ANCHOR.MIDDLE, name=name + "_text", label=name)
    pr = para(t, first=True, spacing=1.0)
    run(pr, main, 18, SLOT_TEXT)
    if helper:
        pr = para(t, before=6, spacing=1.0)
        run(pr, helper, 14, SLOT_TEXT)
    tag = add_text(slide, x + w - 1.16, y + 0.05, 1.00, 0.22, name=name + "_tag")
    pr = para(tag, first=True, align=PP_ALIGN.RIGHT)
    run(pr, name, 10, SLOT_TEXT)


def box(slide, x, y, w, h, name):
    return add_rect(slide, x, y, w, h, fill=WHITE, line=NAVY, line_w=0.75,
                    name=name)


def heading(slide, x, y, w, text, size=21, h=0.42, name=None, tail=None):
    t = add_text(slide, x, y, w, h, anchor=MSO_ANCHOR.MIDDLE, name=name,
                 label=name or text)
    pr = para(t, first=True, spacing=1.0)
    run(pr, text, size, NAVY, bold=True)
    if tail:
        run(pr, tail, 14, GREEN)
    return t


def bullets(slide, x, y, w, h, items, name=None, gap=6, size=18):
    """items: a str, or a (text, color, bold) tuple."""
    t = add_text(slide, x, y, w, h, name=name, label=name or "")
    for i, item in enumerate(items):
        text, color, bold = item if isinstance(item, tuple) else (item, NAVY, False)
        pr = para(t, first=(i == 0), before=(0 if i == 0 else gap), spacing=1.0)
        run(pr, text, size, color, bold)
    return t


def caption(slide, x, y, w, h, text, name):
    t = add_text(slide, x, y, w, h, name=name, label=name)
    pr = para(t, first=True, spacing=1.0)
    run(pr, text, 14, NAVY)
    return t


def number_card(slide, x, y, w, value, unit, cond_lines, name, color=NAVY):
    add_rule(slide, x, y, w, color, name=name + "_rule")
    t = add_text(slide, x, y + 0.07, w, 0.56, name=name + "_value", label=name)
    pr = para(t, first=True, spacing=0.95)
    run(pr, value, 32, color, bold=True)
    if unit:
        run(pr, unit, 18, color)
    t2 = add_text(slide, x, y + 0.64, w, 0.235 * len(cond_lines) + 0.04,
                  name=name + "_cond", label=name)
    for i, line in enumerate(cond_lines):
        pr = para(t2, first=(i == 0), spacing=1.0)
        run(pr, line, 14, NAVY)
    return t2


# ---- table helpers ---------------------------------------------------------
LINE = (NAVY, 0.75, None)
THICK = (NAVY, 1.25, None)
DASH = (SLOT_LINE, 1.0, "dash")


def add_table(slide, x, y, col_w, row_h, name):
    gf = slide.shapes.add_table(len(row_h), len(col_w), Inches(x), Inches(y),
                                Inches(sum(col_w)), Inches(sum(row_h)))
    gf.name = name
    tbl = gf.table
    tbl.first_row = False
    tbl.horz_banding = False
    for i, w in enumerate(col_w):
        tbl.columns[i].width = Inches(w)
    for i, h in enumerate(row_h):
        tbl.rows[i].height = Inches(h)
    return gf


def cell_borders(cell, spec):
    """spec: {'L': (color, pt, dash) | None, ...}; schema order L, R, T, B."""
    tcPr = cell._tc.get_or_add_tcPr()
    for e in "LRTB":
        for el in tcPr.findall(qn("a:ln" + e)):
            tcPr.remove(el)
    for i, e in enumerate("LRTB"):
        ln = etree.Element(qn("a:ln" + e))
        s = spec.get(e)
        if s is None:
            etree.SubElement(ln, qn("a:noFill"))
        else:
            color, width_pt, dash = s
            ln.set("w", str(int(round(width_pt * 12700))))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            ln.set("algn", "ctr")
            fill = etree.SubElement(ln, qn("a:solidFill"))
            clr = etree.SubElement(fill, qn("a:srgbClr"))
            clr.set("val", str(color))
            if dash:
                d = etree.SubElement(ln, qn("a:prstDash"))
                d.set("val", dash)
        tcPr.insert(i, ln)


def fill_cell(gf, r, c, blocks, align=PP_ALIGN.LEFT, slot=False, borders=None,
              size=18, color=NAVY, bold=False, margins=(0.08, 0.08, 0.03, 0.03)):
    """blocks: list of paragraphs; a paragraph is a str or a list of (text, kw)."""
    cell = gf.table.cell(r, c)
    cell.fill.solid()
    cell.fill.fore_color.rgb = SLOT_FILL if slot else WHITE
    cell.margin_left = Inches(margins[0])
    cell.margin_right = Inches(margins[1])
    cell.margin_top = Inches(margins[2])
    cell.margin_bottom = Inches(margins[3])
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    h = Txt(None, tf,
            gf.table.columns[c].width / 914400.0 - margins[0] - margins[1],
            gf.table.rows[r].height / 914400.0 - margins[2] - margins[3],
            "%s[%d,%d]" % (gf.name, r, c))
    if isinstance(blocks, str):
        blocks = [blocks]
    for i, blk in enumerate(blocks):
        pr = para(h, first=(i == 0), align=align, before=(0 if i == 0 else 2),
                  spacing=1.0)
        for text, kw in ([(blk, {})] if isinstance(blk, str) else blk):
            run(pr, text, kw.get("size", size), kw.get("color", color),
                kw.get("bold", bold))
    if slot:
        spec = {e: DASH for e in "LRTB"}
        spec.update(borders or {})
    else:
        spec = borders or {}
    cell_borders(cell, spec)
    return h


# ---- deck frame ------------------------------------------------------------
def frame_deck(prs):
    prs.slide_width = Emu(12192000)
    prs.slide_height = Emu(6858000)
    prs.core_properties.title = "SMMG3810 Final Roadshow v0.1"
    prs.core_properties.author = "SMMG3810 team"


def add_slide(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = WHITE
    return s


def add_header(slide, title, title_size=30):
    t = add_text(slide, 0.55, 0.38, 12.23, 0.58, anchor=MSO_ANCHOR.MIDDLE,
                 name="Title", label="TITLE")
    pr = para(t, first=True, spacing=0.95)
    run(pr, title, title_size, NAVY, bold=True)
    add_rule(slide, 0.55, 1.04, 12.23, NAVY, name="TitleRule", h=0.02)


def add_footer(slide, evidence, page_no):
    t = add_text(slide, 0.55, 6.87, 10.00, 0.31, anchor=MSO_ANCHOR.MIDDLE,
                 name="FooterEvidence", label="footer")
    pr = para(t, first=True, spacing=1.0)
    run(pr, evidence, 10, GREEN)
    t2 = add_text(slide, 10.70, 6.87, 2.08, 0.31, anchor=MSO_ANCHOR.MIDDLE,
                  name="FooterPage")
    pr = para(t2, first=True, align=PP_ALIGN.RIGHT, spacing=1.0)
    run(pr, "%d / %d" % (page_no, TOTAL_SLIDES), 10, NAVY)


def set_notes(slide, lines):
    tf = slide.notes_slide.notes_text_frame
    first = tf.paragraphs[0]
    for r in list(first.runs):
        r._r.getparent().remove(r._r)
    for i, (text, bold) in enumerate(lines):
        p = first if i == 0 else tf.add_paragraph()
        r = p.add_run()
        r.text = text
        set_run_font(r, 12, INK, bold)
        p.space_after = Pt(4)


# ===========================================================================
# P1 - the final design and its headline number (Speaker A)
# ===========================================================================
def build_p1(prs):
    s = add_slide(prs)
    add_header(s, "The final design predicts 129.4 °C at 65 W", 34)
    add_footer(s, "Sources: report §1 (geometry, CAD values); §3.1 (65 W result, L1 CHT, fine mesh)", 1)

    pic = add_picture_fit(s, os.path.join(ASSETS, "p1_cad_left.png"),
                          0.55, 1.22, 6.50, 4.74, "P1_CAD")
    caption(s, 0.55, 6.02, 6.50, 0.70,
            "Figure 1(a). Final geometry (v2) in the 40×40×40 mm envelope. "
            "Source: team CAD render, report Fig. 1a.", "P1_Caption")

    RX, RW = 7.35, 5.43
    box(s, RX, 1.22, RW, 3.02, "P1_ResultBox")
    heading(s, RX + 0.12, 1.28, RW - 0.24, "Result at 65 W",
            tail="   L1 CHT, fine mesh")
    rows = [
        ("1.606", " K/W", "Heat-sink body R_{hs}", "(T_{base,avg} − T_{amb}) / 65 W", NAVY),
        ("402.55", " K", "T_{base,avg} = 129.4 °C", "base average, not the CPU", NAVY),
        ("+34.4", " K", "above the 95 °C limit", "1.49× the 1.077 K/W target", RED),
    ]
    for i, (val, unit, lab, sub, col) in enumerate(rows):
        ry = 1.80 + i * 0.80
        add_rule(s, RX + 0.12, ry, RW - 0.24, NAVY, name="P1_Rule%d" % (i + 1), h=0.012)
        t = add_text(s, RX + 0.12, ry + 0.07, 2.30, 0.56, name="P1_Val%d" % (i + 1), label="P1 value")
        pr = para(t, first=True, spacing=0.95)
        run(pr, val, 32, col, bold=True)
        run(pr, unit, 18, col)
        t = add_text(s, RX + 2.52, ry + 0.05, 2.79, 0.34, name="P1_Lab%d" % (i + 1), label="P1 label")
        pr = para(t, first=True, spacing=1.0)
        run(pr, lab, 18, col, bold=(col == RED))
        t = add_text(s, RX + 2.52, ry + 0.38, 2.79, 0.30, name="P1_Sub%d" % (i + 1), label="P1 sub")
        pr = para(t, first=True, spacing=1.0)
        run(pr, sub, 14, NAVY)

    box(s, RX, 4.36, RW, 2.34, "P1_DesignBox")
    heading(s, RX + 0.12, 4.42, RW - 0.24, "Geometry and mass (CAD)")
    t = add_text(s, RX + 0.12, 4.92, RW - 0.24, 1.74, name="P1_DesignLines", label="P1 design lines")
    lines = [
        [("13 fins, 1.0 × 40 × 26 mm, pitch 3.167 mm", 18, NAVY, False)],
        [("Base 2 + fins 26 + land 2 mm = 30 mm high", 18, NAVY, False)],
        [("Land ring with a 36 × 36 mm top inlet", 18, NAVY, False)],
        [("CAD mass 138.6 g → ", 18, NAVY, False), ("ρ_{rel} = 0.271", 18, NAVY, True)],
        [("ρ_{rel} = mass / 512 g; 512 g = solid 40 × 40 × 40 mm", 14, GOLD, False)],
    ]
    for i, segs in enumerate(lines):
        pr = para(t, first=(i == 0), before=(0 if i == 0 else 5), spacing=1.0)
        for text, size, color, bold in segs:
            run(pr, text, size, color, bold)
    set_notes(s, NOTES[1])
    return s


# ===========================================================================
# P2 - frozen before simulation; what is still open (Speaker A)
# ===========================================================================
def build_p2(prs):
    s = add_slide(prs)
    add_header(s, "Frozen before simulation: COMSOL only checked it")
    add_footer(s, "Sources: report §3.3 (design fixed before fabrication; 1D 1.530 vs L1 1.606 K/W); §5 (no AM-specific features)", 2)

    SW, SY, SH = 3.78, 1.22, 1.72
    steps = [
        (0.55, "1D estimate", "R_{hs} = 1.530 K/W",
         "1D estimate; fixed mass flow 0.00370 kg/s, h = 50"),
        (4.78, "Design freeze", "v2 geometry fixed",
         "13 fins, 3.167 mm pitch, 138.6 g — set before fabrication"),
        (9.00, "COMSOL check", "R_{hs} = 1.606 K/W",
         "L1 CHT, 65 W, fine mesh — within 5% of the 1D value"),
    ]
    for i, (x, head, val, sub) in enumerate(steps):
        box(s, x, SY, SW, SH, "P2_Step%d" % (i + 1))
        heading(s, x + 0.17, SY + 0.12, SW - 0.34, head)
        t = add_text(s, x + 0.17, SY + 0.60, SW - 0.34, 0.34, name="P2_Val%d" % (i + 1), label="P2 step value")
        pr = para(t, first=True, spacing=1.0)
        run(pr, val, 18, NAVY, bold=True)
        t = add_text(s, x + 0.17, SY + 0.98, SW - 0.34, 0.62, name="P2_Sub%d" % (i + 1), label="P2 step sub")
        pr = para(t, first=True, spacing=1.0)
        run(pr, sub, 14, NAVY)
    add_arrow(s, 4.40, SY + 0.75, 0.31, 0.22, name="P2_Arrow1")
    add_arrow(s, 8.63, SY + 0.75, 0.31, 0.22, name="P2_Arrow2")

    LY, LH = 3.16, 3.54
    box(s, 0.55, LY, SW, LH, "P2_AMBox")
    heading(s, 0.72, LY + 0.12, SW - 0.34, "AM-specific features")
    bullets(s, 0.72, LY + 0.62, SW - 0.34, LH - 0.76, [
        ("None in the printed part", RED, True),
        "No TPMS, lattice, curved or graded fins",
        "Straight fins and land serve the fan seat and powder removal",
        "Priority: manufacturability, meshing, mass",
    ], name="P2_AMItems")
    add_slot(s, 4.78, LY, SW, LH, "S-AM",
             "Pending: AM candidate, compared under the same conditions",
             "Geometry, function, R_{hs} and mass at the same power, inlet and mesh. "
             "Not a built feature until verified.")
    add_slot(s, 9.00, LY, SW, LH, "S-SWEEP",
             "Pending: which decision a variant or sweep changed",
             "Two comparable variants or one sweep; label the model (1D or CHT) "
             "and the decision it changed.")
    set_notes(s, NOTES[2])
    return s


# ===========================================================================
# P3 - model boundaries and the three-mesh check (Speaker B)
# ===========================================================================
def build_p3(prs):
    s = add_slide(prs)
    add_header(s, "Mesh check: 5.27% and 4.42% between levels, not 2%")
    add_footer(s, "Sources: report §2.1 (L1 boundaries, 7.46 CFM); §2.3 and Table 2 (three meshes, 88 W); §3.1 (power check)", 3)

    box(s, 0.55, 1.22, 5.45, 3.46, "P3_BoundBox")
    heading(s, 0.72, 1.30, 5.11, "L1 model boundaries (CHT)")
    bullets(s, 0.72, 1.82, 5.11, 2.78, [
        "65 W on the 40 × 40 mm contact face",
        "Inlet: 40 × 40 mm face above the sink, 2.2 m/s, 25 °C",
        "Four side faces at 0 Pa; steady state; gravity off",
        "7.46 CFM ≈ 19% of the rated 40 CFM: a through-sink check, not the 92 mm fan condition",
    ], name="P3_BoundItems", gap=8)

    TX, TW = 6.25, 6.53
    heading(s, TX, 1.22, TW, "Three-mesh check (CHT)")
    cols = [1.60, 1.60, 1.20, 1.03, 1.10]
    gf = add_table(s, TX, 1.72, cols, [0.54, 0.46, 0.46, 0.46], "P3_MeshTable")
    heads = ["Mesh (88 W)", "Elements", "Min. quality", "R_{hs} (K/W)", "T_{base,avg} (K)"]
    for c, text in enumerate(heads):
        fill_cell(gf, 0, c, text, align=PP_ALIGN.LEFT if c == 0 else PP_ALIGN.RIGHT,
                  size=14, borders={"T": THICK, "B": LINE}, margins=(0.05, 0.05, 0.03, 0.03))
    data = [
        ("Coarse", "319,600", "0.0463", "1.4268", "423.71"),
        ("Medium", "1,029,017", "0.0579", "1.5061", "430.69"),
        ("Fine (used)", "4,851,517", "0.0819", "1.5757", "436.81"),
    ]
    for r, row in enumerate(data, 1):
        last = (r == 3)
        for c, text in enumerate(row):
            fill_cell(gf, r, c, text, align=PP_ALIGN.LEFT if c == 0 else PP_ALIGN.RIGHT,
                      bold=last, borders={"B": THICK if last else None},
                      margins=(0.05, 0.05, 0.03, 0.03))
    t = add_text(s, TX, 3.76, TW, 0.62, name="P3_MeshNote", label="P3 mesh note")
    pr = para(t, first=True, spacing=1.0)
    run(pr, "Adjacent levels: +5.27% (coarse→medium), +4.42% (medium→fine) — ", 18, NAVY)
    run(pr, "above the 2% criterion", 18, RED, bold=True)

    BY, BH = 4.86, 1.84
    box(s, 0.55, BY, 5.45, BH, "P3_PowerBox")
    heading(s, 0.72, BY + 0.08, 5.11, "Power check, same fine mesh")
    t = add_text(s, 0.72, BY + 0.56, 5.11, 1.20, name="P3_PowerText", label="P3 power text")
    pr = para(t, first=True, spacing=1.0)
    run(pr, "R_{hs} 1.606 K/W at 65 W vs 1.5757 K/W at 88 W — 1.9% apart", 18, NAVY)
    pr = para(t, before=5, spacing=1.0)
    run(pr, "Steady-state R_{hs} should not depend on power; the 1.9% gap is declared as model error (§3.1)", 14, NAVY)
    add_slot(s, TX, BY, TW, BH, "S-H",
             "Pending: standalone h check at h = 30 / 50 / 80 W/(m²·K) — not yet run",
             "Separate solid-conduction model; h on air-exposed fin and land surfaces, "
             "never the contact face. Held so far: a 1D h-trend only, "
             "2.07 / 1.53 / 1.19 K/W (1D estimate).")
    set_notes(s, NOTES[3])
    return s


# ===========================================================================
# P4 - the 65 W result and why it exceeds (Speaker B)
# ===========================================================================
def build_p4(prs):
    s = add_slide(prs)
    add_header(s, "129.4 °C at 65 W — 34.4 K over the throttle limit")
    add_footer(s, "Sources: report §3.1 (65 W and 88 W results, L1 CHT, fine mesh); §2.2 (inlet area ratio); §3.3 (bottleneck)", 4)

    pic = add_picture_fit(s, os.path.join(ASSETS, "p4_temp_a.png"),
                          0.55, 1.22, 5.45, 4.94, "P4_TempField")
    caption(s, 0.55, 6.22, 5.45, 0.48,
            "Figure 4(a). Surface temperature, 65 W, fine mesh (CHT); colour scale in K. "
            "COMSOL result plot, unmodified.", "P4_Caption")

    RX, RW = 6.55, 6.23
    widths = [2.35, 1.86, 1.86]
    cards = [
        ("1.606", " K/W", ["R_{hs}, heat-sink body", "L1 CHT, 65 W, fine mesh"]),
        ("402.55", " K", ["T_{base,avg}", "= 129.4 °C", "T_{max} 405.28 K"]),
        ("436.81", " K", ["88 W margin case", "same fine mesh", "163.7 °C"]),
    ]
    cx = RX
    for i, (val, unit, cond) in enumerate(cards):
        number_card(s, cx, 1.22, widths[i], val, unit, cond, "P4_Card%d" % (i + 1),
                    color=RED if i == 0 else NAVY)
        cx += widths[i] + 0.08
    heading(s, RX, 2.66, RW, "Why it exceeds the limit")
    bullets(s, RX, 3.14, RW, 1.62, [
        "Conduction-limited: 316L k = 16 W/(m·K), about a tenth of copper; more flow or fin area gives limited return",
        "Inlet-limited: net top opening ≈ 900 mm², 10.6% of the fan face — an area ratio, not a flow ratio",
    ], name="P4_Why", gap=8)
    t = add_text(s, RX, 4.84, RW, 0.62, name="P4_Scope", label="P4 scope")
    pr = para(t, first=True, spacing=1.0)
    run(pr, "The 92 mm fan case was not run; this verdict covers the modelled through-sink condition only.", 18, NAVY, bold=True)
    add_slot(s, RX, 5.54, RW, 1.16, "S-FAN",
             "Pending: through-fin flow fraction with the 92 × 92 mm fan face",
             "Flow-only model on a 92 × 92 mm domain at 2.2 m/s.")
    set_notes(s, NOTES[4])
    return s


# ===========================================================================
# P5 - L-PBF choices and known deviations (Speaker C)
# ===========================================================================
def build_p5(prs):
    s = add_slide(prs)
    add_header(s, "L-PBF build and three known deviations")
    add_footer(s, "Sources: report §4 and Table 4 (parameters, orientation, E); §5 and Table 5 (deviations); print record", 5)

    heading(s, 0.55, 1.22, 6.05, "L-PBF choices (print record)")
    gf = add_table(s, 0.55, 1.72, [3.30, 2.75], [0.50] + [0.42] * 5, "P5_ParamTable")
    fill_cell(gf, 0, 0, "Parameter", size=14, borders={"T": THICK, "B": LINE})
    fill_cell(gf, 0, 1, "Value", size=14, borders={"T": THICK, "B": LINE})
    rows = [
        ("Laser power P", "200 W"),
        ("Scan speed v", "1000 mm/s"),
        ("Hatch spacing", "0.10 mm"),
        ("Layer thickness", "30 µm"),
        ("Powder", "316L, 15–53 µm"),
    ]
    for r, (k, v) in enumerate(rows, 1):
        last = (r == 5)
        fill_cell(gf, r, 0, k, borders={"B": THICK if last else None})
        fill_cell(gf, r, 1, v, borders={"B": THICK if last else None}, bold=True)
    t = add_text(s, 0.55, 4.48, 6.05, 2.10, name="P5_Orient", label="P5 orientation")
    pr = para(t, first=True, spacing=1.0)
    run(pr, "Base flat on the build platform; the 13 fins grow upright along z — self-supporting, no internal supports", 18, NAVY)
    pr = para(t, before=8, spacing=1.0)
    run(pr, "2 contour passes; stripe hatch rotated 67° between layers; chessboard base field", 18, NAVY)
    pr = para(t, before=8, spacing=1.0)
    run(pr, "Post-processing limited to light lapping of the contact face", 18, NAVY)

    RX, RW = 6.85, 5.93
    number_card(s, RX, 1.22, RW, "66.7", " J/mm³", [
        "Volumetric energy density E",
        "E = P / (v · t · h) = 200 / (1000 × 0.03 × 0.10)",
        "Lower-middle of the 316L literature window, E ≈ 60–100 J/mm³",
        "Line energy P / v = 0.20 J/mm; E alone does not prove build quality",
    ], "P5_CardE", color=GOLD)
    heading(s, RX, 2.94, RW, "Deviations of the printed part")
    bullets(s, RX, 3.42, RW, 1.96, [
        ("(i) About 20 land bridges of 2.167 mm — above the < 1 mm overhang rule of thumb; dross risk on the undersides", RED, False),
        ("(ii) Fin tips sit 2 mm below the land top; the 36 × 36 mm cavity faces the fan hub — dead-zone risk", RED, False),
    ], name="P5_Dev", gap=8)
    add_slot(s, RX, 5.48, RW, 1.22, "S-PART",
             "Pending: photo of the printed part and caliper dimensions",
             "CAD-to-part comparison — report Fig. 7 and Table 5 (iii).")
    set_notes(s, NOTES[5])
    return s


# ===========================================================================
# P6 - test-day metrics and the comparison plan (Speaker C)
# ===========================================================================
def build_p6(prs):
    s = add_slide(prs)
    add_header(s, "Test-day metrics: R_{eff} is measured, R_{hs} is not")
    add_footer(s, "Sources: report §1 and Table 1 (metric definitions); §6 and Table 6 (12-07 backfill); course guide §3 (test protocol)", 6)

    cols = [2.25, 3.75, 4.13, 2.10]
    rows_h = [0.60, 0.72, 0.80, 0.88, 0.72, 0.68]
    gf = add_table(s, 0.55, 1.22, cols, rows_h, "S-TEST")
    sub = {"size": 14}
    heads = ["Metric", "Definition", "Prediction / design value",
             ["Measured (12-07)", [("S-TEST", {"size": 10, "color": SLOT_TEXT})]]]
    for c, text in enumerate(heads):
        fill_cell(gf, 0, c, text, size=14, borders={"T": THICK, "B": LINE})

    def dash(r, note=None):
        blocks = ["—"] if note is None else ["—", [(note, sub)]]
        fill_cell(gf, r, 3, blocks, align=PP_ALIGN.CENTER, slot=True,
                  color=SLOT_TEXT, size=18)

    # row 1: R_hs (simulation metric, kept apart from R_eff)
    fill_cell(gf, 1, 0, ["R_{hs}", [("heat-sink body only", sub)]])
    fill_cell(gf, 1, 1, "(T_{base,avg} − T_{amb}) / P")
    fill_cell(gf, 1, 2, ["1.606 K/W → 402.55 K at 65 W",
                         [("L1 CHT, 65 W, fine mesh", {"size": 14, "color": GREEN})]])
    fill_cell(gf, 1, 3, "Not on the course data sheet", size=14)
    # row 2: R_eff (what the rig measures)
    fill_cell(gf, 2, 0, ["R_{eff}", [("whole mounted system", sub)]])
    fill_cell(gf, 2, 1, "(T_{CPU,avg} − T_{amb,avg}) / P_{CPU,avg}, final 60 s")
    fill_cell(gf, 2, 2, "Pending (S-REFF): 1.606 K/W plus a TIM and contact increment",
              slot=True, color=SLOT_TEXT)
    dash(2)
    # row 3: relative density
    fill_cell(gf, 3, 0, "ρ_{rel}")
    fill_cell(gf, 3, 1, ["m / 512 g", [("512 g = solid 316L, 40 × 40 × 40 mm", sub)]])
    fill_cell(gf, 3, 2, [[("0.271", {"bold": True})], [("CAD design value, 138.6 g", sub)]])
    dash(3, "weighing")
    # row 4: reference cooler
    fill_cell(gf, 4, 0, "ΔT_{ref}")
    fill_cell(gf, 4, 1, "Stock Al cooler, same platform, same day")
    fill_cell(gf, 4, 2, ["Reference", [("logged by the rig before and after the block", sub)]])
    dash(4)
    # row 5: figure of merit
    fill_cell(gf, 5, 0, "FoM", borders={"B": THICK})
    fill_cell(gf, 5, 1, "(ΔT_{ref} − ΔT_{eff}) / ρ_{rel}, with measured ρ_{rel}", borders={"B": THICK})
    fill_cell(gf, 5, 2, "Computed after the test", borders={"B": THICK})
    dash(5)

    t = add_text(s, 0.55, 5.80, 12.23, 0.80, name="P6_Protocol", label="P6 protocol")
    pr = para(t, first=True, spacing=1.0)
    run(pr, "Rig protocol: about 2 min to mount and baseline · 4 min at the fixed load, last 60 s scored · "
            "same CPU, board, BIOS, fan and grease for every team", 18, NAVY)
    set_notes(s, NOTES[6])
    return s


BUILDERS = [build_p1, build_p2, build_p3, build_p4, build_p5, build_p6]

# ===========================================================================
# Speaker notes: EN script (what to say) + CN guide (how to say it)
# ===========================================================================
NOTES = {
    1: [
        ("Speaker A  |  55 s  |  Slide 1 / 6", True),
        ("[EN script]", True),
        ("This is our final design: a straight-fin plate heat sink in 316L, built by laser powder bed fusion. "
         "It has thirteen fins, one millimetre thick and twenty-six millimetres tall, on a two-millimetre base, "
         "and a two-millimetre land ring on top with a thirty-six by thirty-six inlet. The fan sits on that ring. "
         "The part is thirty millimetres high and 138.6 grams as modelled. The headline number comes first. "
         "In the conjugate model at 65 watts, the heat-sink resistance is 1.606 kelvin per watt and the base "
         "averages 402.55 kelvin, which is 129.4 degrees Celsius. That is 34.4 kelvin above the 95-degree throttle limit.", False),
        ("[中文要点]", True),
        ("先报结论，再讲几何。13 片直鳍、2 mm 底座、带 36×36 进风口的顶圈，总高 30 mm。主数字 1.606 K/W、"
         "402.55 K（129.4 °C）必须带工况“L1 CHT、65 W、细网格”。129.4 °C 是基板平均温度，不是 CPU 温度。"
         "138.6 g 与 ρ_rel 0.271 是 CAD 设计值，不是称重值。", False),
        ("[工况 Conditions]", True),
        ("65 W total heat rate on the 40×40 mm contact face; inlet 25 °C at 2.2 m/s over a 40×40 mm face "
         "(7.46 CFM, about 19% of the rated 40 CFM); four side outlets at 0 Pa; steady state; gravity off; "
         "fine mesh 4,851,517 elements. 出处：报告 §1、§2.1、§3.1（提取文本 L11–13、L36、L67）。", False),
        ("[备答 Q&A]", True),
        ("Q: Why 13 fins with a land ring?  A: Frozen before fabrication from 1D estimates and a mass target (§3.3); "
         "the land gives the fan a flat seat and the 2.167 mm gaps allow powder removal.", False),
        ("Q: Is 129.4 °C the CPU temperature?  A: No. It is the average base temperature of the heat-sink model. "
         "The CPU runs hotter once the grease and contact are included; that is R_eff, slide 6.", False),
        ("[换页 Transition]", True),
        ("“How was this geometry fixed before any of these numbers existed? That is the next slide.” (A continues)", False),
    ],
    2: [
        ("Speaker A  |  55 s  |  Slide 2 / 6", True),
        ("[EN script]", True),
        ("The order matters. The geometry was frozen before fabrication, using one-dimensional estimates and a "
         "mass target. The 1D model gave 1.530 kelvin per watt. Only after that did COMSOL run, as an "
         "after-the-fact check on the frozen part: 1.606, within five percent. So simulation did not iterate "
         "this design, and we do not claim that it did. Two points on this page are still open. The printed part "
         "contains no additive-specific feature such as a lattice or graded fins. And we have not yet shown which "
         "decision a variant comparison changed. Both are marked pending, and we will state the outcome either way.", False),
        ("[中文要点]", True),
        ("顺序是重点：先用 1D 估算（1.530 K/W）和质量目标冻结 v2，COMSOL 事后同条件校核得 1.606 K/W，相差 5% 以内。"
         "不说“COMSOL 优化了设计”。主动说“成品没有 AM 专属特征”。右侧两个空槽（AM 候选、变体改变了哪个决定）"
         "补到就填，补不到就照实说未做。", False),
        ("[工况 Conditions]", True),
        ("1D：固定质量流 0.00370 kg/s、h = 50，仅作模型校核与趋势比较（1D estimate）。L1：CHT、65 W、细网格。"
         "出处：报告 §2.1（L36）、§3.3（L72）、§5（L115）。", False),
        ("[备答 Q&A]", True),
        ("Q: Why no AM feature?  A: This version prioritised manufacturability, meshing and the mass metric; curved "
         "or graded fins and local lattices are listed as future work (§5, §6). The part is not reprinted (one part per team).", False),
        ("Q: Did simulation change any decision?  A: Not COMSOL. The 1D estimates and the mass target fixed the fin "
         "count, pitch and mass before printing. A same-condition variant comparison has not been run.", False),
        ("Q: 1D 与 CHT 差多少？  A: 1.606 对 1.530 K/W，+5.0%；两者口径不同（1D 为固定质量流），只作同条件校核。", False),
        ("[换页 Transition]", True),
        ("“That is the design and how it was frozen. [Speaker B] takes you through the model and the result.” (A → B)", False),
    ],
    3: [
        ("Speaker B  |  55 s  |  Slide 3 / 6", True),
        ("[EN script]", True),
        ("This is the model behind those numbers. It is a conjugate heat transfer model: solid and fluid are solved "
         "together, so the heat transfer coefficient is an output, not an input. 65 watts go into the contact face. "
         "Air enters from a forty-millimetre square face above the sink at 2.2 metres per second and leaves through "
         "the four sides. That is about nineteen percent of the fan's rated flow, so it is a through-sink check, "
         "not the real fan condition. We ran three meshes. The resistance rises as the mesh gets finer, and adjacent "
         "levels differ by 5.27 and 4.42 percent. That is above our two percent criterion, so we do not claim mesh "
         "independence. The standalone check at three convection coefficients has not been run yet.", False),
        ("[中文要点]", True),
        ("先讲边界：65 W 接触面、40×40 入口 2.2 m/s（7.46 CFM，约为额定 40 CFM 的 19%，属过鳍校核而非 92 mm 风扇工况）、"
         "四侧 0 Pa、重力未开。网格表必须标 88 W；相邻差 5.27% / 4.42%，未达 2% 判据，不说“网格无关”。"
         "h 三档空槽：没跑就说没跑。", False),
        ("[工况 Conditions]", True),
        ("Mesh table: CHT, 88 W; coarse / medium / fine = 319,600 / 1,029,017 / 4,851,517 elements; minimum quality "
         "0.0463 / 0.0579 / 0.0819. Power check: 1.606 K/W at 65 W vs 1.5757 K/W at 88 W, 1.9% apart. "
         "出处：报告 §2.1、§2.3 与 Table 2、§3.1（L36、L40、L67）。", False),
        ("[备答 Q&A]", True),
        ("Q: Why not run h = 30 / 50 / 80?  A: That is a separate solid-conduction model and it has not been run. "
         "So far there is only a 1D h-trend, 2.07 / 1.53 / 1.19 K/W (1D estimate, §3.1), and it is not a substitute. "
         "Do not say “the instructor waived it” — there is no written waiver.", False),
        ("Q: Is the mesh adequate?  A: All three levels converged and minimum quality is above 0.04, but "
         "adjacent-level differences exceed 2%, so the fine mesh is adopted and the gap is declared.", False),
        ("Q: 4.41% 还是 4.42%？  A: 复算 (1.5757 − 1.5061) / 1.5757 = 4.42%；报告 §2.3 写 4.41%，需统一为 4.42%。", False),
        ("[换页 Transition]", True),
        ("“Given those boundaries, here is what the model predicts at 65 watts.” (B continues)", False),
    ],
    4: [
        ("Speaker B  |  55 s  |  Slide 4 / 6", True),
        ("[EN script]", True),
        ("Here is the result. The plot is the surface temperature at 65 watts on the fine mesh, taken directly from "
         "COMSOL. The base is hot and fairly uniform: 402.55 kelvin on average, 129.4 degrees Celsius, against a "
         "95-degree limit. The resistance is 1.606 kelvin per watt, about one and a half times the 1.077 we would "
         "need. At the 88-watt peak it reaches 436.81 kelvin. Two things limit it. 316L conducts about a tenth of "
         "copper, so the conduction path is the bottleneck. And the top opening is only about 900 square millimetres, "
         "10.6 percent of the fan face. That is an area ratio; the flow ratio is still pending, and so is the real "
         "92-millimetre fan case.", False),
        ("[中文要点]", True),
        ("主视觉是 COMSOL 原图（65 W、细网格），不裁切、不重着色。先报 402.55 K = 129.4 °C、超 95 °C 达 34.4 K，"
         "再报 88 W 余量 436.81 K（163.7 °C）。原因分两层：导热受限（k = 16 W/(m·K)，约为铜的十分之一）与"
         "进风受限（约 900 mm²，10.6% 是面积比，不是流量比）。必须说 92 mm 风扇算例未做，结论只限现有工况。", False),
        ("[工况 Conditions]", True),
        ("Surface plot: 65 W, fine mesh, CHT; colour scale in K (about 300 to 420). 88 W case: T_base,avg 436.81 K, "
         "R_hs 1.5757 K/W (fine mesh). 目标热阻 (95 − 25) / 65 = 1.077 K/W；1.606 / 1.077 = 1.49。"
         "出处：报告 §2.2（L38）、§3.1（L67–68）。", False),
        ("[备答 Q&A]", True),
        ("Q: Is 10.6% the flow ratio?  A: No. It is the net top inlet area over the fan face. The flow ratio needs a "
         "flow model on a 92×92 mm domain; it is marked pending.", False),
        ("Q: Is about 89% the measured bypass?  A: No. It is a geometric estimate that assumes top inlet only and a "
         "uniform face velocity.", False),
        ("Q: Would a finer mesh change the verdict?  A: Not run beyond the fine level. R_hs rose at each refinement, "
         "and the 65 W result is about 49% over the temperature-rise budget, far outside a mesh effect.", False),
        ("[换页 Transition]", True),
        ("“That is the prediction and its limits. [Speaker C] covers how the part was built and how we test it.” (B → C)", False),
    ],
    5: [
        ("Speaker C  |  55 s  |  Slide 5 / 6", True),
        ("[EN script]", True),
        ("The part was built by laser powder bed fusion in 316L powder, with the base flat on the platform and the "
         "fins growing upright, so no internal supports were needed. The recorded parameters are 200 watts, one "
         "metre per second scan speed, 0.1 millimetre hatch and 30-micron layers. That gives a volumetric energy "
         "density of 66.7 joules per cubic millimetre, in the lower-middle of the published window for 316L. Three "
         "deviations are known. The land ring bridges about twenty gaps of 2.167 millimetres, above the "
         "one-millimetre rule of thumb, so dross on the undersides. The fin tips sit two millimetres below the land, "
         "which leaves a dead zone under the fan hub. And the caliper comparison is still to be added.", False),
        ("[中文要点]", True),
        ("工艺参数来自打印记录：200 W、1000 mm/s、0.10 mm、30 µm；E = 66.7 J/mm³，在 316L 文献窗口 60–100 J/mm³ 的"
         "中下部，但 E 本身不证明打印质量。三条偏差照实说：约 20 处 2.167 mm 桥接超过 1 mm 经验值；"
         "鳍尖低于顶圈 2 mm，形成死区；卡尺与照片待补。", False),
        ("[工况 Conditions]", True),
        ("Orientation: base on the platform, fins along z (build direction), self-supporting; raft / edge supports at "
         "the base edges. Scan strategy: 2 contour passes, stripe hatch rotated 67° between layers, chessboard base "
         "field. Post-processing: light lapping of the contact face only. 出处：报告 §4 与 Table 4（L86–88）、"
         "§5 与 Table 5（L114、L122–130）。", False),
        ("[备答 Q&A]", True),
        ("Q: Does E = 66.7 J/mm³ prove good quality?  A: No. It only places the process point in the literature "
         "window; quality is judged from the part itself.", False),
        ("Q: Why keep bridges above 1 mm?  A: The land ring is the flat fan seat the course asks for; it spans the "
         "2.167 mm fin gaps and is declared as a print-risk point.", False),
        ("[换页 Transition]", True),
        ("“The part is built, so the last question is what the test rig will measure.” (C continues)", False),
    ],
    6: [
        ("Speaker C  |  55 s  |  Slide 6 / 6", True),
        ("[EN script]", True),
        ("Finally, what happens on test day. The rig runs a fixed load and scores the average of the final sixty "
         "seconds. From that we get the effective resistance of the whole mounted system, including the grease and "
         "the CPU, plus the relative density from weighing, the reference cooler's temperature rise, and the figure "
         "of merit. One caution: our 1.606 is the heat-sink body alone. It is not compared directly with the "
         "measured system number, and the two are never subtracted. The predicted system value adds a stated "
         "increment for grease and contact; that interval is still being finalised. Whatever the measurement gives, "
         "we will report the gap against this prediction and explain it. Thank you.", False),
        ("[中文要点]", True),
        ("课程台架测的是整机 R_eff（含硅脂、CPU、接触），取末 60 s 平均；ρ_rel 用称重除以 512 g；ΔT_ref 取同日"
         "原装铝散热器；FoM 测后计算。R_hs（本体）与 R_eff（整机）分两行，不相减、不互换。实测值今天没有，"
         "不预报结果；只承诺给出坦诚对照。", False),
        ("[工况 Conditions]", True),
        ("Protocol per course guide §3: about 2 min to mount and baseline, 4 min at the fixed load (last 60 s "
         "scored), 1 min to stop and swap; same CPU, board, BIOS (no overclock, no PBO), fan and grease. "
         "R_eff = (T_CPU,avg − T_amb,avg) / P_CPU,avg, where P_CPU is the measured package power, not the 65 W TDP. "
         "出处：报告 §1、§6 与 Table 6（L14、L133–146）；课程 §3（L124–142）。", False),
        ("[备答 Q&A]", True),
        ("Q: What do you predict for R_eff?  A: The basis is the L1 value 1.606 K/W plus a stated increment for "
         "grease and contact. The interval is not finalised today; we will state it before the test and compare "
         "against it.", False),
        ("Q: What mass do you expect?  A: 138.6 g is the CAD value. The scored ρ_rel uses the measured mass over "
         "512 g, filled on 12-07.", False),
        ("Q: Why is R_hs not measured?  A: The course data sheet reports R_eff, ρ_rel, ΔT_ref and FoM. R_hs is our "
         "simulation metric, cross-checked between L1, L2 and L3 (Table 1).", False),
        ("[换页 Transition]", True),
        ("Close. “Thank you — we are ready for questions.” Stay on this slide for Q&A.", False),
    ],
}


# ===========================================================================
# checks
# ===========================================================================
def _lines(pr, avail):
    tokens = []
    for text, size, bold in pr.segs:
        for tok in re.split(r"(\s+)", text):
            if tok:
                tokens.append((tok, size, bold))
    n, cur_w, ws = 1, 0.0, 0.0
    for tok, size, bold in tokens:
        w = _w(tok, size, bold)
        if tok.isspace():
            ws = w
            continue
        if cur_w and cur_w + ws + w > avail:
            n += 1
            cur_w = 0.0
        else:
            cur_w += ws
        ws = 0.0
        cur_w += w
    return n


def check_text_fit():
    bad = 0
    for rec in _REC:
        need = 0.0
        for pr in rec.paras:
            if not pr.segs:
                continue
            size = max(s for _, s, _ in pr.segs)
            need += pr.before / 72.0 + _lines(pr, rec.w) * size * 1.2 * pr.spacing / 72.0
        if need > rec.h + 0.02:
            bad += 1
            first = rec.paras[0].segs[0][0][:46] if rec.paras and rec.paras[0].segs else ""
            print("  TEXT-FIT  %-22s needs %.2f in, has %.2f in | %s"
                  % (rec.label or "-", need, rec.h, first))
    return bad


OLD_NUMBERS = ("1.6062", "4.41", "322 ", "127.4", "1.46", "400.57")
BANNED = ("waiv", "exempt", "optimi", "mesh-independent", "mesh independent",
          "meets the", "bypass", "89%")
SLOTS = {2: ("S-AM", "S-SWEEP"), 3: ("S-H",), 4: ("S-FAN",),
         5: ("S-PART",), 6: ("S-TEST", "S-REFF")}


def self_check(path):
    prs = Presentation(path)
    fail = []
    print("self-check: %d slides" % len(prs.slides))
    if len(prs.slides) != TOTAL_SLIDES:
        fail.append("slide count is %d, expected %d" % (len(prs.slides), TOTAL_SLIDES))
    total = 0
    per_speaker = {}
    for n, slide in enumerate(prs.slides, 1):
        parts = []      # one entry per shape; a table counts as one block
        for sh in slide.shapes:
            if getattr(sh, "has_table", False) and sh.has_table:
                parts.append("\n".join(" | ".join(c.text for c in row.cells)
                                       for row in sh.table.rows))
            elif sh.has_text_frame and sh.text_frame.text.strip():
                parts.append(sh.text_frame.text)
        flat = "\n".join(parts)
        low = flat.lower()
        for old in OLD_NUMBERS:
            if old in flat:
                fail.append("P%d contains old number %r" % (n, old))
        for word in BANNED:
            if word in low:
                fail.append("P%d contains banned phrase %r" % (n, word))
        for part in parts:
            if "1.5757" in part and "88 W" not in part:
                fail.append("P%d: 1.5757 without '88 W' in the same block: %s" % (n, part[:60]))
        names = " ".join(sh.name for sh in slide.shapes)
        for slot in SLOTS.get(n, ()):
            if slot not in names and slot not in flat:
                fail.append("P%d is missing slot %s" % (n, slot))
        for sh in slide.shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                crops = (sh.crop_left, sh.crop_right, sh.crop_top, sh.crop_bottom)
                if any(abs(c) > 1e-9 for c in crops):
                    fail.append("P%d picture %s is cropped: %s" % (n, sh.name, crops))
                print("  P%d picture %-14s %.2f x %.2f in, crop all zero" % (
                    n, sh.name, sh.width / 914400.0, sh.height / 914400.0))
        colours = sorted(set(el.get("val").upper() for el in
                             slide._element.xpath(".//a:srgbClr")))
        extra = [c for c in colours if c not in PALETTE]
        if extra:
            fail.append("P%d uses colours outside the palette: %s" % (n, extra))
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        if "Speaker" not in notes or "%d s" % SECONDS_PER_SLIDE not in notes:
            fail.append("P%d notes lack speaker or seconds" % n)
        who = notes.split("|")[0].strip().replace("Speaker ", "")
        per_speaker[who] = per_speaker.get(who, 0) + SECONDS_PER_SLIDE
        total += SECONDS_PER_SLIDE
        print("  P%d colours %s | notes %d chars" % (n, colours, len(notes)))
    print("timing: %d s total; per speaker %s" % (total, per_speaker))
    if total != 330 or sorted(per_speaker.values()) != [110] * 3:
        fail.append("timing is not 330 s split 110/110/110")
    if fail:
        print("FAILED (%d):" % len(fail))
        for f in fail:
            print("  - " + f)
    else:
        print("ALL CHECKS PASSED")
    return not fail


def main():
    prs = Presentation()
    frame_deck(prs)
    for builder in BUILDERS:
        builder(prs)
    prs.save(OUT)
    print("saved " + OUT)
    bad = check_text_fit()
    print("text-fit warnings: %d" % bad)
    ok = self_check(OUT)
    sys.exit(0 if (ok and bad == 0) else 1)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    main()
