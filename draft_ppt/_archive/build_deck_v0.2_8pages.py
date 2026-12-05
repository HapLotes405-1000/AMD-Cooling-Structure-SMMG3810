# -*- coding: utf-8 -*-
"""SMMG3810 roadshow deck v0.2: eight content slides, picture-led.

Slides are in English with short captions only; speaker notes are bilingual
(EN script + CN guide).  Layout rules follow "PPT风格规范与交接说明.md".
Figures come from make_figures.py / prep_images.py (assets/gen), the report
(assets) and the course guide (assets/course).

    python build_deck.py            -> SMMG3810_roadshow_v0.2.pptx + self-check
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
GEN = os.path.join(ASSETS, "gen")
COURSE = os.path.join(ASSETS, "course")
OUT = os.path.join(BASE, "SMMG3810_roadshow_v0.2.pptx")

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

TOTAL_SLIDES = 8
SECONDS = {1: 35, 2: 40, 3: 35, 4: 35, 5: 35, 6: 40, 7: 55, 8: 55}
SPEAKER = {1: "A", 2: "A", 3: "A", 4: "B", 5: "B", 6: "B", 7: "C", 8: "C"}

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
    """Live text frame plus its fit record (text boxes, cells, shapes)."""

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
    return Txt(shape, tf, w - margins[0] - margins[1], h - margins[2] - margins[3],
               label or name or "")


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


def statement(slide, x, y, w, h, text, name, color=NAVY, size=18):
    t = add_text(slide, x, y, w, h, name=name, label=name)
    pr = para(t, first=True, spacing=1.0)
    run(pr, text, size, color, bold=True)
    return t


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


def box(slide, x, y, w, h, name):
    return add_rect(slide, x, y, w, h, fill=WHITE, line=NAVY, line_w=0.75,
                    name=name)


def pic(slide, folder, name, bx, by, bw, bh, shape_name):
    """Insert a picture undistorted, centred in the box, with no cropping."""
    path = os.path.join(folder, name)
    iw, ih = Image.open(path).size
    s = min(bw / iw, bh / ih)
    w, h = iw * s, ih * s
    p = slide.shapes.add_picture(path, Inches(bx + (bw - w) / 2),
                                 Inches(by + (bh - h) / 2), Inches(w), Inches(h))
    p.name = shape_name
    return p


def caption(slide, x, y, w, h, text, name, color=NAVY):
    t = add_text(slide, x, y, w, h, name=name, label=name)
    pr = para(t, first=True, spacing=1.0)
    run(pr, text, 14, color)
    return t


def chip(slide, x, y, w, value, label, name, color=NAVY, h=0.72):
    """Small fact tile: rule, value, one-line label."""
    add_rule(slide, x, y, w, color, name=name + "_rule", h=0.014)
    t = add_text(slide, x, y + 0.06, w, 0.36, name=name + "_v", label=name)
    pr = para(t, first=True, spacing=0.95)
    run(pr, value, 20, color, bold=True)
    t2 = add_text(slide, x, y + 0.42, w, h - 0.44, name=name + "_l", label=name)
    pr = para(t2, first=True, spacing=1.0)
    run(pr, label, 14, NAVY)


def kpi_row(slide, x, y, w, h, value, label, color, name):
    box(slide, x, y, w, h, name)
    t = add_text(slide, x + 0.14, y + 0.05, 1.75, h - 0.10, anchor=MSO_ANCHOR.MIDDLE,
                 name=name + "_v", label=name)
    pr = para(t, first=True, spacing=0.95)
    run(pr, value, 32, color, bold=True)
    t2 = add_text(slide, x + 1.95, y + 0.05, w - 2.09, h - 0.10, anchor=MSO_ANCHOR.MIDDLE,
                  name=name + "_l", label=name)
    pr = para(t2, first=True, spacing=1.0)
    run(pr, label, 18, color, bold=(color == RED))


def chevron(slide, x, y, w, h, lines, name, adj=0.22):
    """Arrow-shaped process tile; adj sets the point depth as a fraction of h."""
    sp = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = NAVY
    sp.line.fill.background()
    sp.shadow.inherit = False
    sp.name = name
    sp.adjustments[0] = adj
    tf = sp.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = Inches(0.10)
    tf.margin_right = Inches(0.10)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    t = Txt(sp, tf, w - 2 * adj * h - 0.20, h - 0.04, name)
    for i, text in enumerate(lines):
        pr = para(t, first=(i == 0), align=PP_ALIGN.CENTER, spacing=1.0)
        run(pr, text, 14, WHITE, bold=True)
    return sp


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
    prs.core_properties.title = "SMMG3810 Final Roadshow v0.2"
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
    t = add_text(slide, 0.55, 6.87, 10.30, 0.31, anchor=MSO_ANCHOR.MIDDLE,
                 name="FooterEvidence", label="footer")
    pr = para(t, first=True, spacing=1.0)
    run(pr, evidence, 10, GREEN)
    t2 = add_text(slide, 10.70, 6.87, 2.08, 0.31, anchor=MSO_ANCHOR.MIDDLE,
                  name="FooterPage")
    pr = para(t2, first=True, align=PP_ALIGN.RIGHT, spacing=1.0)
    run(pr, "%d / %d" % (page_no, TOTAL_SLIDES), 10, NAVY)


def set_notes(slide, n):
    tf = slide.notes_slide.notes_text_frame
    first = tf.paragraphs[0]
    for r in list(first.runs):
        r._r.getparent().remove(r._r)
    head = "Speaker %s  |  %d s  |  Slide %d / %d" % (SPEAKER[n], SECONDS[n], n, TOTAL_SLIDES)
    for i, (text, bold) in enumerate([(head, True)] + NOTES[n]):
        p = first if i == 0 else tf.add_paragraph()
        r = p.add_run()
        r.text = text
        set_run_font(r, 12, INK, bold)
        p.space_after = Pt(4)


# ===========================================================================
# P1 - what we built (Speaker A)
# ===========================================================================
def build_p1(prs):
    s = add_slide(prs)
    add_header(s, "What we built: a 13-fin plate heat sink, 30 mm tall")
    add_footer(s, "Sources: course guide Fig. 3 (interface and flow path); report §1 (geometry, CAD values)", 1)

    pic(s, GEN, "course_fig3b.png", 0.55, 1.22, 4.85, 4.00, "P1_Brief")
    caption(s, 0.55, 5.30, 4.85, 0.50,
            "The brief: a 92 mm fan blows 25 °C air through a 40 × 40 × 40 mm region (course guide Fig. 3b).",
            "P1_CapBrief")
    pic(s, ASSETS, "cad_v2_iso.png", 5.70, 1.22, 7.08, 4.40, "P1_CAD")
    caption(s, 5.70, 5.66, 7.08, 0.28,
            "v2 as printed (CAD render): straight fins under a land ring", "P1_CapCAD")
    chips = [
        ("13 fins", "1.0 × 40 × 26 mm"),
        ("2.167 mm", "fin gaps, 3.167 pitch"),
        ("30 mm", "2 + 26 + 2, 40 mm box"),
        ("138.6 g", "CAD mass"),
        ("0.271", "ρ_{rel} = 138.6 / 512, CAD"),
    ]
    cw = (12.23 - 4 * 0.14) / 5
    for i, (v, l) in enumerate(chips):
        chip(s, 0.55 + i * (cw + 0.14), 6.00, cw, v, l, "P1_Chip%d" % (i + 1))
    set_notes(s, 1)
    return s


# ===========================================================================
# P2 - predicted performance (Speaker A)
# ===========================================================================
def build_p2(prs):
    s = add_slide(prs)
    add_header(s, "Predicted 129.4 °C at 65 W — 34.4 K over the limit")
    add_footer(s, "Sources: report §3.1 (65 W and 88 W results, L1 CHT, fine mesh); COMSOL result plot, report Fig. 4a", 2)

    pic(s, ASSETS, "p4_temp_a.png", 0.55, 1.22, 5.00, 4.55, "P2_TempField")
    caption(s, 0.55, 5.84, 5.00, 0.50,
            "Surface temperature at 65 W, fine mesh (CHT); colour scale in K. COMSOL plot, unmodified.",
            "P2_CapField")
    pic(s, GEN, "gauge.png", 5.85, 1.22, 6.93, 3.80, "P2_Gauge")
    caption(s, 5.85, 5.08, 6.93, 0.28,
            "Base average temperature and heat-sink resistance, L1 CHT on the fine mesh", "P2_CapGauge")
    statement(s, 5.85, 5.52, 6.93, 0.70,
              "The 92 mm fan case was not run — this verdict covers the modelled through-sink condition only.",
              "P2_Scope")
    set_notes(s, 2)
    return s


# ===========================================================================
# P3 - frozen before simulation; AM status (Speaker A)
# ===========================================================================
def build_p3(prs):
    s = add_slide(prs)
    add_header(s, "Frozen before simulation; no AM-specific feature")
    add_footer(s, "Sources: report §3.3 (design fixed before fabrication; 1D 1.530 vs L1 1.606 K/W), §5 (no AM-specific features); course guide Figs. 1–2", 3)

    steps = [
        ("1D estimate", "R_{hs} 1.530 K/W", "fixed mass flow"),
        ("Design freeze", "v2 fixed", "13 fins, 138.6 g"),
        ("L-PBF print", "one part", "base down, fins up"),
        ("COMSOL check", "R_{hs} 1.606 K/W", "after the fact, within 5%"),
    ]
    SW, SY, SH = (12.23 - 3 * 0.38) / 4, 1.22, 1.30
    for i, (head, val, sub) in enumerate(steps):
        x = 0.55 + i * (SW + 0.38)
        box(s, x, SY, SW, SH, "P3_Step%d" % (i + 1))
        t = add_text(s, x + 0.15, SY + 0.08, SW - 0.30, 0.26, name="P3_Head%d" % (i + 1), label="P3 head")
        pr = para(t, first=True, spacing=1.0)
        run(pr, head, 14, GREEN, bold=True)
        t = add_text(s, x + 0.15, SY + 0.37, SW - 0.30, 0.38, name="P3_Val%d" % (i + 1), label="P3 value")
        pr = para(t, first=True, spacing=1.0)
        run(pr, val, 20, NAVY, bold=True)
        t = add_text(s, x + 0.15, SY + 0.79, SW - 0.30, 0.44, name="P3_Sub%d" % (i + 1), label="P3 sub")
        pr = para(t, first=True, spacing=1.0)
        run(pr, sub, 14, NAVY)
        if i < 3:
            add_arrow(s, x + SW + 0.06, SY + 0.54, 0.26, 0.22, name="P3_Arrow%d" % (i + 1))

    PW = (12.23 - 0.60) / 3
    pics = [
        (COURSE, "p1_img1_Image26.jpg", "P3_AM1",
         "AM-specific sinks as the course shows them (course guide Fig. 1).", NAVY),
        (COURSE, "p1_img2_Image27.jpg", "P3_AM2",
         "Curved-fin sinks as printed (course guide Fig. 2).", NAVY),
        (GEN, "section_ours.png", "P3_Ours",
         "What we printed: straight fins and a land ring — no AM-specific feature.", RED),
    ]
    for i, (folder, name, shp, cap, col) in enumerate(pics):
        x = 0.55 + i * (PW + 0.30)
        pic(s, folder, name, x, 2.72, PW, 2.00, shp)
        caption(s, x, 4.78, PW, 0.50, cap, "P3_Cap%d" % (i + 1), color=col)

    SW2 = (12.23 - 0.34) / 2
    add_slot(s, 0.55, 5.50, SW2, 1.22, "S-AM",
             "Pending: an AM candidate checked under the same conditions",
             "Not a built feature until verified")
    add_slot(s, 0.55 + SW2 + 0.34, 5.50, SW2, 1.22, "S-SWEEP",
             "Pending: which decision a variant or sweep changed",
             "Two comparable variants or one sweep; label 1D or CHT")
    set_notes(s, 3)
    return s


# ===========================================================================
# P4 - the CHT model and its flow (Speaker B)
# ===========================================================================
def build_p4(prs):
    s = add_slide(prs)
    add_header(s, "Model: through-sink CHT at 19% of the rated flow")
    add_footer(s, "Sources: report §2.1 (L1 boundaries, 7.46 CFM), §3.2 (15.7 Pa and 17.2 Pa); report Fig. 5 redrawn", 4)

    pic(s, GEN, "domain.png", 0.55, 1.22, 6.05, 3.95, "P4_Domain")
    caption(s, 0.55, 5.24, 6.05, 0.50,
            "L1 model: 65 W on the contact face; 40 × 40 mm inlet at 2.2 m/s, 25\u00a0°C; four side outlets at 0 Pa.",
            "P4_CapDomain")
    pic(s, GEN, "dp.png", 6.70, 1.22, 6.08, 3.85, "P4_Dp")
    caption(s, 6.70, 5.12, 6.08, 0.52,
            "Pressure drop across the sink: 15.7 Pa (L1) and 17.2 Pa (41 × 41 mm case); the 40 CFM fan point is not modelled.",
            "P4_CapDp")
    cw = (6.05 - 2 * 0.14) / 3
    for i, (v, l) in enumerate([("2.2 m/s", "inlet, 40 × 40 mm"), ("7.46 CFM", "≈ 19% of 40 CFM"),
                                ("0 Pa", "four side outlets")]):
        chip(s, 0.55 + i * (cw + 0.14), 5.98, cw, v, l, "P4_Chip%d" % (i + 1))
    add_slot(s, 6.70, 5.78, 6.08, 0.94, "S-H",
             "Pending: h = 30 / 50 / 80 check — not yet run",
             "Separate solid model; only a 1D h-trend so far")
    set_notes(s, 4)
    return s


# ===========================================================================
# P5 - mesh check (Speaker B)
# ===========================================================================
def build_p5(prs):
    s = add_slide(prs)
    add_header(s, "Mesh check: R_{hs} still rises 4.42% at the last step")
    add_footer(s, "Sources: report §2.3 and Table 2 (three meshes at 88 W), §3.1 (65 W on the fine mesh); COMSOL mesh plots, report Fig. 3", 5)

    pic(s, GEN, "mesh.png", 0.55, 1.22, 6.40, 3.40, "P5_Chart")
    for i, (tag, label) in enumerate([("a", "Coarse · 319,600"), ("b", "Medium · 1,029,017"),
                                      ("c", "Fine · 4,851,517")]):
        x = 0.55 + i * 2.20
        pic(s, GEN, "mesh_%s.png" % tag, x, 4.66, 2.00, 1.66, "P5_Mesh%s" % tag.upper())
        caption(s, x, 6.36, 2.00, 0.30, label, "P5_Cap%s" % tag.upper())

    RX, RW = 7.25, 5.53
    kpis = [("5.27%", "coarse → medium", NAVY), ("4.42%", "medium → fine", NAVY),
            ("2%", "criterion vs the next finer level — not met", RED)]
    for i, (v, l, c) in enumerate(kpis):
        kpi_row(s, RX, 1.22 + i * 1.16, RW, 1.02, v, l, c, "P5_Kpi%d" % (i + 1))
    box(s, RX, 4.70, RW, 1.96, "P5_Values")
    t = add_text(s, RX + 0.16, 4.78, RW - 0.32, 1.82, name="P5_ValuesText", label="P5 values")
    for i, (text, size, bold) in enumerate([
            ("All at 88 W", 18, True),
            ("R_{hs}: 1.4268 → 1.5061 → 1.5757 K/W", 18, False),
            ("T_{base,avg}: 423.71 → 430.69 → 436.81 K", 18, False),
            ("Fine mesh adopted; 65 W on the same mesh: 1.606 K/W", 14, False)]):
        pr = para(t, first=(i == 0), before=(0 if i == 0 else 5), spacing=1.0)
        run(pr, text, size, NAVY, bold=bold)
    set_notes(s, 5)
    return s


# ===========================================================================
# P6 - why it falls short (Speaker B)
# ===========================================================================
def build_p6(prs):
    s = add_slide(prs)
    add_header(s, "Why it falls short: 316L conduction, 10.6% inlet")
    add_footer(s, "Sources: report Fig. 4b, 4c (COMSOL slices at 65 W, fine mesh), §2.2 (inlet area, hub range), §3.1 (bottleneck)", 6)

    PW = (12.23 - 0.60) / 3
    items = [
        ("slice_temp.png", "P6_TempSlice", "Temperature slice at 65 W (K): fins cool from base to tip."),
        ("slice_vel.png", "P6_VelSlice", "Velocity slice (m/s): air speeds up in the 2.167 mm gaps."),
        ("footprint.png", "P6_Footprint",
         "Fan face 8,464 mm² against a net top opening of ≈ 900 mm² = 10.6% (area ratio)."),
    ]
    for i, (name, shp, cap) in enumerate(items):
        x = 0.55 + i * (PW + 0.30)
        pic(s, GEN, name, x, 1.22, PW, 3.70, shp)
        caption(s, x, 5.00, PW, 0.50, cap, "P6_Cap%d" % (i + 1))
    statement(s, 0.55, 5.72, 7.05, 0.80,
              "The flow ratio is not yet known, and the 92 mm fan case was not run.", "P6_Scope")
    add_slot(s, 7.85, 5.62, 4.93, 1.10, "S-FAN",
             "Pending: through-fin flow fraction", "Needs a 92 × 92 mm flow model")
    set_notes(s, 6)
    return s


# ===========================================================================
# P7 - L-PBF build (Speaker C)
# ===========================================================================
def build_p7(prs):
    s = add_slide(prs)
    add_header(s, "L-PBF build: E = 66.7 J/mm³, two known deviations")
    add_footer(s, "Sources: report §4 and Table 4 (parameters, orientation, E; Fig. 6 redrawn), §5 and Table 5 (deviations)", 7)

    pic(s, GEN, "window.png", 0.55, 1.22, 5.11, 3.00, "P7_Window")
    pic(s, ASSETS, "cad_v2_iso.png", 5.40, 1.22, 3.30, 2.68, "P7_CAD")
    caption(s, 5.40, 3.94, 3.30, 0.28, "CAD reference", "P7_CapCAD")
    add_slot(s, 8.95, 1.22, 3.83, 3.00, "S-PART",
             "Pending: photo of the printed part and caliper dimensions",
             "Report Fig. 7 and Table 5 (iii)")
    cw = (12.23 - 3 * 0.14) / 4
    for i, (v, l) in enumerate([("200 W", "laser power P"), ("1000 mm/s", "scan speed v"),
                                ("0.10 mm", "hatch spacing"), ("30 µm", "layer thickness")]):
        chip(s, 0.55 + i * (cw + 0.14), 4.34, cw, v, l, "P7_Chip%d" % (i + 1), color=GOLD)

    pic(s, GEN, "bridge_top.png", 0.55, 5.17, 1.55, 1.55, "P7_Bridge")
    statement(s, 2.30, 5.15, 3.65, 1.57,
              "(i) The land bridges the 2.167\u00a0mm fin gaps: about 20\u00a0unsupported spans, above the 1\u00a0mm rule of thumb",
              "P7_Dev1", color=RED)
    pic(s, GEN, "cavity_section.png", 6.05, 5.17, 1.95, 1.55, "P7_Cavity")
    statement(s, 8.20, 5.15, 4.58, 1.57,
              "(ii) Fin tips sit 2\u00a0mm below the land top: a 36 × 36 × 2\u00a0mm cavity faces the fan hub",
              "P7_Dev2", color=RED)
    set_notes(s, 7)
    return s


# ===========================================================================
# P8 - test day (Speaker C)
# ===========================================================================
def build_p8(prs):
    s = add_slide(prs)
    add_header(s, "Test day: R_{eff} is measured; 1.606 K/W is R_{hs}")
    add_footer(s, "Sources: report §1, §6 and Tables 1, 6 (metrics, 12-07 backfill); course guide §3, Fig. 4 and the rig photo on its page 5", 8)

    pic(s, COURSE, "p6_img1_Image57.jpg", 0.55, 1.22, 3.30, 2.60, "P8_Board")
    pic(s, COURSE, "p5_img1_Image54.jpg", 4.05, 1.22, 2.05, 2.90, "P8_FanRef")
    caption(s, 0.55, 4.16, 5.55, 0.52,
            "The test board with a cooler seated (course guide Fig. 4); the course fan and the stock aluminium cooler that sets ΔT_{ref}.",
            "P8_CapPhotos")
    for i, lines in enumerate([("Mount", "2 min"), ("Load", "4 min"), ("Score", "last 60 s"), ("Swap", "1 min")]):
        chevron(s, 0.55 + i * 1.36, 4.84, 1.62, 0.80, lines, "P8_Chev%d" % (i + 1))
    caption(s, 0.55, 5.76, 5.55, 0.52,
            "Same CPU, board, BIOS, fan and grease for every team; the score is the average of the final 60 s.",
            "P8_CapProtocol")

    TX, TW = 6.45, 6.33
    cols = [1.50, 3.42, 1.41]
    rows_h = [0.52, 0.62, 0.80, 0.62, 0.66, 0.62]
    gf = add_table(s, TX, 1.22, cols, rows_h, "S-TEST")
    sub = {"size": 14}
    heads = ["Metric", "Predicted / design value",
             ["Measured", [("12-07  ·  S-TEST", {"size": 10, "color": SLOT_TEXT})]]]
    for c, text in enumerate(heads):
        fill_cell(gf, 0, c, text, size=14, borders={"T": THICK, "B": LINE})

    def dash(r, last=False):
        fill_cell(gf, r, 2, "—", align=PP_ALIGN.CENTER, slot=True, color=SLOT_TEXT,
                  borders={"B": THICK} if last else None)

    fill_cell(gf, 1, 0, ["R_{hs}", [("sink body only", sub)]])
    fill_cell(gf, 1, 1, ["1.606 K/W at 65 W", [("L1 CHT, fine mesh", {"size": 14, "color": GREEN})]])
    fill_cell(gf, 1, 2, "not measured", size=14)
    fill_cell(gf, 2, 0, ["R_{eff}", [("whole system", sub)]])
    fill_cell(gf, 2, 1, "Pending (S-REFF): 1.606 K/W + a TIM/contact term", slot=True, color=SLOT_TEXT)
    dash(2)
    fill_cell(gf, 3, 0, "ρ_{rel}")
    fill_cell(gf, 3, 1, [[("0.271", {"bold": True})], [("CAD value", sub)]])
    dash(3)
    fill_cell(gf, 4, 0, "ΔT_{ref}")
    fill_cell(gf, 4, 1, ["Stock Al cooler", [("same platform, same day", sub)]])
    dash(4)
    fill_cell(gf, 5, 0, "FoM", borders={"B": THICK})
    fill_cell(gf, 5, 1, "Computed after the test", borders={"B": THICK})
    dash(5, last=True)

    statement(s, TX, 5.26, TW, 1.10,
              "R_{hs} is the sink alone; R_{eff} is the whole mounted system. They are never subtracted or interchanged.",
              "P8_Scope")
    set_notes(s, 8)
    return s


BUILDERS = [build_p1, build_p2, build_p3, build_p4, build_p5, build_p6, build_p7, build_p8]

# ===========================================================================
# Speaker notes: EN script (what to say) + CN guide (how to say it)
# ===========================================================================
NOTES = {
    1: [
        ("[EN script]", True),
        ("This is what we built: a plate-fin heat sink in 316L, printed by laser powder bed fusion. Thirteen straight fins, "
         "one millimetre thick and twenty-six tall, on a two-millimetre base, with a land ring on top that seats the fan. "
         "It is thirty millimetres high, inside the forty-millimetre box, and 138.6 grams as modelled. Air comes down from "
         "the fan and leaves sideways.", False),
        ("[中文要点]", True),
        ("指着图讲：左图是课程要求（风扇下吹、侧向出风），右图是我们的零件。一句话交代几何：13 片直鳍、2 mm 底座、"
         "顶圈承风扇，总高 30 mm，CAD 质量 138.6 g。数字只报 13、30 mm、138.6 g 三个。", False),
        ("[工况 Conditions]", True),
        ("13 fins 1.0 × 40 × 26 mm, pitch 3.167 mm, gap 2.167 mm; base 2 mm; land ring 2 mm with a 36 × 36 mm opening; "
         "CAD volume 17,328 mm³; 138.6 g at 8.0 g/cm³; ρ_rel = 138.6 / 512 = 0.271 (CAD design value). "
         "出处：报告 §1（L11–13）。", False),
        ("[备答 Q&A]", True),
        ("Q: Why straight fins and a land ring?  A: The land gives the fan a flat seat and the gaps give open "
         "powder-removal channels (report §4). The fin tips sit 2 mm below the land, which we list as a deviation on slide 7.", False),
        ("Q: Is 138.6 g the measured mass?  A: No, it is the CAD value. The scored ρ_rel uses the measured mass over 512 g.", False),
        ("[换页 Transition]", True),
        ("“Here is the performance we predict for this part.” (A continues)", False),
    ],
    2: [
        ("[EN script]", True),
        ("The predicted result comes first. This is the surface temperature at 65 watts from the conjugate model, on the "
         "fine mesh. The base averages 402.55 kelvin, 129.4 degrees Celsius. That is 34.4 kelvin above the throttle limit. "
         "In resistance terms, 1.606 kelvin per watt against a target of 1.077: one and a half times too high. At the "
         "88-watt peak it reaches 163.7 degrees. One caveat: the real 92-millimetre fan case was not run.", False),
        ("[中文要点]", True),
        ("先给结论。402.55 K = 129.4 °C 是基板平均温度，不是 CPU 温度；超 95 °C 达 34.4 K；1.606 对 1.077 K/W 是 1.49 倍；"
         "88 W 峰值 163.7 °C。必须带工况“L1 CHT、65 W、细网格”，并主动说 92 mm 风扇算例未做。", False),
        ("[工况 Conditions]", True),
        ("R_hs = (402.55 − 298.15) / 65 = 1.606 K/W; T_max 405.28 K; target (95 − 25) / 65 = 1.077 K/W; "
         "88 W: T_base,avg 436.81 K (163.7 °C), R_hs 1.5757 K/W on the fine mesh. 出处：报告 §3.1（L67）。", False),
        ("[备答 Q&A]", True),
        ("Q: Is 129.4 °C the CPU temperature?  A: No, it is the base average of the heat-sink model; the CPU runs hotter "
         "once grease and contact are included.", False),
        ("Q: Would more airflow fix it?  A: Not on its own. The 1D h-trend in §3.1 shows diminishing returns on the "
         "convective side because 316L conduction is the bottleneck.", False),
        ("[换页 Transition]", True),
        ("“Before these numbers existed, the geometry was already fixed. Here is the sequence.” (A continues)", False),
    ],
    3: [
        ("[EN script]", True),
        ("The order matters. The geometry was frozen from 1D estimates and a mass target, then printed, and only then "
         "checked in COMSOL: 1.606 against 1.530, within five percent. Simulation did not iterate this design. And "
         "compared with what the course shows, our part is plain: straight fins and a land ring, no TPMS, lattice or "
         "graded fins. An AM candidate and a variant comparison are still pending; we will say so.", False),
        ("[中文要点]", True),
        ("顺序：1D 估算 → 冻版 → 打印 → COMSOL 事后校核（1.606 对 1.530，5% 以内）。不说“COMSOL 优化了设计”。"
         "对着三张图说：课程示例是 TPMS/曲面鳍，我们的是直鳍+顶圈，没有 AM 专属特征。两个空槽补到就填，补不到照实说。", False),
        ("[工况 Conditions]", True),
        ("1D: R_hs 1.530 K/W at fixed mass flow 0.00370 kg/s and h = 50 (1D estimate). L1: 1.606 K/W (CHT, 65 W, fine mesh). "
         "出处：报告 §2.1（L36）、§3.3（L72）、§5（L115）；课程插图 guide Fig. 1、Fig. 2。", False),
        ("[备答 Q&A]", True),
        ("Q: Why no AM feature?  A: This version prioritised manufacturability, meshing and the mass metric; curved or "
         "graded fins and local lattices are future work (§5, §6). The part is not reprinted (one part per team).", False),
        ("Q: Did simulation change a decision?  A: Not COMSOL. The 1D estimates and the mass target fixed fin count, pitch "
         "and mass before printing. A same-condition variant comparison has not been run.", False),
        ("[换页 Transition]", True),
        ("“[Speaker B] now takes you through the model that produced these numbers.” (A → B)", False),
    ],
    4: [
        ("[EN script]", True),
        ("This is the model behind those numbers. It is conjugate heat transfer, so the heat transfer coefficient is an "
         "output. 65 watts enter through the contact face. Air comes in from a 40-millimetre square face at 2.2 metres per "
         "second and leaves through the four sides at zero pressure. That is 7.46 CFM, about nineteen percent of the fan's "
         "rated flow, so this is a through-sink check. Pressure drop is about 16 pascals.", False),
        ("[中文要点]", True),
        ("讲模型边界：CHT（h 是输出不是输入）；65 W 接触面；40×40 入口 2.2 m/s、25 °C；四侧 0 Pa；重力未开。"
         "强调 7.46 CFM 约为额定 40 CFM 的 19%，是过鳍校核，不是 92 mm 风扇工况。压降两点：15.7 Pa（L1）、17.2 Pa（41×41）。"
         "底部 h 三档空槽：没跑就说没跑。", False),
        ("[工况 Conditions]", True),
        ("Inlet 40 × 40 mm at 2.2 m/s = 7.46 CFM; the 41 × 41 mm case carries 7.84 CFM; Δp 15.7 Pa (L1, 65 W fine-mesh "
         "inlet mean pressure) and 17.2 Pa (41 × 41 case). 出处：报告 §2.1、§3.2（L36、L70）。", False),
        ("[备答 Q&A]", True),
        ("Q: Why not run h = 30 / 50 / 80?  A: That is a separate solid-conduction model and it has not been run; only a "
         "1D h-trend exists (2.07 / 1.53 / 1.19 K/W, 1D estimate). Do not say “the instructor waived it”.", False),
        ("Q: Why 40 × 40 and not 92 × 92?  A: That is the limitation: the model sends all inlet air through the sink, so it "
         "is a through-sink check. A 92 × 92 mm flow model is pending.", False),
        ("[换页 Transition]", True),
        ("“How much can we trust that mesh? That is the next slide.” (B continues)", False),
    ],
    5: [
        ("[EN script]", True),
        ("We ran three meshes, from 319,600 to 4.85 million elements. The resistance rises with every refinement: plus "
         "5.27 percent, then plus 4.42 percent. Our criterion was 2 percent between adjacent levels, so the fine mesh is "
         "not yet independent, and we do not claim it is. We adopted the fine mesh and we declare the gap. All three "
         "levels converged, with minimum element quality above 0.04.", False),
        ("[中文要点]", True),
        ("三档网格 319,600 / 1,029,017 / 4,851,517；R 随加密上升，相邻差 5.27% / 4.42%，未达 2% 判据，不说“网格无关”。"
         "图里与方框里的值都是 88 W；细档采用。", False),
        ("[工况 Conditions]", True),
        ("At 88 W: R_hs 1.4268 / 1.5061 / 1.5757 K/W; T_base,avg 423.71 / 430.69 / 436.81 K; minimum quality "
         "0.0463 / 0.0579 / 0.0819. 65 W on the fine mesh: 1.606 K/W, 1.9% from the 88 W value. "
         "出处：报告 §2.3 与 Table 2（L40）、§3.1（L67）。", False),
        ("[备答 Q&A]", True),
        ("Q: 4.41% or 4.42%?  A: (1.5757 − 1.5061) / 1.5757 = 4.42%; the report text says 4.41% and should be harmonised.", False),
        ("Q: Would a finer mesh change the verdict?  A: Not run beyond the fine level. R_hs rose at each refinement, and "
         "the 65 W result is about 49% over the temperature-rise budget.", False),
        ("[换页 Transition]", True),
        ("“So the number stands. The question is why it is so high.” (B continues)", False),
    ],
    6: [
        ("[EN script]", True),
        ("Two things limit it. On the left, the temperature slice: the fins are hot at the base and cool toward the tips. "
         "316L conducts about a tenth of copper, so the conduction path is the bottleneck, and more airflow would return "
         "little. On the right, the top view: the fan face is 92 by 92, but the net opening above the fins is only about "
         "900 square millimetres, 10.6 percent. That is an area ratio. The actual flow ratio is still pending.", False),
        ("[中文要点]", True),
        ("两层原因：左图温度切片——鳍片从根部到尖端明显降温，316L 导热（k = 16，约为铜的十分之一）是瓶颈；"
         "中图速度切片——气流在 2.167 mm 缝里加速；右图——92×92 风扇面对比约 900 mm² 顶部净开口，10.6% 是面积比，不是流量比。"
         "必须说流量比未知、92 mm 算例未做。", False),
        ("[工况 Conditions]", True),
        ("Net top opening ≈ 900 mm² (36 × 36 opening minus 11 fin tops); fan face 8,464 mm²; hub Ø33–41 mm assumed. "
         "出处：报告 §2.2（L38）、§3.1（L67）；COMSOL 切片为报告 Fig. 4b、4c。", False),
        ("[备答 Q&A]", True),
        ("Q: Is 10.6% the flow ratio?  A: No, an area ratio. The flow ratio needs a 92 × 92 mm flow model, which is pending.", False),
        ("Q: Is about 89% the measured bypass?  A: No, it is a geometric estimate assuming top inlet only and a uniform "
         "face velocity.", False),
        ("[换页 Transition]", True),
        ("“That is the prediction and its limits. [Speaker C] covers the build and the test plan.” (B → C)", False),
    ],
    7: [
        ("[EN script]", True),
        ("The part was built by laser powder bed fusion in 316L, with the base flat on the platform and the fins growing "
         "upright, so no internal supports were needed. The recorded parameters are 200 watts, one metre per second, "
         "0.1 millimetre hatch and 30-micron layers. That gives a volumetric energy density of 66.7 joules per cubic "
         "millimetre, in the lower-middle of the published window. Two deviations are known. The land ring bridges the fin "
         "gaps, about twenty spans of 2.167 millimetres, above the one-millimetre rule of thumb. And the fin tips sit two "
         "millimetres below the land, leaving a cavity under the fan hub. The photo and caliper comparison are still to be added.", False),
        ("[中文要点]", True),
        ("参数来自打印记录：200 W、1000 mm/s、0.10 mm、30 µm；E = 66.7 J/mm³，在 316L 文献窗口 60–100 的中下部，"
         "但 E 本身不证明打印质量。取向：基板平放、鳍片沿 z 竖直生长，无需内部支撑。两条偏差照实说；实物照片与卡尺待补。", False),
        ("[工况 Conditions]", True),
        ("E = P / (v · t · h) = 200 / (1000 × 0.03 × 0.10) = 66.7 J/mm³; line energy P / v = 0.20 J/mm. Deviations: "
         "(i) about 20 land bridges of 2.167 mm, above the < 1 mm rule of thumb; (ii) fin tips 2 mm below the land top. "
         "出处：报告 §4（L86–88）、§5 与 Table 5（L114、L122–130）。", False),
        ("[备答 Q&A]", True),
        ("Q: Does E = 66.7 J/mm³ prove good quality?  A: No; it only places the point in the literature window.", False),
        ("Q: Why keep the bridges?  A: The land ring is the fan seat; it spans the gaps and is declared as a print-risk point.", False),
        ("[换页 Transition]", True),
        ("“The part is built, so the last question is what the test rig will measure.” (C continues)", False),
    ],
    8: [
        ("[EN script]", True),
        ("Finally, what happens on test day. The rig runs a fixed load and scores the average of the final sixty seconds. "
         "From that we get the effective resistance of the whole mounted system, including the grease and the CPU, plus "
         "the relative density from weighing, the reference cooler's temperature rise, and the figure of merit. One "
         "caution: our 1.606 is the heat-sink body alone. It is not compared directly with the measured system number, and "
         "the two are never subtracted. The predicted system value adds a stated increment for grease and contact; that "
         "interval is still being finalised. Whatever the measurement gives, we will report the gap against this prediction "
         "and explain it. Thank you.", False),
        ("[中文要点]", True),
        ("课程台架测的是整机 R_eff（含硅脂、CPU、接触），取末 60 s 平均；ρ_rel 用称重除以 512 g；ΔT_ref 取同日原装铝散热器；"
         "FoM 测后计算。R_hs（本体）与 R_eff（整机）分两行，不相减、不互换。实测值今天没有，不预报结果；只承诺给出坦诚对照。", False),
        ("[工况 Conditions]", True),
        ("Protocol per course guide §3: about 2 min to mount and baseline, 4 min at the fixed load (last 60 s scored), "
         "1 min to stop and swap; same CPU, board, BIOS (no overclock, no PBO), fan and grease. R_eff = (T_CPU,avg − T_amb,avg) / "
         "P_CPU,avg, where P_CPU is the measured package power, not the 65 W TDP. 出处：报告 §1、§6 与 Table 6（L14、L133–146）；"
         "课程 §3（L124–142）。", False),
        ("[备答 Q&A]", True),
        ("Q: What do you predict for R_eff?  A: The basis is the L1 value 1.606 K/W plus a stated increment for grease and "
         "contact. The interval is not finalised today; we will state it before the test and compare against it.", False),
        ("Q: What mass do you expect?  A: 138.6 g is the CAD value. The scored ρ_rel uses the measured mass over 512 g, "
         "filled on 12-07.", False),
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
SLOTS = {3: ("S-AM", "S-SWEEP"), 4: ("S-H",), 6: ("S-FAN",),
         7: ("S-PART",), 8: ("S-TEST", "S-REFF")}


def self_check(path):
    prs = Presentation(path)
    fail = []
    print("self-check: %d slides" % len(prs.slides))
    if len(prs.slides) != TOTAL_SLIDES:
        fail.append("slide count is %d, expected %d" % (len(prs.slides), TOTAL_SLIDES))
    per_speaker = {}
    for n, slide in enumerate(prs.slides, 1):
        parts, n_pic = [], 0
        for sh in slide.shapes:
            if getattr(sh, "has_table", False) and sh.has_table:
                parts.append("\n".join(" | ".join(c.text for c in row.cells) for row in sh.table.rows))
            elif sh.has_text_frame and sh.text_frame.text.strip():
                parts.append(sh.text_frame.text)
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                n_pic += 1
                crops = (sh.crop_left, sh.crop_right, sh.crop_top, sh.crop_bottom)
                if any(abs(c) > 1e-9 for c in crops):
                    fail.append("P%d picture %s is cropped: %s" % (n, sh.name, crops))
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
        if n_pic < 2:
            fail.append("P%d has only %d pictures" % (n, n_pic))
        colours = sorted(set(el.get("val").upper() for el in slide._element.xpath(".//a:srgbClr")))
        extra = [c for c in colours if c not in PALETTE]
        if extra:
            fail.append("P%d uses colours outside the palette: %s" % (n, extra))
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        if "Speaker %s" % SPEAKER[n] not in notes or "%d s" % SECONDS[n] not in notes:
            fail.append("P%d notes lack speaker or seconds" % n)
        if "[中文要点]" not in notes:
            fail.append("P%d notes lack the Chinese guide" % n)
        per_speaker[SPEAKER[n]] = per_speaker.get(SPEAKER[n], 0) + SECONDS[n]
        words = len(re.findall(r"[A-Za-z0-9][A-Za-z0-9.,%\-]*", notes.split("[中文要点]")[0]))
        print("  P%d  %d pictures | %4d slide chars | script %3d words / %d s | colours %d" % (
            n, n_pic, len(flat), words, SECONDS[n], len(colours)))
    total = sum(SECONDS.values())
    print("timing: %d s total (+30 s buffer = %d s); per speaker %s" % (total, total + 30, per_speaker))
    if total != 330 or sorted(per_speaker.values()) != [110, 110, 110]:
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
