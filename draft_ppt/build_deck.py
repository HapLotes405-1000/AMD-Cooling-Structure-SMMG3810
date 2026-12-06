# -*- coding: utf-8 -*-
"""SMMG3810 roadshow deck v0.4: eight slides in four visible parts.

Story: 01 Design (slides 1-3) -> 02 Simulation (4-6) -> 03 Build (7) -> 04 Test (8).
Slide 1 is the opening: the brief, the part, and the four-part roadmap.

Kept from v0.2: English slides, bilingual speaker notes, the four-colour page
palette, COMSOL plots unmodified, pictures inserted undistorted with no crop.
New in v0.3:
  * a chapter rail on every slide and a roadmap on slide 1, so the structure is visible;
  * assertion titles that state what was done; qualifiers live in captions and notes;
  * no measured values anywhere: talks come before the test (course guide section 3);
  * type scale 40 / 30 / 20 / 18 / 15 / 12 pt, nothing below 12 pt.

Values the report side still has to deliver live in team_results.csv (see
team_data.py).  A blank value shows as a plain grey slot and is listed at the end
of the build; nothing is invented.  The topology screen on slide 3 is computed
from the raw 1D sweep rows.

    python build_deck.py            -> SMMG3810_roadshow_v0.4.pptx + self-check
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

import team_data

BASE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(BASE, "assets")
GEN = os.path.join(ASSETS, "gen")
COURSE = os.path.join(ASSETS, "course")
OUT = os.path.join(BASE, "SMMG3810_roadshow_v0.4.pptx")

RES = team_data.load_results()
CAND = team_data.candidate_summary()
PIN = team_data.PIN100
SOLID = team_data.solid_values(RES)
MASS = RES.get("mass_measured_g", "")
FLOW = RES.get("flow_through_fin_pct", "")
PHOTO = team_data.photo_path(RES)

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
MIN_PT = 12

TOTAL_SLIDES = 8
SECONDS = {1: 35, 2: 40, 3: 35, 4: 35, 5: 35, 6: 40, 7: 55, 8: 55}
SPEAKER = {1: "A", 2: "A", 3: "A", 4: "B", 5: "B", 6: "B", 7: "C", 8: "C"}
SECTION = {2: 1, 3: 1, 4: 2, 5: 2, 6: 2, 7: 3, 8: 4}
SEC_NAME = {1: "DESIGN", 2: "SIMULATION", 3: "BUILD", 4: "TEST"}
RAIL = [(1, "DESIGN", 1.30), (2, "SIMULATION", 1.60), (3, "BUILD", 1.05), (4, "TEST", 0.90)]
MIN_PIC = {1: 2, 2: 2, 3: 2, 4: 2, 5: 4, 6: 2, 7: 3, 8: 3}


def required_slots():
    """A slot stays on a slide only while its value is blank in team_results.csv.

    Slide 3 no longer needs one: the instructor's answer of 2026-12-06 closes the
    h = 30 / 50 / 80 item for a model that already couples solid and fluid.
    """
    need = {}
    if not FLOW:
        need[4] = ("S-FAN",)
    if PHOTO is None:
        need[7] = ("S-PART",)
    return need


SLOTS = required_slots()

# ---- layout grid -----------------------------------------------------------
L, R = 0.55, 12.78
W = R - L
KICK_Y, TITLE_Y, DECK_Y = 0.42, 0.70, 1.28
BODY_Y, BODY_B, FOOT_Y = 1.82, 6.62, 6.88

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
                 ea="Microsoft YaHei", spc=None):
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
    if spc:
        rPr.set("spc", str(spc))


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


def run(pr, text, size=18, color=NAVY, bold=False, spc=None):
    """'_{x}' marks a subscript, '^{x}' a superscript; spc = tracking in 1/100 pt."""
    for seg in _MARK.split(text):
        if not seg:
            continue
        baseline = None
        if len(seg) > 3 and seg[1] == "{" and seg[-1] == "}":
            baseline = -25000 if seg[0] == "_" else 30000
            seg = seg[2:-1]
        r = pr.p.add_run()
        r.text = seg
        set_run_font(r, size, color, bold, spc=spc)
        if baseline is not None:
            r.font._rPr.set("baseline", str(baseline))
    pr.segs.append((plain(text), size, bold))


def caps(slide, x, y, w, text, color, name, size=12, bold=True, align=PP_ALIGN.LEFT):
    """Small caps label; all-caps text is tracked at 0.08 em."""
    t = add_text(slide, x, y, w, size / 72.0 * 1.3, name=name, label=name)
    pr = para(t, first=True, align=align)
    run(pr, text, size, color, bold=bold, spc=int(round(size * 8)))
    return t


def statement(slide, x, y, w, h, text, name, color=NAVY, size=18):
    t = add_text(slide, x, y, w, h, anchor=MSO_ANCHOR.MIDDLE, name=name, label=name)
    pr = para(t, first=True, spacing=1.0)
    run(pr, text, size, color, bold=True)
    return t


# ---- shape helpers ---------------------------------------------------------
def add_rect(slide, x, y, w, h, fill=WHITE, line=NAVY, line_w=0.75, dash=None,
             name=None, shape=MSO_SHAPE.RECTANGLE, adj=None):
    sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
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
    if adj is not None:
        sp.adjustments[0] = adj
    if name:
        sp.name = name
    return sp


def hairline(slide, x, y, w, name=None):
    return add_rect(slide, x, y, w, 0.008, fill=SLOT_LINE, line=None, name=name)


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


def caption(slide, x, y, w, h, text, name, color=NAVY, size=15):
    t = add_text(slide, x, y, w, h, name=name, label=name)
    pr = para(t, first=True, spacing=1.0)
    run(pr, text, size, color)
    return t


def stat(slide, x, y, w, h, value, label, name, color=NAVY, vsize=28, lsize=15):
    """Big number over a short label."""
    vh = vsize / 72.0 * 1.2
    t = add_text(slide, x, y, w, vh, name=name + "_v", label=name)
    pr = para(t, first=True, spacing=0.95)
    run(pr, value, vsize, color, bold=True)
    t = add_text(slide, x, y + vh + 0.02, w, h - vh - 0.02, name=name + "_l", label=name)
    pr = para(t, first=True, spacing=1.0)
    run(pr, label, lsize, NAVY)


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


def add_note_box(slide, x, y, w, h, text, name):
    """A neutral record, not a placeholder: no slot ID, no dashed outline."""
    add_rect(slide, x, y, w, h, fill=SLOT_FILL, line=None, name=name + "_box")
    t = add_text(slide, x + 0.22, y + 0.10, w - 0.44, h - 0.20, anchor=MSO_ANCHOR.MIDDLE,
                 name=name + "_text", label="note")
    pr = para(t, first=True, spacing=1.05)
    run(pr, text, 15, SLOT_TEXT)


def add_slot(slide, x, y, w, h, name, main, helper=None):
    """Grey dashed placeholder naming what goes there; the shape name is the slot ID."""
    add_rect(slide, x, y, w, h, fill=SLOT_FILL, line=SLOT_LINE, line_w=1.0,
             dash=MSO_LINE_DASH_STYLE.DASH, name=name)
    t = add_text(slide, x + 0.18, y + 0.10, w - 0.36, h - 0.20,
                 anchor=MSO_ANCHOR.MIDDLE, name=name + "_text", label=name)
    pr = para(t, first=True, spacing=1.0)
    run(pr, main, 18, SLOT_TEXT)
    if helper:
        pr = para(t, before=6, spacing=1.0)
        run(pr, helper, 15, SLOT_TEXT)
    tag = add_text(slide, x + w - 1.10, y + 0.04, 0.95, 0.24, name=name + "_tag")
    pr = para(tag, first=True, align=PP_ALIGN.RIGHT)
    run(pr, name, 12, SLOT_TEXT)


def row_list(slide, x, y, w1, w2, gap, heads, rows, rh, name):
    """Two-column list with hairlines: requirement on the left, our part on the right."""
    for i, (head, w, colour) in enumerate(zip(heads, (w1, w2), (GOLD, NAVY))):
        caps(slide, x + i * (w1 + gap), y, w, head, colour, "%s_H%d" % (name, i + 1))
    for i, (a, b) in enumerate(rows):
        yy = y + 0.30 + i * rh
        for j, (text, xx, w, bold) in enumerate(((a, x, w1, False),
                                                 (b, x + w1 + gap, w2, True))):
            t = add_text(slide, xx, yy + 0.06, w, rh - 0.12, anchor=MSO_ANCHOR.MIDDLE,
                         name="%s_R%dC%d" % (name, i + 1, j + 1), label="%s row %d" % (name, i + 1))
            pr = para(t, first=True, spacing=1.0)
            run(pr, text, 15, NAVY, bold=bold)
        hairline(slide, x, yy + rh - 0.008, w1 + gap + w2, "%s_Rule%d" % (name, i + 1))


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
              size=15, color=NAVY, bold=False, margins=(0.08, 0.08, 0.03, 0.03)):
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
    prs.core_properties.title = "Final roadshow v0.4"
    prs.core_properties.author = "Project team"


def add_slide(prs, bg=WHITE):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = bg
    return s


def header(slide, n, title, deck=None):
    """Kicker with the part number, the four-part rail, the assertion title, one deck line."""
    sec = SECTION[n]
    t = add_text(slide, L, KICK_Y, 3.8, 0.26, name="Kicker", label="kicker")
    pr = para(t, first=True)
    run(pr, "0%d  ·  %s" % (sec, SEC_NAME[sec]), 12, GOLD, bold=True, spc=96)
    gap = 0.42
    x = R - sum(w for _, _, w in RAIL) - gap * (len(RAIL) - 1)
    for i, name, w in RAIL:
        on = (i == sec)
        t = add_text(slide, x, KICK_Y, w, 0.26, name="Rail%d" % i, label="rail " + name)
        pr = para(t, first=True)
        run(pr, "%02d  " % i, 12, NAVY if on else SLOT_TEXT, bold=on, spc=96)
        run(pr, name, 12, NAVY if on else SLOT_TEXT, bold=on, spc=96)
        x += w + gap
    t = add_text(slide, L, TITLE_Y, W, 0.52, anchor=MSO_ANCHOR.MIDDLE, name="Title", label="TITLE")
    pr = para(t, first=True, spacing=0.95)
    run(pr, title, 30, NAVY, bold=True, spc=-20)
    if deck:
        t = add_text(slide, L, DECK_Y, 11.95, 0.36, name="Deck", label="DECK")
        pr = para(t, first=True, spacing=1.0)
        run(pr, deck, 18, NAVY)


def footer(slide, source, n, dark=False, y=FOOT_Y):
    t = add_text(slide, L, y, 10.30, 0.28, name="FooterSource", label="footer")
    pr = para(t, first=True)
    run(pr, source, 12, SLOT_FILL if dark else GREEN)
    t2 = add_text(slide, 10.95, y, 1.83, 0.28, name="FooterPage", label="footer page")
    pr = para(t2, first=True, align=PP_ALIGN.RIGHT)
    run(pr, "%d / %d" % (n, TOTAL_SLIDES), 12, WHITE if dark else NAVY)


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
# Slide 1 - opening: the brief, the part, the four-part roadmap (Speaker A)
# ===========================================================================
def build_p1(prs):
    s = add_slide(prs, bg=NAVY)
    t = add_text(s, L, 0.50, 6.0, 0.26, name="Kicker", label="kicker")
    pr = para(t, first=True)
    run(pr, "FINAL PROJECT ROADSHOW", 12, WHITE, bold=True, spc=96)

    t = add_text(s, L, 0.86, 6.45, 1.32, name="Title", label="TITLE")
    for i, line in enumerate(["A 316L heat sink", "for a 65 W CPU"]):
        pr = para(t, first=(i == 0), spacing=1.0)
        run(pr, line, 36, WHITE, bold=True, spc=-36)
    caption(s, L, 2.28, 6.30, 0.95,
            "Printed by laser powder bed fusion: the design, the CFD check, the build and the test plan "
            "of a 13-fin plate-fin sink.", "P1_Sub", color=SLOT_FILL, size=18)

    # the brief, on a white plate
    add_rect(s, 0.55, 3.42, 4.47, 3.58, fill=WHITE, line=None, name="P1_PlateBrief",
             shape=MSO_SHAPE.ROUNDED_RECTANGLE, adj=0.05)
    pic(s, GEN, "course_fig3b.png", 0.65, 3.52, 4.27, 3.38, "P1_Brief")
    caption(s, 5.22, 5.42, 2.10, 1.50,
            "The brief (course guide Fig. 3): a fan on top, blowing air down through the fins.",
            "P1_CapBrief", color=SLOT_FILL)

    # the part, on a white plate
    add_rect(s, 7.55, 0.80, 5.23, 3.95, fill=WHITE, line=None, name="P1_PlateCAD",
             shape=MSO_SHAPE.ROUNDED_RECTANGLE, adj=0.05)
    pic(s, ASSETS, "cad_v2_iso.png", 7.75, 1.00, 4.83, 3.55, "P1_CAD")
    caption(s, 7.55, 4.88, 5.23, 0.52,
            "Our part: 13 straight fins on a 2 mm base, under a land ring that seats the fan.",
            "P1_CapCAD", color=SLOT_FILL)

    # the roadmap: the four parts of the talk
    parts = [("DESIGN", "m = %s g · ρ_{rel} %.3f" % (MASS, float(MASS) / 512.0) if MASS
              else "CAD 138.6 g · ρ_{rel} 0.271"),
             ("SIMULATION", "conjugate CFD · 1.606 K/W"),
             ("BUILD", "upright · E = 66.7 J/mm³"),
             ("TEST", "R_{eff} over the final 60 s")]
    for i, (name, detail) in enumerate(parts):
        y = 5.56 + i * 0.37
        t = add_text(s, 7.55, y, 0.62, 0.34, name="P1_Road%d" % (i + 1), label="roadmap %d" % (i + 1))
        pr = para(t, first=True)
        run(pr, "%02d" % (i + 1), 20, WHITE, bold=True)
        caps(s, 8.25, y + 0.05, 1.80, name, WHITE, "P1_RoadName%d" % (i + 1))
        caption(s, 10.10, y, 2.68, 0.34, detail, "P1_RoadText%d" % (i + 1), color=SLOT_FILL)
        if i < 3:
            hairline(s, 7.55, y + 0.355, 5.23, "P1_RoadRule%d" % (i + 1))
    footer(s, "Sources: course guide Fig. 3 (interface and flow path); report §1 (geometry, CAD values)", 1,
           dark=True, y=7.12)
    set_notes(s, 1)
    return s


# ===========================================================================
# Slide 2 - design rationale: requirement against feature (Speaker A)
# ===========================================================================
def build_p2(prs):
    s = add_slide(prs)
    header(s, 2, "Designed interface by interface",
           "Each requirement in the course guide maps to a feature of the part.")
    footer(s, "Sources: report §1 and §4 (geometry, manufacturability self-check); course guide §2, §2.3, §3.1", 2)

    pic(s, GEN, "section_ours.png", 0.55, BODY_Y, 3.72, 2.70, "P2_Section")
    pic(s, GEN, "top_ours.png", 4.42, BODY_Y, 1.72, 1.95, "P2_Top")
    caption(s, 0.55, 4.66, 5.60, 0.78,
            "Section (left) and top view (right): 2 mm base, 26 mm fins, and a 2 mm land ring with a "
            "36 × 36 mm opening over 12 open channels, 2.167 mm wide.", "P2_CapDrawings")

    if MASS:
        rho_value, rho_label = "%.3f" % (float(MASS) / 512.0), "ρ_{rel} from the weighed mass: %s g / 512 g" % MASS
    else:
        rho_value = "0.271"
        rho_label = "ρ_{rel} (CAD): inside the 0.15–0.40 band the course calls a good fin field."
    t = add_text(s, 0.55, 5.52, 2.10, 0.68, name="P2_RhoV", label="rho value")
    pr = para(t, first=True, spacing=0.95)
    run(pr, rho_value, 40, NAVY, bold=True)
    caption(s, 2.75, 5.54, 3.40, 1.02, rho_label, "P2_RhoL")

    rows = [
        ("Fit a 40 × 40 × 40 mm box above the CPU", "30 mm tall: 2 + 26 + 2 mm"),
        ("Solid flat 40 × 40 mm contact face; base ≥ 2.0 mm", "40 × 40 mm face on a 2.0 mm base"),
        ("Fan rests on one flat top face; nothing protruding", "Land ring, flat at z = 30 mm; fin tips 2 mm lower"),
        ("Fin field open: air in at the top, out at the sides", "36 × 36 mm opening; 12 channels open at both ends"),
        ("Features ≥ 0.30 mm; powder must escape", "1.0 mm fins; 2.167 mm gaps, no sealed cavity"),
    ]
    row_list(s, 6.75, BODY_Y, 2.95, 2.93, 0.15, ("COURSE REQUIREMENT", "THIS PART"),
             rows, 0.90, "P2_List")
    set_notes(s, 2)
    return s


# ===========================================================================
# Slide 3 - the topology screen and the convection trend (Speaker A)
# ===========================================================================
def build_p3(prs):
    s = add_slide(prs)
    fam = CAND["families"]
    seg_gap = round((fam[1]["rel"] - 1) * 100)
    worst = sorted(round((f["rel"] - 1) * 100) for f in fam[2:])
    pin_pct = round((PIN["R"] / 1.606 - 1) * 100)
    header(s, 3, "Straight fins beat every variant we ran",
           "A %d-candidate 1D screen, then the pin array in the coupled model: both point the same way."
           % CAND["rows"])
    footer(s, "Sources: 1D sweep, %d candidates (2026-11-27); pin run, 65 W, 2.2 m/s (2026-12-06); report §3.1"
              % CAND["rows"], 3)

    pic(s, GEN, "candidates.png", 0.55, BODY_Y, 6.10, 3.05, "P3_Candidates")
    caption(s, 0.55, 4.95, 6.10, 0.52,
            "One 1D model, %d candidates screened. Bars: best printable, non-eliminated candidate of each family, "
            "relative to straight fins." % CAND["rows"], "P3_CapCand")

    pic(s, GEN, "variant.png", 6.90, BODY_Y, 5.88, 3.05, "P3_Variant")
    caption(s, 6.90, 4.95, 5.88, 0.52,
            "Run in the coupled model before the freeze: 100 pins, 2 × 2 × 20 mm. It came out %d%% worse."
            % pin_pct, "P3_CapVariant")

    statement(s, 0.55, 5.60, 6.10, 0.92,
              "The 1D screen put pins and lattice %d\u2013%d%% behind straight fins; the coupled run put the pin "
              "array %d%% behind. Both decisions came before the freeze."
              % (worst[0], worst[1], pin_pct), "P3_Decision", size=15)
    add_note_box(s, 6.90, 5.60, 5.88, 0.92,
                 "h = 30 / 50 / 80 is for h-only models: with solid-fluid coupling run, no check needed.",
                 "P3_HSource")
    set_notes(s, 3)
    return s


# ===========================================================================
# Slide 4 - the conjugate model (Speaker B)
# ===========================================================================
def build_p4(prs):
    s = add_slide(prs)
    header(s, 4, "Conjugate CFD: flow and heat solved together",
           "No assumed heat transfer coefficient: the flow is solved, and it carries the heat away.")
    footer(s, "Sources: report §2.1 (L1 boundaries, 7.46 CFM), §3.2 (15.7 Pa and 17.2 Pa); report Fig. 5 redrawn", 4)

    pic(s, GEN, "domain.png", 0.55, BODY_Y, 5.75, 3.60, "P4_Domain")
    pic(s, GEN, "dp.png", 6.70, BODY_Y, 6.08, 3.60, "P4_Dp")

    facts = [("2.2 m/s", "inlet over the 40 × 40 mm face, 25 °C"),
             ("7.46 CFM", "≈ 19% of the fan's rated flow: a through-sink check"),
             ("15.7 Pa", "pressure drop across the sink (L1 model)")]
    for i, (v, l) in enumerate(facts):
        stat(s, 0.55 + i * 2.89, 5.62, 2.75, 1.00, v, l, "P4_Stat%d" % (i + 1))
    if FLOW:
        stat(s, 9.22, 5.62, 3.56, 1.00, FLOW + "%",
             "of the inlet flow passes through the fins (92 × 92 mm model)", "P4_Flow", color=GREEN)
    else:
        add_slot(s, 9.22, 5.62, 3.56, 1.00, "S-FAN", "Flow split in the 92 × 92 mm fan domain")
    set_notes(s, 4)
    return s


# ===========================================================================
# Slide 5 - checks: mesh, power, 1D and domain (Speaker B)
# ===========================================================================
def build_p5(prs):
    s = add_slide(prs)
    header(s, 5, "Three meshes, two powers: fine mesh adopted",
           "R_{hs} moves about 10% from the coarse to the fine mesh; the fine level is the one reported.")
    footer(s, "Sources: report §2.3 and Table 2 (meshes at 88 W), §3.1 (65 W, fine mesh), §3.3 (1D against CFD); COMSOL mesh plots", 5)

    pic(s, GEN, "mesh.png", 0.55, BODY_Y, 5.81, 2.90, "P5_Chart")
    caps(s, 0.55, 4.80, 3.00, "COMSOL MESH VIEWS", SLOT_TEXT, "P5_CapViews")
    for i, (tag, label) in enumerate([("a", "Coarse"), ("b", "Medium"), ("c", "Fine (adopted)")]):
        x = 0.55 + i * 2.00
        pic(s, GEN, "mesh_%s.png" % tag, x, 5.08, 1.85, 1.30, "P5_Mesh%s" % tag.upper())
        t = add_text(s, x, 6.40, 1.85, 0.24, name="P5_Cap%s" % tag.upper(), label="mesh caption")
        pr = para(t, first=True)
        run(pr, label, 15, NAVY, bold=True)

    kpis = [("+5.27%", "R_{hs} change, coarse → medium", "mesh study at 88 W", NAVY),
            ("+4.42%", "R_{hs} change, medium → fine", "mesh study at 88 W", NAVY),
            ("1.9%", "R_{hs} change, 65 W against 88 W", "fine mesh", GREEN),
            ("5%", "1D estimate against CFD", "1.530 against 1.606 K/W at 65 W, fine mesh", GREEN)]
    for i, (v, l, sub, c) in enumerate(kpis):
        y = BODY_Y + i * 0.90
        t = add_text(s, 7.25, y + 0.06, 2.10, 0.78, anchor=MSO_ANCHOR.MIDDLE,
                     name="P5_Kpi%dV" % (i + 1), label="KPI %d value" % (i + 1))
        pr = para(t, first=True, spacing=0.95)
        run(pr, v, 32, c, bold=True)
        t = add_text(s, 9.45, y + 0.06, 3.33, 0.78, anchor=MSO_ANCHOR.MIDDLE,
                     name="P5_Kpi%dL" % (i + 1), label="KPI %d label" % (i + 1))
        pr = para(t, first=True, spacing=1.0)
        run(pr, l, 15, NAVY)
        pr = para(t, before=3, spacing=1.0)
        run(pr, sub, 12, SLOT_TEXT)
        hairline(s, 7.25, y + 0.90, 5.53, "P5_Rule%d" % (i + 1))
    caption(s, 7.25, 5.56, 5.53, 1.06,
            "Mesh study at 88 W: R_{hs} 1.4268 → 1.5061 → 1.5757 K/W; T_{base,avg} 423.71 → 430.69 → "
            "436.81 K. Both steps exceed the 2% criterion, so the fine level is adopted as the most "
            "conservative.", "P5_Note")
    set_notes(s, 5)
    return s


# ===========================================================================
# Slide 6 - predicted performance (Speaker B)
# ===========================================================================
def build_p6(prs):
    s = add_slide(prs)
    header(s, 6, "Predicted 129.4 °C at 65 W; 1.606 K/W for the sink",
           "Conjugate model on the fine mesh, through-sink inlet: 65 W on the contact face, air in at 2.2 m/s.")
    footer(s, "Sources: report §3.1 (65 W and 88 W results, L1 CHT, fine mesh), §2.2 (inlet area); COMSOL result plot, report Fig. 4a", 6)

    pic(s, GEN, "gauge.png", 0.55, BODY_Y, 7.17, 3.67, "P6_Gauge")
    add_rect(s, 0, 5.62, 7.95, 1.00, fill=SLOT_FILL, line=None, name="P6_Band")
    limits = [("1.49×", "the 95 °C target of 1.077 K/W", RED),
              ("16 W/(m·K)", "316L conductivity limits the fins", NAVY),
              ("10.6%", "net top opening vs fan face (area ratio)", NAVY)]
    for i, (v, l, c) in enumerate(limits):
        x = 0.55 + i * 2.45
        t = add_text(s, x, 5.68, 2.30, 0.36, name="P6_Stat%dV" % (i + 1), label="limit %d value" % (i + 1))
        pr = para(t, first=True, spacing=0.95)
        run(pr, v, 20, c, bold=True)
        caption(s, x, 6.06, 2.30, 0.52, l, "P6_Stat%dL" % (i + 1))

    pic(s, ASSETS, "p4_temp_a.png", 8.10, BODY_Y, 4.68, 4.35, "P6_TempField")
    caption(s, 8.10, 6.14, 4.68, 0.50,
            "Surface temperature at 65 W, fine mesh (COMSOL, unmodified; scale in K).", "P6_CapField")
    set_notes(s, 6)
    return s


# ===========================================================================
# Slide 7 - L-PBF build (Speaker C)
# ===========================================================================
def build_p7(prs):
    s = add_slide(prs)
    header(s, 7, "Printed upright at E = 66.7 J/mm³",
           "E = P / (v · t · h) puts the process point inside the 316L window of 60–100 J/mm³.")
    footer(s, "Sources: report §4 and Table 4 (orientation, parameters, scan strategy; Fig. 6 redrawn), §5 and Table 5 (CAD-to-part points)", 7)

    pic(s, GEN, "window.png", 0.55, BODY_Y, 5.30, 3.45, "P7_Window")
    note = RES.get("caliper_note", "")
    if PHOTO:
        if note:
            pic(s, BASE, RES["part_photo"], 6.30, BODY_Y, 3.05, 2.95, "P7_Part")
            caption(s, 6.30, 4.82, 3.05, 0.46, note, "P7_CapPart")
        else:
            pic(s, BASE, RES["part_photo"], 6.30, BODY_Y, 3.05, 3.45, "P7_Part")
    else:
        add_slot(s, 6.30, BODY_Y, 3.05, 3.45, "S-PART",
                 "Photo of the printed part", "with caliper dimensions")
    caps(s, 9.70, BODY_Y, 3.08, "PRINT RECORD", GOLD, "P7_CapRecord")
    record = [("200 W", "laser power P"), ("1000 mm/s", "scan speed v"),
              ("0.10 mm", "hatch spacing"), ("30 µm", "layer thickness"),
              ("67°", "stripe rotation per layer")]
    for i, (v, l) in enumerate(record):
        y = 2.12 + i * 0.63
        t = add_text(s, 9.70, y + 0.02, 3.08, 0.34, name="P7_Rec%dV" % (i + 1), label="record %d value" % (i + 1))
        pr = para(t, first=True, spacing=0.95)
        run(pr, v, 20, GOLD, bold=True)
        caption(s, 9.70, y + 0.36, 3.08, 0.25, l, "P7_Rec%dL" % (i + 1))
        hairline(s, 9.70, y + 0.63, 3.08, "P7_RecRule%d" % (i + 1))

    caps(s, 0.55, 5.36, 6.00, "CAD-TO-PART: TWO POINTS TO CHECK", SLOT_TEXT, "P7_CapCheck")
    pic(s, GEN, "bridge_top.png", 0.55, 5.64, 0.98, 0.98, "P7_Bridge")
    caption(s, 1.75, 5.64, 4.55, 0.98,
            "(i) The land bridges the fin gaps in 2.167 mm spans: the undersides are the place to look.",
            "P7_Pt1")
    pic(s, GEN, "cavity_section.png", 6.95, 5.64, 1.25, 0.98, "P7_Cavity")
    caption(s, 8.45, 5.64, 4.33, 0.98,
            "(ii) Fin tips sit 2 mm below the land: a 36 × 36 × 2 mm recess faces the fan hub.", "P7_Pt2")
    set_notes(s, 7)
    return s


# ===========================================================================
# Slide 8 - the test block: what the rig will measure (Speaker C)
# ===========================================================================
def build_p8(prs):
    s = add_slide(prs)
    header(s, 8, "After the talks: what the rig will measure",
           "Talks first, testing after (course guide §3): how the part is scored, and how we compare.")
    footer(s, "Sources: course guide §3 (procedure and data sheet) and §3.1 (metrics); report §1 (metric definitions, CAD mass)", 8)

    pic(s, COURSE, "p6_img1_Image57.jpg", 0.55, BODY_Y, 3.55, 2.66, "P8_Board")
    pic(s, COURSE, "p5_img1_Image54.jpg", 4.25, BODY_Y, 2.05, 2.66, "P8_FanRef")
    caption(s, 0.55, 4.54, 5.75, 0.50,
            "The course test board (guide Fig. 4) and the stock aluminium cooler that sets ΔT_{ref}.",
            "P8_CapPhotos")
    for i, lines in enumerate([("Mount", "0–2 min"), ("Load", "2–5 min"), ("Score", "5–6 min"), ("Swap", "6–7 min")]):
        chevron(s, 0.55 + i * 1.36, 5.18, 1.62, 0.82, lines, "P8_Chev%d" % (i + 1))
    caption(s, 0.55, 6.10, 5.75, 0.52,
            "About 7 minutes per team on one rig; the score is the average of the final 60 s, load still on.",
            "P8_CapProtocol")

    pic(s, GEN, "compare.png", 6.65, BODY_Y, 6.13, 1.70, "P8_Compare")
    TX, TW = 6.65, 6.13
    gf = add_table(s, TX, 3.70, [0.95, 3.00, 2.18], [0.40, 0.66, 0.50, 0.66], "P8_Table")
    for c, text in enumerate(["Metric", "How the course scores it", "From our side"]):
        fill_cell(gf, 0, c, text, size=12, bold=True, borders={"T": THICK, "B": LINE})
    fill_cell(gf, 1, 0, "R_{eff}", bold=True)
    fill_cell(gf, 1, 1, "(T_{CPU,avg} − T_{amb,avg}) / P_{CPU,avg}, final 60 s")
    fill_cell(gf, 1, 2, "1.606 K/W is R_{hs}, the sink body alone")
    fill_cell(gf, 2, 0, "ρ_{rel}", bold=True)
    fill_cell(gf, 2, 1, "m / 512 g, weighed part")
    fill_cell(gf, 2, 2, "weighed: %.3f (%s g)" % (float(MASS) / 512.0, MASS) if MASS else "CAD 0.271 (138.6 g)")
    fill_cell(gf, 3, 0, "FoM", bold=True, borders={"B": THICK})
    fill_cell(gf, 3, 1, "(ΔT_{ref} − ΔT_{eff}) / ρ_{rel}; ΔT_{ref} from the stock cooler", borders={"B": THICK})
    fill_cell(gf, 3, 2, "Computed after the test", borders={"B": THICK})
    statement(s, TX, 6.02, TW, 0.60,
              "R_{hs} and R_{eff} are different quantities: compared with the difference stated, never subtracted.",
              "P8_Scope")
    set_notes(s, 8)
    return s


BUILDERS = [build_p1, build_p2, build_p3, build_p4, build_p5, build_p6, build_p7, build_p8]

# ===========================================================================
# Speaker notes: EN script (what to say) + CN guide (how to say it)
# ===========================================================================
FAM = CAND["families"]
SEG_GAP = round((FAM[1]["rel"] - 1) * 100)
WORST = sorted(round((f["rel"] - 1) * 100) for f in FAM[2:])
BEST_R = ", ".join("%.3f" % f["r"] for f in FAM)
BEST_M = ", ".join("%.0f" % f["mass"] for f in FAM)
N_ALL = " / ".join(str(f["n"]) for f in FAM)
N_OK = " / ".join(str(f["n_ok"]) for f in FAM)

QA_H = ("Q: Where is the h = 30 / 50 / 80 check?  A: " + (
    "On a separate solid model, with h on the air-exposed surfaces only: R_hs is %s K/W at h = 30, 50 and 80 (65 W)."
    % ", ".join("%.2f" % v for v in SOLID) if SOLID else
    "Not needed for us: the instructor answered in writing on 2026-12-06 that a model coupling heat transfer in "
    "solid and fluid needs no h-value check; those values are for uncoupled, heat-transfer-only runs. The 1D trend, "
    "2.07 / 1.53 / 1.19 K/W, is still shown on the slide as a 1D estimate."))
QA_FLOW = ("Q: How much of the inlet flow passes through the fins?  A: %s%% in the 92 × 92 mm flow model "
           "(inlet 0.02205 kg/s, 40 CFM)." % FLOW if FLOW else
           "Q: How much of the inlet flow passes through the fins?  A: The 92 × 92 mm flow model gives that "
           "number; until it is in team_results.csv, say only that 10.6% on slide 6 is an area ratio.")
QA_MASS = ("Q: Is the mass weighed?  A: Yes: %s g, so ρ_rel = %.3f (m / 512 g)." % (MASS, float(MASS) / 512.0)
           if MASS else
           "Q: Is the mass weighed?  A: 138.6 g is the CAD value; the scored ρ_rel uses the weighed mass over 512 g.")

NOTES = {
    1: [
        ("[EN script]", True),
        ("Good morning. Our project is a heat sink for a 65-watt CPU, printed in 316L. Bottom left is the brief "
         "from the course: a fan on top, blowing air down through the sink. Top right is what we built: thirteen "
         "straight fins on a two-millimetre base, under a land ring that seats the fan. We will walk through four "
         "parts: the design, the CFD check, the build, and the test plan.", False),
        ("[中文要点]", True),
        ("开场三句：①左下是课程要求（风扇上置、向下吹风、侧向出风）；②右上是我们的零件，一句话交代几何："
         "13 片直鳍、2 mm 底座、顶圈承风扇；③指右侧路线图说明全片分四段：设计 → 仿真 → 打印 → 测试。"
         "不逐个念数字，数字留给后面各页。", False),
        ("[工况 Conditions]", True),
        ("13 fins 1.0 × 40 × 26 mm, pitch 3.167 mm, gap 2.167 mm; base 2 mm; land ring 2 mm with a 36 × 36 mm opening; "
         "CAD volume 17,328 mm³; 138.6 g at 8.0 g/cm³; ρ_rel = 138.6 / 512 = 0.271 (CAD design value). "
         "出处：报告 §1（L11–13）；课程 Fig. 3（L115–117）。", False),
        ("[备答 Q&A]", True),
        (QA_MASS, False),
        ("Q: Why 30 mm and not the full 40 mm box?  A: The design is 2 + 26 + 2 = 30 mm tall; the other 10 mm of the "
         "envelope is unused in this version.", False),
        ("[换页 Transition]", True),
        ("“First, why it has this shape.” (A continues)", False),
    ],
    2: [
        ("[EN script]", True),
        ("The shape follows the course interfaces. The base is a solid two-millimetre plate, flat on the CPU. On top, "
         "a land ring gives the fan one flat seat, with the fin tips two millimetres below it. Between them, twelve "
         "straight channels, open at both ends: air enters at the top, leaves at the sides, and powder escapes after "
         "printing. The fins are one millimetre thick. That gives a relative density of 0.271, inside the course's "
         "0.15 to 0.40 band for a good fin field.", False),
        ("[中文要点]", True),
        ("对着右表讲“课程要求 → 本件怎么做”，不逐字念。重点三句：①顶圈给风扇一个平面座位，鳍尖比顶圈低 2 mm；"
         "②12 条直缝两端开口，进风出风兼清粉；③ρ_rel 0.271 落在课程 0.15–0.40 的“good fin field”区间"
         "（称重后这个数换成 m / 512 g）。深槽只当加工性论据讲一句：316L 里 2.167 × 26 mm 的槽铣削不现实，"
         "L-PBF 一次成形、没有接触热阻；不当 AM 专属特征讲。", False),
        ("[工况 Conditions]", True),
        ("Geometry per report §1 (L13): 2.0 mm base; 13 fins 1.0 × 40 × 26 mm; land ring 40 × 40 × 2 mm, top at z = 30 mm, "
         "fin tips at z = 28 mm; 36 × 36 mm opening. Course guide L45–53 (interfaces), L97–106 (minimum feature 0.30 mm, "
         "powder removal), L150 (ρ_rel 0.15–0.40 for a good fin field). 出处：报告 §1、§4（L86）。", False),
        ("[备答 Q&A]", True),
        ("Q: Are the fin tips coplanar with the land, as the guide asks?  A: No. The tips are 2 mm below the land top; "
         "the fan seats on the ring, and the recess is one of the two points on slide 7.", False),
        ("Q: Is 0.271 the scored value?  A: " + ("It now comes from the weighed mass, %s g over 512 g." % MASS if MASS
                                                else "It is the CAD value. The scored ρ_rel uses the weighed mass over 512 g."), False),
        ("Q: Do the deep channels count as the AM feature?  A: They are hard to mill in 316L and L-PBF forms them in one "
         "piece, which is why the process suits the part. We do not present them as an AM-specific feature; that is "
         "answered with the screen on the next slide.", False),
        ("[换页 Transition]", True),
        ("“How did we settle on straight fins of this size?” (A continues)", False),
    ],
    3: [
        ("[EN script]", True),
        ("We screened four topology families with a one-dimensional model, %d candidates in all. Straight fins came "
         "out lowest; pins and lattice were %d to %d percent worse. Then we ran the pin array itself in the coupled "
         "model, on the same 65 watts and the same inlet: %d percent worse than the straight-fin design. That is the "
         "decision we made before the freeze: keep straight fins."
         % (CAND["rows"], WORST[0], WORST[1], int(round((PIN["R"] / 1.606 - 1) * 100))), False),
        ("[中文要点]", True),
        ("左图：四个拓扑族各取“可打印且未淘汰”里最好的一个，同一个 1D 模型，共 %d 个候选；直翅最低，分段鳍差 %d%% 以内，"
         "针阵列和点阵差 %d–%d%%。右图：真正跑过的候选——100 根 2 × 2 × 20 mm 方柱，同样的 65 W、2.2 m/s、无重力，"
         "算出来 %.3f K/W，比直翅的 1.606 差 %d%%，所以没打印它。这就是“仿真结果改变了设计决策”的那一步，"
         "讲的时候要把这句说出来。口径：①1D 筛选和共轭算例是两件事，别说混；②1D 里的直翅是 16–28 片、0.8 mm，"
         "不是打印的 13 片件，图上做了归一化，不和 1.606 直接比；③右下那句话是老师 2026-12-06 的书面答复。"
         % (CAND["rows"], SEG_GAP, WORST[0], WORST[1], PIN["R"], int(round((PIN["R"] / 1.606 - 1) * 100))), False),
        ("[工况 Conditions]", True),
        ("1D topology sweep (team data, 2026-11-27): %d rows; per family (straight / segmented / pins / lattice) "
         "screened %s, printable and not eliminated %s; bars = lowest R_hs of the latter, %s K/W, mass %s g; "
         "one 1D series model, each at its own fan operating point. Pin variant (team run, 2026-12-06): 100 pins "
         "2 x 2 x 20 mm at 4 mm pitch on a 40 x 40 x 2 mm base, 65 W, inlet 2.2 m/s, no gravity; T_base,avg = "
         "421.20 K, R_hs = %.4f K/W, mass 89.6 g, rho_rel 0.175. Domain 39,329 mm3 (COMSOL). "
         "1D h-trend 2.07 / 1.53 / 1.19 K/W at h = 30 / 50 / 80 (report L67). "
         "Instructor's written answer (course consultation, 2026-12-06): with heat transfer in solid and fluid coupled, no h-value check is "
         "needed; the listed h values are for uncoupled heat-transfer-only runs. "
         "出处：final_project/topology_sweep_results.csv；报告 §3.1；课程 §2.1–2.2（L89–91）；邮件答复 2026-12-06。" % (CAND["rows"], N_ALL, N_OK, BEST_R, BEST_M, PIN["R"]), False),
        ("[备答 Q&A]", True),
        ("Q: Is there an AM-specific feature?  A: Not in the printed part: it keeps straight fins. The pin array was "
         "the AM candidate we actually ran, and it came out %d percent worse; lattice and segmented fins were screened "
         "in the 1D model and were no better either." % int(round((PIN["R"] / 1.606 - 1) * 100)), False),
        ("Q: Why does the screen read about 1.06 K/W while slide 6 reads 1.606?  A: Different geometry and model. The "
         "screen rows are 16-28 fins of 0.8 mm, 28 mm tall, without a land ring, in a 1D model; 1.606 is the "
         "conjugate model on the printed 13-fin part.", False),
        ("Q: Did simulation drive the design?  A: Yes. The 100-pin array was built and run in the coupled model before "
         "the freeze, at 65 W and 2.2 m/s; it gave %.3f K/W against 1.606 for the straight-fin design, so it was "
         "dropped and the straight-fin part was printed." % PIN["R"], False),
        (QA_H, False),
        ("[换页 Transition]", True),
        ("“[Speaker B] now takes you through the model behind these numbers.” (A → B)", False),
    ],
    4: [
        ("[EN script]", True),
        ("This is the model: conjugate heat transfer, so the heat transfer coefficient is an output, not an input. "
         "65 watts enter through the contact face. Air comes in from a forty-millimetre face at 2.2 metres per second "
         "and leaves through the four sides at zero pressure. That is 7.46 CFM, about nineteen percent of the fan's "
         "rated flow, so it is a through-sink check. The pressure drop across the sink is 15.7 pascals.", False),
        ("[中文要点]", True),
        ("讲模型边界：CHT（h 是输出不是输入）；65 W 接触面；40×40 入口 2.2 m/s、25 °C；四侧 0 Pa；重力未开。"
         "7.46 CFM 约为额定 40 CFM 的 19%，说成“过鳍校核（through-sink check）”即可，一句带过。压降两点：15.7 Pa（L1）、"
         "17.2 Pa（41×41）。右下：92 mm 风扇域的过鳍流量比例填进 team_results.csv 后，灰框自动换成百分比数字。", False),
        ("[工况 Conditions]", True),
        ("Inlet 40 × 40 mm at 2.2 m/s = 7.46 CFM; the 41 × 41 mm case carries 7.84 CFM; Δp 15.7 Pa (L1, 65 W fine-mesh "
         "inlet mean pressure) and 17.2 Pa (41 × 41 case); 316L k = 16 W/(m·K). 出处：报告 §2.1、§3.2（L36、L70）。", False),
        ("[备答 Q&A]", True),
        ("Q: Why 40 × 40 and not 92 × 92?  A: The model sends the whole inlet through the sink, so it is a through-sink "
         "check. The 92 × 92 mm flow model adds the bypass.", False),
        ("Q: Where is h = 50?  A: h is solved, not prescribed. The course's h = 50 baseline and the 30/50/80 check use a "
         "separate solid model (slide 3).", False),
        ("Q: Is 15.7 Pa the fan operating point?  A: No, it is the through-sink check; the 40 CFM point is not modelled.", False),
        (QA_FLOW, False),
        ("[换页 Transition]", True),
        ("“How far can that model be trusted? Several checks.” (B continues)", False),
    ],
    5: [
        ("[EN script]", True),
        ("Three checks. The mesh: three levels from 319,600 to 4.85 million elements, with element quality "
         "improving as the mesh refines. The resistance rises with each refinement, five percent and then "
         "four point four, so we report the fine level, the most conservative. Second, power: at 65 and at 88 watts "
         "the resistance differs by under two percent. Third, the 1D estimate lands within five percent of the CFD "
         "value.", False),
        ("[中文要点]", True),
        ("三档网格的最小单元质量随加密上升（0.0463 → 0.0819）；R 随加密上升 5.27% / 4.42%，采用细档（三档里最保守）。"
         "2% 判据未达到，照实说一句“still above the 2% criterion”，不展开、不说“网格无关”。功率校核：65 W 与 88 W 的 R 相差 1.9%。"
         "第四个数字：1D 估算 1.530 与 CFD 1.606 相差 5% 以内；不要说“CFD 验证了设计”。图里与注里的网格值都是 88 W。", False),
        ("[工况 Conditions]", True),
        ("At 88 W: R_hs 1.4268 / 1.5061 / 1.5757 K/W; T_base,avg 423.71 / 430.69 / 436.81 K; minimum quality "
         "0.0463 / 0.0579 / 0.0819. 65 W on the fine mesh: 1.606 K/W, 1.9% from the 88 W value. 1D estimate 1.530 K/W "
         "(fixed mass flow 0.00370 kg/s, h = 50); 41 × 41 case at 65 W: 1.5812 K/W (−1.5% from 1.606). "
         "出处：报告 §2.3 与 Table 2（L40）、§3.1（L67–68）、§3.3 与 Table 3（L72）。", False),
        ("[备答 Q&A]", True),
        ("Q: Is the mesh independent?  A: Not by the 2% criterion: the last step is still 4.42%. The fine level is adopted "
         "and the step is declared.", False),
        ("Q: 4.41% or 4.42%?  A: 4.42% by (1.5757 − 1.5061) / 1.5757; the report text says 4.41% and should be harmonised.", False),
        ("Q: Would a finer mesh change the verdict?  A: Not run beyond the fine level.", False),
        ("Q: Did any candidate get dropped on CFD evidence?  A: Yes: the 100-pin array was run in the coupled model "
         "before the freeze and came out 18% worse than the straight-fin design, so it was not printed.", False),
        ("[换页 Transition]", True),
        ("“So here is what the model predicts.” (B continues)", False),
    ],
    6: [
        ("[EN script]", True),
        ("At 65 watts on the fine mesh, the base averages 129.4 degrees Celsius, and the heat-sink resistance is 1.606 "
         "kelvin per watt. The allowable rise is 70 kelvin, which would need 1.077, so this is 1.49 times higher; at the "
         "88-watt peak it reaches 163.7 degrees. Two things set that number: conduction along the 316L fins, about a "
         "tenth of copper, and the open inlet area, 10.6 percent of the fan face. This result covers the "
         "through-sink inlet; the 92-millimetre fan case has not been run.", False),
        ("[中文要点]", True),
        ("报主数字：65 W、细网格、CHT，基板平均 129.4 °C，R_hs 1.606 K/W，是 1.077 K/W 目标的 1.49 倍；88 W 峰值 163.7 °C。"
         "只说一次，语气是陈述结果，不是道歉。两个原因各一句：316L 导热（k = 16）和顶部净开口 ≈ 900 mm²（10.6%，面积比）。"
         "工况限定一句带过：过鳍入口，92 mm 风扇算例未做。129.4 °C 是基板平均温度，不是 CPU 温度。", False),
        ("[工况 Conditions]", True),
        ("R_hs = (402.55 − 298.15) / 65 = 1.606 K/W; T_max 405.28 K; target (95 − 25) / 65 = 1.077 K/W; 88 W: T_base,avg "
         "436.81 K (163.7 °C), R_hs 1.5757 K/W on the fine mesh. Net top opening ≈ 900 mm² (36 × 36 opening minus 11 fin "
         "tops) against a fan face of 8,464 mm²; hub Ø33–41 mm assumed. 出处：报告 §3.1（L67）、§2.2（L38）。", False),
        ("[备答 Q&A]", True),
        ("Q: Is 129.4 °C the CPU temperature?  A: No, it is the base average of the heat-sink model; the CPU runs hotter "
         "once grease and contact are included.", False),
        ("Q: Would more airflow fix it?  A: Not on its own; the 1D trend on slide 3 shows diminishing returns because "
         "conduction is the bottleneck.", False),
        ("Q: Is 10.6% the flow ratio?  A: No, an area ratio. The flow split comes from the 92 × 92 mm model.", False),
        ("[换页 Transition]", True),
        ("“That is the prediction. [Speaker C] covers how the part was built and how it will be tested.” (B → C)", False),
    ],
    7: [
        ("[EN script]", True),
        ("The part was built by laser powder bed fusion in 316L, with the base flat on the platform and the fins growing "
         "upright, so they are self-supporting vertical walls. The recorded parameters are 200 watts, one metre per "
         "second, 0.1 millimetre hatch and 30-micron layers, with the hatch rotated 67 degrees between layers. That puts "
         "the volumetric energy density at 66.7 joules per cubic millimetre, inside the 316L literature window of 60 to "
         "100. Two contour passes and a chessboard field in the base are there to limit residual stress. For the "
         "CAD-to-part comparison "
         "we look at two points: the land bridges over the fin gaps, and the two-millimetre recess above the fin tips.", False),
        ("[中文要点]", True),
        ("参数来自打印记录；E = 66.7 J/mm³ 在 316L 文献窗口 60–100 的中下部，但 E 本身不证明打印质量，只用于定位。"
         "取向：基板平放、鳍片竖直，自支撑，无需内部支撑。最后两句用平常语气讲“看哪里”：顶圈在鳍缝上的搭桥下表面、"
         "鳍尖上方的凹腔。实物照片：存到 assets/ 下并把文件名填进 team_results.csv 的 part_photo，灰框自动换成照片；"
         "卡尺一行填 caliper_note。", False),
        ("[工况 Conditions]", True),
        ("E = P / (v · t · h) = 200 / (1000 × 0.03 × 0.10) = 66.7 J/mm³; line energy P / v = 0.20 J/mm. Scan strategy: "
         "2 contour passes, stripe hatch rotated 67° between layers, chessboard base field, contour/skin 10–20% lower energy "
         "on thin walls, raft and edge supports at the base edges. Points to inspect: (i) about 20 land bridges of 2.167 mm, "
         "above the < 1 mm rule of thumb; (ii) fin tips 2 mm below the land top. 出处：报告 §4（L86–88）、§5 与 Table 5。", False),
        ("[备答 Q&A]", True),
        ("Q: Does E = 66.7 J/mm³ prove good quality?  A: No; it only positions the point in the literature window.", False),
        ("Q: Where does the 60–100 J/mm³ window come from?  A: From the 316L process window cited in report §4; the "
         "course asks for a cited window, so name that reference once the report side has added it.", False),
        ("Q: Why keep the bridges?  A: The land ring is the fan seat; it spans the gaps and is declared as a print-risk point.", False),
        (QA_MASS, False),
        ("[换页 Transition]", True),
        ("“The part is built. The last slide is how it will be tested.” (C continues)", False),
    ],
    8: [
        ("[EN script]", True),
        ("Last, the testing block. Talks come first and the test follows, so no team has a measured number yet. Each "
         "team gets about seven minutes on one rig: two minutes to mount, four minutes under load, one minute to swap. "
         "The score is the average of the final sixty seconds. From that, the course computes R_eff, the resistance of "
         "the whole mounted system, the relative density from the weighed mass, and a figure of merit against the stock "
         "cooler. One point for reading the result: our 1.606 is the sink body alone. The measured number also carries "
         "the grease and the real fan flow, so the two are compared with that difference stated, not subtracted. "
         "Thank you.", False),
        ("[中文要点]", True),
        ("先说明日程：课程安排是先讲后测（课程指南第 3 节），所以今天没有实测值，这一页只讲“测什么、怎么算”。"
         "流程（课程原表）：0–2 分钟安装与基线、2–5 分钟满载、5–6 分钟计分（末 60 秒平均，负载不停）、6–7 分钟换件，共约 7 分钟。指标：R_eff（整机）、ρ_rel（称重/512 g）、"
         "FoM（对原装散热器）。最后一句：1.606 是本体 R_hs，与整机 R_eff 不是同一个量，对照时把差别说清楚，不相减。"
         "幻灯片上没有任何实测值，也不要口头预报结果。", False),
        ("[工况 Conditions]", True),
        ("Course guide L39–40 (8 min talks, then supervised testing), L124–137 (7 min per team: 0–2 mount, 2–5 fixed load, "
         "5–6 scoring interval = final 60 s, 6–7 swap), L140–161 (R_eff, ρ_rel, FoM); same CPU, board, BIOS, fan and grease "
         "for every team. 出处：课程 §3、§3.1；报告 §1（指标定义）、§6。", False),
        ("[备答 Q&A]", True),
        ("Q: Where are your measured results?  A: The testing block follows the presentation block (course guide §3), so no "
         "team has data during the talks. We compare on the course data sheet right after our slot.", False),
        ("Q: Is P_CPU the 65 W TDP?  A: No. The rubric marks down TDP used instead of the measured package power, so the "
         "data sheet uses the logged package power.", False),
        ("Q: What do you predict for R_eff?  A: We have not published an R_eff number. 1.606 K/W is the sink body alone "
         "under the modelled through-sink condition; the measured R_eff also includes the TIM and the real fan flow.", False),
        (QA_MASS, False),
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


def check_min_font():
    small = []
    for rec in _REC:
        for pr in rec.paras:
            for _, size, _ in pr.segs:
                if size < MIN_PT:
                    small.append("%s %.0fpt" % (rec.label, size))
    return sorted(set(small))


def _box(sh):
    return (sh.left / 914400.0, sh.top / 914400.0,
            (sh.left + sh.width) / 914400.0, (sh.top + sh.height) / 914400.0)


def _overlap_area(a, b):
    dx = min(a[2], b[2]) - max(a[0], b[0])
    dy = min(a[3], b[3]) - max(a[1], b[1])
    return dx * dy if dx > 0 and dy > 0 else 0.0


def check_overlap(prs):
    """Text-bearing shapes must not sit on each other or on a picture."""
    bad = []
    for n, slide in enumerate(prs.slides, 1):
        texts, pics = [], []
        for sh in slide.shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pics.append((sh.name, _box(sh)))
            elif sh.name.endswith("_tag"):
                continue        # a slot's own ID tag sits inside that slot by design
            elif (getattr(sh, "has_table", False) and sh.has_table) or (
                    sh.has_text_frame and sh.text_frame.text.strip()):
                texts.append((sh.name, _box(sh)))
        for i in range(len(texts)):
            for j in range(i + 1, len(texts)):
                a, b = texts[i], texts[j]
                if a[0].startswith("P8_Chev") and b[0].startswith("P8_Chev"):
                    continue        # chevrons overlap by design
                if _overlap_area(a[1], b[1]) > 0.01:
                    bad.append("P%d text on text: %s / %s" % (n, a[0], b[0]))
            for p in pics:
                if _overlap_area(texts[i][1], p[1]) > 0.01:
                    bad.append("P%d text on picture: %s / %s" % (n, texts[i][0], p[0]))
    return bad


OLD_NUMBERS = ("1.6062", "4.41", "322 ", "127.4", "1.46", "400.57")
BANNED = ("waiv", "exempt", "optimi", "mesh-independent", "mesh independent",
          "meets the", "bypass", "89%", "pending", "backfill", "12-07", "no am-specific")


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
            if slot not in names:
                fail.append("P%d is missing slot %s" % (n, slot))
        if n_pic < MIN_PIC[n]:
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
        print("  P%d  %d pictures | %4d slide chars | script %3d words / %d s" % (
            n, n_pic, len(flat), words, SECONDS[n]))
    total = sum(SECONDS.values())
    print("timing: %d s total (+30 s buffer = %d s); per speaker %s" % (total, total + 30, per_speaker))
    if total != 330 or sorted(per_speaker.values()) != [110, 110, 110]:
        fail.append("timing is not 330 s split 110/110/110")
    small = check_min_font()
    if small:
        fail.append("text below %d pt: %s" % (MIN_PT, ", ".join(small[:8])))
    for item in check_overlap(prs):
        fail.append(item)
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
    todo = team_data.missing(RES)
    if todo:
        print("still blank in team_results.csv (shown as grey slots, never invented):")
        for item in todo:
            print("  - " + item)
    sys.exit(0 if (ok and bad == 0) else 1)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    main()
