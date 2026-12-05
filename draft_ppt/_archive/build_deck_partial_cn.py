"""SMMG3810 roadshow deck v0.1 — page functions, built page by page.

Usage:
    python -I build_deck.py                # build all pages + self-check
    python -I build_deck.py --pages 1      # build only page 1 (for layout checks)
"""
import argparse
import os
import re
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt
from lxml import etree
from PIL import Image

BASE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(BASE, "assets")
OUT = os.path.join(BASE, "SMMG3810_roadshow_v0.1.pptx")

# ---- palette (four colours + slot greys + white) -------------------------
NAVY = RGBColor(0x24, 0x36, 0x4A)
RED = RGBColor(0x78, 0x3E, 0x42)
GOLD = RGBColor(0x74, 0x5C, 0x36)
GREEN = RGBColor(0x35, 0x54, 0x49)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SLOT_FILL = RGBColor(0xF1, 0xF2, 0xF3)
SLOT_LINE = RGBColor(0x73, 0x7B, 0x84)
SLOT_TEXT = RGBColor(0x46, 0x51, 0x5B)

CJK_RE = re.compile(r"[\u4e00-\u9fff]")
TOTAL_SLIDES = 6


# ---- low level helpers ---------------------------------------------------
def set_run_font(run, size, color=NAVY, bold=False, latin="Arial",
                 ea="Microsoft YaHei"):
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = color
    f.name = latin  # creates a:latin in the right position
    rPr = run._r.get_or_add_rPr()
    for tag, face in (("a:ea", ea), ("a:cs", latin)):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)


def add_text(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP, margins=(0.02, 0.02, 0.02, 0.02),
             name=None, wrap=True, fill=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    tf.vertical_anchor = anchor
    if fill is not None:
        tb.fill.solid()
        tb.fill.fore_color.rgb = fill
    if name:
        tb.name = name
    return tb


def para(tf, first=False, align=PP_ALIGN.LEFT, space_before=0, space_after=0,
         line_spacing=1.0):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    p.line_spacing = line_spacing
    return p


def run(p, text, size=18, color=NAVY, bold=False):
    r = p.add_run()
    r.text = text
    set_run_font(r, size, color, bold)
    return r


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


def add_rule(slide, x, y, w, h, color=NAVY, name=None):
    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = color
    sp.line.fill.background()
    sp.shadow.inherit = False
    if name:
        sp.name = name
    return sp


def add_arrow(slide, x1, y1, x2, y2, color=NAVY, width=2.0):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                      Inches(x2), Inches(y2))
    conn.line.color.rgb = color
    conn.line.width = Pt(width)
    ln = conn.line._get_or_add_ln()
    tail = etree.SubElement(ln, qn("a:tailEnd"))
    tail.set("type", "triangle")
    tail.set("w", "med")
    tail.set("len", "med")
    return conn


def add_line(slide, x1, y1, x2, y2, color=NAVY, width=0.75, dash=None):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                      Inches(x2), Inches(y2))
    conn.line.color.rgb = color
    conn.line.width = Pt(width)
    if dash is not None:
        conn.line.dash_style = dash
    return conn


def add_picture_fit(slide, path, bx, by, bw, bh):
    """Insert picture undistorted, centred inside the box."""
    iw, ih = Image.open(path).size
    s = min(bw / iw, bh / ih)
    w, h = iw * s, ih * s
    x = bx + (bw - w) / 2
    y = by + (bh - h) / 2
    return slide.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))


def add_slot(slide, x, y, w, h, name, main, helper=None, main_size=18,
             helper_size=14, align=PP_ALIGN.LEFT):
    add_rect(slide, x, y, w, h, fill=SLOT_FILL, line=SLOT_LINE, line_w=1.0,
             dash=MSO_LINE_DASH_STYLE.DASH, name=name)
    tb = add_text(slide, x + 0.10, y + 0.06, w - 0.20, h - 0.12,
                  anchor=MSO_ANCHOR.MIDDLE, margins=(0.02, 0.02, 0.0, 0.0))
    tf = tb.text_frame
    p = para(tf, first=True, align=align, line_spacing=1.0)
    run(p, main, main_size, SLOT_TEXT)
    if helper:
        p2 = para(tf, align=align, space_before=2, line_spacing=1.0)
        run(p2, helper, helper_size, SLOT_TEXT)


def set_cell_border(cell, edge, color=NAVY, width_pt=0.75):
    tcPr = cell._tc.get_or_add_tcPr()
    tag = {"L": "a:lnL", "R": "a:lnR", "T": "a:lnT", "B": "a:lnB"}[edge]
    for el in tcPr.findall(qn(tag)):
        tcPr.remove(el)
    ln = etree.Element(qn(tag))
    ln.set("w", str(int(round(width_pt * 12700))))
    ln.set("cap", "flat")
    ln.set("cmpd", "sng")
    ln.set("algn", "ctr")
    fill = etree.SubElement(ln, qn("a:solidFill"))
    clr = etree.SubElement(fill, qn("a:srgbClr"))
    clr.set("val", str(color))
    dash = etree.SubElement(ln, qn("a:prstDash"))
    dash.set("val", "solid")
    tcPr.insert(0, ln)


def style_table(graphic_frame):
    tbl = graphic_frame._element.graphic.graphicData.tbl
    for el in tbl.tblPr.findall(qn("a:tableStyleId")):
        tbl.tblPr.remove(el)
    tbl.firstRow = False
    tbl.horzBanding = False


def set_cell(cell, text_runs, align=PP_ALIGN.LEFT, size=18, fill=WHITE):
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill
    cell.margin_left = Inches(0.06)
    cell.margin_right = Inches(0.06)
    cell.margin_top = Inches(0.02)
    cell.margin_bottom = Inches(0.02)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.0
    for spec in text_runs:
        txt, col, bold = spec[0], spec[1], spec[2]
        sz = spec[3] if len(spec) > 3 else size
        r = p.add_run()
        r.text = txt
        set_run_font(r, sz, col, bold)


def frame_deck(prs):
    prs.slide_width = Emu(12192000)
    prs.slide_height = Emu(6858000)
    prs.core_properties.title = "SMMG3810 Roadshow v0.1"
    prs.core_properties.author = "SMMG3810 team"


def add_slide(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = WHITE
    return s


def add_header(slide, title, title_size=30):
    # title
    tb = add_text(slide, 0.55, 0.38, 12.23, 0.58, anchor=MSO_ANCHOR.MIDDLE,
                  margins=(0, 0, 0, 0))
    tf = tb.text_frame
    p = para(tf, first=True, line_spacing=0.95)
    run(p, title, title_size, NAVY, bold=True)
    # rule
    add_rule(slide, 0.55, 1.04, 12.23, 0.02, NAVY, name="TitleRule")


def add_footer(slide, evidence, page_no):
    tb = add_text(slide, 0.55, 6.87, 9.60, 0.31, anchor=MSO_ANCHOR.MIDDLE,
                  margins=(0, 0, 0, 0), name="FooterEvidence")
    tf = tb.text_frame
    p = para(tf, first=True, line_spacing=1.0)
    run(p, evidence, 10, GREEN)

    tb2 = add_text(slide, 10.70, 6.87, 2.08, 0.31, anchor=MSO_ANCHOR.MIDDLE,
                   margins=(0, 0, 0, 0), name="FooterPage")
    tf2 = tb2.text_frame
    p2 = para(tf2, first=True, align=PP_ALIGN.RIGHT, line_spacing=1.0)
    run(p2, f"{page_no} / {TOTAL_SLIDES}", 10, NAVY)


# ---- P1 ----------------------------------------------------------------
def build_p1(prs):
    s = add_slide(prs)
    add_header(s, "直鳍散热器的设计取舍", 34)
    add_footer(s, "证据：报 L11–13（几何 / CAD 值）", 1)

    box = (0.55, 1.20, 7.35, 5.38)
    img_path = os.path.join(ASSETS, "p1_cad_left.png")
    pic = add_picture_fit(s, img_path, *box)
    pic.name = "P1_CAD"

    # pixel -> inch mapping used for the annotations
    iw, ih = Image.open(img_path).size
    sc = pic.width / iw

    def px(x, y):
        return (pic.left / 914400 + x * sc / 914400,
                pic.top / 914400 + y * sc / 914400)

    # wind arrow + label (free white area above the part)
    add_arrow(s, px(288, 78)[0], px(288, 78)[1], px(288, 146)[0], px(288, 146)[1],
              NAVY, 2.25)
    tb = add_text(s, px(300, 70)[0], px(300, 70)[1], 0.9, 0.26,
                  margins=(0, 0, 0, 0), name="AnnWind")
    p = para(tb.text_frame, first=True)
    run(p, "风向", 14, NAVY)

    # land label in right margin, leader to land top face
    tb = add_text(s, px(636, 132)[0], px(636, 132)[1], 1.55, 0.26,
                  margins=(0, 0, 0, 0), name="AnnLand")
    p = para(tb.text_frame, first=True)
    run(p, "land｜顶面 z=30", 14, NAVY)
    add_line(s, px(636, 144)[0], px(636, 144)[1], px(604, 198)[0], px(604, 198)[1],
             NAVY, 0.75)

    # fin-tip drop marker on the land side face at the near-right corner:
    # land top z=30 (y~208) down to fin tip z=28 (y~238) at this edge
    add_line(s, px(598, 208)[0], px(598, 208)[1], px(598, 238)[0], px(598, 238)[1],
             RED, 1.5)
    add_line(s, px(590, 208)[0], px(590, 208)[1], px(606, 208)[0], px(606, 208)[1],
             RED, 1.5)
    add_line(s, px(590, 238)[0], px(590, 238)[1], px(606, 238)[0], px(606, 238)[1],
             RED, 1.5)
    tb = add_text(s, px(616, 210)[0], px(616, 210)[1], 1.55, 0.26,
                  margins=(0, 0, 0, 0), name="AnnDrop")
    p = para(tb.text_frame, first=True)
    run(p, "落差 2 mm", 14, RED)

    # fin label in right margin, leader to fin array
    tb = add_text(s, px(636, 300)[0], px(636, 300)[1], 1.55, 0.26,
                  margins=(0, 0, 0, 0), name="AnnFins")
    p = para(tb.text_frame, first=True)
    run(p, "鳍｜13 片", 14, NAVY)
    add_line(s, px(636, 302)[0], px(636, 302)[1], px(600, 310)[0], px(600, 310)[1],
             NAVY, 0.75)

    # base label in right margin, leader to base band
    tb = add_text(s, px(636, 474)[0], px(636, 474)[1], 1.55, 0.26,
                  margins=(0, 0, 0, 0), name="AnnBase")
    p = para(tb.text_frame, first=True)
    run(p, "底座｜2 mm", 14, NAVY)
    add_line(s, px(636, 476)[0], px(636, 476)[1], px(586, 508)[0], px(586, 508)[1],
             NAVY, 0.75)

    # caption under the visual
    tb = add_text(s, 0.55, 6.60, 7.35, 0.24, anchor=MSO_ANCHOR.MIDDLE,
                  margins=(0, 0, 0, 0), name="FigCaption1")
    p = para(tb.text_frame, first=True)
    run(p, "图 1｜v2 最终 CAD 与接触、风扇接口｜团队 CAD，报 L11–13", 14, NAVY)

    # -- right column: target box
    add_rect(s, 8.15, 1.25, 4.63, 1.40, WHITE, NAVY, 0.75, name="BoxTarget")
    tb = add_text(s, 8.25, 1.29, 4.43, 0.40, margins=(0, 0, 0, 0))
    p = para(tb.text_frame, first=True)
    run(p, "项目目标", 21, NAVY, bold=True)
    tb = add_text(s, 8.25, 1.70, 4.43, 0.90, margins=(0, 0, 0, 0))
    tf = tb.text_frame
    p = para(tf, first=True, line_spacing=1.0)
    run(p, "65 W（峰值 88 W）｜95 °C 节流线｜25 °C 环境", 18, NAVY)
    p = para(tf, line_spacing=1.0, space_before=3)
    run(p, "R_target = (95−25)/65 = ", 18, NAVY)
    run(p, "1.077 K/W", 18, NAVY, bold=True)

    # -- metric cards: mass and relative density (both CAD)
    card_w = 2.215
    for i, (value, unit, cond) in enumerate([
            ("138.6", " g", "质量｜CAD 设计值"),
            ("0.271", "", "ρ_rel｜CAD 设计值")]):
        cx = 8.15 + i * (card_w + 0.20)
        add_rule(s, cx, 2.85, card_w, 0.018, NAVY, name=f"CardRule{i+1}")
        tb = add_text(s, cx, 2.92, card_w, 0.55, margins=(0, 0, 0, 0))
        tf = tb.text_frame
        p = para(tf, first=True, line_spacing=0.95)
        run(p, value, 32, NAVY, bold=True)
        if unit:
            run(p, unit, 18, NAVY)
        tb = add_text(s, cx, 3.52, card_w, 0.55, margins=(0, 0, 0, 0))
        tf = tb.text_frame
        p = para(tf, first=True, line_spacing=1.0)
        run(p, cond, 14, NAVY)
        p = para(tf, line_spacing=1.0, space_before=1)
        run(p, "报 L13", 14, GREEN)

    # -- interface status box
    add_rect(s, 8.15, 4.45, 4.63, 1.80, WHITE, NAVY, 0.75, name="BoxInterface")
    tb = add_text(s, 8.25, 4.49, 4.43, 0.40, margins=(0, 0, 0, 0))
    p = para(tb.text_frame, first=True)
    run(p, "接口状态", 21, NAVY, bold=True)
    tb = add_text(s, 8.25, 4.90, 4.43, 1.28, margins=(0, 0, 0, 0))
    tf = tb.text_frame
    p = para(tf, first=True, line_spacing=1.0)
    run(p, "鳍尖 z=28 / land 顶 z=30，差 ", 18, NAVY)
    run(p, "2 mm", 18, RED, bold=True)
    p = para(tf, line_spacing=1.0, space_before=5)
    run(p, "风扇坐 land 环；中心 36×36×2 凹腔", 18, NAVY)
    p = para(tf, line_spacing=1.0, space_before=5)
    run(p, "无安装孔，接触面靠导热硅脂", 18, NAVY)

    return s


# ---- P2 ----------------------------------------------------------------
def build_p2(prs):
    s = add_slide(prs)
    add_header(s, "冻版依据与 AM 缺口")
    add_footer(s, "证据：报 L72（冻版时序）/ L115（AM 限制）/ L67（L1 校核）", 2)

    # -- step bar
    steps = [
        (0.55, 3.80, "1D 估算 + 质量目标",
         [("R_hs 1.530 K/W", 18, NAVY, True), ("（1D estimate）", 14, GOLD, False)],
         "固定质量流 3.70×10⁻³ kg/s"),
        (4.75, 2.35, "冻版",
         [("v2 几何冻结", 18, NAVY, True)],
         "打印前完成"),
        (7.50, 5.28, "COMSOL 事后校核",
         [("R_hs 1.606 K/W", 18, NAVY, True), ("（L1 CHT, 65 W, fine）", 14, GREEN, False)],
         "仅校核，不参与迭代"),
    ]
    for x, w, head, value_runs, sub in steps:
        add_rect(s, x, 1.25, w, 1.68, WHITE, NAVY, 1.0)
        tb = add_text(s, x + 0.18, 1.33, w - 0.36, 0.40, margins=(0, 0, 0, 0))
        p = para(tb.text_frame, first=True)
        run(p, head, 21, NAVY, bold=True)
        tb = add_text(s, x + 0.18, 1.80, w - 0.36, 0.42, margins=(0, 0, 0, 0))
        tf = tb.text_frame
        p = para(tf, first=True, line_spacing=1.0)
        for txt, sz, col, bold in value_runs:
            run(p, txt, sz, col, bold)
        tb = add_text(s, x + 0.18, 2.30, w - 0.36, 0.34, margins=(0, 0, 0, 0))
        p = para(tb.text_frame, first=True)
        run(p, sub, 14, NAVY)

    for ax in (4.35, 7.10):
        ar = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(ax), Inches(1.99),
                                Inches(0.40), Inches(0.22))
        ar.fill.solid()
        ar.fill.fore_color.rgb = NAVY
        ar.line.fill.background()
        ar.shadow.inherit = False
        ar.name = f"StepArrow{ax}"

    # -- left column: AM status of the printed part
    add_rect(s, 0.55, 3.18, 5.95, 2.72, WHITE, NAVY, 0.75, name="BoxAMStatus")
    tb = add_text(s, 0.72, 3.26, 5.60, 0.40, margins=(0, 0, 0, 0))
    p = para(tb.text_frame, first=True)
    run(p, "成品 AM 状态", 21, NAVY, bold=True)
    tb = add_text(s, 0.72, 3.72, 5.62, 2.08, margins=(0, 0, 0, 0))
    tf = tb.text_frame
    p = para(tf, first=True, line_spacing=1.05)
    run(p, "未含点阵 / TPMS / 曲面 / 分级鳍", 18, NAVY)
    p = para(tf, line_spacing=1.05, space_before=8)
    run(p, "2.167 mm 缝宽 × 26 mm 深 ≈ ", 18, NAVY)
    run(p, "12:1", 18, NAVY, bold=True)
    p = para(tf, line_spacing=1.05, space_before=8)
    run(p, "直鳍 + land 只服务风扇接口与清粉", 18, NAVY)
    p = para(tf, line_spacing=1.05, space_before=8)
    run(p, "常规铣削难做深窄直槽，但不算 AM 证据", 18, NAVY)

    # -- right column: candidates and next-version actions, S-AM slot
    add_rect(s, 6.82, 3.18, 5.96, 2.72, WHITE, NAVY, 0.75, name="BoxCandidates")
    tb = add_text(s, 6.99, 3.26, 5.60, 0.40, margins=(0, 0, 0, 0))
    p = para(tb.text_frame, first=True)
    run(p, "候选与下一版动作", 21, NAVY, bold=True)
    add_slot(s, 6.99, 3.74, 5.62, 1.98, "S-AM",
             "待补：AM 候选与同口径对照",
             "同功率 / 同入口 / 同网格档；候选未验证前不写入实物特征",
             main_size=18, helper_size=14, align=PP_ALIGN.CENTER)

    return s


# ---- assembly / self-check ---------------------------------------------
BUILDERS = {
    1: build_p1,
    2: build_p2,
}


def build(pages):
    prs = Presentation()
    frame_deck(prs)
    for n in pages:
        BUILDERS[n](prs)
        print(f"built P{n}")
    return prs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pages", default="1,2,3,4,5,6")
    args = ap.parse_args()
    pages = [int(x) for x in args.pages.split(",") if x.strip()]
    prs = build(pages)
    if len(pages) == TOTAL_SLIDES:
        prs.save(OUT)
        print(f"saved {OUT}")
    else:
        part = os.path.join(BASE, "_partial.pptx")
        prs.save(part)
        print(f"saved {part}")


if __name__ == "__main__":
    main()
