#!/usr/bin/env python3
"""slides.json -> styled PPTX. Usage: make_ppt.py slides.json out.pptx
Themes: wheat (light cream) / premium_dark (dark + gold, KPI cards, image cover)."""
import json, sys, os, re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.chart.data import CategoryChartData

FONT = "Microsoft YaHei"
W, H = Inches(13.33), Inches(7.5)

THEMES = {
    "wheat": dict(bg=(0xFA,0xF6,0xEF), ink=(0x3E,0x2C,0x1E), accent=(0xE0,0x7B,0x2A),
                  gold=(0xC9,0xA2,0x27), muted=(0x8A,0x7A,0x68), card=(0xFF,0xFF,0xFF),
                  chart=[(0xE0,0x7B,0x2A),(0xC9,0xA2,0x27),(0x7A,0x9B,0x57),(0x5B,0x7C,0x99)]),
    "premium_dark": dict(bg=(0x14,0x10,0x0C), ink=(0xF5,0xED,0xDF), accent=(0xE8,0x9A,0x3C),
                  gold=(0xD4,0xAF,0x37), muted=(0xA8,0x97,0x7E), card=(0x24,0x1D,0x15),
                  on_accent=(0x14,0x10,0x0C),
                  chart=[(0xE8,0x9A,0x3C),(0xD4,0xAF,0x37),(0x9B,0xB8,0x6E),(0x7E,0x9F,0xB8)]),
    "premium_light": dict(decor="rings", bg=(0xFD,0xFB,0xF6), ink=(0x2B,0x21,0x18), accent=(0xD9,0x6C,0x1E),
                  gold=(0xB8,0x8A,0x1E), muted=(0x8A,0x7A,0x68), card=(0xFF,0xFF,0xFF),
                  on_accent=(0xFF,0xFF,0xFF),
                  chart=[(0xD9,0x6C,0x1E),(0xC9,0xA2,0x27),(0x7A,0x9B,0x57),(0x5B,0x7C,0x99),(0xC8,0xB8,0xA0)]),
    "fresh_green": dict(decor="leaf", bg=(0xF7,0xFA,0xF4), ink=(0x1E,0x2E,0x22), accent=(0x2E,0x7D,0x4F),
                  gold=(0x8A,0xB8,0x4A), muted=(0x6E,0x7F,0x72), card=(0xFF,0xFF,0xFF),
                  on_accent=(0xFF,0xFF,0xFF),
                  chart=[(0x2E,0x7D,0x4F),(0x8A,0xB8,0x4A),(0xD9,0xA4,0x41),(0x5B,0x7C,0x99),(0xA8,0xB8,0xA0)]),
    "blue_business": dict(decor="geo", bg=(0xF6,0xF8,0xFB), ink=(0x1C,0x28,0x38), accent=(0x1F,0x5C,0x99),
                  gold=(0x4A,0x90,0xC4), muted=(0x6E,0x7C,0x8C), card=(0xFF,0xFF,0xFF),
                  on_accent=(0xFF,0xFF,0xFF),
                  chart=[(0x1F,0x5C,0x99),(0x4A,0x90,0xC4),(0x7A,0x9B,0x57),(0xD9,0xA4,0x41),(0xA8,0xB4,0xC0)]),
    "red_brown": dict(decor="frame", bg=(0xFB,0xF7,0xF4), ink=(0x33,0x1E,0x18), accent=(0xA6,0x34,0x1F),
                  gold=(0xC4,0x7A,0x3A), muted=(0x8C,0x74,0x68), card=(0xFF,0xFF,0xFF),
                  on_accent=(0xFF,0xFF,0xFF),
                  chart=[(0xA6,0x34,0x1F),(0xC4,0x7A,0x3A),(0x7A,0x9B,0x57),(0x5B,0x7C,0x99),(0xB8,0xA8,0x98)]),
    "swiss_minimal": dict(decor="dots", bg=(0xFF,0xFF,0xFF), ink=(0x14,0x14,0x14), accent=(0xD9,0x2B,0x2B),
                  gold=(0x8A,0x8A,0x8A), muted=(0x6E,0x6E,0x6E), card=(0xF4,0xF4,0xF4),
                  on_accent=(0xFF,0xFF,0xFF),
                  chart=[(0xD9,0x2B,0x2B),(0x14,0x14,0x14),(0x8A,0x8A,0x8A),(0xC4,0xC4,0xC4),(0x5B,0x7C,0x99)]),
    "morandi": dict(decor="arc", bg=(0xF5,0xF2,0xEE), ink=(0x3A,0x36,0x32), accent=(0x8A,0x9B,0x8E),
                  gold=(0xC4,0xA8,0x8A), muted=(0x8C,0x84,0x7A), card=(0xFF,0xFF,0xFF),
                  on_accent=(0xFF,0xFF,0xFF),
                  chart=[(0x8A,0x9B,0x8E),(0xC4,0xA8,0x8A),(0xA8,0x9B,0xB8),(0xB8,0x8A,0x8A),(0x9B,0xA8,0xB8)]),
    "tech_cyan": dict(decor="wave", bg=(0xF4,0xF9,0xFB), ink=(0x14,0x2E,0x3A), accent=(0x0E,0x7C,0x9B),
                  gold=(0x2E,0xB8,0xA6), muted=(0x6E,0x84,0x8C), card=(0xFF,0xFF,0xFF),
                  on_accent=(0xFF,0xFF,0xFF),
                  chart=[(0x0E,0x7C,0x9B),(0x2E,0xB8,0xA6),(0x4A,0x90,0xC4),(0xD9,0xA4,0x41),(0xA8,0xB8,0xC0)]),
    "grape_purple": dict(decor="diamond", bg=(0xF9,0xF6,0xFB), ink=(0x2E,0x22,0x3A), accent=(0x6E,0x3E,0x9B),
                  gold=(0xB8,0x6E,0xC4), muted=(0x84,0x76,0x8C), card=(0xFF,0xFF,0xFF),
                  on_accent=(0xFF,0xFF,0xFF),
                  chart=[(0x6E,0x3E,0x9B),(0xB8,0x6E,0xC4),(0xD9,0x6C,0x8A),(0x5B,0x7C,0x99),(0xC8,0xB8,0xD8)]),
}
T = None
BRAND = ""
SEED = 0
LAYOUT = "varied"
SEEN_PARTS = set()  # 已出现过的章节（kicker 的「第X部分」），章节首页面眉与内容页区分
def C(key): return RGBColor(*T[key])

def _text_w_in(text, size):
    return sum(size / 72 * (0.95 if ord(c) > 0x2E7F else 0.55) for c in str(text))

def fit_size(text, width_in, base, min_size=11):
    """按框宽估算单行字号：长文字自动缩字号，宁可小一点也不溢出/换行压住下文。"""
    w = _text_w_in(text, base)
    if w <= width_in:
        return base
    return max(min_size, base * width_in / w * 0.86)  # 0.86 留渲染字体差异余量

def parse_num(v):
    """解析带千分位/量级单位的数字：1,286万元->12860000，1.2亿->1.2e8，31.2%->31.2。"""
    txt = str(v).replace(",", "").replace("，", "")
    m = re.search(r"-?[\d.]+", txt)
    if not m:
        return 0.0
    num = float(m.group())
    rest = txt[m.end():]
    if rest.startswith("亿"):
        num *= 1e8
    elif rest.startswith("万"):
        num *= 1e4
    elif rest.startswith("千"):
        num *= 1e3
    return num

def split_head(pt):
    """要点拆小标题：冒号优先，其次首个标点前短语。绝不返回占位标题，
    也绝不把一句话从中间截断成半截词（2026-12-22 盲测：「退货区和发货区共」
    +「用一条传送带」）。找不到自然断点时整句作标题、正文留空。"""
    pt = str(pt).strip()
    head, sep, rest = pt.partition("：")
    if not sep:
        head, sep, rest = pt.partition(":")
    if sep and 0 < len(head) <= 14 and rest.strip():
        return head.strip(), rest.strip()
    for punct in ("，", ",", "。", "；", ";", "、"):
        h, sep, r = pt.partition(punct)
        if sep and 2 <= len(h) <= 16 and r.strip():
            return h.strip(), r.strip()
    m = re.search(r"[\d%]", pt)
    if m and 4 <= m.start() <= 10:
        return pt[:m.start()], pt[m.start():]
    return pt, ""

def blank(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid(); s.background.fill.fore_color.rgb = C("bg")
    return s

def box(s, x, y, w, h, text, size, color="ink", bold=False, align=PP_ALIGN.LEFT, spacing=1.3):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.fill.background(); tb.line.fill.background(); tb.shadow.inherit = False
    tf = tb.text_frame; tf.word_wrap = True
    for i, line in enumerate(str(text).split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line; p.alignment = align; p.line_spacing = spacing
        for r in p.runs:
            r.font.name = FONT; r.font.size = Pt(size); r.font.bold = bold
            r.font.color.rgb = C(color) if isinstance(color, str) else RGBColor(*color)
    return tb

def rect(s, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE, line=None):
    sh = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = C(color) if isinstance(color, str) else RGBColor(*color)
    if line:
        sh.line.color.rgb = C(line); sh.line.width = Pt(1)
    else:
        sh.line.fill.background()
    sh.shadow.inherit = False
    return sh

def gradient_rect(s, x, y, w, h, c1, c2, shape=MSO_SHAPE.RECTANGLE):
    """Linear gradient fill via DrawingML XML (python-pptx has no API for it)."""
    from pptx.oxml.ns import qn
    sh = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.line.fill.background(); sh.shadow.inherit = False
    spPr = sh.fill._xPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"):
        el = spPr.find(qn(tag))
        if el is not None:
            spPr.remove(el)
    hex1 = "%02X%02X%02X" % c1; hex2 = "%02X%02X%02X" % c2
    grad = spPr.makeelement(qn("a:gradFill"), {"rotWithShape": "1"})
    grad.append(spPr.makeelement(qn("a:gsLst"), {}))
    for pos, hx in ((0, hex1), (100000, hex2)):
        gs = spPr.makeelement(qn("a:gs"), {"pos": str(pos)})
        clr = spPr.makeelement(qn("a:srgbClr"), {"val": hx})
        gs.append(clr); grad[0].append(gs)
    lin = spPr.makeelement(qn("a:lin"), {"ang": "0", "scaled": "1"})
    grad.append(lin)
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        ln.addprevious(grad)
    else:
        spPr.append(grad)
    return sh

def alpha_shape(s, x, y, w, h, rgb, alpha_pct, shape=MSO_SHAPE.OVAL):
    """Shape with translucent fill (alpha_pct = opacity percent)."""
    from pptx.oxml.ns import qn
    from lxml import etree
    sh = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.line.fill.background(); sh.shadow.inherit = False
    spPr = sh.fill._xPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
        el = spPr.find(qn(tag))
        if el is not None:
            spPr.remove(el)
    hx = "%02X%02X%02X" % rgb
    xml = (f'<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
           f'<a:srgbClr val="{hx}"><a:alpha val="{alpha_pct * 1000}"/></a:srgbClr></a:solidFill>')
    ln = spPr.find(qn("a:ln"))
    fill = etree.fromstring(xml)
    if ln is not None:
        ln.addprevious(fill)
    else:
        spPr.append(fill)
    return sh

def header(s, title, page, kicker=None):
    decor = T.get("decor", "rings")
    # 页眉分层：每部分第一页用顶部色带大页眉立章节，同部分后续页用经典小页眉；无章节信息时整份统一
    part = (kicker or "").split("·")[0].strip()
    if LAYOUT == "varied" and "部分" in part:
        hv = 2 if part not in SEEN_PARTS else 0
        SEEN_PARTS.add(part)
    elif LAYOUT == "varied":
        hv = SEED % 3
    else:
        hv = 0
    if hv == 2:
        # top band header: accent band, white title
        gradient_rect(s, 0, 0, 13.33, 1.95, T["accent"], T["gold"])
        box(s, 11.35, 0.35, 1.75, 1.1, f"{page:02d}", 54, RGBColor(0xFF,0xFF,0xFF), bold=True, align=PP_ALIGN.RIGHT)
        ts = fit_size(title, 10.35, 32, 20)
        if kicker:
            box(s, 0.72, 0.32, 10.5, 0.4, " ".join(kicker), 12.5, RGBColor(0xFF,0xF3,0xE2), bold=True)
            box(s, 0.7, 0.72, 10.5, 0.95, title, ts, RGBColor(0xFF,0xFF,0xFF), bold=True)
        else:
            box(s, 0.7, 0.55, 10.5, 0.95, title, ts, RGBColor(0xFF,0xFF,0xFF), bold=True)
        if BRAND:
            box(s, 0.7, 7.02, 5.5, 0.32, BRAND, 9.5, "muted")
        return
    if hv == 1:
        # left rail header: vertical accent bar, indented title
        gradient_rect(s, 0, 0, 0.22, 7.5, T["accent"], T["gold"])
        box(s, 11.35, 0.28, 1.75, 1.1, f"{page:02d}", 54, RGBColor(0xEF,0xDF,0xC2), bold=True, align=PP_ALIGN.RIGHT)
        ts = fit_size(title, 10.2, 32, 20)
        if kicker:
            box(s, 0.95, 0.55, 10.5, 0.4, " ".join(kicker), 12.5, "gold", bold=True)
            box(s, 0.92, 0.95, 10.3, 0.95, title, ts, "ink", bold=True)
        else:
            box(s, 0.92, 0.75, 10.3, 0.95, title, ts, "ink", bold=True)
        gradient_rect(s, 0.95, 1.82, 1.6, 0.07, T["accent"], T["gold"])
        if BRAND:
            box(s, 0.95, 7.02, 5.5, 0.32, BRAND, 9.5, "muted")
        return
    # background wash shape varies by decor family, not always semicircle blobs
    if decor in ("rings", "leaf", "arc"):
        alpha_shape(s, 10.6, -1.9, 4.6, 4.6, T["gold"], 13)
        alpha_shape(s, 11.9, -1.2, 3.2, 3.2, T["accent"], 10)
        alpha_shape(s, -1.7, 5.6, 3.4, 3.4, T["gold"], 9)
    elif decor in ("geo", "dots"):
        band = alpha_shape(s, 10.9, -1.4, 3.6, 3.6, T["gold"], 11, shape=MSO_SHAPE.RECTANGLE)
        band.rotation = 32
        band2 = alpha_shape(s, -1.9, 5.9, 3.2, 3.2, T["accent"], 8, shape=MSO_SHAPE.RECTANGLE)
        band2.rotation = 32
    elif decor == "wave":
        alpha_shape(s, 9.8, -2.3, 5.4, 3.4, T["gold"], 11, shape=MSO_SHAPE.WAVE)
        alpha_shape(s, -1.6, 6.1, 4.2, 2.2, T["accent"], 8, shape=MSO_SHAPE.WAVE)
    elif decor == "diamond":
        dm = alpha_shape(s, 11.2, -1.7, 3.8, 3.8, T["gold"], 11, shape=MSO_SHAPE.DIAMOND)
        dm2 = alpha_shape(s, -1.8, 5.7, 3.2, 3.2, T["accent"], 8, shape=MSO_SHAPE.DIAMOND)
    elif decor == "frame":
        alpha_shape(s, 11.0, -1.5, 3.9, 3.9, T["gold"], 10, shape=MSO_SHAPE.RECTANGLE)
        alpha_shape(s, -1.8, 5.8, 3.3, 3.3, T["accent"], 8, shape=MSO_SHAPE.RECTANGLE)
    elif decor == "sun":
        alpha_shape(s, 11.1, -1.8, 3.9, 3.9, T["gold"], 12, shape=MSO_SHAPE.SUN)
    if decor == "rings":
        for d, off in ((2.6, -1.5), (1.9, -1.05), (1.2, -0.6)):
            ring = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(13.33 + off - d / 2), Inches(off - d / 2 + 0.4),
                                      Inches(d), Inches(d))
            ring.fill.background()
            ring.line.color.rgb = C("gold"); ring.line.width = Pt(1.25)
            ring.shadow.inherit = False
    elif decor == "leaf":
        for i, (w, x, y) in enumerate(((2.4, 11.6, -0.9), (1.7, 12.3, -0.55), (1.1, 12.85, -0.3))):
            leaf = s.shapes.add_shape(MSO_SHAPE.TEAR, Inches(x), Inches(y), Inches(w), Inches(w * 0.62))
            leaf.rotation = 128 + i * 14
            leaf.fill.background()
            leaf.line.color.rgb = C("gold"); leaf.line.width = Pt(1.25)
            leaf.shadow.inherit = False
    elif decor == "geo":
        for i, (w, x) in enumerate(((1.5, 12.35), (1.05, 12.8), (0.62, 13.08))):
            tri = s.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, Inches(x), Inches(-0.25 - i * 0.12),
                                     Inches(w), Inches(w))
            tri.rotation = 90
            tri.fill.background()
            tri.line.color.rgb = C("gold"); tri.line.width = Pt(1.25)
            tri.shadow.inherit = False
    elif decor == "dots":
        for r in range(4):
            for c in range(5):
                dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(11.15 + c * 0.42), Inches(0.32 + r * 0.42),
                                         Inches(0.13), Inches(0.13))
                dot.fill.solid(); dot.fill.fore_color.rgb = C("gold")
                dot.line.fill.background(); dot.shadow.inherit = False
    elif decor == "wave":
        for i in range(3):
            wv = s.shapes.add_shape(MSO_SHAPE.WAVE, Inches(11.0 + i * 0.28), Inches(-0.55 + i * 0.34),
                                    Inches(2.9), Inches(0.85))
            wv.fill.background()
            wv.line.color.rgb = C("gold"); wv.line.width = Pt(1.5)
            wv.shadow.inherit = False
    elif decor == "diamond":
        for i, (w, x, y) in enumerate(((1.15, 12.35, -0.45), (0.8, 12.75, 0.28), (0.5, 12.05, 0.45))):
            dm = s.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(x), Inches(y), Inches(w), Inches(w))
            dm.fill.background()
            dm.line.color.rgb = C("gold"); dm.line.width = Pt(1.25)
            dm.shadow.inherit = False
    elif decor == "sun":
        sun = s.shapes.add_shape(MSO_SHAPE.SUN, Inches(12.15), Inches(-0.85), Inches(1.9), Inches(1.9))
        sun.fill.background()
        sun.line.color.rgb = C("gold"); sun.line.width = Pt(1.25)
        sun.shadow.inherit = False
    elif decor == "arc":
        for i, d in enumerate((2.7, 2.05, 1.4)):
            arc = s.shapes.add_shape(MSO_SHAPE.BLOCK_ARC, Inches(13.33 - d / 2 - 0.55), Inches(-d / 2 + 0.55),
                                     Inches(d), Inches(d))
            arc.rotation = 135
            arc.fill.background()
            arc.line.color.rgb = C("gold"); arc.line.width = Pt(1.5)
            arc.shadow.inherit = False
    elif decor == "frame":
        for i, inset in enumerate((0.28, 0.44)):
            fr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(12.15 + inset * 0.4), Inches(-0.9 + inset),
                                    Inches(1.9 - inset), Inches(1.9 - inset))
            fr.fill.background()
            fr.line.color.rgb = C("gold"); fr.line.width = Pt(1.25)
            fr.shadow.inherit = False
    box(s, 11.35, 0.28, 1.75, 1.1, f"{page:02d}", 54, RGBColor(0xEF, 0xDF, 0xC2),
        bold=True, align=PP_ALIGN.RIGHT)
    gradient_rect(s, 0.7, 0.58, 0.85, 0.09, T["accent"], T["gold"])
    ts = fit_size(title, 10.45, 32, 20)
    if kicker:
        kb = box(s, 0.72, 0.8, 11.5, 0.4, " ".join(kicker), 12.5, "gold", bold=True)
        box(s, 0.7, 1.14, 10.55, 0.85, title, ts, "ink", bold=True)
    else:
        box(s, 0.7, 0.87, 10.55, 0.85, title, ts, "ink", bold=True)
    if BRAND:
        box(s, 0.7, 7.02, 5.5, 0.32, BRAND, 9.5, "muted")
    gradient_rect(s, 0, 7.42, 13.33, 0.08, T["accent"], T["gold"])

def cover(prs, d):
    s = blank(prs)
    if d.get("image") and os.path.exists(d["image"]):
        s.shapes.add_picture(d["image"], 0, 0, W, H)
        if d.get("panel"):
            rect(s, 0, 0, 7.9, 7.5, "bg")
            gradient_rect(s, 7.9, 0, 0.09, 7.5, T["accent"], T["gold"])
    if d.get("style") == "full":
        alpha_shape(s, 0, 0, 13.33, 7.5, (0xFF, 0xFB, 0xF2), d.get("overlay", 72), shape=MSO_SHAPE.RECTANGLE)
        if d.get("year"):
            box(s, 1.67, 1.55, 10, 0.6, " ".join(str(d["year"])), 22, "accent", bold=True, align=PP_ALIGN.CENTER)
        gradient_rect(s, 6.24, 2.32, 0.85, 0.09, T["accent"], T["gold"])
        box(s, 1.17, 2.62, 11, 1.5, d["title"], fit_size(d["title"], 10.8, 52, 30), "ink", bold=True, align=PP_ALIGN.CENTER, spacing=1.2)
        if d.get("subtitle"):
            box(s, 1.67, 4.25, 10, 0.6, d["subtitle"], 21, "accent", bold=True, align=PP_ALIGN.CENTER)
        if d.get("footer"):
            box(s, 1.67, 6.55, 10, 0.5, d["footer"], 14, RGBColor(0x5A, 0x47, 0x33), align=PP_ALIGN.CENTER)
        gradient_rect(s, 0, 7.42, 13.33, 0.08, T["accent"], T["gold"])
        return
    if d.get("year"):
        box(s, 0.82, 0.55, 6.9, 1.2, str(d["year"]), 66, RGBColor(0xF0, 0xE2, 0xC8), bold=True)
    gradient_rect(s, 0.9, 2.02, 0.85, 0.09, T["accent"], T["gold"])
    _tw = 6.9 if d.get("panel") else 11.6
    box(s, 0.9, 2.3, _tw, 1.9, d["title"], fit_size(d["title"], _tw - 0.2, 44, 26), "ink", bold=True, spacing=1.2)
    gradient_rect(s, 0, 7.42, 7.9 if d.get("panel") else 13.33, 0.08, T["accent"], T["gold"])
    if d.get("subtitle"):
        box(s, 0.92, 4.5, 6.9 if d.get("panel") else 11.6, 0.7, d["subtitle"], 20, "accent", bold=True)
    if d.get("footer"):
        box(s, 0.92, 6.55, 6.9 if d.get("panel") else 11.6, 0.5, d["footer"], 13.5, "muted")

def kpi(prs, d, page):
    if d.get("variant") == "bars":
        import re as _re
        s = blank(prs); header(s, d["title"], page, d.get("kicker"))
        cards = d["cards"]
        vals = [parse_num(c["value"]) for c in cards]  # 千分位/万/亿正确解析，条长不撒谎
        vmax = max(vals) or 1; rh = min(0.82, 3.7 / max(len(cards),1))
        for i, c in enumerate(cards):
            y = 2.32 + i * (rh + 0.24)
            box(s, 0.7, y + 0.08, 2.1, 0.55, c["label"], fit_size(c["label"], 2.05, 17, 12), "ink", bold=True)
            bw = 6.6 * vals[i] / vmax
            bar = gradient_rect(s, 2.95, y, max(bw, 0.5), rh - 0.18, T["accent"], T["gold"], shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            bar.adjustments[0] = 0.25; add_shadow(bar)
            box(s, 3.05 + max(bw,0.5), y + 0.02, 2.6, 0.6, c["value"], fit_size(c["value"], 2.55, 26, 16), "accent", bold=True)
            if c.get("sub"):
                box(s, 0.7, y + rh - 0.32, 2.1, 0.35, c["sub"], 11.5, "muted")
        if d.get("note"):
            box(s, 0.7, 6.62, 11.93, 0.45, d["note"], 13, "muted")
        return
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    cards = d["cards"]; n = len(cards)
    cw = (11.93 - 0.35 * (n - 1)) / n
    for i, c in enumerate(cards):
        x = 0.7 + i * (cw + 0.35)
        add_shadow(rect(s, x, 2.35, cw, 2.5, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE, line="gold"))
        gradient_rect(s, x + 0.18, 2.35, cw - 0.36, 0.09, T["accent"], T["gold"])
        vsize = fit_size(c["value"], cw - 0.55, 40, 19)
        box(s, x + 0.25, 2.8, cw - 0.5, 0.95, c["value"], vsize, "accent", bold=True)
        box(s, x + 0.25, 3.85, cw - 0.5, 0.45, c["label"], fit_size(c["label"], cw - 0.55, 16, 11), "ink", bold=True)
        if c.get("sub"):
            box(s, x + 0.25, 4.3, cw - 0.5, 0.45, c["sub"], fit_size(c["sub"], cw - 0.55, 13, 10.5), "muted")
    if d.get("note"):
        box(s, 0.7, 5.5, 11.93, 0.9, d["note"], 16, "muted", spacing=1.35)

def bullets(prs, d, page):
    pts_all = d.get("points", [])
    variant = d.get("variant") or ("cards" if (LAYOUT == "varied" and len(pts_all) >= 4 and (SEED + page) % 2 == 0) else "list")
    if variant == "cards" and len(pts_all) >= 3:
        if len(pts_all) > 8:
            raise ValueError(f"bullets 第{page}页 {len(pts_all)} 条要点超过卡片版式上限 8 条，请拆页或改列表版式")
        s = blank(prs); header(s, d["title"], page, d.get("kicker"))
        cols = 2; rows = (len(pts_all) + 1) // 2
        cw, chh = 5.82, min(1.95, 4.35 / rows)
        hsize = 18 if chh >= 1.6 else (16 if chh >= 1.25 else 14)
        bsize = 15 if chh >= 1.6 else (13.5 if chh >= 1.25 else 12)
        for idx, pt in enumerate(pts_all):
            head, rest = split_head(pt)
            x = 0.7 + (idx % cols) * (cw + 0.29); y = 2.3 + (idx // cols) * (chh + 0.25)
            card = rect(s, x, y, cw, chh, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE, line="gold")
            card.adjustments[0] = 0.07; add_shadow(card)
            gradient_rect(s, x, y, 0.14, chh, T["accent"], T["gold"])
            if rest:
                box(s, x + 0.38, y + 0.14, cw - 0.65, 0.45, head, fit_size(head, cw - 0.7, hsize, 12), "accent", bold=True)
                box(s, x + 0.38, y + 0.14 + hsize / 72 * 1.35, cw - 0.65, chh - 0.3 - hsize / 72 * 1.35, rest, bsize, "ink", spacing=1.25)
            else:  # 无自然断点：整句作标题占满卡片，不截词、不重复
                box(s, x + 0.38, y + 0.2, cw - 0.65, chh - 0.4, head, fit_size(head, (cw - 0.7) * 2, hsize, 12), "accent", bold=True, spacing=1.3)
        if d.get("note"):
            box(s, 0.7, 6.62, 11.93, 0.45, d["note"], 13, "muted")
        return
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    pts = d.get("points", [])
    total = sum(0.88 if len(pt) <= 44 else 1.3 for pt in pts)
    # 内容少时整组垂直居中于标题下方区域，避免底部大片空白
    y = max(2.25, 2.1 + (4.55 - total) / 2)
    for idx, pt in enumerate(d.get("points", []), 1):
        head, _, rest = pt.partition("：")
        circ = gradient_rect(s, 0.72, y + 0.02, 0.42, 0.42, T["accent"], T["gold"],
                             shape=MSO_SHAPE.OVAL)
        tf = circ.text_frame; tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        p.text = d.get("icons", {}).get(str(idx), str(idx)) if isinstance(d.get("icons"), dict) else str(idx)
        for r in p.runs:
            r.font.name = FONT; r.font.size = Pt(15); r.font.bold = True
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if rest:
            tb = s.shapes.add_textbox(Inches(1.42), Inches(y), Inches(11.15), Inches(0.95))
            tf = tb.text_frame; tf.word_wrap = True
            p = tf.paragraphs[0]; p.line_spacing = 1.25
            r1 = p.add_run(); r1.text = head + "："
            r1.font.name = FONT; r1.font.size = Pt(19); r1.font.bold = True; r1.font.color.rgb = C("accent")
            r2 = p.add_run(); r2.text = rest
            r2.font.name = FONT; r2.font.size = Pt(19); r2.font.color.rgb = C("ink")
        else:
            box(s, 1.42, y, 11.15, 0.95, pt, 19, "ink", spacing=1.25)
        y += 0.88 if len(pt) <= 44 else 1.3
    if d.get("note"):
        box(s, 0.7, 6.5, 11.93, 0.45, d["note"], 13, "muted")

def chart(prs, d, page):
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    cd = CategoryChartData(); cd.categories = d["categories"]
    for ser in d["series"]:
        cd.add_series(ser["name"], ser["values"])
    ctype = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS,
             "donut": XL_CHART_TYPE.DOUGHNUT, "hbar": XL_CHART_TYPE.BAR_CLUSTERED,
             "stacked": XL_CHART_TYPE.COLUMN_STACKED,
             "stacked100": XL_CHART_TYPE.COLUMN_STACKED_100}.get(d.get("chart", "bar"), XL_CHART_TYPE.COLUMN_CLUSTERED)
    gf = s.shapes.add_chart(ctype, Inches(0.9), Inches(2.15), Inches(11.5), Inches(4.35), cd)
    ch = gf.chart
    ch.has_legend = len(d["series"]) > 1
    if ch.has_legend:
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.font.name = FONT; ch.legend.font.size = Pt(13)
        ch.legend.font.color.rgb = C("ink")
    ch.has_title = False
    if d.get("chart") == "donut":
        pass
    for ax in (() if d.get("chart") == "donut" else (ch.category_axis, ch.value_axis)):
        ax.tick_labels.font.name = FONT; ax.tick_labels.font.size = Pt(13)
        ax.tick_labels.font.color.rgb = C("ink")
    if d.get("chart") != "donut":
        ch.value_axis.has_major_gridlines = True
        ch.value_axis.major_gridlines.format.line.color.rgb = C("muted")
        ch.value_axis.major_gridlines.format.line.width = Pt(0.5)
    if d.get("unit") and d.get("chart") != "donut":
        ch.value_axis.has_title = True
        ch.value_axis.axis_title.text_frame.text = d["unit"]
        for p in ch.value_axis.axis_title.text_frame.paragraphs:
            for r in p.runs:
                r.font.name = FONT; r.font.size = Pt(12); r.font.color.rgb = C("muted")
    if d.get("chart") == "donut":
        ch.has_legend = True
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.font.name = FONT; ch.legend.font.size = Pt(14)
        ch.legend.font.color.rgb = C("ink")
        from lxml import etree
        dc = ch._chartSpace.find('.//{http://schemas.openxmlformats.org/drawingml/2006/chart}doughnutChart')
        if dc is not None:
            for tag, val in (("varyColors", "1"), ("holeSize", "58"), ("firstSliceAng", "0")):
                el = etree.SubElement(dc, '{http://schemas.openxmlformats.org/drawingml/2006/chart}' + tag)
                el.set('val', val)
        ser = ch.series[0]
        for i, pt in enumerate(ser.points):
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = RGBColor(*T["chart"][i % len(T["chart"])])
        ser.has_data_labels = True
        dl = ser.data_labels
        dl.show_value = True
        dl.font.name = FONT; dl.font.size = Pt(13); dl.font.bold = True
        dl.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    else:
        for i, ser in enumerate(ch.series):
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = RGBColor(*T["chart"][i % len(T["chart"])])
            ser.has_data_labels = True
            dl = ser.data_labels
            dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
            dl.font.name = FONT; dl.font.size = Pt(12); dl.font.color.rgb = C("ink")
    if d.get("chart") == "donut" and d.get("center_label"):
        box(s, 5.65, 3.72, 2.0, 0.6, d["center_label"], 24, "accent", bold=True,
            align=PP_ALIGN.CENTER)
        if d.get("center_sub"):
            box(s, 5.65, 4.32, 2.0, 0.4, d["center_sub"], 12.5, "muted",
                align=PP_ALIGN.CENTER)
    if d.get("note"):
        box(s, 0.7, 6.6, 11.93, 0.45, d["note"], 13, "muted")

def table(prs, d, page):
    if len(d["rows"]) > 10:
        raise ValueError(f"table 第{page}页 {len(d['rows'])} 行数据超过上限 10 行，请拆页（宁可报错不静默溢出）")
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    rows, cols = len(d["rows"]) + 1, len(d["headers"])
    row_h = min(0.62, 4.05 / rows)
    fsize = 15 if row_h >= 0.55 else (13.5 if row_h >= 0.45 else 12)
    gt = s.shapes.add_table(rows, cols, Inches(0.7), Inches(2.25), Inches(11.93), Inches(row_h * rows)).table
    for r_i in range(rows):
        gt.rows[r_i].height = Inches(row_h)
    for j, htxt in enumerate(d["headers"]):
        c = gt.cell(0, j); c.text = htxt
        c.fill.solid(); c.fill.fore_color.rgb = C("accent")
        for p in c.text_frame.paragraphs:
            p.alignment = PP_ALIGN.CENTER
            for r in p.runs:
                r.font.name = FONT; r.font.size = Pt(fsize); r.font.bold = True
                r.font.color.rgb = RGBColor(*T.get("on_accent", (0xFF, 0xFF, 0xFF)))
    for i, row in enumerate(d["rows"]):
        for j, val in enumerate(row):
            c = gt.cell(i + 1, j); c.text = str(val)
            c.fill.solid(); c.fill.fore_color.rgb = C("card")
            for p in c.text_frame.paragraphs:
                p.alignment = PP_ALIGN.CENTER if j > 0 else PP_ALIGN.LEFT
                for r in p.runs:
                    r.font.name = FONT; r.font.size = Pt(fsize); r.font.color.rgb = C("ink")
    if d.get("note"):
        box(s, 0.7, min(2.25 + row_h * rows + 0.15, 6.55), 11.93, 0.45, d["note"], 13, "muted")

def progress(prs, d, page):
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    y = 2.3
    step = min(0.82, 4.1 / max(len(d["rows"]), 1))
    for row in d["rows"]:
        box(s, 0.7, y, 3.1, 0.5, row["label"], fit_size(row["label"], 3.05, 17, 12), "ink", bold=True)
        rect(s, 3.95, y + 0.06, 6.4, 0.34, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE, line="gold")
        raw = row["value"] / row["max"] if row.get("max") else 0
        frac = max(0.02, min(1.0, raw))
        gradient_rect(s, 3.95, y + 0.06, 6.4 * frac, 0.34, T["accent"], T["gold"],
                      shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        disp = row.get("display", str(row["value"]))
        if raw > 1.0:  # 超额：右端深红段 + 标注，与刚好 100% 区分
            over_w = min(6.4 * (raw - 1) / raw, 1.6)
            rect(s, 3.95 + 6.4 - over_w, y + 0.06, over_w, 0.34, RGBColor(0xB0, 0x2A, 0x1E),
                 shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            disp = f"{disp}·超{raw*100-100:.0f}%"
        box(s, 10.5, y, 2.55, 0.5, disp, fit_size(disp, 2.45, 14.5, 10.5), "accent", bold=True)
        y += step
    if d.get("note"):
        box(s, 0.7, 6.6, 11.93, 0.45, d["note"], 13, "muted")

def image_side(prs, d, page):
    s = blank(prs)
    if d.get("image") and os.path.exists(d["image"]):
        s.shapes.add_picture(d["image"], Inches(9.35), 0, Inches(3.98), H)
        gradient_rect(s, 9.26, 0, 0.09, 7.5, T["accent"], T["gold"])
    gradient_rect(s, 0.7, 0.58, 0.85, 0.09, T["accent"], T["gold"])
    if d.get("kicker"):
        box(s, 0.72, 0.8, 8.2, 0.4, d["kicker"], 13, "gold", bold=True)
    box(s, 0.7, 1.14, 8.35, 1.3, d["title"], 29, "ink", bold=True, spacing=1.2)
    y = 2.6
    for idx, pt in enumerate(d.get("points", []), 1):
        head, _, rest = pt.partition("：")
        circ = gradient_rect(s, 0.72, y + 0.02, 0.42, 0.42, T["accent"], T["gold"],
                             shape=MSO_SHAPE.OVAL)
        tf = circ.text_frame; tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; p.text = str(idx)
        for r in p.runs:
            r.font.name = FONT; r.font.size = Pt(15); r.font.bold = True
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        tb = s.shapes.add_textbox(Inches(1.42), Inches(y), Inches(7.55), Inches(0.95))
        tf2 = tb.text_frame; tf2.word_wrap = True
        p2 = tf2.paragraphs[0]; p2.line_spacing = 1.25
        if rest:
            r1 = p2.add_run(); r1.text = head + "："
            r1.font.name = FONT; r1.font.size = Pt(17.5); r1.font.bold = True
            r1.font.color.rgb = C("accent")
            r2 = p2.add_run(); r2.text = rest
            r2.font.name = FONT; r2.font.size = Pt(17.5); r2.font.color.rgb = C("ink")
        else:
            p2.text = pt
            for r in p2.runs:
                r.font.name = FONT; r.font.size = Pt(17.5); r.font.color.rgb = C("ink")
        y += 0.85 if len(pt) <= 36 else 1.25
    if d.get("note"):
        box(s, 0.7, 6.6, 8.3, 0.45, d["note"], 13, "muted")
    gradient_rect(s, 0, 7.42, 9.35, 0.08, T["accent"], T["gold"])

def statement(prs, d, page):
    """Full-bleed image + huge statement — the wow page."""
    s = blank(prs)
    if d.get("image") and os.path.exists(d["image"]):
        s.shapes.add_picture(d["image"], 0, 0, W, H)
    alpha_shape(s, 0, 0, 13.33, 7.5, (0xFF, 0xFB, 0xF2), 66, shape=MSO_SHAPE.RECTANGLE)
    gradient_rect(s, 0.9, 1.55, 0.95, 0.1, T["accent"], T["gold"])
    if d.get("kicker"):
        box(s, 0.92, 1.85, 11.5, 0.45, " ".join(d["kicker"]), 13, "accent", bold=True)
    box(s, 0.9, 2.4, 11.6, 2.2, d["title"], fit_size(d["title"], 10.0, 46, 28), "ink", bold=True, spacing=1.25)
    if d.get("subtitle"):
        box(s, 0.92, 4.85, 10.8, 1.0, d["subtitle"], 19, RGBColor(0x5A, 0x47, 0x33), spacing=1.4)
    gradient_rect(s, 0, 7.42, 13.33, 0.08, T["accent"], T["gold"])

def timeline(prs, d, page):
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    items = d["items"]; n = len(items)
    y = 3.55
    gradient_rect(s, 1.0, y, 11.33, 0.07, T["accent"], T["gold"])
    step = 11.33 / n
    for i, it in enumerate(items):
        cx = 1.0 + step * i + step / 2
        circ = gradient_rect(s, cx - 0.31, y - 0.28, 0.62, 0.62, T["accent"], T["gold"],
                             shape=MSO_SHAPE.OVAL)
        add_shadow(circ)
        tf = circ.text_frame; tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; p.text = str(i + 1)
        for r in p.runs:
            r.font.name = FONT; r.font.size = Pt(19); r.font.bold = True
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        box(s, cx - step / 2 + 0.12, y - 1.25, step - 0.24, 0.5, it["when"], 17,
            "accent", bold=True, align=PP_ALIGN.CENTER)
        box(s, cx - step / 2 + 0.12, y + 0.62, step - 0.24, 1.5, it["what"], 15.5,
            "ink", align=PP_ALIGN.CENTER, spacing=1.3)
    if d.get("note"):
        box(s, 0.7, 6.55, 11.93, 0.45, d["note"], 13, "muted")

def hero(prs, d, page):
    """Keynote-style giant-number page: one number, one line, nothing else."""
    s = blank(prs)
    alpha_shape(s, 9.9, -2.4, 5.8, 5.8, T["gold"], 10)
    alpha_shape(s, -2.2, 4.9, 4.6, 4.6, T["accent"], 7)
    if d.get("kicker"):
        box(s, 0.9, 1.35, 11.5, 0.45, " ".join(d["kicker"]), 13, "gold", bold=True,
            align=PP_ALIGN.CENTER)
    box(s, 0.9, 2.05, 11.53, 2.3, d["value"], fit_size(str(d["value"]), 11.3, 110, 48), "accent", bold=True,
        align=PP_ALIGN.CENTER)
    gradient_rect(s, 6.24, 4.62, 0.85, 0.09, T["accent"], T["gold"])
    box(s, 1.9, 4.95, 9.53, 1.1, d["label"], 24, "ink", bold=True,
        align=PP_ALIGN.CENTER, spacing=1.3)
    if d.get("sub"):
        box(s, 1.9, 6.05, 9.53, 0.5, d["sub"], 15, "muted", align=PP_ALIGN.CENTER)
    gradient_rect(s, 0, 7.42, 13.33, 0.08, T["accent"], T["gold"])

def chart_insight(prs, d, page):
    """Chart left + structured analysis panel right — department-report style."""
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    if d.get("chart") == "donut":
        # donut drawn as high-res PNG (PIL): native doughnut/block-arc render broken in WPS
        from PIL import Image, ImageDraw
        vals = d["series"][0]["values"]; cats = d["categories"]; total = sum(vals)
        S = 1400; img = Image.new("RGBA", (S, S), (0, 0, 0, 0)); dr = ImageDraw.Draw(img)
        ang = -90.0
        for i, v in enumerate(vals):
            sweep = 360.0 * v / total
            dr.pieslice([30, 30, S - 30, S - 30], ang, ang + sweep,
                        fill=T["chart"][i % len(T["chart"])] + (255,))
            ang += sweep
        hole = int(S * 0.30)
        dr.ellipse([S//2 - hole, S//2 - hole, S//2 + hole, S//2 + hole], fill=(0, 0, 0, 0))
        # punch hole via alpha mask
        mask = Image.new("L", (S, S), 0); md = ImageDraw.Draw(mask)
        md.ellipse([30, 30, S - 30, S - 30], fill=255)
        md.ellipse([S//2 - hole, S//2 - hole, S//2 + hole, S//2 + hole], fill=0)
        img.putalpha(mask)
        # white separators
        import math
        ang = -90.0
        for v in vals:
            sweep = 360.0 * v / total
            for a in (ang, ang + sweep):
                x1 = S//2 + hole * math.cos(math.radians(a)); y1 = S//2 + hole * math.sin(math.radians(a))
                x2 = S//2 + (S//2 - 30) * math.cos(math.radians(a)); y2 = S//2 + (S//2 - 30) * math.sin(math.radians(a))
                dr.line([x1, y1, x2, y2], fill=(253, 251, 246, 255), width=10)
            ang += sweep
        path = "/tmp/donut_%d.png" % page
        img.save(path)
        s.shapes.add_picture(path, Inches(1.15), Inches(2.25), Inches(4.1), Inches(4.1))
        if d.get("center_label"):
            box(s, 2.2, 3.98, 2.0, 0.55, d["center_label"], 23, "accent", bold=True,
                align=PP_ALIGN.CENTER)
            if d.get("center_sub"):
                box(s, 2.2, 4.54, 2.0, 0.35, d["center_sub"], 12, "muted", align=PP_ALIGN.CENTER)
        unit = d.get("unit", "")
        n_cat = max(len(cats), 1)
        lstep = min(1.18, 3.7 / n_cat)
        ly = 2.75 if n_cat <= 3 else 2.5
        for i, (c, v) in enumerate(zip(cats, vals)):
            rect(s, 5.75, ly + 0.06, 0.3, 0.3, RGBColor(*T["chart"][i % len(T["chart"])]),
                 shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            box(s, 6.18, ly, 2.5, 0.42, c, fit_size(c, 2.45, 17, 13), "ink", bold=True)
            box(s, 6.18, ly + lstep * 0.38, 2.5, 0.4, f"{v:g}{unit} · {v/total*100:.1f}%", 15, "accent", bold=True)
            ly += lstep
        _insight_panel(s, d)
        return
    cd = CategoryChartData(); cd.categories = d["categories"]
    for ser in d["series"]:
        cd.add_series(ser["name"], ser["values"])
    ctype = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS,
             "donut": XL_CHART_TYPE.DOUGHNUT, "hbar": XL_CHART_TYPE.BAR_CLUSTERED,
             "stacked": XL_CHART_TYPE.COLUMN_STACKED,
             "stacked100": XL_CHART_TYPE.COLUMN_STACKED_100}.get(d.get("chart", "bar"), XL_CHART_TYPE.COLUMN_CLUSTERED)
    gf = s.shapes.add_chart(ctype, Inches(0.7), Inches(2.2), Inches(7.6), Inches(4.3), cd)
    ch = gf.chart
    ch.has_legend = len(d["series"]) > 1
    if ch.has_legend:
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.font.name = FONT; ch.legend.font.size = Pt(12)
        ch.legend.font.color.rgb = C("ink")
    ch.has_title = False
    if d.get("chart") != "donut":
        for ax in (ch.category_axis, ch.value_axis):
            ax.tick_labels.font.name = FONT; ax.tick_labels.font.size = Pt(12)
            ax.tick_labels.font.color.rgb = C("ink")
        ch.value_axis.has_major_gridlines = True
        ch.value_axis.major_gridlines.format.line.color.rgb = C("muted")
        ch.value_axis.major_gridlines.format.line.width = Pt(0.5)
        if d.get("unit"):
            ch.value_axis.has_title = True
            ch.value_axis.axis_title.text_frame.text = d["unit"]
            for p in ch.value_axis.axis_title.text_frame.paragraphs:
                for r in p.runs:
                    r.font.name = FONT; r.font.size = Pt(11); r.font.color.rgb = C("muted")
    if d.get("chart") == "donut":
        ch.has_legend = True
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.font.name = FONT; ch.legend.font.size = Pt(12)
        ch.legend.font.color.rgb = C("ink")
        from lxml import etree
        dc = ch._chartSpace.find('.//{http://schemas.openxmlformats.org/drawingml/2006/chart}doughnutChart')
        if dc is not None:
            for tag, val in (("varyColors", "1"), ("holeSize", "58"), ("firstSliceAng", "0")):
                el = etree.SubElement(dc, '{http://schemas.openxmlformats.org/drawingml/2006/chart}' + tag)
                el.set('val', val)
        ser = ch.series[0]
        for i, pt in enumerate(ser.points):
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = RGBColor(*T["chart"][i % len(T["chart"])])
        ser.has_data_labels = True
        dl = ser.data_labels; dl.show_value = True
        dl.font.name = FONT; dl.font.size = Pt(12); dl.font.bold = True
        dl.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if d.get("center_label"):
            box(s, 3.5, 3.85, 2.0, 0.55, d["center_label"], 21, "accent", bold=True,
                align=PP_ALIGN.CENTER)
            if d.get("center_sub"):
                box(s, 3.5, 4.42, 2.0, 0.35, d["center_sub"], 11.5, "muted",
                    align=PP_ALIGN.CENTER)
    else:
        for i, ser in enumerate(ch.series):
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = RGBColor(*T["chart"][i % len(T["chart"])])
            ser.has_data_labels = True
            dl = ser.data_labels
            dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
            dl.font.name = FONT; dl.font.size = Pt(11.5); dl.font.color.rgb = C("ink")
    _insight_panel(s, d)

def _insight_panel(s, d):
    px = 8.75
    add_shadow(rect(s, px, 2.2, 3.88, 4.3, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE, line="gold"))
    gradient_rect(s, px + 0.18, 2.2, 3.52, 0.09, T["accent"], T["gold"])
    box(s, px + 0.32, 2.48, 3.3, 0.45, d.get("insight_title", "数据解读"), 16.5,
        "accent", bold=True)
    y = 3.02
    for pt in d.get("insights", []):
        rect(s, px + 0.34, y + 0.1, 0.11, 0.11, "gold")
        _lines = max(1, -(-int(_text_w_in(pt, 13.5) * 100) // 305))
        box(s, px + 0.62, y, 3.05, min(0.95, _lines * 0.26 + 0.05), pt, 13.5, "ink", spacing=1.28)
        y += 0.62 if len(pt) <= 24 else (0.88 if len(pt) <= 40 else 1.08)
    if d.get("note"):
        box(s, 0.7, 6.6, 11.93, 0.45, d["note"], 13, "muted")

def bento(prs, d, page):
    """Bento grid: varied-size cards, one hero cell — designed composition, not stacked text."""
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    cells = d["cells"]  # each: {value,label,sub,span} span 2 = wide hero
    # layout: row1 hero(2) + normal, row2 three normals (for 5 cells); generic grid fallback
    x0, y0, gap = 0.7, 2.2, 0.28
    total_w = 11.93
    if len(cells) == 5:
        layout = [(0, 0, 2, 1), (2, 0, 1, 1), (0, 1, 1, 1), (1, 1, 1, 1), (2, 1, 1, 1)]
        cols, rows = 3, 2
    else:
        cols = 3; rows = (len(cells) + cols - 1) // cols
        layout = [(i % cols, i // cols, 1, 1) for i in range(len(cells))]
    cw = (total_w - gap * (cols - 1)) / cols
    chh = (4.25 - gap * (rows - 1)) / rows
    for cell, (cx, cy, sx, sy) in zip(cells, layout):
        x = x0 + cx * (cw + gap); y = y0 + cy * (chh + gap)
        w = cw * sx + gap * (sx - 1); h = chh * sy + gap * (sy - 1)
        if cell.get("hero"):
            card = gradient_rect(s, x, y, w, h, T["accent"], T["gold"],
                                 shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            add_shadow(card)
            cy = y + h / 2
            box(s, x + 0.45, cy - 0.82, w - 0.9, 0.95, cell["value"], fit_size(cell["value"], w - 1.0, 52, 28),
                RGBColor(0xFF, 0xFF, 0xFF), bold=True)
            box(s, x + 0.47, cy + 0.18, w - 0.9, 0.45, cell["label"], 18,
                RGBColor(0xFF, 0xFF, 0xFF), bold=True)
            if cell.get("sub"):
                box(s, x + 0.47, cy + 0.58, w - 0.9, 0.35, cell["sub"], 13.5,
                    RGBColor(0xFF, 0xF3, 0xE2))
        else:
            add_shadow(rect(s, x, y, w, h, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE, line="gold"))
            cy = y + h / 2
            gradient_rect(s, x + 0.32, cy - 0.78, 0.5, 0.08, T["accent"], T["gold"])
            box(s, x + 0.3, cy - 0.58, w - 0.6, 0.8, cell["value"], fit_size(cell["value"], w - 0.7, 36, 20), "accent", bold=True)
            box(s, x + 0.32, cy + 0.24, w - 0.6, 0.42, cell["label"], 16, "ink", bold=True)
            if cell.get("sub"):
                box(s, x + 0.32, cy + 0.62, w - 0.6, 0.35, cell["sub"], 12.5, "muted")
    if d.get("note"):
        box(s, 0.7, 6.6, 11.93, 0.45, d["note"], 13, "muted")

def hero_cards(prs, d, page):
    """One headline metric band on top, equal sub-metric cards below; all content centered."""
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    hero = d["hero"]
    band = gradient_rect(s, 0.7, 2.15, 11.93, 1.95, T["accent"], T["gold"],
                         shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    band.adjustments[0] = 0.07
    add_shadow(band)
    box(s, 0.95, 2.42, 4.4, 1.0, hero["value"], fit_size(hero["value"], 4.3, 54, 28), RGBColor(0xFF, 0xFF, 0xFF),
        bold=True, align=PP_ALIGN.CENTER)
    box(s, 0.95, 3.5, 4.4, 0.4, hero["label"], 17, RGBColor(0xFF, 0xFF, 0xFF),
        bold=True, align=PP_ALIGN.CENTER)
    gradient_rect(s, 5.6, 2.5, 0.035, 1.25, RGBColor(0xFF, 0xF3, 0xE2), RGBColor(0xFF, 0xF3, 0xE2))
    lines = hero.get("lines", [])
    if len(lines) > 6:
        raise ValueError(f"hero_cards 第{page}页 hero lines {len(lines)} 行超过上限 6 行，请精简")
    lsize = 17 if len(lines) <= 3 else (14.5 if len(lines) == 4 else 13)
    lstep = min(0.52, 1.6 / max(len(lines), 1))
    y = 3.125 - lstep * len(lines) / 2
    for line in lines:
        box(s, 6.0, y, 6.3, lstep, line, fit_size(line, 6.2, lsize, 11), RGBColor(0xFF, 0xFF, 0xFF))
        y += lstep
    cards = d["cards"]; n = len(cards)
    cw = (11.93 - 0.28 * (n - 1)) / n
    for i, c in enumerate(cards):
        x = 0.7 + i * (cw + 0.28)
        card = rect(s, x, 4.38, cw, 1.95, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE, line="gold")
        card.adjustments[0] = 0.08
        add_shadow(card)
        gradient_rect(s, x + cw / 2 - 0.25, 4.62, 0.5, 0.08, T["accent"], T["gold"])
        box(s, x + 0.15, 4.82, cw - 0.3, 0.75, c["value"], fit_size(c["value"], cw - 0.4, 34, 18), "accent", bold=True,
            align=PP_ALIGN.CENTER)
        box(s, x + 0.15, 5.58, cw - 0.3, 0.4, c["label"], fit_size(c["label"], cw - 0.4, 15.5, 11), "ink", bold=True,
            align=PP_ALIGN.CENTER)
        if c.get("sub"):
            box(s, x + 0.15, 5.94, cw - 0.3, 0.35, c["sub"], fit_size(c["sub"], cw - 0.4, 12.5, 10), "muted",
                align=PP_ALIGN.CENTER)
    if d.get("note"):
        box(s, 0.7, 6.58, 11.93, 0.45, d["note"], 13, "muted")

def toc(prs, d, page):
    if d.get("variant") == "list" or (LAYOUT == "varied" and SEED % 2 == 1):
        s = blank(prs); header(s, d["title"], page, d.get("kicker"))
        items = d["items"]; rh = min(1.25, 4.3 / max(len(items),1))
        for i, it in enumerate(items):
            y = 2.35 + i * (rh + 0.22)
            row = rect(s, 0.7, y, 11.93, rh, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE, line="gold")
            row.adjustments[0] = 0.09; add_shadow(row)
            box(s, 1.05, y + rh/2 - 0.42, 1.5, 0.85, f"{i+1:02d}", 38, "accent", bold=True)
            box(s, 2.7, y + 0.16, 6.5, 0.55, it["head"], 21, "ink", bold=True)
            box(s, 2.7, y + 0.72, 8.5, 0.45, it.get("sub",""), 14, "muted")
            gradient_rect(s, 12.15, y + 0.22, 0.09, rh - 0.44, T["accent"], T["gold"])
        return
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    items = d["items"]; n = len(items)
    cw = (11.93 - 0.28 * (n - 1)) / n
    for i, it in enumerate(items):
        x = 0.7 + i * (cw + 0.28)
        card = rect(s, x, 2.6, cw, 3.6, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE, line="gold")
        card.adjustments[0] = 0.06
        add_shadow(card)
        circ = gradient_rect(s, x + cw/2 - 0.42, 3.0, 0.84, 0.84, T["accent"], T["gold"], shape=MSO_SHAPE.OVAL)
        tf = circ.text_frame; tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; p.text = str(i + 1)
        for r in p.runs:
            r.font.name = FONT; r.font.size = Pt(30); r.font.bold = True
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        box(s, x + 0.15, 4.15, cw - 0.3, 0.9, it["head"], fit_size(it["head"], cw - 0.4, 19, 13), "ink", bold=True,
            align=PP_ALIGN.CENTER, spacing=1.25)
        box(s, x + 0.2, 5.15, cw - 0.4, 0.8, it.get("sub", ""), 13, "muted",
            align=PP_ALIGN.CENTER, spacing=1.3)

def section(prs, d, page):
    s = blank(prs)
    if d.get("image") and os.path.exists(d["image"]):
        s.shapes.add_picture(d["image"], 0, 0, W, H)
        alpha_shape(s, 0, 0, 13.33, 7.5, (0xFF, 0xFB, 0xF2), d.get("overlay", 68), shape=MSO_SHAPE.RECTANGLE)
    box(s, 0.9, 2.35, 3.2, 1.6, d.get("num", ""), 84, RGBColor(0xE8, 0xC9, 0x8F), bold=True)
    gradient_rect(s, 0.95, 4.05, 0.85, 0.09, T["accent"], T["gold"])
    box(s, 0.9, 4.35, 11.5, 1.0, d["title"], 40, "ink", bold=True)
    if d.get("subtitle"):
        box(s, 0.92, 5.45, 11.5, 0.55, d["subtitle"], 17, "muted")
    gradient_rect(s, 0, 7.42, 13.33, 0.08, T["accent"], T["gold"])


def compare(prs, d, page):
    """Two-column VS comparison with center badge."""
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    for side, x in (("left", 0.7), ("right", 6.95)):
        col = d[side]
        hero = side == "right"
        if hero:
            card_r = rect(s, x, 2.25, 5.68, 4.15, "accent",
                          shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            card_r.adjustments[0] = 0.07
            add_shadow(card_r)
            tc, sc = C("on_accent") if "on_accent" in T else RGBColor(0x2B,0x1A,0x08), C("on_accent") if "on_accent" in T else RGBColor(0x4A,0x2E,0x12)
        else:
            card_l = rect(s, x, 2.25, 5.68, 4.15, "card",
                          shape=MSO_SHAPE.ROUNDED_RECTANGLE, line="gold")
            card_l.adjustments[0] = 0.07
            add_shadow(card_l)
            tc, sc = C("ink"), C("muted")
        box(s, x + 0.45, 2.6, 4.8, 0.6, col["head"], 24, tc, bold=True)
        box(s, x + 0.45, 3.25, 4.8, 0.45, col.get("sub", ""), 14.5, sc)
        if len(col["points"]) > 8:
            raise ValueError(f"compare 第{page}页每侧 {len(col['points'])} 条要点超过上限 8 条，请精简或拆页")
        n_pt = max(len(col["points"]), 1)
        pstep = min(0.58, 2.28 / n_pt)
        psize = 15.5 if n_pt <= 4 else (14 if n_pt <= 6 else 12.5)
        y = 3.95
        for pt in col["points"]:
            # 默认中性圆点：✓/✕ 会把中性对比误读成一边全对一边全错
            # （2026-12-22 盲测自建仓 vs 外包仓）。明确褒贬时传 verdict:true，
            # 或每侧单独传 mark。
            default_mark = ("✓" if hero else "✕") if d.get("verdict") else "•"
            box(s, x + 0.45, y, 0.4, 0.4, col.get("mark", default_mark), 16,
                (C("on_accent") if "on_accent" in T else RGBColor(0x2B,0x1A,0x08)) if hero else C("accent"), bold=True)
            box(s, x + 0.88, y + 0.02, 4.45, pstep, pt, fit_size(pt, 4.4, psize, 11), tc)
            y += pstep
    badge = gradient_rect(s, 6.32, 3.95, 0.7, 0.7, T["gold"], T["accent"],
                          shape=MSO_SHAPE.OVAL)
    add_shadow(badge)
    tf = badge.text_frame; tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; p.text = "VS"
    for r in p.runs:
        r.font.name = FONT; r.font.size = Pt(17); r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    if d.get("note"):
        box(s, 0.7, 6.6, 11.93, 0.45, d["note"], 13, "muted")

def flow(prs, d, page):
    """Chevron process diagram; variant=vertical gives a left-rail step list."""
    if d.get("variant") == "vertical" or len(d.get("steps", [])) >= 5:
        # 步数>=5 横向箭头必然竖排溢出，自动改左侧时间轴竖排
        s = blank(prs); header(s, d["title"], page, d.get("kicker"))
        steps = d["steps"]; rh = min(1.05, (4.25 - 0.25 * (len(steps) - 1)) / max(len(steps), 1))
        gradient_rect(s, 1.32, 2.45, 0.06, rh * len(steps) + 0.25 * (len(steps)-1) - 0.3, T["accent"], T["gold"])
        for i, st in enumerate(steps):
            y = 2.35 + i * (rh + 0.25)
            _cd = min(0.86, rh)
            circ = gradient_rect(s, 1.35 - _cd / 2, y + 0.05, _cd, _cd, T["accent"], T["gold"], shape=MSO_SHAPE.OVAL)
            tf = circ.text_frame; tf.word_wrap = False
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            pp = tf.paragraphs[0]; pp.alignment = PP_ALIGN.CENTER; pp.text = str(i+1)
            for r in pp.runs:
                r.font.name = FONT; r.font.size = Pt(24); r.font.bold = True
                r.font.color.rgb = RGBColor(0xFF,0xFF,0xFF)
            box(s, 2.15, y, 3.1, 0.6, st["head"], fit_size(st["head"], 3.05, 19, 13), "accent", bold=True)
            box(s, 5.35, y + 0.04, 7.2, rh, st["what"], 15, "ink", spacing=1.3)
        if d.get("note"):
            box(s, 0.7, 6.62, 11.93, 0.45, d["note"], 13, "muted")
        return
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    steps = d["steps"]; n = len(steps)
    total_w, gap = 11.93, 0.18
    cw = (total_w - gap * (n - 1)) / n
    for i, st in enumerate(steps):
        x = 0.7 + i * (cw + gap)
        grad_from = tuple(int(T["accent"][k] + (T["gold"][k] - T["accent"][k]) * i / max(1, n - 1)) for k in range(3))
        grad_to = tuple(int(T["accent"][k] + (T["gold"][k] - T["accent"][k]) * (i + 1) / max(1, n)) for k in range(3))
        chev = gradient_rect(s, x, 2.7, cw, 1.15, grad_from, grad_to, shape=MSO_SHAPE.CHEVRON)
        add_shadow(chev)
        tf = chev.text_frame; tf.word_wrap = True
        tf.margin_left = Inches(0.32); tf.margin_right = Inches(0.1)
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; p.text = st["head"]
        for r in p.runs:
            r.font.name = FONT; r.font.size = Pt(fit_size(st["head"], cw - 0.5, 18, 11)); r.font.bold = True
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        _wl = max(1, -(-int(_text_w_in(st["what"], 14.5) * 100) // max(int((cw - 0.3) * 100), 1)))
        box(s, x + 0.15, 4.15, cw - 0.3, 1.6, st["what"], 14.5 if _wl <= 4 else (13 if _wl <= 5 else 11.5), "ink",
            align=PP_ALIGN.CENTER, spacing=1.35)
    if d.get("note"):
        box(s, 0.7, 6.15, 11.93, 0.6, d["note"], 14, "muted", align=PP_ALIGN.CENTER)

def _morph_transition(slide):
    from lxml import etree
    xml = ('<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
           'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" '
           'spd="slow"><p14:morph type="byObject"/></p:transition>')
    el = etree.fromstring(xml)
    slide._element.insert(2, el)

def _picture_fill_run(run, slide, image_path):
    """Fill text glyphs with a picture (THANKS-style)."""
    from pptx.oxml.ns import qn
    from lxml import etree
    _, rId = slide.part.get_or_add_image_part(image_path)
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:solidFill", "a:noFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"):
        e = rPr.find(qn(tag))
        if e is not None:
            rPr.remove(e)
    blip = etree.fromstring(
        '<a:blipFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'rotWithShape="1"><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>' % rId)
    ln = rPr.find(qn("a:ln"))
    if ln is not None:
        ln.addnext(blip)
    else:
        rPr.insert(0, blip)

def closing_morph(prs, d):
    """Cinematic closing: full-bleed image + line, morphs into giant picture-filled THANKS."""
    img = d["image"]
    s1 = blank(prs)
    s1.shapes.add_picture(img, 0, 0, W, H)
    box(s1, 1.2, 2.55, 10.93, 1.3, d.get("line", "愿你我携手赴青云"), 54,
        RGBColor(0xFF, 0xFF, 0xFF), bold=True, align=PP_ALIGN.CENTER)
    if d.get("sub"):
        box(s1, 1.2, 3.95, 10.93, 0.55, d["sub"], 16,
            RGBColor(0xFF, 0xF3, 0xE2), align=PP_ALIGN.CENTER)
    s2 = blank(prs)
    rect(s2, 0, 0, 13.333, 7.5, RGBColor(0x0A, 0x0A, 0x0C))
    tb = s2.shapes.add_textbox(Inches(0.4), Inches(2.15), Inches(12.53), Inches(2.6))
    tf = tb.text_frame; tf.word_wrap = False
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    run = p.add_run(); run.text = d.get("word", "THANKS")
    run.font.name = "Arial Black"; run.font.size = Pt(150); run.font.bold = True
    _picture_fill_run(run, s2, img)
    if d.get("sub2"):
        box(s2, 1.2, 5.15, 10.93, 0.55, d["sub2"], 17,
            RGBColor(0xD8, 0xD8, 0xDE), align=PP_ALIGN.CENTER)
    _morph_transition(s2)

def closing(prs, d):
    s = blank(prs)
    if d.get("image") and os.path.exists(d["image"]):
        s.shapes.add_picture(d["image"], 0, 0, W, H)
    alpha_shape(s, 0, 0, 13.33, 7.5, (0xFF, 0xFB, 0xF2), d.get("overlay", 72), shape=MSO_SHAPE.RECTANGLE)
    # thin double frame
    for inset, wd in ((0.32, 1.5), (0.42, 0.75)):
        fr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(inset), Inches(inset),
                                Inches(13.33 - 2 * inset), Inches(7.5 - 2 * inset))
        fr.fill.background(); fr.line.color.rgb = C("gold"); fr.line.width = Pt(wd)
        fr.shadow.inherit = False
    if d.get("kicker"):
        box(s, 1.67, 1.7, 10, 0.55, d["kicker"], 20, "accent", bold=True,
            align=PP_ALIGN.CENTER)
    gradient_rect(s, 6.24, 2.42, 0.85, 0.09, T["accent"], T["gold"])
    tsize = 60 if len(d["title"]) <= 11 else (48 if len(d["title"]) <= 15 else 40)
    box(s, 1.17, 2.72, 11, 1.4, d["title"], tsize, "ink", bold=True, align=PP_ALIGN.CENTER)
    if d.get("subtitle"):
        box(s, 1.67, 4.35, 10, 0.6, d["subtitle"], 22, "accent", bold=True,
            align=PP_ALIGN.CENTER)
    if d.get("footer"):
        box(s, 1.67, 5.85, 10, 0.5, d["footer"], 14, RGBColor(0x5A, 0x47, 0x33),
            align=PP_ALIGN.CENTER)

def add_transition(slide, kind="fade"):
    """Native slide transition via DrawingML/PresentationML XML."""
    from pptx.oxml.ns import qn
    from lxml import etree
    sld = slide._element
    el = sld.find(qn("p:transition"))
    if el is not None:
        return  # keep existing (e.g. morph)
    inner = {"fade": '<p:fade thruBlk="1"/>',
             "push": '<p:push orient="horz" dir="l"/>',
             "wipe": '<p:wipe thruBlk="1"/>',
             "cover": '<p:cover orient="horz" dir="l"/>'}.get(kind, '<p:fade thruBlk="1"/>')
    xml = (f'<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
           f'spd="med" advClick="1">{inner}</p:transition>')
    trans = etree.fromstring(xml)
    timing = sld.find(qn("p:timing"))
    if timing is not None:
        timing.addprevious(trans)
    else:
        sld.append(trans)

def add_entrance_animations(slide):
    """Fade-in entrance for content shapes, one click per shape group order."""
    from pptx.oxml.ns import qn
    from lxml import etree
    def _animatable(sh):
        if not sh.width or sh.width <= Inches(0.3):
            return False
        if sh.has_text_frame and sh.text_frame.text.strip():
            return True
        if sh.has_chart or sh.has_table:
            return True
        return sh.shape_type == 13 and sh.width > Inches(3)  # big picture
    shapes = [sh for sh in slide.shapes if _animatable(sh)]
    if not shapes:
        return
    # group shapes into at most 6 click steps, fading in together per step
    import math
    per = max(1, math.ceil(len(shapes) / 6))
    groups = [shapes[i:i + per] for i in range(0, len(shapes), per)]
    nodes = []
    nid = 3
    for group in groups:
        pars = []
        for sh in group:
            spid = sh.shape_id
            pars.append(f'''
            <p:par><p:cTn id="{nid+2}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect">
            <p:stCondLst><p:cond delay="0"/></p:stCondLst>
            <p:childTnLst><p:set><p:cBhvr><p:cTn id="{nid+3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
            <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>
            <p:to><p:strVal val="visible"/></p:to></p:set>
            <p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{nid+4}" dur="650"/>
            <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>
            </p:childTnLst></p:cTn></p:par>''')
            nid += 5
        nodes.append(f'''
        <p:par><p:cTn id="{nid}" fill="hold"><p:stCondLst><p:cond delay="indefinite" evt="onClick"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:stCondLst>
        <p:childTnLst><p:par><p:cTn id="{nid+1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>
        <p:childTnLst>{''.join(pars)}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>''')
        nid += 2
    xml = f'''<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
    <p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
    <p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
    {''.join(nodes)}
    </p:childTnLst></p:cTn>
    <p:prevCondLst><p:cond delay="indefinite" evt="onPrevClick"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
    <p:nextCondLst><p:cond delay="indefinite" evt="onNextClick"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
    </p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'''
    sld = slide._element
    old = sld.find(qn("p:timing"))
    if old is not None:
        sld.remove(old)
    sld.append(etree.fromstring(xml))

def add_shadow(shape, blur=90000, dist=38100, alpha=82000):
    """Soft outer shadow via effectLst XML."""
    from pptx.oxml.ns import qn
    from lxml import etree
    spPr = shape.fill._xPr
    xml = f'''<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
    <a:outerShdw blurRad="{blur}" dist="{dist}" dir="5400000" rotWithShape="0">
    <a:srgbClr val="8A6A3B"><a:alpha val="{alpha}"/></a:srgbClr></a:outerShdw></a:effectLst>'''
    old = spPr.find(qn("a:effectLst"))
    if old is not None:
        spPr.remove(old)
    spPr.append(etree.fromstring(xml))
    return shape


def _lerp(c1, c2, t):
    return tuple(int(a + (b - a) * t) for a, b in zip(c1, c2))

def stairs(prs, d, page):
    """Ascending steps: phased goals / roadmap. steps: [{head, what}]"""
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    steps = d.get("steps", []); n = max(len(steps), 1)
    x0, total_w, base = 0.85, 11.6, 5.95
    w = total_w / n
    for i, st in enumerate(steps):
        h = 1.15 + i * (2.5 / max(n - 1, 1))
        col = _lerp(T["accent"], T["gold"], i / max(n - 1, 1))
        rect(s, x0 + i * w + 0.06, base - h, w - 0.12, h, col, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        box(s, x0 + i * w + 0.16, base - h + 0.18, w - 0.32, 0.55, st["head"], fit_size(st["head"], w - 0.4, 18, 12),
            T.get("on_accent", (255,255,255)), bold=True, align=PP_ALIGN.CENTER)
        box(s, x0 + i * w + 0.14, base + 0.12, w - 0.28, 0.62, st.get("what", ""), fit_size(st.get("what", ""), (w - 0.28) * 2, 13.5, 11),
            "ink", align=PP_ALIGN.CENTER, spacing=1.2)
    if d.get("note"):
        box(s, 0.7, 6.72, 11.93, 0.35, d["note"], 13, "muted")

def pyramid(prs, d, page):
    """Layered hierarchy. layers: [{head, what}] top first."""
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    layers = d.get("layers", []); n = max(len(layers), 1)
    cx, top, lh = 4.6, 2.25, min(0.95, 4.3 / n)
    for i, la in enumerate(layers):
        w = 2.3 + i * (4.6 / max(n - 1, 1)) if n > 1 else 5.0
        col = _lerp(T["gold"], T["accent"], i / max(n - 1, 1))
        rect(s, cx - w / 2, top + i * (lh + 0.1), w, lh, col, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        box(s, cx - w / 2, top + i * (lh + 0.1) + lh / 2 - 0.26, w, 0.52, la["head"], 17,
            T.get("on_accent", (255,255,255)), bold=True, align=PP_ALIGN.CENTER)
        if la.get("what"):
            box(s, 8.55, top + i * (lh + 0.1) + lh / 2 - 0.42, 4.1, 0.85, la["what"], 14,
                "ink", spacing=1.2)

def funnel(prs, d, page):
    """Conversion funnel. stages: [{head, value, what}]"""
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    stages = d.get("stages", []); n = max(len(stages), 1)
    cx, top, lh = 4.7, 2.2, min(0.92, 4.4 / n)
    for i, st in enumerate(stages):
        w = 6.6 - i * (3.6 / max(n - 1, 1)) if n > 1 else 6.0
        col = _lerp(T["accent"], T["gold"], i / max(n - 1, 1))
        rect(s, cx - w / 2, top + i * (lh + 0.1), w, lh, col, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        label = st["head"] + ("　" + str(st["value"]) if st.get("value") else "")
        box(s, cx - w / 2, top + i * (lh + 0.1) + lh / 2 - 0.26, w, 0.52, label, 17,
            T.get("on_accent", (255,255,255)), bold=True, align=PP_ALIGN.CENTER)
        if st.get("what"):
            box(s, 8.6, top + i * (lh + 0.1) + lh / 2 - 0.42, 4.0, 0.85, st["what"], 14,
                "ink", spacing=1.2)

def matrix(prs, d, page):
    """2x2 quadrant. cells: [{head, points}] x_label/y_label optional."""
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    cells = d.get("cells", [])
    pos = [(1.15, 2.3), (6.95, 2.3), (1.15, 4.62), (6.95, 4.62)]
    for i, cell in enumerate(cells[:4]):
        x, y = pos[i]
        hero = i in (d.get("hero", [1]) if isinstance(d.get("hero", 1), list) else [d.get("hero", 1)])
        rect(s, x, y, 5.25, 2.12, "accent" if hero else "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        tc = T.get("on_accent", (255,255,255)) if hero else "ink"
        box(s, x + 0.32, y + 0.2, 4.6, 0.5, cell["head"], 18, tc, bold=True)
        pts = cell.get("points", [])
        box(s, x + 0.32, y + 0.78, 4.65, 1.2, "\n".join("· " + p for p in pts), 14, tc, spacing=1.25)
    if d.get("x_label"):
        box(s, 1.15, 6.82, 11.05, 0.35, d["x_label"], 12.5, "muted", align=PP_ALIGN.CENTER)
    if d.get("y_label"):
        box(s, 1.15, 1.98, 5.0, 0.32, d["y_label"], 12.5, "muted")

def bigstat(prs, d, page):
    """One huge number + supporting points. value, label, points."""
    s = blank(prs); header(s, d["title"], page, d.get("kicker"))
    box(s, 0.7, 2.5, 6.2, 1.9, str(d.get("value", "")), fit_size(str(d.get("value", "")), 6.1, 88, 40), "accent", bold=True)
    box(s, 0.75, 4.45, 6.0, 0.6, d.get("label", ""), 19, "ink", bold=True)
    if d.get("sub"):
        box(s, 0.75, 5.1, 5.9, 0.9, d["sub"], 15, "muted", spacing=1.3)
    pts = d.get("points", [])
    y = 2.65
    for pt in pts:
        head, _, rest = pt.partition("：")
        circ = gradient_rect(s, 7.5, y + 0.02, 0.36, 0.36, T["accent"], T["gold"], shape=MSO_SHAPE.OVAL)
        if rest:
            tb = s.shapes.add_textbox(Inches(8.1), Inches(y), Inches(4.5), Inches(0.95))
            tf = tb.text_frame; tf.word_wrap = True
            p = tf.paragraphs[0]; p.line_spacing = 1.25
            r1 = p.add_run(); r1.text = head + "："
            r1.font.name = FONT; r1.font.size = Pt(16.5); r1.font.bold = True; r1.font.color.rgb = C("accent")
            r2 = p.add_run(); r2.text = rest
            r2.font.name = FONT; r2.font.size = Pt(16.5); r2.font.color.rgb = C("ink")
        else:
            box(s, 8.1, y, 4.5, 0.95, pt, 16.5, "ink", spacing=1.25)
        y += 0.95 if len(pt) <= 30 else 1.35


def main():
    global T, BRAND, SEED, LAYOUT
    data = json.load(open(sys.argv[1], encoding="utf-8"))
    BRAND = data.get("brand", "")
    SEED = int(data.get("style_seed", 0)); SEEN_PARTS.clear()
    LAYOUT = data.get("layout", "varied")
    T = dict(THEMES.get(data.get("theme", "wheat"), THEMES["wheat"]))
    # custom theme from a user template: {"theme_custom": {"accent":"#1F5C99", ...}}
    for k, v in (data.get("theme_custom") or {}).items():
        if isinstance(v, str) and v.startswith("#") and len(v) == 7:
            T[k] = tuple(int(v[i:i+2], 16) for i in (1, 3, 5))
        else:
            T[k] = v
    prs = Presentation(); prs.slide_width, prs.slide_height = W, H
    for i, d in enumerate(data["slides"], 1):
        t = d["type"]
        if t == "cover": cover(prs, d)
        elif t == "kpi": kpi(prs, d, i)
        elif t == "bullets": bullets(prs, d, i)
        elif t == "chart": chart(prs, d, i)
        elif t == "table": table(prs, d, i)
        elif t == "progress": progress(prs, d, i)
        elif t == "image_side": image_side(prs, d, i)
        elif t == "statement": statement(prs, d, i)
        elif t == "timeline": timeline(prs, d, i)
        elif t == "hero": hero(prs, d, i)
        elif t == "chart_insight": chart_insight(prs, d, i)
        elif t == "bento": bento(prs, d, i)
        elif t == "hero_cards": hero_cards(prs, d, i)
        elif t == "toc": toc(prs, d, i)
        elif t == "section": section(prs, d, i)
        elif t == "compare": compare(prs, d, i)
        elif t == "flow": flow(prs, d, i)
        elif t == "closing_morph": closing_morph(prs, d)
        elif t == "stairs": stairs(prs, d, i)
        elif t == "pyramid": pyramid(prs, d, i)
        elif t == "funnel": funnel(prs, d, i)
        elif t == "matrix": matrix(prs, d, i)
        elif t == "bigstat": bigstat(prs, d, i)
        elif t == "closing": closing(prs, d)
        else: raise ValueError(f"unknown slide type {t}")
        if d.get("source") and t not in ("cover", "closing", "closing_morph"):
            # 数据出处页脚：右下小字，与左侧 brand 页脚不冲突
            _src = str(d["source"])
            _txt = _src if _src.startswith("数据来源") else f"数据来源：{_src}"
            box(prs.slides[-1], 7.4, 7.08, 5.23, 0.3, _txt, fit_size(_txt, 5.15, 10.5, 9),
                "muted", align=PP_ALIGN.RIGHT)
        if d.get("hidden") or d.get("appendix"):
            prs.slides[-1]._element.set("show", "0")
        if d.get("notes"):
            ns = prs.slides[-1].notes_slide
            ns.notes_text_frame.text = d["notes"]
    if data.get("transitions", True):
        kinds = ["fade", "push", "fade", "cover", "fade", "push"]
        for i, slide in enumerate(prs.slides):
            add_transition(slide, kinds[i % len(kinds)])
    if data.get("animations", False):
        for slide in prs.slides:
            add_entrance_animations(slide)
    prs.save(sys.argv[2])
    print(f"saved {sys.argv[2]} with {len(data['slides'])} slides")

if __name__ == "__main__":
    main()
