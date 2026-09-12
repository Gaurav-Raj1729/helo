#!/usr/bin/env python3
"""Build the PROTEGETONTOIT.CA "Nano Roof Protection" pitch deck (English).

Run:  python3 deck/build_deck.py
Out:  deck/Protegetontoit_Nano_Roof_Protection_Pitch_Deck.pptx
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml.ns import qn
from lxml import etree
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
A = os.path.join(HERE, "assets")
OUT = os.path.join(HERE, "Protegetontoit_Nano_Roof_Protection_Pitch_Deck.pptx")

# ---------------------------------------------------------------- palette
NAVY = RGBColor(0x0B, 0x1E, 0x3D)
BLUE = RGBColor(0x15, 0x65, 0xD8)
LBLUE = RGBColor(0x5B, 0xA4, 0xFF)   # blue used on navy backgrounds
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x11, 0x11, 0x11)
GREY = RGBColor(0xF1, 0xF3, 0xF7)
MGREY = RGBColor(0xD6, 0xDA, 0xE1)
DGREY = RGBColor(0x5F, 0x66, 0x72)
SILVER = RGBColor(0xC9, 0xCE, 0xD6)
RED = RGBColor(0xD3, 0x2F, 0x2F)
BROWN = RGBColor(0x8B, 0x5A, 0x2B)

HEAD = "Arial Black"
BODY = "Arial"
SYM = "Segoe UI Symbol"

SW, SH = 13.333, 7.5
I = Inches

prs = Presentation()
prs.slide_width = I(SW)
prs.slide_height = I(SH)
BLANK = prs.slide_layouts[6]


# ---------------------------------------------------------------- helpers
def new_slide():
    return prs.slides.add_slide(BLANK)


def rect(slide, x, y, w, h, fill=None, line=None, lw=1.0, shape=MSO_SHAPE.RECTANGLE, radius=None, rotation=0):
    s = slide.shapes.add_shape(shape, I(x), I(y), I(w), I(h))
    s.shadow.inherit = False
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(lw)
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = radius
    if rotation:
        s.rotation = rotation
    s.text_frame.text = ""
    return s


def line(slide, x1, y1, x2, y2, color=BLUE, lw=1.0):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, I(x1), I(y1), I(x2), I(y2))
    c.line.color.rgb = color
    c.line.width = Pt(lw)
    return c


def tb(slide, x, y, w, h, content, size=10, color=BLACK, bold=False, font=BODY,
       align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, italic=False, line_spacing=None,
       space_after=None, margin=0.0):
    """content = str | list[para]; para = str | list[run]; run = str | (str, opts)"""
    box = slide.shapes.add_textbox(I(x), I(y), I(w), I(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = I(margin)
    tf.vertical_anchor = anchor
    paras = content if isinstance(content, list) else [content]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if line_spacing:
            p.line_spacing = line_spacing
        if space_after is not None:
            p.space_after = Pt(space_after)
        runs = para if isinstance(para, list) else [para]
        for run in runs:
            text, opt = (run, {}) if isinstance(run, str) else run
            r = p.add_run()
            r.text = text
            f = r.font
            f.size = Pt(opt.get("size", size))
            f.bold = opt.get("bold", bold)
            f.italic = opt.get("italic", italic)
            f.color.rgb = opt.get("color", color)
            f.name = opt.get("font", font)
    return box


def pic(slide, path, x, y, w, h, radius=0.12):
    """Add a picture cropped to the target aspect ratio, with rounded corners."""
    im = Image.open(path)
    iw, ih = im.size
    target, cur = w / h, iw / ih
    p = slide.shapes.add_picture(path, I(x), I(y), I(w), I(h))
    if cur > target:
        frac = 1 - target / cur
        p.crop_left = p.crop_right = frac / 2
    else:
        frac = 1 - cur / target
        p.crop_top = p.crop_bottom = frac / 2
    if radius:
        prst = p._element.spPr.find(qn("a:prstGeom"))
        prst.set("prst", "roundRect")
        av = prst.find(qn("a:avLst"))
        gd = etree.SubElement(av, qn("a:gd"))
        gd.set("name", "adj")
        gd.set("fmla", "val %d" % int(radius / min(w, h) * 100000))
    return p


def glyph(slide, ch, cx, cy, s, color=BLUE, font=SYM, bold=False):
    tb(slide, cx - s / 2, cy - s / 2, s, s, [[(ch, {"font": font})]], size=s * 52,
       color=color, bold=bold, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def icon(slide, kind, cx, cy, s=0.5, color=BLUE, lw=1.5):
    """Draw a thin-line icon centred at (cx, cy) inside an s x s box."""
    k = kind
    if k == "drop":
        rect(slide, cx - s * .26, cy - s * .3, s * .52, s * .6, line=color, lw=lw, shape=MSO_SHAPE.TEAR, rotation=315)
    elif k == "sun":
        rect(slide, cx - s * .36, cy - s * .36, s * .72, s * .72, line=color, lw=lw, shape=MSO_SHAPE.SUN)
    elif k == "shield":
        rect(slide, cx - s * .3, cy - s * .32, s * .6, s * .64, line=color, lw=lw, shape=MSO_SHAPE.PENTAGON, rotation=90)
    elif k == "shieldcheck":
        rect(slide, cx - s * .3, cy - s * .32, s * .6, s * .64, line=color, lw=lw, shape=MSO_SHAPE.PENTAGON, rotation=90)
        glyph(slide, "✓", cx, cy - s * .05, s * .5, color=color, bold=True)
    elif k == "house":
        rect(slide, cx - s * .32, cy - s * .32, s * .64, s * .64, line=color, lw=lw, shape=MSO_SHAPE.PENTAGON, rotation=270)
    elif k == "dollar":
        glyph(slide, "$", cx, cy, s * .9, color=color, font=BODY, bold=True)
    elif k == "rain":
        rect(slide, cx - s * .38, cy - s * .38, s * .76, s * .5, line=color, lw=lw, shape=MSO_SHAPE.CLOUD)
        for dx in (-.16, .0, .16):
            line(slide, cx + s * dx + s * .04, cy + s * .18, cx + s * dx - s * .04, cy + s * .36, color, lw)
    elif k == "snow":
        glyph(slide, "❄", cx, cy, s * .9, color=color)
    elif k == "clock":
        rect(slide, cx - s * .34, cy - s * .34, s * .68, s * .68, line=color, lw=lw, shape=MSO_SHAPE.OVAL)
        line(slide, cx, cy, cx, cy - s * .22, color, lw)
        line(slide, cx, cy, cx + s * .16, cy + s * .08, color, lw)
    elif k == "check":
        glyph(slide, "✓", cx, cy, s, color=color, bold=True)
    elif k == "x":
        glyph(slide, "✗", cx, cy, s, color=color, bold=True)
    elif k == "warning":
        glyph(slide, "⚠", cx, cy, s, color=color, bold=True)
    elif k == "clipboard":
        rect(slide, cx - s * .26, cy - s * .32, s * .52, s * .66, line=color, lw=lw, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.15)
        rect(slide, cx - s * .12, cy - s * .38, s * .24, s * .12, fill=color, line=None)
        glyph(slide, "✓", cx, cy + s * .04, s * .45, color=color, bold=True)
    elif k == "fleur":
        glyph(slide, "⚜", cx, cy, s * .95, color=color)
    elif k == "medal":
        glyph(slide, "✪", cx, cy, s * .95, color=color)
    elif k == "leaf":
        rect(slide, cx - s * .26, cy - s * .3, s * .52, s * .6, line=color, lw=lw, shape=MSO_SHAPE.TEAR, rotation=45)
        line(slide, cx - s * .16, cy + s * .2, cx + s * .12, cy - s * .12, color, lw * .7)
    elif k == "globe":
        rect(slide, cx - s * .34, cy - s * .34, s * .68, s * .68, line=color, lw=lw, shape=MSO_SHAPE.OVAL)
        rect(slide, cx - s * .14, cy - s * .34, s * .28, s * .68, line=color, lw=lw * .7, shape=MSO_SHAPE.OVAL)
        line(slide, cx - s * .34, cy, cx + s * .34, cy, color, lw * .7)
    elif k == "eye":
        rect(slide, cx - s * .4, cy - s * .2, s * .8, s * .4, line=color, lw=lw, shape=MSO_SHAPE.OVAL)
        rect(slide, cx - s * .1, cy - s * .1, s * .2, s * .2, fill=color, shape=MSO_SHAPE.OVAL)
    elif k == "molecule":
        pts = [(-.22, .16), (.22, .16), (0, -.22)]
        for i in range(3):
            for j in range(i + 1, 3):
                line(slide, cx + s * pts[i][0], cy + s * pts[i][1], cx + s * pts[j][0], cy + s * pts[j][1], color, lw)
        for px, py in pts:
            rect(slide, cx + s * px - s * .1, cy + s * py - s * .1, s * .2, s * .2, fill=color, shape=MSO_SHAPE.OVAL)
    elif k == "flask":
        glyph(slide, "⚗", cx, cy, s * .95, color=color)
    elif k == "particles":
        for px, py, r in [(-.22, -.18, .09), (.1, -.26, .06), (.24, .04, .1), (-.06, .08, .07), (-.24, .26, .06), (.14, .28, .08)]:
            rect(slide, cx + s * px - s * r, cy + s * py - s * r, s * r * 2, s * r * 2, fill=color, shape=MSO_SHAPE.OVAL)
    elif k == "target":
        rect(slide, cx - s * .36, cy - s * .36, s * .72, s * .72, line=color, lw=lw, shape=MSO_SHAPE.OVAL)
        rect(slide, cx - s * .22, cy - s * .22, s * .44, s * .44, line=color, lw=lw, shape=MSO_SHAPE.OVAL)
        rect(slide, cx - s * .08, cy - s * .08, s * .16, s * .16, fill=color, shape=MSO_SHAPE.OVAL)
    elif k == "camera":
        rect(slide, cx - s * .36, cy - s * .22, s * .72, s * .5, line=color, lw=lw, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2)
        rect(slide, cx - s * .12, cy - s * .32, s * .24, s * .12, line=color, lw=lw)
        rect(slide, cx - s * .14, cy - s * .11, s * .28, s * .28, line=color, lw=lw, shape=MSO_SHAPE.OVAL)
    elif k == "people":
        for dx in (-.16, .16):
            rect(slide, cx + s * dx - s * .11, cy - s * .32, s * .22, s * .22, line=color, lw=lw, shape=MSO_SHAPE.OVAL)
            rect(slide, cx + s * dx - s * .18, cy - s * .04, s * .36, s * .38, line=color, lw=lw, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.5)
    elif k == "handshake":
        rect(slide, cx - s * .38, cy - s * .2, s * .48, s * .4, line=color, lw=lw, shape=MSO_SHAPE.OVAL)
        rect(slide, cx - s * .10, cy - s * .2, s * .48, s * .4, line=color, lw=lw, shape=MSO_SHAPE.OVAL)
    elif k == "bulb":
        rect(slide, cx - s * .24, cy - s * .36, s * .48, s * .5, line=color, lw=lw, shape=MSO_SHAPE.OVAL)
        rect(slide, cx - s * .12, cy + s * .14, s * .24, s * .2, line=color, lw=lw, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.3)
    elif k == "maple":
        glyph(slide, "🍁", cx, cy, s * .9, color=color, font="Segoe UI Emoji")
    elif k == "grid":
        for dx in (-.2, .04):
            for dy in (-.2, .04):
                rect(slide, cx + s * dx, cy + s * dy, s * .16, s * .16, line=color, lw=lw)
    elif k == "tools":
        glyph(slide, "⚒", cx, cy, s * .95, color=color)
    elif k == "broom":
        line(slide, cx + s * .28, cy - s * .34, cx - s * .04, cy + s * .06, color, lw * 1.3)
        rect(slide, cx - s * .3, cy + s * .02, s * .38, s * .32, line=color, lw=lw, shape=MSO_SHAPE.TRAPEZOID)
    elif k == "calendar":
        rect(slide, cx - s * .32, cy - s * .26, s * .64, s * .58, line=color, lw=lw, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.12)
        line(slide, cx - s * .32, cy - s * .1, cx + s * .32, cy - s * .1, color, lw)
        for dx in (-.16, .16):
            line(slide, cx + s * dx, cy - s * .36, cx + s * dx, cy - s * .18, color, lw * 1.3)
    elif k == "layers":
        for i, dy in enumerate((-.22, -.02, .18)):
            rect(slide, cx - s * .34, cy + s * dy, s * .68, s * .1, line=color, lw=lw, shape=MSO_SHAPE.PARALLELOGRAM)
        rect(slide, cx - s * .07, cy - s * .38, s * .14, s * .7, fill=color, shape=MSO_SHAPE.DOWN_ARROW)
    elif k == "badge20":
        rect(slide, cx - s * .36, cy - s * .36, s * .72, s * .72, line=color, lw=lw, shape=MSO_SHAPE.OVAL)
        tb(slide, cx - s * .36, cy - s * .36, s * .72, s * .72, "20", size=s * 24, color=color, bold=True, font=HEAD,
           align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    elif k == "wave":
        glyph(slide, "≈", cx, cy, s, color=color, font=BODY, bold=True)
    elif k == "surface":  # droplet sitting on a surface line
        rect(slide, cx - s * .2, cy - s * .32, s * .4, s * .46, line=color, lw=lw, shape=MSO_SHAPE.TEAR, rotation=315)
        line(slide, cx - s * .38, cy + s * .22, cx + s * .38, cy + s * .22, color, lw * 1.3)
    elif k == "hexdrop":
        rect(slide, cx - s * .4, cy - s * .35, s * .8, s * .7, line=color, lw=lw, shape=MSO_SHAPE.HEXAGON)
        rect(slide, cx - s * .16, cy - s * .2, s * .32, s * .38, line=color, lw=lw, shape=MSO_SHAPE.TEAR, rotation=315)
    else:
        raise ValueError(kind)


def hex_icon(slide, kind, cx, cy, size=0.8, color=BLUE, inner=None):
    """Thin blue hexagon outline with an icon inside."""
    rect(slide, cx - size / 2, cy - size * .45, size, size * .9, line=color, lw=1.5, shape=MSO_SHAPE.HEXAGON)
    icon(slide, kind, cx, cy, inner or size * .5, color=color)


def wordmark(slide, x, y, size=14, dark=True, w=4.5):
    c1 = BLACK if dark else WHITE
    c2 = BLUE if dark else LBLUE
    tb(slide, x, y, w, size / 72 * 1.6,
       [[("PROTEGE", {"color": c1}), ("TONTOIT.CA", {"color": c2})]], size=size, bold=True, font=HEAD,
       anchor=MSO_ANCHOR.MIDDLE)


def footer(slide, items):
    """items = list of (icon_kind, LABEL, description|None)"""
    rect(slide, 0, SH - 0.65, SW, 0.65, fill=NAVY)
    icon(slide, "globe", 0.72, SH - 0.325, 0.42, color=WHITE, lw=1.2)
    wordmark(slide, 1.05, SH - 0.325 - 0.16, size=13, dark=False, w=3.4)
    n = len(items)
    colw = 2.85 if any(d for _, _, d in items) else 2.55
    x0 = SW - 0.35 - n * colw
    for i, (k, label, desc) in enumerate(items):
        x = x0 + i * colw
        icon(slide, k, x + 0.2, SH - 0.325, 0.36, color=LBLUE, lw=1.2)
        if desc:
            tb(slide, x + 0.45, SH - 0.6, colw - 0.5, 0.55,
               [[(label, {"bold": True, "color": WHITE, "size": 8})], [(desc, {"color": MGREY, "size": 7.5})]],
               anchor=MSO_ANCHOR.MIDDLE)
        else:
            tb(slide, x + 0.45, SH - 0.6, colw - 0.5, 0.55, label, size=8.5, bold=True, color=WHITE,
               anchor=MSO_ANCHOR.MIDDLE)


def headline(slide, l1, l2, x=0.5, y=0.3, size=30, w=8.5, one_line=False):
    if one_line:
        tb(slide, x, y, w, size / 72 * 1.5, [[(l1, {"color": NAVY}), (l2, {"color": BLUE})]], size=size, bold=True, font=HEAD)
        return y + size / 72 * 1.5
    tb(slide, x, y, w, size / 72 * 2.9, [[(l1, {"color": NAVY})], [(l2, {"color": BLUE})]], size=size, bold=True,
       font=HEAD, line_spacing=0.95)
    return y + size / 72 * 2.9


def bullets(slide, x, y, w, h, items, size=9.5, color=BLACK, dot=BLUE, space_after=2, bold_dot=True):
    paras = [[("•  ", {"color": dot, "bold": True, "size": size + 1}), (t, {})] for t in items]
    return tb(slide, x, y, w, h, paras, size=size, color=color, space_after=space_after)


def mark_rows(slide, x, y, w, rows, ok=True, row_h=0.5, size=9.5, mark_color=None, title_color=NAVY):
    """rows = [(title, desc)] with ✓ / ✗ marks."""
    mc = mark_color or (BLUE if ok else RED)
    for i, (t, d) in enumerate(rows):
        yy = y + i * row_h
        icon(slide, "check" if ok else "x", x + 0.18, yy + 0.2, 0.36, color=mc)
        tb(slide, x + 0.42, yy, w - 0.45, row_h,
           [[(t, {"bold": True, "color": title_color, "size": size})], [(d, {"size": size - 1, "color": BLACK})]],
           anchor=MSO_ANCHOR.TOP)


def icon_text_row(slide, kind, x, y, w, title, desc, h=0.6, isize=0.5, title_color=NAVY, size=9.5, hexagon=False, title_size=None):
    if hexagon:
        hex_icon(slide, kind, x + 0.32, y + h / 2, size=0.62)
        tx = x + 0.75
    else:
        icon(slide, kind, x + 0.25, y + h / 2, isize)
        tx = x + 0.58
    tb(slide, tx, y, w - (tx - x), h,
       [[(title, {"bold": True, "color": title_color, "size": title_size or size})], [(desc, {"size": size - 1})]],
       anchor=MSO_ANCHOR.MIDDLE)


def strip4(slide, y, h, items, hexagon=True, size=8.5, x0=0.5, total_w=SW - 1.0, title_color=NAVY):
    """4 (or n) columns of icon + bold caption + small description."""
    n = len(items)
    colw = total_w / n
    for i, (k, cap, desc) in enumerate(items):
        x = x0 + i * colw
        if hexagon:
            hex_icon(slide, k, x + 0.4, y + h / 2, size=0.7)
        else:
            icon(slide, k, x + 0.4, y + h / 2, 0.5)
        paras = [[(cap, {"bold": True, "color": title_color, "size": size})]]
        if desc:
            paras.append([(desc, {"size": size - 0.5, "color": BLACK})])
        tb(slide, x + 0.85, y, colw - 0.95, h, paras, anchor=MSO_ANCHOR.MIDDLE)


def check_banner(slide, x, y, w, h, runs, fill=None, border=BLUE, text_default=NAVY, size=13, icon_color=None):
    rect(slide, x, y, w, h, fill=fill, line=border, lw=1.5, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.18)
    icon(slide, "check", x + 0.4, y + h / 2, 0.5, color=icon_color or (LBLUE if fill == NAVY else BLUE))
    tb(slide, x + 0.8, y, w - 1.0, h, [runs], size=size, bold=True, font=HEAD, color=text_default, anchor=MSO_ANCHOR.MIDDLE)


def vs_badge(slide, cx, cy, d=0.6):
    rect(slide, cx - d / 2, cy - d / 2, d, d, fill=NAVY, line=WHITE, lw=2, shape=MSO_SHAPE.OVAL)
    tb(slide, cx - d / 2, cy - d / 2, d, d, "VS", size=d * 22, bold=True, font=HEAD, color=WHITE,
       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def caption_bar(slide, x, y, w, h, text, size=9):
    rect(slide, x, y, w, h, fill=NAVY)
    tb(slide, x, y, w, h, text, size=size, bold=True, font=HEAD, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


FOOT_SHORT = [("house", "ADVANCED TECHNOLOGY", None), ("shield", "SMART PROTECTION", None), ("leaf", "ENVIRONMENTALLY FRIENDLY", None)]
FOOT_LONG = [("house", "ADVANCED TECHNOLOGY", "High-performance nano treatment."),
             ("shield", "SMART PROTECTION", "Invisible, long-lasting barrier."),
             ("leaf", "ENVIRONMENTALLY FRIENDLY", "Safe, eco-friendly products.")]


# =================================================================== PAGE 1 — COVER
s = new_slide()
# logo lockup
s.shapes.add_picture(os.path.join(A, "logo.png"), I(0.35), I(0.25), height=I(1.15))
wordmark(s, 1.75, 0.45, size=16, w=4)
line(s, 1.8, 1.02, 2.25, 1.02, color=DGREY, lw=0.75)
tb(s, 2.3, 0.9, 1.9, 0.25, "ROOF PROTECTION", size=7.5, color=DGREY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
line(s, 4.25, 1.02, 4.7, 1.02, color=DGREY, lw=0.75)

# stacked headline
tb(s, 0.45, 1.15, 6.6, 1.75, "NANO", size=104, bold=True, font=HEAD, color=BLUE, anchor=MSO_ANCHOR.MIDDLE)
tb(s, 0.5, 2.85, 6.6, 0.55, "ROOF", size=36, bold=True, font=HEAD, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
tb(s, 0.5, 3.35, 6.6, 0.55, "PROTECTION", size=36, bold=True, font=HEAD, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
tb(s, 0.5, 3.95, 6.6, 0.35, [[("TECHNOLOGY IN THE SERVICE OF YOUR ROOF'S ", {}), ("DURABILITY", {"color": BLUE, "bold": True})]],
   size=12, color=BLACK, bold=False, anchor=MSO_ANCHOR.MIDDLE)

# photo (right)
pic(s, os.path.join(A, "cover_roof.jpg"), 7.3, 0.3, 5.73, 4.15, radius=0.18)

# 4 hexagon badges
for i, (k, cap) in enumerate([("drop", "HYDROPHOBIC\nPROTECTION"), ("sun", "UV\nRESISTANCE"),
                              ("shield", "EXTENDS\nSERVICE LIFE"), ("dollar", "SIGNIFICANT\nSAVINGS")]):
    cx = 1.2 + i * 1.62
    hex_icon(s, k, cx, 4.75, size=0.82)
    tb(s, cx - 0.8, 5.15, 1.6, 0.45, cap, size=8, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

tb(s, 0.5, 5.62, 6.5, 0.45,
   [[("The nano treatment creates an ", {}), ("invisible barrier", {"color": BLUE, "bold": True}),
     (" that protects your roof against water, UV rays and ageing.", {})]], size=10.5, color=BLACK)
tb(s, 0.5, 6.1, 6.5, 0.65, [[("Invest today,", {"color": BLACK})], [("protect for years to come.", {"color": BLUE})]],
   size=15, italic=True, font=BODY, line_spacing=1.0)

# warranty badge (bottom-right)
rect(s, 7.35, 4.85, 1.55, 1.55, fill=SILVER, line=WHITE, lw=2, shape=MSO_SHAPE.OVAL)
rect(s, 7.72, 5.12, 0.8, 0.98, fill=WHITE, line=DGREY, lw=1, shape=MSO_SHAPE.PENTAGON, rotation=90)
glyph(s, "✓", 8.12, 5.55, 0.6, color=BLUE, bold=True)
rect(s, 8.75, 4.7, 4.3, 1.9, fill=NAVY, shape=MSO_SHAPE.PARALLELOGRAM)
tb(s, 9.2, 4.72, 1.5, 1.1, "20", size=64, bold=True, font=HEAD, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
tb(s, 10.65, 4.8, 2.2, 0.45, "YEARS", size=22, bold=True, font=HEAD, color=LBLUE, anchor=MSO_ANCHOR.MIDDLE)
tb(s, 10.65, 5.22, 2.3, 0.55, "MANUFACTURER'S\nWARRANTY", size=11, bold=True, font=HEAD, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
line(s, 9.25, 5.9, 12.55, 5.9, color=LBLUE, lw=0.75)
tb(s, 9.25, 5.95, 3.5, 0.5, "+ WORKMANSHIP WARRANTY", size=11, bold=True, font=HEAD, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)

footer(s, FOOT_SHORT)


# =================================================================== PAGE 2 — WEAR FACTORS
s = new_slide()
headline(s, "THE FACTORS THAT ACCELERATE", "THE WEAR OF YOUR ROOF", size=26, w=8.8)
tb(s, 0.5, 1.45, 8.5, 0.45, "Every year, your roof is exposed to elements that shorten its service life and compromise its performance.",
   size=10.5, color=BLACK)
pic(s, os.path.join(A, "cover_roof.jpg"), 9.4, 0.3, 3.45, 1.95)

# 4 simple thin-line icons
for i, (k, cap) in enumerate([("sun", "UV"), ("rain", "RAIN"), ("snow", "FREEZE / THAW"), ("drop", "HUMIDITY")]):
    cx = 1.15 + i * 1.55
    icon(s, k, cx, 2.2, 0.6)
    tb(s, cx - 1.0, 2.52, 2.0, 0.28, cap, size=9, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

# left column: causes + before/after
tb(s, 0.5, 2.9, 2.7, 0.3, "Over time, this causes:", size=10, bold=True, color=NAVY)
bullets(s, 0.5, 3.22, 2.7, 1.5, ["Granule loss", "Shingle porosity", "Water infiltration", "Premature ageing", "Dull, worn appearance"], size=9.5, space_after=3)
pic(s, os.path.join(A, "roof_healthy.jpg"), 3.3, 2.9, 1.55, 1.25, radius=0.08)
caption_bar(s, 3.3, 4.15, 1.55, 0.3, "HEALTHY ROOF", size=8)
pic(s, os.path.join(A, "roof_degraded.jpg"), 4.95, 2.9, 1.55, 1.25, radius=0.08)
caption_bar(s, 4.95, 4.15, 1.55, 0.3, "DEGRADED ROOF", size=8)
vs_badge(s, 4.9, 3.52, d=0.5)
rect(s, 0.5, 4.62, 6.0, 0.5, fill=GREY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.25)
icon(s, "check", 0.85, 4.87, 0.4)
tb(s, 1.15, 4.62, 5.3, 0.5, [[("Waiting often costs ", {}), ("more than preventing.", {"color": BLUE, "bold": True})]],
   size=10.5, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)

# right column: why act now
tb(s, 6.9, 2.5, 6.0, 0.35, "WHY ACT NOW?", size=14, bold=True, font=HEAD, color=NAVY)
line(s, 6.9, 2.88, 12.85, 2.88, color=BLUE, lw=1.25)
rows = [("drop", "Prevents infiltration", "A protected roof keeps water from seeping in and causing costly damage."),
        ("shield", "Protects the granules", "The nano treatment preserves the integrity of the granules and the structure of your shingles."),
        ("clock", "Reduces premature ageing", "Maintains your roof's appearance and performance for longer.")]
for i, (k, t, d) in enumerate(rows):
    icon_text_row(s, k, 6.9, 2.95 + i * 0.55, 6.0, t, d, h=0.52, isize=0.45)
icon(s, "check", 7.1, 4.87, 0.4)
tb(s, 7.4, 4.62, 5.5, 0.5, [[("Preserving your roof costs ", {}), ("far less", {"color": BLUE, "bold": True}), (" than a premature replacement.", {})]],
   size=10.5, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)

# bottom strip
line(s, 0.5, 5.25, 12.85, 5.25, color=MGREY, lw=0.75)
strip4(s, 5.35, 1.35, [("clipboard", "FREE INSPECTION AND ESTIMATE", "Personalized analysis of your roof's condition."),
                       ("fleur", "PRODUCT DESIGNED FOR QUEBEC'S CLIMATE", "Proven performance against our harsh winters."),
                       ("house", "ALREADY APPLIED ON THOUSANDS OF RESIDENTIAL ROOFS", "The trust of your neighbours."),
                       ("medal", "20-YEAR MANUFACTURER'S WARRANTY", "+ Workmanship warranty included.")], size=8.5)
footer(s, FOOT_LONG)


# =================================================================== PAGE 3 — HOW NANO WORKS
s = new_slide()
headline(s, "HOW NANO", "TECHNOLOGY WORKS", size=28, w=8)
tb(s, 0.5, 1.5, 6, 0.3, "Science. Precision. Protection.", size=12, italic=True, color=DGREY)
line(s, 0.5, 1.85, 4.0, 1.85, color=BLUE, lw=1.25)

# cross-section illustration + labels
pic(s, os.path.join(A, "cross_section.png"), 8.4, 0.3, 4.45, 2.55, radius=0.12)
labels = [("Hydrophobic barrier", 1.05), ("Nano penetration", 1.75), ("Shingle", 2.45)]
for t, ly in labels:
    line(s, 9.9, ly, 8.85, ly + 0.0, color=BLUE, lw=1)
    rect(s, 8.8, ly - 0.05, 0.1, 0.1, fill=BLUE, shape=MSO_SHAPE.OVAL)
    rect(s, 9.9, ly - 0.14, 1.55, 0.28, fill=WHITE, line=BLUE, lw=0.75, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.4)
    tb(s, 9.9, ly - 0.14, 1.55, 0.28, t, size=8, bold=True, color=BROWN if t == "Shingle" else NAVY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# left column rows
rows = [("drop", "PENETRATES DEEPLY", "The nanoparticles penetrate the pores of the shingle for long-lasting protection."),
        ("hexdrop", "HYDROPHOBIC", "Repels water and reduces moisture absorption."),
        ("sun", "UV PROTECTION", "Slows the oxidation and ageing caused by UV rays."),
        ("particles", "PRESERVES THE SHINGLE", "Helps maintain flexibility and reduces granule loss.")]
for i, (k, t, d) in enumerate(rows):
    icon_text_row(s, k, 0.5, 2.05 + i * 0.78, 6.3, t, d, h=0.72, hexagon=True, size=10, title_size=11)

# right column
rect(s, 7.0, 3.0, 5.85, 1.05, fill=GREY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.12)
icon(s, "eye", 7.4, 3.35, 0.5)
tb(s, 7.8, 3.08, 5.0, 0.3, "INVISIBLE APPLICATION", size=11, bold=True, font=HEAD, color=NAVY)
bullets(s, 7.8, 3.38, 5.0, 0.7, ["Does not alter the shingle's appearance", "Natural finish preserved", "Breathable, invisible protection"], size=9, space_after=1)
icon_text_row(s, "molecule", 7.0, 4.12, 5.85, "MOLECULAR PENETRATION",
              "The treatment anchors itself in the porosity of the shingle rather than creating a simple surface layer.", h=0.6, size=10, title_size=11)
icon(s, "shield", 7.25, 5.0, 0.5)
tb(s, 7.58, 4.78, 5.2, 0.3, "DESIGNED FOR QUEBEC CONDITIONS", size=11, bold=True, font=HEAD, color=NAVY)
tb(s, 7.58, 5.08, 5.2, 0.35,
   [[("•  ", {"color": BLUE, "bold": True}), "Intense UV rays     ", ("•  ", {"color": BLUE, "bold": True}), "Frequent freeze / thaw cycles     ",
     ("•  ", {"color": BLUE, "bold": True}), "High humidity     ", ("•  ", {"color": BLUE, "bold": True}), "Heavy rain"]], size=9)

check_banner(s, 0.5, 5.5, 12.35, 0.55,
             [("RESULT: A ROOF PROTECTED IN DEPTH, ", {"color": NAVY}), ("PRESERVED FOR LONGER.", {"color": BLUE})], size=13)

# navy strip
rect(s, 0, 6.15, SW, 0.7, fill=NAVY)
icon(s, "check", 0.85, 6.5, 0.45, color=LBLUE)
tb(s, 1.2, 6.15, 5.5, 0.7, [[("TECHNOLOGY APPLIED UNDER A CONTROLLED PROTOCOL", {"bold": True, "color": WHITE, "size": 10})],
                            [("for uniform, long-lasting performance.", {"color": MGREY, "size": 9})]], anchor=MSO_ANCHOR.MIDDLE)
icon(s, "flask", 7.2, 6.5, 0.45, color=LBLUE)
tb(s, 7.55, 6.15, 5.3, 0.7, [[("DEVELOPED AND TESTED", {"bold": True, "color": WHITE, "size": 10})],
                             [("to rigorous performance standards.", {"color": MGREY, "size": 9})]], anchor=MSO_ANCHOR.MIDDLE)
footer(s, FOOT_SHORT)


# =================================================================== PAGE 4 — REAL PROTECTION
s = new_slide()
headline(s, "REAL PROTECTION,", "NOT JUST COSMETIC.", size=28, w=9)
tb(s, 0.5, 1.45, 8.8, 0.5,
   [[("Nano technology acts inside the material for protection that is ", {}), ("durable, invisible and effective", {"color": BLUE, "bold": True}),
     (" where it truly counts.", {})]], size=10.5, color=BLACK)
pic(s, os.path.join(A, "cover_roof.jpg"), 9.6, 0.3, 3.25, 1.55)

# comparison table
L, R, CW = 0.5, 6.85, 6.0
caption_bar(s, L, 2.05, CW, 0.4, "COSMETIC / SEALANT", size=11)
rect(s, R, 2.05, CW, 0.4, fill=BLUE)
tb(s, R, 2.05, CW, 0.4, "NANO TECHNOLOGY", size=11, bold=True, font=HEAD, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
rect(s, L, 2.45, CW, 2.5, fill=GREY, line=None)
rect(s, R, 2.45, CW, 2.5, fill=None, line=BLUE, lw=1)
icon(s, "surface", L + 0.3, 2.72, 0.45, color=DGREY)
tb(s, L + 0.6, 2.52, CW - 0.7, 0.4, "Acts on the surface only.", size=10.5, bold=True, italic=True, color=DGREY, anchor=MSO_ANCHOR.MIDDLE)
icon(s, "shieldcheck", R + 0.3, 2.72, 0.45)
tb(s, R + 0.6, 2.52, CW - 0.7, 0.4, "Penetrates deeply.", size=10.5, bold=True, italic=True, color=BLUE, anchor=MSO_ANCHOR.MIDDLE)
mark_rows(s, L + 0.1, 3.0, CW - 0.2, [("Temporary effect", "Wears off quickly with the weather."),
                                      ("May flake or wear away", "Degrades and detaches over time."),
                                      ("Risk of blistering", "Can trap moisture and create damage."),
                                      ("Improves appearance in the short term only", "A cosmetic effect that disappears quickly.")],
          ok=False, row_h=0.48, size=9.5, title_color=BLACK)
mark_rows(s, R + 0.1, 3.0, CW - 0.2, [("Long-lasting protection", "Withstands weather, UV rays and freeze/thaw cycles."),
                                      ("Penetrates the porosity of the shingle", "Anchors itself inside for protection that lasts."),
                                      ("Invisible and breathable", "Does not alter the shingle's appearance. The surface can breathe naturally."),
                                      ("Visible, lasting results", "Consistent performance year after year with no additional maintenance.")],
          ok=True, row_h=0.48, size=9.5)

# bottom icon row
strip4(s, 5.1, 0.9, [("molecule", "MOLECULAR ACTION", "The nanoparticles bond to the shingle fibres for in-depth protection."),
                     ("drop", "HYDROPHOBIC BARRIER", "Water beads up and runs off, reducing absorption and infiltration."),
                     ("sun", "RESISTS AGGRESSIONS", "Protects against UV rays, frost, rain, wind and pollution."),
                     ("clock", "LASTING PERFORMANCE", "Designed to maintain its effectiveness and preserve your investment.")], size=8.5)
check_banner(s, 0.5, 6.1, 12.35, 0.6,
             [("Nano technology acts inside the material, ", {"color": NAVY}), ("for invisible, long-lasting protection.", {"color": BLUE})], size=12)
footer(s, FOOT_SHORT)


# =================================================================== PAGE 5 — 4-STEP PROCESS
s = new_slide()
headline(s, "OUR PROCESS IN ", "4 STEPS", size=28, w=9, one_line=True)
tb(s, 0.5, 0.95, 8, 0.3, "Simple, rigorous and effective.", size=12, italic=True, color=DGREY)
steps = [("1", "INSPECTION", "step1_inspection.jpg", "Complete analysis of your roof's condition.",
          ["Detailed visual assessment", "Detection of at-risk areas", "Personalized recommendations"]),
         ("2", "DRY CLEANING", "step2_cleaning.jpg", "Removal of moss, dirt and debris — without water.",
          ["Debris removed using compressed air", "Gentle brushing to dislodge dirt", "No water used", "Surface completely dry before application"]),
         ("3", "NANO APPLICATION", "step3_application.jpg", "Application of the high-performance nano treatment.",
          ["Deep penetration", "Invisible, breathable protection", "Advanced hydrophobic technology", "Dry surface required for optimal effectiveness"]),
         ("4", "FINAL VERIFICATION", "step4_house.jpg", "Quality control and site clean-up.",
          ["Complete final inspection", "Quality assurance", "No debris left on site"])]
cw, ch = 6.05, 1.95
for i, (num, title, img, lead, bl) in enumerate(steps):
    x = 0.5 + (i % 2) * (cw + 0.25)
    y = 1.4 + (i // 2) * (ch + 0.15)
    rect(s, x, y, 0.62, ch, fill=NAVY)
    tb(s, x, y, 0.62, ch, num, size=40, bold=True, font=HEAD, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    pic(s, os.path.join(A, img), x + 0.7, y, 2.05, ch, radius=0.1)
    tb(s, x + 2.9, y + 0.02, cw - 2.95, 0.35, title, size=13, bold=True, font=HEAD, color=BLUE)
    tb(s, x + 2.9, y + 0.36, cw - 2.95, 0.4, lead, size=9.5, color=BLACK, bold=True)
    bullets(s, x + 2.9, y + 0.78, cw - 2.95, ch - 0.8, bl, size=9, space_after=1)

rect(s, 0.5, 5.6, 12.35, 0.5, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2)
icon(s, "check", 0.9, 5.85, 0.45, color=LBLUE)
tb(s, 1.3, 5.6, 11.4, 0.5, [[("PROFESSIONAL WORK, ", {"color": WHITE}), ("LASTING RESULTS.", {"color": LBLUE})]],
   size=14, bold=True, font=HEAD, anchor=MSO_ANCHOR.MIDDLE)
strip4(s, 6.13, 0.7, [("shield", "PROVEN, SAFE METHOD", "Meets industry standards."),
                      ("clock", "FAST AND EFFICIENT", "Completed in a single day in most cases."),
                      ("drop", "LASTING RESULTS", "In-depth protection for peace of mind."),
                      ("leaf", "RESPONSIBLE SOLUTION", "Extends your roof's life and reduces environmental impact.")], hexagon=False, size=8)
footer(s, FOOT_SHORT)


# =================================================================== PAGE 6 — REPLACE OR EXTEND
s = new_slide()
headline(s, "REPLACE... ", "OR EXTEND?", size=28, w=9, one_line=True)
tb(s, 0.5, 0.95, 9, 0.3, "Same roof. Less spending. More protection.", size=12, italic=True, color=DGREY)
CW = 6.0
L, R = 0.5, 6.85
# left: complete replacement
rect(s, L, 1.35, CW, 0.36, fill=RED)
tb(s, L, 1.35, CW, 0.36, "COMPLETE REPLACEMENT", size=11, bold=True, font=HEAD, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
pic(s, os.path.join(A, "roof_replacement.jpg"), L, 1.8, 2.2, 1.75, radius=0.1)
mark_rows(s, L + 2.3, 1.78, CW - 2.3, [("$15,000 to $50,000+", "High, unpredictable cost"), ("Demolition and waste", "Debris management and environmental impact"),
                                       ("Several days of work", "Inconvenience and disruption"), ("Major investment", "Significant cash outlay"),
                                       ("No preventive protection", "The problem can come back")], ok=False, row_h=0.36, size=9, title_color=BLACK)
# right: nano treatment
rect(s, R, 1.35, CW, 0.36, fill=BLUE)
tb(s, R, 1.35, CW, 0.36, "NANO TREATMENT", size=11, bold=True, font=HEAD, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
pic(s, os.path.join(A, "step3_application.jpg"), R, 1.8, 2.2, 1.75, radius=0.1)
mark_rows(s, R + 2.3, 1.78, CW - 2.3, [("A fraction of the cost", "An accessible, cost-effective solution"), ("No tear-off", "No damage to your roof"),
                                       ("Fast application (1 day)", "Minimally invasive"), ("Immediate protection", "Results from the moment of application"),
                                       ("20-year warranty", "Long-term peace of mind")], ok=True, row_h=0.36, size=9)
vs_badge(s, 6.67, 2.6, d=0.55)

# data table
table_rows = [("AVERAGE COST", "$15,000 to $50,000+", "$4,000 to $7,000"),
              ("DURATION OF WORK", "3 to 10 days", "1 day"),
              ("WASTE", "Significant — Materials sent to landfill", "None — Clean, responsible solution"),
              ("IMPACT ON YOUR HOME", "High — Noise, dust, disruption, limited access", "Minimal — No tear-off, no dust"),
              ("PROTECTION", "None (until the end) — Nothing protects between two renovations", "Immediate and lasting — Protects from the moment of application"),
              ("ADDED VALUE", "Low — Short-term investment", "High — Preserves your roof and your property")]
ty, rh = 3.68, 0.25
c0, c1, c2 = 0.5, 3.1, 8.0
rect(s, c0, ty, 12.35, rh, fill=NAVY)
tb(s, c0 + 0.1, ty, 2.5, rh, "", size=8)
tb(s, c1, ty, 4.8, rh, "Complete Replacement", size=8.5, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
tb(s, c2, ty, 4.8, rh, "Nano Treatment", size=8.5, bold=True, color=LBLUE, anchor=MSO_ANCHOR.MIDDLE)
for i, (a, b, c) in enumerate(table_rows):
    yy = ty + rh * (i + 1)
    if i % 2 == 0:
        rect(s, c0, yy, 12.35, rh, fill=GREY)
    tb(s, c0 + 0.1, yy, 2.5, rh, a, size=8, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
    tb(s, c1, yy, 4.8, rh, b, size=8, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
    tb(s, c2, yy, 4.8, rh, c, size=8, color=BLUE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
line(s, c1 - 0.08, ty, c1 - 0.08, ty + rh * 7, color=MGREY, lw=0.75)
line(s, c2 - 0.08, ty, c2 - 0.08, ty + rh * 7, color=MGREY, lw=0.75)

# call-out boxes
by = 5.5
rect(s, 0.5, by, 6.0, 0.85, fill=None, line=BLUE, lw=1, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1)
icon(s, "target", 0.85, by + 0.42, 0.45)
tb(s, 1.2, by + 0.04, 5.2, 0.8, [[("PRESERVE BEFORE YOU REPLACE", {"bold": True, "font": HEAD, "color": NAVY, "size": 9.5})],
                                 [("Timely preventive maintenance often makes it possible to avoid a premature replacement and preserve the value of your property for longer.", {"size": 8.5})]],
   anchor=MSO_ANCHOR.MIDDLE)
rect(s, 6.85, by, 6.0, 0.85, fill=GREY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1)
icon(s, "house", 7.2, by + 0.42, 0.45)
tb(s, 7.55, by + 0.03, 5.25, 0.82, [[("THE NANO TREATMENT IS IDEAL WHEN:", {"bold": True, "font": HEAD, "color": NAVY, "size": 9.5})],
                                    [("•  ", {"color": BLUE, "bold": True}), "The roof structure is still sound   ", ("•  ", {"color": BLUE, "bold": True}), "The shingle is starting to dry out or lose granules"],
                                    [("•  ", {"color": BLUE, "bold": True}), "Replacement is not yet necessary   ", ("•  ", {"color": BLUE, "bold": True}), "You want to extend your roof's life intelligently"]],
   size=8.5, anchor=MSO_ANCHOR.MIDDLE)

strip4(s, 6.4, 0.45, [("leaf", "RESPONSIBLE SOLUTION", "Less waste. Less impact. A better choice for the environment."),
                      ("clock", "NO INTERRUPTION", "Stay home. Immediate return to normal."),
                      ("shield", "PEACE OF MIND", "A reliable, durable solution with a 20-year warranty."),
                      ("dollar", "SMART INVESTMENT", "More protection today, less spending tomorrow.")], hexagon=False, size=7.5)
footer(s, FOOT_SHORT)


# =================================================================== PAGE 7 — MYTHS VS REALITY
s = new_slide()
headline(s, "MYTHS ", "VS REALITY", size=28, w=9, one_line=True)
tb(s, 0.5, 0.95, 8, 0.3, "Let's set the record straight.", size=12, italic=True, color=DGREY)
pic(s, os.path.join(A, "step3_application.jpg"), 9.65, 0.3, 3.2, 5.0, radius=0.14)
MX, MW, RX, RW = 0.5, 3.1, 3.7, 5.75
caption_bar(s, MX, 1.35, MW, 0.36, "MYTH", size=11)
rect(s, RX, 1.35, RW, 0.36, fill=BLUE)
tb(s, RX, 1.35, RW, 0.36, "REALITY", size=11, bold=True, font=HEAD, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
myths = [("\"It's just a sealant.\"", "layers",
          "Nano technology penetrates deeply and becomes an integral part of the shingle. It does not form a film on the surface: it reinforces, protects and extends the life of the roof."),
         ("\"It replaces a new roof.\"", "clock",
          "No. It extends the life of a roof that is still eligible. The nano treatment is a smart preventive solution that delays a costly replacement."),
         ("\"It hides problems.\"", "clipboard",
          "A complete inspection is carried out before every application. We identify existing problems and you receive a detailed, transparent photo report."),
         ("\"It's only aesthetic.\"", "sun",
          "Hydrophobic, anti-UV protection and prevention of degradation. The treatment improves the shingle's performance and prevents damage caused by water, sun, frost and pollution."),
         ("\"It doesn't last.\"", "badge20",
          "20-year warranty on the treatment (manufacturer) + 2-year workmanship warranty. A durable, proven solution backed by a solid warranty for your peace of mind."),
         ("\"If it works, why isn't everyone already doing it?\"", "bulb",
          "Nano technology is still little known in the residential sector. It has already been used for several years in demanding industries to protect and extend the life of materials.")]
rh = 0.62
for i, (m, k, r) in enumerate(myths):
    yy = 1.71 + i * rh
    if i % 2 == 0:
        rect(s, MX, yy, RX + RW - MX, rh, fill=GREY)
    icon(s, "x", MX + 0.22, yy + rh / 2, 0.36, color=RED)
    tb(s, MX + 0.45, yy, MW - 0.5, rh, m, size=9.5, bold=True, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
    icon(s, "check", RX + 0.2, yy + rh / 2, 0.36, color=BLUE)
    icon(s, k, RX + 0.55, yy + rh / 2, 0.4, color=BLUE)
    tb(s, RX + 0.85, yy, RW - 0.9, rh, r, size=8, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)

tb(s, 0.5, 5.5, 5, 0.3, "Transparency. Honesty. Expertise.", size=12, bold=True, font=HEAD, color=NAVY)
strip4(s, 5.8, 0.5, [("camera", "Detailed photo report provided to the client", None),
                     ("medal", "Superior-quality products, tested and approved", None),
                     ("people", "Technicians trained and certified in nano application", None),
                     ("handshake", "Support before, during and after the service", None)], hexagon=False, size=8)
rect(s, 0.5, 6.35, 12.35, 0.45, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2)
icon(s, "check", 0.85, 6.575, 0.4, color=LBLUE)
tb(s, 1.15, 6.35, 6.9, 0.45, "An approach based on the real assessment of your roof — not on selling an unnecessary replacement.",
   size=9, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
for i, (k, t) in enumerate([("drop", "Invisible protection"), ("wave", "Lets the shingle breathe"), ("check", "Proven effectiveness")]):
    x = 8.2 + i * 1.6
    icon(s, k, x + 0.15, 6.575, 0.3, color=LBLUE, lw=1.2)
    tb(s, x + 0.35, 6.35, 1.3, 0.45, t, size=7.5, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
footer(s, FOOT_SHORT)


# =================================================================== PAGE 8 — TECHNOLOGY PEOPLE TALK ABOUT
s = new_slide()
headline(s, "A TECHNOLOGY THAT", "GETS PEOPLE TALKING", size=28, w=9)
tb(s, 0.5, 1.5, 8, 0.3, "Recognized innovation.", size=12, italic=True, color=DGREY)
pic(s, os.path.join(A, "droplet.png"), 10.5, 0.2, 2.5, 1.9, radius=0)

# Dragons' Den box
rect(s, 0.5, 1.95, 12.35, 0.85, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.12)
tb(s, 0.7, 1.95, 3.2, 0.85, [[("SEEN ON", {"color": LBLUE, "size": 9, "bold": True})], [("DRAGONS' DEN", {"color": WHITE, "size": 18, "bold": True, "font": HEAD})]],
   anchor=MSO_ANCHOR.MIDDLE)
line(s, 4.0, 2.1, 4.0, 2.65, color=LBLUE, lw=1)
tb(s, 4.2, 1.95, 8.5, 0.85, "The Nano technology was presented on Dragons' Den and caught the attention of investors thanks to its innovative approach.",
   size=11, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)

strip4(s, 2.9, 0.75, [("leaf", "Leading-edge Canadian technology", "Developed and tested in Canada to meet the most demanding climate conditions."),
                      ("grid", "Used on many surfaces and industries", "Adopted across various sectors thanks to its versatility and proven effectiveness."),
                      ("tools", "Trained and certified applicators", "Professional application guaranteeing optimal, lasting results.")], size=9)
line(s, 0.5, 3.75, 12.85, 3.75, color=MGREY, lw=0.75)

# left column
tb(s, 0.5, 3.85, 6.0, 0.35, "WHY IS THIS TECHNOLOGY SO EFFECTIVE?", size=12, bold=True, font=HEAD, color=NAVY)
tb(s, 0.5, 4.2, 6.0, 0.5, "The Nano treatment penetrates deeply into materials to give them advanced protection against the main causes of degradation.",
   size=9.5, color=BLACK)
for i, t in enumerate(["Prevents water absorption and moisture infiltration", "Protects against UV rays, frost and thaw cycles",
                       "Reduces the growth of mould, algae and fungi", "Helps preserve the appearance and integrity of materials for longer"]):
    icon(s, "check", 0.65, 4.85 + i * 0.3, 0.3)
    tb(s, 0.9, 4.7 + i * 0.3, 5.6, 0.3, t, size=9, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
# right column
tb(s, 6.85, 3.85, 6.0, 0.35, "CONCRETE BENEFITS FOR YOUR ROOF", size=12, bold=True, font=HEAD, color=NAVY)
for i, (k, t, d) in enumerate([("shield", "Lasting protection", "Proven performance that helps extend the life of your roof."),
                               ("broom", "Less maintenance", "A surface more resistant to the build-up of dirt and stains."),
                               ("dollar", "Long-term savings", "Delays complete replacement and preserves the value of your property."),
                               ("house", "Peace of mind", "A reliable technology, backed by experts and a solid warranty.")]):
    icon_text_row(s, k, 6.85, 4.2 + i * 0.44, 6.0, t, d, h=0.42, isize=0.4)

# bottom navy bar with QR placeholder
rect(s, 0.5, 5.95, 12.35, 0.62, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1)
rect(s, 0.62, 6.01, 0.5, 0.5, fill=WHITE)
rect(s, 0.66, 6.05, 0.42, 0.42, fill=None, line=NAVY, lw=1, shape=MSO_SHAPE.RECTANGLE)
tb(s, 0.66, 6.05, 0.42, 0.42, [[("N", {"size": 9, "bold": True, "font": HEAD, "color": NAVY})], [("QR", {"size": 6, "color": DGREY})]],
   align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
tb(s, 1.25, 5.95, 6.9, 0.62, [[("WATCH THE DRAGONS' DEN SEGMENT", {"bold": True, "color": WHITE, "size": 10, "font": HEAD})],
                            [("Scan the QR code to watch the full segment and discover the Nano technology in action.", {"color": MGREY, "size": 8.5})]],
   anchor=MSO_ANCHOR.MIDDLE)
icon(s, "check", 8.45, 6.26, 0.4, color=LBLUE)
tb(s, 8.75, 5.95, 4.0, 0.62, [[("AN INNOVATIVE TECHNOLOGY.", {"color": WHITE})], [("PROVEN RESULTS.", {"color": LBLUE})]],
   size=10.5, bold=True, font=HEAD, anchor=MSO_ANCHOR.MIDDLE)
tb(s, 0.5, 6.58, 12.35, 0.26, "Trust a solution recognized and chosen for its performance.", size=10, italic=True, color=NAVY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
footer(s, FOOT_SHORT)


# =================================================================== PAGE 9 — WHY ACT NOW
s = new_slide()
headline(s, "WHY ACT", "NOW", size=30, w=8)
tb(s, 0.5, 1.5, 8.5, 0.5, [[("A small intervention today can ", {}), ("save you from major repairs", {"color": BLUE, "bold": True}), (" tomorrow.", {})]],
   size=11, color=BLACK)
pic(s, os.path.join(A, "hourglass.jpg"), 9.3, 0.3, 3.55, 2.15, radius=0.14)

# head-to-head table
L, R, CW = 0.5, 6.85, 6.0
rect(s, L, 2.15, CW, 0.36, fill=BLUE)
tb(s, L, 2.15, CW, 0.36, "PRESERVE NOW", size=11, bold=True, font=HEAD, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
rect(s, R, 2.15, CW, 0.36, fill=NAVY)
tb(s, R, 2.15, CW, 0.36, "WAIT FOR THE PROBLEM", size=11, bold=True, font=HEAD, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
mark_rows(s, L + 0.1, 2.58, CW - 0.2, [("Minimal investment", "Controlled, plannable cost."),
                                       ("Integrity preserved", "Your roof stays high-performing for longer."),
                                       ("Resale value protected", "A roof in good condition reassures buyers and increases the value of your property."),
                                       ("Controlled planning", "You choose the moment, not the emergency.")], ok=True, row_h=0.46, size=9.5)
wait_rows = [("High costs", "The damage gets worse — and so do the repairs."),
             ("Weakened structures", "Infiltration, mould and internal deterioration."),
             ("Reduced value", "A neglected roof reduces the appeal and value of your property."),
             ("Surprises and stress", "Emergencies, delays and disruptions to your daily life.")]
for i, (t, d) in enumerate(wait_rows):
    yy = 2.58 + i * 0.46
    icon(s, "warning", R + 0.28, yy + 0.2, 0.36, color=RED)
    tb(s, R + 0.52, yy, CW - 0.55, 0.46, [[(t, {"bold": True, "color": NAVY, "size": 9.5})], [(d, {"size": 8.5})]])

# cost comparison boxes
by = 4.5
rect(s, 0.5, by, 6.0, 0.8, fill=None, line=BLUE, lw=1.25, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1)
icon(s, "shield", 0.9, by + 0.4, 0.5)
tb(s, 1.3, by, 5.1, 0.8, [[("NANO TREATMENT — ", {"bold": True, "font": HEAD, "color": NAVY, "size": 10}), ("A fraction of the price", {"bold": True, "color": BLUE, "size": 10})],
                          [("An effective preventive solution at a fraction of the cost of a replacement.", {"size": 9})]], anchor=MSO_ANCHOR.MIDDLE)
rect(s, 6.85, by, 6.0, 0.8, fill=GREY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1)
tb(s, 7.05, by, 3.4, 0.8, [[("COMPLETE REPLACEMENT", {"bold": True, "font": HEAD, "color": NAVY, "size": 10})],
                           [("Replacing a roof often represents several tens of thousands of dollars.", {"size": 9})]], anchor=MSO_ANCHOR.MIDDLE)
tb(s, 10.45, by, 2.3, 0.8, "$15,000 to\n$50,000+", size=15, bold=True, font=HEAD, color=BLUE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

# preserve = protect row
icon(s, "check", 0.7, 5.6, 0.4)
tb(s, 1.0, 5.42, 5.5, 0.36, "PRESERVING MEANS PROTECTING WHAT MATTERS", size=11, bold=True, font=HEAD, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
for i, (k, t) in enumerate([("house", "Your property"), ("people", "Your peace of mind"), ("dollar", "Your budget"), ("calendar", "Your future")]):
    x = 6.6 + i * 1.6
    icon(s, k, x + 0.2, 5.6, 0.38)
    tb(s, x + 0.45, 5.42, 1.2, 0.36, t, size=8.5, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)

# navy banner
rect(s, 0.5, 5.9, 12.35, 0.85, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1)
icon(s, "check", 0.9, 6.325, 0.45, color=LBLUE)
tb(s, 1.3, 5.9, 5.2, 0.85, [[("A SMART DECISION —", {"color": WHITE})], [("TO PROTECT YOUR INVESTMENT.", {"color": LBLUE})]],
   size=11, bold=True, font=HEAD, anchor=MSO_ANCHOR.MIDDLE)
line(s, 6.7, 6.05, 6.7, 6.6, color=LBLUE, lw=0.75)
icon(s, "house", 7.1, 6.325, 0.45, color=LBLUE)
tb(s, 7.5, 5.9, 5.2, 0.85, [[("ALREADY APPLIED ON THOUSANDS OF RESIDENTIAL ROOFS", {"color": WHITE, "bold": True, "font": HEAD, "size": 10})],
                            [("The trust of your neighbours.", {"color": MGREY, "size": 9})]], anchor=MSO_ANCHOR.MIDDLE)
footer(s, FOOT_SHORT)

prs.save(OUT)
print("saved", OUT)
