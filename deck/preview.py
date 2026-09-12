#!/usr/bin/env python3
"""Approximate PNG preview of the PPTX (for layout QA only; not pixel-accurate)."""
import sys, os
from pptx import Presentation
from pptx.util import Emu
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PIL import Image, ImageDraw, ImageFont
from io import BytesIO

SRC = sys.argv[1]
OUTDIR = sys.argv[2]
os.makedirs(OUTDIR, exist_ok=True)
SCALE = 120  # px per inch
F_REG = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
F_BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
if not os.path.exists(F_BOLD):
    F_BOLD = F_REG

prs = Presentation(SRC)
W = int(Emu(prs.slide_width).inches * SCALE)
H = int(Emu(prs.slide_height).inches * SCALE)


def px(e):
    return int(Emu(e).inches * SCALE)


def font(size_pt, bold):
    return ImageFont.truetype(F_BOLD if bold else F_REG, max(6, int(size_pt / 72 * SCALE * 0.92)))


def color_of(f):
    try:
        c = f.color.rgb
        return (c[0], c[1], c[2])
    except Exception:
        return (0, 0, 0)


def wrap(draw, text, fnt, maxw):
    words = text.split(" ")
    lines, cur = [], ""
    for w in words:
        t = (cur + " " + w).strip()
        if draw.textlength(t, font=fnt) <= maxw or not cur:
            cur = t
        else:
            lines.append(cur)
            cur = w
    lines.append(cur)
    return lines


for idx, slide in enumerate(prs.slides, 1):
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    for sh in slide.shapes:
        x, y, w, h = px(sh.left), px(sh.top), px(sh.width), px(sh.height)
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                im = Image.open(BytesIO(sh.image.blob)).convert("RGB")
                iw, ih = im.size
                l, r, t, b = sh.crop_left, sh.crop_right, sh.crop_top, sh.crop_bottom
                im = im.crop((int(iw * l), int(ih * t), int(iw * (1 - r)), int(ih * (1 - b))))
                im = im.resize((max(1, w), max(1, h)))
                img.paste(im, (x, y))
            except Exception as e:
                d.rectangle([x, y, x + w, y + h], outline="red")
            continue
        if sh.shape_type == MSO_SHAPE_TYPE.LINE or sh.__class__.__name__ == "Connector":
            try:
                c = color_of(sh.line)
            except Exception:
                c = (0, 0, 0)
            d.line([x, y, x + w, y + h], fill=c, width=2)
            continue
        fill = None
        outline = None
        try:
            if sh.fill.type == 1:
                c = sh.fill.fore_color.rgb
                fill = (c[0], c[1], c[2])
        except Exception:
            pass
        try:
            if sh.line.fill.type == 1:
                c = sh.line.color.rgb
                outline = (c[0], c[1], c[2])
        except Exception:
            pass
        if fill or outline:
            name = sh.auto_shape_type if hasattr(sh, "auto_shape_type") else None
            try:
                nm = str(sh.auto_shape_type)
            except Exception:
                nm = ""
            if "OVAL" in nm:
                d.ellipse([x, y, x + w, y + h], fill=fill, outline=outline, width=2)
            elif "HEXAGON" in nm:
                pts = [(x + w * .25, y), (x + w * .75, y), (x + w, y + h / 2), (x + w * .75, y + h), (x + w * .25, y + h), (x, y + h / 2)]
                d.polygon(pts, fill=fill, outline=outline)
            else:
                d.rectangle([x, y, x + w, y + h], fill=fill, outline=outline, width=2)
        if sh.has_text_frame:
            tf = sh.text_frame
            ml = px(tf.margin_left) if tf.margin_left is not None else 0
            mt = px(tf.margin_top) if tf.margin_top is not None else 0
            inner_w = max(10, w - 2 * ml)
            blocks = []
            for p in tf.paragraphs:
                runs = [r for r in p.runs if r.text]
                if not runs:
                    blocks.append(([], 0, p.alignment))
                    continue
                size = max((r.font.size.pt if r.font.size else 10) for r in runs)
                # crude: concatenate runs, use first run style for color, bold if any run bold
                text = "".join(r.text for r in runs)
                bold = any(r.font.bold for r in runs)
                col = color_of(runs[0].font)
                fnt = font(size, bold)
                for seg in text.split("\n"):
                    for ln in wrap(d, seg, fnt, inner_w):
                        blocks.append(([(ln, fnt, col)], int(size / 72 * SCALE * 1.15), p.alignment))
            total = sum(b[1] for b in blocks)
            anchor = tf.vertical_anchor
            if str(anchor).startswith("MIDDLE"):
                cy = y + (h - total) / 2
            elif str(anchor).startswith("BOTTOM"):
                cy = y + h - total - mt
            else:
                cy = y + mt
            for segs, lh, align in blocks:
                for ln, fnt, col in segs:
                    tw = d.textlength(ln, font=fnt)
                    if str(align).startswith("CENTER"):
                        tx = x + (w - tw) / 2
                    elif str(align).startswith("RIGHT"):
                        tx = x + w - ml - tw
                    else:
                        tx = x + ml
                    d.text((tx, cy), ln, font=fnt, fill=col)
                cy += lh
            if total > h + 4:  # overflow marker
                d.rectangle([x, y, x + w, y + h], outline=(255, 0, 255), width=2)
    img.save(os.path.join(OUTDIR, f"slide{idx:02d}.png"))
print("done")
