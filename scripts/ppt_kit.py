"""ppt_kit — python-pptx helpers for the ppt-design skill.

Covers layout effects that plain python-pptx / pptxgenjs make awkward:
gradient fills WITH transparency (蒙版), path/radial gradients (聚光灯、光斑), rounded-corner
radius control, soft shadows, morph (平滑) transitions, cover-cropped pictures, and rendering
the deck to PNG for a visual self-check.

Import it from a build script:

    import sys; sys.path.insert(0, "<skill_dir>/scripts")
    from ppt_kit import *

    prs = new_deck()                       # 16:9, 13.333 x 7.5 in
    s = blank_slide(prs)
    add_rect(s, 0, 0, 13.333, 7.5, fill="F4F6FA")
    m = add_rect(s, 0, 0, 7, 7.5)          # a mask
    set_gradient(m, [(0, "0B2A4A", 0), (1, "0B2A4A", 1)], angle=0)   # left solid -> right transparent
    add_text(s, "标题", 0.8, 0.6, 6, 1, size=36, bold=True, color="FFFFFF")
    prs.save("out.pptx"); render("out.pptx", "preview")

Units: inches for positions/sizes, points for font sizes. Colors: 6-digit hex without '#'.
Alpha / transparency: 0 = opaque, 1 = fully transparent (matches PowerPoint's 透明度 slider).
"""
from __future__ import annotations

import copy
import os
import shutil
import subprocess
import tempfile
from typing import Iterable, Sequence

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

__all__ = [
    "new_deck", "blank_slide", "add_rect", "add_shape", "add_text", "add_line", "add_picture_cover",
    "add_pic_fit", "add_arrow", "add_callout", "add_svg_shapes", "verify_manifest",
    "add_fig_crop", "figure_text", "dim_region", "highlight_frame", "add_badge",
    "set_fill", "set_gradient", "gradient_mask", "spotlight", "move_spotlight", "set_line", "soft_shadow",
    "set_morph", "set_fade", "name_shape", "render", "PALETTES", "SHAPES", "W", "H", "DEFAULT_FONT",
]

W, H = 13.333, 7.5  # 16:9 widescreen, inches

# Default CJK font. PingFang SC renders on macOS (PowerPoint for Mac + LibreOffice preview);
# on Windows, PowerPoint substitutes it with 微软雅黑. Override with env PPT_FONT or font=... per call.
import sys as _sys
DEFAULT_FONT = os.environ.get("PPT_FONT") or ("PingFang SC" if _sys.platform == "darwin" else "Microsoft YaHei")

# Shape keywords -> MSO_SHAPE. Names follow the vocabulary used in the notes.
SHAPES = {
    "rect": MSO_SHAPE.RECTANGLE,
    "round": MSO_SHAPE.ROUNDED_RECTANGLE,          # 圆角矩形
    "round_top": MSO_SHAPE.ROUND_2_SAME_RECTANGLE,  # 圆顶角矩形
    "snip": MSO_SHAPE.SNIP_2_DIAG_RECTANGLE,        # 缺角矩形
    "ellipse": MSO_SHAPE.OVAL,
    "triangle": MSO_SHAPE.ISOSCELES_TRIANGLE,
    "rtriangle": MSO_SHAPE.RIGHT_TRIANGLE,
    "trapezoid": MSO_SHAPE.TRAPEZOID,               # 梯形
    "parallelogram": MSO_SHAPE.PARALLELOGRAM,
    "diamond": MSO_SHAPE.DIAMOND,                   # 菱形
    "chevron": MSO_SHAPE.CHEVRON,                   # V 形箭头
    "pentagon": MSO_SHAPE.PENTAGON,                 # 五边形箭头
    "arrow_r": MSO_SHAPE.RIGHT_ARROW,
    "arrow_lr": MSO_SHAPE.LEFT_RIGHT_ARROW,
    "arc_block": MSO_SHAPE.BLOCK_ARC,               # 空心弧
    "donut": MSO_SHAPE.DONUT,                       # 圆环
    "brace_l": MSO_SHAPE.LEFT_BRACE,                # 大括号
    "brace_r": MSO_SHAPE.RIGHT_BRACE,
    "hexagon": MSO_SHAPE.HEXAGON,
    "circular_arrow": MSO_SHAPE.CIRCULAR_ARROW,     # 环形箭头
}

# Starter palettes: 辅色 (largest area) / 主色 (medium) / 点缀色 (tiny, for emphasis) + text colors.
# Pick by theme, then follow 辅 > 主 > 点缀 in area. Adjust lightness/saturation to mood.
PALETTES = {
    "tech_blue":   {"aux": "F3F6FB", "main": "1F5FD1", "accent": "FF8A00", "dark": "0B1F3A", "text": "1E2430", "muted": "8A94A6"},
    "academic":    {"aux": "F5F4F0", "main": "1E3A5F", "accent": "C8A15A", "dark": "14243A", "text": "222222", "muted": "8C8C8C"},
    "eco_green":   {"aux": "F2F7F3", "main": "1F8A5B", "accent": "F2B134", "dark": "0E3B28", "text": "1F2A24", "muted": "8A9A90"},
    "gov_red":     {"aux": "FAF5F2", "main": "B3202A", "accent": "D9A441", "dark": "5A0E12", "text": "2A1F1F", "muted": "9A8A88"},
    "vibrant":     {"aux": "F7F5FF", "main": "6C4CF5", "accent": "FF4D8D", "dark": "1E1446", "text": "201C33", "muted": "908AA8"},
    "dark_tech":   {"aux": "0A1222", "main": "2F80FF", "accent": "21E6C1", "dark": "050A14", "text": "E8EEF8", "muted": "7C8AA5"},
}


# ---------------------------------------------------------------- deck / slide

def new_deck(template: str | None = None, widescreen: bool = True) -> Presentation:
    prs = Presentation(template) if template else Presentation()
    if widescreen and not template:
        prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    return prs


def blank_slide(prs: Presentation, bg: str | None = None):
    layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]
    s = prs.slides.add_slide(layout)
    if bg:
        add_rect(s, 0, 0, prs.slide_width / 914400, prs.slide_height / 914400, fill=bg, name="bg")
    return s


def name_shape(shape, name: str):
    """Give a shape a stable name. Morph (平滑) matches objects across slides by name, so
    reuse the same name for the 'same' object on consecutive slides (prefix '!!' forces match)."""
    shape.name = name
    return shape


# ---------------------------------------------------------------- shapes

def add_shape(slide, kind: str, x, y, w, h, fill: str | None = None, line: str | None = None,
              line_w: float = 0, transparency: float = 0, radius: float | None = None,
              rotation: float = 0, name: str | None = None, adj: Sequence[float] | None = None):
    """Add an autoshape. kind: key of SHAPES. radius (0-0.5) sets 圆角 for 'round'-type shapes
    as a fraction of the shorter side (0.5 = 胶囊/圆). adj sets raw adjustment values (小黄点)."""
    shp = slide.shapes.add_shape(SHAPES[kind], Inches(x), Inches(y), Inches(w), Inches(h))
    if radius is not None and len(shp.adjustments) > 0:
        shp.adjustments[0] = max(0.0, min(0.5, radius))
    if adj:
        for i, v in enumerate(adj):
            if i < len(shp.adjustments):
                shp.adjustments[i] = v
    set_fill(shp, fill, transparency)
    set_line(shp, line, line_w)
    if rotation:
        shp.rotation = rotation
    if name:
        shp.name = name
    _no_text_shadow(shp)
    return shp


def add_rect(slide, x, y, w, h, fill: str | None = None, transparency: float = 0, radius: float | None = None,
             line: str | None = None, line_w: float = 0, name: str | None = None):
    kind = "round" if radius else "rect"
    return add_shape(slide, kind, x, y, w, h, fill=fill, transparency=transparency, radius=radius,
                     line=line, line_w=line_w, name=name)


def _no_text_shadow(shp):
    # autoshapes carry a <p:style> pointing at theme line/effect styles (default outline + shadow).
    # Remove it so every shape is exactly what we set: no surprise borders or shadows.
    st = shp._element.find(qn("p:style"))
    if st is not None:
        shp._element.remove(st)


def _srgb(hex_color: str, alpha: float = 0.0):
    el = etree.SubElement(etree.Element("dummy"), qn("a:srgbClr"))
    el.set("val", hex_color.upper())
    if alpha:
        a = etree.SubElement(el, qn("a:alpha"))
        a.set("val", str(int(round((1 - alpha) * 100000))))
    return el


def _clear_fill(spPr):
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)


def _insert_fill(spPr, fill_el):
    # fill must come after prstGeom/custGeom and before a:ln
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        ln.addprevious(fill_el)
    else:
        spPr.append(fill_el)


def set_fill(shape, color: str | None, transparency: float = 0):
    """Solid fill with optional transparency (0-1). color=None -> 无填充."""
    spPr = shape._element.spPr
    _clear_fill(spPr)
    if color is None:
        _insert_fill(spPr, etree.Element(qn("a:noFill")))
        return shape
    sf = etree.Element(qn("a:solidFill"))
    sf.append(_srgb(color, transparency))
    _insert_fill(spPr, sf)
    return shape


def set_gradient(shape, stops: Iterable[tuple], angle: float = 0, kind: str = "linear"):
    """Gradient fill. stops: [(pos 0-1, hex, transparency 0-1), ...].
    kind='linear' uses angle (0 = left->right, 90 = top->bottom).
    kind='path' / 'radial' = 从中心向四周 (路径/射线渐变) — first stop is the CENTER.
    Typical 蒙版: [(0, C, 0), (1, C, 1)] -> solid on the start side, transparent on the end side."""
    spPr = shape._element.spPr
    _clear_fill(spPr)
    g = etree.Element(qn("a:gradFill"))
    g.set("rotWithShape", "1")
    gs_lst = etree.SubElement(g, qn("a:gsLst"))
    for pos, color, alpha in stops:
        gs = etree.SubElement(gs_lst, qn("a:gs"))
        gs.set("pos", str(int(round(pos * 100000))))
        gs.append(_srgb(color, alpha))
    if kind == "linear":
        lin = etree.SubElement(g, qn("a:lin"))
        lin.set("ang", str(int(round((angle % 360) * 60000))))
        lin.set("scaled", "0")
    else:
        path = etree.SubElement(g, qn("a:path"))
        path.set("path", "circle" if kind == "radial" else "shape")
        ftr = etree.SubElement(path, qn("a:fillToRect"))
        for k in ("l", "t", "r", "b"):
            ftr.set(k, "50000")
    _insert_fill(spPr, g)
    return shape


def gradient_mask(slide, x, y, w, h, color: str, direction: str = "l2r", start_alpha: float = 0.0,
                  end_alpha: float = 1.0, mid: tuple | None = None, name: str | None = None):
    """渐变蒙版 rectangle. direction: l2r, r2l, t2b, b2t. start side has start_alpha.
    mid=(pos, alpha) adds a middle stop, e.g. (0.5, 0.15) to keep text area solid longer."""
    ang = {"l2r": 0, "r2l": 180, "t2b": 90, "b2t": 270}[direction]
    r = add_rect(slide, x, y, w, h, fill=color, name=name)
    stops = [(0, color, start_alpha)]
    if mid:
        stops.append((mid[0], color, mid[1]))
    stops.append((1, color, end_alpha))
    set_gradient(r, stops, angle=ang)
    return r


def spotlight(slide, cx, cy, radius: float = 2.5, dark: str = "000000", edge_alpha: float = 0.3,
              slide_w: float = W, slide_h: float = H, name: str | None = "!!spotlight"):
    """弱化环境、聚焦重点: a full-slide overlay whose 射线渐变 is transparent around
    (cx, cy) and darkens toward the edges. radius (in) ~ size of the clear area.
    Duplicate the slide, move the spotlight with move_spotlight(), and set_morph() the next slide
    for 「讲到谁强调谁」. The default name starts with '!!' so morph pairs the overlays across slides."""
    r = add_rect(slide, 0, 0, slide_w, slide_h, fill=dark, name=name)
    _spot_fill(r, cx, cy, radius, dark, edge_alpha, slide_w, slide_h)
    return r


def _spot_fill(shape, cx, cy, radius, dark, edge_alpha, slide_w, slide_h):
    far = max(((cx - a) ** 2 + (cy - b) ** 2) ** 0.5 for a in (0, slide_w) for b in (0, slide_h))
    k = max(0.05, min(0.9, radius / far))
    set_gradient(shape, [(0, dark, 1.0), (k, dark, 1.0), (min(0.99, k + 0.18), dark, (1 + edge_alpha) / 2 if edge_alpha < 1 else 1),
                         (1, dark, edge_alpha)], kind="radial")
    path = shape._element.spPr.find(qn("a:gradFill")).find(qn("a:path"))
    ftr = path.find(qn("a:fillToRect"))
    l, t = int(cx / slide_w * 100000), int(cy / slide_h * 100000)
    ftr.set("l", str(l)); ftr.set("t", str(t)); ftr.set("r", str(100000 - l)); ftr.set("b", str(100000 - t))


def move_spotlight(shape, cx, cy, radius: float = 2.5, dark: str = "000000", edge_alpha: float = 0.3,
                   slide_w: float = W, slide_h: float = H):
    _spot_fill(shape, cx, cy, radius, dark, edge_alpha, slide_w, slide_h)
    return shape


def set_line(shape, color: str | None, width_pt: float = 1.0, transparency: float = 0,
             dash: str | None = None, round_cap: bool = False, gradient: Sequence[tuple] | None = None,
             angle: float = 0, head: str | None = None, tail: str | None = None):
    """Outline / line style. color=None -> 无线条. gradient=[(pos, hex, alpha)...] -> 渐变线.
    round_cap=True -> 线端类型「圆」(粗弧线循环图). head/tail: 'triangle', 'arrow', 'oval' 箭头."""
    spPr = shape._element.spPr
    for el in spPr.findall(qn("a:ln")):
        spPr.remove(el)
    ln = etree.SubElement(spPr, qn("a:ln"))
    if color is None and not gradient:
        etree.SubElement(ln, qn("a:noFill"))
        return shape
    ln.set("w", str(int(Pt(width_pt))))
    if round_cap:
        ln.set("cap", "rnd")
    if gradient:
        g = etree.SubElement(ln, qn("a:gradFill"))
        lst = etree.SubElement(g, qn("a:gsLst"))
        for pos, c, a in gradient:
            gs = etree.SubElement(lst, qn("a:gs"))
            gs.set("pos", str(int(round(pos * 100000))))
            gs.append(_srgb(c, a))
        lin = etree.SubElement(g, qn("a:lin"))
        lin.set("ang", str(int(round((angle % 360) * 60000))))
        lin.set("scaled", "0")
    else:
        sf = etree.SubElement(ln, qn("a:solidFill"))
        sf.append(_srgb(color, transparency))
    if dash:
        d = etree.SubElement(ln, qn("a:prstDash"))
        d.set("val", dash)
    if head:
        etree.SubElement(ln, qn("a:headEnd")).set("type", head)
    if tail:
        etree.SubElement(ln, qn("a:tailEnd")).set("type", tail)
    return shape


def add_line(slide, x1, y1, x2, y2, color: str = "999999", width_pt: float = 1.0, **kw):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    _no_text_shadow(ln)
    set_line(ln, color, width_pt, **kw)
    return ln


def soft_shadow(shape, blur_pt: float = 18, dist_pt: float = 4, alpha: float = 0.82,
                color: str = "1E2A3A", angle: float = 90):
    """Soft, low-contrast drop shadow for cards. alpha = transparency of the shadow (0.8+ = subtle)."""
    spPr = shape._element.spPr
    for el in spPr.findall(qn("a:effectLst")):
        spPr.remove(el)
    eff = etree.Element(qn("a:effectLst"))
    sh = etree.SubElement(eff, qn("a:outerShdw"))
    sh.set("blurRad", str(int(Pt(blur_pt))))
    sh.set("dist", str(int(Pt(dist_pt))))
    sh.set("dir", str(int(angle * 60000)))
    sh.set("algn", "t")
    sh.set("rotWithShape", "0")
    sh.append(_srgb(color, alpha))
    ln = spPr.find(qn("a:ln"))
    (ln.addnext(eff) if ln is not None else spPr.append(eff))
    return shape


# ---------------------------------------------------------------- text

def add_text(slide, text, x, y, w, h, size: float = 18, color: str = "222222", bold: bool = False,
             font: str | None = None, align: str = "left", anchor: str = "top",
             line_spacing: float = 1.15, space_after: float = 0, name: str | None = None,
             transparency: float = 0):
    """Text box with zero internal margin (so it aligns with shapes). text may be:
    - a str (\\n = new paragraph)
    - a list of paragraphs, each a str or a list of runs (text, {size,color,bold,font}) for mixed styling,
      e.g. [[("2024", {"size": 40, "bold": True, "color": "1F5FD1"}), (" 年", {})], "第二段"]."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    paras = text.split("\n") if isinstance(text, str) else list(text)
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT,
                       "justify": PP_ALIGN.JUSTIFY}[align]
        p.line_spacing = line_spacing
        if space_after:
            p.space_after = Pt(space_after)
        runs = [(para, {})] if isinstance(para, str) else para
        for rtext, ropt in runs:
            r = p.add_run()
            r.text = rtext
            f = r.font
            f.size = Pt(ropt.get("size", size))
            f.bold = ropt.get("bold", bold)
            fname = ropt.get("font", font) or DEFAULT_FONT
            if fname:
                f.name = fname
                rPr = r._r.get_or_add_rPr()
                ea = rPr.find(qn("a:ea"))
                if ea is None:
                    ea = etree.SubElement(rPr, qn("a:ea"))
                ea.set("typeface", fname)
            c = ropt.get("color", color)
            f.color.rgb = RGBColor.from_string(c.upper())
            a = ropt.get("transparency", transparency)
            if a:
                srgb = r._r.rPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
                etree.SubElement(srgb, qn("a:alpha")).set("val", str(int((1 - a) * 100000)))
    if name:
        tb.name = name
    return tb


# ---------------------------------------------------------------- pictures

def add_picture_cover(slide, path: str, x, y, w, h, name: str | None = None):
    """Insert a picture scaled to COVER the box (like 裁剪→填充), center-cropped, no distortion."""
    from PIL import Image
    with Image.open(path) as im:
        iw, ih = im.size
    box, img = w / h, iw / ih
    pic = slide.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
    if img > box:  # too wide -> crop left/right
        c = (1 - box / img) / 2
        pic.crop_left = pic.crop_right = c
    else:
        c = (1 - img / box) / 2
        pic.crop_top = pic.crop_bottom = c
    if name:
        pic.name = name
    return pic


def add_pic_fit(slide, path: str, x, y, w, h, align_x: str = "center", align_y: str = "center",
                border_color: str | None = None, border_w: float = 0.75, pad: float = 0,
                shadow: bool = False, fix_exif: bool = True, name: str | None = None):
    """Insert a picture preserving exact aspect ratio inside (x, y, w, h) with NO cropping.

    Essential for scientific figures, clinical imaging (OCT/FFA/fundus), scale bars, and certificates.
    Automatically applies EXIF orientation correction when fix_exif=True.
    Returns (picture_shape, (px, py, pw, ph)) so callout leader lines can anchor accurately.
    """
    import io
    from PIL import Image, ImageOps
    with Image.open(path) as im:
        orient = im.getexif().get(274) if hasattr(im, "getexif") else None
        if fix_exif and orient and orient != 1:
            upright = ImageOps.exif_transpose(im)
            iw, ih = upright.size
            buf = io.BytesIO()
            fmt = (im.format or "PNG").upper()
            if fmt not in ("JPEG", "PNG", "WEBP"):
                fmt = "PNG"
            if fmt == "JPEG":
                upright = upright.convert("RGB")
            upright.save(buf, format=fmt)
            buf.seek(0)
            src = buf
        else:
            iw, ih = im.size
            src = path
    avail_w = w - 2 * pad
    avail_h = h - 2 * pad
    scale = min(avail_w / iw, avail_h / ih)
    pw, ph = iw * scale, ih * scale
    if align_x == "left":
        px = x + pad
    elif align_x == "right":
        px = x + w - pad - pw
    else:
        px = x + (w - pw) / 2
    if align_y == "top":
        py = y + pad
    elif align_y == "bottom":
        py = y + h - pad - ph
    else:
        py = y + (h - ph) / 2
    if border_color is not None or shadow:
        frame = add_rect(slide, px - 0.04, py - 0.04, pw + 0.08, ph + 0.08,
                         fill="FFFFFF", line=border_color, line_w=border_w)
        if shadow:
            soft_shadow(frame, blur_pt=14, dist_pt=3.5, alpha=0.80, color="1E2F47")
    pic = slide.shapes.add_picture(src, Inches(px), Inches(py), Inches(pw), Inches(ph))
    if name:
        pic.name = name
    return pic, (px, py, pw, ph)


def figure_text(svg_path: str):
    """Read an SVG figure's own text: returns ((width, height), [(x, y, text), ...]) in viewBox units.
    Use it to find crop boxes and to check numbers typed on slides. Text saved as outlines is not found."""
    import html
    import re
    with open(svg_path, encoding="utf8") as f:
        src = f.read()
    vb = re.search(r'viewBox="([^"]+)"', src)
    if not vb:
        raise ValueError(f"{svg_path}: no viewBox")
    _, _, vw, vh = (float(v) for v in re.split(r"[ ,]+", vb.group(1).strip()))
    out = []
    for m in re.finditer(r"<text([^>]*)>(.*?)</text>", src, re.S):
        x, y = (re.search(rf'\s{k}="([-\d.]+)"', m.group(1)) for k in "xy")
        if x and y:
            pos = float(x.group(1)), float(y.group(1))
        else:
            t = re.search(r"translate\(\s*([-\d.]+)[ ,]+([-\d.]+)", m.group(1))
            if not t:
                continue
            pos = float(t.group(1)), float(t.group(2))
        out.append((*pos, html.unescape(re.sub(r"<[^>]+>", "", m.group(2))).strip()))
    return (vw, vh), out


_FIG_CACHE: dict = {}


def add_fig_crop(slide, path: str, x, y, w, box=None, units=None, name: str | None = None):
    """Place the user's original result figure, cropped to box, at width w. The aspect ratio is always kept.

    box = (x0, y0, x1, y1) in figure units; units = (width, height) of the whole figure in those units
    (default: pixels; pass the size from figure_text() to use SVG coordinates).
    Returns (picture, X, Y): X(v) and Y(v) turn figure coordinates into slide inches for overlays.
    TIFF is converted to PNG once. The crop is a PowerPoint crop, so the user can reset or adjust it."""
    import io
    from PIL import Image
    key = (os.path.abspath(path), os.path.getmtime(path))
    if key not in _FIG_CACHE:
        with Image.open(path) as im:
            if path.lower().endswith((".tif", ".tiff")):
                buf = io.BytesIO()
                im.convert("RGB").save(buf, "PNG", dpi=im.info.get("dpi", (300, 300)))
                data = buf.getvalue()
            else:
                with open(path, "rb") as f:
                    data = f.read()
            _FIG_CACHE[key] = (data, im.size)
    data, (iw, ih) = _FIG_CACHE[key]
    uw, uh = units or (iw, ih)
    if abs((uw / uh) / (iw / ih) - 1) > 0.01:
        raise ValueError(f"units {uw}x{uh} do not match the picture's aspect ratio {iw}x{ih}")
    x0, y0, x1, y1 = box or (0, 0, uw, uh)
    if not (0 <= x0 < x1 <= uw * 1.001 and 0 <= y0 < y1 <= uh * 1.001):
        raise ValueError(f"box {box} is outside the figure {uw}x{uh}")
    k = w / (x1 - x0)
    pic = slide.shapes.add_picture(io.BytesIO(data), Inches(x), Inches(y), Inches(w), Inches((y1 - y0) * k))
    pic.crop_left, pic.crop_right = x0 / uw, max(0.0, 1 - x1 / uw)
    pic.crop_top, pic.crop_bottom = y0 / uh, max(0.0, 1 - y1 / uh)
    if name:
        pic.name = name
    return pic, (lambda v: x + (v - x0) * k), (lambda v: y + (v - y0) * k)


def dim_region(slide, X, Y, box, transparency: float = 0.35, color: str = "FFFFFF", name: str | None = None):
    """Fade part of a figure with an overlay (弱化 not 标红). box in figure units, X/Y from add_fig_crop."""
    x0, y0, x1, y1 = box
    r = add_rect(slide, X(x0), Y(y0), X(x1) - X(x0), Y(y1) - Y(y0), fill=color, transparency=transparency)
    return name_shape(r, name) if name else r


def highlight_frame(slide, X, Y, box, color: str = "C0504D", width_pt: float = 1.75, name: str | None = None):
    """Unfilled frame around the row, column or cell under discussion. box in figure units."""
    x0, y0, x1, y1 = box
    r = add_rect(slide, X(x0), Y(y0), X(x1) - X(x0), Y(y1) - Y(y0))
    set_fill(r, None)
    set_line(r, color, width_pt)
    return name_shape(r, name) if name else r


def add_badge(slide, n, cx, cy, color: str = "3C5881", d: float = 0.32, name: str | None = None):
    """Small numbered circle centred at (cx, cy) inches; repeat the number on the matching reading card."""
    b = add_shape(slide, "ellipse", cx - d / 2, cy - d / 2, d, d, fill=color)
    tf = b.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = str(n)
    r.font.size, r.font.bold = Pt(round(d * 44)), True
    r.font.color.rgb = RGBColor(255, 255, 255)
    if name:
        b.name = name
    return b


def add_arrow(slide, x1, y1, x2, y2, color: str = "1E3A5F", width_pt: float = 1.8,
              dash: str | None = None, bidir: bool = False, inhibit: bool = False,
              name: str | None = None):
    """Native editable directed (→), bidirectional (⇄), or inhibition (⊣) connector.

    Use dash=None for established links and dash='dash' for hypotheses / pending validation.
    For inhibition (inhibit=True), draws a crisp perpendicular T-bar cap at (x2, y2).
    """
    import math
    if inhibit:
        ln = add_line(slide, x1, y1, x2, y2, color=color, width_pt=width_pt, dash=dash,
                      head="triangle" if bidir else None)
        dx, dy = x2 - x1, y2 - y1
        length = math.hypot(dx, dy) or 1.0
        nx, ny = -dy / length, dx / length
        half = max(0.06, width_pt * 0.042)
        cap = add_line(slide, x2 - nx * half, y2 - ny * half, x2 + nx * half, y2 + ny * half,
                       color=color, width_pt=width_pt)
        if name:
            ln.name = name
            cap.name = f"{name}_tbar"
        return ln
    ln = add_line(slide, x1, y1, x2, y2, color=color, width_pt=width_pt, dash=dash,
                  head="triangle" if bidir else None, tail="triangle")
    if name:
        ln.name = name
    return ln


def add_callout(slide, label: str, lx, ly, lw, ax, ay, color: str = "3C5880",
                align: str = "center", dot_color: str | None = None,
                label_bg: str | None = None, size: float = 9.8, bold: bool = True,
                lh: float = 0.23, name_prefix: str | None = None):
    """Native editable callout: leader line + anchor dot + text label (zero AI-baked text).

    Anchor (ax, ay) should point directly to the target structure on a figure inserted via add_pic_fit().
    """
    sx = lx + lw / 2
    sy = ly + lh if ly < ay else ly
    ln = add_line(slide, sx, sy, ax, ay, color=color, width_pt=0.95)
    dc = dot_color or color
    dot = add_shape(slide, "ellipse", ax - 0.045, ay - 0.045, 0.09, 0.09,
                    fill=dc, line="FFFFFF", line_w=0.8)
    pill = None
    if label_bg:
        pill = add_shape(slide, "round", lx, ly, lw, lh, fill=label_bg, radius=0.35)
    tb = add_text(slide, label, lx, ly, lw, lh, size=size, bold=bold,
                  color=dc if label_bg else color, align=align, anchor="middle", line_spacing=1.0)
    if name_prefix:
        ln.name = f"{name_prefix}_line"
        dot.name = f"{name_prefix}_dot"
        if pill is not None:
            pill.name = f"{name_prefix}_bg"
        tb.name = f"{name_prefix}_label"
    return tb


def _svg_path_segments(d: str) -> list[list[tuple]]:
    """Parse the M/L/H/V/C/S/Z subset that vtracer writes into absolute subpaths."""
    import re
    toks = re.findall(r"[A-Za-z]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", d)
    subs, cur, i, cmd = [], [], 0, ""
    x = y = sx = sy = 0.0
    last_c2 = None
    while i < len(toks):
        if toks[i].isalpha():
            cmd = toks[i]
            i += 1
            if cmd in "Zz":
                if cur:
                    cur.append(("Z",))
                x, y, last_c2 = sx, sy, None
                continue
        up, rel = cmd.upper(), cmd.islower()
        n = {"M": 2, "L": 2, "H": 1, "V": 1, "C": 6, "S": 4}.get(up)
        if n is None or i + n > len(toks):
            raise ValueError(f"Unsupported SVG path command: {cmd!r}")
        v = [float(t) for t in toks[i:i + n]]
        i += n
        ox, oy = (x, y) if rel else (0.0, 0.0)
        if up == "H":
            x = ox + v[0]
        elif up == "V":
            y = oy + v[0]
        else:
            pts = [(ox + v[k], oy + v[k + 1]) for k in range(0, n, 2)]
            if up == "S":
                c1 = (2 * x - last_c2[0], 2 * y - last_c2[1]) if last_c2 else (x, y)
                pts = [c1, *pts]
            x, y = pts[-1]
        if up == "M":
            cur = [("M", (x, y))]
            subs.append(cur)
            sx, sy = x, y
            cmd = "l" if rel else "L"  # extra pairs after M are lines
        elif up in "CS":
            cur.append(("C", *pts))
        else:
            cur.append(("L", (x, y)))
        last_c2 = pts[1] if up in "CS" else None
    return subs


def _path_bounds(subs) -> tuple[float, float, float, float]:
    xs, ys, p0 = [], [], (0.0, 0.0)
    for seg in (s for sub in subs for s in sub):
        if seg[0] == "Z":
            continue
        if seg[0] == "C":
            a, b, c = seg[1:]
            for k in range(1, 13):
                t = k / 12
                q = [(1 - t) ** 3 * p0[j] + 3 * (1 - t) ** 2 * t * a[j] + 3 * (1 - t) * t * t * b[j] + t ** 3 * c[j]
                     for j in (0, 1)]
                xs.append(q[0])
                ys.append(q[1])
        else:
            xs.append(seg[1][0])
            ys.append(seg[1][1])
        p0 = seg[-1]
    return min(xs), min(ys), max(xs), max(ys)


def add_svg_shapes(slide, svg_path: str, x, y, w, h, names: dict | None = None,
                   recolor: dict | None = None, name: str = "figure"):
    """Insert a flat traced SVG as native PowerPoint shapes, one editable shape per path, in one group.

    Use only when `figure_intake.py vector` says vector_ok. The full-canvas white backdrop is skipped.
    names: {"93CCC5": "内皮"} labels shapes by nearest colour in the selection pane.
    recolor: {"93CCC5": "93CCC5"} snaps nearest traced colours to the exact deck colour.
    Returns (group, to_slide); to_slide(u, v) turns figure fractions 0-1 into slide inches for callouts.
    """
    root = etree.parse(svg_path, etree.XMLParser(resolve_entities=False, no_network=True)).getroot()
    vb = root.get("viewBox")
    if vb:
        vx, vy, vw, vh = (float(t) for t in vb.replace(",", " ").split())
    else:
        vx = vy = 0.0
        vw, vh = (float(root.get(k).replace("px", "")) for k in ("width", "height"))
    scale = min(w / vw, h / vh)
    px, py = x + (w - vw * scale) / 2, y + (h - vh * scale) / 2

    def near(table, hexc):
        rgb = lambda c: [int(c[k:k + 2], 16) for k in (0, 2, 4)]
        best = min(table or {}, key=lambda c: sum((a - b) ** 2 for a, b in zip(rgb(c), rgb(hexc))), default=None)
        if best and sum((a - b) ** 2 for a, b in zip(rgb(best), rgb(hexc))) <= 40 ** 2:
            return table[best]
        return None

    group = slide.shapes.add_group_shape()
    group.name = name
    seen: dict[str, int] = {}
    E = 914400
    for el in root.iter("{http://www.w3.org/2000/svg}path"):
        if el.get("transform"):
            raise ValueError("SVG transforms are not supported; re-trace with figure_intake.py vector.")
        fill = (el.get("fill") or "").lstrip("#").upper()
        if len(fill) != 6:
            continue
        subs = _svg_path_segments(el.get("d") or "")
        if not subs:
            continue
        x0, y0, x1, y1 = _path_bounds(subs)
        if x1 - x0 >= 0.98 * vw and y1 - y0 >= 0.98 * vh and min(int(fill[k:k + 2], 16) for k in (0, 2, 4)) > 240:
            continue
        ew, eh = max(1, round((x1 - x0) * scale * E)), max(1, round((y1 - y0) * scale * E))
        shp = group.shapes.add_shape(MSO_SHAPE.RECTANGLE, round((px + (x0 - vx) * scale) * E),
                                     round((py + (y0 - vy) * scale) * E), ew, eh)
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor.from_string((near(recolor, fill) or fill).upper())
        shp.line.fill.background()
        style = shp._element.find(qn("p:style"))
        if style is not None:
            shp._element.remove(style)  # no theme shadow
        label = near(names, fill) or f"#{fill}"
        seen[label] = seen.get(label, 0) + 1
        shp.name = f"{label} {seen[label]}"
        pt = lambda q: f'<a:pt x="{round((q[0] - x0) * scale * E)}" y="{round((q[1] - y0) * scale * E)}"/>'
        body = ""
        for seg in (s for sub in subs for s in sub):
            if seg[0] == "Z":
                body += "<a:close/>"
            elif seg[0] == "C":
                body += "<a:cubicBezTo>" + "".join(map(pt, seg[1:])) + "</a:cubicBezTo>"
            else:
                tag = "moveTo" if seg[0] == "M" else "lnTo"
                body += f"<a:{tag}>{pt(seg[1])}</a:{tag}>"
        geom = etree.fromstring(
            '<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:avLst/><a:gdLst/><a:ahLst/>'
            '<a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>'
            f'<a:path w="{ew}" h="{eh}">{body}</a:path></a:pathLst></a:custGeom>')
        old = shp._element.spPr.find(qn("a:prstGeom"))
        old.getparent().replace(old, geom)
    return group, (lambda u, v: (px + u * vw * scale, py + v * vh * scale))


def verify_manifest(manifest_path: str) -> tuple[bool, list[str]]:
    """Validate a lightweight scientific figure_manifest.json alongside hybrid/mechanism slides.

    Checks entity IDs referenced by every edge, flags duplicate edges, and verifies required metadata
    for provenance and evidence grading. Returns (ok, list_of_issues).
    """
    import json
    with open(manifest_path, encoding="utf-8") as f:
        m = json.load(f)
    issues: list[str] = []
    for key in ("title", "evidence_status", "entities", "edges"):
        if key not in m:
            issues.append(f"Missing top-level field: {key}")
    entities = m.get("entities", [])
    eids = {e.get("id") for e in entities if isinstance(e, dict) and e.get("id")}
    if len(eids) != len(entities):
        issues.append("Some entities are missing a unique 'id'.")
    seen = set()
    for i, edge in enumerate(m.get("edges", [])):
        u, v = edge.get("from"), edge.get("to")
        if u not in eids:
            issues.append(f"Edge[{i}] 'from'={u!r} is not in entities.")
        if v not in eids:
            issues.append(f"Edge[{i}] 'to'={v!r} is not in entities.")
        if not edge.get("evidence_grade"):
            issues.append(f"Edge[{i}] ({u}->{v}) is missing 'evidence_grade'.")
        sig = (u, v, edge.get("relation", ""))
        if sig in seen:
            issues.append(f"Duplicate edge detected: {sig}")
        seen.add(sig)
    for i, comp in enumerate(m.get("ai_generated_components", [])):
        if comp.get("contains_text_or_arrows") is True:
            issues.append(f"AI component[{i}] ({comp.get('file')}) contains baked-in text/arrows.")
    return (len(issues) == 0, issues)


# ---------------------------------------------------------------- transitions

_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def _put_transition(slide, xml: str):
    sld = slide._element
    for el in list(sld):
        if el.tag in (qn("p:transition"), "{%s}AlternateContent" % _MC):
            sld.remove(el)
    node = etree.fromstring(xml)
    timing = sld.find(qn("p:timing"))
    if timing is not None:
        timing.addprevious(node)
    else:
        clr = sld.find(qn("p:clrMapOvr"))
        (clr.addnext(node) if clr is not None else sld.find(qn("p:cSld")).addnext(node))


def set_morph(slide, duration_s: float = 1.2):
    """「平滑」(Morph) transition INTO this slide. Objects with the same name on the previous slide
    animate to their new position/size/rotation/color. Falls back to fade in old viewers."""
    ms = int(duration_s * 1000)
    _put_transition(slide, (
        f'<mc:AlternateContent xmlns:mc="{_MC}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        f'<mc:Choice xmlns:p159="{_P159}" xmlns:p14="{_P14}" Requires="p159">'
        f'<p:transition spd="slow" p14:dur="{ms}"><p159:morph option="byObject"/></p:transition></mc:Choice>'
        f'<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>'))


def set_fade(slide):
    _put_transition(slide, '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med"><p:fade/></p:transition>')


# ---------------------------------------------------------------- render

def _cjk_font_files() -> list[str]:
    cands = ["/System/Library/Fonts/STHeiti Medium.ttc", "/System/Library/Fonts/STHeiti Light.ttc",
             "/System/Library/Fonts/Supplemental/Songti.ttc", "/System/Library/Fonts/Hiragino Sans GB.ttc"]
    for d in (os.path.expanduser("~/Library/Fonts"), "/Library/Fonts"):
        if os.path.isdir(d):
            cands += [os.path.join(d, f) for f in os.listdir(d)
                      if f.lower().endswith((".ttf", ".ttc", ".otf"))]
    # PingFang (the macOS default UI CJK font) ships as a downloadable asset, not under /System/Library/Fonts.
    import glob as _glob
    cands += _glob.glob("/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/PingFang*.ttc")
    return [c for c in cands if os.path.isfile(c)]


# Windows-only fonts that decks commonly use -> a locally available look-alike, for previews only
# (the .pptx keeps the original font names, so PowerPoint/WPS on the presentation PC uses the real font).
PREVIEW_FONT_SUBS = {"微软雅黑": "PingFang SC", "Microsoft YaHei": "PingFang SC", "等线": "PingFang SC",
                     "DengXian": "PingFang SC", "黑体": "PingFang SC", "SimHei": "PingFang SC",
                     "宋体": "Songti SC", "SimSun": "Songti SC", "楷体": "Kaiti SC", "KaiTi": "Kaiti SC"}


def _write_font_substitutions(user_dir: str):
    """LibreOffice font replacement table (Tools > Options > Fonts), written into the temp profile."""
    if _sys.platform != "darwin":
        return
    items = []
    for i, (a, b) in enumerate(PREVIEW_FONT_SUBS.items()):
        items.append(
            f'<item oor:path="/org.openoffice.Office.Common/Font/Substitution/FontPairs"><node oor:name="_{i}" oor:op="replace">'
            f'<prop oor:name="Always" oor:op="fuse"><value>true</value></prop>'
            f'<prop oor:name="OnScreenOnly" oor:op="fuse"><value>false</value></prop>'
            f'<prop oor:name="ReplaceFont" oor:op="fuse"><value>{a}</value></prop>'
            f'<prop oor:name="SubstituteFont" oor:op="fuse"><value>{b}</value></prop></node></item>')
    xml = ('<?xml version="1.0" encoding="UTF-8"?>\n<oor:items xmlns:oor="http://openoffice.org/2001/registry" '
           'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
           '<item oor:path="/org.openoffice.Office.Common/Font/Substitution"><prop oor:name="Replacement" oor:op="fuse">'
           '<value>true</value></prop></item>' + "".join(items) + '</oor:items>')
    os.makedirs(user_dir, exist_ok=True)
    with open(os.path.join(user_dir, "registrymodifications.xcu"), "w", encoding="utf-8") as f:
        f.write(xml)


def render(pptx_path: str, out_dir: str, dpi: int = 80) -> list[str]:
    """Render every slide to PNG (LibreOffice -> PDF -> pdftoppm, or PyMuPDF fallback) for a visual check.
    LibreOffice approximates PowerPoint: gradients/transparency render, morph does not animate."""
    os.makedirs(out_dir, exist_ok=True)
    soffice = shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    with tempfile.TemporaryDirectory() as td:
        # LibreOffice (esp. when sandboxed) often can't see macOS system CJK fonts and silently
        # renders Chinese as blank. Seed its private profile with CJK fonts so previews are faithful.
        fdir = os.path.join(td, "lo", "user", "fonts")
        os.makedirs(fdir, exist_ok=True)
        for f in _cjk_font_files():
            try:
                shutil.copy(f, fdir)
            except OSError:
                pass
        _write_font_substitutions(os.path.join(td, "lo", "user"))
        subprocess.run([soffice, "--headless", f"-env:UserInstallation=file://{td}/lo", "--convert-to", "pdf",
                        "--outdir", td, os.path.abspath(pptx_path)], check=True,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
        pdf = os.path.join(td, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")
        stem = os.path.join(out_dir, "slide")
        if shutil.which("pdftoppm"):
            subprocess.run(["pdftoppm", "-png", "-r", str(dpi), pdf, stem], check=True)
        else:
            import fitz
            doc = fitz.open(pdf)
            for i, page in enumerate(doc, 1):
                page.get_pixmap(dpi=dpi).save(f"{stem}-{i}.png")
    return sorted(os.path.join(out_dir, f) for f in os.listdir(out_dir) if f.endswith(".png"))
