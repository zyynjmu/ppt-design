#!/usr/bin/env python3
"""figure_intake.py — check and vectorise concept figures the user generated outside.

    python3 figure_intake.py check  P03_L_v1.png --slot 5.6x5.6 --palette FFFFFF,93CCC5,D8A257,CAD4E3,365D65
    python3 figure_intake.py vector P03_L_v1.png --out P03_L_v1.svg --palette FFFFFF,93CCC5,...
    python3 figure_intake.py probe  P03_L_v1.png --palette FFFFFF,93CCC5,... --points 0.17,0.70 0.88,0.40

`check` measures only what a script can measure: size, proportion, flat colours, clean corners.
It cannot judge anatomy or spot small text. Always open the image and compare it with the slot card.
`vector` snaps pixels to the slot palette, traces with vtracer, then says whether the result is usable.
`probe` prints which palette colour lies under each planned leader-line endpoint (fractions 0-1).
vtracer lives in ~/.cache/ppt-design/venv; the script switches to it by itself.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

VENV_PY = os.path.expanduser("~/.cache/ppt-design/venv/bin/python")
INSTALL = ("python3 -m venv ~/.cache/ppt-design/venv && "
           "~/.cache/ppt-design/venv/bin/pip install vtracer==1.0.0 pillow")


def _palette(text: str) -> list[tuple[int, int, int]]:
    out = []
    for c in filter(None, (t.strip().lstrip("#") for t in text.split(","))):
        if not re.fullmatch(r"[0-9A-Fa-f]{6}", c):
            raise SystemExit(f"Bad colour: {c!r} (use 6-digit hex)")
        out.append(tuple(int(c[i:i + 2], 16) for i in (0, 2, 4)))
    if not out:
        raise SystemExit("--palette is empty")
    return out


def _open_rgb(path: str):
    from PIL import Image
    im = Image.open(path).convert("RGBA")
    base = Image.new("RGBA", im.size, "white")
    base.alpha_composite(im)
    return base.convert("RGB")


def _dist(a, b) -> float:
    return sum((x - y) ** 2 for x, y in zip(a, b)) ** 0.5


def measure(path: str, palette, slot=None, tol: float = 30) -> dict:
    im = _open_rgb(path)
    w, h = im.size
    small = im.copy()
    small.thumbnail((400, 400), 0)  # nearest: no invented blend colours
    counts = small.getcolors(maxcolors=400 * 400) or []
    total = sum(n for n, _ in counts)
    share = {p: 0 for p in palette}
    off = 0
    for n, c in counts:
        best = min(palette, key=lambda p: _dist(p, c))
        if _dist(best, c) <= tol:
            share[best] += n
        else:
            off += n
    ink = total - share.get((255, 255, 255), 0)
    corners = [im.getpixel(p) for p in ((2, 2), (w - 3, 2), (2, h - 3), (w - 3, h - 3))]
    res = {
        "file": path, "size_px": f"{w}x{h}",
        "colour_share_pct": {"#%02X%02X%02X" % p: round(100 * n / total, 1) for p, n in share.items()},
        "off_palette_pct_of_drawing": round(100 * off / ink, 1) if ink else 0.0,
        "warnings": [],
    }
    warn = res["warnings"]
    if min(w, h) < 900:
        warn.append("分辨率偏低：像截图，请用下载的原图。")
    if slot:
        sw, sh = slot
        dpi = min(w / sw, h / sh)
        res["dpi_in_slot"] = round(dpi)
        if dpi < 150:
            warn.append(f"放进图槽只有约 {dpi:.0f} DPI，投影会发虚。")
        if abs((w / h) / (sw / sh) - 1) > 0.12:
            warn.append("比例和图槽差得多：会留空边，不要裁切。")
    if any(_dist(c, (255, 255, 255)) > 12 for c in corners):
        warn.append("四角不是纯白：可能是截图圆角、边框或水印。")
    if res["off_palette_pct_of_drawing"] > 12:
        warn.append("色板外的颜色偏多：可能有描边、渐变或阴影。")
    for p, n in share.items():
        if n == 0:
            warn.append("缺少颜色 #%02X%02X%02X：对应的结构可能没画，或颜色变了。" % p)
    return res


def cmd_check(a) -> int:
    slot = None
    if a.slot:
        m = re.fullmatch(r"([\d.]+)x([\d.]+)", a.slot.lower())
        if not m or not float(m[1]) or not float(m[2]):
            raise SystemExit("--slot must look like 5.6x5.6 (inches)")
        slot = (float(m[1]), float(m[2]))
    print(json.dumps(measure(a.image, _palette(a.palette), slot), ensure_ascii=False, indent=2))
    print("还要亲眼看：结构对不对、有没有多余文字或箭头。脚本查不了这些。", file=sys.stderr)
    return 0


def _snap(im, palette):
    """Give every pixel its nearest slot colour. Removes the edge blends that trace into slivers."""
    from PIL import Image, ImageFilter
    up = max(1, min(3, round(2400 / max(im.size))))
    if up > 1:
        im = im.resize((im.width * up, im.height * up), Image.LANCZOS)
    flat = [v for c in palette for v in c]
    flat += flat[:3] * (256 - len(palette))
    pimg = Image.new("P", (1, 1))
    pimg.putpalette(flat)
    idx = im.quantize(palette=pimg, dither=0).point([v if v < len(palette) else 0 for v in range(256)])
    lum = Image.frombytes("L", idx.size, idx.tobytes())
    for _ in range(2):  # majority vote drops the thin wrong-colour fringe along edges
        lum = lum.filter(ImageFilter.ModeFilter(4 * up - 1))
    out = Image.frombytes("P", idx.size, lum.tobytes())
    out.putpalette(flat)
    return out.convert("RGB"), up


def cmd_probe(a) -> int:
    pal = _palette(a.palette)
    im = _open_rgb(a.image)
    out = []
    for t in a.points:
        u, v = (float(k) for k in t.split(","))
        c = im.getpixel((min(im.width - 1, int(u * im.width)), min(im.height - 1, int(v * im.height))))
        best = min(pal, key=lambda p: _dist(p, c))
        out.append({"point": t, "colour": "#%02X%02X%02X" % best if _dist(best, c) <= 30 else "edge_or_other"})
    print(json.dumps(out, indent=2))
    return 0


def cmd_vector(a) -> int:
    pal = _palette(a.palette)
    m = measure(a.image, pal)
    if m["off_palette_pct_of_drawing"] > 12:
        print(json.dumps({"verdict": "keep_png", "off_palette_pct_of_drawing": m["off_palette_pct_of_drawing"]}))
        print("有描边、渐变或色板外的颜色，描摹会改掉内容：用高清 PNG（add_pic_fit）。", file=sys.stderr)
        return 0
    try:
        import vtracer
    except ImportError:
        if os.path.exists(VENV_PY) and os.path.abspath(sys.executable) != os.path.abspath(VENV_PY):
            os.execv(VENV_PY, [VENV_PY, os.path.abspath(__file__), *sys.argv[1:]])
        print(f"vtracer is not installed. Run once:\n  {INSTALL}", file=sys.stderr)
        return 2
    import tempfile
    im = _open_rgb(a.image)
    if a.trim:
        dx, dy = int(im.width * a.trim), int(im.height * a.trim)
        im = im.crop((dx, dy, im.width - dx, im.height - dy))
    with tempfile.TemporaryDirectory() as d:
        src = os.path.join(d, "in.png")
        im.save(src)
        snapped, up = _snap(im, pal)
        snapped.save(src)
        vtracer.convert_file(src, a.out, vtracer.Config(filter_speckle=8 * up))
    svg = open(a.out, encoding="utf-8").read()
    fills = [tuple(int(f[i:i + 2], 16) for i in (0, 2, 4)) for f in re.findall(r'<path[^>]*fill="#(\w{6})"', svg)]
    missing = ["#%02X%02X%02X" % p for p in pal if not any(_dist(p, f) <= 40 for f in fills)]
    ok = len(fills) <= a.max_shapes and not missing
    print(json.dumps({"out": a.out, "shapes": len(fills), "missing_colours": missing,
                      "off_palette_pct_of_drawing": m["off_palette_pct_of_drawing"],
                      "verdict": "vector_ok" if ok else "keep_png"}, ensure_ascii=False, indent=2))
    print("可以用 ppt_kit.add_svg_shapes() 放进 PPT，再和原图对照。" if ok
          else "形状太碎或丢了颜色：用高清 PNG（add_pic_fit），不要用这个 SVG。", file=sys.stderr)
    return 0


def main() -> int:
    p = argparse.ArgumentParser(description="Check and vectorise externally generated concept figures.")
    sub = p.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("check")
    c.add_argument("image")
    c.add_argument("--slot", help="Slot size in inches, WxH.")
    c.add_argument("--palette", required=True, help="Comma-separated hex colours from the slot card.")
    c.set_defaults(func=cmd_check)
    b = sub.add_parser("probe")
    b.add_argument("image")
    b.add_argument("--palette", required=True)
    b.add_argument("--points", nargs="+", required=True, help="u,v fractions of the image, e.g. 0.17,0.70")
    b.set_defaults(func=cmd_probe)
    v = sub.add_parser("vector")
    v.add_argument("image")
    v.add_argument("--out", required=True)
    v.add_argument("--palette", required=True)
    v.add_argument("--trim", type=float, default=0, help="Cut this fraction off each side (0.03 removes screenshot corners).")
    v.add_argument("--max-shapes", type=int, default=40)
    v.set_defaults(func=cmd_vector)
    a = p.parse_args()
    return a.func(a)


if __name__ == "__main__":
    raise SystemExit(main())
