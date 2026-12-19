"""inspect_pptx.py — dump what a deck is made of, slide by slide, for the ppt-design review mode.

    python inspect_pptx.py deck.pptx            # markdown report to stdout
    python inspect_pptx.py deck.pptx --json     # machine-readable

For each slide: every text block (chars, font sizes, colors, bold/red runs), pictures, shapes with
their fills (solid / gradient / transparency), and heuristic HINTS mapped to core slide-design principles:
  - text wall (too many chars / long paragraphs)           -> 文案三拆
  - 标红 emphasis / many emphasis colors                    -> 弱化思维
  - too many distinct non-neutral colors                    -> 配色比例
  - text sitting on a picture with no mask in between       -> 蒙版
  - tiny fonts, many font sizes                             -> 对比/重复
  - left edges not aligned                                  -> 对齐
Hints are prompts for judgment, not verdicts — always look at the rendered slide too.
"""
from __future__ import annotations

import colorsys
import json
import sys
from collections import Counter

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Emu

EMU_IN = 914400


def _hex_of(el):
    if el is None:
        return None
    c = el.find(qn("a:srgbClr"))
    if c is not None:
        a = c.find(qn("a:alpha"))
        alpha = 1 - int(a.get("val")) / 100000 if a is not None else 0
        return c.get("val").upper(), round(alpha, 2)
    s = el.find(qn("a:schemeClr"))
    if s is not None:
        return "scheme:" + s.get("val"), 0
    return None


def _fill_of(shape):
    spPr = getattr(shape._element, "spPr", None)
    if spPr is None:
        return None
    if spPr.find(qn("a:noFill")) is not None:
        return {"type": "none"}
    sf = spPr.find(qn("a:solidFill"))
    if sf is not None:
        h = _hex_of(sf)
        return {"type": "solid", "color": h[0] if h else None, "transparency": h[1] if h else 0}
    gf = spPr.find(qn("a:gradFill"))
    if gf is not None:
        stops = []
        for gs in gf.iter(qn("a:gs")):
            h = _hex_of(gs)
            stops.append({"pos": int(gs.get("pos")) / 1000, "color": h[0] if h else None, "transparency": h[1] if h else 0})
        kind = "linear" if gf.find(qn("a:lin")) is not None else "path/radial"
        return {"type": "gradient", "kind": kind, "stops": stops}
    if spPr.find(qn("a:blipFill")) is not None:
        return {"type": "picture"}
    return None


def _is_neutral(hexc: str) -> bool:
    if not hexc or hexc.startswith("scheme"):
        return True
    r, g, b = (int(hexc[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    return s < 0.12 or l > 0.93 or l < 0.08


def _is_red(hexc: str) -> bool:
    if not hexc or hexc.startswith("scheme"):
        return False
    r, g, b = (int(hexc[i:i + 2], 16) for i in (0, 2, 4))
    return r > 170 and g < 90 and b < 90


def _box(shape):
    try:
        return [round(shape.left / EMU_IN, 2), round(shape.top / EMU_IN, 2),
                round(shape.width / EMU_IN, 2), round(shape.height / EMU_IN, 2)]
    except Exception:
        return None


def _overlap(a, b):
    if not a or not b:
        return 0
    x1, y1 = max(a[0], b[0]), max(a[1], b[1])
    x2, y2 = min(a[0] + a[2], b[0] + b[2]), min(a[1] + a[3], b[1] + b[3])
    if x2 <= x1 or y2 <= y1:
        return 0
    return (x2 - x1) * (y2 - y1) / max(1e-6, a[2] * a[3])


def _walk(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _walk(sh.shapes)
        else:
            yield sh


def inspect(path: str) -> dict:
    prs = Presentation(path)
    sw, shh = prs.slide_width / EMU_IN, prs.slide_height / EMU_IN
    out = {"file": path, "slide_size_in": [round(sw, 2), round(shh, 2)], "slides": []}
    for idx, slide in enumerate(prs.slides, 1):
        texts, pics, shapes = [], [], []
        colors = Counter()
        sizes = Counter()
        order = list(_walk(slide.shapes))
        for z, sh in enumerate(order):
            box = _box(sh)
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE or (_fill_of(sh) or {}).get("type") == "picture":
                pics.append({"z": z, "name": sh.name, "box": box,
                             "full_bleed": bool(box and box[2] >= sw * 0.9 and box[3] >= shh * 0.9)})
                continue
            fill = _fill_of(sh)
            if fill and fill["type"] == "solid" and fill.get("color"):
                colors[fill["color"]] += 1
            if fill and fill["type"] == "gradient":
                for st in fill["stops"]:
                    if st["color"]:
                        colors[st["color"]] += 1
            if sh.has_text_frame and sh.text_frame.text.strip():
                runs = []
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        c = None
                        try:
                            if r.font.color and r.font.color.type is not None and r.font.color.rgb is not None:
                                c = str(r.font.color.rgb)
                        except Exception:
                            c = None
                        sz = r.font.size.pt if r.font.size else None
                        if sz:
                            sizes[sz] += len(r.text)
                        if c:
                            colors[c] += 0  # text colors tracked separately below
                        runs.append({"text": r.text, "size": sz, "color": c, "bold": r.font.bold})
                txt = sh.text_frame.text
                paras = [p for p in txt.split("\n") if p.strip()]
                texts.append({
                    "z": z, "name": sh.name, "box": box, "chars": len(txt.replace("\n", "")),
                    "paragraphs": len(paras), "longest_para": max((len(p) for p in paras), default=0),
                    "sizes": sorted({r["size"] for r in runs if r["size"]}),
                    "text_colors": sorted({r["color"] for r in runs if r["color"]}),
                    "red_runs": [r["text"] for r in runs if _is_red(r["color"] or "")],
                    "preview": txt[:80].replace("\n", " / "),
                })
            elif fill and fill["type"] != "none":
                shapes.append({"z": z, "name": sh.name, "box": box, "fill": fill})
        # hints
        hints = []
        total_chars = sum(t["chars"] for t in texts)
        if total_chars > 220:
            hints.append(f"文字墙：本页 {total_chars} 字 → 按结构拆分、提炼关键词，再图形化")
        for t in texts:
            if t["longest_para"] > 90:
                hints.append(f"「{t['preview'][:16]}…」单段 {t['longest_para']} 字 → 长文拆短句")
            if t["red_runs"]:
                hints.append(f"标红强调 {len(t['red_runs'])} 处(如「{t['red_runs'][0][:12]}」) → 改用版式/色块/弱化思维")
        all_text_sizes = sorted(sizes)
        if all_text_sizes and min(all_text_sizes) < 12:
            hints.append(f"最小字号 {min(all_text_sizes)}pt，投影时难读")
        if len(all_text_sizes) > 5:
            hints.append(f"字号种类 {len(all_text_sizes)} 种 → 同级文字重复同一格式（重复）")
        text_colors = {c for t in texts for c in t["text_colors"]}
        vivid = {c for c in set(colors) | text_colors if not _is_neutral(c)}
        if len(vivid) > 4:
            hints.append(f"非中性色 {len(vivid)} 种 → 收敛为 主色+点缀色，辅色占最大面积")
        for t in texts:
            for p in pics:
                if _overlap(t["box"], p["box"]) > 0.5 and p["z"] < t["z"]:
                    between = [s for s in shapes if p["z"] < s["z"] < t["z"] and _overlap(t["box"], s["box"]) > 0.5]
                    if not between:
                        hints.append(f"文字「{t['preview'][:12]}」直接压在图片上，中间没有蒙版 → 加渐变/半透明蒙版")
                        break
        lefts = Counter(round(t["box"][0], 1) for t in texts if t["box"])
        if len(texts) >= 4 and len(lefts) >= len(texts) - 1:
            hints.append("文本框左边缘几乎都不对齐 → 检查对齐（对齐）")
        if not pics and not shapes and texts:
            hints.append("纯文字页：没有任何形状/图片 → 至少加线条、色块或图标（图形）")
        out["slides"].append({
            "slide": idx, "total_chars": total_chars, "texts": texts, "pictures": pics,
            "shapes": shapes[:40], "vivid_colors": sorted(vivid), "font_sizes": all_text_sizes, "hints": hints,
        })
    return out


def to_markdown(rep: dict) -> str:
    L = [f"# {rep['file']}  ({rep['slide_size_in'][0]}×{rep['slide_size_in'][1]} in, {len(rep['slides'])} slides)\n"]
    for s in rep["slides"]:
        L.append(f"## Slide {s['slide']} — {s['total_chars']} 字, {len(s['pictures'])} 图, {len(s['shapes'])} 形状")
        L.append(f"- 字号: {s['font_sizes']}  非中性色: {s['vivid_colors']}")
        for t in s["texts"]:
            L.append(f"- 文本[{t['name']}] {t['chars']}字/{t['paragraphs']}段 box={t['box']} 字号={t['sizes']} 色={t['text_colors']}: {t['preview']}")
        for p in s["pictures"]:
            L.append(f"- 图片[{p['name']}] box={p['box']}{' 满版' if p['full_bleed'] else ''}")
        for h in s["hints"]:
            L.append(f"  - ⚠ {h}")
        L.append("")
    return "\n".join(L)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    rep = inspect(sys.argv[1])
    print(json.dumps(rep, ensure_ascii=False, indent=1) if "--json" in sys.argv else to_markdown(rep))
