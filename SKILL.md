---
name: ppt-design
description: >-
  A structured PPT design skill centered on content logic, readability, and clean visual hierarchy. Use it to plan per-slide layouts from raw text, critique an existing .pptx with concrete fixes, or generate a polished, editable .pptx (gradient masks, spotlights, cards, morph). It places the user's own result figures as they are, finds real open-licensed medical images (DR, wAMD, RVO, OIR) and writes ready-to-paste 生图提示词 for concept figures the user generates elsewhere, then checks and places the returned images. Use whenever the user wants to lay out, design, beautify, restructure or critique slides, including 排版, 版式, 美化, 改PPT, 这页怎么做, 做汇报/答辩/申报/述职/路演 PPT, 学术之星/项目申报 slides, 配图, 机制图提示词, "make this look professional", or turning a block of text into a slide, even if they don't say "design". Prefer it over the generic pptx skill when the request is about how slides should look or be structured.
---

# ppt-design

`<skill dir>` below means the directory containing this `SKILL.md` (for example `~/.claude/skills/ppt-design`, `~/.codex/skills/ppt-design`, or `~/.gemini/config/skills/ppt-design`). Use absolute paths to the scripts, since your working directory is usually elsewhere.

Design method: **content logic first, then layout; readability before beauty.** Every slide answers "what relationship does this content have?" before anything is drawn. The rest is technique.

## Core principles (apply in every mode)
1. **逻辑优先**: identify the relationship (并列 / 总分 / 递进 / 循环 / 对比 / 层级 / 包含 / 扩散), then choose its layout. This is the single biggest lever.
2. **好读 > 好看**: a reader should see the structure in about 5 seconds. "Fancy" restyles that still force word-by-word reading have failed.
3. **文案三拆**: long text → short paragraphs → short sentences → keywords. Each point gets a 4–10 字 heading and at most two short lines. Pull numbers out as big figures. Never silently drop facts; move the overflow to speaker notes.
4. **四原则**: 对齐, 对比, 重复, 亲密.
5. **加图形**: don't leave pure text. Even simple lines, frames, or shapes beat aligned paragraphs.
6. **配色**: 辅色 ~70% > 主色 ~25% > 点缀色 ~5%, with lowered saturation. One main color across the deck.
7. **弱化 not 标红**: emphasize by weakening everything else (grey, smaller, spotlight), not by red text.
8. **思路 > 素材**: everything can be built from PowerPoint's basic shapes. Plugins are optional shortcuts.

## Pick the mode
- The user gives text or an outline and asks how to lay it out → **Plan mode**
- The user gives a .pptx (or screenshots) and asks what's wrong or how to improve it → **Review mode**
- The user wants the actual file → **Generate mode** (can follow plan or review)

If unclear, default to Plan mode for ≤ 3 slides of text, and Generate mode when they say 做/生成/出一份.

## References (read as needed)
| File | Read when |
|---|---|
| `references/layouts.md` | Always for plan/generate: relationship → layout recipes with canvas geometry |
| `references/techniques.md` | Writing PowerPoint step-by-step instructions; masks, boolean ops, morph, tables, pictures, plugins |
| `references/color.md` | Choosing or critiquing a palette |
| `references/review-checklist.md` | Review mode |
| `references/result-figures.md` | Whenever the user has result figures (papers, data folders, 组会/答辩 decks): inventory, crop, highlight, reading cards |
| `references/figure-sourcing.md` | Whenever slides need missing clinical images, scientific icons, or mechanism/pathology schematics |
| `references/figure-prompts.md` | Whenever a slot needs a concept or mechanism figure, or the user sends back a generated image: slot card, prompt rules, checks, vectorising |

## Pictures: the user's figures first, then real ones, prompts for the rest
**已有结果图一律用原图。** Before layout, find and open the user's existing figures and map every panel to a slide (`references/result-figures.md`). Crop and enlarge the originals, guide the eye with native overlays, and put the Chinese reading in cards beside them. Never redraw an existing figure without asking first. Prompts are only for concept figures.

Then route the remaining picture slots by **what they need to prove** (`references/figure-sourcing.md`):
- **Empirical evidence** (OCT/OCTA, fundus photo, angiography, flat mounts, microscopy, pathology, plots; e.g. DR, wAMD, RVO, OIR backgrounds): the user's own original figures, or real open-licensed images via `scripts/fetch_assets.py wikimedia|figs|epmc|iconify`. **Never** generate or alter with AI. Visually verify disease/modality match, baked-in marks, resolution, and de-identification after download; keep credits in `sources.json` / speaker notes.
- **Mechanisms / concept art**: **do not draw or generate cells or tissue yourself.** Use open vector assets, or write a slot card with a complete Chinese prompt for the user to run in GPT image2 or Nano Banana 3 (`references/figure-prompts.md`). Approved look: flat, few colours, no outlines, see `assets/style_reference_flat.png`. Send one trial prompt before the rest.
- **When the image comes back**: run `scripts/figure_intake.py check`, look at the anatomy yourself, then `vector`. Clean flat art goes in as native shapes with `add_svg_shapes`; anything else stays a PNG with `add_pic_fit`. All labels, leader lines, arrows and `⊣` marks are native PPT objects. Disease versions edit a copy of the same base.
- **One-line confirmation gate**: before writing the prompt for a mechanism schematic whose scientific details aren't already in the user's text, confirm only `模型/区室` · `实体` · `关系与线型(实线=公认/虚线=假说)` · `语境`; never fabricate doses, times, or numeric values. Save a companion `figure_manifest.json` and check it with `verify_manifest()`.
- **No-key portability**: works with zero API keys. Never invoke paid upload/reconstruction services without explicit user approval.

## Plan mode
Output per slide, in Chinese unless the user writes otherwise:

```
### 第N页：<页面标题>
- 内容逻辑：<relationship> — <one-line why>
- 文案提炼：<the distilled headings + short lines, ready to paste>
- 版式：<named layout from layouts.md> — <where each block goes, roughly in thirds or columns>
- 配色：<palette: aux / main / accent hex, and what gets the accent>
- 配图：<none, or each slot: position and size · what it shows · 用户原图(图号+小图) / 真实图片 / 现成素材 / 提示词> (slot card and prompt per `figure-prompts.md`)
- 做法 (PowerPoint)：numbered steps, menu paths in Chinese UI terms (形状格式 → 合并形状 → 拆分 …); give a plugin shortcut only as an optional extra
- 参考原理：<e.g. 逻辑优先 / 弱化思维 / 配色比例>
```
Give **one** recommended layout per slide (optionally one alternative in a line), not a survey. Keep the distilled copy faithful to the source facts. Flag anything you had to cut.

## Review mode
1. `python3 <skill dir>/scripts/inspect_pptx.py deck.pptx` prints per-slide hints (text walls, 标红, too many colors or sizes, unmasked text-on-picture, misalignment).
2. `python3 <skill dir>/scripts/render.py deck.pptx /tmp/review_png` renders the slides, then look at every PNG. Machine hints miss visual problems, and some flagged items are intentional.
3. Walk `references/review-checklist.md`. Report per slide as **问题 | 原则/出处 | 改法 (具体操作) | 优先级 P0/P1/P2**, then a short "改后版式" sketch for the worst slides and the top-3 highest-impact changes.
4. Offer to rebuild the worst slides (Generate mode). If you rebuild, save as a new file; never overwrite the user's original.

## Generate mode
Use `scripts/ppt_kit.py` (python-pptx + XML helpers). The generic pptx/pptxgenjs path can't do gradient transparency, which this style depends on.

```python
import sys; sys.path.insert(0, "<this skill dir>/scripts")
from ppt_kit import *          # new_deck, blank_slide, add_rect, add_shape, add_text, add_line,
                               # add_picture_cover, add_pic_fit, add_svg_shapes, add_arrow, add_callout, verify_manifest,
                               # add_fig_crop, figure_text, dim_region, highlight_frame, add_badge,
                               # set_gradient, gradient_mask, spotlight, move_spotlight,
                               # set_line, soft_shadow, set_morph, set_fade, name_shape, render, PALETTES, SHAPES, W, H
P = PALETTES["academic"]
prs = new_deck(); s = blank_slide(prs, bg=P["aux"])
card = add_rect(s, 0.8, 1.9, 3.6, 4.6, fill="FFFFFF", radius=0.06); soft_shadow(card)
add_text(s, [[("研究成果", {"size": 28, "bold": True, "color": P["main"]})]], 0.8, 0.5, 8, 0.8)
prs.save(out); render(out, preview_dir)
```
Units are inches (canvas 13.333 × 7.5) and pt. Colors are hex without `#`. Transparency is 0 = opaque, 1 = fully transparent. `python scripts/ppt_kit.py` without args isn't a CLI; read its docstrings for parameters.

Workflow:
1. List the user's existing figures and make the panel → slide table (`result-figures.md`). Then plan each slide (relationship → layout from layouts.md, distilled copy, palette). Write the build script to a file so it can be re-run. Where a concept figure is still to come, leave a light placeholder box with the slot name (such as `P03_L`) and deliver the prompt with the deck.
2. Build. Habits that make the result look designed rather than generated:
   - A consistent title zone (same position and size every slide). Body text 14–18pt, headings 20–28pt, key numbers 40pt+.
   - White or very light cards on a light aux background, `soft_shadow`, radius ~0.06. Equal gutters, shared left edges.
   - Main color for structure, accent for one thing per slide, grey for secondary text.
   - Pictures: `add_picture_cover` + `gradient_mask` whenever text overlaps them.
   - Gradients fade one hue to transparent (chevrons, beams, axis lines), not hue-to-hue.
   - **Layout detail is part of the job even when the figures are ready-made.** Before building, reread `layouts.md` and `techniques.md`. A content deck should normally show: one-hue gradients on large solid blocks and chevrons, a thin gradient bar or accent border on cards, single-colour icons where they name a category, fading of what is not being discussed, and one morph where a zoom or focus shift helps. Restraint still applies: one accent per slide.
   - With a user template: keep its title and footer, but check the date and page-number placeholders in the render and fix or remove unreadable ones.
   - For 讲到谁强调谁: duplicate the slide, `move_spotlight`/move the highlight block, `set_morph`.
3. Render and **look at every PNG**. Check for overflow (CJK text needs ~1.05 × size pt per character of width), overlap, misalignment, and contrast. For result figures also check that overlays line up with the rows and that no panel, axis or legend was lost. Fix and re-render, aiming for at least one fix pass.
4. Optionally validate with the pptx skill's `scripts/office/validate.py` if available.
5. Deliver the .pptx path, the preview PNGs, and a short **手工精修清单**: things python-pptx can't do that would lift the deck (boolean ops, 减号排图, SmartArt conversion, cut-out 破格 pictures, plugin effects), each with its PowerPoint path.

Preview caveats (LibreOffice render): morph shows as static slides; gradient-line transparency isn't shown; fonts may differ slightly from PowerPoint. CJK fonts are loaded into the render profile automatically. The deck uses PingFang SC on macOS and Microsoft YaHei elsewhere; override with env `PPT_FONT`.

## Tone
The user is learning this method. Briefly name the principle behind each recommendation (e.g. "总分关系 → 拦腰型") so the advice teaches as well as fixes. Don't pad with generic design advice that isn't grounded in these principles.
