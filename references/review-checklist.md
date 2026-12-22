# Review checklist (审改模式)

Run `scripts/inspect_pptx.py deck.pptx` (machine hints) and `scripts/render.py deck.pptx out/` (look at the PNGs), then walk each slide through the checklist. Severity: **P0** hurts readability or credibility (fix first) · **P1** clearly amateur · **P2** polish.

## A. 好读 (readability)
- [P0] Text wall: > ~200 字 on a slide, or a paragraph > ~90 字 with no structure. Fix: 拆 → group → 4–10 字 heading per group + ≤ 2 short lines; move the rest to speaker notes.
- [P0] No visible structure: a reader can't tell in 5 seconds how many points there are. Fix: pick the relationship (layouts.md §1) and use its layout.
- [P0] Text over a busy picture with no mask. Fix: gradient mask or semi-transparent block (techniques §1).
- [P1] Font < 12pt for body text in a projected deck (14+ preferred); the title doesn't stand out from the body.
- [P1] Numbers buried in sentences. Fix: pull them out as big figures + a short label.

## B. 四原则
- [P1] 对齐: left edges, tops, and baselines that almost line up. Snap to a shared grid and equal gutters.
- [P1] 对比: everything the same size and weight, or too many sizes (> 4–5). Use a clear scale: title / heading / body / caption.
- [P1] 重复: same-level items styled differently. Same-level items get the same card, icon size, and color.
- [P1] 亲密: a heading equidistant between two blocks; unrelated items packed together. Related items go close, groups go apart.

## C. Color
- [P0] 标红 or rainbow emphasis (several bright hues for list items). Fix: one main color + grey; emphasize by weakening the rest.
- [P1] > 3 hues; loud colors dominate the area; saturation too high for a serious topic. Fix: 辅 > 主 > 点缀, lower S/L.
- [P2] Main color differs between slides.

## D. Visualization
- [P1] Pure-text slide where a layout or diagram fits (流程, 循环, 对比, 层级 …). Name the specific diagram from layouts.md.
- [P1] Relationship mismatch: e.g. a cycle shown as a table, a comparison written as "A VS B" text.
- [P2] Decoration overload: shapes that carry no meaning and compete with the content.

## E. Pictures
- [P1] Stretched or distorted pictures; low-res pictures shown large. Fix: crop to cover, mask, frame, 3D rotate.
- [P1] Several pictures of different sizes scattered around. Fix: uniform size or grid (图片题注列表), waterfall.
- [P2] Hard picture edges on a solid background. Fix: a gradient fade into the background.

- [P0] The user's own result figure was redrawn, or rows, columns, axis or legend were dropped. Fix: put the original back, cropped by panel (`result-figures.md`).
- [P1] Text inside a result figure is under about 7 pt on the slide. Fix: crop and enlarge, or add a zoom slide.
- [P1] Panels missing from the deck without the user being told. Fix: add backup slides or say so.

## F. Deck-level
- [P1] Template leftovers: date placeholder unreadable on the footer bar, page number missing, sample text.
- [P1] Inconsistent title position, size, or fonts across slides. Use theme fonts.
- [P2] Gratuitous animation. Keep morph for 讲到谁强调谁 only.

## Output format for review mode
Per slide, a table: **问题 | 原则 | 改法 (具体到 PowerPoint 操作) | 优先级**. Then a "改后版式" sketch for the worst slides (which layout, what goes where). End with the top 3 changes that give the biggest gain. If the user wants the deck actually fixed, switch to generate mode and rebuild those slides.
