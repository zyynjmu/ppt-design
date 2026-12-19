# PowerPoint techniques (hand-build steps + python-pptx equivalents)

For each technique, this file gives the **PowerPoint path** to tell the user in plan or review mode, and the **ppt_kit equivalent** for generate mode, when one exists. "手工" means python-pptx can't do it, so it goes into the delivered "manual finishing steps" list.

## Contents
1. Masks and gradients · 2. Spotlight / 弱化 · 3. Boolean ops (合并形状) · 4. Lines and arrows
5. Text transform (减号排图) · 6. SmartArt · 7. Tables · 8. Pie/doughnut as shapes · 9. Images
10. 中式 · 11. Morph (平滑) and animation · 12. Plugins · 13. Software principles

---

## 1. Masks and gradients
A mask is just a gradient shape: **hide what you don't want, show what you do**.
- **Linear mask (文字压图 / 左文右图)**: rectangle the size of the picture → 渐变填充 → all stops the same color → one end transparency 100% → drag the stops so the subject shows. 
  `gradient_mask(s, x,y,w,h, color, "l2r", start_alpha=0, end_alpha=1, mid=(0.55, 0.15))`
- **Picture too short or too narrow**: add a gradient shape at the picture edge (transparent→solid) and **eyedrop the color from the picture**, so the image fades into the solid color and the title sits on the solid part.
- **Panel with an empty corner**: give the panel a left→right transparent gradient and slip a picture underneath.
- **Plain semi-transparent block**: `add_rect(..., fill=dark, transparency=0.35)`. Use it when the subject doesn't need to show.
- **Linear gradient expresses direction**: flatten a gradient rect into a "line" and add a small triangle to get a progression arrow. A gradient trapezoid used as a **light beam** links a data point to its explanation (`add_shape("trapezoid")` + `set_gradient`, both ends alpha 1, middle ~0.6, rotated).
- **Radial (射线)**: a circle with a center radial gradient whose outer stop is transparent gives a light spot (内实外虚). Stacking several gives a 弥散 background (`set_gradient(..., kind="radial")`). Swapping the stops (内虚外实) gives a ring or sphere for tech themes. Concentric radial circles express 扩散.
- **Path (路径)**: follows the shape outline and only radiates from the center. Use it for gradients on **irregular shapes**, and for the spotlight.

## 2. Spotlight / 弱化
- "Weaken everything first, then emphasize the one." Ellipse → 渐变 → type **路径** → keep 2–3 stops, black, adjust the transparency → cover the picture. The center is clear and the edges are dark.
  `spotlight(s, cx, cy, radius, dark="000000", edge_alpha=0.3)` gives a full-slide radial overlay named `!!spotlight`.
- **讲到谁强调谁**: duplicate the slide, move the spotlight (or highlight block, or brace tip) to the next item on each copy, then set **平滑** from slide 2 onward. In ppt_kit: `move_spotlight` + `set_morph`.
- **Table row or column emphasis**: simplify the whole table (remove borders and fills, grey text), then add one colored rounded frame around the key row. Moving it across slides with morph gives a carousel.

## 3. Boolean ops 合并形状 — 手工 in generate mode
Select ≥ 2 shapes → 形状格式 → 合并形状 → 结合 / 组合 / 拆分 / 相交 / 剪除.
- **Selection order matters**. For 剪除, select the shape to **keep** first. To crop a picture to a shape, select the **picture first**, then the shape, then 相交.
- 结合 examples: thin rect + right triangle gives a one-sided arrow. Rect + 4 braces gives a 国风 frame. Two fat rounded rects, one rotated 90°, give a 梅花 frame. Pentagon arrow + triangle gives a page-sized arrow. Round-top rects + triangle give a rising staircase.
- 拆分 examples: three thin rects over a triangle give a 三角模型一拆三 (then round the corners with 英豪 圆角). Four rounded rects + a circle give a **four-quadrant** chart (PEST/SWOT). A big rect with thin dividing rects gives equal **cards**. A big rect with slanted strips gives a multi-person portrait page.
- 剪除: big rounded rect minus a smaller one gives a hollow ring. Circles cutting rects' top or bottom halves give curved display stands.
- Generate-mode approximation: build visually equivalent layouts from separate shapes (e.g. 4 quadrant shapes = 4 `round` rects + a center circle on top in background color). Only list a true boolean op as a manual step when the look depends on it.

## 4. Lines and arrows
- **Chevron flow**: V形箭头, gradient with the left stop at 100% transparency, overlapped in a row. Flattened, it becomes a timeline. `add_shape("chevron")` + `set_gradient`.
- **Gradient axis line**: line → 渐变线 → one end 100% transparent. `set_line(gradient=...)`. LibreOffice preview won't show line alpha, but PowerPoint does.
- **Thick-arc cycle**: arc line, very thick, **线端=圆**, gradient. Copy and rotate the segments to form a ring.
- **Arc tool**: rounded rect with corners maxed → 编辑顶点 → 开放路径 → delete vertices.
- **任意多边形**: Shift locks lines to 0/45/90°. Esc ends the shape. Closing the path makes a fill. Bent or snake axes are made with 英豪 圆角. A guide line from picture to text is a vertical + 45° segment with a gradient line.
- **Rough "torn paper"**: freehand jagged closed shape + shadow (古风).
- **手杖形箭头** for very long progressions. 弧形箭头 ×2 for a two-item cycle.
- Picture with a natural axis (road, skyline, mountain ridge): place nodes along it and trace it with a thin line.

## 5. Text transform: 减号排图 — 手工
Text box with N × `-` → 形状格式 → 文本效果 → 转换 → 朝鲜鼓 / 波形 / 梯形 / 正方形 / 层叠 → adjust character spacing (sets the gaps) and the yellow handle (sets the curvature) → select it together with any rectangle → 拆分. The dashes become shapes; fill each with a picture. This gives a curved gallery whose picture count matches the dash count.
- 拱形 with width = height gives circular text (ring labels on cycle charts).
- 正方形 lets you stretch a font's height and width. 层叠 or 梯形 makes text lie on a road's perspective.

## 6. SmartArt
Insert → pick the closest SmartArt → right-click **取消组合 ×2** (it becomes plain shapes) → delete extras, 更改形状, gradient, text.
- Text box with Tab levels → right-click → **转换为 SmartArt** → org chart. Change rects to rounded and lines to curved. Set the layout to horizontal first if wide.
- Picture layouts: 图片题注列表 makes multiple pictures a uniform size. 六边形群集 / 交替六边形 give a picture wall or logo wall.
- Generate mode: python-pptx can't author SmartArt. Draw the shapes directly instead.

## 7. Tables
- **Cover**: 7×5 or 8×5 table full-bleed → cells → 图片或纹理填充 → 剪贴板 → **将图片平铺为纹理** → merge some cells, fill them with a color eyedropped from the picture, put the title there.
- **Gradient strip**: a 1-row × N-col table over the left half of a picture, same color, transparency increasing cell by cell, text on top.
- **Gantt**: header = time points, one row per stage, merge cells across each stage's span and give them a gradient fill, keep only thick inner horizontal borders.
- **Logo wall**: checkerboard cell fills + **棋盘** transition. Table → 选择性粘贴 增强型图元文件 → 取消组合 ×2 gives a shape matrix.
- Generate mode: python-pptx tables work for data and Gantt charts (cell fills and merges are fine). For the picture-tiled cover, place a picture grid made of rects instead.

## 8. Pie / doughnut as shapes
Insert a pie or doughnut chart → copy → 选择性粘贴 as picture or shape → it can now be edited like shapes. Typical uses: a 1-with-4 summary diagram (pie at the bottom + center circle); two doughnuts stacked as inner and outer rings; one sector enlarged for emphasis; manual rose chart; pictures filled into sectors; rotating with morph for a wheel effect.
- Generate mode: draw sectors with `add_shape("arc_block")`/`donut` or a real chart via python-pptx `add_chart` (doughnut). Keep the colors to 主色 tints.

## 9. Images
- **Ugly or blurry photo**: 遮 (mask so only the key part shows) · 裁 (crop, or crop to a shape with 相交) · 装 (uniform frames, a curved gallery, a hexagon wall) · 框 (white Polaroid border with handwritten caption) · 三维旋转 (perspective).
- **Multiple pictures**: full-screen equal split (OKPlus) · waterfall (uniform size, staggered) · 3D rotation / 屏风 · "lying down" perspective · 减号 gallery.
- **破格 / 裸眼3D**: the original cropped to a trapezoid as the floor, with a cut-out subject on top that breaks the frame. 图文穿插: text sits between the original and the cut-out subject (手工: needs a cut-out PNG).
- **Mockups (样机)**: put screenshots inside a laptop or phone frame.
- Generate mode: `add_picture_cover` (center-crop to fill the box) + `gradient_mask`. Keep pictures relevant; never stretch them.

## 10. 中式 style
Calligraphy font for the title and big numbers, with a plain 黑体 subtitle (font contrast). Low-opacity cloud or 回纹 texture in empty areas. Ink splash accents, Chinese borders (brace frame or 梅花 frame from §3), torn-paper shapes, muted red/ink/rice-paper palette.

## 11. Morph (平滑) and animation
- Morph recipe: duplicate the slide, change position, size, or rotation of the **same** objects, then set 平滑 on slide 2 onward. Objects pair up by name, so a `!!name` prefix forces the pairing. `set_morph(slide, 1.0)` + `name_shape`.
- Uses: 讲到谁强调谁, carousel highlight, waterfall re-arrangement of pictures, wheel rotation.
- Animation ("演员与舞台"): every element needs an entrance and an exit. Overlap the steps (with-previous + delay). Prefer in-place fade or zoom. Use anticipation (grow before shrinking). Add scale, opacity, or rotation during entry and exit. Animation is the last 5%; polish content first.
- LibreOffice preview shows morph slides as static frames, which is normal.

## 12. Plugins — Windows PowerPoint add-ins, always optional
| Need | Plugin path | Without a plugin |
|---|---|---|
| N-segment cycle ring | OKPlus → 便捷增强 → Plus神框 → 燕尾圆环 `N,0.2` | N chevrons/arc_blocks around a circle |
| Pie split, shape grid | Plus神框 → 饼形分割 / 图形分割 | SmartArt, or a manual 拆分 |
| Mini charts / ring axis | OKPlus 小图表 (柱/条/圆环/玫瑰, 直线轴, 环轨) | Shapes sized by hand |
| Multi-picture layouts | OKPlus 图形处理: 全屏等分, 奇偶交替, 弧形墙, 幻影3D | Grid + 3D rotation |
| Batch tidy | OKPlus 便捷增强: 裁 / 选 / 大 / 圆 / 齐 | Align/distribute; size boxes |
| Frosted glass | OKPlus 毛玻璃 | Semi-transparent white block |
| Round sharp corners; line→shape | 英豪 LvyhTools 圆角工具 / 线条拓展 | Edit points |
| Split one text box into many | OneKey Lite 拆合文本 | Separate text boxes |
Mention a plugin only as a shortcut, and give the no-plugin route too. The user may be on Mac or WPS, where these add-ins don't exist.

## 13. Software principles — useful when explaining *why* a step works
空间 (layers: everything is stacking; use the selection pane) · 标记 (menus appear only after selection; use **theme colors and theme fonts** so one-click recolor works; the master puts the same element on every slide) · 数量 (align 1 = relative to the slide, ≥ 2 = relative to each other; distribute needs ≥ 3; merge shapes needs ≥ 2) · 属性 (a text box is both a shape and text; SmartArt is a group, so ungroup it before boolean ops).
