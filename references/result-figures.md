# Result figures: use the user's originals

**Hard rule.** If the user already has a figure of a result, that figure goes in the deck. Do not redraw it as native shapes or a new chart, even with identical numbers, a cleaner look, Chinese labels or an editable chart as the reason. Redrawing drops rows, columns and method checks that reviewers ask about, and the deck stops matching the paper. If you think a panel must be redrawn, ask first and name the panel and the reason. A native chart is fine only when no figure of that result exists.

## 1. Inventory before layout
Look in the project for finished figures (`figures/`, `Fig*.pdf/svg/tiff/png`, combined PDFs) and their legends or README. Open every one. Then write this table before planning slides, with **one row per panel**:

| Panel | Shows | Slide | Main / backup |
|---|---|---|---|
| Fig. 2b | Sensitivity analysis, all rows | 9 | main |

Every panel gets a slide or a stated reason for leaving it out. Secondary panels (negative controls, sensitivity, extra cohorts) go to backup slides after the closing page, each with a note saying which question it answers. Tell the user what was left out.

If the user said not to look at certain earlier decks, that covers the decks and their scripts, not the figures in the figures folder.

## 2. Crop and enlarge, do not shrink
Journal figures use about 6 pt text at 7.2 in wide, so size on the slide decides whether anyone can read them:

`text on slide (pt) = original pt × placed width ÷ width of the cropped region (in)`

- Aim for 9 pt or more. Below about 7 pt the figure is only an overview: follow it with an enlarged slide.
- Crop by panel or by row block. **Never crop away the header row, axis, legend, or footnote that explains a symbol.** When the needed rows are far from the axis, place the header, rows and axis as separate crops at the same scale, touching each other.
- A table-like panel usually takes the full width (about 11.2 in) with the reading cards below. A square panel takes the left half with cards on the right.
- Never stretch. Use the highest-resolution file (TIFF/PNG at 300 dpi or more).

## 3. Guide the eye on top of the original
All of these are native shapes over the untouched picture:
- **Fade** what is not being discussed with a white overlay (`dim_region`, transparency about 0.35). Keep group labels readable.
- **Frame** the one row, column or cell that matters (`highlight_frame`, accent colour, one per slide where possible).
- **Number** row groups beside the figure (`add_badge`) and repeat the numbers on the reading cards.
- **Overview → zoom**: put the same picture on two slides with the same shape name, crop the second, and add `set_morph`.

## 4. Chinese reading cards
The figure keeps its English labels; the cards carry the Chinese. Each card has a heading that states the finding, one large number, and one to three short lines. Use one accent card per slide and grey for weak or negative results. Say what the number is (OR, P, q, H4). Put the figure number and the limits in the source line.

Do not hide unfavourable evidence that is in the figure: competing genes, unstable methods, underpowered nulls, failed controls.

## 5. Checks
- Compare every number typed on a card with the figure's own text (`figure_text(svg)`) or the source table, with assertions in the build script.
- Look at each slide: overlays line up with rows, nothing covers a label, and the picture stays inside its card.
- Recount the panels against the inventory table.

## Kit example
```python
size, texts = figure_text("Fig2.svg")                 # (w, h) in figure units, [(x, y, text), ...]
pic, X, Y = add_fig_crop(s, "Fig2.tiff", 1.3, 1.45, 11.2, units=size, box=(0, 228, size[0], 388), name="图2b原图")
dim_region(s, X, Y, (2.5, 300, 516, 332))              # box = x0, y0, x1, y1 in the same figure units
highlight_frame(s, X, Y, (2.5, 258, 516, 269), color="C0504D")
add_badge(s, 1, 1.03, Y(280), color="3C5881")
```
