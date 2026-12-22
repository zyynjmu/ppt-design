# Concept figures: write the prompt, let the user generate, then check and place

The skill does **not** draw or generate cell, tissue or mechanism art itself. It fixes the layout, writes the prompt, and handles the returned image. The user runs the prompt in GPT image2 (the approved look came from it) or Nano Banana 3.

Approved look: `assets/style_reference_flat.png` (made with GPT image2). Flat, quiet, few colours, no outlines. Rejected look: gradient-shaded cells, rim light, highlights, heavy outlines, evenly repeated cells.

## Flow
1. **Fix the layout first.** Only then decide which slots need a picture. Many need none.
2. **Route each slot** (`figure-sourcing.md` §1): real image or the user's data → open vector asset → prompt. Write a prompt only when the first two do not fit.
3. **Write the slot card and prompt** (below). Check the science against the user's text or a cited source first; list anything unconfirmed for the user instead of guessing.
4. **One trial image first.** Give one prompt, the most representative. After the user approves the look, write the rest with the same style block.
5. **Take back the original download**, not a screenshot. Name it `P<页>_<槽位>_v<版本>.png`; never overwrite an earlier version.
6. **Check** with `scripts/figure_intake.py check`, then open the image and compare it with the card line by line.
7. **Vectorise if clean** (`vector`), place it, add labels in PowerPoint, render, and look.

## Slot card (one per picture, in Chinese)
```
### 图槽 P03_L
- 位置与尺寸：左半幅，5.6 × 5.6 英寸，比例 1:1
- 要说明的一句话：
- 处理方式：真实图片 / 现成素材 / 提示词
- 必须画（从内到外）：
- 不能画：
- 颜色对应：内皮 93CCC5；周细胞 D8A257；……
- PPT 里再加：标签、引线、箭头、病变
- 提示词：（代码块，可直接复制）
```
Use a common ratio: 1:1, 4:3, 3:4, 16:9. Pick the nearest to the slot and leave the rest as white space for labels.

## Prompt rules
- **Chinese**, with English in brackets for key terms, so the user can check the science before pasting.
- **One continuous scene = one prompt.** Split only parts reused alone on several slides.
- **One idea per figure.** Leave out every structure the sentence does not need.
- Describe position from inside to outside, and what touches or encloses what. State what must not happen, such as 不进入管腔.
- **At most 5 flat colours**, white included, each tied to one entity. The same entity keeps its colour across the deck. Neighbouring entities need clearly different hues.
- Two touching cells of the same colour trace into one shape. If they must be selected separately, give them two distinct colours.
- No text, numbers, arrows or leader lines in the image. They are added in PowerPoint.
- Optionally tell the user to attach `assets/style_reference_flat.png` with: 「只借鉴参考图的平涂方式和疏密，不要照搬其中的结构」. Never suggest uploading unpublished figures, grant text or patient images.

### Fixed style block (copy unchanged into every prompt)
```text
风格：二维医学教材插图，纯白背景，大块纯色平涂，靠色块区分，轮廓平滑、自然、略不对称。不要描边、渐变、高光、轮廓光、阴影、纹理、立体感，也不要重复排列的相同细胞。
不要文字、数字、箭头、引线、图例、边框和水印。
```

### Tested example: normal inner blood-retinal barrier
The approved image came from this prompt. The junction line was reworded afterwards, because the first version drew the line through the full cell thickness; the new wording has not been generated yet.
```text
画一张正常内血-视网膜屏障（inner BRB）的单根视网膜毛细血管横截面，比例 1:1，截面居中，四周留约 15% 空白。

结构：
- 管腔纯白，不画任何内容。
- 两片长短不同的薄扁内皮细胞（endothelial cells）首尾紧贴，围成完整的单层，没有缺口。
- 两处接缝处内皮厚度保持不变，不要凹口。只在接缝靠近管腔的内侧三分之一处画一小段深青色短线，表示紧密连接（tight junction），短线不要贯穿整个细胞厚度。
- 内皮外侧是一层薄而连续的基底膜（basement membrane），在左下方分成两层，包住一个扁长的周细胞（pericyte）。
- 周细胞在内皮外侧，沿血管壁伸展一小段，不进入管腔，也不围成第二圈。
- 细胞核扁长、偏心，顺着血管壁走向。

颜色只用：白 #FFFFFF、内皮淡青 #93CCC5、周细胞赭黄 #D8A257、基底膜灰蓝 #CAD4E3、细胞核和紧密连接深青 #365D65。

风格：二维医学教材插图，纯白背景，大块纯色平涂，靠色块区分，轮廓平滑、自然、略不对称。不要描边、渐变、高光、轮廓光、阴影、纹理、立体感，也不要重复排列的相同细胞。
不要红细胞、胶质细胞、RPE、脉络膜和任何病变。不要文字、数字、箭头、引线、图例、边框和水印。
```

## Normal and disease pairs
Never ask for the disease version as a separate image: vessel shape changes and reads as pathology. Place the approved normal figure twice, then edit the second copy in PowerPoint: delete or recolour a shape, add leakage dots and arrows. Only when a structure itself must change shape, ask the user to have the image model edit the approved image locally, then overlay both to check nothing else moved.

## Checking a returned image
```bash
python3 <skill dir>/scripts/figure_intake.py check  P03_L_v1.png --slot 5.6x5.6 --palette FFFFFF,93CCC5,D8A257,CAD4E3,365D65
python3 <skill dir>/scripts/figure_intake.py vector P03_L_v1.png --out P03_L_v1.svg --palette FFFFFF,93CCC5,D8A257,CAD4E3,365D65
python3 <skill dir>/scripts/figure_intake.py probe  P03_L_v1.png --palette ... --points 0.165,0.76 0.89,0.40
```
The script measures size, proportion, colours and corners only. **You must look for** wrong layer order, cells in the wrong compartment, gaps at junctions, extra structures, and stray letters. Report problems as: what is wrong, whether PowerPoint can fix it, and the one prompt line to change. Do not send the user back to regenerate for something fixable in PowerPoint.

## Vector or PNG
| Result of `vector` | Do |
|---|---|
| `vector_ok` | `add_svg_shapes()`: one native, editable shape per piece. Compare with the original before use. |
| `keep_png` | `add_pic_fit()` with the full-size PNG. Outlines, gradients or stray colours would trace into fragments. |

Never vectorise real photographs, OCT, angiography, microscopy or pathology.

```python
names = {"93CCC5": "内皮", "D8A257": "周细胞", "CAD4E3": "基底膜", "365D65": "核与连接", "FFFFFF": "管腔"}
fig, at = add_svg_shapes(s, "P03_L_v1.svg", 0.9, 1.6, 5.2, 5.2, names=names, recolor={k: k for k in names})
ax, ay = at(0.165, 0.76)          # figure fractions -> slide inches, same numbers as `probe`
add_line(s, 0.9, 5.4, ax, ay, color="8A9AA3", width_pt=1)
```
Run `probe` on every leader-line endpoint first; each must return that entity's colour. Then zoom into the render to confirm.

vtracer is installed in `~/.cache/ppt-design/venv`. If it is missing, the script prints the install command.
