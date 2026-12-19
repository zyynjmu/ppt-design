# Color

## Three steps: 选色系 → 定色值 → 调比例

**1. 选色系 (pick a hue family from the topic's associations)**
- 环保/农业/生命 → green · 科技/学术/医疗/冷静 → blue · 党政/喜庆/警示 → red · 可爱/母婴 → pink · 高端 → black and gold. If unsure, picture how design sites (花瓣/站酷/Behance) render the topic and follow the convention. If the user's institution has brand colors (校徽色、院徽色), those win.

**2. 定色值 (tune in HSL)**
- Slides are stared at for minutes, so **lower the brightness and saturation** compared with posters. High S/L reads lively (sports, kids); low S/L reads serious (academic, government, finance). Match the mood of the topic.
- PowerPoint: 设置形状格式 → 颜色 → 其他颜色 → 自定义 → HSL. Eyedropper: 颜色 → 取色器 (pull colors straight from a reference picture or the photo on the slide).

**3. 调比例 (辅 > 主 > 点缀)**
| Role | Share | What it is |
|---|---|---|
| 辅色 aux | ~65–70% | light, quiet background and card tints (near-white, light grey, very light tint of the main hue) |
| 主色 main | ~25–33% | the deck's identity color: title bars, key shapes, icons. **Same main color on every slide.** |
| 点缀色 accent | ~2–5% | one small "rebel" color for the single most important number or word |
Most "臃肿" palettes have too little quiet aux color and too many loud colors. Remove or grey out extra hues. Text: near-black (#1F2329–#333) for body, mid-grey for secondary. Avoid pure #000 on pure #FFF for large areas.

## Palettes in ppt_kit (`PALETTES[name]` → aux / main / accent / dark / text / muted)
`tech_blue`, `academic`, `eco_green`, `gov_red`, `vibrant`, `dark_tech`. Pick by topic, then derive tints by setting alpha on the main color rather than inventing new hues.

## Contrast for comparisons
- Primary vs secondary: the key item gets the main or accent color; the others are grey.
- Equal opposites: two different hues of equal visual weight (classic red-blue clash), both desaturated.

## Emphasis without 标红
Don't mark key words red. Instead: enlarge and bolden the key number, use the main color for it, weaken everything else (grey text, lighter weight), or give the key item a colored block or card behind it.

## Gradients
- **Linear**: direction and progression; masks; flattened into lines or arrows; beams linking data to its explanation.
- **Radial**: light spots, 弥散 backgrounds, spheres, 扩散 logic.
- **Path**: irregular shapes; the spotlight.
- Good gradients are **one hue fading to transparent** (or two close hues). Rainbow gradients and hard two-hue gradients look cheap.
