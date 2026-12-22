# ppt-design Skill

一套面向 **Claude Code / Codex / Antigravity** 的结构化 PPT 设计 Skill，核心思路是：**先理清内容逻辑，再定版式；先好读，再好看。**

它支持三种工作模式：
1. **Plan（版式规划）**：把一段原始文稿拆解为逐页方案（内容逻辑 → 文案三拆 → 推荐版式 → 配色 → PowerPoint 中文菜单实操步骤）。
2. **Review（审查诊断）**：用 `inspect_pptx.py` 扫描 `.pptx`（文字墙、标红强调、色彩过多、字号过小、无蒙版压图、左边缘不齐），配合 `render.py` 逐页渲染看图，按 P0/P1/P2 输出可落地的修改意见。
3. **Generate（代码生成）**：基于 `scripts/ppt_kit.py`（`python-pptx` + OOXML 增强）直接生成可编辑的 16:9 `.pptx`，支持**带透明度的线性/射线渐变蒙版、聚光灯、圆角卡片、柔和阴影、平滑（Morph）切换与封面比例裁剪**。


---

## 目录结构

```text
ppt-design/
├── SKILL.md                      # Skill 主说明（3 种模式与核心原则）
├── references/
│   ├── layouts.md                # 逻辑关系 → 版式配方与 16:9 画布几何
│   ├── color.md                  # 配色三步法、内置色板与弱化强调
│   ├── techniques.md             # 蒙版、布尔运算、平滑切换等 PPT 实操
│   ├── review-checklist.md       # 审改检查清单
│   ├── result-figures.md         # 已有结果图：清点、裁切放大、淡化高亮、中文解读卡片 (v1.3)
│   ├── figure-sourcing.md        # 科研配图分流、开源图片检索与确认协议
│   └── figure-prompts.md         # 概念图：图槽卡、生图提示词、回图检查与转矢量 (v1.3)
├── assets/
│   └── style_reference_flat.png  # 概念图的平涂风格参考
├── scripts/
│   ├── ppt_kit.py                # python-pptx + OOXML 绘图/渐变/等比置图/标注箭头/清单校验
│   ├── fetch_assets.py           # 免 Key 开源科研图与图标检索 (Wikimedia / Europe PMC / 文献图注 / Iconify)
│   ├── figure_intake.py          # 检查生成的概念图，并转成矢量
│   ├── inspect_pptx.py           # 逐页结构与设计问题启发式检查
│   └── render.py                 # LibreOffice 渲染为 PNG 预览图
├── requirements.txt
├── LICENSE
└── README.md
```

---

## 环境依赖

- **Python 3.9+**
- Python 包：
  ```bash
  pip install -r requirements.txt
  ```
  包含：`python-pptx`、`Pillow`、`lxml`（若系统未安装 `pdftoppm`，可选装 `PyMuPDF` 作为渲染回退）。
- **视觉预览渲染（可选，但推荐）**：
  - 安装 [LibreOffice](https://www.libreoffice.org/)（命令行可执行 `soffice`）
  - 推荐同时安装 `poppler`（macOS：`brew install poppler`）提供 `pdftoppm`
- **概念图转矢量（可选）**：`figure_intake.py vector` 需要 `vtracer`，未安装时脚本会给出安装命令

---

## 下载与安装

### 方式一：直接下载压缩包（无需 Git）
前往 [Releases 页面](https://github.com/zyynjmu/ppt-design/releases/latest) 下载最新版本压缩包（如 `ppt-design-v1.3.0.zip`），解压出 `ppt-design` 文件夹，放到对应工具的 skills 目录：

| 工具 | 技能目录 |
|---|---|
| **Claude Code** | `~/.claude/skills/ppt-design` |
| **Codex** | `~/.codex/skills/ppt-design` |
| **Antigravity** | `~/.gemini/config/skills/ppt-design` |

### 方式二：Git 克隆（推荐，方便后续更新）

```bash
# 安装到 Claude Code
git clone https://github.com/zyynjmu/ppt-design.git ~/.claude/skills/ppt-design

# 如果同时使用 Codex / Antigravity，建议用软链接共用同一份
ln -s ~/.claude/skills/ppt-design ~/.codex/skills/ppt-design
ln -s ~/.claude/skills/ppt-design ~/.gemini/config/skills/ppt-design
```

> 仅使用 Codex 或 Antigravity 时，直接 `git clone` 到对应的 `~/.codex/skills/ppt-design` 或 `~/.gemini/config/skills/ppt-design` 即可。

---

## 快速使用示例

安装后重启或开启新会话，直接用自然语言调用即可：

- **版式规划**：`用 ppt-design 帮我规划下面这段答辩内容，应该拆成几页、怎么排版，先给方案。`
- **审改诊断**：`用 ppt-design 审一下这份汇报.pptx，给我指出问题和优先级。`
- **生成成品**：`用 ppt-design 把这份大纲做成一份 16:9 学术答辩 PPT，导出预览图检查。`

也可以直接命令行调用辅助脚本：

```bash
# 检查 PPT 结构与潜在排版问题
python3 ~/.claude/skills/ppt-design/scripts/inspect_pptx.py your_deck.pptx

# 渲染全部页面为 PNG 预览（默认 80 dpi）
python3 ~/.claude/skills/ppt-design/scripts/render.py your_deck.pptx ./preview 110

# 免 Key 检索开源临床图 / 开放获取文献 / 单色矢量图标
python3 ~/.claude/skills/ppt-design/scripts/fetch_assets.py wikimedia "retinal vein occlusion" --limit 5 --download ./fetched
python3 ~/.claude/skills/ppt-design/scripts/fetch_assets.py epmc "branch retinal vein occlusion OCTA" --limit 5
python3 ~/.claude/skills/ppt-design/scripts/fetch_assets.py iconify search "eye" --limit 8
```

---

## v1.3.0 更新说明

- **已有结果图一律用原图**（`references/result-figures.md`）：先清点每个小图并安排到页面，再裁切放大，用淡化、加框、编号引导视线，旁边配中文解读卡片。有原图就不重画，要重画必须先问用户。
- **概念图改为写提示词**（`references/figure-prompts.md`）：Skill 不再自己画细胞和机制图，而是定好版式，写出可直接粘贴到 GPT image2 或 Nano Banana 的提示词；回图后用 `scripts/figure_intake.py` 检查并转成矢量。
- `scripts/fetch_assets.py` 新增 `figs` / `figs-get`：按图注检索开放获取论文里的真实图片。
- `scripts/ppt_kit.py` 向后兼容新增：`add_fig_crop()`、`figure_text()`、`dim_region()`、`highlight_frame()`、`add_badge()`、`add_svg_shapes()`。
- 制作流程写明排版细节要求（渐变、图标、淡化、平滑切换）和模版页脚检查。
- v1.2 为内部版本，未单独发布，其内容已包含在本版。

## v1.1.0 更新说明

- 新增 `references/figure-sourcing.md`：**按证据用途分流**科研配图（真实临床实图 / 精准通路 / 混合路线机制总图 / 矢量元件 / 封面氛围），包含一句话确认协议、实/虚线证据等级规范与质检门禁。
- 新增 `scripts/fetch_assets.py`：仅用标准库、无需 API Key，支持 Wikimedia Commons（CC/公共域过滤 + 自动生成 `sources.json`）、Europe PMC Open Access 和 Iconify 图标检索。
- `scripts/ppt_kit.py` 向后兼容新增：`add_pic_fit()`（等比完整置图 + 自动 EXIF 旋正）、`add_arrow()`（单向/双向/抑制 `⊣`/虚线）、`add_callout()`（原生导引线与锚点标注）、`verify_manifest()`（校验机制图关系清单）。
- **历史存档与回退**：`v1.0.0` 已永久保留在分支 [`archive/v1.0.0`](https://github.com/zyynjmu/ppt-design/tree/archive/v1.0.0) 与 [Release v1.0.0](https://github.com/zyynjmu/ppt-design/releases/tag/v1.0.0)，随时可一键回退。

在生成脚本中使用 `ppt_kit.py`：

```python
import sys
sys.path.insert(0, "/path/to/ppt-design/scripts")
from ppt_kit import *

P = PALETTES["academic"]
prs = new_deck()
s = blank_slide(prs, bg=P["aux"])
card = add_rect(s, 0.8, 1.9, 3.6, 4.6, fill="FFFFFF", radius=0.06)
soft_shadow(card)
add_text(s, [[("研究成果", {"size": 28, "bold": True, "color": P["main"]})]], 0.8, 0.5, 8, 0.8)
prs.save("out.pptx")
render("out.pptx", "preview")
```

### 字体与预览提示
- macOS 默认使用 `PingFang SC`，Windows/Linux 默认使用 `Microsoft YaHei`；可通过环境变量 `PPT_FONT` 指定（例如 `PPT_FONT="Microsoft YaHei" python3 build.py`）。
- 在 macOS 上用 LibreOffice 渲染含微软雅黑/宋体/黑体/楷体的 PPT 时，`ppt_kit.render()` 会自动在临时配置里加载系统中文字体并映射到同类字体。
- **预览局限**：LibreOffice 静态渲染无法播放「平滑（Morph）」动画，渐变线条透明度与个别字体度量可能与 PowerPoint 实机略有差异。

---

## 许可

本项目采用 [MIT License](./LICENSE)。
