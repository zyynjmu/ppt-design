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
│   └── review-checklist.md       # 审改检查清单
├── scripts/
│   ├── ppt_kit.py                # python-pptx + OOXML 绘图/渐变/渲染工具库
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

---

## 下载与安装

### 方式一：直接下载压缩包（无需 Git）
前往 [Releases 页面](https://github.com/zyynjmu/ppt-design/releases/latest) 下载 `ppt-design-v1.0.0.zip`，解压出 `ppt-design` 文件夹，放到对应工具的 skills 目录：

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
```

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
