# Layout cookbook: 逻辑关系 → 版式/图表

Every page starts from **what relationship the content has**, then picks a layout. Each recipe gives:
**when** · **PowerPoint 做法** (for plan mode, so the user can build it by hand) · **geometry** (16:9 canvas
13.333 × 7.5 in, for generate mode with `ppt_kit`).

Canvas conventions used below: outer margin 0.6–0.8 in; title zone y 0.45–1.3; content zone y 1.6–6.9;
gutters 0.3–0.4 in. Cards use `radius≈0.06–0.1`, white fill on a light 辅色 background + `soft_shadow`.

## Contents
1. Identify the relationship
2. 并列 · 3. 总分 · 4. 递进/时间 · 5. 循环 · 6. 对比 · 7. 层级 · 8. 包含/集合 · 9. 扩散/关联
10. Few-words pages (字少) · 11. Pick by paragraph count · 12. Five base layouts quick ref

---

## 1. Identify the relationship
Read the text, then ask: are these items **peers** (并列)? Is there **one summary + several points** (总分)?
Is there **order/time/cause** (递进)? Does the last step **feed back** into the first (循环)? Are two or more
things being **compared** (对比)? Are there **levels/ranks** (层级)? Is something **inside** something (包含)?
Signal words: 首先/其次/最终/阶段/年份 → 递进; 闭环/循环/迭代/飞轮 → 循环; vs/相比/优势/差异/传统 vs 新 → 对比;
包括/分为/由…组成 → 总分; 基础层/核心层/顶层/金字塔 → 层级. A slide can mix (e.g. 总分 whose points are 递进) —
choose the layout for the **top-level** relation, use small graphics for the inner one.

Before laying out: **拆** the text (长文→短文→短句→关键词). Each point = a 4–10 字 heading +
≤ 2 short lines. Pull numbers out as big figures.

---

## 2. 并列 (peers)
- **卡片型** (default, 3–6 points). 做法: 插入 N 个圆角矩形组成一行或矩阵, 放标题+短句+图标.
  Geometry, N=3: cards x = 0.8 + i·4.0, y 1.9, w 3.6, h 4.6. N=4: x = 0.7 + i·3.05, w 2.8. N=6: 3×2 grid, w 3.8, h 2.3.
- **分割型** (2–3 points, more 文字): 用矩形把整页切成 2–3 块(一深一浅), 每块再拆分提炼.
  Geometry: columns x = i·W/N, full height; text inset 0.6.
- **三角形分布** (exactly 3): 文案沿三角形三个顶点放.
- **环绕型** (5+ peers): 大圆在中, 分点环绕. (see 总分).

## 3. 总分 (one summary + points)
- **拦腰型**: 一条横向色带装总述 (一句结论), 下方放分点卡片; 色带右侧放图片 + 从左到右渐变蒙版.
  Geometry: band y 1.5–3.3 full width, `gradient_mask` over right 45% of band; cards below y 3.7–6.9.
- **环绕型**: 中心圆装总述, 分点环绕四周 (或只放一侧/上半环).
  Geometry: center circle d 2.6 at (6.67, 4.1); points on a circle r≈3.0 around it; for half-ring move center to y 6.5.
- **扇形**: 圆放页面底部中央, 用几根线条把上方分成 N 个扇区放分点.
  Geometry: circle d 3.2 centered (6.67, 7.3) (half off-page); rays from that point; points at angle 180·(i+0.5)/N.
- **卡片环绕**: 中间一张大卡装总述, 四周小卡装分点.
- **饼图/圆环切割**: 圆环用 饼形分割 切 N 段 (OKPlus), 文字掰弯贴环, 总标题在中.

## 4. 递进 / 时间 / 流程
- **箭头/V形 串联**: V形箭头 设从左到右渐变(左端透明) 横向重叠; 箭头里放阶段名, 下方放内容.
  Geometry: chevrons y 2.0 h 0.9, w ≈ (W−1.6)/N + 0.25 overlap; text columns under each.
- **卡片 + 半透明渐变 + 箭头/细线**: 并列排开卡片, 用一根箭头或渐变线把它们串起来 — 动线比曲折时间轴顺.
- **蛇形/弯折轴线** (many nodes): 线条拐弯, 上下都能放内容. 任意多边形+英豪圆角.
- **上升曲线/阶梯**: 圆顶角矩形+三角形拼阶梯, 或上升曲线箭头, 表达增长.
- **图片自带轴线** (天际线/公路/山脉): 内容沿图中轴线分布.
- **大括号+矩形 时间轴**:
- **甘特图** (项目进度): 表格合并单元格做时间条.

## 5. 循环
- **燕尾圆环** (OKPlus 燕尾圆环 `N,0.3`) / 粗弧线(线端=圆, 渐变线) 拼环 / 环形箭头拼环. 小标题文字掰弯贴环.
  Geometry (manual, no plugin): N `arc_block` or `circular_arrow` segments around (6.67, 4.1) r 2.0; or N chevrons rotated.
- **SmartArt 基本循环/文本循环** → 取消组合两次 → 改圆形 → 上色.
- **三角循环**: 三角形三顶点放分点 + 箭头.
- Two-item cycle: 两段弧形箭头组成一个圆.

## 6. 对比
- **有主次**: 重点项用主色/鲜明色, 陪衬项黑白灰.
- **同等重要/对立**: 两种不同色相但同样显眼的颜色 (经典红蓝撞色).
- **中心分割**: 小标题/对比维度放页面中轴, 两侧对称排内容. 多层级对比、数据对比最好用.
  Geometry: center column x 5.67–7.67 holds dimension labels; left/right blocks x 0.7–5.4 / 7.9–12.6.
- **斜切双卡**: 一胖一瘦两个圆角矩形, 瘦的居中倾斜, 拆分后删瘦的 → 左右两张斜切卡, 中间 VS.
  (Generate: two `parallelogram`s or rects + a rotated thin gap; or simply two cards + a VS circle.)
- **双维对比图**: 两个要点放两个圆, 圆两侧各一个透明渐变胶囊放文案.
- **多项目多维度**: 提取维度做行, 每个对比项一列卡片; 高亮项垫彩色色块; 复制多页移色块 + 平滑 = 轮播.

## 7. 层级
- **金字塔**: 菱形/梯形/三角形拆分 + 透明渐变; 立体版=拆分三角形与菱形/椭圆/梯形拼接. 倒置=漏斗.
  Geometry: N trapezoids stacked, widths shrinking 1.4 in per level, top is a triangle; text to the right of each level.
- **立体架构图**: 梯形或压扁的椭圆, 设从上到下透明渐变, 纵向重叠.
- **组织/树状架构**: 文本框 Tab 分级 → 转换为 SmartArt 组织结构图 → 圆角矩形+曲线.
- **大厂风圆形架构**: 圆角拉满再三维旋转.

## 8. 包含 / 集合
- 嵌套圆或圆角矩形 (深浅同色系, 同心), 或半透明圆重叠成维恩图. 剪掉一半也不影响逻辑.

## 9. 扩散 / 关联
- **扩散**: 大小不一的同心圆 + 射线渐变 (内实外虚); 放大到页面一侧 = 单侧扩散.
- **关联两块内容**: 渐变梯形「光束」从被注释的数据射向解释区, 比箭头更显眼.
- **强调两点关联/一带多**: 大括号+矩形, 尖角指向.

---

## 10. Few-words pages (字少: 封面、金句、过渡页) — 「颜值不够, 图片来凑」
- 全图 + 渐变蒙版 + 大标题 (封面/目录). Geometry: full-bleed picture, `gradient_mask(0,0,7.5,7.5, dark, "l2r", 0, 1, mid=(0.55,0.15))`, title x 0.8 y 2.6.
- 书法字拆成多个文本框错落排版, 放在留白多的背景图上.
- 图文穿插: 文字夹在原图和抠出的主体之间.
- 文字模块化: 有几点就几个模块形状.
- 表格封面: 7×5/8×5 表格平铺图片, 合并部分单元格填色放标题.

## 11. Pick by paragraph count
| 段落数 | 首选 |
|---|---|
| 1 | 提炼标题 + 分点 + 图片破格 |
| 2 并列/对比 | 双维对比图 |
| 2 递进 | 拦腰型 + 两根箭头 |
| 3–4 | 拦腰型变体 / 卡片型 / 三角形 |
| 5–8 | 中心环绕型 / 卡片矩阵 |

## 12. Five base layouts quick ref
| 版式 | 骨架 | 适合 |
|---|---|---|
| 拦腰 | 横向大矩形把页面拦腰分成上下 | 总分、并列 |
| 环绕 | 一大一小圆, 文案环绕; 扇形变体 | 总分、循环、并列 |
| 分割 | 几个矩形把页面切成区域 | 递进、并列 |
| 卡片 | 几个矩形拼成矩阵 | 总分、递进、并列 |
| 全图 | 满版图片 + 蒙版 + 文字 | 一句话/一段话; 任意关系 |
