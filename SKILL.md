---
name: hust_zuhui_ppt.skill
description: >-
  Generate polished, fully editable HUST academic defense and research presentation PPTX decks
  (组会汇报、论文精读、课题申报、答辩汇报) with user-selectable cover style (美观封面 vs 简约封面),
  3 content-density tiers (简约 / 适中 / 充实), harmonized cover-navy and dark-burgundy palette,
  dual-font typography (Microsoft YaHei for Chinese, Times New Roman for English/numbers),
  and a strict zero-period hard constraint. Use whenever the user asks to create, convert, or
  polish an academic PPT in their personal HUST style.
---

# HUST Academic PPT Skill (`hust_zuhui_ppt.skill`)

Build polished, fully editable 16:9 academic presentation decks (`13.333 × 7.5 in`) in the user's personal HUST academic style.

## Built-In Assets & Tools

- **Master Template & 12-Layout Reference**: [resources/HUST_模板.pptx](./resources/HUST_模板.pptx)
  - Provides the classic HUST **简约封面** (`1_标题幻灯片`), Content master layout (`1_节标题` with top-right HUST emblem, top-left slanted bars, horizontal divider, and faint watermark), **简约尾页** (`2_标题幻灯片`), and 12 layout archetypes.
- **Finalized 3-Tier Density Benchmark**: [resources/三档密度对比验证.pptx](./resources/三档密度对比验证.pptx) + visual snapshots in [resources/tier_previews/](./resources/tier_previews/)
  - Visually defines the exact spacing, typography scale, and information density of **简约** (`minimalist_1..3.png`), **适中** (`balanced_1..3.png`), and **充实** (`comprehensive_1..3.png`).
- **Additional Page Layout Visual Gallery**: [resources/layout_previews/](./resources/layout_previews/)
  - Contains 9 additional distinct academic layout PNGs (`01_toc_outline.png` through `09_schedule_gantt.png`) covering TOC, Background Flow, Math/Method, Task Decomposition, Roadmap, 3 Experimental Result layouts, and Gantt Schedule.
  - **Layout & Density Reference Only**: 所有内置参考 PPT 与样图中的排版结构**仅供参考**，必须根据用户实际要呈现的内容逻辑灵活调整结构，切勿机械照搬。
  - **Fictional / Example Content Warning**: 内置参考 PPT 与样图中的文字、论文标题、数据、公式与图表**均为示例，没有任何内容参考价值**，生成新 PPT 时**严禁**复用、照搬或引用。
- **Pretty Cover & Ending (`美观封面` 标准)**: [resources/华中科技大学美观封面.pptx](./resources/华中科技大学美观封面.pptx)
  - Used for **both Cover and Ending** when the user selects **美观封面** (copy directly into Slide 1 and the last slide, updating only the title/subtitle/presenter/date text boxes; for the Ending slide, set the main title to `感谢各位倾听，敬请指导！`).
- **Reusable Builder Kit**: [scripts/ppt_kit.py](./scripts/ppt_kit.py)
- **PowerPoint Visual Render Script**: [scripts/render_preview.ps1](./scripts/render_preview.ps1)
- **Layout Catalog & Density Specs**: [references/layout_catalog.md](./references/layout_catalog.md)

## Mandatory Pre-Generation Step (MUST ASK USER FIRST)

Before generating any PPT, if the user has not already specified both choices, **MUST ask the user** (using `ask_question` or concise plain text) to choose:

1. **内容密度档位（三选一）**：
   - **简约**：对齐 `tier_previews/minimalist_*.png`（`12.8–14.0 pt` 正文、大留白、极简细分隔线、无底部通栏、每块仅 2–3 条短要点）。
   - **适中**：对齐 `tier_previews/balanced_*.png`（`12.0–12.6 pt` 正文、轻量卡片 + 3 条技术要点 + 局部拆解条与紧凑收尾条）。
   - **充实**：对齐 `tier_previews/comprehensive_*.png`（`9.5–10.8 pt` 正文、高密度答辩级满版：双行顶部导语栏 + 2×2 深度卡片/基准表/公式块/4 条机理分析 + 底部全宽总结通栏）。
2. **封面与尾页样式（二选一）**：
   - **美观封面**：直接复制粘贴 `resources/华中科技大学美观封面.pptx` 作为封面和尾页（封面与尾页采用相同风格）。
   - **简约封面**：使用 `resources/HUST_模板.pptx` 中自带的经典深蓝横幅封面与尾页。

## Non-Negotiable Hard Constraints（死约束）

1. **【绝对死约束】严禁出现任何句号**：整个 PPT 的**所有页面**（包括封面、尾页、标题、正文、卡片、表格、图表标题与注释）**绝对不允许出现任何中文句号 `。` 或英文句末句号**！生成完毕后必须运行 `ppt_kit.audit_presentation(prs)` 并确认 `periods == 0`。
2. **严格双字体规范**（由 `ppt_kit.add_rich_runs` 自动强制执行）：
   - **中文**：全采用 `微软雅黑`，仅区分常规/加粗（**严禁斜体**）。
   - **英文与数字**：全采用 `Times New Roman`，可区分常规/加粗/斜体。
3. **模板继承规范**：内容页必须使用 `1_节标题` 母版，保留右上角华中科技大学校徽、左上角斜条与分隔线，左上角标题使用 `微软雅黑` 加粗（`22.5–23 pt`）。
4. **协调配色规范**：主蓝 `#10253F` / `#222A35`（封面藏青蓝）、辅助钢蓝 `#1F4370`、重点红 `#8C1D24`（暗酒红）、浅底 `#EEF3F9` / `#FAF0F1`。
5. **100% 原生可编辑**：所有文本框、卡片、箭头、表格、图表均为 PowerPoint 原生可编辑对象（仅在嵌入用户提供的真实论文配图/显微图时使用图片）。

## Standard Execution Workflow

1. **Confirm Choices**: Confirm density tier (`简约` / `适中` / `充实`) and cover style (`美观封面` / `简约封面`).
2. **Visual Density & Layout Calibration**: Inspect 1–2 matching PNGs from `./resources/tier_previews/` to calibrate density (`简约` / `适中` / `充实`), and pick diverse page skeletons from `./resources/layout_previews/` + [references/layout_catalog.md](./references/layout_catalog.md) so consecutive slides vary cleanly while adapting to the chosen density tier.
3. **Generate PPTX**: Build via Python + `scripts/ppt_kit.py`, apply the chosen cover/ending template, populate strictly with the user's real content, and run `ppt_kit.audit_presentation(prs)` confirming `periods == 0` and `cn_italic == 0`.
4. **Mandatory Visual QA**: Render all slides to PNG via `scripts/render_preview.ps1`, visually inspect every slide for zero overflow/overlap/orphan wraps, polish any defects, and deliver the final `.pptx`.
