# HUST Academic PPT Layout Catalog & Design Tokens

## 0. Three Content-Density Tiers & Two Cover Styles

| Dimension | 简约 (Minimalist) | 适中 (Balanced) | 充实 (Comprehensive) |
| :--- | :--- | :--- | :--- |
| **Visual Reference** | `tier_previews/minimalist_1..3.png` | `tier_previews/balanced_1..3.png` | `tier_previews/comprehensive_1..3.png` |
| **Body Font Size** | `12.8–14.0 pt` | `12.0–12.6 pt` | `9.5–10.8 pt` |
| **Bullets per Block** | 2–3 ultra-concise lines | 3 structured lines with key specs | 3–4 dense technical bullets + tables/equations |
| **Visual Framing** | Open hairlines, generous whitespace, no bottom banner | Light cards + compact pipeline/takeaway bar | Full-canvas dense cards, dual-line top summary + full-width bottom banner |
| **Zero Period Rule** | **Strict 0 `。`** | **Strict 0 `。`** | **Strict 0 `。`** |

- **Cover & Ending Styles (User-Selectable)**:
  - **美观封面**: Copy `resources/华中科技大学美观封面.pptx` directly for both Cover (Slide 1) and Ending (Last slide, changing main title to `感谢各位倾听，敬请指导！`).
  - **简约封面**: Use the built-in `1_标题幻灯片` (Cover) and `2_标题幻灯片` (Ending) inside `resources/HUST_模板.pptx`.

## 1. Color Tokens

| Token | Hex | Usage |
| :--- | :--- | :--- |
| `NAVY` | `#10253F` | Primary headers, structural anchors, top/bottom banners, slide titles |
| `NAVY_COVER` | `#222A35` | Cover band slate-navy, dark card accents |
| `NAVY_MID` | `#1F4370` | Secondary headers, arrows, supporting columns |
| `RED` | `#8C1D24` | Signature focus accent, KPI numbers, key-phrase highlights, conclusion bars |
| `BLUE_LIGHT` | `#EEF3F9` | Soft ice-blue content tint, alternating table rows |
| `RED_LIGHT` | `#FAF0F1` | Soft rose highlight box fill |
| `BG_CARD` | `#F8FAFD` | Clean card interior fill over subtle HUST watermark |
| `BORDER_BLUE` | `#BFCEE0` | Standard card border |
| `BORDER_RED` | `#DCB4B7` | Highlighted rose border |
| `TEXT_DARK` | `#1E293B` | Primary body copy |
| `TEXT_MUTED` | `#4B5563` | Secondary metadata / captions |
| `GOLD_SOFT` | `#F0D28A` | Accent labels on deep navy backgrounds |

## 2. Safe Canvas Geometry (16:9 — 13.333 × 7.50 in)

- **Top-Left Editable Title**: `x=0.76, y=0.14, w=10.80, h=0.52` (`23 pt` Bold `#10253F`)
- **Top-Right HUST Emblem**: Reserved on master layout (`x=12.25, y=0.09, w=1.02, h=0.65`) — NEVER overlap
- **Header Divider**: `y=0.73` on master layout
- **Content Safe Area**: `x=0.26..13.07` (`W=12.81 in`), `y=0.86..6.64`
- **Bottom Synthesis Banner**: `x=0.26, y=6.76, w=12.81, h=0.50` (`13.5 pt` Bold White)

## 3. 12 Canonical Content Layout Archetypes (with Visual Previews)

- **Density Calibration Previews (`resources/tier_previews/`)**: `minimalist_1..3.png`, `balanced_1..3.png`, `comprehensive_1..3.png`
- **Additional Layout Skeleton Previews (`resources/layout_previews/`)**:
  - `01_toc_outline.png` — Academic TOC / Outline
  - `02_background_flow.png` — Background & Causal Flow
  - `03_method_math.png` — Core Method & Math Formulation
  - `04_task_decomposition.png` — Task Decomposition (Parent + 4-Col Sub-Tasks)
  - `05_roadmap_milestones.png` — Technical Roadmap & Circular Milestones
  - `06_results_dual_charts.png` — Experimental Results A (Metrics + Dual Native Charts)
  - `07_results_ablation_robust.png` — Experimental Results B (Ablation Table + Vertical Ribbons + Robustness Chart)
  - `08_results_3col_deploy.png` — Experimental Results C (3-Column Comparative Validation)
  - `09_schedule_gantt.png` — Research Schedule / Quarterly Gantt Chart

1. **Paper Front-Page Showcase (`论文首页展示页`)**: Left 3-layer realistic paper front-page mockup (masthead, title, authors, 2-col abstract + equation + mini figure + floating `SCI Q1` badge) + Right title banner, 3 numbered reading cards, and 3 KPI tiles. Best placed as Slide 2 for paper-reading reports.
2. **Academic TOC / Outline (`汇报提纲页`)**: Left full-height deep navy TOC sidebar + Right 4 horizontal chevron-numbered chapter strips with sub-topic pills.
3. **Background & Causal Flow (`项目背景页`)**: Top summary banner + Left pain-point bars, 2×2 challenge grid & 4 keyword pills + Center vertical 3-stage flow + Right 3-layer architecture stack & significance callout.
4. **3-Column Pill Comparison (`研究现状对比页`)**: Top summary banner + 3 equal vertical cards with floating pill headers, 3-node mini flow, pros/cons badges, red subtitle, and bullet box.
5. **Core Method & Math Formulation (`核心方法与数学模型页`)**: Top dual-numbered (`1`/`2`) summary + full-width navy ribbon + Left equation box & 3 parameter cards + Right 2-stage workflow & convergence theorem strip.
6. **Task Decomposition (`课题分解页`)**: Top parent-project bar + Left/Right navy & burgundy goal blocks + Center scope box + downward arrows into 4 vertical sub-task cards with bottom keyword pills.
7. **Technical Roadmap & Milestones (`技术路线页`)**: Left 3-layer closed-loop architecture (with red dashed core engine & bidirectional feedback arrow) + Right 3 circular stage badges (`01`/`02`/`03`) and milestone cards.
8. **Experimental Results A — Metrics + Dual Charts (`实验结果一`)**: Top `01 >` thesis bar + Left 3 stacked KPI/mechanism strips + Right dual native editable charts (line + column) & 2 chevron takeaway bars.
9. **Experimental Results B — Ablation Table + Robustness (`实验结果二`)**: Top `02 >` thesis bar + Left native ablation table + dual dark-red vertical ribbons framing 3 mini cards + Right 3 dashed circles, packet-loss column chart & 2 pill insights.
10. **Experimental Results C — 3-Column Comparative Validation (`实验结果三`)**: Top `03 >` thesis bar + Left failure-curve chart & diagnosis + Center 3 stacked mechanism blocks + Right HIL bar chart & engineering summary.
11. **Innovation & Core Value Matrix (`核心创新与价值页`)**: Left full-height vertical navy sidebar + Top-right theory/value split + Bottom-right 4 impact cards with big KPI tiles.
12. **Research Schedule / Gantt Chart (`研究计划与甘特图页`)**: Top summary banner + Native editable quarterly Gantt table with milestone stars + Bottom 3 phase deliverable cards.
