# Dynamic Template Binding, Built-in Styles, Visual Guardrails & 8 Native Layout Archetypes

## 1. Visual Theme Contract (Template Mode & Built-in Style Mode)

`boardroom-ppt` never locks users into a single hardcoded enterprise template. It supports two complementary native-editable pipelines that share the exact same 8 layout archetypes:

- **Template Mode (with user `.pptx`)**: `scripts/extract_template.py` inspects the user's reference `.pptx` to extract `theme_profile.json` and clone clean benchmark slides (`BoardroomTheme.from_profile(...)`).
- **Built-in / Custom Style Mode (template-free)**: `scripts/style_presets.py` loads any of the 6 built-in styles in `references/styles/*.md` or user-saved styles in `${BOARDROOM_PPT_HOME:-~/.boardroom-ppt}/styles/*.md` (`BoardroomTheme.from_style(...)`), and `create_styled_presentation` + `add_styled_cover_slide` / `add_styled_toc_slide` / `add_styled_divider_slide` / `add_styled_content_slide` / `add_styled_closing_slide` synthesize clean native OOXML chrome automatically.

1. **Preserve Native Chrome (`0..keep_n-1` or Style Chrome)**: Keep the reference slide's top divider line, brand geometric emblem, header title textbox (including multi-stop XML text gradients if present), corporate logo, and background fill intact — or synthesize style-matched chrome via `apply_slide_chrome`.
2. **Standard 16:9 Canvas Coordinates (`13.333" × 7.500"`)**:
   - **Header Zone**: `y = 0.00" .. 0.90"` (owned by template chrome; title typically at `x = 1.00", y = 0.25"`).
   - **Safe Content Canvas**: `x = 0.55" .. 12.78"` (`width = 12.23"`), `y = 1.08" .. 7.05"`.
   - When a reference template uses 4:3 (`10.00" × 7.50"`) or custom dimensions, scale horizontal `x` and `width` proportionally via `BoardroomTheme.scale_x`.
3. **Single-Line Title Auto-Sizing**:
   - `≤ 27` chars: `20.0 pt` (benchmark size)
   - `28 – 32` chars: `19.0 pt`
   - `33 – 36` chars: `18.2 pt`
   - Never allow a header title to wrap onto 2 lines.

---

## 2. Airy Light Visual Guardrails (`高层审美防黑块准则`)

Executive boardrooms read slides on projectors and printed handouts simultaneously. Heavy dark-navy blocks (`#1B365D` fills covering cards or wide panels) feel oppressive and print poorly.

- **Canvas & Card Contrast**: Light ice-gray/white slide background (`#F2F6FC` or `#FFFFFF`) + pure white floating cards (`#FFFFFF`) with subtle `#D6DEE8` `0.75 pt` border and soft low-alpha drop shadow (`alpha = 10%–13%`).
- **Color Discipline (Max 3 Functional Colors per Slide)**:
  - **Brand Primary Blue** (extracted from template, e.g., `#1F5FA8` / `#2563EB`): card top header bands (`0.30"–0.36"`), `01/02/03` square/pill badges, primary KPI figures, and table header divider lines.
  - **Neutral Ink Hierarchy**: Deep slate `#0F172A` / `#1E293B` for headings & bold anchors; `#334155` for body short clauses; `#64748B` strictly for footnotes/units (`≥ 8.8 pt`, never tiny unreadable gray walls).
  - **Semantic Accents (Sparingly)**: Emerald `#047857` (verified/compliant/positive net profit), Warm Amber `#D97706` / `#FFFBEB` fill (strictly for **Coordination Items** or key boundary callouts).
- **Benchmark Native Table Styling**:
  - Header row: vertical brand-blue gradient (`#1486CB → #1F5FBF → #2A34B2`) or template primary solid fill, bold white text (`10.0–10.5 pt`), `0.40"–0.44"` height.
  - Body rows: alternating `#FFFFFF` and `#F8FAFC` zebra fills, `#D8E2EE` `0.5 pt` grid borders, `#1F5FA8` top border under header, middle vertical alignment, generous padding (`lr = 0.07"`, `tb = 0.04"`).
  - Summary / Highlight row: `#EDF4FC` ice-blue fill with bold primary-blue key figures.

---

## 3. Complete Visual Component & Diagram Catalog (`Step 3 大纲内容编排 → 原生/高清组件映射表`)

During **Step 3 (Outline Content Arrangement `内容编排`)** and **Step 8 (Full Deck Production)**, map every planned slide visual directly to these executable builders in [`scripts/boardroom_primitives.py`](../scripts/boardroom_primitives.py) and [`scripts/chart_kit.py`](../scripts/chart_kit.py):

| 大纲“内容编排”组件类型 | 实现方式 | 对应函数 / 原型 | 最佳表达场景 |
| :--- | :---: | :--- | :--- |
| **政策背书卡（带文号）** | 100% 原生 | `build_three_column_cards` (`right_tag="国办发〔...〕"`) | 国家级＋省市政策依据、法规与标准对标 |
| **原生数据表格** | 100% 原生 | `add_native_table` / `restyle_table` | 投资概算、损益测算、竞品/公开招采比价、指标清单 |
| **结构化文字卡片** | 100% 原生 | `add_floating_card` + `add_rich_bullets` | 核心观点拆解、多维效益、风险与对策 |
| **业务流程图** | 100% 原生 | `build_actor_pipeline` | 端到端业务流转、多节点闭环与底部合规边界 |
| **分层架构图** | 100% 原生 | `build_layered_architecture` | 总体技术架构、产品功能分层、治理体系架构 |
| **实施路线图 / 时间轴** | 100% 原生 | `build_timeline_steps` | 前置就绪度＋分阶段推进路线、年度阶梯演进 |
| **跨主体泳道图** | 100% 原生 | `build_swimlane_diagram` | 跨部门/甲乙方/多机构协同流程与权责分工界面 |
| **因果鱼骨图** | 100% 原生 | `build_fishbone_diagram` | 现状症结根因诊断、质量/效率瓶颈拆解（最多 6 根主骨） |
| **排期甘特图** | 100% 原生 | `build_native_gantt` | 周级/月级项目建设排期、责任人分配与关键里程碑条 |
| **对比效果图 / 示例样例图** | 原生卡＋实图 | `build_comparison_cards` (`image_path` 可选) | 改造前后对比、传统 vs 本方案对比、产品输出样例展示 |
| **议案 / 拍板决议卡** | 100% 原生 | `build_board_resolutions` | 末页提请审议事项、请示拍板与跨部门协调清单 |
| **柱折回本 / 趋势图** | 300 DPI 透明图 | `plot_cashflow_payback` | 年度收支对比＋累计净现金流回本曲线 |
| **饼状图 / 环形图** | 300 DPI 透明图 | `plot_pie_chart` / `plot_donut_breakdown` | 市场份额、预算结构占比、存量样本品类分布 |
| **矩阵热力图** | 300 DPI 透明图 | `plot_heatmap` | 区域/行业需求热度矩阵、风险评估矩阵、模块成熟度评估 |
| **横向排名条形图** | 300 DPI 透明图 | `plot_horizontal_ranking` | 意向客户需求池排名、同类项目造价对比、竞品得分对比 |
| **国标红线阈值仪表盘** | 300 DPI 透明图 | `plot_threshold_gauge` | POC 实测指标 vs 国标/监管红线达标核验 |

---

## 4. Eight Classic Boardroom Page Compositions

### Archetype 1: Three-Column Policy / Window Matrix (`build_three_column_cards`)
- **Best For**: Policy drivers (`S04`), launch window synthesis (`S08`), 3-pillar value propositions.
- **Structure**: Top lead summary strip (`y=1.12"`) → 3 equal white shadow cards (`w=3.90", gap=0.21"`) each with a `0.32"` brand-blue header band (`01/02/03` + title/doc number), divider rule, and 3 rich-bullet anchors → bottom conclusion strip (`y=5.95"`).

### Archetype 2: Split Narrative + Benchmark Native Table (`Left Cards + Right Table` or `Left Table + Right Cards`)
- **Best For**: Market trends & external price benchmarks (`S05`), capex breakdown (`S19`), peer public tender comparison (`S20`).
- **Structure**: Asymmetric 2-column split (`48% : 52%` or `55% : 45%`). One side holds a 100% native gradient-header table (`5–7` rows max); the opposite side holds 2 stacked white floating cards with top accent stripes and bold metric callouts.

### Archetype 3: Four-Quad Evidence & POC Dashboard (`2×2 Evidence Grid`)
- **Best For**: Resource inventory (`S06`), preliminary coordination & POC verification (`S07`), 4-stakeholder socio-economic benefits (`S21`).
- **Structure**: `2×2` grid of white floating cards (`w=5.98", h=2.62"`), numbered `01–04` square brand-blue badges, pairing verified facts/official document citations on top with clean 300-DPI mini statistical plots (donut / horizontal bar / compliance gauge) or structured metrics inside.

### Archetype 4: Five-Node Actor Value Pipeline (`build_actor_pipeline`)
- **Best For**: Scenario business overview (`S10`), end-to-end compliance & delivery architecture (`S11`).
- **Structure**: Top framing strip → 5 horizontal connected cards (`w=2.22", arrow_gap=0.27"`) alternating `#FFFFFF` and `#EDF4FC` fills; each card carries a top **Actor Pill (`参与主体`)**, bold stage title, and 2–3 concise action bullets → bottom dual bar: **3 Compliance Red-Line Boundaries** + **Full-Traceability Loop Strip**.

### Archetype 5: Tiered Pricing & Demand-Linked Target (`Top Native Table + Bottom Visual Proof`)
- **Best For**: 5-tier pricing rules (`S14`), 4-year revenue targets anchored to surveyed customer demand pool (`S15`).
- **Structure**: Upper full-width native table (`12.13"` wide, `5–6` rows) showing annual volume/revenue/share progression → lower split panel pairing a 300-DPI demand-pool horizontal bar chart (left) with Year-1/Year-2 customer conversion mapping bullets (right).

### Archetype 6: Full-Cycle ROI Ledger & Cashflow Curve (`Top KPI Strip + Left Ledger Table + Right Payback Chart`)
- **Best For**: Investment return & payback analysis (`S16`).
- **Structure**: Top row of 3–4 KPI cards (`build_kpi_callout_strip`: Gross Share, Full-Cycle Outflow & Tax, 4-Yr Net Profit, Static Payback Years) → Bottom-left 8–10 row native P&L table → Bottom-right 300-DPI transparent bar-line payback chart (`plot_cashflow_payback`) highlighting the exact breakeven crossover point.

### Archetype 7: Staircase Roadmap / Week-Level Execution (`build_staircase_roadmap` / `build_timeline_steps`)
- **Best For**: 4-year operational promotion & lean org (`S17`), pre-condition checklist + 15-week post-approval execution plan (`S23`).
- **Structure**: Upper readiness pills (`已完成` green / `推进中` blue) → Lower 4 progressive cards (`01–04`) specifying **Time Window**, **3 Concrete Action Pills**, **Deliverable Badge (`产出：...`)**, and **Accountable Owner (`责任方：...`)**.

### Archetype 8: Minutes-Ready Board Resolutions (`build_board_resolutions`)
- **Best For**: Final visible slide (`S24 提请审议事项`).
- **Structure**: 4 stacked full-width horizontal cards (`w=12.23", h=1.36", gap=0.16"`):
  - Cards `01–03` (`决策一` to `决策三`): Crisp white/ice-blue fill, left blue vertical accent bar, large `26pt` numeral + `决策` pill on left, vertical divider, `13.4pt` resolution heading + 2 rich bullets on right.
  - Card `04` (`协调事项`): Soft warm amber fill (`#FFFBEB`), amber border & accent bar (`#F59E0B`), visually separating cross-department/external coordination requests from formal board approvals.
