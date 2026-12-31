# Dynamic Template Binding, Visual Guardrails & 8 Native Layout Archetypes

## 1. Dynamic Template Binding Contract

`boardroom-ppt` never relies on a hardcoded corporate template. Instead, `scripts/extract_template.py` inspects the user's reference `.pptx` to extract `theme_profile.json` and clone clean benchmark slides:

1. **Preserve Native Chrome (`0..keep_n-1`)**: Keep the reference slide's top divider line, brand geometric emblem, header title textbox (including multi-stop XML text gradients if present), corporate logo, and background fill intact.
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

## 3. The Eight Native Editable Slide Archetypes

Map every content slide in `03_slide_copy.md` to one of these 8 proven archetypes implemented in `scripts/boardroom_primitives.py`:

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
