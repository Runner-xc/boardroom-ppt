---
name: boardroom-ppt
description: >-
  Build 100% native-editable PPTX presentations and cohesive slide-by-slide
  speaking scripts from user documents through material relation mapping,
  authoritative policy/standard/market research with verified document numbers,
  asset negotiation, template/style matching (user PPTX, style image, or built-in
  templates/*.pptx library), and 1-slide proof sign-off. Use when creating
  汇报PPT, 立项汇报, 专项方案PPT, 述职复盘PPT, 投标方案汇报, 党委会/董事会汇报,
  or invoking boardroom-ppt.
---

# Boardroom PPT (`boardroom-ppt`)

End-to-end engineering workflow turning raw user materials into a **100% native-editable `.pptx` presentation** and a **cohesive, continuous slide-by-slide speaking script**.

---

## Two Mandatory Deliverables

Every completed run delivers both artifacts in sync:

1. **Cohesive Slide-by-Slide Speaking Script (`<项目名称>_逐页演讲稿.md`)**:
   - Every slide section carries a **core-idea title** (`### 第 XX 页｜<点明本页核心思想的标题>`) and a one-sentence `本页核心思想`.
   - The entire deck reads as **one continuous narrative**—each slide explicitly picks up the logical thread from the previous slide (`承上`) and sets up the next (`启下`), never isolated bullet readouts.
   - Synchronized verbatim into every slide's native PPTX speaker notes pane (`set_speaker_notes`).
2. **Complete Native-Editable Presentation (`<项目名称>.pptx`)**:
   - Every text box, card, table, flowchart, layered architecture, roadmap, swimlane, fishbone, Gantt bar, and comparison panel is **100% native editable OOXML** (`scripts/boardroom_primitives.py`); 300-DPI transparent PNGs are used strictly for statistical plots (`scripts/chart_kit.py`) and user-supplied photos/screenshots.

---

## Core Quality Invariants

1. **Crisp, Plain Factual Wording (`去废话·去官腔·拿数说话`)**: Every word on a slide must earn its place. Strip AI/marketing buzzwords (`痛点 / 引爆 / 全面赋能 / 毋庸置疑 / 综上所述`) and stiff bureaucratic clichés (`深入贯彻落实 / 强化顶层设计 / 抓实抓细 / 多措并举 / 建立健全长效机制`). Read [`references/officialese-copy-guide.md`](references/officialese-copy-guide.md) before writing slide text.
2. **Multi-Round Official Policy, Standard & Law Verification (`权威官网多轮核查＋必带文号`)**: Prioritize **national-level** official portals (`www.gov.cn` and ministry `*.gov.cn` sites) first, then provincial/municipal `*.gov.cn` sites. Perform `≥2` rounds of primary-page verification via `scripts/verify_policies.py` and web search; display the **exact verified document/standard number** (`国办发〔202X〕XX号` / `国令第XXX号` / `GB/T ...`) on slides and never invent unverified numbers.
3. **Single-Source Data & Citation Ledger (`03_data_ledger.json`)**: Reconcile all cross-slide numbers, external market benchmarks, and verified `policy_citations` in one JSON ledger audited automatically by `scripts/qa_deck.py`.

---

## Nine-Step Interactive Workflow

Execute Steps 1–9 in exact order. Keep a live step checklist for the user and **stop at every user confirmation gate**—never jump ahead before receiving confirmation.

### Step 1 — Material Intake & Relation Graph (`材料总结与资料关系图谱`)

1. Read every user-supplied document, spreadsheet, note, or attachment completely.
2. Produce `<work_dir>/01_material_map.md` and present a concise summary to the user containing:
   - **Per-Material Core Digest**: Each file's role, core thesis, key numbers/facts, and scope.
   - **Material Relation Chain / Graph**: A Mermaid diagram (`flowchart LR` / `graph TD`) + relation table clarifying how the materials connect (e.g., master proposal ↔ financial model ↔ POC report ↔ historical approval; flagging any numeric or scope discrepancies across files).
3. Proceed immediately in the same response to ask the Step 2 confirmation questions.

---

### Step 2 — Confirm 4 Core Presentation Anchors (`STOP Gate 1`)

Based on the Step 1 material map, ask the user to confirm four anchors:
1. **PPT 主题（Theme）**: Propose **2–3 concrete candidate titles/themes** derived from the materials (mark 1 recommended).
2. **汇报对象（Target Audience）**: Who will sit in the room (e.g., 集团党委会/董事会、政府主管部门、甲方客户评审组、分管上级领导、投委会).
3. **PPT 演讲视角（Narrative Perspective）**: Clarify speaker stance (e.g., 甲方投资/建设主体视角、乙方方案汇报/投标视角、下属向上级专项汇报视角、跨部门协同复盘视角).
4. **PPT 正文页数（Target Slide Count）**: Propose a practical visible slide count calibrated to the materials and briefing duration (plus optional `show="0"` hidden backup slides if needed).

> **STOP — WAIT FOR USER CONFIRMATION**
> Do not start Step 3 research or outline drafting until the user confirms Theme, Audience, Perspective, and Slide Count.

---

### Step 3 — Policy/Standard/Law Endorsement, Per-Slide Market Research & Detailed Outline (`STOP Gate 2`)

1. **Authoritative Endorsement Research**:
   - Search latest effective **national policies** (priority) and **provincial/municipal policies, national/industry standards (`GB/T`), and laws/regulations** from official `*.gov.cn` sources using `scripts/verify_policies.py search` and web search.
   - Run **multi-round primary-source verification** (`scripts/verify_policies.py verify`) to lock verbatim document titles, **official document/standard numbers (`发文字号`)**, issuing agencies, dates, and URLs.
2. **Targeted Per-Slide Market Research**:
   - Conduct targeted market, industry, public-tender (`ccgp.gov.cn`), and benchmark research specifically supporting the background and arguments of individual slides (demand scale, real transaction unit prices, peer project costs, industry benchmarks).
3. **Draft Comprehensive Outline (`<work_dir>/02_research_and_outline.md`)**:
   - Read [`references/narrative-templates.md`](references/narrative-templates.md) and [`references/layout-archetypes.md`](references/layout-archetypes.md).
   - For **every slide (`Slide 01 .. Slide N`)**, explicitly specify three fields:
     1. **中心思想（Core Idea & Conclusion Title）**: One-line conclusion title (`≤32` chars) + how it connects from the previous slide and leads into the next.
     2. **内容编排（Visual & Component Arrangement）**: Exact visual elements on the slide—choosing purposefully from: **图片、政策背书（带文号，按需）、原生表格、精炼文字卡片、业务流程图、分层架构图、实施路线图、因果鱼骨图、排期甘特图、饼状图/环形图、跨主体泳道图、矩阵热力图、前后对比效果图、示例样例图** (mapped to builders in `references/layout-archetypes.md`).
     3. **当前页主要内容（Key Content & Evidence）**: Core factual points, verified policy `发文字号`, market research data, and material facts assigned to this slide.

> **STOP — WAIT FOR USER OUTLINE APPROVAL**
> Present the verified policy/market research summary and the page-by-page outline (`中心思想 + 内容编排 + 主要内容`), and ask the user whether the current outline is approved.

---

### Step 4 — Asset Collection, Gap Request & Fallback Negotiation (`搜集素材与缺项协商`)

1. Audit every slide's approved `内容编排` in `02_research_and_outline.md` against available user materials and verified research data (e.g., product screenshots, sample outputs, photos, logos, detailed breakdown figures, official letters).
2. Write `<work_dir>/03_asset_manifest.md` and `<work_dir>/03_data_ledger.json` (locking `target_visible_slides`, `policy_citations`, and all reconciled numbers; see [`references/governance-and-copy-rules.md`](references/governance-and-copy-rules.md)).
3. **If any required assets or data are missing**:
   - List the exact missing items (with target slide numbers and purpose) and **ask the user to provide them**.
   - **If the user cannot provide an item**, propose concrete alternative solutions (e.g., redraw as a 100% native vector schematic/architecture diagram, replace with verified public benchmark table, or adjust that slide's visual component) and **confirm the agreed workaround** before moving on.
4. Once all assets/fallbacks are settled, proceed to Step 5.

---

### Step 5 — Request & Analyze Reference PPTX Template (`索要并解析 PPT 模板`)

1. Ask the user whether they have a corporate or project `.pptx` template to use (if already uploaded earlier, acknowledge and use it directly).
2. **When the user provides a `.pptx` template**:
   - Run:
     ```bash
     python3 <skill_dir>/scripts/extract_template.py --pptx "<user_template.pptx>" --out-dir "<work_dir>/template_profile"
     ```
   - Analyze `theme_profile.json` (aspect ratio, header chrome shape count `header_keep_n`, title slot, font family, extracted brand palette, table header style, and dark-block guardrail notes) and summarize the findings for Step 6.
3. **When the user has no `.pptx` template**: Move directly into Step 6 style confirmation.

---

### Step 6 — Confirm Visual Style & Fixed Template Selection (`STOP Gate 3`)

Read [`references/template-library-spec.md`](references/template-library-spec.md) and [`references/style-library.md`](references/style-library.md). Present the style confirmation options clearly and let the user lock one of three paths:

1. **Path A — Use Extracted User `.pptx` Template Style** (if supplied in Step 5, optionally with airy-light palette refinement).
2. **Path B — User-Provided Style Reference Image (`风格模板图`)**: The user uploads a PNG/JPG/PDF screenshot of a slide style they like → inspect it via `read_file`, extract the JSON spec per `references/template-library-spec.md`, and synthesize `<work_dir>/custom_template.pptx` via `scripts/build_template_library.py --from-spec`.
3. **Path C — Choose from the Built-in Fixed `.pptx` Template Library (`templates/*.pptx`)**:
   - `templates/soe-tech-blue.pptx` — **国企科技蓝**（冰灰浅底＋蓝靛渐变表头＋悬浮白卡）
   - `templates/party-gov-red.pptx` — **党政庄重红**（暖象牙白底＋中国红＋克制哑光金细线）
   - `templates/mckinsey-consulting.pptx` — **麦肯锡咨询灰**（纯白画布＋深墨蓝＋精密细线零阴影）
   - `templates/gov-teal-modern.pptx` — **政企生态青**（薄荷浅底＋深青碧主色＋湖青辅色）
   - `templates/ib-navy-gold.pptx` — **投行资本深蓝**（淡银灰底＋普鲁士深蓝＋香槟金截线）
   - `templates/minimal-slate.pptx` — **极简雅致炭**（暖白画布＋深炭灰主墨＋钴蓝单点高亮）
   *(Also merge any saved custom styles/templates under `${BOARDROOM_PPT_HOME:-~/.boardroom-ppt}/` via `scripts/style_presets.py list`.)*

> **STOP — WAIT FOR USER STYLE CONFIRMATION**
> Confirm the exact visual style / fixed template before generating the sample slide.

---

### Step 7 — Generate 1 Sample Slide for User Approval (`STOP Gate 4`)

1. Pick **1 representative core content slide** from the approved outline (preferring a high-information content page combining cards/diagram/table/chart rather than the cover).
2. Draft its copy strictly obeying [`references/officialese-copy-guide.md`](references/officialese-copy-guide.md) (concise, plain factual phrasing, zero fluff, zero stiff bureaucratic clichés, verified `发文字号` where applicable).
3. Build `<work_dir>/sample_slide.pptx` (`1` slide) using the confirmed template/theme (`scripts/extract_template.py` or `templates/<slug>.pptx` + `scripts/boardroom_primitives.py` / `scripts/chart_kit.py`).
4. Render and self-audit:
   ```bash
   python3 <skill_dir>/scripts/qa_deck.py --pptx "<work_dir>/sample_slide.pptx" --out-dir "<work_dir>/sample_render" --allow-sample
   ```
   Inspect `<work_dir>/sample_render/slide-01.png` via `read_file` to verify clean hierarchy, zero text overlap, zero title wrap, and crisp contrast.

> **STOP — WAIT FOR USER SAMPLE APPROVAL**
> Show the rendered 1-slide sample PNG (and `.pptx` path) to the user. Ask for confirmation on visual style, layout density, and wording tone. Revise and re-render that single sample slide if adjustments are requested; proceed to Step 8 only after explicit sign-off.

---

### Step 8 — Full Native PPTX Production & Visual QA Loop (`全量制作与巡检闭环`)

1. Write `<work_dir>/04_slide_copy.md` locking every slide's final 3-tier copy (`Tier 1` ≤32-char single-line conclusion title, `Tier 2` framing strip, `Tier 3` parallel `4–6` char anchors + `12–22` char plain factual clauses, table cells `≤18` chars).
2. Write a deterministic Python build script assembling `<work_dir>/<项目名称>.pptx` across all confirmed slides, reading numbers and `policy_citations` directly from `03_data_ledger.json` and calling the exact diagram/chart builders mapped in Step 3 (`流程图 / 架构图 / 路线图 / 鱼骨图 / 甘特图 / 饼图 / 泳道图 / 热力图 / 对比图 / 原生表格`).
3. Author `<work_dir>/<项目名称>_逐页演讲稿.md` following [`references/speech-and-qa-guide.md`](references/speech-and-qa-guide.md) (every slide has a core-idea title + explicit `承上 / 启下` continuity across the whole deck) and write each slide's script into native `.pptx` speaker notes via `set_speaker_notes`.
4. Run full-deck automated rendering & governance QA:
   ```bash
   python3 <skill_dir>/scripts/qa_deck.py \
     --pptx "<work_dir>/<项目名称>.pptx" \
     --ledger "<work_dir>/03_data_ledger.json" \
     --expected-slides <N> \
     --out-dir "<work_dir>/qa_render"
   ```
5. Inspect `qa_report.json` AND visually inspect **every** rendered `slide-XX.png` via `read_file`. Fix any overlap, orphan wrap, fluff/cliché warning, missing `发文字号`, or ledger mismatch and re-run until **0 errors** and every slide passes visual check.

---

### Step 9 — Final Delivery (`交付完整版可编辑 PPT 与逐页连贯演讲稿`)

Deliver and summarize both final artifacts clearly:
1. **完整版可编辑 PPT**: `<work_dir>/<项目名称>.pptx` (100% native editable shapes/diagrams/tables + embedded per-slide speaker notes).
2. **PPT 每一页连贯演讲稿**: `<work_dir>/<项目名称>_逐页演讲稿.md` (with core-idea titles per slide and seamless start-to-finish narrative flow).
3. Include a brief delivery summary (confirmed slide count, template/style used, verified policy document numbers cited, and QA pass status), and offer to save any custom template/style to `~/.boardroom-ppt/` if desired.

---

## Reference & Script Map

- [`references/template-library-spec.md`](references/template-library-spec.md) — Fixed `.pptx` template library (`templates/*.pptx`), 6-slide canonical template definition rules, and style-image extraction schema (Steps 5–6).
- [`references/style-library.md`](references/style-library.md) — Style selection guide and `~/.boardroom-ppt/styles/` persistence rules (Step 6).
- [`references/styles/*.md`](references/styles/) — 6 built-in visual style specs paired with `templates/*.pptx` and `assets/style-previews/*.png`.
- [`references/officialese-copy-guide.md`](references/officialese-copy-guide.md) — Plain, concise, zero-fluff, non-bureaucratic slide writing rules & dual blacklist (Steps 3, 7, 8).
- [`references/governance-and-copy-rules.md`](references/governance-and-copy-rules.md) — Multi-round `.gov.cn` policy verification with `发文字号`, `03_data_ledger.json` schema, and risk/provenance guardrails (Steps 3, 4, 8).
- [`references/narrative-templates.md`](references/narrative-templates.md) — Multi-perspective narrative adaptation (甲方 / 乙方 / 下属向上级 / 复盘) and slide blueprints (Step 3).
- [`references/layout-archetypes.md`](references/layout-archetypes.md) — Complete mapping from Step 3 visual components (表格/流程/架构/路线/鱼骨/甘特/泳道/对比/图表) to Python builders (Steps 3, 7, 8).
- [`references/speech-and-qa-guide.md`](references/speech-and-qa-guide.md) — Cohesive whole-deck speaking script format (`核心思想标题` + `承上启下`) and optional Q&A appendix (Steps 8–9).
- [`scripts/verify_policies.py`](scripts/verify_policies.py) — Official `www.gov.cn` policy search and multi-round `.gov.cn` URL & `发文字号` verifier (Step 3).
- [`scripts/extract_template.py`](scripts/extract_template.py) — Reference `.pptx` analyzer (`theme_profile.json`) and OOXML-safe slide cloner (Step 5).
- [`scripts/build_template_library.py`](scripts/build_template_library.py) — Builder/validator for `templates/*.pptx` and custom style-image `.pptx` templates (Step 6).
- [`scripts/style_presets.py`](scripts/style_presets.py) — Built-in & `~/.boardroom-ppt/styles/` custom style discovery, loader, and saver CLI (Step 6).
- [`scripts/boardroom_primitives.py`](scripts/boardroom_primitives.py) — 100% native OOXML chrome, cards, tables, flowchart, layered architecture, roadmap, swimlane, fishbone, Gantt, comparison, and resolution builders (Steps 7–8).
- [`scripts/chart_kit.py`](scripts/chart_kit.py) — 300-DPI transparent CJK-safe `matplotlib` charts: payback bar-line, pie, donut, heatmap, horizontal ranking, threshold gauge (Steps 7–8).
- [`scripts/qa_deck.py`](scripts/qa_deck.py) — Headless LibreOffice/`pdftoppm` renderer plus native-table, density, fluff/cliché, `发文字号`, and ledger consistency auditor (Steps 7–8).
