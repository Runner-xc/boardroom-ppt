---
name: boardroom-ppt
description: >-
  Build 100% native-editable executive boardroom PPTX decks and paired speaker/Q&A
  defense manuals for state-owned enterprise (SOE), government, and corporate
  decision reviews (project initiation, investment approval, special proposals,
  milestone reviews) by dynamically extracting style tokens from a user-supplied
  reference PPTX template. Use when the user asks to create a leadership briefing
  PPT, 立项汇报, 过会汇报, 投资审议PPT, 党委会/董事会汇报, 专项方案汇报, or invokes boardroom-ppt.
---

# Boardroom PPT (`boardroom-ppt`)

End-to-end engineering workflow for **0-to-1 boardroom decision presentations** (`立项审议 / 专项方案 / 阶段进展`). Every run dynamically extracts visual tokens and master chrome from a **user-supplied reference `.pptx` template** and delivers two synchronized artifacts:

1. **Native Editable Deck (`<project>_立项汇报.pptx`)**: **18–25 visible slides** calibrated for a 15–20 minute executive briefing + **1–3 hidden backup slides** (`show="0"` for complex formulas, granular work-month tables, or regulatory clauses). Every text box, card, badge, process flow, timeline, and table is **100% native editable OOXML**; 300-DPI transparent PNGs are reserved strictly for statistical data charts (`matplotlib`).
2. **Paired Defense Manual (`<project>_汇报口播讲稿与领导追问QA手册.md`)**: Slide-by-slide executive speaking scripts (~150–180 Chinese characters/slide with transition hooks) + ruthless leadership Q&A defense answers cross-linked to the hidden backup slides.

---

## Five Boardroom Invariants

Apply every invariant across outline, ledger, copy, slides, and Q&A:

1. **Controllable Operational Risks Only**: Frame risks strictly around market expansion, customer conversion cycles, or cross-agency data/resource coordination—paired with closed-loop mitigations. Exclude self-incriminating compliance defects or system security vulnerabilities (boardroom veto triggers).
2. **Authoritative External Provenance**: Anchor every unit price, labor rate, and peer cost comparison in government circulars, provincial procurement catalogs, or public tender awards (`中国政府采购网` / provincial tender platforms). Replace unverifiable industry claims with auditable operational facts.
3. **Single-Source-of-Truth Full-Cycle Ledger**: Lock one JSON ledger (`02_data_ledger.json`) covering construction capex, Year 2+ cloud/maintenance opex, per-batch/per-order variable costs, taxes, revenue tiers, net profit, and payback period. Every slide and script reads numbers exclusively from this ledger.
4. **Quarter-Level Year-1 Execution & Lean Staffing**: Break Year-1 operations into Q1–Q4 concrete levers (standard SKUs, seed customers, trial samples, quarterly KPIs). Staff Year 1 via internal transfers, shared corporate middle-office roles (legal/finance/audit), and budgeted vendor services.
5. **Minutes-Ready Resolution Closing**: Structure the final visible slide as formal board minutes split into **Decision Items (`决策事项`)** (project approval & compliance boundaries, capex ceiling & opex treatment, open tender & source-code/IP ownership) and **Coordination Items (`协调事项`)** (external regulator authorization/filing, internal staffing & quarterly KPI governance).

---

## Six-Phase Workflow & Three Hard Approval Gates

Never skip or merge the three `STOP` gates. Keep a live step checklist for the user.

### Phase 1 — Intake, Template Extraction & Outline (`Gate 1`)

1. **Require Reference `.pptx` Template**: Verify the user has supplied a reference `.pptx` template. If missing, ask for the reference `.pptx` file (plus source proposal docs, data audits, POC results, or LOIs) before any visual work.
2. **Extract Theme Profile**: Run:
   ```bash
   python3 <skill_dir>/scripts/extract_template.py --pptx "<reference.pptx>" --out-dir "<work_dir>/template_profile"
   ```
   Inspect `theme_profile.json` to confirm slide dimensions, benchmark content slide index, header chrome count (`keep_n`), title typography/gradient, and brand palette.
3. **Select Narrative Blueprint**: Read [`references/narrative-templates.md`](references/narrative-templates.md). Default to the **5-Part Project Initiation & Investment Review** master blueprint (18–25 visible + 1–3 hidden slides), or pick **Variant A (Special Proposal)** / **Variant B (Phase Progress)** when requested.
4. **Draft `01_outline.md`**: Shift entirely to **first-party owner/investor perspective (`甲方投资与运营主体视角`)**. Write a single-line **conclusion-first title** (`≤32` Chinese characters) and evidence inventory for every visible and hidden slide.

> **GATE 1 — STOP FOR USER APPROVAL**
> Present `01_outline.md` (part structure, page budget, every slide's conclusion title, hidden backup topics, and project-specific terminology/compliance red lines). Wait for explicit user confirmation before Phase 2.

---

### Phase 2 — Full-Cycle Ledger, Provenance & 3-Tier Slide Copy (`Gate 2`)

1. **Lock `02_data_ledger.json`**: Read [`references/governance-and-copy-rules.md`](references/governance-and-copy-rules.md). Verify every formula, rounding rule, tax deduction, variable cost, and external public benchmark source. Confirm 100% mathematical reconciliation across capex, revenue, ROI, and board resolution numbers.
2. **Draft `03_slide_copy.md`**: Read [`references/layout-archetypes.md`](references/layout-archetypes.md). Assign each slide one of the **8 Native Editable Archetypes** and write exact 3-tier copy:
   - **Tier 1**: Single-line conclusion title (`≤32` chars).
   - **Tier 2**: Lead summary strip or section pill (`1–2` lines framing the slide's core logic).
   - **Tier 3**: Card / Native Table / Pipeline body using **`Bold Keyword Anchor (4–6 chars) + Plain Short Explanation (12–22 chars)`**.

> **GATE 2 — STOP FOR USER APPROVAL**
> Present the reconciled financial/metric summary from `02_data_ledger.json` (with external provenance citations) and `03_slide_copy.md`. Wait for explicit user sign-off before drawing any slide.

---

### Phase 3 — Two Representative Sample Slides Proof (`Gate 3`)

1. **Build 2 High-Density Sample Slides**: Clone benchmark slides from the reference `.pptx` via `scripts/extract_template.py` and build a 2-slide proof `.pptx` using [`scripts/boardroom_primitives.py`](scripts/boardroom_primitives.py) (and [`scripts/chart_kit.py`](scripts/chart_kit.py) if a chart appears):
   - **Sample A**: Core business/technical pipeline or multi-card architecture slide.
   - **Sample B**: Core native-table + KPI/chart financial or benchmark slide.
2. **Render & Self-Inspect**: Run `scripts/qa_deck.py` on the 2-slide proof and inspect both rendered PNGs via `read_file` to verify airy light contrast, zero overlap, zero orphan single-character line wraps, and intact template header chrome.

> **GATE 3 — STOP FOR USER APPROVAL**
> Present the 2 rendered sample PNGs for visual density and style sign-off. Wait for explicit approval before full-deck batch generation.

---

### Phase 4 — Full Native Deck Assembly & Hidden Backup Slides

1. **Assemble Complete `.pptx`**: Write a clean, deterministic deck build script importing `BoardroomTheme` and builders from `scripts/boardroom_primitives.py` and `scripts/chart_kit.py`, reading all numeric values directly from `02_data_ledger.json`.
2. **Enforce Native Editability**: Build every card, badge, arrow, table, org tree, and timeline with native OOXML shapes and tables. Embed 300-DPI transparent PNGs solely for statistical plots.
3. **Mount Hidden Backup Slides**: Append 1–3 backup slides at the end of the deck and mark each hidden via `set_slide_hidden(slide, True)` (`show="0"`).
4. **Completion Criterion**: Output `.pptx` saves cleanly with all approved visible slides (`18–25`) and hidden backup slides (`1–3`).

---

### Phase 5 — Automated Render, Red-Line & Visual QA Loop

1. **Execute QA Suite**:
   ```bash
   python3 <skill_dir>/scripts/qa_deck.py --pptx "<output.pptx>" --ledger "<work_dir>/02_data_ledger.json" --out-dir "<work_dir>/qa_render"
   ```
2. **Zero-Defect Repair Loop**:
   - Check `qa_report.json` for title-wrap warnings, text-wall violations, forbidden rasterized table pictures, red-line risk terms, or ledger mismatches.
   - Visually inspect **every** rendered `slide-XX.png` in batches to catch text clipping, border collisions, misaligned headers, or oppressive dark fills.
   - Fix all issues in the build script and re-run `qa_deck.py` until **0 errors** and every rendered slide passes visual inspection.

---

### Phase 6 — Paired Speaker Script & Executive Q&A Defense Manual

1. **Author Paired Manual**: Read [`references/speech-and-qa-guide.md`](references/speech-and-qa-guide.md). Generate `<project>_汇报口播讲稿与领导追问QA手册.md` (and write per-slide scripts into native `.pptx` speaker notes via `set_speaker_notes`).
2. **Cross-Verify**: Confirm every spoken figure matches `02_data_ledger.json` and tough Q&A answers cite the exact external provenance and hidden backup slide index (`备查页 Pxx`).
3. **Deliver**: Report paths to both final deliverables (`.pptx` and `.md`), visible/hidden slide counts, QA status, and key ledger figures.

---

## Reference & Script Map

- [`references/narrative-templates.md`](references/narrative-templates.md) — 5-part Investment/Initiation master blueprint (`18–25` visible + `1–3` hidden slides) + Special Proposal & Phase Progress variants.
- [`references/governance-and-copy-rules.md`](references/governance-and-copy-rules.md) — 5 boardroom red lines, bad-vs-good rewrites, `02_data_ledger.json` schema, and 3-tier copy rules.
- [`references/layout-archetypes.md`](references/layout-archetypes.md) — Dynamic template geometry, airy light visual guardrails, and 8 native editable layout archetypes.
- [`references/speech-and-qa-guide.md`](references/speech-and-qa-guide.md) — Executive speaking script pacing and 6-category boardroom Q&A defense matrix.
- [`scripts/extract_template.py`](scripts/extract_template.py) — Reference `.pptx` analyzer (`theme_profile.json`) and OOXML-safe slide cloner.
- [`scripts/boardroom_primitives.py`](scripts/boardroom_primitives.py) — Native `python-pptx` drawing primitives, gradient-header tables, and boardroom archetype builders.
- [`scripts/chart_kit.py`](scripts/chart_kit.py) — 300-DPI transparent CJK-safe `matplotlib` statistical chart generators.
- [`scripts/qa_deck.py`](scripts/qa_deck.py) — Headless LibreOffice/`pdftoppm` renderer plus structural, red-line, and ledger consistency auditor.
