# Boardroom Governance Red Lines, Data Ledger & Copy Rules

## 1. The Five Boardroom Governance Red Lines (`过会五条铁律`)

### Red Line 1: Controllable Operational Risks Only (`风险定性铁律`)
In SOE and government executive reviews, unresolved **compliance defects** (`合规硬伤`) or **system security vulnerabilities** (`系统安全漏洞 / 数据泄露隐患`) are immediate veto triggers—projects with compliance or safety flaws cannot be approved for launch.
- **Target**: Treat compliance and data security as **completed architectural prerequisites** verified in PART 02 (e.g., in-domain processing, national-standard evaluation pass, zero raw data egress). In the risk mitigation block, present only **controllable operational and coordination risks**:
  1. Customer procurement cycle slower than expected → mitigate via small trial samples (`2,000–3,000` units) and anchor repeat buyers.
  2. Multi-institution supply batching cadence → mitigate via phased batch authorization starting with top high-volume institutions.
  3. Downstream price compression on basic SKUs → mitigate via tiered high-value specialty packages in Years 2–3.

| Pattern | Example Phrasing |
| :--- | :--- |
| **Veto Trigger (Eliminate)** | “风险一：患者隐私泄露与合规违法风险；风险二：平台算法脱敏不彻底导致系统安全漏洞。” |
| **Boardroom Standard (Use)** | “风险一：下游采购决策周期偏长 → 以千例免费小样加速验证签约；风险二：跨机构批次供数节奏波动 → 首期优先锁定头部高产机构成熟模态。” |

---

### Red Line 2: Authoritative Latest Policies & Multi-Round Provenance (`权威政策多轮核查与带文号引用铁律`)
Every cited policy, price assumption, engineering unit rate, and peer project comparison must be grounded in **verifiable official primary sources** and survive live executive questioning (`“这份文件全称和文号是什么？”` / `“这个数哪来的？”`).

1. **Authoritative Official Websites First (`权威官网检索、国家级优先`)**:
   - Prioritize **national-level latest effective policies** from official `.gov.cn` portals first:
     - 中央及国务院：`www.gov.cn`（中国政府网政策文件库/国务院公报）
     - 国家部委：`www.ndrc.gov.cn`（国家发改委）、`www.nda.gov.cn`（国家数据局）、`www.mof.gov.cn`（财政部）、`www.miit.gov.cn`（工信部）、`www.sasac.gov.cn`（国务院国资委）、`www.nhc.gov.cn`（国家卫健委）、`www.nhsa.gov.cn`（国家医保局）等对应行业主管部委官网
   - Pair national policies with **latest provincial & municipal implementing policies** from provincial/municipal People's Government (`*.gov.cn`) or department official websites to form a rigorous **`国家 → 省 → 市`** vertical alignment chain.
   - **Strictly forbidden**: Relying on model memory, self-media articles, WeChat summary posts, or unverified secondary blogs as policy sources.
2. **Three-Round Verification Closed Loop (`三轮交叉核查闭环`)**:
   - **Round 1 (Official Retrieval)**: Run `scripts/verify_policies.py search --keywords "<主题词>"` and/or targeted `site:gov.cn` official searches to find the **latest effective** national and local policies (check whether newer circulars supersede older ones).
   - **Round 2 (Primary-Source Page Verification)**: Open/fetch the actual official `.gov.cn` URL (or run `scripts/verify_policies.py verify --url ...`) and verify **4 exact fields verbatim**:
     1. 准确文件全称 (`《……》`)
     2. 准确发文字号（如 `国办发〔2026〕34号`、`发改数据〔202X〕XX号`；若官方发布件确实无公开文号如部分中办国办印发文件，须如实核验发文机关与准确印发日期，**绝不杜撰假文号**）
     3. 发文机关与准确发布/成文日期 (`YYYY-MM-DD`)
     4. 与本项目直接相关的原文条款摘录 ＋ 官方原文 URL（登记入 `02_data_ledger.json` 的 `policy_citations` 字段）
   - **Round 3 (Pre-Build & QA Cross-Check)**: Run `scripts/verify_policies.py verify --ledger 02_data_ledger.json` before Gate 2 and `scripts/qa_deck.py --ledger 02_data_ledger.json` in Phase 5 to confirm every verified policy's `发文字号` appears **verbatim** on the PPT slides.
3. **Mandatory Document Number on PPT Slides (`制作 PPT 必须附带真实发文字号`)**:
   - Every policy cited on Policy Driver (`S04`), Launch Window (`S08`), Compliance Basis, or Pricing/Cost Benchmark slides **must display its verified `发文字号`** (e.g., in card `right_tag`, table provenance column, or citation pill).
   - **Zero-Hallucination Iron Rule**: If a document number cannot be confirmed on an official `.gov.cn` page after multi-round checks, **never invent or approximate one**—either substitute an officially verified policy that carries a confirmed document number, or flag it at Gate 1/Gate 2 for the user to supply the internal/official document number.
4. **External Price, Cost & Peer Tender Provenance**:
   - **Pricing Basis**: Cite provincial healthcare/public-service procurement catalogs, published exchange transactions, or public hospital/government tender awards (`ccgp.gov.cn` / provincial tender platforms), distinguishing raw/desensitized base products from human-annotated premium products.
   - **Cost & Workload Basis**: Cite official provincial/municipal fiscal IT budgeting circulars (with document number) plus at least **3 public tender award comparisons** (`项目名称 + 公开中标金额 + 建设范围对比`).
   - **Zero Unverifiable Hype**: Remove unattributed consulting slogans ("trillion-yuan market", "industry average 40% net margin"). Use verifiable local inventory audits and signed Letters of Intent (LOIs).

---

### Red Line 3: Single-Source-of-Truth Full-Cycle Ledger (`全周期唯一数据源铁律`)
Board reviewers immediately spot missing cost items or cross-slide mismatches. Build `02_data_ledger.json` **before** drafting slide copy, and account for the complete lifecycle cost structure:
1. **Construction Capex (`建设期总投入`)**: Software/platform R&D + Year-1 cloud/infra lease + system integration (explicitly noting whether standalone data governance fees are excluded or shifted to per-batch variable costs).
2. **Annual Fixed Opex (`次年起固定运维与续租`)**: Year 2–N cloud renewal ceiling + annual software maintenance ceiling (typically `≤10%` of software capex, after Year-1 free warranty).
3. **Variable Cost (`按批/按单变动成本`)**: Per-batch processing, third-party compliance evaluation, and delivery handling—explicitly distinguishing **reusable standard SKUs (`一数多卖，单次加工多次复卖摊薄`)** from **bespoke orders (`定制单按单计费`)**.
4. **Taxes & Revenue Share (`税费与分成`)**: Partner/supplier revenue share (`分成比例`) + VAT (`增值税，如 6%`) and surcharges.
5. **Payback Reconciliation**: Reconcile gross revenue → enterprise retained share → total lifecycle cost & tax → cumulative net profit → exact static payback period (`静态回本年限`, e.g., `3.52 年`).

#### Canonical `02_data_ledger.json` Schema

```json
{
  "project_name": "某市级数据流通利用场景建设（试点）",
  "horizon_years": [2027, 2028, 2029, 2030],
  "policy_citations": [
    {
      "level": "national",
      "title": "国务院办公厅关于加快公共数据资源开发利用的意见",
      "doc_no": "国办发〔2024〕XX号",
      "issuing_agency": "国务院办公厅",
      "pub_date": "2024-10-09",
      "official_url": "https://www.gov.cn/zhengce/content/...",
      "key_clause": "明确公共数据授权运营机制与安全合规边界",
      "verified_rounds": 2
    }
  ],
  "capex": {
    "total_wan": 377.05,
    "software_wan": 280.00,
    "cloud_y1_wan": 69.05,
    "integration_wan": 28.00,
    "person_months": 114.0,
    "unit_rate_wan_per_pm": 2.40,
    "rate_basis": "省级财政政务信息化项目预算定额标准"
  },
  "opex_ceilings": {
    "maintenance_annual_wan": 28.00,
    "cloud_renewal_annual_wan": 69.05,
    "warranty_free_years": 1
  },
  "pricing_and_share": {
    "benchmark_unit_price_yuan": 5.0,
    "price_provenance": [
      "某省医保公开集采基准价 4.95 元/人次",
      "国内三甲医院纯脱敏数据集公开中标单价区间"
    ],
    "supplier_share_pct": 40.0,
    "operator_share_pct": 60.0,
    "vat_rate_pct": 6.0
  },
  "annual_projection": [
    {"year": 2027, "volume_wan": 80.0, "gross_rev_wan": 400.00, "operator_gross_wan": 240.00, "full_cost_and_tax_wan": 491.45, "net_cashflow_wan": -251.45, "cum_cashflow_wan": -251.45},
    {"year": 2028, "volume_wan": 84.0, "gross_rev_wan": 460.00, "operator_gross_wan": 276.00, "full_cost_and_tax_wan": 197.26, "net_cashflow_wan": 78.74, "cum_cashflow_wan": -172.71},
    {"year": 2029, "volume_wan": 92.0, "gross_rev_wan": 529.00, "operator_gross_wan": 317.40, "full_cost_and_tax_wan": 212.14, "net_cashflow_wan": 105.26, "cum_cashflow_wan": -67.45},
    {"year": 2030, "volume_wan": 100.0, "gross_rev_wan": 608.35, "operator_gross_wan": 365.01, "full_cost_and_tax_wan": 229.56, "net_cashflow_wan": 135.45, "cum_cashflow_wan": 68.00}
  ],
  "totals_4yr": {
    "gross_rev_wan": 1997.35,
    "operator_gross_wan": 1198.41,
    "total_outflow_and_tax_wan": 1130.41,
    "cum_net_profit_wan": 68.00,
    "static_payback_years": 3.52
  }
}
```

---

### Red Line 4: Quarter-Level Year-1 Execution & Lean Staffing (`首年写实与轻量化人力铁律`)
Executives distrust hockey-stick 5-year curves with vague Year-1 execution or bloated new hiring requests.
- **Year-1 Granularity**: Break Year 1 into **Q1–Q4 concrete actions and deliverables** (e.g., Q1 authorization & tender → Q2 in-domain deployment & 4 standard SKUs → Q3 trial sample distribution & first 4 anchor contracts → Q4 batch delivery, settlement & Year-2 pipeline).
- **Demand Anchoring**: Map Year-1 sales targets directly to specific segments of the pre-surveyed customer demand pool (showing exact conversion ratio, e.g., converting `39.6%` of surveyed demand).
- **Lean Org Structure**: Structure operations into three clean branches:
  1. **专职牵头·直接执行**：Year-1 `2` dedicated staff via **internal transfer (`内部调配`)** (1 Product/Ops + 1 Commercial BD).
  2. **中台复用·零增人力**：Legal compliance, finance settlement, and security audit covered by existing corporate functional departments (`兼岗协同`).
  3. **外部协同·按需外采**：Platform vendor, data brokers, and independent third-party evaluators funded strictly within approved project/batch budgets.
  - State explicit headcount gating: expand headcount gently (`2 → 3 → 4` staff) **only after annual revenue milestones are hit**.

---

### Red Line 5: Minutes-Ready Resolution Closing (`纪要级提请审议收口铁律`)
The final visible slide (`提请审议事项`) must read like draft board resolution text that leadership can approve item-by-item:
- **01 决策一｜同意项目/场景试点立项**：明确建设主体、覆盖范围，并将核心安全合规红线（如“原始数据不出域、权属不改变、使用不超授权”）正式写入立项批复文件。
- **02 决策二｜核定建设期投资概算与运营预算口径**：明确建设期概算上限（总计及三大分项金额），明确次年起年度运维上限、云续租上限及按批变动成本纳入年度经营预算据实核销。
- **03 决策三｜授权组织公开招采与锁定资产权益**：明确依法依规公开招采（设成熟产品与 POC 验证门槛，实际支出以中标合同为准），锁定交付周期、全部定制源码、核心算法文档、二开权及首年免费质保。
- **04 协调事项｜对外授权备案与对内运营考核机制**（以暖琥珀色与前三项决策视觉区分）：明确需集团层面出面协调外部主管部门出具的授权函/分成备案，以及对内专职人员调配与季度考核指标（合规零事故、回款额、客户复购率）。

---

## 2. Zero-Fluff, Non-Bureaucratic Three-Tier Copy Rules (`去废话·去官腔·三层表达规范`)

Read [`references/officialese-copy-guide.md`](officialese-copy-guide.md) before drafting `03_slide_copy.md`. Keep the **concise density and precision** of formal documents while **avoiding stiff bureaucratic clichés** (`深入贯彻落实 / 强化顶层设计 / 抓实抓细 / 多措并举 / 建立健全长效机制`) and **AI/internet buzzwords** (`痛点 / 引爆 / 全面赋能 / 毋庸置疑 / 综上所述`). Business, technical, financial, and roadmap slides must read like crisp, direct plain-Chinese briefing speech to a chairman; reserve formal wording strictly for **verified policy citations** and the **S24 minutes-ready resolutions**:

1. **Three Cuts Discipline (`三刀删字律`)**: Strip both AI/marketing fluff and empty bureaucratic clichés; drop repeated project subjects inside body cards/tables; ensure every bullet carries a concrete action, metric, verified document number, or deliverable.
2. **Tier 1 — Conclusion-First Header Title (`1 行，≤32 字`)**
   - Format: `主题词：核心判断＋关键数字/边界`.
   - *Weak*: `投资回报分析`
   - *Strong*: `投资回报：扣完运维与税费，四年净利 68 万、3.52 年回本`
3. **Tier 2 — Lead Framing Strip or Section Pill (`1 句，24–48 字`)**
   - One crisp plain-Chinese framing clause (`前提/抓手＋核心结论`) or two section pills (`一、...` / `二、...`), never repeating the header title verbatim.
4. **Tier 3 — Structured Card / Table / Node Body (`粗体锚点 ＋ 大白话实义短句`)**
   - Card bullets: **`[4–6 字直白粗体锚点]`** ＋ `12–22 字实干短句（含动作/数值/文号/产出）`. Sibling cards keep **parallel anchor length**.
   - Native table cells: `≤18` chars per cell (numbers, concise labels, verified document numbers, or tender provenance).
   - Maximum **3–4 bullets per card**, **1–2 lines per bullet**, **zero paragraphs over 3 lines** anywhere on a slide.
