# Paired Deliverable Guide: Verbatim Speaking Script & Leadership Q&A Manual

Every `boardroom-ppt` run produces `<project>_汇报口播讲稿与领导追问QA手册.md` alongside the `.pptx` file, and writes each slide's speaking script into the slide's native PPTX notes pane (`set_speaker_notes`).

---

## 1. Verbatim Executive Speaking Script Rules (`逐页口播讲稿规范`)

1. **Time Calibration (`15–20 分钟过会节奏`)**:
   - Total spoken length for `22–25` visible slides: **`3,200 – 4,200` Chinese characters** (`~220` chars/minute calm executive cadence).
   - Cover / Part dividers: `1–2` transitional sentences (`35–60` chars, `~15s`).
   - Core content slides: `150–200` chars (`~45–55s`).
   - Core financial / capex / resolution slides (`S15, S16, S19, S20, S24`): `200–260` chars (`~60–75s`).
2. **Spoken Boardroom Voice (`汇报体而非朗读体`)**:
   - Never read slide bullets word-for-word. Open each slide with **why this slide matters to the board**, spotlight the **2–3 anchor numbers**, and end with a **page-turn hook** linking naturally to the next slide.
   - Maintain humble, disciplined first-party ownership tone (`“我们算了一笔全成本细账”、“前期已联合摸底实测”、“提请班子审定以下三项决策”`).
3. **Per-Slide Script Format**:
   ```markdown
   ### P16｜投资回报：扣除全周期固定与变动支出，集团四年净利 68 万、3.52 年回本
   - **建议时长**：65 秒（约 230 字）
   - **画面重点提示**：先指顶栏四个核心指标，再点左侧表格第 5–8 行变动成本与税费，最后指右侧折线第 4 年转正点。
   - **口播逐字稿**：
     > 各位领导，收入算完，更关键是把全周期的成本账算死、算透。这一页我们没有只算建设期投入，而是把次年起的云资源续租、软件维保、按批加工与第三方评测变动成本，以及 6% 的增值税全部扣干净了。四年下来，集团 60% 毛分成合计 1,198 万元，扣除全周期总支出及税费 1,130 万元后，累计实现净利润 68 万元，静态回本周期 3.52 年。也就是说，项目不依赖后续持续输血，靠自身经营现金流就能在第四年上半年稳健回本。下面汇报具体的运营落地路径。
   ```

---

## 2. Six-Category Ruthless Boardroom Q&A Defense Matrix (`领导高频尖锐追问备查`)

Prepare **8–12 sharp questions** spanning the 6 classic interrogation angles of SOE Chairmen, General Managers, CFOs, and Chief Compliance Officers.

### Required Answer Formula (`三段式应答法`)
1. **定心丸直答（1 句话）**：先给明确结论（是/否/底线数字），绝不绕弯。
2. **双证据支撑（2–3 个硬数据/外部真源）**：报出政府定额、公开招采对比、POC 实测值或保守折算比例。
3. **翻页调取指引（指向隐藏备查页）**：明确提示 `“如需查看明细公式/子系统人月表，可现场调出隐藏备查第 X 页”`。

---

### The Six Mandatory Interrogation Angles

1. **合规与安全底线追问（纪委/法务/分管安全领导必问）**
   - *典型问法*：“原始敏感数据万一流出去了谁担责？合规边界怎么从技术上锁死，而不是靠合同君子协定？”
   - *防守要点*：重申“域内部署、原始不出域、独立第三方国标评测不达标不出库、唯一加密通道交付、全程追溯标识留痕”物理闭环；引用前期 POC 实测达标数据。
2. **定价依据与销量真实性追问（总经理/业务分管领导必问）**
   - *典型问法*：“单价定 X 元市场认不认？首年销量是不是拍脑袋拍出来的，卖不掉怎么办？”
   - *防守要点*：报出外省集采/公开招采锚点单价（证明取的是纯基础品审慎地板价，未透支高溢价标注收入）；对齐前期真实意向客户需求池（证明首年目标仅占已摸排需求池的 30%–40%，且有免费小样试吃转化机制）。
3. **全成本漏项与悲观回本敏感性追问（总会计师/财务总监必问）**
   - *典型问法*：“第二年以后的云租赁、运维、每卖一单的加工评测费都算进去了吗？如果收入打八折，回本周期会拖到几年？”
   - *防守要点*：逐项报出次年固定运维上限、云续租及“标品一数多卖摊薄 vs 定制单据实计费”变动成本逻辑；调用**隐藏备查敏感性测算页**报出悲观情景现金流平衡点与分批投建止损机制。
4. **投资概算水分与同类比价追问（审计/投资部/董事长必问）**
   - *典型问法*：“软件开发为什么要这么多钱？市场上现成产品买一套不行吗？比外地同类项目贵还是便宜？”
   - *防守要点*：报出财政厅信息化预算定额人月单价与核定人月数（指引调出**隐藏备查人月明细页**）；列举 3 个国内公开中标同类项目金额（证明本概算仅为同类项目的 1/2 至 1/4），且锁定全部定制源码、核心算法与二开权，避免后续被厂商卡脖子收过路费。
5. **编制膨胀与后续亏损兜底追问（组织人事/分管运营领导必问）**
   - *典型问法*：“新开这个业务又要招多少人？首年万一没跑通，是不是留下一摊固定人工包袱？”
   - *防守要点*：强调首年**零新增社招编制**——仅内部调配 2 名专职骨干，法务/财务/安全全部复用集团现有中台，技术实施与评测按单外采并已含在预算内；后续增编严格与年度营收达标挂钩。
6. **政府协调卡点与招采公平性追问（党委书记/董事长必问）**
   - *典型问法*：“外部主管部门的授权和分成备案什么时候能批下来？招采怎么保证选到真能干活的团队而不是围标转包？”
   - *防守要点*：汇报前期公函往来与沟通进度，明确本次提请集团出面协调的具体节点；说明公开招采将设置严格的“成熟底座能力 + 现场真实样本 POC 实测达标”刚性技术门槛，合同付款按终验与质保分期挂钩。
