# Deliverable 1 Guide: Cohesive Slide-by-Slide Speaking Script (`逐页连贯演讲稿撰写规范`)

Every `boardroom-ppt` run delivers **`<项目名称>_逐页演讲稿.md`** alongside the editable `<项目名称>.pptx`, and writes each slide's speaking script directly into the slide's native PPTX notes pane (`set_speaker_notes`).

---

## 1. Two Hard Requirements for the Speaking Script

1. **Core-Idea Title on Every Slide (`每页必有标题点明本页核心思想`)**:
   - Every slide section in the script opens with `### 第 XX 页｜<一句话点明本页核心思想的标题>` plus an explicit `**本页核心思想**` line distilling why this slide exists in one sentence.
2. **Whole-Deck Narrative Continuity (`全篇是一个整体，前后叙述逻辑必须连贯`)**:
   - Treat the deck as **one continuous story**, never `N` isolated page descriptions stitched together.
   - Open the document with a **《全篇叙事主线图》** showing how the logical chain flows from opening context → evidence/diagnosis → solution/architecture → benefits/numbers → action ask.
   - Every slide (from Slide 2 onward) must open by naturally **picking up the thread from the previous slide** (`承上`) and close with a **forward transition hook** (`启下`) into the next slide.

---

## 2. Perspective & Voice Adaptation (`对齐 Step 2 确认的汇报视角与对象`)

Match the spoken tone strictly to the **Audience (`汇报对象`)** and **Perspective (`演讲视角`)** confirmed in Step 2:

| Step 2 确认的演讲视角 | 称谓与站位特征 | 典型过渡与收口语感 |
| :--- | :--- | :--- |
| **甲方投资 / 立项审议视角** | 以建设与运营责任主体自居（“我们算透了全周期成本账”、“提请班子审定”） | 聚焦投多少、怎么控风险、几年回本、需要拍板哪几条 |
| **乙方方案汇报 / 投标交付视角** | 以客户业务目标为中心（“围绕贵单位现有底座”、“我们提供全套源码移交保障”） | 聚焦对客户痛点的理解、方案匹配度、同类落地案例与交付承诺 |
| **下属向上级领导专项工作汇报** | 结论先行、客观务实（“向领导汇报三项进展与两个卡点”、“需请领导协调”） | 聚焦目标达成度、关键依据、备选方案利弊与请示拍板事项 |
| **跨部门 / 外部协同沟通视角** | 共赢清晰、权责分明（“双方接口界面如下”、“本阶段各自交付物”） | 聚焦分工泳道、时间节点对齐与联调保障机制 |

---

## 3. Required Markdown Structure for `<项目名称>_逐页演讲稿.md`

```markdown
# 《{项目名称}》PPT 逐页连贯演讲稿

- **汇报主题**：{Step 2 确认主题}
- **汇报对象**：{Step 2 确认对象}
- **演讲视角**：{Step 2 确认视角}
- **总页数与预计时长**：正文 {N} 页（预计约 {M} 分钟，按 ~220 字/分钟稳健语速测算）
- **全篇叙事主线**：{用 2–3 句话串起整套 PPT 从“为什么做 → 怎么做 → 账怎么算 → 怎么落地”的完整逻辑闭环}

---

### 第 01 页｜{封面标题：点明汇报事项与核心目标}
- **本页核心思想**：开场点题，向听众明确本次汇报要解决的核心议题与预期目标。
- **前后衔接**：【开篇立题】→ 引出第 02 页全篇汇报框架。
- **演讲逐字稿**：
  > 各位领导好，今天围绕《……》向大家做专题汇报。本次汇报核心想讲清楚三件事：……下面先看一下整体汇报脉络。

---

### 第 XX 页｜{点明本页核心思想的结论式标题}
- **本页核心思想**：{一句话点透本页核心判断}
- **前后衔接**：【承接上页】承接第 {XX-1} 页提出的…… → 【引出下页】既然方向明确，下一页重点看具体如何落地/测算。
- **画面配合提示**：{先指哪组数据/图表，再落到哪个结论框}
- **演讲逐字稿**（150–240 字，自然口语，拒绝照念屏幕字条）：
  > {承上过渡句} + {核心论据与 2–3 个关键锚点数字/政策文号解读} + {启下钩子句}
```

---

## 4. Optional Boardroom Q&A Defense Appendix (`高频追问备查附录`)

When the confirmed audience in Step 2 is an **approval committee, board, leadership review, or bid evaluation panel**, append a concise **《附：高频尖锐追问应答备查》** (`6–10` questions covering compliance/safety, pricing & demand basis, lifecycle cost & sensitivity, peer cost comparison, staffing, and coordination dependencies) using the 3-step answer formula:
1. **一句话定心丸直答**（给结论与底线数字）；
2. **双硬核证据支撑**（报出核验政策文号、公开招采对标或实测值）；
3. **备查页指引**（如有隐藏备查页，注明对应页码）。
