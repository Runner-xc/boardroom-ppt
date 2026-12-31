# Boardroom PPT (`boardroom-ppt`)

面向 Antigravity、Codex、Claude Code、Gemini CLI、OpenClaw 等支持 `SKILL.md` 的 Agent 的 **100% 原生可编辑汇报 PPT 与连贯演讲稿生成 Skill**。

它可将用户提供的多份原始材料梳理为**资料关系图谱**，结合**权威官网政策/标准/法规（多轮核查附带真实文件号）与分页针对性市场调研**规划大纲与视觉编排，经模板确认与 **1 页样张确认**后，同步交付两份核心成果：

1. **完整版可编辑 PPT（`<项目名称>.pptx`）**：所有文本框、卡片、表格、流程图、架构图、路线图、泳道图、鱼骨图、甘特图、对比效果图均为 PowerPoint / WPS 原生可编辑对象；统计图表采用 300 DPI 同色系透明底高清图嵌入。
2. **PPT 每一页连贯演讲稿（`<项目名称>_逐页演讲稿.md`）**：每一页均带点明核心思想的标题，全篇按统一主线编写，页与页之间具备明确的【承上】【启下】连贯叙事逻辑，并自动写入 `.pptx` 每页备注区。

---

## 核心特点

- **100% 原生可编辑（Native OOXML）**：杜绝整页静态图片不可改字的问题，上会前微调数据、措辞或配色直接在 PowerPoint / WPS 中即改即用。
- **九步闭环交互工作流**：从材料图谱梳理 → 四要素定位确认 → 政策/市场调研与大纲确认 → 素材盘点与缺项协商 → 模板解析与风格确认 → 1 页样张确认 → 全量生成与质检，关键节点均经用户拍板，避免整套返工。
- **多视角与多场景自适应**：支持甲方投资/立项审议、乙方方案汇报/投标、下属向上级专项工作汇报、跨部门协同与阶段复盘等不同汇报视角。
- **权威政策多轮核查＋必带文件号**：内置 `scripts/verify_policies.py`，优先检索国家级及地方权威官网（`*.gov.cn`）最新现行政策、国标/行标与法规，多轮核验并在 PPT 中附带准确文件号/令号/标准号（如 `国办发〔2026〕34号`、`国令第809号`），杜绝编造文号。
- **去废话、去官腔、字字有实义**：剔除 AI 互联网黑话（`痛点/引爆/全面赋能/毋庸置疑`）与生硬红头文件套话（`深入贯彻落实/强化顶层设计/抓实抓细/多措并举`），用精炼直白的实干语言和真实数据表达。
- **全谱系原生结构图与统计图表**：
  - **原生矢量结构图**：业务流程图、多层架构图、实施路线图、跨主体泳道图、因果鱼骨图、排期甘特图、前后对比效果图、示例样例框、带文号政策卡、渐变/实底表头数据表、决议拍板卡；
  - **300 DPI 透明底统计图**：收支与现金流柱折图、饼状图、环形图、矩阵热力图、横向排名条形图、红线阈值仪表盘。
- **三种模板与风格来源**：支持 **① 动态解析用户提供的 `.pptx` 模板**、**② 提取用户上传的风格模板参考图（PNG/JPG）生成模板**、**③ 直接选用内置 6 套固定 `.pptx` 模板库（`templates/*.pptx`）**，并支持沉淀个人专属风格库（`~/.boardroom-ppt/`）。
- **自动化渲染与质量巡检**：内置 `scripts/qa_deck.py`，调用 LibreOffice + Poppler 逐页导出高清 PNG，自动巡检排版重叠、标题折行、废话/官腔禁词、政策文号与核心数据一致性。

---

## 安装与更新

### 一句话 Agent 指令（推荐）

**安装**：直接发给你的 Agent（Antigravity / Codex / Claude Code / Gemini CLI 等）：

```text
请帮我安装 boardroom-ppt skill，仓库地址是：https://github.com/Runner-xc/boardroom-ppt
```

**更新**：

```text
请帮我更新 boardroom-ppt skill 到最新版本，仓库地址是：https://github.com/Runner-xc/boardroom-ppt
```

---

### 命令行安装与更新

#### 1. 克隆仓库并一键软链注册到全局 Agent 目录

```bash
git clone https://github.com/Runner-xc/boardroom-ppt.git
cd boardroom-ppt
pip install -r requirements.txt
chmod +x install.sh
./install.sh
```

`install.sh` 会自动将本仓库软链至 `~/.gemini/config/skills/boardroom-ppt`、`~/.agents/skills/boardroom-ppt`（若本机存在 `~/.claude` 或 `~/.codex` 亦同步软链）。

#### 2. 使用 `skills` CLI 安装到指定 Agent

```bash
# Codex
npx -y skills@latest add Runner-xc/boardroom-ppt --skill boardroom-ppt --agent codex --global

# Claude Code
npx -y skills@latest add Runner-xc/boardroom-ppt --skill boardroom-ppt --agent claude-code --global
```

#### 3. 安装高清渲染巡检依赖（推荐，用于 1 页样张预览与全稿视觉自检）

```bash
# macOS
brew install --cask libreoffice
brew install poppler

# Ubuntu / Debian
sudo apt-get install -y libreoffice poppler-utils
```

#### 4. 命令行更新

```bash
# 软链安装方式：在仓库目录拉取最新代码即可全局生效
cd /path/to/boardroom-ppt && git pull
```

> 个人保存的自定义风格存放于 `~/.boardroom-ppt/`（位于 skill 目录之外），更新或重装 skill 不会丢失。

---

## 使用方法

### 1. 对话调用示例

调用时直接附上你的原始材料，Agent 会按 9 步标准流程逐步推进并在关键节点向你确认：

**示例 A：附带多份资料从头制作汇报 PPT 与演讲稿**
```text
请使用 boardroom-ppt skill 帮我制作一套汇报 PPT 和逐页演讲稿，材料如下：
1. /path/to/项目方案初稿.docx
2. /path/to/预算与收益测算.xlsx
3. /path/to/试点测试报告.md
```

**示例 B：指定汇报视角与内置模板风格**
```text
用 boardroom-ppt 把 /path/to/改造方案.pdf 做成向集团分管领导汇报的 15 页 PPT（下属向上级专项汇报视角），
风格选用内置模板库的「麦肯锡咨询灰」，同步输出连贯的逐页演讲稿。
```

**示例 C：乙方客户方案汇报（结合用户自身 `.pptx` 模板或风格参考图）**
```text
请调用 boardroom-ppt，基于 /path/to/需求纪要.md 和 /path/to/产品白皮书.docx，
以「乙方方案汇报视角」制作 16 页解决方案 PPT，模板使用 /path/to/公司标准母版.pptx。
```

---

### 2. 九步工作流说明

```mermaid
flowchart TD
    S1["1. 解析附带材料<br/>总结核心思想与资料关系图谱"] --> S2["2. 确认定位要素<br/>主题(提供候选) / 汇报对象 / 演讲视角 / 正文页数"]
    S2 --> S3["3. 权威政策标准法规多轮核查(带文号) + 分页市场调研<br/>输出详尽大纲(中心思想 + 内容编排 + 主要内容)并确认"]
    S3 --> S4["4. 按大纲搜集素材<br/>缺项向用户索要；无法提供则协商替代方案"]
    S4 --> S5["5. 索要参考 PPT 模板<br/>解析母版结构与色板样式"]
    S5 --> S6["6. 确认 PPT 风格<br/>用户母版 / 风格参考图 / 内置固定模板库(templates/*.pptx)"]
    S6 --> S7["7. 生成 1 页样例 PPT<br/>渲染高清预览图交用户确认"]
    S7 --> S8["8. 制作全量可编辑 PPT<br/>逐页渲染与质量/文号/数据一致性巡检"]
    S8 --> S9["9. 最终交付<br/>完整版可编辑 PPTX + 前后连贯的逐页演讲稿"]
```

任务执行过程中会在工作目录生成清晰的过程与交付文件：

```text
{工作目录}/
├── 01_material_map.md                         # Step 1：各材料核心摘要与 Mermaid 资料关系图谱
├── 02_research_and_outline.md                 # Step 3：权威政策(带文号)+市场调研 + 逐页中心思想与内容编排大纲
├── 03_asset_manifest.md                       # Step 4：素材盘点清单与缺项替代方案
├── 03_data_ledger.json                        # Step 4：唯一核心数据与核验政策文号台账
├── sample_slide.pptx / sample_render/         # Step 7：1 页样例 PPT 及高清渲染图
├── 04_slide_copy.md                           # Step 8：全量逐页精炼文案
├── qa_render/                                 # Step 8：全稿逐页渲染 PNG 与 qa_report.json 质检报告
├── {项目名称}.pptx                             # Step 9 交付物 1：100% 原生可编辑完整版 PPT（含每页备注）
└── {项目名称}_逐页演讲稿.md                     # Step 9 交付物 2：每页带核心思想标题、前后逻辑连贯的完整演讲稿
```

---

### 3. 常用脚本命令参考

```bash
# 检索中国政府网最新国家级政策并提取官方发文字号/令号与原文链接
python3 scripts/verify_policies.py search --keywords "数据要素,公共数据,人工智能" --limit 10

# 对台账中的政策引用执行多轮官方域名与发文字号原文核查
python3 scripts/verify_policies.py verify --ledger build/03_data_ledger.json

# 解析用户提供的参考 PPTX 模板
python3 scripts/extract_template.py --pptx path/to/template.pptx --out-dir build/template_profile

# 查看全部可用模板风格 / 重新生成固定 PPTX 模板库（templates/*.pptx）
python3 scripts/style_presets.py list
python3 scripts/build_template_library.py --all-builtin

# 由风格参考图提取的 JSON Spec 生成定制 PPTX 模板
python3 scripts/build_template_library.py --from-spec build/custom_style.json --out-pptx build/custom_template.pptx --save-to-library

# 渲染样例或全量 PPT 并执行质量巡检
python3 scripts/qa_deck.py --pptx build/sample_slide.pptx --out-dir build/sample_render --allow-sample
python3 scripts/qa_deck.py --pptx build/final_deck.pptx --ledger build/03_data_ledger.json --expected-slides 16 --out-dir build/qa_render
```

---

## 样例模板图展示（内置固定模板库 `templates/*.pptx`）

项目内置 **6 套原生可编辑 `.pptx` 固定模板**（定义规范见 [`references/template-library-spec.md`](references/template-library-spec.md)）。每张预览图均展示了该风格下一套完整 **12 页通用示例 PPT（1 封面 → 2 目录 → 3 背景 → 4 流程图 → 5 架构图 → 6 饼图与热力图 → 7 测算表与柱折图 → 8 前后对比图 → 9 协同泳道图 → 10 诊断鱼骨图 → 11 排期甘特图 → 12 封底）** 的真实渲染总览效果：

| 国企科技蓝（[`templates/soe-tech-blue.pptx`](templates/soe-tech-blue.pptx)） | 党政庄重红（[`templates/party-gov-red.pptx`](templates/party-gov-red.pptx)） |
| --- | --- |
| ![国企科技蓝](assets/style-previews/soe-tech-blue.png) | ![党政庄重红](assets/style-previews/party-gov-red.png) |
| 冰灰浅底 + 科技蓝靛渐变表头 + 悬浮白卡<br>**适用**：国企立项审议、数字化与数据要素方案、产投项目评审 | 暖象牙白底 + 中国红主色 + 克制哑光金细线<br>**适用**：党政机关汇报、党委会专题审议、重大民生工程与年度部署 |
| **麦肯锡咨询灰（[`templates/mckinsey-consulting.pptx`](templates/mckinsey-consulting.pptx)）** | **政企生态青（[`templates/gov-teal-modern.pptx`](templates/gov-teal-modern.pptx)）** |
| ![麦肯锡咨询灰](assets/style-previews/mckinsey-consulting.png) | ![政企生态青](assets/style-previews/gov-teal-modern.png) |
| 纯白画布 + 深墨蓝主色 + 精密细线零阴影<br>**适用**：战略规划、商业模式论证、市场竞争对标、经营复盘 | 薄荷浅底 + 深青碧主色 + 湖青辅色<br>**适用**：医疗健康/卫健医保、双碳绿色能源、智慧城市与科研汇报 |
| **投行资本深蓝（[`templates/ib-navy-gold.pptx`](templates/ib-navy-gold.pptx)）** | **极简雅致炭（[`templates/minimal-slate.pptx`](templates/minimal-slate.pptx)）** |
| ![投行资本深蓝](assets/style-previews/ib-navy-gold.png) | ![极简雅致炭](assets/style-previews/minimal-slate.png) |
| 淡银灰底 + 普鲁士深蓝 + 香槟金截线<br>**适用**：基金投委会（IC）、并购重组/混改、财务尽调与银企对接 | 暖白画布 + 深炭灰主墨 + 钴蓝单点高亮<br>**适用**：技术架构评审、AI/软件产品方案、乙方技术汇报与工程复盘 |

---

## License

MIT License
