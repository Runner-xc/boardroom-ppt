# Boardroom PPT (`boardroom-ppt`)

**政企高层决策汇报与立项过会 PPT 工程化 Agent Skill 及原生组件库**  
*100% Native-Editable Executive Boardroom PPTX Workflow for SOE, Government & Corporate Decision Reviews*

---

## 为什么需要 `boardroom-ppt`？

目前常见的 AI 生成 PPT 工具在面对**国企党委会/董事会立项审议、政企重大专项汇报**时存在两大硬伤：

1. **整页 AI 生图路线不可编辑**：领导临上会前要求“把回本周期或概算表里一个数改一下”，整张图只能重抽盲盒，字体发虚且无法契合单位既有正式母版。
2. **传统大纲转 PPT 路线偏“乙方推销”且像贴 Word**：满屏名词标签标题、大段灰字堆砌、财务只算建设费漏算全周期变动成本、风险栏自曝“合规硬伤”，上会即被挑战返工。

`boardroom-ppt` 将实战打磨验证的**政企一把手投资决策叙事逻辑**、**三道刚性拍板卡点**、**五条过会内容铁律**与 **`python-pptx` 原生矢量排版引擎**封装为一套标准化、可长期演进的 Agent Skill。

---

## 核心特性

- **动态母版提取，零硬编码企业绑定**：不内置固定企业母版。每次运行由 `scripts/extract_template.py` 动态解析你上传的参考 `.pptx`，自动提取页眉母版、Logo、标题渐变与品牌色板。
- **100% 原生可编辑（Native OOXML）**：文字框、悬浮阴影卡片、渐变表头数据表、五节点参与方流程图、周级实施时间轴、纪要级提请审议卡全部为 PowerPoint / WPS 原生可编辑对象；仅复杂统计图表采用 300 DPI 同色系透明底高清图嵌入。
- **主模板 ＋ 两套场景变体**：以**“项目立项与投资审议汇报”**（五段式·18–25 页正文 + 1–3 页 `show="0"` 隐藏备查页）为核心，附带**“专项方案汇报”**与**“阶段进展复盘汇报”**两套裁剪变体。
- **三道刚性确认卡点（防返工）**：
  1. **Gate 1**：确认大纲、每页单行结论标题与合规术语红线；
  2. **Gate 2**：确认全周期唯一数据源台账（`02_data_ledger.json`）、外部政府/公开招采真源与逐页三层精简文字稿；
  3. **Gate 3**：先原生渲染 **2 页代表样张 PNG** 确认视觉留白密度，通过后再批量生成全稿。
- **五条过会红线与自动化渲染巡检**：内置 `scripts/qa_deck.py`，自动调用 LibreOffice + Poppler 导出高清 PNG 并扫描贴图表格、标题折行、Word 文字墙、一票否决风险词与跨页数字不一致。
- **标配双交付物**：每次生成可编辑 `.pptx` 的同时，同步输出**《逐页口播讲稿 ＋ 领导高频尖锐追问 Q&A 防守手册.md》**（并与隐藏备查页联动）。

---

## 仓库目录结构

```text
boardroom-ppt/
├── SKILL.md                                   # Agent 主控工作流协议（触发条件、五条铁律、六阶段三卡点）
├── install.sh                                 # 一键软链安装至全局 Agent Skills 目录
├── requirements.txt                           # Python 依赖（python-pptx, lxml, matplotlib, Pillow）
├── docs/
│   └── 政企高层决策汇报PPT制作SOP手册.md        # 人类可读版完整 SOP 手册（供个人复盘与团队协作参考）
├── references/
│   ├── narrative-templates.md                 # 五段式立项过会主模板 + 专项方案 / 阶段进展两套变体
│   ├── governance-and-copy-rules.md           # 过会五条铁律、正反改写示例、唯一数据台账 Schema 与三层文案规范
│   ├── layout-archetypes.md                   # 动态母版坐标网格、高层浅色审美防黑块准则与 8 大原生版式原型
│   └── speech-and-qa-guide.md                 # 15-20 分钟口播讲稿配速规范与 6 大类高层尖锐追问防守矩阵
├── scripts/
│   ├── extract_template.py                    # 动态提取参考 PPTX 色板/页眉信息（theme_profile.json）与安全克隆基准页
│   ├── boardroom_primitives.py                # 100% 原生卡片、纵向渐变表头表格、业务流程链、时间轴与审议卡绘制引擎
│   ├── chart_kit.py                           # 300 DPI 中文字体自适应透明背景统计图表生成器（回本柱折图/环形图/仪表盘）
│   └── qa_deck.py                             # Headless PDF/PNG 渲染导出 + 可编辑性/文字密度/红线词/台账一致性巡检器
└── tests/
    └── test_toolkit.py                        # 端到端自动化冒烟测试（模板提取 → 原生构建 → 图表嵌入 → QA 渲染核验）
```

---

## 快速安装

### 1. 环境依赖

```bash
pip install -r requirements.txt
```

如需运行 `scripts/qa_deck.py` 自动导出高清 PNG 渲染图进行视觉巡检，建议安装 LibreOffice 与 Poppler（macOS）：

```bash
brew install --cask libreoffice
brew install poppler
```

### 2. 一键软链注册全局 Skill

执行安装脚本后，仓库将自动软链至 `~/.gemini/config/skills/boardroom-ppt` 与 `~/.agents/skills/boardroom-ppt`（若存在 `~/.claude` 或 `~/.codex` 亦自动同步软链），后续在仓库内修改或 `git pull` 即刻全局生效：

```bash
chmod +x install.sh
./install.sh
```

---

## 使用方法

在支持 Agent Skills 的客户端（Antigravity / Gemini CLI / Codex / Claude Code）中，直接上传你的**参考 PPT 模板（`.pptx`）**与**项目方案/测算素材**，即可自动触发或点名调用：

> **示例指令**：  
> “用 `boardroom-ppt` 帮我把这份初步设计方案和前期摸底数据做成提交集团党委会审议的立项汇报 PPT，风格按我上传的 `参考模板.pptx` 提取。”

Agent 将严格按照 **Gate 1（定大纲与结论标题）→ Gate 2（锁全周期数据台账与逐页三层文字稿）→ Gate 3（出 2 页高清样张确认密度）→ 全稿原生生成与渲染自检 → 同步交付口播讲稿与领导追问 Q&A 手册** 的工程化流程推进。

---

## 核心脚本命令行参考

```bash
# 1. 动态解析参考 PPTX 模板，提取 theme_profile.json
python3 scripts/extract_template.py --pptx path/to/template.pptx --out-dir build/profile

# 2. 按基准页索引序列安全克隆空白骨架 PPTX（保留完整母版、页眉 Logo 与渐变 XML）
python3 scripts/extract_template.py --pptx path/to/template.pptx --clone-slides 1,2,3,4,4,25 --out-pptx build/skeleton.pptx

# 3. 渲染全套高清 PNG 并执行原生可编辑性、文字墙、红线词与数据台账一致性巡检
python3 scripts/qa_deck.py --pptx build/final_deck.pptx --ledger build/02_data_ledger.json --out-dir build/qa_render

# 4. 运行端到端自检测试
python3 tests/test_toolkit.py
```

---

## License

MIT License
