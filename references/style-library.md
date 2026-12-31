# Style Library & Custom Style Persistence (`视觉风格库与企业风格沉淀指南`)

Read this guide when:
- The user does **not** supply a reference `.pptx` template and wants to choose from built-in boardroom visual styles;
- The user asks to list, preview, or switch styles; or
- The user asks to **save** an extracted corporate `.pptx` template style or customized palette into their persistent personal/enterprise style library for future decks.

---

## 1. Three Visual Styling Modes

`boardroom-ppt` supports three mutually compatible visual styling modes, all producing **100% native-editable OOXML `.pptx`** slides:

| Mode | When to Use | Source of Truth |
| :--- | :--- | :--- |
| **Mode A：用户提供 `.pptx` 模板** | Step 5 user uploads a corporate/unit `.pptx` template. | `scripts/extract_template.py` → `theme_profile.json` + cloned benchmark slides |
| **Mode B：用户提供风格模板参考图** | Step 6 user uploads a slide screenshot / style image (`PNG/JPG`). | Extract palette & layout tokens per [`references/template-library-spec.md`](template-library-spec.md) → `scripts/build_template_library.py --from-spec` |
| **Mode C：选用项目固定模板库** | Step 6 user selects one of the 6 fixed `.pptx` templates shipped in `templates/*.pptx` (or user library `~/.boardroom-ppt/styles/`). | `templates/<slug>.pptx` + `references/styles/*.md` loaded via `scripts/style_presets.py` |

> **Discovery & Precedence Rule**:
> Whenever offering styles or resolving a style name, `scripts/style_presets.py` automatically scans `${BOARDROOM_PPT_HOME:-~/.boardroom-ppt}/styles/*.md` and merges them with built-in `references/styles/*.md`. If a user custom style has the same name/slug as a built-in style, **the user custom style takes priority**. Because user custom styles live outside the skill directory, `git pull` or skill reinstalls never overwrite them.

---

## 2. Built-in Visual Styles (`6 套内置政企决策风格`)

| 风格名称 | Slug | 视觉气质 | 最佳适用场景 |
| :--- | :--- | :--- | :--- |
| **国企科技蓝** *(默认推荐)* | `soe-tech-blue` | 冰灰浅底 + 科技蓝靛渐变表头 + 悬浮白卡，现代稳重 | 国企党委会/董事会立项、数据要素/数字化专项、产投项目评审 |
| **党政庄重红** | `party-gov-red` | 暖象牙白底 + 中国红主色 + 克制哑光金细线，权威庄重 | 党政机关汇报、国企党委会专题审议、重大民生工程与年度部署 |
| **麦肯锡咨询灰** | `mckinsey-consulting` | 纯白冷灰画布 + 墨蓝灰主调 + 0.5pt 精密网格线，理性高密 | 战略规划、商业模式论证、竞争对标、投后复盘、管理咨询汇报 |
| **政企生态青** | `gov-teal-modern` | 薄荷浅底 + 深青碧主色 + 湖蓝辅色，通透清朗 | 医疗健康/卫健医保、双碳新能源、智慧城市、科研院所成果汇报 |
| **投行资本深蓝** | `ib-navy-gold` | 淡银灰底 + 普鲁士深蓝 + 香槟金截线，资本严谨 | 基金投委会(IC)、并购重组/混改、财务可行性论证、银企对接 |
| **极简雅致炭** | `minimal-slate` | 暖白画布 + 炭灰主墨 + 钴蓝单点高亮，零视觉噪音 | 技术架构评审、AI/软件产品方案、研发复盘与跨部门协同汇报 |

All 6 built-in styles strictly obey the **Airy Light Boardroom Guardrail** (high-contrast light canvas suitable for both conference-room projectors and printed handouts; zero oppressive full-bleed dark blocks).

---

## 3. How to Recommend Styles at Phase 1 (When No `.pptx` Template Is Provided)

If the user has **neither** uploaded a reference `.pptx` **nor** named a specific style, present 2–3 context-matched styles (marking 1 recommended) before Gate 1 or immediately upon Gate 1 confirmation:

```text
由于本次未上传单位参考 .pptx 模板，我为你推荐以下 3 套内置原生可编辑风格（也可随时上传单位 .pptx 母版自动提取）：

A. 国企科技蓝（推荐）：清透冰灰底 + 科技蓝靛渐变表头 + 悬浮白卡，适合国企数字化/数据要素立项审议。
B. 党政庄重红：暖象牙白底 + 中国红主色 + 哑光金细线，适合党政机关与党委会正式汇报。
C. 麦肯锡咨询灰：纯白画布 + 墨蓝灰极细网格，无多余装饰，适合强数据对标与商业模式论证。

请选择 A / B / C，或告诉我你想微调的主色调/字体，也可以直接上传参考 .pptx。
```

---

## 4. Saving a Reusable Custom Style (`沉淀个人/企业专属风格`)

When the user says things like:
- “把这个模板的风格保存到风格库，叫「xx集团汇报蓝」”
- “保存当前风格，以后汇报都用这套”
- “Save this style to my style library”

Follow these rules:

1. **Extract Clean Visual Tokens Only**:
   - Never save private project text, financial figures, customer names, confidential data, or unit-specific slide copy.
   - Keep only reusable visual tokens: palette hex codes, header chrome style, card geometry (`rounded`, `shadow`), table header gradient/solid fill, font family, and semantic chart palette.
2. **Save Outside the Skill Directory**:
   - Save via CLI:
     ```bash
     python3 <skill_dir>/scripts/style_presets.py save \
       --from-profile "<work_dir>/template_profile/theme_profile.json" \
       --name "集团标准蓝" \
       --best-for "集团党委会与董事会立项汇报、季度经营复盘"
     ```
   - This writes `${BOARDROOM_PPT_HOME:-~/.boardroom-ppt}/styles/集团标准蓝.md` containing both human-readable guidance and a `boardroom_style_spec` JSON block.
3. **Report Back Clearly**:
   - State the saved style name and exact file path under `~/.boardroom-ppt/styles/`.
   - Confirm it survives skill updates/reinstalls and tell the user how to invoke it next time (e.g., `以后只需说：“用「集团标准蓝」风格生成这份汇报 PPT”`).
