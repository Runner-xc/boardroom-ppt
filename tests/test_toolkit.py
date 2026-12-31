#!/usr/bin/env python3
"""End-to-end verification test for the `boardroom-ppt` native engineering toolkit.

1. Synthesizes an anonymized corporate reference `.pptx` template (16:9, custom header chrome,
   brand emblem, gradient table benchmark).
2. Runs `extract_theme_profile` and `clone_slides_from_template`.
3. Builds native editable slides exercising all core archetypes + 300-DPI transparent payback
   chart + speaker notes + hidden backup slide (`show="0"`), driven by a canonical ledger JSON.
4. Executes `audit_deck` + headless LibreOffice/Poppler PNG rendering (when installed) and
   asserts zero structural or ledger reconciliation errors.
"""

from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)

from scripts.boardroom_primitives import (
    BoardroomTheme,
    add_floating_card,
    add_native_table,
    add_rect,
    add_styled_closing_slide,
    add_styled_content_slide,
    add_styled_cover_slide,
    add_styled_divider_slide,
    add_styled_toc_slide,
    add_textbox,
    build_actor_pipeline,
    build_board_resolutions,
    build_comparison_cards,
    build_fishbone_diagram,
    build_kpi_callout_strip,
    build_layered_architecture,
    build_native_gantt,
    build_swimlane_diagram,
    build_three_column_cards,
    build_timeline_steps,
    create_styled_presentation,
    set_slide_hidden,
    set_slide_title,
    set_speaker_notes,
)
from scripts.build_template_library import build_standard_template_pptx
from scripts.chart_kit import plot_cashflow_payback, plot_donut_breakdown, plot_heatmap, plot_pie_chart
from scripts.extract_template import clone_slides_from_template, extract_theme_profile
from scripts.qa_deck import audit_deck, render_pptx_to_pngs
from scripts.style_presets import list_styles, load_style_spec, save_custom_style
from scripts.verify_policies import is_authoritative_url, normalize_doc_no


def _make_synthetic_reference_template(path: str) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.500)
    blank = prs.slide_layouts[6]

    # S01 Cover
    s1 = prs.slides.add_slide(blank)
    add_textbox(s1, 1.0, 2.6, 11.0, 1.2, "政企数据要素流通场景建设立项汇报", font_pt=30, bold=True)

    # S02 Benchmark Content Slide with corporate header chrome (4 header shapes + body table)
    s2 = prs.slides.add_slide(blank)
    bg = s2.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(0xF2, 0xF6, 0xFC)

    # Chrome 0: header divider line at y=0.84
    line = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.35), Inches(0.84), Inches(12.63), Inches(0.015))
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(0xCBD5, 0xE1 >> 8, 0xE1) if False else RGBColor(0xCB, 0xD5, 0xE1)
    line.line.fill.background()

    # Chrome 1 & 2: double emblem squares
    b1 = add_rect(s2, 0.36, 0.24, 0.34, 0.34, RGBColor(0x1F, 0x5F, 0xA8))
    b2 = add_rect(s2, 0.52, 0.30, 0.30, 0.30, RGBColor(0x3B, 0x82, 0xF6))
    _ = (b1, b2)

    # Chrome 3: benchmark title
    add_textbox(s2, 1.00, 0.24, 10.50, 0.44, "基准样板页：企业标准浅色母版", font_pt=20.0, color=RGBColor(0x1F, 0x5F, 0xA8), bold=True)

    # Sample native table on benchmark slide
    add_native_table(
        s2,
        0.60,
        1.40,
        6.00,
        2.20,
        headers=["维度", "指标", "出处"],
        rows=[["基准价", "5.00 元/例", "省级公开集采目录"], ["定额标准", "2.40 万/人月", "省级财政信息化定额"]],
    )
    prs.save(path)


def run_smoke_test(keep_dir: str | None = None) -> str:
    work_dir = keep_dir or tempfile.mkdtemp(prefix="boardroom_ppt_test_")
    os.makedirs(work_dir, exist_ok=True)

    tpl_path = os.path.join(work_dir, "ref_template.pptx")
    _make_synthetic_reference_template(tpl_path)

    # 1. Extract dynamic theme profile
    profile = extract_theme_profile(tpl_path)
    assert profile["slide_width_in"] == 13.333
    assert profile["benchmark_content_slide"] == 2
    assert profile["chrome"]["header_keep_n"] == 4
    theme = BoardroomTheme.from_profile(profile)

    # 2. Write anonymized ledger JSON (including verified official policy citation)
    ledger = {
        "project_name": "某市级数据流通利用场景建设（试点）",
        "policy_citations": [
            {
                "level": "national",
                "title": "国务院办公厅关于印发《全民科学素质行动规划纲要实施方案》的通知",
                "doc_no": "国办发〔2026〕34号",
                "issuing_agency": "国务院办公厅",
                "pub_date": "2026-12-25",
                "official_url": "https://www.gov.cn/zhengce/content/202612/content_7089830.htm",
                "key_clause": "示例核验条款",
                "verified_rounds": 2,
            }
        ],
        "capex": {"total_wan": 377.05, "software_wan": 280.00, "cloud_y1_wan": 69.05, "integration_wan": 28.00},
        "totals_4yr": {"gross_rev_wan": 1997.35, "cum_net_profit_wan": 68.00, "static_payback_years": 3.52},
    }
    ledger_path = os.path.join(work_dir, "02_data_ledger.json")
    with open(ledger_path, "w", encoding="utf-8") as f:
        json.dump(ledger, f, ensure_ascii=False, indent=2)

    # 3. Clone 6 slides (1 cover + 4 clean content + 1 hidden backup)
    deck_path = os.path.join(work_dir, "test_boardroom_deck.pptx")
    clone_slides_from_template(
        tpl_path,
        [(1, False), (2, True), (2, True), (2, True), (2, True), (2, True)],
        deck_path,
        header_keep_n=theme.header_keep_n,
    )

    prs = Presentation(deck_path)

    # Slide 2: Three-column window synthesis
    s_win = prs.slides[1]
    set_slide_title(s_win, "启动窗口：政策导向明确、存量底座就绪，今年具备启动条件", theme=theme)
    build_three_column_cards(
        s_win,
        cards=[
            {"num": "01", "title": "上级政策有硬要求", "right_tag": "国办发〔2026〕34号", "subtitle": "数据要素流通试点窗口开启", "bullets": ["国家与省市连续出台专项行动方案", "明确要求盘活公共数据合规开发利用"]},
            {"num": "02", "title": "存量底座已具规模", "right_tag": "零重复基建", "subtitle": "云端汇聚百余家机构标准化资产", "bullets": ["存量资产已完成首轮 1 万例实盘抽检", "小样本 POC 实测指标优于国标阈值"]},
            {"num": "03", "title": "首批需求摸排在手", "right_tag": "审慎可转化", "subtitle": "下游头部客户明确采购意向", "bullets": ["首年销量仅需消化在手需求池 39.6%", "采用千例小样试用机制缩短签约周期"]},
        ],
        theme=theme,
        lead_text="政策要求、存量资产与下游真实买单需求三项前置条件均已闭环验证。",
        bottom_conclusion="综合判断：当前启动无需新建底层硬件基建，投资边际成本最低、示范效应最强。",
    )
    set_speaker_notes(s_win, "各位领导，这一页汇报为什么今年是最佳启动窗口。")

    # Slide 3: Five-node actor pipeline
    s_pipe = prs.slides[2]
    set_slide_title(s_pipe, "场景概述：存量资产域内脱敏加工，依托唯一受控通道合规交付", theme=theme)
    build_actor_pipeline(
        s_pipe,
        nodes=[
            {"actor": "行业主管部门", "stage": "存量云底座汇聚", "points": ["授权试点目录范围", "原始资产留存安全域"]},
            {"actor": "数据集团＋云底座", "stage": "域内可控匿名化", "points": ["结构化与像素级脱敏", "嵌入批次追溯标识"]},
            {"actor": "独立第三方机构", "stage": "国标合规评测", "points": ["重标识风险 <5% 核验", "不达标严禁出库"]},
            {"actor": "交易平台登记", "stage": "产品挂牌与撮合", "points": ["五档分级定价上架", "买方资质与用途审查"]},
            {"actor": "合规买方机构", "stage": "连接器加密交付", "points": ["按授权期限受控使用", "全链路日志留痕审计"]},
        ],
        boundaries=["原始数据不出域", "资产权属不改变", "使用范围不超授权"],
        trace_note="全流程八大业务环节批次级留痕可查，可控经营风险已配齐千例小样与分批供数对冲抓手",
        theme=theme,
        lead_text="通过“域内加工 + 三方国标评测 + 连接器受控交付”，将不可出域的原始资源转化为合规流通标品。",
    )

    # Slide 4: Full-cycle ROI native table + 300-DPI cashflow payback chart
    s_roi = prs.slides[3]
    set_slide_title(s_roi, "投资回报：扣除全周期固定与变动支出，四年净利 68.00 万、3.52 年回本", theme=theme)
    build_kpi_callout_strip(
        s_roi,
        kpis=[
            ("建设期核定总投资", "377.05 万", "其中软件开发 280.00 万"),
            ("四年累计总营收", "1,997.35 万", "集团 60% 毛分成 1,198.41 万"),
            ("集团四年累计净利", "68.00 万", "已扣全周期运维续租与税费"),
            ("静态投资回收期", "3.52 年", "第 4 年上半年经营现金流转正"),
        ],
        theme=theme,
    )
    add_native_table(
        s_roi,
        0.58,
        2.36,
        6.55,
        4.45,
        headers=["年度", "销量(万)", "总营收(万)", "集团分成", "全成本含税", "累计净现金流"],
        rows=[
            ["2027(首年)", "80.0", "400.00", "240.00", "491.45", "-251.45"],
            ["2028(扩量)", "84.0", "460.00", "276.00", "197.26", "-172.71"],
            ["2029(提档)", "92.0", "529.00", "317.40", "212.14", "-67.45"],
            ["2030(复制)", "100.0", "608.35", "365.01", "229.56", "+68.00"],
            ["四年合计", "356.0", "1,997.35", "1,198.41", "1,130.41", "+68.00"],
        ],
        col_widths=[1.15, 0.90, 1.10, 1.05, 1.15, 1.20],
        highlight_rows=(5,),
        theme=theme,
    )
    chart_png = plot_cashflow_payback(
        years=["2027", "2028", "2029", "2030"],
        inflows=[240.00, 276.00, 317.40, 365.01],
        outflows=[491.45, 197.26, 212.14, 229.56],
        cum_net=[-251.45, -172.71, -67.45, 68.00],
        payback_label="全周期现金流平衡曲线（3.52 年静态回本）",
        out_path=os.path.join(work_dir, "payback_chart.png"),
    )
    add_floating_card(s_roi, 7.32, 2.36, 5.43, 4.45, theme=theme, top_accent_rgb=theme.primary, rounded=True)
    s_roi.shapes.add_picture(chart_png, Inches(7.42), Inches(2.58), width=Inches(5.22))

    # Also test donut chart helper generation
    donut_png = plot_donut_breakdown(["模态A", "模态B", "模态C"], [50.8, 28.8, 20.4], "1 万例", "实盘抽样", os.path.join(work_dir, "donut.png"))
    assert os.path.exists(donut_png)

    # Slide 5: Minutes-ready board resolutions
    s_res = prs.slides[4]
    set_slide_title(s_res, "提请审议事项：提请集团审定三项决策事项、一项协调事项", theme=theme)
    build_board_resolutions(
        s_res,
        resolutions=[
            {
                "num": "01",
                "tag": "决策一",
                "title": "同意场景试点立项并锁定合规红线边界",
                "bullets": [
                    ("启动试点", "同意启动市级数据流通利用场景试点建设，盘活存量云底座资源。"),
                    ("边界入文", "将“原始数据不出域、资产权属不改变、使用不超授权”正式写入立项批复。"),
                ],
            },
            {
                "num": "02",
                "tag": "决策二",
                "title": "核定建设期投资概算上限与次年运营预算口径",
                "bullets": [
                    ("建设概算", "核定建设期总投资上限 377.05 万元（软件开发 280.00 万、首年云资源 69.05 万、集成 28.00 万）。"),
                    ("运营列支", "次年起维保、云续租及按批变动加工评测成本纳入年度经营预算据实核销。"),
                ],
            },
            {
                "num": "03",
                "tag": "决策三",
                "title": "授权依法公开招采并锁定全套源码与知识产权",
                "bullets": [
                    ("公开招采", "设置成熟底座能力与真实样本 POC 实测门槛，实际支出以中标合同为准。"),
                    ("资产权益", "合同锁定全部定制源码、核心算法文档、本地二开权及首年免费质保。"),
                ],
            },
            {
                "num": "04",
                "tag": "协调事项",
                "is_coordination": True,
                "title": "提请集团协调主管部门授权备案与内部轻量化配岗",
                "bullets": [
                    ("对外协调", "协调主管部门出具首批试点供数授权函，完成 40% : 60% 收益分成备案。"),
                    ("对内机制", "首年内部调配 2 名专职运营骨干，复用集团法务财务中台，按季考核回款与复购。"),
                ],
            },
        ],
        theme=theme,
    )

    # Slide 6: Hidden Backup Slide (`show="0"`)
    s_bak = prs.slides[5]
    set_slide_hidden(s_bak, True)
    set_slide_title(s_bak, "备查页：批复后 15 周实施节点与软件人月定额核定依据", theme=theme)
    build_timeline_steps(
        s_bak,
        preconditions=[
            ("跨部门协调函", "已完成", "已取得数据主管部门试点协同支持函", True),
            ("存量实盘抽检", "已完成", "已完成 1 万例真实样本分布盘点", True),
            ("技术 POC 实测", "已完成", "全流程脱敏与三方国标评测达标", True),
            ("试点供数授权", "推进中", "待立项批复后签署首批机构清单", False),
        ],
        phases=[
            {"title": "授权与公开招采", "window": "第 1–6 周", "actions": ["获取首批试点授权函", "挂网公开招采含 POC 门槛", "签约锁定源码与二开权"], "deliverable": "授权函·建设合同", "owner": "数据集团"},
            {"title": "域内部署与压测", "window": "第 7–13 周", "actions": ["安全域内模块部署联调", "10 万例吞吐压测", "独立第三方合规评测"], "deliverable": "压测与评测报告", "owner": "中标方/集团"},
            {"title": "终验移交与质保", "window": "第 14–15 周", "actions": ["组织专家终验归档", "移交源码算法与运维培训", "启动首年免费质保"], "deliverable": "终验资产移交单", "owner": "数据集团"},
            {"title": "挂牌交付与运营", "window": "第 16 周起", "actions": ["上架首批标准产品包", "发放千例小样促签种子客", "连接器交付与分账结算"], "deliverable": "首单合同与审计台账", "owner": "运营项目组"},
        ],
        theme=theme,
    )

    prs.save(deck_path)

    # 4. Run structural + ledger reconciliation audit
    report = audit_deck(deck_path, ledger_path=ledger_path, allow_sample=True)
    assert report["visible_slides"] == 5, f"Expected 5 visible slides, got {report['visible_slides']}"
    assert report["hidden_slides"] == 1, f"Expected 1 hidden slide, got {report['hidden_slides']}"
    assert report["error_count"] == 0, f"Unexpected QA errors: {report['errors']}"
    for k, rec in report["ledger_reconciliation"].items():
        assert rec["matched_in_deck"], f"Ledger key {k} failed reconciliation!"
    assert report["policy_citation_audit"] and report["policy_citation_audit"][0]["doc_no_in_deck"] is True
    assert report["policy_citation_audit"][0]["official_url_valid"] is True

    # 4b. Test verify_policies domain & doc_no helpers + fluff detection in QA
    assert is_authoritative_url("https://www.gov.cn/zhengce/content/202612/content_7089830.htm")
    assert is_authoritative_url("https://www.ndrc.gov.cn/xxgk/zcfb/tz/index.html")
    assert not is_authoritative_url("https://mp.weixin.qq.com/s/fake-policy")
    assert not is_authoritative_url("https://example.com/gov.cn")
    assert normalize_doc_no("国办发[2026] 34 号") == "国办发〔2026〕34号"

    fluff_prs = create_styled_presentation(BoardroomTheme.from_style("国企科技蓝"))
    fs = add_styled_content_slide(fluff_prs, "测试废话与官腔检测：解决行业痛点全面赋能", theme=BoardroomTheme.from_style("国企科技蓝"))
    add_textbox(fs, 0.8, 1.5, 8.0, 1.0, "毋庸置疑，我们将深入贯彻落实部署，多措并举抓实抓细。", theme=BoardroomTheme.from_style("国企科技蓝"))
    fluff_pptx = os.path.join(work_dir, "fluff_check.pptx")
    fluff_prs.save(fluff_pptx)
    fluff_rep = audit_deck(fluff_pptx, allow_sample=True)
    assert any("痛点" in w for w in fluff_rep["warnings"]), f"Expected fluff warning for 痛点: {fluff_rep['warnings']}"
    assert any("毋庸置疑" in w for w in fluff_rep["warnings"]), f"Expected fluff warning for 毋庸置疑: {fluff_rep['warnings']}"
    assert any("深入贯彻落实" in w for w in fluff_rep["warnings"]), f"Expected bureaucratic cliché warning: {fluff_rep['warnings']}"
    assert any("多措并举" in w for w in fluff_rep["warnings"]), f"Expected bureaucratic cliché warning: {fluff_rep['warnings']}"

    # 5. Test built-in 6 styles, template-free styled deck generation, and custom style override
    builtin_styles = list_styles(include_user=False)
    assert len(builtin_styles) >= 6, f"Expected >= 6 built-in styles, got {len(builtin_styles)}"
    for st in builtin_styles:
        th = BoardroomTheme.from_style(st["slug"])
        assert th.style_name == st["name"]
        s_prs = create_styled_presentation(th)
        add_styled_cover_slide(s_prs, "示例立项汇报", "副标题说明", "某数据集团", "2026 年 12 月", theme=th)
        add_styled_toc_slide(s_prs, [("01", "立项背景", "政策与窗口"), ("02", "投资回报", "财务与对标")], theme=th)
        add_styled_divider_slide(s_prs, "01", "立项背景与启动窗口", "政策明确、底座就绪、需求验证", theme=th)
        sc = add_styled_content_slide(s_prs, f"{st['name']}：测试单行结论标题不折行", theme=th, section_label=st["name"], page_num=4)
        build_kpi_callout_strip(sc, [("总投资", "377.05 万", "核定上限"), ("回本周期", "3.52 年", "静态回收")], theme=th)
        add_styled_closing_slide(s_prs, theme=th)
        styled_pptx = os.path.join(work_dir, f"styled_{st['slug']}.pptx")
        s_prs.save(styled_pptx)
        st_rep = audit_deck(styled_pptx, allow_sample=True)
        assert st_rep["error_count"] == 0, f"Style {st['name']} failed QA: {st_rep['errors']}"
        assert not any("airy-light guardrail" in w for w in st_rep["warnings"]), f"Style {st['name']} triggered dark-block warning: {st_rep['warnings']}"

    # Test saving a custom style to an isolated BOARDROOM_PPT_HOME and overriding a built-in name
    custom_home = os.path.join(work_dir, "custom_home")
    old_home = os.environ.get("BOARDROOM_PPT_HOME")
    os.environ["BOARDROOM_PPT_HOME"] = custom_home
    try:
        saved_path = save_custom_style("测试集团专属蓝", profile, best_for="集团立项汇报")
        assert saved_path.is_file()
        loaded = load_style_spec("测试集团专属蓝")
        assert loaded["_source_kind"] == "custom"
        assert loaded["palette"]["primary_hex"] == profile["palette"]["primary_hex"]
    finally:
        if old_home is None:
            os.environ.pop("BOARDROOM_PPT_HOME", None)
        else:
            os.environ["BOARDROOM_PPT_HOME"] = old_home

    # 5b. Validate all 6 shipped fixed .pptx templates in templates/*.pptx + custom spec template build
    templates_dir = os.path.join(REPO_ROOT, "templates")
    for st in builtin_styles:
        fixed_pptx = os.path.join(templates_dir, f"{st['slug']}.pptx")
        assert os.path.isfile(fixed_pptx), f"Missing fixed template file: {fixed_pptx}"
        t_prof = extract_theme_profile(fixed_pptx)
        assert t_prof["total_slides"] == 6, f"Expected 6 canonical slides in {fixed_pptx}, got {t_prof['total_slides']}"
        for req_role in ("cover", "toc", "divider", "content", "closing"):
            assert req_role in t_prof["role_representatives"], f"{fixed_pptx} missing role {req_role}"
        t_audit = audit_deck(fixed_pptx, allow_sample=True)
        assert t_audit["error_count"] == 0, f"Fixed template {fixed_pptx} failed QA: {t_audit['errors']}"

    custom_tpl_out = os.path.join(work_dir, "from_image_spec_template.pptx")
    build_standard_template_pptx(BoardroomTheme.from_style("麦肯锡咨询灰"), os.path.abspath(custom_tpl_out) if False else __import__("pathlib").Path(custom_tpl_out))
    assert os.path.isfile(custom_tpl_out)

    # 5c. Test extended Step-3 diagram & chart builders (Architecture, Swimlane, Fishbone, Gantt, Comparison, Pie, Heatmap)
    diag_theme = BoardroomTheme.from_style("国企科技蓝")
    diag_prs = create_styled_presentation(diag_theme)

    s_arch = add_styled_content_slide(diag_prs, "总体架构：依托存量底座构建三层合规加工与交付体系", theme=diag_theme, section_label="架构图", page_num=1)
    build_layered_architecture(
        s_arch,
        layers=[
            {"layer": "场景应用层", "sub": "面向三类买方", "modules": ["科研训练集服务", "药企临床评测包", "器械算法验证集"]},
            {"layer": "合规加工层", "sub": "域内核心能力", "modules": [{"name": "多模态脱敏引擎", "desc": "结构化+像素脱敏"}, {"name": "国标风险核验", "desc": "重标识率 <5%"}, {"name": "批次水印溯源", "desc": "全流程留痕"}]},
            {"layer": "存量底座层", "sub": "零重复硬件投入", "modules": ["市级健康云存量库", "专网安全隔离域", "可信数据连接器"]},
        ],
        theme=diag_theme,
        lead_text="分层解耦设计：底层复用既有云资源，中间层锁死安全合规卡口，上层按需输出标准化产品包。",
    )

    s_swim = add_styled_content_slide(diag_prs, "跨主体协同：四大参与方按三阶段明确权责边界与交付接口", theme=diag_theme, section_label="泳道图", page_num=2)
    build_swimlane_diagram(
        s_swim,
        stages=["阶段一：授权与挂牌", "阶段二：加工与评测", "阶段三：交付与分账"],
        lanes=[
            {"role": "行业主管部门", "steps": ["审定试点供数目录", "", "监督抽检与分成备案"]},
            {"role": "数据运营集团", "steps": ["编制五档产品标准", "域内脱敏与水印注入", "连接器加密交付结算"]},
            {"role": "独立三方机构", "steps": ["", "出具国标合规评测报告", "定期复核审计日志"]},
            {"role": "合规买方客户", "steps": ["提交资质与用途申请", "千例小样技术验证", "按授权期限受控使用"]},
        ],
        theme=diag_theme,
    )

    s_fish = add_styled_content_slide(diag_prs, "症结诊断：制约存量数据转化落地的四大根因拆解", theme=diag_theme, section_label="鱼骨图", page_num=3)
    build_fishbone_diagram(
        s_fish,
        effect_head="存量数据要素\n商业转化率低",
        categories=[
            {"category": "授权机制", "causes": ["跨机构供数权责未厘清", "缺乏明确收益分配比例"]},
            {"category": "产品形态", "causes": ["原始数据颗粒度杂乱", "缺少分级标准化产品包"]},
            {"category": "合规卡口", "causes": ["缺乏独立三方国标评测", "传统离线拷贝无法追溯"]},
            {"category": "转化路径", "causes": ["买方采购前缺少小样验证", "商务签约审批链条过长"]},
        ],
        theme=diag_theme,
    )

    s_gantt = add_styled_content_slide(diag_prs, "排期甘特图：批复后 16 周四大关键任务与里程碑锁定", theme=diag_theme, section_label="甘特图", page_num=4)
    build_native_gantt(
        s_gantt,
        periods=["W1-2", "W3-4", "W5-6", "W7-8", "W9-10", "W11-12", "W13-14", "W15-16"],
        tasks=[
            {"task": "获取试点供数授权函", "owner": "数据集团", "start": 0, "span": 2, "milestone": "授权函落地", "done": True},
            {"task": "公开招采与合同签约", "owner": "招采中心", "start": 1, "span": 2, "milestone": "锁定源码合同"},
            {"task": "域内部署与 10 万例压测", "owner": "中标厂商", "start": 3, "span": 3, "milestone": "压测达标"},
            {"task": "三方国标评测与终验", "owner": "三方机构", "start": 5, "span": 2, "milestone": "评测通过"},
            {"task": "首批标品挂牌与首单交付", "owner": "运营专班", "start": 6, "span": 2, "milestone": "首单回款"},
        ],
        theme=diag_theme,
    )

    s_charts = add_styled_content_slide(diag_prs, "市场调研支撑：需求分布结构与重点行业场景热度矩阵", theme=diag_theme, section_label="饼图与热力图", page_num=5)
    pie_png = plot_pie_chart(["头部药企", "AI医疗器械", "商业保险", "高校科研"], [42.0, 31.0, 17.0, 10.0], "摸排意向需求金额占比", os.path.join(work_dir, "pie.png"))
    heat_png = plot_heatmap(
        row_labels=["专病影像", "结构化病历", "随访队列"],
        col_labels=["新药研发", "器械训练", "商保精算", "临床科研"],
        matrix=[[9.2, 9.5, 5.4, 7.8], [8.6, 7.2, 8.9, 8.1], [9.0, 6.1, 8.4, 7.5]],
        title_label="下游细分场景采购意愿评分热力图（10分制）",
        out_path=os.path.join(work_dir, "heatmap.png"),
    )
    add_floating_card(s_charts, 0.58, 1.22, 5.30, 5.50, theme=diag_theme, top_accent_rgb=diag_theme.primary)
    s_charts.shapes.add_picture(pie_png, Inches(0.75), Inches(1.75), width=Inches(4.95))
    add_floating_card(s_charts, 6.12, 1.22, 6.63, 5.50, theme=diag_theme, top_accent_rgb=diag_theme.primary)
    s_charts.shapes.add_picture(heat_png, Inches(6.30), Inches(1.62), width=Inches(6.25))

    diag_pptx = os.path.join(work_dir, "extended_diagrams.pptx")
    diag_prs.save(diag_pptx)
    diag_rep = audit_deck(diag_pptx, expected_visible=5)
    assert diag_rep["error_count"] == 0, f"Extended diagrams deck failed QA: {diag_rep['errors']}"
    assert diag_rep["warning_count"] == 0, f"Extended diagrams deck had unexpected QA warnings: {diag_rep['warnings']}"

    # 6. Render PNGs if LibreOffice + Poppler are available
    if shutil.which("pdftoppm") and (
        shutil.which("soffice") or os.path.exists("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    ):
        pngs = render_pptx_to_pngs(deck_path, os.path.join(work_dir, "render"), dpi=130)
        assert len(pngs) >= 5, f"Expected rendered slide PNGs, got {pngs}"
        diag_pngs = render_pptx_to_pngs(diag_pptx, os.path.join(work_dir, "render_diag"), dpi=130)
        assert len(diag_pngs) == 5, f"Expected 5 rendered diagram PNGs, got {diag_pngs}"
        print(f"[ok] Rendered {len(pngs)} + {len(diag_pngs)} PNG slides in {work_dir}")

    print(f"[ok] All boardroom-ppt smoke & style tests passed! Artifacts in: {work_dir}")
    return work_dir


if __name__ == "__main__":
    target_dir = sys.argv[1] if len(sys.argv) > 1 else None
    out = run_smoke_test(keep_dir=target_dir)
    if target_dir is None:
        shutil.rmtree(out, ignore_errors=True)
