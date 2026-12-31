#!/usr/bin/env python3
"""End-to-end verification test for the `boardroom-ppt` native engineering toolkit.

1. Synthesizes a generic corporate reference `.pptx` template (16:9, custom header chrome,
   brand emblem, gradient table benchmark).
2. Runs `extract_theme_profile` and `clone_slides_from_template`.
3. Builds native editable slides exercising all core & extended archetypes + 300-DPI transparent
   statistical charts + speaker notes + hidden backup slide (`show="0"`), driven by a fictional
   Smart-Park Energy Management ledger JSON.
4. Validates all 6 fixed `.pptx` templates in `templates/*.pptx`, custom style saving, policy
   domain & document-number auditing, and dual fluff/cliché detection.
"""

from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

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

    s1 = prs.slides.add_slide(blank)
    add_textbox(s1, 1.0, 2.6, 11.0, 1.2, "智慧园区综合能效管理平台建设汇报", font_pt=30, bold=True)

    s2 = prs.slides.add_slide(blank)
    bg = s2.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(0xF2, 0xF6, 0xFC)

    line = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.35), Inches(0.84), Inches(12.63), Inches(0.015))
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(0xCB, 0xD5, 0xE1)
    line.line.fill.background()

    add_rect(s2, 0.36, 0.24, 0.34, 0.34, RGBColor(0x1F, 0x5F, 0xA8))
    add_rect(s2, 0.52, 0.30, 0.30, 0.30, RGBColor(0x3B, 0x82, 0xF6))
    add_textbox(s2, 1.00, 0.24, 10.50, 0.44, "基准样板页：企业标准浅色母版", font_pt=20.0, color=RGBColor(0x1F, 0x5F, 0xA8), bold=True)

    add_native_table(
        s2,
        0.60,
        1.40,
        6.00,
        2.20,
        headers=["维度", "指标", "出处"],
        rows=[["参考单价", "12.00 元/㎡", "省级公共机构节能改造采购参考"], ["定额标准", "2.50 万/人月", "省级财政信息化预算定额"]],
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

    # 2. Write generic fictional Smart-Park ledger JSON
    ledger = {
        "project_name": "智慧园区综合能效管理平台建设（示范）",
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
        "capex": {"total_wan": 480.00, "software_wan": 320.00, "cloud_y1_wan": 110.00, "integration_wan": 50.00},
        "totals_4yr": {"gross_rev_wan": 1620.00, "cum_net_profit_wan": 145.00, "static_payback_years": 2.60},
    }
    ledger_path = os.path.join(work_dir, "03_data_ledger.json")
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
    set_slide_title(s_win, "启动窗口：节能政策明确、园区硬件就绪，今年具备最优建设条件", theme=theme)
    build_three_column_cards(
        s_win,
        cards=[
            {"num": "01", "title": "政策考核目标明确", "right_tag": "国办发〔2026〕34号", "subtitle": "园区绿色低碳改造纳入年度指标", "bullets": ["国家与省市出台园区节能降碳实施方案", "明确要求重点园区年内完成在线能耗监测"]},
            {"num": "02", "title": "既有硬件直接复用", "right_tag": "零新建机房", "subtitle": "已完成 3 个示范园区电表与网关摸排", "bullets": ["现有智能电表与边缘网关在线率达 98.6%", "90 天小范围试运行实测综合节电率达 18%"]},
            {"num": "03", "title": "入驻企业签约明确", "right_tag": "需求可转化", "subtitle": "首批重点企业确认能效托管服务意向", "bullets": ["首年签约目标仅占意向园区面积 35%", "提供 30 天标准试用模块缩短签约周期"]},
        ],
        theme=theme,
        lead_text="政策要求、硬件底座与企业节能服务需求三项前置条件均已闭环验证。",
        bottom_conclusion="综合判断：依托既有表计与云主机开展软件升级，边际投入低、示范效应明确。",
    )
    set_speaker_notes(s_win, "各位领导，这一页汇报为什么今年是启动园区能效平台升级的最佳时间窗口。")

    # Slide 3: Five-node actor pipeline
    s_pipe = prs.slides[2]
    set_slide_title(s_pipe, "业务闭环：采集园区表计数据，通过智能调控与托管服务实现节支", theme=theme)
    build_actor_pipeline(
        s_pipe,
        nodes=[
            {"actor": "园区运营公司", "stage": "表计网关接入", "points": ["盘点楼宇水电冷热表计", "接入既有边缘物联网关"]},
            {"actor": "能效管理平台", "stage": "实时负荷分析", "points": ["识别空载与峰谷异常用电", "生成分时调控策略清单"]},
            {"actor": "自动化控制端", "stage": "冷站照明智控", "points": ["空调主机变频联动调节", "公共区域照明按需启停"]},
            {"actor": "第三方节能量核定", "stage": "节能量独立审计", "points": ["按国标方法核算节电量", "出具月度节能结算凭证"]},
            {"actor": "入驻用电企业", "stage": "节能效益分享", "points": ["按月查看能效诊断账单", "按约定比例结算托管费"]},
        ],
        boundaries=["生产供电零中断", "设备控制有人工兜底", "节能量经独立核验"],
        trace_note="全流程五环节运行日志可查，配套 30 天试用与标杆园区先行推广机制控制拓展风险",
        theme=theme,
        lead_text="通过“实时采集 + 智能负荷调控 + 独立节能量审计”，将粗放用能转化为可量化的节能收益。",
    )

    # Slide 4: Full-cycle ROI native table + 300-DPI cashflow payback chart
    s_roi = prs.slides[3]
    set_slide_title(s_roi, "投资回报：扣除运维续费与税费，四年净收益 145.00 万、2.60 年回本", theme=theme)
    build_kpi_callout_strip(
        s_roi,
        kpis=[
            ("建设期总投资", "480.00 万", "其中平台软件研发 320.00 万"),
            ("四年累计总营收", "1,620.00 万", "运营方 70% 分成 1,134.00 万"),
            ("四年累计净收益", "145.00 万", "已扣全周期运维续租与税费"),
            ("静态投资回收期", "2.60 年", "第 3 年实现累计现金流转正"),
        ],
        theme=theme,
    )
    add_native_table(
        s_roi,
        0.58,
        2.36,
        6.55,
        4.45,
        headers=["年度", "服务面积(万㎡)", "总营收(万)", "运营方分成", "全成本含税", "累计净现金流"],
        rows=[
            ["2027(首年)", "25.0", "300.00", "210.00", "510.00", "-300.00"],
            ["2028(扩面)", "32.0", "384.00", "268.80", "128.80", "-160.00"],
            ["2029(深化)", "38.0", "456.00", "319.20", "139.20", "+20.00"],
            ["2030(复制)", "40.0", "480.00", "336.00", "211.00", "+145.00"],
            ["四年合计", "135.0", "1,620.00", "1,134.00", "989.00", "+145.00"],
        ],
        col_widths=[1.15, 1.05, 1.05, 1.05, 1.05, 1.20],
        highlight_rows=(5,),
        theme=theme,
    )
    chart_png = plot_cashflow_payback(
        years=["2027", "2028", "2029", "2030"],
        inflows=[210.00, 268.80, 319.20, 336.00],
        outflows=[510.00, 128.80, 139.20, 211.00],
        cum_net=[-300.00, -160.00, 20.00, 145.00],
        payback_label="全周期现金流平衡曲线（2.60 年静态回本）",
        out_path=os.path.join(work_dir, "payback_chart.png"),
    )
    add_floating_card(s_roi, 7.32, 2.36, 5.43, 4.45, theme=theme, top_accent_rgb=theme.primary)
    s_roi.shapes.add_picture(chart_png, Inches(7.42), Inches(2.58), width=Inches(5.22))

    donut_png = plot_donut_breakdown(["暖通空调", "公共照明", "动力设备"], [52.0, 28.0, 20.0], "3 个园区", "能耗结构", os.path.join(work_dir, "donut.png"))
    assert os.path.exists(donut_png)

    # Slide 5: Minutes-ready board resolutions
    s_res = prs.slides[4]
    set_slide_title(s_res, "提请审议事项：提请审定三项建设决策事项、一项跨部门协调事项", theme=theme)
    build_board_resolutions(
        s_res,
        resolutions=[
            {
                "num": "01",
                "tag": "决策一",
                "title": "同意启动智慧园区综合能效管理平台示范建设",
                "bullets": [
                    ("建设范围", "首批覆盖 3 个具备智能表计基础的产业园区，复用既有云主机资源。"),
                    ("安全底线", "严格执行生产供电零中断与人工兜底控制机制，写入项目建设任务书。"),
                ],
            },
            {
                "num": "02",
                "tag": "决策二",
                "title": "核定建设期投资概算上限与次年运维预算口径",
                "bullets": [
                    ("建设概算", "核定建设期总投资上限 480.00 万元（软件 320.00 万、云与网关 110.00 万、集成 50.00 万）。"),
                    ("运维列支", "次年起年度维保与云资源续租纳入年度经营预算按实核销。"),
                ],
            },
            {
                "num": "03",
                "tag": "决策三",
                "title": "授权依法公开招采并锁定全套源码与自主二开权益",
                "bullets": [
                    ("公开招采", "设置同类园区实测案例门槛，实际支出以公开中标合同金额为准。"),
                    ("资产归属", "合同锁定全部定制源码、接口协议文档、二次开发权及首年免费质保。"),
                ],
            },
            {
                "num": "04",
                "tag": "协调事项",
                "is_coordination": True,
                "title": "提请协调各园区物业表计接入配合与运营专班配岗",
                "bullets": [
                    ("园区协同", "协调首批 3 个园区物业管理处配合开放楼宇分项表计只读采集接口。"),
                    ("人员机制", "首年内部调配 2 名专职项目骨干，财务法务由集团职能部门兼岗支持。"),
                ],
            },
        ],
        theme=theme,
    )

    # Slide 6: Hidden Backup Slide (`show="0"`)
    s_bak = prs.slides[5]
    set_slide_hidden(s_bak, True)
    set_slide_title(s_bak, "备查页：立项批复后 12 周实施节点与软件人月定额核定明细", theme=theme)
    build_timeline_steps(
        s_bak,
        preconditions=[
            ("园区表计盘点", "已完成", "已完成首批 3 个园区水电空调表计清查", True),
            ("边缘网关实测", "已完成", "已完成通讯协议联调与 90 天试运行", True),
            ("定额造价复核", "已完成", "已对照省级财政信息化定额完成审价", True),
            ("物业配合确认", "推进中", "立项批复后签署三方现场施工配合单", False),
        ],
        phases=[
            {"title": "招采与接口冻结", "window": "第 1–3 周", "actions": ["挂网公开招采与评标", "签署合同锁定源码权益", "冻结楼宇表计接口清单"], "deliverable": "建设合同·接口表", "owner": "项目专班"},
            {"title": "平台部署与联调", "window": "第 4–8 周", "actions": ["部署核心能效分析引擎", "接入 3 个园区边缘网关", "配置空调照明调控策略"], "deliverable": "联调测试报告", "owner": "中标厂商"},
            {"title": "试运行与终验", "window": "第 9–12 周", "actions": ["连续 30 天稳定性压测", "组织专家竣工验收", "移交全套源码与运维手册"], "deliverable": "竣工验收单", "owner": "项目专班"},
            {"title": "托管运营推广", "window": "第 13 周起", "actions": ["上线企业月度能效账单", "推广 30 天标准试用模块", "按季核算节能量与回款"], "deliverable": "托管服务合同", "owner": "运营团队"},
        ],
        theme=theme,
    )

    prs.save(deck_path)

    # 4. Run structural + ledger reconciliation audit
    report = audit_deck(deck_path, ledger_path=ledger_path, allow_sample=True)
    assert report["visible_slides"] == 5
    assert report["hidden_slides"] == 1
    assert report["error_count"] == 0, f"Unexpected QA errors: {report['errors']}"
    for k, rec in report["ledger_reconciliation"].items():
        assert rec["matched_in_deck"], f"Ledger key {k} failed reconciliation!"
    assert report["policy_citation_audit"] and report["policy_citation_audit"][0]["doc_no_in_deck"] is True
    assert report["policy_citation_audit"][0]["official_url_valid"] is True

    # 4b. Test verify_policies domain & doc_no helpers + fluff & bureaucratic cliché detection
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
    assert any("痛点" in w for w in fluff_rep["warnings"])
    assert any("毋庸置疑" in w for w in fluff_rep["warnings"])
    assert any("深入贯彻落实" in w for w in fluff_rep["warnings"])
    assert any("多措并举" in w for w in fluff_rep["warnings"])

    # 5. Test built-in 6 styles, template-free styled deck generation, and custom style override
    builtin_styles = list_styles(include_user=False)
    assert len(builtin_styles) >= 6
    for st in builtin_styles:
        th = BoardroomTheme.from_style(st["slug"])
        assert th.style_name == st["name"]
        s_prs = create_styled_presentation(th)
        add_styled_cover_slide(s_prs, "智慧园区综合能效管理汇报", "示范工程建设方案", "汇报人：张三", "2026 年 12 月", theme=th)
        add_styled_toc_slide(s_prs, [("01", "项目背景", "政策与需求"), ("02", "投入产出", "预算与效益")], theme=th)
        add_styled_divider_slide(s_prs, "01", "项目背景与建设条件", "政策明确、硬件就绪、需求清晰", theme=th)
        sc = add_styled_content_slide(s_prs, f"{st['name']}：测试单行结论标题不折行", theme=th, section_label=st["name"], page_num=4)
        build_kpi_callout_strip(sc, [("总预算", "480.00 万", "核定上限"), ("回收周期", "2.60 年", "静态回收")], theme=th)
        add_styled_closing_slide(s_prs, theme=th)
        styled_pptx = os.path.join(work_dir, f"styled_{st['slug']}.pptx")
        s_prs.save(styled_pptx)
        st_rep = audit_deck(styled_pptx, allow_sample=True)
        assert st_rep["error_count"] == 0, f"Style {st['name']} failed QA: {st_rep['errors']}"
        assert not any("airy-light guardrail" in w for w in st_rep["warnings"])

    custom_home = os.path.join(work_dir, "custom_home")
    old_home = os.environ.get("BOARDROOM_PPT_HOME")
    os.environ["BOARDROOM_PPT_HOME"] = custom_home
    try:
        saved_path = save_custom_style("测试企业标准蓝", profile, best_for="园区建设汇报")
        assert saved_path.is_file()
        loaded = load_style_spec("测试企业标准蓝")
        assert loaded["_source_kind"] == "custom"
    finally:
        if old_home is None:
            os.environ.pop("BOARDROOM_PPT_HOME", None)
        else:
            os.environ["BOARDROOM_PPT_HOME"] = old_home

    # 5b. Validate all 6 shipped fixed .pptx templates in templates/*.pptx
    templates_dir = os.path.join(REPO_ROOT, "templates")
    for st in builtin_styles:
        fixed_pptx = os.path.join(templates_dir, f"{st['slug']}.pptx")
        assert os.path.isfile(fixed_pptx), f"Missing fixed template file: {fixed_pptx}"
        t_prof = extract_theme_profile(fixed_pptx)
        assert t_prof["total_slides"] == 6
        for req_role in ("cover", "toc", "divider", "content", "closing"):
            assert req_role in t_prof["role_representatives"]
        t_audit = audit_deck(fixed_pptx, allow_sample=True)
        assert t_audit["error_count"] == 0

    custom_tpl_out = os.path.join(work_dir, "from_image_spec_template.pptx")
    build_standard_template_pptx(BoardroomTheme.from_style("麦肯锡咨询灰"), Path(custom_tpl_out))
    assert os.path.isfile(custom_tpl_out)

    # 5c. Test extended diagram & chart builders using generic Smart-Park / Manufacturing demo
    diag_theme = BoardroomTheme.from_style("国企科技蓝")
    diag_prs = create_styled_presentation(diag_theme)

    s_arch = add_styled_content_slide(diag_prs, "系统架构：复用边缘表计构建三层智能能效管控平台", theme=diag_theme, section_label="架构图", page_num=1)
    build_layered_architecture(
        s_arch,
        layers=[
            {"layer": "业务应用层", "sub": "面向园区与租户", "modules": ["能耗实时看板", "分时调控策略", "月度节能账单"]},
            {"layer": "智能分析层", "sub": "核心算法能力", "modules": [{"name": "负荷预测引擎", "desc": "冷热电联动预测"}, {"name": "异常告警诊断", "desc": "空载损耗识别"}, {"name": "节能量核算器", "desc": "国标口径统计"}]},
            {"layer": "物联感知层", "sub": "复用既有设备", "modules": ["智能电表水表", "楼宇自控网关", "云端时序数据库"]},
        ],
        theme=diag_theme,
        lead_text="分层解耦架构：底层利旧既有表计网关，中层做负荷优化，上层输出可视化节能账单。",
    )

    s_swim = add_styled_content_slide(diag_prs, "协同泳道：四方角色按建设与运营三阶段明确分工接口", theme=diag_theme, section_label="泳道图", page_num=2)
    build_swimlane_diagram(
        s_swim,
        stages=["阶段一：摸排与接入", "阶段二：联调与试运行", "阶段三：验收与托管"],
        lanes=[
            {"role": "园区管理方", "steps": ["开放楼宇表计清册", "", "组织竣工验收归档"]},
            {"role": "平台实施组", "steps": ["部署边缘采集程序", "配置冷站照明智控", "提供运维技术支持"]},
            {"role": "第三方审计", "steps": ["", "核定基准期能耗基线", "出具月度节能量报告"]},
            {"role": "入驻企业方", "steps": ["确认用能时段需求", "参与 30 天试用体验", "按约结算节能服务费"]},
        ],
        theme=diag_theme,
    )

    s_fish = add_styled_content_slide(diag_prs, "问题诊断：传统园区综合能耗偏高的四大成因拆解", theme=diag_theme, section_label="鱼骨图", page_num=3)
    build_fishbone_diagram(
        s_fish,
        effect_head="传统产业园区\n综合能耗偏高",
        categories=[
            {"category": "采集监测", "causes": ["依赖人工按月抄表", "缺乏分项实时负荷监测"]},
            {"category": "设备运行", "causes": ["空调主机长期定频运行", "夜间公共照明未按需关停"]},
            {"category": "管理机制", "causes": ["缺乏分楼宇能耗考核指标", "异常跑冒滴漏响应滞后"]},
            {"category": "结算激励", "causes": ["租户缺乏峰谷电价引导", "节能改造缺少量化账单"]},
        ],
        theme=diag_theme,
    )

    s_gantt = add_styled_content_slide(diag_prs, "项目排期：立项后 12 周五大核心任务与关键里程碑计划", theme=diag_theme, section_label="甘特图", page_num=4)
    build_native_gantt(
        s_gantt,
        periods=["W1-2", "W3-4", "W5-6", "W7-8", "W9-10", "W11-12"],
        tasks=[
            {"task": "表计清册核对与接口冻结", "owner": "项目专班", "start": 0, "span": 2, "milestone": "接口冻结", "done": True},
            {"task": "公开招采与合同签署", "owner": "采购部门", "start": 1, "span": 2, "milestone": "签订合同"},
            {"task": "核心平台部署与网关接入", "owner": "实施团队", "start": 2, "span": 2, "milestone": "数据贯通"},
            {"task": "冷站照明策略联调压测", "owner": "实施团队", "start": 3, "span": 2, "milestone": "压测达标"},
            {"task": "30天试运行与竣工验收", "owner": "园区管理方", "start": 4, "span": 2, "milestone": "正式上线"},
        ],
        theme=diag_theme,
    )

    s_charts = add_styled_content_slide(diag_prs, "用能调研：园区既有能耗分布与各楼宇节能潜力热力矩阵", theme=diag_theme, section_label="饼图与热力图", page_num=5)
    pie_png = plot_pie_chart(["中央空调", "公共照明", "机房动力", "电梯及其他"], [46.0, 24.0, 18.0, 12.0], "示范园区既有能耗占比", os.path.join(work_dir, "pie.png"))
    heat_png = plot_heatmap(
        row_labels=["研发办公楼", "中试生产楼", "综合服务楼"],
        col_labels=["空调变频", "照明智控", "峰谷调度", "空载关停"],
        matrix=[[9.1, 8.5, 6.8, 7.9], [8.8, 6.4, 9.4, 8.2], [8.5, 9.0, 6.2, 7.6]],
        title_label="各楼宇分项节能改造潜力评分（10分制）",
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
        assert len(pngs) >= 5
        diag_pngs = render_pptx_to_pngs(diag_pptx, os.path.join(work_dir, "render_diag"), dpi=130)
        assert len(diag_pngs) == 5
        print(f"[ok] Rendered {len(pngs)} + {len(diag_pngs)} PNG slides in {work_dir}")

    print(f"[ok] All boardroom-ppt smoke & style tests passed! Artifacts in: {work_dir}")
    return work_dir


if __name__ == "__main__":
    target_dir = sys.argv[1] if len(sys.argv) > 1 else None
    out = run_smoke_test(keep_dir=target_dir)
    if target_dir is None:
        shutil.rmtree(out, ignore_errors=True)
