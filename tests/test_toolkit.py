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
    add_textbox,
    build_actor_pipeline,
    build_board_resolutions,
    build_kpi_callout_strip,
    build_three_column_cards,
    build_timeline_steps,
    set_slide_hidden,
    set_slide_title,
    set_speaker_notes,
)
from scripts.chart_kit import plot_cashflow_payback, plot_donut_breakdown
from scripts.extract_template import clone_slides_from_template, extract_theme_profile
from scripts.qa_deck import audit_deck, render_pptx_to_pngs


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

    # 2. Write anonymized ledger JSON
    ledger = {
        "project_name": "某市级数据流通利用场景建设（试点）",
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
            {"num": "01", "title": "上级政策有硬要求", "right_tag": "部委联合发文", "subtitle": "数据要素流通试点窗口开启", "bullets": ["国家与省市连续出台专项行动方案", "明确要求盘活公共数据合规开发利用"]},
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

    # 5. Render PNGs if LibreOffice + Poppler are available
    if shutil.which("pdftoppm") and (
        shutil.which("soffice") or os.path.exists("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    ):
        pngs = render_pptx_to_pngs(deck_path, os.path.join(work_dir, "render"), dpi=130)
        assert len(pngs) >= 5, f"Expected rendered slide PNGs, got {pngs}"
        print(f"[ok] Rendered {len(pngs)} PNG slides in {os.path.join(work_dir, 'render')}")

    print(f"[ok] All boardroom-ppt smoke tests passed! Artifacts in: {work_dir}")
    return work_dir


if __name__ == "__main__":
    target_dir = sys.argv[1] if len(sys.argv) > 1 else None
    out = run_smoke_test(keep_dir=target_dir)
    if target_dir is None:
        shutil.rmtree(out, ignore_errors=True)
