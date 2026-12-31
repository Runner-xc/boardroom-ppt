#!/usr/bin/env python3
"""Render real 16:9 native-editable PNG previews for all built-in `boardroom-ppt` styles.

Each preview showcases both a distinct visual style preset and a representative native
boardroom archetype (KPI + Table + Chart, Minutes Resolutions, 3-Column Matrix,
5-Node Actor Pipeline, Week-Level Roadmap), rendered via LibreOffice + Poppler.
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
from pathlib import Path

from pptx.util import Inches

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from scripts.boardroom_primitives import (
    BoardroomTheme,
    add_floating_card,
    add_native_table,
    add_styled_content_slide,
    build_actor_pipeline,
    build_board_resolutions,
    build_kpi_callout_strip,
    build_three_column_cards,
    build_timeline_steps,
    create_styled_presentation,
)
from scripts.chart_kit import plot_cashflow_payback
from scripts.qa_deck import render_pptx_to_pngs


def _build_roi_slide(prs, theme: BoardroomTheme, work_dir: Path, title: str, section: str, payback_title: str) -> None:
    s = add_styled_content_slide(prs, title, theme=theme, section_label=section, page_num=16)
    build_kpi_callout_strip(
        s,
        kpis=[
            ("建设期核定总投资", "377.05 万", "软件 280.00 万 + 云资源 69.05 万"),
            ("四年累计总营收", "1,997.35 万", "集团 60% 毛分成 1,198.41 万"),
            ("集团四年累计净利", "68.00 万", "已扣全周期运维续租与税费"),
            ("静态投资回收期", "3.52 年", "第 4 年上半年经营现金流转正"),
        ],
        theme=theme,
    )
    add_native_table(
        s,
        0.58,
        2.36,
        6.55,
        4.48,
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
        payback_label=payback_title,
        out_path=str(work_dir / f"chart_{theme.style_slug}.png"),
        primary_hex=f"#{theme.primary_hex}",
        emerald_hex=f"#{theme.success_hex}",
    )
    add_floating_card(s, 7.32, 2.36, 5.43, 4.48, theme=theme, top_accent_rgb=theme.primary)
    s.shapes.add_picture(chart_png, Inches(7.42), Inches(2.58), width=Inches(5.22))


def _build_resolutions_slide(prs, theme: BoardroomTheme) -> None:
    s = add_styled_content_slide(
        prs,
        "提请审议事项：提请党委会审定三项决策事项、一项协调事项",
        theme=theme,
        section_label="党政庄重红 · 审议收口",
        page_num=24,
    )
    build_board_resolutions(
        s,
        resolutions=[
            {
                "num": "01",
                "tag": "决策一",
                "title": "同意启动市级民生数据要素试点立项并锁定合规红线边界",
                "bullets": [
                    ("启动试点", "同意依托存量政务云底座开展场景试点建设，严控重复基础设施投入。"),
                    ("边界入文", "将“原始数据不出域、资产权属不改变、使用不超授权”正式写入立项批复。"),
                ],
            },
            {
                "num": "02",
                "tag": "决策二",
                "title": "核定建设期投资概算上限与次年运营预算列支口径",
                "bullets": [
                    ("建设概算", "核定建设期投资上限 377.05 万元（软件 280.00 万、首年云资源 69.05 万、集成 28.00 万）。"),
                    ("运营列支", "次年起运维续租及按批变动加工评测成本纳入年度经营预算据实核销。"),
                ],
            },
            {
                "num": "03",
                "tag": "决策三",
                "title": "授权依法公开招采并合同锁定全套源码与核心知识产权",
                "bullets": [
                    ("公开招采", "设置同类成熟底座能力与真实样本 POC 实测门槛，实际支出以中标合同为准。"),
                    ("权益锁定", "明确约定全部定制源码、核心算法文档、本地二开权及首年免费质保归属集团。"),
                ],
            },
            {
                "num": "04",
                "tag": "协调事项",
                "is_coordination": True,
                "title": "提请集团协调行业主管部门授权备案与内部轻量化配岗",
                "bullets": [
                    ("对外协调", "协调主管部门出具首批试点单位供数授权函，完成 40% : 60% 收益分成备案。"),
                    ("对内机制", "首年内部调配 2 名专职骨干，复用集团法务财务中台零增编，按季考核回款。"),
                ],
            },
        ],
        theme=theme,
    )


def _build_strategy_matrix_slide(prs, theme: BoardroomTheme) -> None:
    s = add_styled_content_slide(
        prs,
        "启动窗口判断：政策要求、存量底座与买单需求三端闭环，今年启动最优",
        theme=theme,
        section_label="麦肯锡咨询灰 · 战略研判",
        page_num=8,
    )
    build_three_column_cards(
        s,
        cards=[
            {
                "num": "01",
                "title": "政策要求刚性明确",
                "right_tag": "国办/部委发文",
                "subtitle": "公共数据授权运营试点窗口全面开启",
                "bullets": [
                    "国家与省市连续印发专项行动方案，明确年度示范指标",
                    "将存量公共资源合规开发利用纳入国企年度考核导向",
                    "先发试点有望获取首轮省级财政专项资金与标杆授牌",
                ],
            },
            {
                "num": "02",
                "title": "存量底座零重基建",
                "right_tag": "1 万例实盘验证",
                "subtitle": "现有云底座已汇聚百余家机构标准化资源",
                "bullets": [
                    "无需新建底层机房与采集网络，投资聚焦加工与交付",
                    "小样本全流程 POC 实测优于国标合规阈值",
                    "同类公开招标比价验证本项目造价低于市级均价 32%",
                ],
            },
            {
                "num": "03",
                "title": "首批真实需求在手",
                "right_tag": "覆盖首年 2.5 倍",
                "subtitle": "下游头部买方明确采购预算与交付标准",
                "bullets": [
                    "前期深度摸排覆盖 14 家核心买方，在手意向池充裕",
                    "首年 80 万例仅需消化需求池 39.6%",
                    "配套千例小样试用机制，显著压缩客户验证与签约周期",
                ],
            },
        ],
        theme=theme,
        lead_text="核心结论：政策红利、存量就绪度与商业化验证三项前置条件同步成立，边际投入产出比处于最佳窗口。",
        bottom_conclusion="战略建议：今年启动试点可锁定先发区域授权壁垒，以轻量化 377.05 万投入撬动四年 1,997.35 万经营体量。",
    )


def _build_pipeline_slide(prs, theme: BoardroomTheme) -> None:
    s = add_styled_content_slide(
        prs,
        "场景总体架构：存量医疗影像域内脱敏加工，依托唯一受控通道合规交付",
        theme=theme,
        section_label="政企生态青 · 业务闭环",
        page_num=10,
    )
    build_actor_pipeline(
        s,
        nodes=[
            {"actor": "行业主管部门", "stage": "存量云底座汇聚", "points": ["审定试点供数目录清单", "原始数据留存安全域内", "按规履行全过程监管"]},
            {"actor": "数据集团＋底座", "stage": "域内可控匿名化", "points": ["元数据清洗与像素脱敏", "自动嵌入批次追溯水印", "生成五档标准化产品包"]},
            {"actor": "独立第三方机构", "stage": "国标合规评测", "points": ["重标识风险 <5% 独立核验", "逐批出具权威评测报告", "不达标严禁进入上架环节"]},
            {"actor": "数据交易平台", "stage": "产品登记与撮合", "points": ["完成合规登记与明码挂牌", "严格审查买方资质用途", "签订标准授权使用协议"]},
            {"actor": "合规买方机构", "stage": "连接器加密交付", "points": ["依托可信连接器受控使用", "严禁二次扩散与超期留存", "全链路审计日志自动归档"]},
        ],
        boundaries=["原始数据不出域", "资产权属不改变", "使用范围不超授权"],
        trace_note="全流程五大责任主体权责清晰，批次级留痕可审计，兼顾医疗数据安全底线与科研创新供给效率",
        theme=theme,
        lead_text="以“域内加工 + 三方国标卡口 + 唯一连接器交付”为核心机制，将不可出域的原始资源转化为标准合规产品。",
    )


def _build_roadmap_slide(prs, theme: BoardroomTheme) -> None:
    s = add_styled_content_slide(
        prs,
        "实施路线图：四项前置条件基本就绪，批复后 15 周完成验收上线",
        theme=theme,
        section_label="极简雅致炭 · 推进计划",
        page_num=23,
    )
    build_timeline_steps(
        s,
        preconditions=[
            ("跨部门协调函", "已完成", "已取得数据主管部门试点协同支持复函", True),
            ("存量实盘抽检", "已完成", "已完成 1 万例真实样本质量与分布盘点", True),
            ("技术 POC 实测", "已完成", "全流程脱敏与三方国标评测一次达标", True),
            ("试点供数授权", "推进中", "立项批复后同步签署首批机构授权清单", False),
        ],
        phases=[
            {"title": "授权与公开招采", "window": "第 1–6 周", "actions": ["获取首批试点供数授权函", "挂网公开招采设 POC 门槛", "签约锁定源码与本地二开权"], "deliverable": "授权函 · 建设合同", "owner": "数据集团"},
            {"title": "域内部署与压测", "window": "第 7–13 周", "actions": ["安全域内核心模块部署联调", "完成 10 万例高并发吞吐压测", "独立第三方国标合规评测"], "deliverable": "压测与评测报告", "owner": "中标方 / 集团"},
            {"title": "终验移交与质保", "window": "第 14–15 周", "actions": ["组织专家终验与资产入账", "移交源码算法与运维培训", "正式启动首年免费质保期"], "deliverable": "终验资产移交单", "owner": "数据集团"},
            {"title": "挂牌交付与运营", "window": "第 16 周起", "actions": ["上架首批标准合规产品包", "发放千例小样促签种子客户", "连接器加密交付与分账结算"], "deliverable": "首单合同与台账", "owner": "运营项目组"},
        ],
        theme=theme,
    )


def generate_all_previews(out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    specs = [
        ("国企科技蓝", "soe-tech-blue"),
        ("党政庄重红", "party-gov-red"),
        ("麦肯锡咨询灰", "mckinsey-consulting"),
        ("政企生态青", "gov-teal-modern"),
        ("投行资本深蓝", "ib-navy-gold"),
        ("极简雅致炭", "minimal-slate"),
    ]

    with tempfile.TemporaryDirectory(prefix="boardroom_previews_") as tmp:
        tmp_dir = Path(tmp)
        for style_name, slug in specs:
            theme = BoardroomTheme.from_style(style_name)
            prs = create_styled_presentation(theme)
            if slug == "soe-tech-blue":
                _build_roi_slide(
                    prs,
                    theme,
                    tmp_dir,
                    "投资回报：扣除全周期固定与变动支出，四年净利 68.00 万、3.52 年回本",
                    "国企科技蓝 · 投资回报",
                    "全周期现金流平衡曲线（3.52 年静态回本）",
                )
            elif slug == "party-gov-red":
                _build_resolutions_slide(prs, theme)
            elif slug == "mckinsey-consulting":
                _build_strategy_matrix_slide(prs, theme)
            elif slug == "gov-teal-modern":
                _build_pipeline_slide(prs, theme)
            elif slug == "ib-navy-gold":
                _build_roi_slide(
                    prs,
                    theme,
                    tmp_dir,
                    "投委会财务测算：严控资本开支与全口径税费，第 4 年实现净现金流转正",
                    "投行资本深蓝 · 财务尽调",
                    "项目全周期现金流与静态回收期测算",
                )
            elif slug == "minimal-slate":
                _build_roadmap_slide(prs, theme)

            pptx_path = tmp_dir / f"{slug}.pptx"
            prs.save(str(pptx_path))
            render_dir = tmp_dir / f"render_{slug}"
            pngs = render_pptx_to_pngs(str(pptx_path), str(render_dir), dpi=150)
            if not pngs:
                raise RuntimeError(f"Failed to render preview for {style_name}")
            dst = out_dir / f"{slug}.png"
            shutil.copyfile(pngs[0], dst)
            print(f"[ok] {style_name} ({slug}) -> {dst}")


if __name__ == "__main__":
    generate_all_previews(REPO_ROOT / "assets" / "style-previews")
