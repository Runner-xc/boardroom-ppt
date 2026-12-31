#!/usr/bin/env python3
"""Generate 12-slide (4x3 grid) full-deck style overview sheets for all 6 built-in styles.

Each preview sheet (`assets/style-previews/<slug>.png`) renders an entire 12-slide fictional,
generic presentation (Cover -> TOC -> Policy/Context -> 5-Step Flow -> Layered Architecture ->
Pie + Heatmap -> KPI + Table + Trend Chart -> Before/After Comparison -> Cross-Role Swimlane ->
Fishbone Diagnosis -> Gantt Schedule -> Closing) via `python-pptx` + LibreOffice + Poppler,
and composites the 12 slides into a clean 4x3 numbered overview board.
"""

from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List

from PIL import Image, ImageDraw, ImageFilter, ImageFont
from pptx.util import Inches

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from scripts.boardroom_primitives import (
    BoardroomTheme,
    add_floating_card,
    add_native_table,
    add_styled_closing_slide,
    add_styled_content_slide,
    add_styled_cover_slide,
    add_styled_toc_slide,
    build_actor_pipeline,
    build_board_resolutions,
    build_comparison_cards,
    build_fishbone_diagram,
    build_kpi_callout_strip,
    build_layered_architecture,
    build_native_gantt,
    build_swimlane_diagram,
    build_three_column_cards,
    create_styled_presentation,
)
from scripts.chart_kit import plot_cashflow_payback, plot_heatmap, plot_pie_chart
from scripts.qa_deck import render_pptx_to_pngs


DEMO_THEMES: Dict[str, Dict[str, Any]] = {
    "soe-tech-blue": {
        "cover_title": "智慧园区综合能效管理平台建设方案",
        "cover_sub": "物联网表计利旧接入与冷站照明分时智控示范工程",
        "org": "汇报人：张三 ｜ 智慧能源事业部",
        "date": "2026.06",
        "domain_noun": "园区能效",
    },
    "party-gov-red": {
        "cover_title": "便民政务服务大厅标准化升级工作汇报",
        "cover_sub": "“高效办成一件事”窗口集成与线上线下一体化服务方案",
        "org": "汇报单位：市政务服务管理中心",
        "date": "2026.06",
        "domain_noun": "政务服务",
    },
    "mckinsey-consulting": {
        "cover_title": "制造业区域供应链协同效率提升战略评估",
        "cover_sub": "库存周转优化、多级产销协同与区域仓储网络重构研究",
        "org": "汇报团队：战略与运营规划项目组",
        "date": "2026.06",
        "domain_noun": "供应链协同",
    },
    "gov-teal-modern": {
        "cover_title": "城市公园绿地智慧管养与低碳改造方案",
        "cover_sub": "精准滴灌节水、光伏照明替代与精细化生态养护工程",
        "org": "汇报团队：城市园林生态建设专班",
        "date": "2026.06",
        "domain_noun": "生态管养",
    },
    "ib-navy-gold": {
        "cover_title": "智能装备产线技改扩产项目投资评估报告",
        "cover_sub": "柔性自动化产线升级、良率提升与全周期现金流测算",
        "org": "汇报部门：产业投资评审委员会",
        "date": "2026.06",
        "domain_noun": "产线技改",
    },
    "minimal-slate": {
        "cover_title": "企业级云原生研发效能平台架构升级评审",
        "cover_sub": "流水线构建加速、自动化测试门禁与容器资源弹性调度",
        "org": "汇报团队：平台工程技术委员会",
        "date": "2026.06",
        "domain_noun": "研发效能",
    },
}


def build_12_slide_demo_deck(theme: BoardroomTheme, meta: Dict[str, Any], tmp_dir: Path) -> Path:
    """Build a complete 12-slide native-editable showcase deck for `theme`."""
    prs = create_styled_presentation(theme)
    dn = meta["domain_noun"]
    slug = theme.style_slug

    # 1. Cover
    add_styled_cover_slide(
        prs,
        title=meta["cover_title"],
        subtitle=meta["cover_sub"],
        org_line=meta["org"],
        date_line=f"汇报日期：{meta['date']}",
        theme=theme,
        badge_text=f"{theme.style_name} · 完整风格模板",
    )

    # 2. TOC
    add_styled_toc_slide(
        prs,
        parts=[
            ("01", "建设背景与核心诉求", f"{dn}行业趋势、政策标准要求与现状诊断"),
            ("02", "总体思路与技术架构", "端到端业务闭环流程与三层系统功能架构"),
            ("03", "调研数据与效益测算", "分项结构占比、潜力热力矩阵与四年现金流测算"),
            ("04", "协同机制与实施排期", "改造前后对比、多角色协同泳道与双周排期甘特图"),
            ("05", "重点结论与请示事项", "核心建设指标汇总与提请审定事项清单"),
        ],
        theme=theme,
        heading="汇报目录 CONTENTS",
    )

    # 3. Three-column Context & Drivers
    s3 = add_styled_content_slide(
        prs,
        f"01 建设背景：政策导向明确、既有设施完备，具备启动{dn}升级条件",
        theme=theme,
        section_label="01 背景与依据",
        page_num=3,
    )
    build_three_column_cards(
        s3,
        cards=[
            {
                "num": "01",
                "title": "行业标准要求明确",
                "right_tag": "标准规范指引",
                "subtitle": f"{dn}数字化精细管控纳入年度考核",
                "bullets": [
                    "国家与地方相继发布节能提效与数字化升级指引",
                    "要求重点单位年内建成在线监测与量化评估体系",
                    "达标示范项目可按规定申报专项扶持资金",
                ],
            },
            {
                "num": "02",
                "title": "既有硬件直接利旧",
                "right_tag": "零新建机房",
                "subtitle": "前期已完成首批 3 个试点区域设备清查",
                "bullets": [
                    "既有终端传感器与网络网关完好率达 98.5%",
                    "直接复用现有云主机资源，大幅压减硬件采购",
                    "90 天小范围试运行验证核心指标全部达标",
                ],
            },
            {
                "num": "03",
                "title": "降本提效空间清晰",
                "right_tag": "实测依据充分",
                "subtitle": "业务部门与服务对象升级诉求迫切",
                "bullets": [
                    "传统人工巡检与经验调度存在 18%–25% 优化空间",
                    "首批试点用户已完成现场调研与需求确认",
                    "标准化模块可在验收后快速向其余站点复制",
                ],
            },
        ],
        theme=theme,
        lead_text=f"围绕“利旧降本、精准调控、闭环可测”三条主线，推动{dn}由人工粗放管理向自动精细运营升级。",
        bottom_conclusion="核心判断：当前启动无需大规模土建与硬件投入，投资回收周期可控、示范价值突出。",
    )

    # 4. Five-node Process Flow
    s4 = add_styled_content_slide(
        prs,
        f"02 业务路线：五个核心环节构建{dn}全链路闭环管理",
        theme=theme,
        section_label="02 总体路线",
        page_num=4,
    )
    build_actor_pipeline(
        s4,
        nodes=[
            {"actor": "现场感知终端", "stage": "实时状态采集", "points": ["分钟级采集运行参数", "边缘网关断点续传", "自动校验异常噪点"]},
            {"actor": "智能分析引擎", "stage": "负荷诊断预测", "points": ["识别低效空载时段", "构建多维基线模型", "生成优化调度建议"]},
            {"actor": "联动控制中心", "stage": "策略自动执行", "points": ["分时分级下发指令", "异常工况秒级告警", "保留人工一键接管"]},
            {"actor": "独立核算模块", "stage": "成效量化评估", "points": ["对照基线核算节降率", "自动汇总月度台账", "生成可视化评估单"]},
            {"actor": "业务运营团队", "stage": "持续复盘推广", "points": ["按季优化策略参数", "输出标准配置模板", "分批推广至新站点"]},
        ],
        boundaries=["生产业务零中断", "关键控制有人工兜底", "评估口径透明可复核"],
        trace_note="全链路运行日志自动归档留痕，兼顾日常运行安全性与持续提质降本目标",
        theme=theme,
        lead_text="打通“采集—诊断—调控—核算—复盘”五步闭环，确保每一项优化动作都有据可查、有账可算。",
    )

    # 5. Layered Architecture
    s5 = add_styled_content_slide(
        prs,
        f"03 系统架构：分层解耦设计支撑{dn}快速接入与弹性扩展",
        theme=theme,
        section_label="02 系统架构",
        page_num=5,
    )
    build_layered_architecture(
        s5,
        layers=[
            {"layer": "业务应用层", "sub": "面向管理与一线", "modules": ["全局运行监控看板", "智能工单派发中心", "月度成效核算报表", "移动端预警助手"]},
            {"layer": "核心引擎层", "sub": "智能算法与规则", "modules": [{"name": "时序负荷预测", "desc": "多因子动态建模"}, {"name": "策略规则引擎", "desc": "可视化阈值编排"}, {"name": "异常根因定位", "desc": "多维指标关联分析"}]},
            {"layer": "底座接入层", "sub": "利旧既有设施", "modules": ["多协议物联网关", "既有业务库只读同步", "时序数据存储集群", "安全权限与审计服务"]},
        ],
        theme=theme,
        lead_text="底层兼容既有终端协议，中层沉淀通用算法组件，上层面向不同角色提供轻量化看板。",
    )

    # 6. Survey Analysis (Pie + Heatmap)
    s6 = add_styled_content_slide(
        prs,
        "04 调研分析 (1)：既有损耗结构分布与重点区域优化潜力热力矩阵",
        theme=theme,
        section_label="03 数据分析",
        page_num=6,
    )
    pie_png = plot_pie_chart(
        ["核心主设备", "辅助公用系统", "夜间待机损耗", "调度衔接损耗"],
        [44.0, 26.0, 18.0, 12.0],
        "现状分项资源消耗占比",
        str(tmp_dir / f"{slug}_pie.png"),
        colors=list(theme.chart_palette),
    )
    heat_png = plot_heatmap(
        row_labels=["示范区 A", "示范区 B", "示范区 C"],
        col_labels=["分时调控", "空载关停", "变频改造", "预防维护"],
        matrix=[[9.2, 8.6, 7.4, 8.0], [8.5, 9.1, 6.8, 7.7], [7.9, 8.3, 9.0, 8.4]],
        title_label="各示范区域分项优化潜力评分矩阵（10分制）",
        out_path=str(tmp_dir / f"{slug}_heat.png"),
        primary_hex=f"#{theme.primary_hex}",
    )
    add_floating_card(s6, 0.58, 1.18, 5.25, 5.62, theme=theme, top_accent_rgb=theme.primary)
    s6.shapes.add_picture(pie_png, Inches(0.74), Inches(1.72), width=Inches(4.92))
    add_floating_card(s6, 6.08, 1.18, 6.67, 5.62, theme=theme, top_accent_rgb=theme.primary)
    s6.shapes.add_picture(heat_png, Inches(6.26), Inches(1.58), width=Inches(6.30))

    # 7. Economic / ROI Ledger & Cashflow Curve
    s7 = add_styled_content_slide(
        prs,
        "04 效益测算 (2)：总预算 480 万，四年累计净收益 145 万、2.6 年回本",
        theme=theme,
        section_label="03 投入产出",
        page_num=7,
    )
    build_kpi_callout_strip(
        s7,
        kpis=[
            ("建设期总预算", "480.00 万", "平台研发 320 万 + 接入 160 万"),
            ("四年累计总收益", "1,620.00 万", "综合节支与服务收入合计"),
            ("四年累计净收益", "145.00 万", "已扣全周期运维与税费"),
            ("静态投资回收期", "2.60 年", "第 3 年中累计现金流转正"),
        ],
        theme=theme,
    )
    add_native_table(
        s7,
        0.58,
        2.36,
        6.55,
        4.46,
        headers=["年度", "覆盖规模", "年度总收益", "折算净流入", "全成本含税", "累计净现金流"],
        rows=[
            ["第 1 年", "3 个示范区", "300.00 万", "210.00 万", "510.00 万", "-300.00 万"],
            ["第 2 年", "6 个示范区", "384.00 万", "268.80 万", "128.80 万", "-160.00 万"],
            ["第 3 年", "9 个示范区", "456.00 万", "319.20 万", "139.20 万", "+20.00 万"],
            ["第 4 年", "12 个示范区", "480.00 万", "336.00 万", "211.00 万", "+145.00 万"],
            ["四年合计", "12 个示范区", "1,620.00 万", "1,134.00 万", "989.00 万", "+145.00 万"],
        ],
        col_widths=[0.95, 1.15, 1.10, 1.10, 1.10, 1.15],
        highlight_rows=(5,),
        theme=theme,
    )
    payback_png = plot_cashflow_payback(
        years=["第1年", "第2年", "第3年", "第4年"],
        inflows=[210.0, 268.8, 319.2, 336.0],
        outflows=[510.0, 128.8, 139.2, 211.0],
        cum_net=[-300.0, -160.0, 20.0, 145.0],
        payback_label="四年期投入产出与累计净现金流曲线",
        out_path=str(tmp_dir / f"{slug}_payback.png"),
        primary_hex=f"#{theme.primary_hex}",
        emerald_hex=f"#{theme.success_hex}",
    )
    add_floating_card(s7, 7.32, 2.36, 5.43, 4.46, theme=theme, top_accent_rgb=theme.primary)
    s7.shapes.add_picture(payback_png, Inches(7.42), Inches(2.56), width=Inches(5.22))

    # 8. Before vs After Comparison
    s8 = add_styled_content_slide(
        prs,
        f"04 效果对比 (3)：传统管理模式与智能化升级方案核心指标对照",
        theme=theme,
        section_label="03 对比效果",
        page_num=8,
    )
    build_comparison_cards(
        s8,
        left_spec={
            "title": "升级前：传统人工分散管理",
            "tag": "现状基线",
            "items": [
                ("数据获取", "人工按月抄表汇总，滞后 15–30 天"),
                ("异常响应", "被动等待报修，平均排查耗时 > 4 小时"),
                ("运行损耗", "空载与非工时待机损耗占总消耗 18%+"),
                ("投入成本", "各站点独立采购软硬件，重复投入高"),
            ],
        },
        right_spec={
            "title": "升级后：集约化在线智控平台",
            "tag": "本方案目标",
            "items": [
                ("数据获取", "分钟级自动采集看板，异常实时弹窗定位"),
                ("异常响应", "策略自动联动处置，平均闭环耗时 < 15 分钟"),
                ("运行损耗", "分时变频与按需启停，综合节降率达 18%–22%"),
                ("投入成本", "一套平台多站点复用，综合造价降低 28%"),
            ],
        },
        theme=theme,
        lead_text="在不影响日常生产运行的前提下，将事后人工统计升级为事中自动调控。",
    )

    # 9. Cross-Department Swimlane
    s9 = add_styled_content_slide(
        prs,
        "05 协同泳道：四大参与角色按三阶段明确权责分工与交付接口",
        theme=theme,
        section_label="04 协同机制",
        page_num=9,
    )
    build_swimlane_diagram(
        s9,
        stages=["阶段一：摸排与接口准备", "阶段二：部署与试运行", "阶段三：验收与常态运营"],
        lanes=[
            {"role": "业务主管方", "steps": ["审定试点范围与考核基线", "", "组织专家终验与成效复核"]},
            {"role": "项目实施组", "steps": ["核对设备清册与通讯协议", "平台部署与调控策略联调", "移交全套源码与运维手册"]},
            {"role": "现场物业/运维", "steps": ["配合开放边缘网关接口", "参与异常工况人工兜底演练", "执行日常巡检与工单闭环"]},
            {"role": "使用单位代表", "steps": ["确认重点保障时段需求", "体验 30 天试运行看板", "按月核对成效账单并反馈"]},
        ],
        theme=theme,
    )

    # 10. Fishbone Root-Cause Diagnosis
    s10 = add_styled_content_slide(
        prs,
        f"06 症结诊断：制约既有{dn}管理效能的四大根因拆解",
        theme=theme,
        section_label="04 根因分析",
        page_num=10,
    )
    build_fishbone_diagram(
        s10,
        effect_head=f"既有{dn}\n综合损耗偏高",
        categories=[
            {"category": "监测手段", "causes": ["缺乏分项实时计量看板", "历史台账口径不统一"]},
            {"category": "控制策略", "causes": ["主设备长期固定参数运行", "缺少峰谷与负荷联动策略"]},
            {"category": "协同流程", "causes": ["跨部门报修响应链条长", "缺少自动化预警派单闭环"]},
            {"category": "考核激励", "causes": ["缺乏分区域量化对标基线", "节降成效难以精确归因"]},
        ],
        theme=theme,
    )

    # 11. Gantt Schedule + Action Plan
    s11 = add_styled_content_slide(
        prs,
        "07 实施排期：立项批复后 12 周五大任务节点与里程碑甘特图",
        theme=theme,
        section_label="05 推进计划",
        page_num=11,
    )
    build_native_gantt(
        s11,
        periods=["第1-2周", "第3-4周", "第5-6周", "第7-8周", "第9-10周", "第11-12周"],
        tasks=[
            {"task": "现场终端核查与接口冻结", "owner": "项目专班", "start": 0, "span": 1, "milestone": "清册冻结", "done": True},
            {"task": "公开招采与合同签署", "owner": "采购中心", "start": 0, "span": 2, "milestone": "签订合同"},
            {"task": "核心平台部署与网关联调", "owner": "实施团队", "start": 2, "span": 2, "milestone": "数据贯通"},
            {"task": "智能调控策略压测与试运行", "owner": "实施+运维", "start": 3, "span": 2, "milestone": "试运行达标"},
            {"task": "专家竣工验收与源码移交", "owner": "业务主管方", "start": 5, "span": 1, "milestone": "正式投运"},
        ],
        theme=theme,
    )

    # 12. Closing Slide
    add_styled_closing_slide(
        prs,
        headline="感谢聆听！敬请批评指正",
        subline=f"{meta['org']} ｜ {meta['date']}",
        theme=theme,
    )

    out_pptx = tmp_dir / f"{slug}_full12.pptx"
    prs.save(str(out_pptx))
    return out_pptx


def _load_number_font(size_px: int = 24) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        "/System/Library/Fonts/Helvetica.ttc",
        "/System/Library/Fonts/SFNS.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ]
    for p in candidates:
        if Path(p).exists():
            try:
                return ImageFont.truetype(p, size_px)
            except Exception:
                continue
    return ImageFont.load_default()


def compose_4x3_contact_sheet(slide_pngs: List[str], out_png: Path) -> Path:
    """Composite 12 slide PNGs into a clean 4x3 full-deck style overview sheet (`2400 x 1380`)."""
    if len(slide_pngs) < 12:
        raise ValueError(f"Expected 12 slide PNGs, got {len(slide_pngs)}")

    cols, rows = 4, 3
    board_w, board_h = 2400, 1380
    pad_x, pad_top, pad_bot = 52, 44, 30
    gap_x, gap_y = 40, 56  # gap_y leaves crisp space for slide number labels 1..12

    thumb_w = (board_w - 2 * pad_x - (cols - 1) * gap_x) // cols
    thumb_h = int(round(thumb_w * 9.0 / 16.0))

    # Recompute exact board_h to keep balanced top/bottom margins
    total_grid_h = rows * thumb_h + (rows - 1) * gap_y + 34
    board_h = pad_top + total_grid_h + pad_bot

    board = Image.new("RGBA", (board_w, board_h), (240, 242, 246, 255))
    font = _load_number_font(23)

    for idx in range(12):
        r_i = idx // cols
        c_i = idx % cols
        x = pad_x + c_i * (thumb_w + gap_x)
        y = pad_top + r_i * (thumb_h + gap_y)

        # Soft drop shadow behind each slide thumbnail
        sh_pad = 14
        shadow_layer = Image.new("RGBA", (thumb_w + sh_pad * 2, thumb_h + sh_pad * 2), (0, 0, 0, 0))
        sh_draw = ImageDraw.Draw(shadow_layer)
        sh_draw.rectangle(
            [sh_pad, sh_pad + 3, sh_pad + thumb_w, sh_pad + thumb_h + 3],
            fill=(15, 23, 42, 38),
        )
        shadow_layer = shadow_layer.filter(ImageFilter.GaussianBlur(radius=6))
        board.alpha_composite(shadow_layer, (x - sh_pad, y - sh_pad))

        # Resize slide cleanly with Lanczos resampling
        with Image.open(slide_pngs[idx]) as im:
            slide_im = im.convert("RGBA").resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
        board.alpha_composite(slide_im, (x, y))

        # Crisp 1px border around each slide card + slide number centered underneath
        draw = ImageDraw.Draw(board)
        draw.rectangle([x, y, x + thumb_w - 1, y + thumb_h - 1], outline=(212, 219, 228, 255), width=1)

        label = str(idx + 1)
        bbox = draw.textbbox((0, 0), label, font=font)
        tw = bbox[2] - bbox[0]
        draw.text((x + (thumb_w - tw) / 2, y + thumb_h + 11), label, fill=(30, 41, 59, 255), font=font)

    out_png.parent.mkdir(parents=True, exist_ok=True)
    board.convert("RGB").save(str(out_png), format="PNG", optimize=True)
    return out_png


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

    with tempfile.TemporaryDirectory(prefix="boardroom_12sheet_") as tmp:
        tmp_dir = Path(tmp)
        for style_name, slug in specs:
            theme = BoardroomTheme.from_style(style_name)
            deck_pptx = build_12_slide_demo_deck(theme, DEMO_THEMES[slug], tmp_dir)
            render_dir = tmp_dir / f"render_{slug}"
            pngs = render_pptx_to_pngs(str(deck_pptx), str(render_dir), dpi=130)
            out_file = out_dir / f"{slug}.png"
            compose_4x3_contact_sheet(pngs, out_file)
            print(f"[ok] 12-slide overview sheet: {style_name} ({slug}) -> {out_file}")


if __name__ == "__main__":
    generate_all_previews(REPO_ROOT / "assets" / "style-previews")
