#!/usr/bin/env python3
"""Build and validate the fixed `.pptx` template library (`templates/*.pptx`) or a custom template from a style spec.

Each generated `.pptx` template conforms to `references/template-library-spec.md` with 6 canonical benchmark slides:
  1. Cover (`cover`)
  2. Table of Contents (`toc`)
  3. Section Divider (`divider`)
  4. Benchmark Content + KPI + Native Table (`content`)
  5. Split Comparison / Visual Card Benchmark (`content`)
  6. Closing (`closing`)
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Optional

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from scripts.boardroom_primitives import (
    BoardroomTheme,
    add_native_table,
    add_styled_closing_slide,
    add_styled_content_slide,
    add_styled_cover_slide,
    add_styled_divider_slide,
    add_styled_toc_slide,
    build_comparison_cards,
    build_kpi_callout_strip,
    create_styled_presentation,
)
from scripts.extract_template import extract_theme_profile
from scripts.style_presets import list_styles, save_custom_style


def build_standard_template_pptx(theme: BoardroomTheme, out_pptx: Path) -> Path:
    """Create a 6-slide compliant master `.pptx` template for `theme`."""
    prs = create_styled_presentation(theme)

    # S01: Cover
    add_styled_cover_slide(
        prs,
        title=f"{theme.style_name} · 标准汇报母版",
        subtitle="100% 原生可编辑 · 六页标准母版骨架（封面 / 目录 / 过渡 / 表格 / 对比 / 封底）",
        org_line="汇报单位名称（可直接编辑替换）",
        date_line="202X 年 XX 月",
        theme=theme,
        badge_text=theme.style_name,
    )

    # S02: TOC
    add_styled_toc_slide(
        prs,
        parts=[
            ("01", "项目背景与核心依据", "政策导向、市场调研与现实业务需求"),
            ("02", "总体思路与实施方案", "业务架构、核心流程与关键突破点"),
            ("03", "投入测算与综合效益", "成本构成、投入产出对比与核心价值"),
            ("04", "实施计划与提请事项", "里程碑排期、资源保障与需拍板事项"),
        ],
        theme=theme,
        heading="汇报目录",
    )

    # S03: Section Divider
    add_styled_divider_slide(
        prs,
        part_num="01",
        part_title="章节标题：突出本章核心判断",
        part_subtitle="一句话点明本章节的核心逻辑或关键结论（≤28 字）",
        theme=theme,
    )

    # S04: Benchmark Content Slide (KPI + Native Table)
    s4 = add_styled_content_slide(
        prs,
        title="基准样板页：单行结论标题点明核心观点与关键数字（≤32字）",
        theme=theme,
        section_label="01 核心论证",
        page_num=4,
    )
    build_kpi_callout_strip(
        s4,
        kpis=[
            ("项目建设总预算", "480.00 万", "含平台研发与首年云资源"),
            ("试点综合达标率", "98.6%", "连续 90 天运行实测指标"),
            ("静态投资回收期", "2.60 年", "第 3 年中实现现金流转正"),
            ("单位改造成本降幅", "-28%", "对比同类公开中标均价"),
        ],
        theme=theme,
    )
    add_native_table(
        s4,
        0.58,
        2.42,
        12.17,
        4.30,
        headers=["预算科目", "核定投入金额", "同类项目均价", "测算依据与公开出处"],
        rows=[
            ["核心平台软件研发", "320.00 万元", "同类均价 450 万", "省级财政信息化项目预算定额标准"],
            ["物联网与云资源配置", "110.00 万元", "新建机房需 280 万", "复用既有云主机与边缘网关"],
            ["系统联调与集成部署", "50.00 万元", "行业常规占比 12%", "按实际对接工作量据实核定"],
            ["建设期总预算合计", "480.00 万元", "综合节约 28%+", "全周期运维与税费边界清晰"],
        ],
        col_widths=[2.60, 2.60, 2.60, 4.37],
        highlight_rows=(4,),
        theme=theme,
    )

    # S05: Split Comparison Slide
    s5 = add_styled_content_slide(
        prs,
        title="对比样板页：传统建设模式与本方案核心指标前后对照",
        theme=theme,
        section_label="02 方案对比",
        page_num=5,
    )
    build_comparison_cards(
        s5,
        left_spec={
            "title": "传统分散建设模式",
            "tag": "改造前 / 对照组",
            "items": [
                ("基础设施", "重复采购硬件机房，前期沉没成本高"),
                ("交付周期", "立项至上线普遍超过 9–12 个月"),
                ("合规风控", "人工线下抽检，缺乏批次级留痕追溯"),
            ],
        },
        right_spec={
            "title": "本方案集约化模式",
            "tag": "推荐方案",
            "items": [
                ("基础设施", "复用既有云主机与物联网关，硬件零重复采购"),
                ("交付周期", "立项后 12 周完成全部模块联调与试运行"),
                ("运维风控", "在线自动巡检告警＋全流程操作留痕可审计"),
            ],
        },
        theme=theme,
        lead_text="通过复用存量底座与标准化交付卡口，在缩短建设周期的同时压降综合造价。",
    )

    # S06: Closing
    add_styled_closing_slide(
        prs,
        headline="汇报完毕，敬请批评指正！",
        subline=f"模板样式：{theme.style_name}（{theme.style_slug}）",
        theme=theme,
    )

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    return out_pptx


def build_all_builtin_templates(templates_dir: Optional[Path] = None) -> list[Path]:
    out_root = templates_dir or (REPO_ROOT / "templates")
    out_root.mkdir(parents=True, exist_ok=True)
    built: list[Path] = []
    for spec in list_styles(include_user=False):
        theme = BoardroomTheme.from_style(spec["slug"])
        out_file = out_root / f"{spec['slug']}.pptx"
        build_standard_template_pptx(theme, out_file)
        prof = extract_theme_profile(str(out_file))
        roles = prof.get("role_representatives", {})
        for expected_role in ("cover", "toc", "divider", "content", "closing"):
            if expected_role not in roles:
                raise RuntimeError(f"Template {out_file} missing canonical role '{expected_role}': {roles}")
        built.append(out_file)
        print(f"[ok] Built & validated fixed template -> {out_file} (roles={list(roles.keys())})")
    return built


def main() -> None:
    parser = argparse.ArgumentParser(description="Build fixed .pptx template library or synthesize a custom .pptx template from JSON spec.")
    parser.add_argument("--all-builtin", action="store_true", help="Build all 6 built-in .pptx templates under templates/.")
    parser.add_argument("--from-spec", default=None, help="Path to custom style JSON/MD spec (e.g. extracted from a style reference image).")
    parser.add_argument("--out-pptx", default=None, help="Output .pptx path when --from-spec is used.")
    parser.add_argument("--save-to-library", action="store_true", help="Also persist --from-spec into ~/.boardroom-ppt/styles/ for reuse.")
    args = parser.parse_args()

    if args.from_spec:
        spec_path = Path(args.from_spec).expanduser()
        theme = BoardroomTheme.from_style(str(spec_path))
        out_pptx = Path(args.out_pptx) if args.out_pptx else (REPO_ROOT / "templates" / f"{theme.style_slug}.pptx")
        build_standard_template_pptx(theme, out_pptx)
        print(f"[ok] Built custom template -> {out_pptx}")
        if args.save_to_library and spec_path.suffix.lower() == ".json":
            spec_data = json.loads(spec_path.read_text(encoding="utf-8"))
            saved = save_custom_style(spec_data.get("name", theme.style_name), spec_data, best_for=spec_data.get("best_for", "定制汇报场景"))
            print(f"[ok] Saved style spec to user library -> {saved}")
        return

    build_all_builtin_templates()


if __name__ == "__main__":
    main()
