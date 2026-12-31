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
            ("核心指标一", "377.05 万", "注明口径或对标基准"),
            ("核心指标二", "99.2%", "实测达标率或覆盖率"),
            ("核心指标三", "3.52 年", "静态回收期或周期"),
            ("核心指标四", "-32%", "较同类平均成本降幅"),
        ],
        theme=theme,
    )
    add_native_table(
        s4,
        0.58,
        2.42,
        12.17,
        4.30,
        headers=["维度 / 分项", "基准方案指标", "对比参考值", "权威依据 / 数据出处"],
        rows=[
            ["核心模块投入", "280.00 万元", "同类均价 420 万", "省级财政信息化预算定额标准"],
            ["底座资源配置", "69.05 万元/年", "新建需 260 万", "直接复用现有云底座资源"],
            ["系统集成联调", "28.00 万元", "行业常规 10%", "按实际接口工作量据实核定"],
            ["合计 / 综合结论", "377.05 万元", "节约投入 32%+", "全周期成本可控、边界清晰"],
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
                ("基础设施", "复用存量云底座，硬件零重复投入"),
                ("交付周期", "批复后 15 周完成联调压测与上线"),
                ("合规风控", "域内加工＋三方国标评测＋唯一通道交付"),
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
