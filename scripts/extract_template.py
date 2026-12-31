#!/usr/bin/env python3
"""Dynamic reference PPTX template inspector and OOXML-safe slide cloner.

Extracts `theme_profile.json` (canvas size, header chrome geometry, title gradient,
brand color palette with airy-light visual guardrails, table header gradient, and
slide role catalog) and optionally builds a multi-slide skeleton PPTX cloned from
selected benchmark slides of the user's reference template.
"""

from __future__ import annotations

import argparse
import collections
import copy
import json
import os
import re
from typing import Any, Dict, List, Optional, Sequence, Tuple

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

EMU_PER_INCH = 914400.0
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

DEFAULT_HEADER_GRAD_XML = (
    '<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    "<a:gsLst>"
    '<a:gs pos="0"><a:srgbClr val="1486CB"/></a:gs>'
    '<a:gs pos="50000"><a:srgbClr val="1F5FBF"/></a:gs>'
    '<a:gs pos="100000"><a:srgbClr val="2A34B2"/></a:gs>'
    "</a:gsLst>"
    '<a:lin ang="5400000" scaled="1"/>'
    "</a:gradFill>"
)


def _hex_to_rgb01(hex_str: str) -> Tuple[float, float, float]:
    h = hex_str.strip().lstrip("#")
    if len(h) != 6:
        return (0.5, 0.5, 0.5)
    return (int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0)


def relative_luminance(hex_str: str) -> float:
    r, g, b = _hex_to_rgb01(hex_str)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def color_saturation(hex_str: str) -> float:
    r, g, b = _hex_to_rgb01(hex_str)
    mx, mn = max(r, g, b), min(r, g, b)
    if mx == 0:
        return 0.0
    return (mx - mn) / mx


def _extract_shape_texts(slide) -> List[Tuple[float, float, str]]:
    items: List[Tuple[float, float, str]] = []
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip():
            txt = re.sub(r"\s+", " ", sh.text_frame.text.strip())
            items.append((sh.top / EMU_PER_INCH, sh.left / EMU_PER_INCH, txt))
        elif sh.has_table:
            cell_txts = [
                re.sub(r"\s+", " ", c.text_frame.text.strip())
                for row in sh.table.rows
                for c in row.cells
                if c.text_frame.text.strip()
            ]
            if cell_txts:
                items.append((sh.top / EMU_PER_INCH, sh.left / EMU_PER_INCH, " | ".join(cell_txts[:6])))
        elif sh.shape_type == 6:  # GROUP
            for ch in sh.shapes:
                if ch.has_text_frame and ch.text_frame.text.strip():
                    txt = re.sub(r"\s+", " ", ch.text_frame.text.strip())
                    items.append((ch.top / EMU_PER_INCH, ch.left / EMU_PER_INCH, txt))
    items.sort()
    return items


def _classify_slide(idx_1based: int, total: int, slide, texts: List[Tuple[float, float, str]]) -> str:
    if slide._element.get("show") == "0":
        return "hidden"
    lead = texts[0][2].strip() if texts else ""
    joined = " ".join(t[2] for t in texts[:5])
    has_tbl = any(sh.has_table for sh in slide.shapes)
    if idx_1based == 1:
        return "cover"
    if idx_1based == total and total >= 4 and (len(texts) == 0 or any(k in joined for k in ("感谢", "谢谢", "THANK", "敬请"))):
        return "closing"
    if idx_1based in (2, 3) and not has_tbl and len(lead) <= 20 and any(
        k in lead.upper() for k in ("目录", "CONTENTS", "AGENDA")
    ):
        return "toc"
    if not has_tbl and (
        bool(re.search(r"\bPART\s*0?\d\b", joined, re.I))
        or (len(texts) <= 5 and any(t[2] in ("01", "02", "03", "04", "05", "一", "二", "三", "四", "五") for t in texts))
    ):
        return "divider"
    return "content"


def _detect_header_chrome(slide) -> Dict[str, Any]:
    """Identify leading header shapes at top of a content slide and locate the title textbox."""
    keep_n = 0
    title_idx: Optional[int] = None
    title_box = [1.00, 0.25, 10.50, 0.44]
    title_font = None
    title_pt = 20.0
    title_color_hex = None
    title_grad_xml = None

    for idx, sh in enumerate(slide.shapes):
        top_in = sh.top / EMU_PER_INCH
        h_in = sh.height / EMU_PER_INCH
        left_in = sh.left / EMU_PER_INCH
        w_in = sh.width / EMU_PER_INCH
        if idx == keep_n and top_in < 0.95 and h_in < 0.90:
            keep_n += 1
        if (
            title_idx is None
            and sh.has_text_frame
            and top_in < 0.85
            and left_in >= 0.35
            and w_in >= 3.0
            and sh.text_frame.text.strip()
        ):
            title_idx = idx
            title_box = [round(left_in, 3), round(top_in, 3), round(w_in, 3), round(h_in, 3)]
            p0 = sh.text_frame.paragraphs[0]
            if p0.runs:
                r0 = p0.runs[0]
                title_font = r0.font.name
                if r0.font.size:
                    title_pt = round(r0.font.size.pt, 1)
                if r0.font.color and r0.font.color.type == 1:
                    title_color_hex = str(r0.font.color.rgb)
                rPr = r0._r.find(qn("a:rPr"))
                if rPr is not None:
                    grad = rPr.find(qn("a:gradFill"))
                    if grad is not None:
                        title_grad_xml = etree.tostring(grad, encoding="unicode")

    return {
        "header_keep_n": keep_n,
        "title_shape_idx": title_idx,
        "title_box_in": title_box,
        "title_font": title_font,
        "title_font_pt": title_pt,
        "title_color_hex": title_color_hex,
        "title_grad_xml": title_grad_xml,
    }


def extract_theme_profile(
    pptx_path: str,
    benchmark_slide_1based: Optional[int] = None,
) -> Dict[str, Any]:
    """Inspect a reference `.pptx` and return a structured `theme_profile` dictionary."""
    prs = Presentation(pptx_path)
    w_in = round(prs.slide_width / EMU_PER_INCH, 3)
    h_in = round(prs.slide_height / EMU_PER_INCH, 3)
    total = len(prs.slides)

    font_counts: collections.Counter[str] = collections.Counter()
    accent_counts: collections.Counter[str] = collections.Counter()
    light_bg_counts: collections.Counter[str] = collections.Counter()
    oppressive_dark_detected: List[str] = []
    table_header_grad_xml: Optional[str] = None
    table_header_solid_hex: Optional[str] = None

    slide_catalog: List[Dict[str, Any]] = []
    content_candidates: List[Tuple[int, int]] = []  # (score, 1-based idx)

    for idx1, slide in enumerate(prs.slides, 1):
        texts = _extract_shape_texts(slide)
        role = _classify_slide(idx1, total, slide, texts)
        pics = sum(1 for sh in slide.shapes if sh.shape_type == 13)
        tbls = sum(1 for sh in slide.shapes if sh.has_table)
        lead_title = texts[0][2][:60] if texts else ""

        slide_catalog.append(
            {
                "slide": idx1,
                "role": role,
                "shapes": len(slide.shapes),
                "pictures": pics,
                "tables": tbls,
                "lead_text": lead_title,
            }
        )

        if role == "content":
            score = min(len(slide.shapes), 45) + (10 if tbls > 0 else 0) - (15 if pics > 4 else 0)
            content_candidates.append((score, idx1))

        # Slide background check
        if slide.background and slide.background.fill and slide.background.fill.type == 1:
            bg_hex = str(slide.background.fill.fore_color.rgb).upper()
            if relative_luminance(bg_hex) >= 0.85:
                light_bg_counts[bg_hex] += 1

        for sh in slide.shapes:
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text.strip() and r.font.name:
                            font_counts[r.font.name] += len(r.text.strip())
            if hasattr(sh, "fill") and sh.fill.type == 1:
                col_hex = str(sh.fill.fore_color.rgb).upper()
                lum = relative_luminance(col_hex)
                sat = color_saturation(col_hex)
                area_sq_in = (sh.width / EMU_PER_INCH) * (sh.height / EMU_PER_INCH)
                if lum < 0.16 and area_sq_in > 3.5:
                    if col_hex not in oppressive_dark_detected:
                        oppressive_dark_detected.append(col_hex)
                elif 0.14 <= lum <= 0.62 and sat >= 0.35:
                    weight = 3 if (sh.height / EMU_PER_INCH) < 0.55 else 1
                    accent_counts[col_hex] += weight
                elif lum >= 0.88 and col_hex != "FFFFFF":
                    light_bg_counts[col_hex] += 1

            if sh.has_table:
                c0 = sh.table.cell(0, 0)
                tcPr = c0._tc.find(qn("a:tcPr"))
                if tcPr is not None:
                    grad = tcPr.find(qn("a:gradFill"))
                    solid = tcPr.find(qn("a:solidFill"))
                    if grad is not None and table_header_grad_xml is None:
                        table_header_grad_xml = etree.tostring(grad, encoding="unicode")
                    elif solid is not None and table_header_solid_hex is None:
                        srgb = solid.find(qn("a:srgbClr"))
                        if srgb is not None and srgb.get("val"):
                            val = srgb.get("val").upper()
                            if relative_luminance(val) < 0.65:
                                table_header_solid_hex = val

    # Pick benchmark content slide
    if benchmark_slide_1based and 1 <= benchmark_slide_1based <= total:
        bench_idx1 = benchmark_slide_1based
    elif content_candidates:
        content_candidates.sort(reverse=True)
        bench_idx1 = content_candidates[0][1]
    else:
        bench_idx1 = min(1, total)

    chrome_info = _detect_header_chrome(prs.slides[bench_idx1 - 1]) if total > 0 else {}

    # Choose dominant CJK-capable font
    cjk_fonts = [f for f, _ in font_counts.most_common() if f not in ("Arial", "Calibri", "Times New Roman")]
    dominant_font = (
        chrome_info.get("title_font")
        or (cjk_fonts[0] if cjk_fonts else None)
        or (font_counts.most_common(1)[0][0] if font_counts else "微软雅黑")
    )
    if dominant_font in ("Arial", "Calibri"):
        dominant_font = "微软雅黑"

    primary_hex = accent_counts.most_common(1)[0][0] if accent_counts else "1F5FA8"
    secondary_candidates = [c for c, _ in accent_counts.most_common(5) if c != primary_hex]
    secondary_hex = secondary_candidates[0] if secondary_candidates else "2563EB"
    soft_panel_hex = light_bg_counts.most_common(1)[0][0] if light_bg_counts else "EDF4FC"

    role_first_slide: Dict[str, int] = {}
    for item in slide_catalog:
        role_first_slide.setdefault(item["role"], item["slide"])

    return {
        "source_pptx": os.path.basename(pptx_path),
        "slide_width_in": w_in,
        "slide_height_in": h_in,
        "aspect_ratio": round(w_in / h_in, 3) if h_in else 1.778,
        "total_slides": total,
        "font_family": dominant_font,
        "benchmark_content_slide": bench_idx1,
        "role_representatives": role_first_slide,
        "chrome": chrome_info,
        "palette": {
            "primary_hex": primary_hex,
            "secondary_hex": secondary_hex,
            "soft_panel_hex": soft_panel_hex,
            "card_fill_hex": "FFFFFF",
            "zebra_row_hex": "F8FAFC",
            "highlight_row_hex": "EDF4FC",
            "border_hex": "D6DEE8",
            "table_border_hex": "D8E2EE",
            "dark_ink_hex": "1E293B",
            "body_ink_hex": "334155",
            "muted_ink_hex": "64748B",
            "success_hex": "047857",
            "amber_accent_hex": "F59E0B",
            "amber_bg_hex": "FFFBEB",
        },
        "table_style": {
            "header_grad_xml": table_header_grad_xml or DEFAULT_HEADER_GRAD_XML,
            "header_solid_hex": table_header_solid_hex,
        },
        "visual_guardrail_notes": {
            "oppressive_dark_fills_flagged": oppressive_dark_detected,
            "policy": "Replace heavy dark block fills (<16% luminance) with white floating cards + primary_hex top accent bands.",
        },
        "slide_catalog": slide_catalog,
    }


def _remap_element_relationships(el, src_part, dst_part) -> None:
    """Remap all `r:embed`, `r:link`, and `r:id` attributes when deep-copying OOXML across slide parts."""
    rel_attrs = (f"{{{REL_NS}}}embed", f"{{{REL_NS}}}link", f"{{{REL_NS}}}id")
    for node in el.iter():
        for attr in rel_attrs:
            old_rid = node.get(attr)
            if old_rid and old_rid in src_part.rels:
                rel = src_part.rels[old_rid]
                if rel.is_external:
                    new_rid = dst_part.rels.get_or_add_ext_rel(rel.reltype, rel._target)
                else:
                    new_rid = dst_part.relate_to(rel.target_part, rel.reltype)
                node.set(attr, new_rid)


def _renumber_shape_ids(sp_tree) -> None:
    next_id = 2
    for cNvPr in sp_tree.iter(qn("p:cNvPr")):
        if cNvPr.getparent() is not None and cNvPr.getparent().tag == qn("p:nvGrpSpPr"):
            if cNvPr.getparent().getparent() is sp_tree:
                cNvPr.set("id", "1")
                continue
        cNvPr.set("id", str(next_id))
        next_id += 1


def clone_slides_from_template(
    template_pptx: str,
    slide_plan: Sequence[Tuple[int, bool]],
    out_pptx: str,
    header_keep_n: Optional[int] = None,
) -> str:
    """Build a new `.pptx` by cloning 1-based slides from `template_pptx`.

    Args:
        template_pptx: Path to the user's reference `.pptx` template.
        slide_plan: Sequence of `(src_slide_1based, keep_header_only)` pairs.
            When `keep_header_only` is True, only the top header chrome shapes are copied,
            yielding a clean corporate content canvas ready for native shapes.
        out_pptx: Destination `.pptx` path.
        header_keep_n: Optional override for number of leading header chrome shapes.
    """
    prs = Presentation(template_pptx)
    orig_count = len(prs.slides)
    if orig_count == 0:
        raise ValueError(f"Reference template has 0 slides: {template_pptx}")

    for src_idx1, header_only in slide_plan:
        if not (1 <= src_idx1 <= orig_count):
            raise IndexError(f"Slide index {src_idx1} out of range (1..{orig_count})")
        src_slide = prs.slides[src_idx1 - 1]
        dst_slide = prs.slides.add_slide(src_slide.slide_layout)

        # Clear default layout placeholder shapes on destination slide
        dst_tree = dst_slide.shapes._spTree
        for child in list(dst_tree)[2:]:
            dst_tree.remove(child)

        # Copy custom slide-level background if present
        src_cSld = src_slide._element.find(qn("p:cSld"))
        dst_cSld = dst_slide._element.find(qn("p:cSld"))
        if src_cSld is not None and dst_cSld is not None:
            src_bg = src_cSld.find(qn("p:bg"))
            if src_bg is not None:
                old_dst_bg = dst_cSld.find(qn("p:bg"))
                if old_dst_bg is not None:
                    dst_cSld.remove(old_dst_bg)
                bg_copy = copy.deepcopy(src_bg)
                _remap_element_relationships(bg_copy, src_slide.part, dst_slide.part)
                dst_cSld.insert(0, bg_copy)

        # Determine how many shapes to copy
        src_shape_els = list(src_slide.shapes._spTree)[2:]
        if header_only:
            keep = header_keep_n
            if keep is None:
                keep = _detect_header_chrome(src_slide)["header_keep_n"]
            src_shape_els = src_shape_els[:keep]

        for el in src_shape_els:
            el_copy = copy.deepcopy(el)
            _remap_element_relationships(el_copy, src_slide.part, dst_slide.part)
            dst_tree.append(el_copy)

        _renumber_shape_ids(dst_tree)

    # Remove original template slides from the front of _sldIdLst
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst)[:orig_count]:
        rId = sldId.rId
        sldIdLst.remove(sldId)
        prs.part.drop_rel(rId)

    os.makedirs(os.path.dirname(os.path.abspath(out_pptx)), exist_ok=True)
    prs.save(out_pptx)
    return out_pptx


def _parse_clone_spec(spec: str) -> List[Tuple[int, bool]]:
    """Parse comma-separated slide specs like `1,2,3,4:clean,4:clean,25`."""
    plan: List[Tuple[int, bool]] = []
    for raw in spec.split(","):
        token = raw.strip()
        if not token:
            continue
        if ":" in token:
            idx_s, mode = token.split(":", 1)
            plan.append((int(idx_s), mode.strip().lower() in ("clean", "header", "body_clear")))
        else:
            plan.append((int(token), False))
    return plan


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract theme_profile.json and clone clean slides from a reference PPTX.")
    parser.add_argument("--pptx", required=True, help="Path to user-supplied reference .pptx template.")
    parser.add_argument("--out-dir", default=".", help="Directory to write theme_profile.json.")
    parser.add_argument("--benchmark-slide", type=int, default=None, help="Optional 1-based benchmark content slide index.")
    parser.add_argument(
        "--clone-slides",
        default=None,
        help="Optional comma-separated 1-based slide indices to clone (use `N:clean` to keep header chrome only), e.g. `1,2,3,4:clean,4:clean,25`.",
    )
    parser.add_argument("--out-pptx", default=None, help="Destination path when --clone-slides is used.")
    args = parser.parse_args()

    profile = extract_theme_profile(args.pptx, benchmark_slide_1based=args.benchmark_slide)
    os.makedirs(args.out_dir, exist_ok=True)
    profile_path = os.path.join(args.out_dir, "theme_profile.json")
    with open(profile_path, "w", encoding="utf-8") as f:
        json.dump(profile, f, ensure_ascii=False, indent=2)

    print(f"[ok] Extracted theme profile -> {profile_path}")
    print(
        f"     Canvas: {profile['slide_width_in']}x{profile['slide_height_in']} in | "
        f"Font: {profile['font_family']} | Primary: #{profile['palette']['primary_hex']} | "
        f"Benchmark slide: S{profile['benchmark_content_slide']:02d} (header_keep_n={profile['chrome'].get('header_keep_n')})"
    )

    if args.clone_slides:
        out_pptx = args.out_pptx or os.path.join(args.out_dir, "skeleton.pptx")
        plan = _parse_clone_spec(args.clone_slides)
        clone_slides_from_template(
            args.pptx,
            plan,
            out_pptx,
            header_keep_n=profile["chrome"].get("header_keep_n"),
        )
        print(f"[ok] Cloned {len(plan)} slides -> {out_pptx}")


if __name__ == "__main__":
    main()
