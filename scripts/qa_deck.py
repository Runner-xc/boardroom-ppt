#!/usr/bin/env python3
"""Automated Boardroom PPTX Renderer, Native Editability & Red-Line Auditor.

1. Converts `.pptx` -> `.pdf` (LibreOffice `soffice --headless`) -> `.png` (`pdftoppm`)
   for full visual slide-by-slide inspection.
2. Audits OOXML structure and boardroom governance invariants:
   - Visible vs. hidden backup slide counts
   - Zero rasterized picture-tables (`100%` native table enforcement)
   - Single-line conclusion header title length & wrap risk
   - Anti-Word-wall paragraph/textbox character density limits
   - Airy-light visual guardrail (flags oppressive large dark fills)
   - Veto-trigger risk vocabulary scan (`合规硬伤 / 系统安全漏洞`)
   - Cross-slide financial/metric reconciliation against `02_data_ledger.json`
"""

from __future__ import annotations

import argparse
import glob
import json
import os
import shutil
import subprocess
import sys
from typing import Any, Dict, List, Optional

from pptx import Presentation

try:
    from .extract_template import EMU_PER_INCH, relative_luminance
    from .verify_policies import is_authoritative_url, normalize_doc_no
except ImportError:
    from extract_template import EMU_PER_INCH, relative_luminance  # type: ignore[no-redef]
    from verify_policies import is_authoritative_url, normalize_doc_no  # type: ignore[no-redef]

FORBIDDEN_RISK_PHRASES = (
    "合规硬伤",
    "违法违规风险",
    "违法违规隐患",
    "系统安全漏洞",
    "系统漏洞风险",
    "隐私泄露风险",
)

# Empirical zero-tolerance AI/fluff/buzzword blacklist (0–4 hits across 260 official gov.cn docs)
FORBIDDEN_FLUFF_PHRASES = (
    "毋庸置疑",
    "众所周知",
    "显而易见",
    "总而言之",
    "换句话说",
    "综上所述",
    "与此同时",
    "值得注意的是",
    "我们认为",
    "我觉得",
    "一般来说",
    "痛点",
    "引爆",
    "划时代",
    "里程碑式",
    "极其",
    "简直",
    "超级",
    "全面赋能",
    "彻底打通",
    "颠覆性",
    "革命性",
    "重塑生态",
    "万亿蓝海",
)

# Empty bureaucratic clichés that make briefing slides stiff and hollow
BUREAUCRATIC_CLICHE_PHRASES = (
    "深入贯彻落实",
    "强化顶层设计",
    "抓实抓细",
    "久久为功",
    "形成强大合力",
    "谱写新篇章",
    "高位推动",
    "凝心聚力",
    "狠抓落实",
    "多措并举",
    "蹄疾步稳",
    "走深走实",
    "建立健全长效机制",
)


def render_pptx_to_pngs(pptx_path: str, out_dir: str, dpi: int = 140) -> List[str]:
    """Render `.pptx` slides to PNG images via headless LibreOffice and `pdftoppm`."""
    os.makedirs(out_dir, exist_ok=True)
    soffice = shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    pdftoppm = shutil.which("pdftoppm")

    if not os.path.exists(soffice) and not shutil.which("soffice"):
        raise RuntimeError("LibreOffice (`soffice`) not found. Install via `brew install --cask libreoffice`.")
    if not pdftoppm:
        raise RuntimeError("Poppler (`pdftoppm`) not found. Install via `brew install poppler`.")

    subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir, pptx_path],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    base = os.path.splitext(os.path.basename(pptx_path))[0]
    pdf_path = os.path.join(out_dir, f"{base}.pdf")
    if not os.path.exists(pdf_path):
        raise RuntimeError(f"Expected PDF was not generated at {pdf_path}")

    for old_png in glob.glob(os.path.join(out_dir, "slide-*.png")):
        os.remove(old_png)

    prefix = os.path.join(out_dir, "slide")
    subprocess.run(
        [pdftoppm, "-png", "-r", str(dpi), pdf_path, prefix],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    return sorted(glob.glob(os.path.join(out_dir, "slide-*.png")))


def _collect_ledger_anchors(ledger: Dict[str, Any]) -> Dict[str, List[str]]:
    """Extract canonical numeric strings from `02_data_ledger.json` that must appear in the deck."""
    anchors: Dict[str, List[str]] = {}

    def add_num(label: str, val: Any) -> None:
        if isinstance(val, (int, float)):
            variants = {f"{val:.2f}", f"{val:,.2f}", f"{val:g}", f"{val:,.0f}"}
            anchors[label] = sorted(variants)

    capex = ledger.get("capex", {})
    add_num("capex.total_wan", capex.get("total_wan"))
    add_num("capex.software_wan", capex.get("software_wan"))

    totals = ledger.get("totals_4yr", {})
    add_num("totals_4yr.cum_net_profit_wan", totals.get("cum_net_profit_wan"))
    add_num("totals_4yr.static_payback_years", totals.get("static_payback_years"))
    return anchors


def audit_deck(
    pptx_path: str,
    ledger_path: Optional[str] = None,
    allow_sample: bool = False,
    min_visible: int = 8,
    max_visible: int = 35,
    expected_visible: Optional[int] = None,
) -> Dict[str, Any]:
    """Run structural, visual-guardrail, red-line, and ledger consistency checks on `.pptx`."""
    prs = Presentation(pptx_path)
    errors: List[str] = []
    warnings: List[str] = []
    slide_summaries: List[Dict[str, Any]] = []
    all_deck_text_chunks: List[str] = []

    visible_count = 0
    hidden_count = 0

    for idx1, slide in enumerate(prs.slides, 1):
        is_hidden = slide._element.get("show") == "0"
        if is_hidden:
            hidden_count += 1
        else:
            visible_count += 1

        pics = 0
        tbls = 0
        slide_texts: List[str] = []
        title_txt = ""

        for sh in slide.shapes:
            w_in = sh.width / EMU_PER_INCH
            h_in = sh.height / EMU_PER_INCH
            top_in = sh.top / EMU_PER_INCH
            area = w_in * h_in

            if sh.shape_type == 13:  # PICTURE
                pics += 1
                nm = (sh.name or "").lower()
                if "table" in nm or "表格" in nm:
                    errors.append(f"S{idx1:02d}: Rasterized picture-table detected (`{sh.name}`). Convert to native PPTX table.")

            if sh.has_table:
                tbls += 1
                for row in sh.table.rows:
                    for cell in row.cells:
                        ct = cell.text_frame.text.strip()
                        if ct:
                            slide_texts.append(ct)

            if hasattr(sh, "fill") and sh.fill.type == 1 and idx1 not in (1, len(prs.slides)):
                col_hex = str(sh.fill.fore_color.rgb).upper()
                if relative_luminance(col_hex) < 0.16 and area > 4.0:
                    warnings.append(
                        f"S{idx1:02d}: Large dark solid block #{col_hex} ({w_in:.1f}x{h_in:.1f} in) violates airy-light guardrail."
                    )

            if sh.has_text_frame:
                raw_tf = sh.text_frame.text.strip()
                if raw_tf:
                    slide_texts.append(raw_tf)
                    if not title_txt and top_in < 0.85 and w_in >= 3.0:
                        title_txt = raw_tf
                        if "\n" in title_txt:
                            warnings.append(f"S{idx1:02d}: Header title contains explicit newline (`{title_txt[:35]}...`).")
                        if len(title_txt) > 38:
                            warnings.append(f"S{idx1:02d}: Header title length ({len(title_txt)} chars) risks 2-line wrap.")

                    if len(raw_tf) > 280:
                        warnings.append(f"S{idx1:02d}: Textbox `{sh.name}` has {len(raw_tf)} chars (Word-wall risk; split into cards/bullets).")
                    for p in sh.text_frame.paragraphs:
                        ptxt = p.text.strip()
                        if len(ptxt) > 105:
                            warnings.append(f"S{idx1:02d}: Paragraph exceeds 105 chars (`{ptxt[:32]}...`). Apply 3-tier anchor compression.")

        joined_slide = "\n".join(slide_texts)
        all_deck_text_chunks.append(joined_slide)

        for bad_term in FORBIDDEN_RISK_PHRASES:
            if bad_term in joined_slide:
                errors.append(f"S{idx1:02d}: Veto-trigger risk phrase `{bad_term}` found. Reframe as controllable operational risk.")

        for fluff in FORBIDDEN_FLUFF_PHRASES:
            if fluff in joined_slide:
                warnings.append(f"S{idx1:02d}: AI/marketing fluff `{fluff}` detected. Rewrite with concise plain factual phrasing.")

        for cliche in BUREAUCRATIC_CLICHE_PHRASES:
            if cliche in joined_slide:
                warnings.append(f"S{idx1:02d}: Stiff bureaucratic cliché `{cliche}` detected. Replace with plain, concrete business phrasing.")

        slide_summaries.append(
            {
                "slide": idx1,
                "hidden": is_hidden,
                "shapes": len(slide.shapes),
                "tables": tbls,
                "pictures": pics,
                "title": title_txt[:60],
            }
        )

    ledger_data: Optional[Dict[str, Any]] = None
    if ledger_path and os.path.exists(ledger_path):
        with open(ledger_path, "r", encoding="utf-8") as f:
            ledger_data = json.load(f)
        if expected_visible is None and isinstance(ledger_data.get("target_visible_slides"), int):
            expected_visible = int(ledger_data["target_visible_slides"])

    if not allow_sample:
        if expected_visible is not None:
            if visible_count != expected_visible:
                warnings.append(f"Visible slide count is {visible_count} (Step 2 confirmed target: {expected_visible} slides).")
        elif not (min_visible <= visible_count <= max_visible):
            warnings.append(
                f"Visible slide count is {visible_count} (typical range: {min_visible}–{max_visible} slides)."
            )

    full_text = "\n".join(all_deck_text_chunks)
    norm_full_text = normalize_doc_no(full_text)
    ledger_check: Dict[str, Any] = {}
    policy_check: List[Dict[str, Any]] = []
    if ledger_data is not None:
        ledger = ledger_data
        anchors = _collect_ledger_anchors(ledger)
        for key, candidates in anchors.items():
            matched = any(c in full_text for c in candidates)
            ledger_check[key] = {"candidates": candidates, "matched_in_deck": matched}
            if not matched and not allow_sample:
                errors.append(f"Ledger anchor `{key}` ({candidates}) not found anywhere in deck text.")

        cites = ledger.get("policy_citations", [])
        has_national = False
        for idx_p, p_item in enumerate(cites, 1):
            p_title = str(p_item.get("title", "")).strip()
            p_level = str(p_item.get("level", "")).strip().lower()
            p_doc_no = (p_item.get("doc_no") or "").strip()
            p_url = str(p_item.get("official_url", "")).strip()
            p_rounds = int(p_item.get("verified_rounds", 0) or 0)
            if p_level in ("national", "国家级", "国家"):
                has_national = True

            url_ok = is_authoritative_url(p_url)
            if not url_ok:
                errors.append(f"Policy #{idx_p} (`{p_title[:20]}`) has non-official URL `{p_url}` (must be *.gov.cn).")
            if p_rounds < 2:
                warnings.append(f"Policy #{idx_p} (`{p_title[:20]}`) has verified_rounds={p_rounds} (<2 multi-round verification).")

            doc_no_in_deck = True
            if p_doc_no:
                doc_no_in_deck = normalize_doc_no(p_doc_no) in norm_full_text
                if not doc_no_in_deck and not allow_sample:
                    errors.append(f"Policy #{idx_p} verified document number `{p_doc_no}` is missing from PPT slides.")

            policy_check.append(
                {
                    "title": p_title,
                    "level": p_level,
                    "doc_no": p_doc_no or None,
                    "official_url_valid": url_ok,
                    "verified_rounds": p_rounds,
                    "doc_no_in_deck": doc_no_in_deck,
                }
            )

        if not allow_sample and cites and not has_national:
            warnings.append("`policy_citations` has no national-level policy (`level='national'`). Prioritize latest national policies first.")

    return {
        "pptx": os.path.abspath(pptx_path),
        "visible_slides": visible_count,
        "hidden_slides": hidden_count,
        "error_count": len(errors),
        "warning_count": len(warnings),
        "errors": errors,
        "warnings": warnings,
        "ledger_reconciliation": ledger_check,
        "policy_citation_audit": policy_check,
        "slides": slide_summaries,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Render PPTX to PNGs and run boardroom QA & red-line checks.")
    parser.add_argument("--pptx", required=True, help="Path to generated .pptx file.")
    parser.add_argument("--out-dir", required=True, help="Directory for rendered PNGs and qa_report.json.")
    parser.add_argument("--ledger", default=None, help="Optional path to 02_data_ledger.json.")
    parser.add_argument("--allow-sample", action="store_true", help="Skip slide-count check (for Step 7 1-slide sample proof).")
    parser.add_argument("--expected-slides", type=int, default=None, help="Exact visible slide count confirmed with the user in Step 2.")
    parser.add_argument("--skip-render", action="store_true", help="Run XML/red-line audit only without LibreOffice rendering.")
    parser.add_argument("--dpi", type=int, default=140, help="PNG render DPI (default 140).")
    args = parser.parse_args()

    os.makedirs(args.out_dir, exist_ok=True)
    rendered_pngs: List[str] = []
    if not args.skip_render:
        rendered_pngs = render_pptx_to_pngs(args.pptx, args.out_dir, dpi=args.dpi)

    report = audit_deck(
        args.pptx,
        ledger_path=args.ledger,
        allow_sample=args.allow_sample,
        expected_visible=args.expected_slides,
    )
    report["rendered_pngs"] = rendered_pngs

    json_path = os.path.join(args.out_dir, "qa_report.json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    print(
        f"[qa] Visible={report['visible_slides']} | Hidden={report['hidden_slides']} | "
        f"Rendered={len(rendered_pngs)} PNGs | Errors={report['error_count']} | Warnings={report['warning_count']}"
    )
    for err in report["errors"]:
        print(f"  [ERROR] {err}")
    for warn in report["warnings"]:
        print(f"  [WARN]  {warn}")

    if report["error_count"] > 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
