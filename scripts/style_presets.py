#!/usr/bin/env python3
"""Built-in and user-custom visual style library loader & saver for `boardroom-ppt`.

Scans two directories with clear precedence:
  1. User custom styles: `${BOARDROOM_PPT_HOME:-~/.boardroom-ppt}/styles/*.md` (highest priority)
  2. Built-in styles:    `<skill_dir>/references/styles/*.md`

Each style `.md` file contains human-readable guidance plus a fenced ```json block
defining the reusable native OOXML `BoardroomTheme` tokens.
"""

from __future__ import annotations

import argparse
import json
import os
import re
from pathlib import Path
from typing import Any, Dict, List, Optional

REPO_ROOT = Path(__file__).resolve().parent.parent
BUILTIN_STYLES_DIR = REPO_ROOT / "references" / "styles"


def get_user_styles_dir() -> Path:
    home_override = os.environ.get("BOARDROOM_PPT_HOME")
    base = Path(home_override).expanduser() if home_override else (Path.home() / ".boardroom-ppt")
    return base / "styles"


def parse_style_markdown(md_path: Path) -> Dict[str, Any]:
    """Extract the fenced JSON style spec from a style `.md` file."""
    text = md_path.read_text(encoding="utf-8")
    matches = re.findall(r"```json\s*(\{.*?\})\s*```", text, flags=re.DOTALL)
    if not matches:
        raise ValueError(f"No fenced ```json style spec found in {md_path}")
    spec = json.loads(matches[-1])
    spec.setdefault("name", md_path.stem)
    spec.setdefault("slug", md_path.stem)
    spec["_source_path"] = str(md_path)
    return spec


def list_styles(include_user: bool = True) -> List[Dict[str, Any]]:
    """Return merged style specs (user custom styles override built-in styles of the same name/slug)."""
    merged_by_key: Dict[str, Dict[str, Any]] = {}
    order: List[str] = []

    def _ingest(directory: Path, source_kind: str) -> None:
        if not directory.is_dir():
            return
        for md_file in sorted(directory.glob("*.md")):
            try:
                spec = parse_style_markdown(md_file)
            except Exception:
                continue
            spec["_source_kind"] = source_kind
            key = spec["name"].strip().lower()
            slug_key = str(spec.get("slug", "")).strip().lower()
            # Replace existing entry if same name or same slug
            existing_key = None
            for k, existing in merged_by_key.items():
                if k == key or (slug_key and str(existing.get("slug", "")).strip().lower() == slug_key):
                    existing_key = k
                    break
            if existing_key is not None:
                merged_by_key[existing_key] = spec
            else:
                merged_by_key[key] = spec
                order.append(key)

    _ingest(BUILTIN_STYLES_DIR, "built-in")
    if include_user:
        _ingest(get_user_styles_dir(), "custom")

    return [merged_by_key[k] for k in order]


def load_style_spec(style_ref: str) -> Dict[str, Any]:
    """Load a style spec by Chinese name, English slug, or direct `.md` / `.json` file path."""
    p = Path(style_ref).expanduser()
    if p.is_file():
        if p.suffix.lower() == ".json":
            spec = json.loads(p.read_text(encoding="utf-8"))
            spec["_source_path"] = str(p)
            spec["_source_kind"] = "file"
            return spec
        spec = parse_style_markdown(p)
        spec["_source_kind"] = "file"
        return spec

    needle = style_ref.strip().lower()
    for spec in list_styles(include_user=True):
        if (
            spec["name"].strip().lower() == needle
            or str(spec.get("slug", "")).strip().lower() == needle
            or Path(spec["_source_path"]).stem.lower() == needle
        ):
            return spec

    available = ", ".join(f"{s['name']} ({s['slug']})" for s in list_styles(include_user=True))
    raise KeyError(f"Unknown boardroom style '{style_ref}'. Available styles: {available}")


def _slugify(name: str) -> str:
    ascii_part = re.sub(r"[^a-zA-Z0-9]+", "-", name).strip("-").lower()
    return ascii_part or f"custom-{abs(hash(name)) % 100000}"


def save_custom_style(
    name: str,
    spec_or_profile: Dict[str, Any],
    best_for: str = "政企高层决策汇报、立项审议与专项方案汇报",
    tagline: Optional[str] = None,
    out_dir: Optional[Path] = None,
) -> Path:
    """Persist a reusable custom style `.md` to `${BOARDROOM_PPT_HOME:-~/.boardroom-ppt}/styles/`."""
    target_dir = out_dir or get_user_styles_dir()
    target_dir.mkdir(parents=True, exist_ok=True)

    # Normalize either a full style spec or an extract_template.py theme_profile.json
    pal = spec_or_profile.get("palette", {})
    tbl = spec_or_profile.get("table_style", {})
    primary = pal.get("primary_hex", "1F5FA8")
    secondary = pal.get("secondary_hex", "2563EB")
    soft_panel = pal.get("soft_panel_hex", "EDF4FC")

    normalized_spec: Dict[str, Any] = {
        "slug": spec_or_profile.get("slug") or _slugify(name),
        "name": name,
        "tagline": tagline or spec_or_profile.get("tagline") or f"自定义政企决策风格（主色 #{primary} / 辅色 #{secondary}）",
        "best_for": best_for,
        "chrome_variant": spec_or_profile.get("chrome_variant", "double_square_blue"),
        "card_rounded": bool(spec_or_profile.get("card_rounded", True)),
        "card_shadow": bool(spec_or_profile.get("card_shadow", True)),
        "font_family": spec_or_profile.get("font_family", "微软雅黑"),
        "canvas_bg_hex": spec_or_profile.get("canvas_bg_hex", "F2F6FC"),
        "cover_bg_hex": spec_or_profile.get("cover_bg_hex", primary),
        "cover_accent_hex": spec_or_profile.get("cover_accent_hex", secondary),
        "divider_bg_hex": spec_or_profile.get("divider_bg_hex", primary),
        "palette": {
            "primary_hex": primary,
            "secondary_hex": secondary,
            "soft_panel_hex": soft_panel,
            "card_fill_hex": pal.get("card_fill_hex", "FFFFFF"),
            "zebra_row_hex": pal.get("zebra_row_hex", "F8FAFC"),
            "highlight_row_hex": pal.get("highlight_row_hex", soft_panel),
            "border_hex": pal.get("border_hex", "D6DEE8"),
            "table_border_hex": pal.get("table_border_hex", "D8E2EE"),
            "dark_ink_hex": pal.get("dark_ink_hex", "1E293B"),
            "body_ink_hex": pal.get("body_ink_hex", "334155"),
            "muted_ink_hex": pal.get("muted_ink_hex", "64748B"),
            "success_hex": pal.get("success_hex", "047857"),
            "success_bg_hex": pal.get("success_bg_hex", "ECFDF5"),
            "success_bd_hex": pal.get("success_bd_hex", "A7F3D0"),
            "amber_accent_hex": pal.get("amber_accent_hex", "F59E0B"),
            "amber_txt_hex": pal.get("amber_txt_hex", "B45309"),
            "amber_bg_hex": pal.get("amber_bg_hex", "FFFBEB"),
            "amber_pill_hex": pal.get("amber_pill_hex", "FEF3C7"),
        },
        "chart_palette": spec_or_profile.get("chart_palette") or [f"#{primary}", f"#{secondary}", "#60A5FA", "#94A3B8", "#CBD5E1"],
        "table_style": {
            "header_grad_xml": tbl.get("header_grad_xml"),
            "header_solid_hex": tbl.get("header_solid_hex") or (None if tbl.get("header_grad_xml") else primary),
        },
    }

    safe_filename = re.sub(r'[\\/:*?"<>|]+', "_", name).strip() + ".md"
    out_path = target_dir / safe_filename
    md_content = (
        f"# {name}\n\n"
        f"**适用场景:**\n- {best_for}\n\n"
        f"**视觉定位:**\n{normalized_spec['tagline']}\n\n"
        f"**Boardroom Style Spec:**\n```json\n"
        f"{json.dumps(normalized_spec, ensure_ascii=False, indent=2)}\n"
        f"```\n"
    )
    out_path.write_text(md_content, encoding="utf-8")
    return out_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Inspect or save boardroom-ppt visual styles.")
    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("list", help="List all available built-in and custom styles.")

    p_show = sub.add_parser("show", help="Print resolved JSON spec for a named style.")
    p_show.add_argument("--style", required=True, help="Style name, slug, or file path.")

    p_save = sub.add_parser("save", help="Save a theme_profile.json as a reusable custom style.")
    p_save.add_argument("--from-profile", required=True, help="Path to theme_profile.json extracted by extract_template.py.")
    p_save.add_argument("--name", required=True, help="Short reusable style name (e.g. 集团党委会蓝).")
    p_save.add_argument("--best-for", default="政企高层决策汇报、立项审议与专项方案汇报", help="Suitable scenarios.")
    p_save.add_argument("--tagline", default=None, help="Optional one-line style description.")

    args = parser.parse_args()

    if args.command == "list":
        styles = list_styles(include_user=True)
        for s in styles:
            print(f"- [{s['_source_kind']}] {s['name']} ({s['slug']}): {s.get('tagline', '')}")
    elif args.command == "show":
        spec = load_style_spec(args.style)
        print(json.dumps(spec, ensure_ascii=False, indent=2))
    elif args.command == "save":
        profile = json.loads(Path(args.from_profile).read_text(encoding="utf-8"))
        saved = save_custom_style(args.name, profile, best_for=args.best_for, tagline=args.tagline)
        print(f"[ok] Saved custom style '{args.name}' -> {saved}")


if __name__ == "__main__":
    main()
