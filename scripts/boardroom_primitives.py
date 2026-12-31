#!/usr/bin/env python3
"""100% Native-Editable Boardroom PPTX Drawing Primitives & Archetype Builders.

Provides `BoardroomTheme` (hydrated dynamically from `theme_profile.json` or sensible
light-mode executive defaults) and composable native OOXML shape, card, gradient-header
table, actor-pipeline, timeline, and board-resolution builders.
"""

from __future__ import annotations

import copy
import json
import os
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

try:
    from .extract_template import DEFAULT_HEADER_GRAD_XML
    from .style_presets import load_style_spec
except ImportError:
    from extract_template import DEFAULT_HEADER_GRAD_XML  # type: ignore[no-redef]
    from style_presets import load_style_spec  # type: ignore[no-redef]

from pptx import Presentation

EMU_PER_INCH = 914400.0
RichRun = Tuple[str, bool, RGBColor]  # (text, is_bold, rgb_color)


def rgb_from_hex(hex_str: str) -> RGBColor:
    h = hex_str.strip().lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


@dataclass
class BoardroomTheme:
    font_family: str = "微软雅黑"
    slide_width_in: float = 13.333
    slide_height_in: float = 7.500
    header_keep_n: int = 5
    title_shape_idx: Optional[int] = 3
    title_box_in: Tuple[float, float, float, float] = (1.00, 0.25, 10.50, 0.44)
    title_grad_xml: Optional[str] = None
    table_header_grad_xml: Optional[str] = DEFAULT_HEADER_GRAD_XML
    table_header_solid_hex: Optional[str] = None

    style_name: str = "国企科技蓝"
    style_slug: str = "soe-tech-blue"
    chrome_variant: str = "double_square_blue"
    card_rounded: bool = True
    card_shadow: bool = True
    canvas_bg_hex: str = "F2F6FC"
    cover_bg_hex: str = "143866"
    cover_accent_hex: str = "38BDF8"
    divider_bg_hex: str = "1B4982"
    chart_palette: Tuple[str, ...] = ("#1F5FA8", "#0891B2", "#60A5FA", "#93C5FD", "#CBD5E1")

    primary_hex: str = "1F5FA8"
    secondary_hex: str = "2563EB"
    soft_panel_hex: str = "EDF4FC"
    card_fill_hex: str = "FFFFFF"
    zebra_row_hex: str = "F8FAFC"
    highlight_row_hex: str = "EDF4FC"
    border_hex: str = "D6DEE8"
    table_border_hex: str = "D8E2EE"
    dark_ink_hex: str = "1E293B"
    body_ink_hex: str = "334155"
    muted_ink_hex: str = "64748B"
    success_hex: str = "047857"
    success_bg_hex: str = "ECFDF5"
    success_bd_hex: str = "A7F3D0"
    amber_accent_hex: str = "F59E0B"
    amber_txt_hex: str = "B45309"
    amber_bg_hex: str = "FFFBEB"
    amber_pill_hex: str = "FEF3C7"

    @classmethod
    def from_style(cls, style_ref: str = "国企科技蓝") -> "BoardroomTheme":
        """Hydrate a `BoardroomTheme` from a built-in or user-custom style name, slug, or file path."""
        spec = load_style_spec(style_ref)
        pal = spec.get("palette", {})
        tbl = spec.get("table_style", {})
        grad_xml = tbl.get("header_grad_xml")
        solid_hex = tbl.get("header_solid_hex")
        if not grad_xml and not solid_hex:
            solid_hex = pal.get("primary_hex", "1F5FA8")
        return cls(
            font_family=spec.get("font_family", "微软雅黑"),
            header_keep_n=4,
            title_shape_idx=None,
            title_box_in=(0.95, 0.22, 11.40, 0.48),
            title_grad_xml=None,
            table_header_grad_xml=grad_xml,
            table_header_solid_hex=solid_hex,
            style_name=spec.get("name", style_ref),
            style_slug=spec.get("slug", style_ref),
            chrome_variant=spec.get("chrome_variant", "double_square_blue"),
            card_rounded=bool(spec.get("card_rounded", True)),
            card_shadow=bool(spec.get("card_shadow", True)),
            canvas_bg_hex=spec.get("canvas_bg_hex", "F2F6FC"),
            cover_bg_hex=spec.get("cover_bg_hex", pal.get("primary_hex", "143866")),
            cover_accent_hex=spec.get("cover_accent_hex", pal.get("secondary_hex", "38BDF8")),
            divider_bg_hex=spec.get("divider_bg_hex", pal.get("primary_hex", "1B4982")),
            chart_palette=tuple(spec.get("chart_palette") or (f"#{pal.get('primary_hex', '1F5FA8')}", f"#{pal.get('secondary_hex', '2563EB')}", "#60A5FA", "#94A3B8", "#CBD5E1")),
            primary_hex=pal.get("primary_hex", "1F5FA8"),
            secondary_hex=pal.get("secondary_hex", "2563EB"),
            soft_panel_hex=pal.get("soft_panel_hex", "EDF4FC"),
            card_fill_hex=pal.get("card_fill_hex", "FFFFFF"),
            zebra_row_hex=pal.get("zebra_row_hex", "F8FAFC"),
            highlight_row_hex=pal.get("highlight_row_hex", "EDF4FC"),
            border_hex=pal.get("border_hex", "D6DEE8"),
            table_border_hex=pal.get("table_border_hex", "D8E2EE"),
            dark_ink_hex=pal.get("dark_ink_hex", "1E293B"),
            body_ink_hex=pal.get("body_ink_hex", "334155"),
            muted_ink_hex=pal.get("muted_ink_hex", "64748B"),
            success_hex=pal.get("success_hex", "047857"),
            success_bg_hex=pal.get("success_bg_hex", "ECFDF5"),
            success_bd_hex=pal.get("success_bd_hex", "A7F3D0"),
            amber_accent_hex=pal.get("amber_accent_hex", "F59E0B"),
            amber_txt_hex=pal.get("amber_txt_hex", "B45309"),
            amber_bg_hex=pal.get("amber_bg_hex", "FFFBEB"),
            amber_pill_hex=pal.get("amber_pill_hex", "FEF3C7"),
        )

    @classmethod
    def from_profile(cls, profile_or_path: Any) -> "BoardroomTheme":
        if isinstance(profile_or_path, str):
            with open(profile_or_path, "r", encoding="utf-8") as f:
                prof = json.load(f)
        else:
            prof = profile_or_path
        pal = prof.get("palette", {})
        chr_info = prof.get("chrome", {})
        tbl_info = prof.get("table_style", {})
        tbox = tuple(chr_info.get("title_box_in", [1.00, 0.25, 10.50, 0.44]))
        return cls(
            font_family=prof.get("font_family", "微软雅黑"),
            slide_width_in=float(prof.get("slide_width_in", 13.333)),
            slide_height_in=float(prof.get("slide_height_in", 7.500)),
            header_keep_n=int(chr_info.get("header_keep_n", 5)),
            title_shape_idx=chr_info.get("title_shape_idx"),
            title_box_in=tbox,  # type: ignore[arg-type]
            title_grad_xml=chr_info.get("title_grad_xml"),
            table_header_grad_xml=tbl_info.get("header_grad_xml") or DEFAULT_HEADER_GRAD_XML,
            table_header_solid_hex=tbl_info.get("header_solid_hex"),
            primary_hex=pal.get("primary_hex", "1F5FA8"),
            secondary_hex=pal.get("secondary_hex", "2563EB"),
            soft_panel_hex=pal.get("soft_panel_hex", "EDF4FC"),
            card_fill_hex=pal.get("card_fill_hex", "FFFFFF"),
            zebra_row_hex=pal.get("zebra_row_hex", "F8FAFC"),
            highlight_row_hex=pal.get("highlight_row_hex", "EDF4FC"),
            border_hex=pal.get("border_hex", "D6DEE8"),
            table_border_hex=pal.get("table_border_hex", "D8E2EE"),
            dark_ink_hex=pal.get("dark_ink_hex", "1E293B"),
            body_ink_hex=pal.get("body_ink_hex", "334155"),
            muted_ink_hex=pal.get("muted_ink_hex", "64748B"),
            success_hex=pal.get("success_hex", "047857"),
            amber_accent_hex=pal.get("amber_accent_hex", "F59E0B"),
            amber_bg_hex=pal.get("amber_bg_hex", "FFFBEB"),
        )

    @property
    def scale_x(self) -> float:
        return self.slide_width_in / 13.333

    def sx(self, val_in: float) -> float:
        return val_in * self.scale_x

    @property
    def primary(self) -> RGBColor:
        return rgb_from_hex(self.primary_hex)

    @property
    def secondary(self) -> RGBColor:
        return rgb_from_hex(self.secondary_hex)

    @property
    def soft_panel(self) -> RGBColor:
        return rgb_from_hex(self.soft_panel_hex)

    @property
    def white(self) -> RGBColor:
        return rgb_from_hex(self.card_fill_hex)

    @property
    def zebra(self) -> RGBColor:
        return rgb_from_hex(self.zebra_row_hex)

    @property
    def border(self) -> RGBColor:
        return rgb_from_hex(self.border_hex)

    @property
    def dark(self) -> RGBColor:
        return rgb_from_hex(self.dark_ink_hex)

    @property
    def body(self) -> RGBColor:
        return rgb_from_hex(self.body_ink_hex)

    @property
    def muted(self) -> RGBColor:
        return rgb_from_hex(self.muted_ink_hex)

    @property
    def success(self) -> RGBColor:
        return rgb_from_hex(self.success_hex)

    @property
    def amber_accent(self) -> RGBColor:
        return rgb_from_hex(self.amber_accent_hex)

    @property
    def amber_txt(self) -> RGBColor:
        return rgb_from_hex(self.amber_txt_hex)

    @property
    def amber_bg(self) -> RGBColor:
        return rgb_from_hex(self.amber_bg_hex)


# =============================================================================
# LOW-LEVEL OOXML EFFECTS & SLIDE CHROME CONTROLS
# =============================================================================

def clear_shadow(shape) -> None:
    sp = shape._element
    spPr = sp.find(qn("p:spPr"))
    if spPr is not None:
        for eff in list(spPr.findall(qn("a:effectLst"))):
            spPr.remove(eff)
        spPr.append(parse_xml('<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'))
    style = sp.find(qn("p:style"))
    if style is not None:
        effRef = style.find(qn("a:effectRef"))
        if effRef is not None:
            effRef.set("idx", "0")


def add_soft_shadow(shape, alpha: int = 10500) -> None:
    sp = shape._element
    spPr = sp.find(qn("p:spPr"))
    if spPr is not None:
        for eff in list(spPr.findall(qn("a:effectLst"))):
            spPr.remove(eff)
        spPr.append(
            parse_xml(
                '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                '<a:outerShdw blurRad="76200" dist="22225" dir="5400000" algn="ctr" rotWithShape="0">'
                f'<a:srgbClr val="0F172A"><a:alpha val="{alpha}"/></a:srgbClr>'
                "</a:outerShdw></a:effectLst>"
            )
        )
    style = sp.find(qn("p:style"))
    if style is not None:
        effRef = style.find(qn("a:effectRef"))
        if effRef is not None:
            effRef.set("idx", "0")


def apply_gradient_fill(shape, grad_xml: str = DEFAULT_HEADER_GRAD_XML) -> None:
    spPr = shape._element.spPr
    for tag in ("a:solidFill", "a:gradFill", "a:noFill", "a:pattFill"):
        for old in list(spPr.findall(qn(tag))):
            spPr.remove(old)
    spPr.append(parse_xml(grad_xml))


def set_slide_hidden(slide, hidden: bool = True) -> None:
    """Mark a backup Q&A slide hidden (`show="0"`) or visible."""
    if hidden:
        slide._element.set("show", "0")
    elif "show" in slide._element.attrib:
        del slide._element.attrib["show"]


def set_speaker_notes(slide, notes_text: str) -> None:
    """Write verbatim executive speaking script into the native PPTX speaker notes pane."""
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = notes_text.strip()


def clear_slide_body(slide, keep_n: Optional[int] = None, max_header_y_in: float = 0.92) -> None:
    """Remove body shapes while preserving top corporate header chrome."""
    if keep_n is not None:
        to_remove = [slide.shapes[i]._element for i in range(min(keep_n, len(slide.shapes)), len(slide.shapes))]
    else:
        to_remove = [
            sh._element
            for sh in slide.shapes
            if (sh.top / EMU_PER_INCH) >= max_header_y_in or (sh.height / EMU_PER_INCH) >= 0.90
        ]
    for el in to_remove:
        el.getparent().remove(el)


def set_slide_title(
    slide,
    text: str,
    theme: Optional[BoardroomTheme] = None,
    max_pt: float = 20.0,
) -> Any:
    """Set single-line conclusion header title with automatic character-length font scaling."""
    th = theme or BoardroomTheme()
    clean_text = text.replace("\n", " ").strip()
    n_chars = len(clean_text)
    if n_chars <= 27:
        target_pt = min(max_pt, 20.0)
    elif n_chars <= 32:
        target_pt = min(max_pt, 19.0)
    elif n_chars <= 36:
        target_pt = min(max_pt, 18.2)
    else:
        target_pt = min(max_pt, 17.2)

    target_sh = None
    for sh in slide.shapes:
        if sh.name == "boardroom_slide_title" and sh.has_text_frame:
            target_sh = sh
            break

    if target_sh is None and th.title_shape_idx is not None and th.title_shape_idx < len(slide.shapes):
        cand = slide.shapes[th.title_shape_idx]
        if cand.has_text_frame and (cand.top / EMU_PER_INCH) < 0.90 and (cand.height / EMU_PER_INCH) >= 0.22:
            target_sh = cand

    if target_sh is None:
        for sh in slide.shapes:
            if (
                sh.has_text_frame
                and (sh.top / EMU_PER_INCH) < 0.85
                and (sh.width / EMU_PER_INCH) >= 3.0
                and (sh.height / EMU_PER_INCH) >= 0.22
                and (sh.shape_type == MSO_SHAPE_TYPE.TEXT_BOX or sh.text_frame.text.strip())
            ):
                target_sh = sh
                break

    if target_sh is None:
        tx, ty, tw, th_h = th.title_box_in
        target_sh = add_textbox(
            slide,
            th.sx(tx),
            ty,
            th.sx(tw),
            th_h,
            clean_text,
            font_pt=target_pt,
            color=th.primary,
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
            theme=th,
        )

    tf = target_sh.text_frame
    p = tf.paragraphs[0]
    runs = list(p.runs)
    if runs:
        runs[0].text = clean_text
        runs[0].font.name = th.font_family
        runs[0].font.size = Pt(target_pt)
        runs[0].font.bold = True
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        r = p.add_run()
        r.text = clean_text
        r.font.name = th.font_family
        r.font.size = Pt(target_pt)
        r.font.bold = True
        r.font.color.rgb = th.primary

    for extra_p in list(tf.paragraphs)[1:]:
        extra_p._p.getparent().remove(extra_p._p)

    if th.title_grad_xml:
        r0 = tf.paragraphs[0].runs[0]
        rPr = r0._r.get_or_add_rPr()
        for tag in ("a:solidFill", "a:gradFill"):
            for old in list(rPr.findall(qn(tag))):
                rPr.remove(old)
        rPr.insert(0, copy.deepcopy(parse_xml(th.title_grad_xml)))

    return target_sh


# =============================================================================
# ATOMIC NATIVE VECTOR PRIMITIVES
# =============================================================================

def add_rect(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_rgb: RGBColor,
    border_rgb: Optional[RGBColor] = None,
    border_pt: float = 0.75,
    rounded: bool = False,
    radius: float = 0.05,
    dashed: bool = False,
    shadow: bool = False,
):
    st = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(st, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded and len(sh.adjustments) > 0:
        sh.adjustments[0] = radius
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_rgb
    if border_rgb is not None:
        sh.line.color.rgb = border_rgb
        sh.line.width = Pt(border_pt)
        if dashed:
            ln = sh._element.find(qn("p:spPr")).find(qn("a:ln"))
            if ln is not None:
                for d in list(ln.findall(qn("a:prstDash"))):
                    ln.remove(d)
                ln.append(parse_xml('<a:prstDash xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="dash"/>'))
    else:
        sh.line.fill.background()
    if shadow:
        add_soft_shadow(sh)
    else:
        clear_shadow(sh)
    return sh


def add_textbox(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    font_pt: float = 10.2,
    color: Optional[RGBColor] = None,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    line_spacing: float = 1.25,
    theme: Optional[BoardroomTheme] = None,
):
    th = theme or BoardroomTheme()
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.01)
    tf.clear()
    ink = color or th.dark
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = line
        r.font.name = th.font_family
        r.font.size = Pt(font_pt)
        r.font.bold = bold
        r.font.color.rgb = ink
    clear_shadow(tb)
    return tb


def add_rich_bullets(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    bullets: Sequence[Sequence[RichRun]],
    font_pt: float = 9.8,
    line_spacing: float = 1.26,
    space_after: float = 5.0,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    theme: Optional[BoardroomTheme] = None,
):
    """Render structured bullets where each bullet is `[(bold_anchor, True, dark), (plain_clause, False, body)]`."""
    th = theme or BoardroomTheme()
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.01)
    tf.clear()
    for idx, segs in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = line_spacing
        if idx < len(bullets) - 1:
            p.space_after = Pt(space_after)
        for txt, is_bold, col in segs:
            r = p.add_run()
            r.text = txt
            r.font.name = th.font_family
            r.font.size = Pt(font_pt)
            r.font.bold = is_bold
            r.font.color.rgb = col
    clear_shadow(tb)
    return tb


def add_pill(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    fill_rgb: RGBColor,
    text_rgb: RGBColor,
    font_pt: float = 9.2,
    bold: bool = True,
    border_rgb: Optional[RGBColor] = None,
    border_pt: float = 0.75,
    theme: Optional[BoardroomTheme] = None,
):
    th = theme or BoardroomTheme()
    sh = add_rect(slide, x, y, w, h, fill_rgb, border_rgb=border_rgb, border_pt=border_pt, rounded=True, radius=0.45)
    tf = sh.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = Inches(0.01)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = th.font_family
    r.font.size = Pt(font_pt)
    r.font.bold = bold
    r.font.color.rgb = text_rgb
    return sh


def add_badge(
    slide,
    x: float,
    y: float,
    text: str,
    w: float = 0.40,
    h: float = 0.30,
    fill_rgb: Optional[RGBColor] = None,
    text_rgb: Optional[RGBColor] = None,
    font_pt: float = 10.5,
    theme: Optional[BoardroomTheme] = None,
):
    th = theme or BoardroomTheme()
    sh = add_rect(slide, x, y, w, h, fill_rgb or th.primary, rounded=False)
    tf = sh.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.01)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = th.font_family
    r.font.size = Pt(font_pt)
    r.font.bold = True
    r.font.color.rgb = text_rgb or th.white
    return sh


def add_floating_card(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    theme: Optional[BoardroomTheme] = None,
    fill_rgb: Optional[RGBColor] = None,
    border_rgb: Optional[RGBColor] = None,
    top_accent_rgb: Optional[RGBColor] = None,
    header_band_title: Optional[str] = None,
    header_band_num: Optional[str] = None,
    header_band_right: Optional[str] = None,
    rounded: Optional[bool] = None,
    radius: float = 0.04,
    shadow: Optional[bool] = None,
):
    """Add an airy light executive white card with style-aware corners and soft shadow."""
    th = theme or BoardroomTheme()
    use_rounded = th.card_rounded if rounded is None else rounded
    use_shadow = th.card_shadow if shadow is None else shadow
    card = add_rect(
        slide,
        x,
        y,
        w,
        h,
        fill_rgb or th.white,
        border_rgb=border_rgb or th.border,
        border_pt=0.75,
        rounded=use_rounded,
        radius=radius,
        shadow=use_shadow,
    )
    if header_band_title is not None:
        bh = 0.34
        add_rect(slide, x, y, w, bh, top_accent_rgb or th.primary, rounded=False)
        tx = x + 0.14
        if header_band_num:
            add_textbox(slide, tx, y + 0.04, 0.42, bh - 0.08, header_band_num, font_pt=10.8, color=th.white, bold=True, valign=MSO_ANCHOR.MIDDLE, theme=th)
            tx += 0.42
        right_reserve = 1.45 if header_band_right else 0.14
        add_textbox(slide, tx, y + 0.04, w - (tx - x) - right_reserve, bh - 0.08, header_band_title, font_pt=11.4, color=th.white, bold=True, valign=MSO_ANCHOR.MIDDLE, theme=th)
        if header_band_right:
            add_textbox(slide, x + w - 1.42, y + 0.04, 1.28, bh - 0.08, header_band_right, font_pt=8.8, color=th.white, bold=False, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, theme=th)
    elif top_accent_rgb is not None:
        inset = 0.04 if use_rounded else 0.0
        add_rect(slide, x + inset, y, w - 2 * inset, 0.055, top_accent_rgb, rounded=use_rounded, radius=0.4)
    return card


def add_zone_box(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    label: str,
    theme: Optional[BoardroomTheme] = None,
    dashed: bool = True,
    pill_w: float = 3.40,
):
    th = theme or BoardroomTheme()
    box = add_rect(slide, x, y, w, h, th.soft_panel, border_rgb=th.secondary, border_pt=0.9, rounded=True, radius=0.035, dashed=dashed)
    px = x + (w - pill_w) / 2.0
    add_pill(slide, px, y - 0.15, pill_w, 0.30, label, th.soft_panel, th.primary, font_pt=9.6, bold=True, border_rgb=th.secondary, theme=th)
    return box


def add_thin_arrow(
    slide,
    x: float,
    y: float,
    w: float = 0.24,
    h: float = 0.15,
    fill_rgb: Optional[RGBColor] = None,
    theme: Optional[BoardroomTheme] = None,
):
    th = theme or BoardroomTheme()
    sh = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    if len(sh.adjustments) >= 2:
        sh.adjustments[0] = 0.30
        sh.adjustments[1] = 0.44
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_rgb or th.secondary
    sh.line.fill.background()
    clear_shadow(sh)
    return sh


# =============================================================================
# 100% NATIVE BENCHMARK TABLE ENGINE
# =============================================================================

def _set_cell_borders(cell, color_hex: str = "D8E2EE", width: str = "6350", top_hex: Optional[str] = None, bottom_hex: Optional[str] = None) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for old in list(tcPr.findall(qn(tag))):
            tcPr.remove(old)
        c = top_hex if (tag == "a:lnT" and top_hex) else (bottom_hex if (tag == "a:lnB" and bottom_hex) else color_hex)
        tcPr.append(
            parse_xml(
                f'<{tag} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="{width}" cap="flat" cmpd="sng" algn="ctr">'
                f'<a:solidFill><a:srgbClr val="{c}"/></a:solidFill></{tag}>'
            )
        )


def _set_cell_fill(cell, solid_hex: Optional[str] = None, grad_xml: Optional[str] = None) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:solidFill", "a:gradFill", "a:noFill"):
        for old in list(tcPr.findall(qn(tag))):
            tcPr.remove(old)
    if grad_xml:
        tcPr.append(parse_xml(grad_xml))
    elif solid_hex:
        tcPr.append(
            parse_xml(
                f'<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                f'<a:srgbClr val="{solid_hex}"/></a:solidFill>'
            )
        )


def add_native_table(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    col_widths: Optional[Sequence[float]] = None,
    col_aligns: Optional[Sequence[PP_ALIGN]] = None,
    highlight_rows: Sequence[int] = (),
    bold_cols: Sequence[int] = (0,),
    header_pt: float = 10.2,
    body_pt: float = 9.6,
    header_h: float = 0.42,
    theme: Optional[BoardroomTheme] = None,
):
    """Create a 100% native editable table styled with gradient header and zebra rows.

    `highlight_rows` uses 1-based body row indices (`1..len(rows)`).
    """
    th = theme or BoardroomTheme()
    n_rows = 1 + len(rows)
    n_cols = len(headers)
    tsh = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = tsh.table

    if col_widths and len(col_widths) == n_cols:
        for ci, cw in enumerate(col_widths):
            tbl.columns[ci].width = Inches(cw)
    else:
        even_w = w / max(n_cols, 1)
        for ci in range(n_cols):
            tbl.columns[ci].width = Inches(even_w)

    tbl.rows[0].height = Inches(header_h)
    if len(rows) > 0:
        body_row_h = max((h - header_h) / len(rows), 0.30)
        for ri in range(1, n_rows):
            tbl.rows[ri].height = Inches(body_row_h)

    # Header row
    for ci, h_text in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = cell.margin_right = Inches(0.06)
        cell.margin_top = cell.margin_bottom = Inches(0.04)
        if th.table_header_solid_hex and not th.table_header_grad_xml:
            _set_cell_fill(cell, solid_hex=th.table_header_solid_hex)
        else:
            _set_cell_fill(cell, grad_xml=th.table_header_grad_xml)
        _set_cell_borders(cell, color_hex=th.primary_hex)

        tf = cell.text_frame
        tf.word_wrap = True
        tf.clear()
        for li, ln in enumerate(str(h_text).split("\n")):
            p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
            p.line_spacing = 1.15
            r = p.add_run()
            r.text = ln
            r.font.name = th.font_family
            r.font.size = Pt(header_pt)
            r.font.bold = True
            r.font.color.rgb = th.white

    # Body rows
    for ri_body, row_vals in enumerate(rows, 1):
        is_hi = ri_body in highlight_rows
        bg_hex = th.highlight_row_hex if is_hi else (th.card_fill_hex if ri_body % 2 == 1 else th.zebra_row_hex)
        for ci, val in enumerate(row_vals):
            cell = tbl.cell(ri_body, ci)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.07)
            cell.margin_top = cell.margin_bottom = Inches(0.04)
            _set_cell_fill(cell, solid_hex=bg_hex)
            _set_cell_borders(
                cell,
                color_hex=th.table_border_hex,
                top_hex=th.primary_hex if ri_body == 1 else None,
            )
            align = col_aligns[ci] if (col_aligns and ci < len(col_aligns)) else PP_ALIGN.CENTER
            is_b = is_hi or (ci in bold_cols)
            txt_col = th.primary if (is_hi and ci <= 1) else (th.dark if is_b else th.body)

            tf = cell.text_frame
            tf.word_wrap = True
            tf.clear()
            for li, ln in enumerate(str(val).split("\n")):
                p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
                p.alignment = align
                p.line_spacing = 1.18
                r = p.add_run()
                r.text = ln
                r.font.name = th.font_family
                r.font.size = Pt(body_pt)
                r.font.bold = is_b
                r.font.color.rgb = txt_col

    return tbl


def restyle_table(tbl, theme: Optional[BoardroomTheme] = None, header_pt: float = 10.0, highlight_rows: Sequence[int] = ()) -> None:
    """Restyle an existing native PPTX table in-place without modifying text content."""
    th = theme or BoardroomTheme()
    for ri, row in enumerate(tbl.rows):
        for cell in row.cells:
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if ri == 0:
                if th.table_header_solid_hex and not th.table_header_grad_xml:
                    _set_cell_fill(cell, solid_hex=th.table_header_solid_hex)
                else:
                    _set_cell_fill(cell, grad_xml=th.table_header_grad_xml)
                _set_cell_borders(cell, color_hex=th.primary_hex)
                for p in cell.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.name = th.font_family
                        r.font.bold = True
                        r.font.color.rgb = th.white
                        if header_pt:
                            r.font.size = Pt(header_pt)
            else:
                bg = th.highlight_row_hex if ri in highlight_rows else (th.card_fill_hex if ri % 2 == 1 else th.zebra_row_hex)
                _set_cell_fill(cell, solid_hex=bg)
                _set_cell_borders(cell, color_hex=th.table_border_hex, top_hex=th.primary_hex if ri == 1 else None)
                for p in cell.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.name = th.font_family


# =============================================================================
# HIGH-LEVERAGE BOARDROOM ARCHETYPE BUILDERS
# =============================================================================

def build_lead_strip(
    slide,
    text: str,
    theme: Optional[BoardroomTheme] = None,
    y: float = 1.06,
    h: float = 0.56,
):
    """Tier-2 lead framing strip across the top of the safe content canvas."""
    th = theme or BoardroomTheme()
    x, w = th.sx(0.58), th.sx(12.17)
    add_rect(slide, x, y, w, h, th.soft_panel, border_rgb=th.border, border_pt=0.75, rounded=th.card_rounded, radius=0.06)
    add_rect(slide, x, y, 0.08, h, th.primary)
    return add_textbox(slide, x + 0.22, y + 0.06, w - 0.36, h - 0.12, text, font_pt=11.0, color=th.dark, valign=MSO_ANCHOR.MIDDLE, theme=th)


def build_three_column_cards(
    slide,
    cards: Sequence[Dict[str, Any]],
    theme: Optional[BoardroomTheme] = None,
    lead_text: Optional[str] = None,
    bottom_conclusion: Optional[str] = None,
) -> None:
    """Archetype 1: 3-column executive cards (`num`, `title`, `right_tag`, `subtitle`, `bullets`)."""
    th = theme or BoardroomTheme()
    cy = 1.15
    if lead_text:
        build_lead_strip(slide, lead_text, theme=th, y=1.06, h=0.56)
        cy = 1.82
    ch = 3.85 if bottom_conclusion else (6.95 - cy)

    total_w = th.sx(12.17)
    gap = th.sx(0.22)
    cw = (total_w - 2 * gap) / 3.0
    x0 = th.sx(0.58)

    for i, c in enumerate(cards[:3]):
        cx = x0 + i * (cw + gap)
        add_floating_card(
            slide,
            cx,
            cy,
            cw,
            ch,
            theme=th,
            header_band_num=c.get("num", f"0{i+1}"),
            header_band_title=c["title"],
            header_band_right=c.get("right_tag"),
        )
        by = cy + 0.48
        if c.get("subtitle"):
            add_textbox(slide, cx + 0.16, by, cw - 0.32, 0.46, c["subtitle"], font_pt=11.0, color=th.dark, bold=True, theme=th)
            add_rect(slide, cx + 0.16, by + 0.50, cw - 0.32, 0.014, th.border)
            by += 0.62
        bullets = c.get("bullets", [])
        if bullets and isinstance(bullets[0], str):
            rich = [[(f"• {b}", False, th.body)] for b in bullets]
        else:
            rich = bullets
        add_rich_bullets(slide, cx + 0.16, by, cw - 0.32, ch - (by - cy) - 0.16, rich, font_pt=10.0, space_after=6.0, theme=th)

    if bottom_conclusion:
        by_bot = cy + ch + 0.22
        add_rect(slide, x0, by_bot, total_w, 0.68, th.white, border_rgb=th.primary, border_pt=1.0, rounded=th.card_rounded, radius=0.08, shadow=th.card_shadow)
        add_textbox(slide, x0 + 0.24, by_bot + 0.06, total_w - 0.48, 0.56, bottom_conclusion, font_pt=11.6, color=th.primary, bold=True, valign=MSO_ANCHOR.MIDDLE, theme=th)


def build_actor_pipeline(
    slide,
    nodes: Sequence[Dict[str, Any]],
    boundaries: Sequence[str],
    trace_note: str,
    theme: Optional[BoardroomTheme] = None,
    lead_text: Optional[str] = None,
) -> None:
    """Archetype 4: 5-node horizontal actor value pipeline + bottom compliance boundaries."""
    th = theme or BoardroomTheme()
    ny = 1.18
    if lead_text:
        build_lead_strip(slide, lead_text, theme=th, y=1.06, h=0.54)
        ny = 1.80

    n = len(nodes)
    x0 = th.sx(0.58)
    total_w = th.sx(12.17)
    arrow_gap = th.sx(0.28)
    nw = (total_w - (n - 1) * arrow_gap) / max(n, 1)
    nh = 3.38

    for i, node in enumerate(nodes):
        nx = x0 + i * (nw + arrow_gap)
        fill = th.soft_panel if (i % 2 == 1) else th.white
        add_floating_card(slide, nx, ny, nw, nh, theme=th, fill_rgb=fill, top_accent_rgb=th.primary, radius=0.05)
        add_pill(
            slide,
            nx + 0.12,
            ny + 0.16,
            nw - 0.24,
            0.30,
            node["actor"],
            th.primary if (i % 2 == 1) else th.soft_panel,
            th.white if (i % 2 == 1) else th.primary,
            font_pt=8.8,
            theme=th,
        )
        add_textbox(slide, nx + 0.12, ny + 0.56, nw - 0.24, 0.36, node["stage"], font_pt=11.2, color=th.dark, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)
        add_rect(slide, nx + 0.14, ny + 0.96, nw - 0.28, 0.014, th.border)
        pts = node.get("points", [])
        rich = [[("▸ ", True, th.primary), (pt, False, th.body)] for pt in pts]
        add_rich_bullets(slide, nx + 0.12, ny + 1.08, nw - 0.24, nh - 1.22, rich, font_pt=9.4, space_after=5.0, theme=th)

        if i < n - 1:
            add_thin_arrow(slide, nx + nw + th.sx(0.03), ny + nh / 2 - 0.08, w=th.sx(0.22), h=0.16, theme=th)

    # Bottom compliance boundary strip
    by = ny + nh + 0.22
    add_floating_card(slide, x0, by, total_w, 0.82, theme=th, fill_rgb=th.white, border_rgb=th.primary, rounded=True, radius=0.06)
    add_pill(slide, x0 + 0.16, by + 0.24, 1.50, 0.34, "三条合规边界", th.primary, th.white, font_pt=9.4, theme=th)
    bw = (total_w - 1.96) / max(len(boundaries), 1)
    for bi, b_txt in enumerate(boundaries):
        bx = x0 + 1.82 + bi * bw
        add_textbox(slide, bx, by + 0.16, bw - 0.10, 0.50, f"0{bi+1}｜{b_txt}", font_pt=10.2, color=th.dark, bold=True, valign=MSO_ANCHOR.MIDDLE, theme=th)

    add_textbox(slide, x0, by + 0.90, total_w, 0.32, trace_note, font_pt=9.4, color=th.muted, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)


def build_kpi_callout_strip(
    slide,
    kpis: Sequence[Tuple[str, str, str]],
    theme: Optional[BoardroomTheme] = None,
    y: float = 1.08,
    h: float = 1.08,
) -> None:
    """Top KPI summary strip: each item is `(label, big_value, sub_note)`."""
    th = theme or BoardroomTheme()
    n = len(kpis)
    x0, total_w, gap = th.sx(0.58), th.sx(12.17), th.sx(0.20)
    kw = (total_w - (n - 1) * gap) / max(n, 1)
    for i, (lbl, val, note) in enumerate(kpis):
        kx = x0 + i * (kw + gap)
        add_floating_card(slide, kx, y, kw, h, theme=th, top_accent_rgb=th.primary, radius=0.06)
        add_textbox(slide, kx + 0.16, y + 0.10, kw - 0.32, 0.24, lbl, font_pt=9.4, color=th.muted, bold=True, theme=th)
        add_textbox(slide, kx + 0.16, y + 0.34, kw - 0.32, 0.42, val, font_pt=17.5, color=th.primary, bold=True, valign=MSO_ANCHOR.MIDDLE, theme=th)
        add_textbox(slide, kx + 0.16, y + 0.78, kw - 0.32, 0.24, note, font_pt=8.6, color=th.body, theme=th)


def build_timeline_steps(
    slide,
    preconditions: Sequence[Tuple[str, str, str, bool]],
    phases: Sequence[Dict[str, Any]],
    theme: Optional[BoardroomTheme] = None,
) -> None:
    """Archetype 7: Upper readiness preconditions + Lower 4-phase week-level execution cards."""
    th = theme or BoardroomTheme()
    x0, total_w = th.sx(0.58), th.sx(12.17)

    add_pill(slide, x0, 1.04, 2.75, 0.28, "一、立项前置条件就绪情况", th.soft_panel, th.primary, font_pt=9.4, border_rgb=th.border, theme=th)
    n_pre = len(preconditions)
    pgap = th.sx(0.16)
    pw = (total_w - (n_pre - 1) * pgap) / max(n_pre, 1)
    for i, (pttl, pstatus, pdesc, is_done) in enumerate(preconditions):
        px = x0 + i * (pw + pgap)
        add_floating_card(slide, px, 1.40, pw, 1.24, theme=th, top_accent_rgb=th.success if is_done else th.secondary, rounded=True, radius=0.05)
        add_textbox(slide, px + 0.12, 1.50, pw - 1.10, 0.28, pttl, font_pt=10.2, color=th.dark, bold=True, valign=MSO_ANCHOR.MIDDLE, theme=th)
        add_pill(
            slide,
            px + pw - 0.96,
            1.50,
            0.84,
            0.26,
            pstatus,
            rgb_from_hex(th.success_bg_hex) if is_done else th.soft_panel,
            th.success if is_done else th.primary,
            font_pt=8.2,
            border_rgb=rgb_from_hex(th.success_bd_hex) if is_done else th.border,
            theme=th,
        )
        add_textbox(slide, px + 0.12, 1.84, pw - 0.24, 0.72, pdesc, font_pt=9.0, color=th.body, theme=th)

    add_pill(slide, x0, 2.82, 3.20, 0.28, "二、批复后分阶段实施推进计划", th.soft_panel, th.primary, font_pt=9.4, border_rgb=th.border, theme=th)
    n_ph = len(phases)
    sgap = th.sx(0.20)
    sw = (total_w - (n_ph - 1) * sgap) / max(n_ph, 1)
    sy, sh_h = 3.22, 3.72
    for i, ph in enumerate(phases):
        sx = x0 + i * (sw + sgap)
        add_floating_card(slide, sx, sy, sw, sh_h, theme=th, top_accent_rgb=th.primary, rounded=True, radius=0.05)
        add_badge(slide, sx + 0.14, sy + 0.16, f"0{i+1}", w=0.38, h=0.30, theme=th)
        add_textbox(slide, sx + 0.60, sy + 0.14, sw - 0.72, 0.30, ph["title"], font_pt=11.2, color=th.dark, bold=True, valign=MSO_ANCHOR.MIDDLE, theme=th)
        add_textbox(slide, sx + 0.14, sy + 0.50, sw - 0.28, 0.24, ph["window"], font_pt=9.4, color=th.secondary, bold=True, theme=th)

        for ai, act in enumerate(ph.get("actions", [])[:3]):
            ay = sy + 0.84 + ai * 0.62
            add_rect(slide, sx + 0.12, ay, sw - 0.24, 0.52, th.soft_panel, border_rgb=th.border, border_pt=0.65, rounded=True, radius=0.14)
            add_textbox(slide, sx + 0.20, ay + 0.04, sw - 0.38, 0.44, f"▸ {act}", font_pt=9.2, color=th.body, valign=MSO_ANCHOR.MIDDLE, theme=th)

        add_pill(slide, sx + 0.12, sy + 2.82, sw - 0.24, 0.34, f"产出：{ph['deliverable']}", th.soft_panel, th.primary, font_pt=9.0, border_rgb=th.secondary, theme=th)
        add_textbox(slide, sx + 0.12, sy + 3.26, sw - 0.24, 0.28, f"责任方：{ph['owner']}", font_pt=8.8, color=th.muted, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)


def build_board_resolutions(
    slide,
    resolutions: Sequence[Dict[str, Any]],
    theme: Optional[BoardroomTheme] = None,
) -> None:
    """Archetype 8: Minutes-ready closing slide (`决策事项` in blue + `协调事项` in warm amber)."""
    th = theme or BoardroomTheme()
    x0, total_w = th.sx(0.50), th.sx(12.33)
    n = len(resolutions)
    y0 = 1.08
    gap = 0.16
    ch = min((5.96 - (n - 1) * gap) / max(n, 1), 1.42)

    for i, item in enumerate(resolutions):
        cy = y0 + i * (ch + gap)
        is_coord = bool(item.get("is_coordination", False))
        fill = th.amber_bg if is_coord else (th.soft_panel if i % 2 == 0 else th.white)
        bd = th.amber_accent if is_coord else th.border
        acc = th.amber_accent if is_coord else th.primary

        add_floating_card(slide, x0, cy, total_w, ch, theme=th, fill_rgb=fill, border_rgb=bd, radius=0.04)
        add_rect(slide, x0 + 0.02, cy + 0.14, 0.06, ch - 0.28, acc, rounded=True, radius=0.5)

        num_str = item.get("num", f"0{i+1}")
        tag_str = item.get("tag", "协调事项" if is_coord else f"决策{i+1}")
        add_textbox(
            slide,
            x0 + 0.22,
            cy + 0.12,
            0.92,
            0.60,
            num_str,
            font_pt=26.0,
            color=th.amber_txt if is_coord else th.primary,
            bold=True,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            theme=th,
        )
        add_pill(
            slide,
            x0 + 0.22,
            cy + ch - 0.48,
            0.92,
            0.30,
            tag_str,
            rgb_from_hex(th.amber_pill_hex) if is_coord else th.soft_panel,
            th.amber_txt if is_coord else th.primary,
            font_pt=9.0,
            border_rgb=th.amber_accent if is_coord else th.border,
            theme=th,
        )

        add_rect(slide, x0 + 1.28, cy + 0.18, 0.014, ch - 0.36, th.border)
        add_textbox(
            slide,
            x0 + 1.48,
            cy + 0.10,
            total_w - 1.68,
            0.34,
            item["title"],
            font_pt=13.2,
            color=th.amber_txt if is_coord else th.dark,
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
            theme=th,
        )

        raw_bullets = item.get("bullets", [])
        rich_bullets: List[List[RichRun]] = []
        for b in raw_bullets:
            if isinstance(b, tuple) and len(b) == 2:
                anchor, desc = b
                rich_bullets.append([(f"• {anchor}：", True, th.dark), (str(desc), False, th.body)])
            elif isinstance(b, str):
                rich_bullets.append([(f"• {b}", False, th.body)])
            else:
                rich_bullets.append(list(b))
        add_rich_bullets(slide, x0 + 1.48, cy + 0.48, total_w - 1.68, ch - 0.56, rich_bullets, font_pt=10.2, space_after=4.0, theme=th)


# =============================================================================
# BUILT-IN STYLED PRESENTATION & CHROME BUILDERS (TEMPLATE-FREE MODE)
# =============================================================================

def _set_slide_bg(slide, hex_color: str) -> None:
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = rgb_from_hex(hex_color)


def create_styled_presentation(theme: Optional[BoardroomTheme] = None) -> Presentation:
    """Create a blank 16:9 Presentation sized to `theme` (template-free built-in style mode)."""
    th = theme or BoardroomTheme.from_style("国企科技蓝")
    prs = Presentation()
    prs.slide_width = Inches(th.slide_width_in)
    prs.slide_height = Inches(th.slide_height_in)
    return prs


def apply_slide_chrome(
    slide,
    theme: BoardroomTheme,
    section_label: Optional[str] = None,
    page_num: Optional[int] = None,
) -> None:
    """Render native OOXML header chrome & canvas background matching `theme.chrome_variant`."""
    _set_slide_bg(slide, theme.canvas_bg_hex)
    w = theme.slide_width_in
    variant = theme.chrome_variant

    if variant == "red_gold_ribbon":
        # Top solemn Chinese red + matte gold double ribbon
        add_rect(slide, 0.0, 0.0, w, 0.075, theme.primary)
        add_rect(slide, 0.0, 0.075, w, 0.025, theme.amber_accent)
        add_rect(slide, 0.48, 0.23, 0.10, 0.44, theme.primary)
        add_rect(slide, 0.48, 0.84, w - 0.96, 0.016, rgb_from_hex("D9C5B4"))
        title_x = 0.72
    elif variant == "swiss_grid_line":
        # Minimal MBB consulting horizontal rule + razor-thin category bar
        add_rect(slide, 0.52, 0.20, 0.06, 0.50, theme.primary)
        add_rect(slide, 0.52, 0.84, w - 1.04, 0.018, theme.primary)
        add_rect(slide, 0.52, 0.865, w - 1.04, 0.006, theme.border)
        title_x = 0.70
    elif variant == "teal_capsule_bar":
        # Clean rounded teal emblem + airy divider line
        add_rect(slide, 0.46, 0.25, 0.16, 0.40, theme.primary, rounded=True, radius=0.45)
        add_rect(slide, 0.66, 0.32, 0.08, 0.26, theme.secondary, rounded=True, radius=0.45)
        add_rect(slide, 0.46, 0.84, w - 0.92, 0.015, theme.border)
        title_x = 0.88
    elif variant == "navy_gold_rule":
        # Investment banking Prussian navy rule + champagne gold short accent bar
        add_rect(slide, 0.0, 0.0, w, 0.06, theme.primary)
        add_rect(slide, 0.50, 0.83, 1.45, 0.035, theme.amber_accent)
        add_rect(slide, 1.95, 0.845, w - 2.45, 0.012, theme.border)
        add_rect(slide, 0.50, 0.26, 0.09, 0.38, theme.primary)
        title_x = 0.72
    elif variant == "minimal_carbon_dot":
        # Minimal slate engineering bar + cobalt precision square
        add_rect(slide, 0.52, 0.30, 0.14, 0.30, theme.secondary, rounded=True, radius=0.22)
        add_rect(slide, 0.52, 0.84, w - 1.04, 0.012, theme.border)
        title_x = 0.80
    else:
        # Default `double_square_blue`: SOE Tech Blue double emblem + clean hairline
        add_rect(slide, 0.38, 0.24, 0.30, 0.30, theme.primary, rounded=True, radius=0.14)
        add_rect(slide, 0.53, 0.34, 0.24, 0.24, theme.secondary, rounded=True, radius=0.14)
        add_rect(slide, 0.38, 0.84, w - 0.76, 0.015, theme.border)
        title_x = 0.92

    if section_label:
        pill_w = min(max(len(section_label) * 0.14 + 0.36, 1.45), 2.80)
        add_pill(
            slide,
            w - 0.48 - pill_w,
            0.29,
            pill_w,
            0.30,
            section_label,
            theme.soft_panel,
            theme.primary,
            font_pt=8.4,
            border_rgb=theme.border,
            theme=theme,
        )

    if page_num is not None:
        add_textbox(
            slide,
            w - 1.05,
            theme.slide_height_in - 0.34,
            0.58,
            0.24,
            f"{page_num:02d}",
            font_pt=8.5,
            color=theme.muted,
            bold=True,
            align=PP_ALIGN.RIGHT,
            valign=MSO_ANCHOR.MIDDLE,
            theme=theme,
        )

    # Reserve explicit title textbox for `set_slide_title`
    title_w = w - title_x - (3.15 if section_label else 0.58)
    title_tb = add_textbox(
        slide,
        title_x,
        0.22,
        title_w,
        0.48,
        " ",
        font_pt=20.0,
        color=theme.primary,
        bold=True,
        valign=MSO_ANCHOR.MIDDLE,
        theme=theme,
    )
    title_tb.name = "boardroom_slide_title"


def add_styled_content_slide(
    prs: Presentation,
    title: str,
    theme: BoardroomTheme,
    section_label: Optional[str] = None,
    page_num: Optional[int] = None,
):
    """Add a 100% native styled content slide with header chrome and auto-sized conclusion title."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    apply_slide_chrome(slide, theme, section_label=section_label, page_num=page_num)
    set_slide_title(slide, title, theme=theme)
    return slide


def add_styled_cover_slide(
    prs: Presentation,
    title: str,
    subtitle: str,
    org_line: str,
    date_line: str,
    theme: BoardroomTheme,
    badge_text: str = "高层决策汇报",
):
    """Add a dignified, high-contrast executive cover slide matching `theme`."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, theme.cover_bg_hex)
    w, h = theme.slide_width_in, theme.slide_height_in
    acc = rgb_from_hex(theme.cover_accent_hex)

    # Left vertical structural accent + subtle right geometric frame
    add_rect(slide, 0.0, 0.0, 0.24, h, acc)
    add_rect(slide, 0.92, 1.45, 1.65, 0.06, acc)
    add_pill(slide, 0.92, 0.95, 2.05, 0.34, badge_text, acc, rgb_from_hex("0F172A"), font_pt=9.6, theme=theme)

    add_textbox(slide, 0.92, 1.82, w - 2.10, 1.95, title, font_pt=32.0, color=theme.white, bold=True, line_spacing=1.22, theme=theme)
    add_textbox(slide, 0.92, 3.88, w - 2.40, 0.85, subtitle, font_pt=15.0, color=rgb_from_hex("E2E8F0"), bold=False, line_spacing=1.30, theme=theme)

    add_rect(slide, 0.92, 5.42, w - 1.84, 0.015, rgb_from_hex("64748B"))
    add_textbox(slide, 0.92, 5.68, 7.50, 0.40, org_line, font_pt=13.0, color=theme.white, bold=True, theme=theme)
    add_textbox(slide, 0.92, 6.12, 7.50, 0.36, date_line, font_pt=11.5, color=rgb_from_hex("CBD5E1"), bold=False, theme=theme)
    return slide


def add_styled_toc_slide(
    prs: Presentation,
    parts: Sequence[Tuple[str, str, str]],
    theme: BoardroomTheme,
    heading: str = "汇报目录",
):
    """Add a native structured TOC slide (`parts` is list of `(num, title, desc)`)."""
    slide = add_styled_content_slide(prs, heading, theme=theme, section_label="CONTENTS")
    x0, total_w = 0.72, theme.slide_width_in - 1.44
    n = len(parts)
    y0, gap = 1.24, 0.20
    row_h = min((5.70 - (n - 1) * gap) / max(n, 1), 1.04)

    for i, (num, pttl, pdesc) in enumerate(parts):
        cy = y0 + i * (row_h + gap)
        add_floating_card(slide, x0, cy, total_w, row_h, theme=theme, fill_rgb=theme.white, border_rgb=theme.border)
        add_rect(slide, x0, cy, 0.10, row_h, theme.primary)
        add_textbox(slide, x0 + 0.28, cy + 0.10, 1.00, row_h - 0.20, num, font_pt=24.0, color=theme.primary, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=theme)
        add_rect(slide, x0 + 1.42, cy + 0.20, 0.015, row_h - 0.40, theme.border)
        add_textbox(slide, x0 + 1.66, cy + 0.12, total_w - 1.90, 0.38, pttl, font_pt=14.5, color=theme.dark, bold=True, valign=MSO_ANCHOR.MIDDLE, theme=theme)
        add_textbox(slide, x0 + 1.66, cy + 0.52, total_w - 1.90, row_h - 0.60, pdesc, font_pt=10.5, color=theme.muted, valign=MSO_ANCHOR.MIDDLE, theme=theme)
    return slide


def add_styled_divider_slide(
    prs: Presentation,
    part_num: str,
    part_title: str,
    part_subtitle: str,
    theme: BoardroomTheme,
):
    """Add an airy-light high-contrast section divider slide (printer- and projector-friendly)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, theme.canvas_bg_hex)
    w, h = theme.slide_width_in, theme.slide_height_in

    # Left crisp vertical ribbon (area < 3.5 sq in so stays airy and never triggers dark-wall warning)
    add_rect(slide, 0.0, 0.0, 0.42, h, theme.primary)
    add_rect(slide, 0.42, 0.0, 0.06, h, rgb_from_hex(theme.cover_accent_hex))

    add_textbox(slide, 1.25, 1.78, 3.00, 0.52, f"PART {part_num}", font_pt=16.0, color=theme.secondary, bold=True, theme=theme)
    add_rect(slide, 1.25, 2.38, 1.40, 0.055, theme.primary)
    add_textbox(slide, 1.25, 2.68, w - 2.20, 1.15, part_title, font_pt=34.0, color=theme.dark, bold=True, theme=theme)
    add_textbox(slide, 1.25, 4.02, w - 2.60, 0.90, part_subtitle, font_pt=15.0, color=theme.body, line_spacing=1.35, theme=theme)
    return slide


def add_styled_closing_slide(
    prs: Presentation,
    headline: str = "汇报完毕，敬请各位领导批评指正！",
    subline: str = "",
    theme: Optional[BoardroomTheme] = None,
):
    """Add a dignified executive closing slide matching `theme`."""
    th = theme or BoardroomTheme.from_style("国企科技蓝")
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, th.cover_bg_hex)
    w, h = th.slide_width_in, th.slide_height_in
    acc = rgb_from_hex(th.cover_accent_hex)

    add_rect(slide, 0.0, 0.0, 0.24, h, acc)
    add_rect(slide, w / 2 - 0.90, 2.45, 1.80, 0.055, acc)
    add_textbox(slide, 1.00, 2.82, w - 2.00, 1.00, headline, font_pt=28.0, color=th.white, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)
    if subline:
        add_textbox(slide, 1.50, 4.02, w - 3.00, 0.60, subline, font_pt=13.5, color=rgb_from_hex("CBD5E1"), align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)
    return slide


# =============================================================================
# EXTENDED NATIVE DIAGRAM BUILDERS (ARCHITECTURE / SWIMLANE / FISHBONE / GANTT / COMPARISON)
# =============================================================================

def build_layered_architecture(
    slide,
    layers: Sequence[Dict[str, Any]],
    theme: Optional[BoardroomTheme] = None,
    lead_text: Optional[str] = None,
) -> None:
    """100% native multi-layer horizontal architecture diagram (`架构图`).

    Each layer dict: `{"layer": "应用服务层", "sub": "面向三类终端", "modules": ["模块A", "模块B", ...]}`.
    """
    th = theme or BoardroomTheme()
    y0 = 1.12
    if lead_text:
        build_lead_strip(slide, lead_text, theme=th, y=1.06, h=0.52)
        y0 = 1.72

    x0, total_w = th.sx(0.58), th.sx(12.17)
    n = max(len(layers), 1)
    gap = 0.16
    lh = min((6.96 - y0 - (n - 1) * gap) / n, 1.28)
    label_w = th.sx(1.95)
    body_x = x0 + label_w + th.sx(0.14)
    body_w = total_w - label_w - th.sx(0.14)

    for i, lyr in enumerate(layers):
        ly = y0 + i * (lh + gap)
        # Left layer header block
        add_rect(slide, x0, ly, label_w, lh, th.primary if i % 2 == 0 else th.secondary, rounded=th.card_rounded, radius=0.05)
        l_title = lyr.get("layer", f"层级 {i+1}")
        l_sub = lyr.get("sub", "")
        if l_sub:
            add_textbox(slide, x0 + 0.10, ly + 0.12, label_w - 0.20, lh * 0.48, l_title, font_pt=11.5, color=th.white, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)
            add_textbox(slide, x0 + 0.10, ly + lh * 0.54, label_w - 0.20, lh * 0.36, l_sub, font_pt=8.6, color=rgb_from_hex("E2E8F0"), align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)
        else:
            add_textbox(slide, x0 + 0.10, ly + 0.10, label_w - 0.20, lh - 0.20, l_title, font_pt=12.0, color=th.white, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)

        # Right module container
        add_floating_card(slide, body_x, ly, body_w, lh, theme=th, fill_rgb=th.soft_panel if i % 2 == 1 else th.white)
        mods = lyr.get("modules", [])
        m_cnt = max(len(mods), 1)
        m_gap = th.sx(0.14)
        mw = (body_w - 0.32 - (m_cnt - 1) * m_gap) / m_cnt
        for mi, mod in enumerate(mods):
            mx = body_x + 0.16 + mi * (mw + m_gap)
            my = ly + 0.14
            mh = lh - 0.28
            m_fill = th.white if i % 2 == 1 else th.soft_panel
            add_rect(slide, mx, my, mw, mh, m_fill, border_rgb=th.border, border_pt=0.75, rounded=th.card_rounded, radius=0.06)
            if isinstance(mod, dict):
                add_textbox(slide, mx + 0.08, my + 0.06, mw - 0.16, mh * 0.45, mod.get("name", ""), font_pt=10.2, color=th.dark, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)
                add_textbox(slide, mx + 0.08, my + mh * 0.50, mw - 0.16, mh * 0.42, mod.get("desc", ""), font_pt=8.4, color=th.body, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)
            else:
                add_textbox(slide, mx + 0.08, my + 0.06, mw - 0.16, mh - 0.12, str(mod), font_pt=10.0, color=th.dark, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)


def build_swimlane_diagram(
    slide,
    stages: Sequence[str],
    lanes: Sequence[Dict[str, Any]],
    theme: Optional[BoardroomTheme] = None,
    lead_text: Optional[str] = None,
) -> None:
    """100% native cross-role swimlane diagram (`泳道图`).

    `stages`: column stage headers, e.g. `["阶段1：立项准备", "阶段2：合规加工", ...]`.
    `lanes`: list of `{"role": "业务主管部门", "steps": ["出具目录清单", "", "抽检备案", ...]}` aligned to `stages`.
    """
    th = theme or BoardroomTheme()
    y0 = 1.10
    if lead_text:
        build_lead_strip(slide, lead_text, theme=th, y=1.06, h=0.48)
        y0 = 1.66

    x0, total_w = th.sx(0.58), th.sx(12.17)
    role_w = th.sx(1.70)
    n_stages = max(len(stages), 1)
    col_gap = th.sx(0.10)
    stage_x0 = x0 + role_w + col_gap
    col_w = (total_w - role_w - col_gap * n_stages) / n_stages

    # Stage header bar
    hdr_h = 0.38
    for si, stg in enumerate(stages):
        sx = stage_x0 + si * (col_w + col_gap)
        add_rect(slide, sx, y0, col_w, hdr_h, th.primary, rounded=th.card_rounded, radius=0.06)
        add_textbox(slide, sx + 0.06, y0 + 0.04, col_w - 0.12, hdr_h - 0.08, stg, font_pt=9.8, color=th.white, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)

    lane_y0 = y0 + hdr_h + 0.10
    n_lanes = max(len(lanes), 1)
    lane_gap = 0.12
    lane_h = min((6.96 - lane_y0 - (n_lanes - 1) * lane_gap) / n_lanes, 1.32)

    for li, lane in enumerate(lanes):
        ly = lane_y0 + li * (lane_h + lane_gap)
        lane_bg = th.soft_panel if li % 2 == 1 else th.white
        add_rect(slide, x0, ly, total_w, lane_h, lane_bg, border_rgb=th.border, border_pt=0.65, rounded=False)
        add_rect(slide, x0, ly, role_w, lane_h, th.soft_panel, border_rgb=th.border, border_pt=0.75)
        add_rect(slide, x0, ly, 0.08, lane_h, th.primary if li % 2 == 0 else th.secondary)
        add_textbox(slide, x0 + 0.14, ly + 0.08, role_w - 0.22, lane_h - 0.16, lane.get("role", ""), font_pt=10.4, color=th.dark, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)

        steps = lane.get("steps", [])
        for si in range(n_stages):
            cell_txt = steps[si].strip() if si < len(steps) and steps[si] else ""
            if not cell_txt:
                continue
            cx = stage_x0 + si * (col_w + col_gap) + 0.06
            cw = col_w - 0.12
            add_floating_card(slide, cx, ly + 0.12, cw, lane_h - 0.24, theme=th, top_accent_rgb=th.primary)
            add_textbox(slide, cx + 0.08, ly + 0.20, cw - 0.16, lane_h - 0.36, cell_txt, font_pt=9.2, color=th.body, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)


def build_fishbone_diagram(
    slide,
    effect_head: str,
    categories: Sequence[Dict[str, Any]],
    theme: Optional[BoardroomTheme] = None,
    lead_text: Optional[str] = None,
) -> None:
    """100% native root-cause Fishbone / Ishikawa diagram (`鱼骨图`, up to 6 ribs: 3 top + 3 bottom).

    Each category dict: `{"category": "机制层面", "causes": ["权责边界未厘清", "缺乏跨部门考核"]}`.
    """
    th = theme or BoardroomTheme()
    y_top = 1.12
    if lead_text:
        build_lead_strip(slide, lead_text, theme=th, y=1.06, h=0.48)
        y_top = 1.68

    x0, total_w = th.sx(0.58), th.sx(12.17)
    spine_y = (y_top + 6.88) / 2.0
    head_w = th.sx(2.25)
    spine_w = total_w - head_w - th.sx(0.18)

    # Central horizontal spine + fish head box on the right
    add_rect(slide, x0 + 0.15, spine_y - 0.03, spine_w - 0.15, 0.06, th.primary)
    add_thin_arrow(slide, x0 + spine_w - 0.04, spine_y - 0.11, w=th.sx(0.22), h=0.22, fill_rgb=th.primary, theme=th)

    hx = x0 + total_w - head_w
    add_rect(slide, hx, spine_y - 0.68, head_w, 1.36, th.primary, rounded=th.card_rounded, radius=0.08, shadow=th.card_shadow)
    add_textbox(slide, hx + 0.14, spine_y - 0.58, head_w - 0.28, 1.16, effect_head, font_pt=12.0, color=th.white, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)

    cats = list(categories[:6])
    n_cols = max((len(cats) + 1) // 2, 1)
    col_span = (spine_w - 0.30) / n_cols
    card_w = min(col_span - 0.22, th.sx(3.05))
    card_h = (spine_y - y_top) - 0.34

    for idx, cat in enumerate(cats):
        col_i = idx // 2
        is_top = (idx % 2 == 0)
        cx = x0 + 0.20 + col_i * col_span
        cy = y_top if is_top else (spine_y + 0.34)

        # Vertical connector rib to spine
        rib_x = cx + card_w * 0.5
        if is_top:
            add_rect(slide, rib_x - 0.015, cy + card_h, 0.03, spine_y - (cy + card_h), th.secondary)
        else:
            add_rect(slide, rib_x - 0.015, spine_y, 0.03, cy - spine_y, th.secondary)
        add_rect(slide, rib_x - 0.06, spine_y - 0.06, 0.12, 0.12, th.secondary, rounded=True, radius=0.5)

        add_floating_card(slide, cx, cy, card_w, card_h, theme=th, header_band_num=f"0{idx+1}", header_band_title=cat.get("category", ""))
        causes = cat.get("causes", [])
        rich = [[("• ", True, th.primary), (str(c), False, th.body)] for c in causes[:3]]
        add_rich_bullets(slide, cx + 0.12, cy + 0.42, card_w - 0.24, card_h - 0.50, rich, font_pt=9.4, space_after=4.0, theme=th)


def build_native_gantt(
    slide,
    periods: Sequence[str],
    tasks: Sequence[Dict[str, Any]],
    theme: Optional[BoardroomTheme] = None,
    lead_text: Optional[str] = None,
) -> None:
    """100% native editable Gantt schedule chart (`甘特图`).

    `periods`: list of column time labels, e.g. `["第1-2周", "第3-4周", ..., "第15-16周"]`.
    `tasks`: list of `{"task": "公开招采与签约", "owner": "数据集团", "start": 0, "span": 2, "milestone": "签合同"}` (0-indexed into `periods`).
    """
    th = theme or BoardroomTheme()
    y0 = 1.12
    if lead_text:
        build_lead_strip(slide, lead_text, theme=th, y=1.06, h=0.48)
        y0 = 1.68

    x0, total_w = th.sx(0.58), th.sx(12.17)
    task_col_w = th.sx(2.55)
    owner_col_w = th.sx(1.25)
    grid_x0 = x0 + task_col_w + owner_col_w
    n_p = max(len(periods), 1)
    p_w = (total_w - task_col_w - owner_col_w) / n_p

    hdr_h = 0.40
    add_rect(slide, x0, y0, task_col_w, hdr_h, th.primary)
    add_textbox(slide, x0 + 0.08, y0 + 0.04, task_col_w - 0.16, hdr_h - 0.08, "工作任务 / 关键产出", font_pt=9.8, color=th.white, bold=True, valign=MSO_ANCHOR.MIDDLE, theme=th)
    add_rect(slide, x0 + task_col_w, y0, owner_col_w, hdr_h, th.primary)
    add_textbox(slide, x0 + task_col_w + 0.04, y0 + 0.04, owner_col_w - 0.08, hdr_h - 0.08, "责任方", font_pt=9.8, color=th.white, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)

    for pi, plbl in enumerate(periods):
        px = grid_x0 + pi * p_w
        add_rect(slide, px, y0, p_w, hdr_h, th.primary, border_rgb=th.white, border_pt=0.5)
        add_textbox(slide, px + 0.02, y0 + 0.04, p_w - 0.04, hdr_h - 0.08, plbl, font_pt=9.0, color=th.white, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)

    n_t = max(len(tasks), 1)
    row_h = min((6.92 - (y0 + hdr_h)) / n_t, 0.64)
    for ti, t_item in enumerate(tasks):
        ry = y0 + hdr_h + ti * row_h
        r_bg = th.white if ti % 2 == 0 else th.zebra
        add_rect(slide, x0, ry, total_w, row_h, r_bg, border_rgb=th.border, border_pt=0.5)
        add_textbox(slide, x0 + 0.10, ry + 0.04, task_col_w - 0.16, row_h - 0.08, t_item.get("task", ""), font_pt=9.6, color=th.dark, bold=True, valign=MSO_ANCHOR.MIDDLE, theme=th)
        add_textbox(slide, x0 + task_col_w + 0.04, ry + 0.04, owner_col_w - 0.08, row_h - 0.08, t_item.get("owner", ""), font_pt=9.0, color=th.muted, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, theme=th)

        for pi in range(n_p):
            add_rect(slide, grid_x0 + pi * p_w, ry, p_w, row_h, r_bg, border_rgb=th.border, border_pt=0.4)

        st = max(int(t_item.get("start", 0)), 0)
        sp = max(int(t_item.get("span", 1)), 1)
        bx = grid_x0 + st * p_w + 0.05
        bw = min(sp * p_w - 0.10, (n_p - st) * p_w - 0.10)
        bh = max(row_h - 0.22, 0.24)
        by = ry + (row_h - bh) / 2.0
        bar_col = th.success if t_item.get("done") else (th.primary if ti % 2 == 0 else th.secondary)
        bar = add_rect(slide, bx, by, max(bw, 0.20), bh, bar_col, rounded=True, radius=0.25)
        ms = t_item.get("milestone", "")
        if ms:
            tf = bar.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = ms
            r.font.name = th.font_family
            r.font.size = Pt(8.5)
            r.font.bold = True
            r.font.color.rgb = th.white


def build_comparison_cards(
    slide,
    left_spec: Dict[str, Any],
    right_spec: Dict[str, Any],
    theme: Optional[BoardroomTheme] = None,
    lead_text: Optional[str] = None,
    vs_badge: str = "VS",
) -> None:
    """100% native Before/After or Option-A/Option-B comparison layout (`对比效果图`).

    `left_spec` / `right_spec`: `{"tag": "改造前 / 传统模式", "title": "...", "items": [("维度", "表现"), ...], "image_path": optional}`.
    """
    th = theme or BoardroomTheme()
    y0 = 1.14
    if lead_text:
        build_lead_strip(slide, lead_text, theme=th, y=1.06, h=0.50)
        y0 = 1.72

    x0, total_w = th.sx(0.58), th.sx(12.17)
    gap = th.sx(0.54)
    cw = (total_w - gap) / 2.0
    ch = 6.92 - y0

    for side_i, spec in enumerate((left_spec, right_spec)):
        cx = x0 if side_i == 0 else (x0 + cw + gap)
        is_featured = (side_i == 1)
        acc = th.primary if is_featured else th.muted
        fill = th.white if is_featured else th.zebra
        add_floating_card(slide, cx, y0, cw, ch, theme=th, fill_rgb=fill, border_rgb=th.primary if is_featured else th.border, header_band_title=spec.get("title", ""), header_band_right=spec.get("tag", ""), top_accent_rgb=acc)

        cur_y = y0 + 0.48
        img_p = spec.get("image_path")
        if img_p and os.path.exists(img_p):
            slide.shapes.add_picture(img_p, Inches(cx + 0.18), Inches(cur_y), width=Inches(cw - 0.36), height=Inches(min(ch * 0.42, 2.10)))
            cur_y += min(ch * 0.42, 2.10) + 0.16

        raw_items = spec.get("items", [])
        rich: List[List[RichRun]] = []
        for it in raw_items:
            if isinstance(it, tuple) and len(it) == 2:
                rich.append([(f"▸ {it[0]}：", True, th.primary if is_featured else th.dark), (str(it[1]), False, th.body)])
            else:
                rich.append([(f"▸ {it}", False, th.body)])
        add_rich_bullets(slide, cx + 0.18, cur_y, cw - 0.36, ch - (cur_y - y0) - 0.18, rich, font_pt=10.0, space_after=7.0, theme=th)

    # Center VS pill
    add_pill(slide, x0 + cw + (gap - 0.46) / 2.0, y0 + ch / 2.0 - 0.22, 0.46, 0.44, vs_badge, th.primary, th.white, font_pt=10.5, theme=th)
