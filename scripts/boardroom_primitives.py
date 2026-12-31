#!/usr/bin/env python3
"""100% Native-Editable Boardroom PPTX Drawing Primitives & Archetype Builders.

Provides `BoardroomTheme` (hydrated dynamically from `theme_profile.json` or sensible
light-mode executive defaults) and composable native OOXML shape, card, gradient-header
table, actor-pipeline, timeline, and board-resolution builders.
"""

from __future__ import annotations

import copy
import json
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

try:
    from .extract_template import DEFAULT_HEADER_GRAD_XML
except ImportError:
    from extract_template import DEFAULT_HEADER_GRAD_XML  # type: ignore[no-redef]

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
    table_header_grad_xml: str = DEFAULT_HEADER_GRAD_XML
    table_header_solid_hex: Optional[str] = None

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
    if th.title_shape_idx is not None and th.title_shape_idx < len(slide.shapes):
        cand = slide.shapes[th.title_shape_idx]
        if cand.has_text_frame and (cand.top / EMU_PER_INCH) < 0.90:
            target_sh = cand

    if target_sh is None:
        for sh in slide.shapes:
            if sh.has_text_frame and (sh.top / EMU_PER_INCH) < 0.85 and (sh.width / EMU_PER_INCH) >= 3.0:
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
    rounded: bool = False,
    radius: float = 0.04,
):
    """Add an airy light executive white card with subtle `#D6DEE8` border and soft shadow."""
    th = theme or BoardroomTheme()
    card = add_rect(
        slide,
        x,
        y,
        w,
        h,
        fill_rgb or th.white,
        border_rgb=border_rgb or th.border,
        border_pt=0.75,
        rounded=rounded,
        radius=radius,
        shadow=True,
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
        inset = 0.05 if rounded else 0.0
        add_rect(slide, x + inset, y, w - 2 * inset, 0.055, top_accent_rgb, rounded=rounded, radius=0.4)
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
    add_rect(slide, x, y, w, h, th.soft_panel, border_rgb=th.border, border_pt=0.75, rounded=True, radius=0.06)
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
        add_rect(slide, x0, by_bot, total_w, 0.68, th.white, border_rgb=th.primary, border_pt=1.0, rounded=True, radius=0.08, shadow=True)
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
        add_floating_card(slide, nx, ny, nw, nh, theme=th, fill_rgb=fill, top_accent_rgb=th.primary, rounded=True, radius=0.05)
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
        add_floating_card(slide, kx, y, kw, h, theme=th, top_accent_rgb=th.primary, rounded=True, radius=0.06)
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

        add_floating_card(slide, x0, cy, total_w, ch, theme=th, fill_rgb=fill, border_rgb=bd, rounded=True, radius=0.04)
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
