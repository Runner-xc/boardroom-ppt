#!/usr/bin/env python3
"""300-DPI Transparent CJK-Safe Statistical Chart Helpers for Boardroom Slides.

Used strictly for complex statistical data visualizations (cashflow payback curves,
resource inventory donuts, horizontal demand rankings, compliance threshold gauges)
where raster embedding is appropriate while surrounding cards/tables stay 100% native.
"""

from __future__ import annotations

import os
from typing import Optional, Sequence

import matplotlib
matplotlib.use("Agg")
import matplotlib.font_manager as fm
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.patches import FancyBboxPatch, Wedge


def configure_cjk_font() -> str:
    """Auto-detect an installed CJK-capable sans-serif font across macOS, Windows, and Linux."""
    candidates = [
        "PingFang SC",
        "Microsoft YaHei",
        "Hiragino Sans GB",
        "Noto Sans CJK SC",
        "Source Han Sans SC",
        "WenQuanYi Micro Hei",
        "SimHei",
        "STHeiti",
        "Arial Unicode MS",
        "DejaVu Sans",
    ]
    installed = {f.name for f in fm.fontManager.ttflist}
    chosen = next((c for c in candidates if c in installed), "DejaVu Sans")
    plt.rcParams["font.sans-serif"] = [chosen, "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    return chosen


def _save_transparent(fig, out_path: str, dpi: int = 300) -> str:
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    fig.savefig(out_path, dpi=dpi, transparent=True)
    plt.close(fig)
    return out_path


def plot_cashflow_payback(
    years: Sequence[str],
    inflows: Sequence[float],
    outflows: Sequence[float],
    cum_net: Sequence[float],
    payback_label: str,
    out_path: str,
    primary_hex: str = "#1F5FA8",
    emerald_hex: str = "#059669",
    slate_hex: str = "#94A3B8",
    figsize: tuple = (5.35, 3.50),
) -> str:
    """Grouped annual inflow/outflow bars + cumulative net cashflow curve with breakeven callout."""
    configure_cjk_font()
    fig, ax1 = plt.subplots(figsize=figsize, dpi=300)
    fig.patch.set_alpha(0.0)
    ax1.patch.set_alpha(0.0)

    x = np.arange(len(years))
    bw = 0.28
    b_in = ax1.bar(x - bw / 2, inflows, width=bw, color=primary_hex, alpha=0.88, label="年度分成流入(万)", zorder=3)
    b_out = ax1.bar(x + bw / 2, outflows, width=bw, color=slate_hex, alpha=0.72, label="全周期支出含税(万)", zorder=3)

    max_bar = max(max(inflows, default=1.0), max(outflows, default=1.0))
    ax1.set_ylim(0, max_bar * 1.26)
    ax1.axhline(0, color="#CBD5E1", linewidth=0.9, zorder=2)
    ax1.set_xticks(x)
    ax1.set_xticklabels(years, fontsize=9.5, fontweight="bold", color="#1E293B")
    ax1.tick_params(axis="y", labelsize=8.5, colors="#64748B")
    for sp in ("top", "right"):
        ax1.spines[sp].set_visible(False)
    ax1.spines["left"].set_color("#CBD5E1")
    ax1.spines["bottom"].set_color("#CBD5E1")
    ax1.grid(axis="y", linestyle="--", alpha=0.35, color="#CBD5E1", zorder=1)

    for bar in b_in:
        v = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, v + max(inflows) * 0.02, f"{v:.0f}", ha="center", va="bottom", fontsize=7.8, color=primary_hex, fontweight="bold")
    for bar in b_out:
        v = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, v + max(outflows) * 0.02, f"{v:.0f}", ha="center", va="bottom", fontsize=7.8, color="#475569")

    ax2 = ax1.twinx()
    ax2.patch.set_alpha(0.0)
    min_c, max_c = min(cum_net, default=-10.0), max(cum_net, default=10.0)
    span_c = max(max_c - min_c, 100.0)
    ax2.set_ylim(min_c - span_c * 0.22, max_c + span_c * 0.28)
    ax2.plot(x, cum_net, color=emerald_hex, marker="o", linewidth=2.3, markersize=6, label="累计净现金流(万)", zorder=5)
    ax2.axhline(0, color=emerald_hex, linestyle=":", linewidth=1.1, alpha=0.7)
    ax2.tick_params(axis="y", labelsize=8.5, colors=emerald_hex)
    ax2.spines["top"].set_visible(False)
    ax2.spines["left"].set_visible(False)
    ax2.spines["right"].set_color("#A7F3D0")

    for xi, cv in zip(x, cum_net):
        offset = 14 if cv >= 0 else -18
        ax2.annotate(
            f"{cv:+.0f}万",
            (xi, cv),
            textcoords="offset points",
            xytext=(0, offset),
            ha="center",
            fontsize=8.4,
            fontweight="bold",
            color=emerald_hex if cv >= 0 else "#DC2626",
            bbox=dict(boxstyle="round,pad=0.14", fc="white", ec="none", alpha=0.85),
            zorder=6,
        )

    ax1.set_title(payback_label, fontsize=10.2, fontweight="bold", color="#1E293B", pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=7.8, ncol=2)
    fig.tight_layout()
    return _save_transparent(fig, out_path)


def plot_donut_breakdown(
    labels: Sequence[str],
    values: Sequence[float],
    center_big: str,
    center_sub: str,
    out_path: str,
    colors: Optional[Sequence[str]] = None,
    figsize: tuple = (3.40, 2.20),
) -> str:
    """Clean executive donut chart with center headline and right legend."""
    configure_cjk_font()
    palette = list(colors or ["#1F5FA8", "#0891B2", "#60A5FA", "#93C5FD", "#CBD5E1"])
    fig = plt.figure(figsize=figsize, dpi=300)
    fig.patch.set_alpha(0.0)

    ax = fig.add_axes([0.02, 0.06, 0.54, 0.88])
    ax.set_aspect("equal")
    ax.patch.set_alpha(0.0)
    ax.pie(
        values,
        startangle=90,
        counterclock=False,
        colors=palette[: len(values)],
        wedgeprops=dict(width=0.36, edgecolor="#FFFFFF", linewidth=1.8),
    )
    ax.text(0, 0.10, center_big, ha="center", va="center", fontsize=11.0, fontweight="bold", color="#0F172A")
    ax.text(0, -0.22, center_sub, ha="center", va="center", fontsize=7.6, color="#64748B")

    ax_leg = fig.add_axes([0.58, 0.12, 0.40, 0.76])
    ax_leg.set_xlim(0, 1)
    ax_leg.set_ylim(0, 1)
    ax_leg.axis("off")
    total = sum(values) or 1.0
    step = min(0.22, 0.88 / max(len(labels), 1))
    for i, (lbl, val) in enumerate(zip(labels, values)):
        yy = 0.84 - i * step
        col = palette[i % len(palette)]
        ax_leg.add_patch(FancyBboxPatch((0.02, yy - 0.05), 0.08, 0.10, boxstyle="round,pad=0.01,rounding_size=0.02", facecolor=col, edgecolor="none"))
        pct = val / total * 100.0
        ax_leg.text(0.16, yy, f"{lbl}  {pct:.1f}%", va="center", fontsize=8.2, fontweight="bold", color="#334155")

    return _save_transparent(fig, out_path)


def plot_horizontal_ranking(
    labels: Sequence[str],
    values: Sequence[float],
    unit: str,
    out_path: str,
    primary_hex: str = "#1F5FA8",
    secondary_hex: str = "#60A5FA",
    highlight_top_n: int = 3,
    figsize: tuple = (5.20, 2.25),
) -> str:
    """Horizontal bar ranking (sorted bottom-to-top so #1 sits at the top)."""
    configure_cjk_font()
    pairs = list(zip(labels, values))
    pairs.sort(key=lambda item: item[1])
    s_labels = [p[0] for p in pairs]
    s_vals = [p[1] for p in pairs]
    n = len(s_vals)
    cols = [primary_hex if i >= n - highlight_top_n else secondary_hex for i in range(n)]

    fig = plt.figure(figsize=figsize, dpi=300)
    ax = fig.add_axes([0.26, 0.06, 0.58, 0.88])
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    y = np.arange(n)
    bars = ax.barh(y, s_vals, height=0.62, color=cols, edgecolor="none", zorder=3)
    ax.set_yticks(y)
    ax.set_yticklabels(s_labels, fontsize=9.2, fontweight="bold", color="#1E293B")
    ax.set_xlim(0, max(s_vals) * 1.24 if s_vals else 1.0)
    ax.xaxis.set_visible(False)
    for sp in ("top", "right", "bottom", "left"):
        ax.spines[sp].set_visible(False)
    ax.tick_params(axis="y", length=0, pad=5)

    offset = max(s_vals) * 0.025 if s_vals else 0.5
    for i, (b, v) in enumerate(zip(bars, s_vals)):
        ax.text(
            v + offset,
            b.get_y() + b.get_height() / 2,
            f"{v:g} {unit}",
            va="center",
            ha="left",
            fontsize=8.8,
            fontweight="bold",
            color=primary_hex if i >= n - highlight_top_n else "#334155",
        )
    return _save_transparent(fig, out_path)


def plot_threshold_gauge(
    value_pct: float,
    threshold_pct: float,
    max_pct: float,
    title_label: str,
    status_label: str,
    out_path: str,
    figsize: tuple = (2.80, 1.85),
) -> str:
    """Semi-circular compliance/risk threshold gauge against a national-standard redline."""
    configure_cjk_font()
    fig = plt.figure(figsize=figsize, dpi=300)
    ax = fig.add_axes([0.04, 0.04, 0.92, 0.92])
    ax.set_xlim(-1.25, 1.25)
    ax.set_ylim(-0.32, 1.26)
    ax.set_aspect("equal")
    ax.axis("off")
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    thresh_ang = 180.0 - min(max(threshold_pct / max_pct, 0.0), 1.0) * 180.0
    val_ang = 180.0 - min(max(value_pct / max_pct, 0.0), 1.0) * 180.0

    ax.add_patch(Wedge((0, 0), 1.0, thresh_ang, 180, width=0.22, facecolor="#D1FAE5", edgecolor="none"))
    ax.add_patch(Wedge((0, 0), 1.0, 0, thresh_ang, width=0.22, facecolor="#FEE2E2", edgecolor="none"))
    ax.add_patch(Wedge((0, 0), 1.0, val_ang, 180, width=0.22, facecolor="#059669", edgecolor="none"))

    rad = np.deg2rad(thresh_ang)
    ax.plot([0.74 * np.cos(rad), 1.06 * np.cos(rad)], [0.74 * np.sin(rad), 1.06 * np.sin(rad)], color="#DC2626", linewidth=1.8)
    ax.text(1.15 * np.cos(rad), 1.15 * np.sin(rad), f"{threshold_pct:g}% 红线", ha="center", va="center", fontsize=8.0, color="#DC2626", fontweight="bold")
    ax.text(0, 0.30, f"{value_pct:.2f}%", ha="center", va="center", fontsize=14.5, fontweight="bold", color="#059669")
    ax.text(0, 0.02, title_label, ha="center", va="center", fontsize=8.2, fontweight="bold", color="#0F172A")
    ax.text(0, -0.19, status_label, ha="center", va="center", fontsize=7.8, color="#059669")
    return _save_transparent(fig, out_path)


def plot_pie_chart(
    labels: Sequence[str],
    values: Sequence[float],
    title_label: str,
    out_path: str,
    colors: Optional[Sequence[str]] = None,
    figsize: tuple = (3.80, 2.45),
) -> str:
    """300-DPI transparent executive pie chart (`饼状图`) with percentage legend."""
    configure_cjk_font()
    palette = list(colors or ["#1F5FA8", "#0891B2", "#3B82F6", "#93C5FD", "#CBD5E1"])
    fig = plt.figure(figsize=figsize, dpi=300)
    fig.patch.set_alpha(0.0)

    ax = fig.add_axes([0.02, 0.06, 0.52, 0.80])
    ax.set_aspect("equal")
    ax.patch.set_alpha(0.0)
    ax.pie(
        values,
        startangle=90,
        counterclock=False,
        colors=palette[: len(values)],
        wedgeprops=dict(edgecolor="#FFFFFF", linewidth=1.6),
    )
    if title_label:
        fig.text(0.28, 0.92, title_label, ha="center", va="center", fontsize=9.5, fontweight="bold", color="#1E293B")

    ax_leg = fig.add_axes([0.56, 0.10, 0.42, 0.76])
    ax_leg.axis("off")
    total = sum(values) or 1.0
    step = min(0.22, 0.88 / max(len(labels), 1))
    for i, (lbl, val) in enumerate(zip(labels, values)):
        yy = 0.84 - i * step
        col = palette[i % len(palette)]
        ax_leg.add_patch(FancyBboxPatch((0.02, yy - 0.05), 0.08, 0.10, boxstyle="round,pad=0.01,rounding_size=0.02", facecolor=col, edgecolor="none"))
        ax_leg.text(0.16, yy, f"{lbl}  {val / total * 100.0:.1f}%", va="center", fontsize=8.3, fontweight="bold", color="#334155")
    return _save_transparent(fig, out_path)


def plot_heatmap(
    row_labels: Sequence[str],
    col_labels: Sequence[str],
    matrix: Sequence[Sequence[float]],
    title_label: str,
    out_path: str,
    primary_hex: str = "#1F5FA8",
    low_hex: str = "#F1F5F9",
    value_fmt: str = "{:.1f}",
    figsize: tuple = (5.20, 3.10),
) -> str:
    """300-DPI transparent annotated matrix heatmap (`热力图`) matching slide brand palette."""
    configure_cjk_font()
    arr = np.array(matrix, dtype=float)
    cmap = LinearSegmentedColormap.from_list("boardroom_heat", [low_hex, primary_hex])

    fig, ax = plt.subplots(figsize=figsize, dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    im = ax.imshow(arr, cmap=cmap, aspect="auto")
    ax.set_xticks(np.arange(len(col_labels)))
    ax.set_yticks(np.arange(len(row_labels)))
    ax.set_xticklabels(col_labels, fontsize=8.8, fontweight="bold", color="#1E293B")
    ax.set_yticklabels(row_labels, fontsize=8.8, fontweight="bold", color="#1E293B")
    ax.tick_params(top=False, bottom=False, left=False, right=False)
    for sp in ("top", "right", "bottom", "left"):
        ax.spines[sp].set_visible(False)

    # White gridlines between cells
    ax.set_xticks(np.arange(arr.shape[1] + 1) - 0.5, minor=True)
    ax.set_yticks(np.arange(arr.shape[0] + 1) - 0.5, minor=True)
    ax.grid(which="minor", color="#FFFFFF", linestyle="-", linewidth=2.0)
    ax.tick_params(which="minor", bottom=False, left=False)

    vmin, vmax = float(arr.min()), float(arr.max())
    mid = vmin + (vmax - vmin) * 0.55
    for r_i in range(arr.shape[0]):
        for c_i in range(arr.shape[1]):
            val = arr[r_i, c_i]
            txt_col = "#FFFFFF" if val >= mid and vmax > vmin else "#1E293B"
            ax.text(c_i, r_i, value_fmt.format(val), ha="center", va="center", fontsize=8.6, fontweight="bold", color=txt_col)

    if title_label:
        ax.set_title(title_label, fontsize=10.0, fontweight="bold", color="#1E293B", pad=10)
    cbar = fig.colorbar(im, ax=ax, fraction=0.035, pad=0.03)
    cbar.outline.set_visible(False)
    cbar.ax.tick_params(labelsize=7.8, colors="#64748B")
    fig.tight_layout()
    return _save_transparent(fig, out_path)
