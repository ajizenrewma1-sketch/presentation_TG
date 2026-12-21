"""charts_temp.py — Horizontal ranked bar chart for Temp employees by workday group."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

plt.rcParams["font.family"] = ["Noto Sans Thai", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

NAVY = "#284272"
TEAL = "#18A08C"
CORAL = "#E14D43"
TEXT_DARK = "#1E2F4F"
TEXT_MUTED = "#64748B"
GRID_COLOR = "#E5EBF2"


def make_temp_prod_chart(members: list[dict[str, Any]], avg_val: float, out_path: str | Path) -> Path:
    """Horizontal ranked bar chart of เฉลี่ยอนุมัติ/วัน per Temp employee."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    sorted_m = sorted(members, key=lambda m: m["avg_day"], reverse=False)
    labels = [m["full_name"] for m in sorted_m]
    vals = np.array([m["avg_day"] for m in sorted_m], dtype=float)
    n = len(vals)
    max_idx = n - 1 if n else -1
    colors = [TEAL if i == max_idx else NAVY for i in range(n)]

    fig, ax = plt.subplots(figsize=(9.2, 5.45), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    y = np.arange(n)
    bar_h = 0.62 if n <= 8 else (0.68 if n <= 12 else 0.72)
    bars = ax.barh(y, vals, height=bar_h, color=colors, zorder=3)

    if avg_val > 0:
        ax.axvline(avg_val, color=CORAL, linestyle="--", linewidth=2.0, zorder=4)
        ax.text(
            avg_val, n - 0.35, f"เฉลี่ยกลุ่ม {avg_val:,.0f}",
            ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=CORAL,
            bbox=dict(boxstyle="round,pad=0.18", facecolor="white", edgecolor=CORAL, linewidth=1.1, alpha=0.95),
            zorder=7,
        )

    xmax = max(vals.max(), avg_val, 1.0) * 1.24
    ax.set_xlim(0, xmax)

    fsize = 10.5 if n <= 8 else 9.0
    for i, bar in enumerate(bars):
        w = bar.get_width()
        ax.text(
            w + xmax * 0.015, bar.get_y() + bar.get_height() / 2,
            f"{w:,.0f}",
            ha="left", va="center", fontsize=fsize,
            fontweight="bold", color=TEAL if i == max_idx else TEXT_DARK,
            zorder=6,
            bbox=dict(boxstyle="round,pad=0.12", facecolor="white", edgecolor="none", alpha=0.92),
        )

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=9.2 if n <= 8 else 8.2, fontweight="bold", color=TEXT_DARK)
    ax.set_xlabel("เฉลี่ยอนุมัติต่อวัน (รายการ/วัน)", fontsize=10.5, color=TEXT_MUTED, labelpad=6)
    ax.grid(axis="x", color=GRID_COLOR, linestyle="--", linewidth=0.8, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color(GRID_COLOR)
    ax.tick_params(axis="x", colors=TEXT_MUTED, labelsize=9.5)

    plt.tight_layout(rect=[0, 0, 1, 0.94], pad=0.6)
    fig.savefig(out_path, transparent=True, dpi=220)
    plt.close(fig)
    return out_path


def make_temp_overview_charts(
    group_labels: list[str],
    headcounts: list[int],
    totals: list[float],
    avg_days: list[float],
    out_headcount_png: str | Path,
    out_perf_png: str | Path,
) -> tuple[Path, Path]:
    """Generate two overview charts for the Temp Summary slide."""
    out_headcount_png = Path(out_headcount_png)
    out_perf_png = Path(out_perf_png)
    out_headcount_png.parent.mkdir(parents=True, exist_ok=True)

    palette = ["#9FB8B2", NAVY, TEAL]

    # Chart 1: Donut chart of headcount by group
    fig, ax = plt.subplots(figsize=(6.8, 3.65), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    total_hc = sum(headcounts)
    nonzero = [(lbl, cnt, col) for lbl, cnt, col in zip(group_labels, headcounts, palette) if cnt > 0]
    if nonzero:
        lbls, cnts, cols = zip(*nonzero)
        wedges, _ = ax.pie(
            cnts, colors=cols, startangle=90, counterclock=False,
            wedgeprops=dict(width=0.44, edgecolor="white", linewidth=3.0),
        )
        ax.text(0, 0.08, f"{total_hc}", ha="center", va="center",
                fontsize=28, fontweight="bold", color=TEXT_DARK)
        ax.text(0, -0.22, "คนทั้งหมด", ha="center", va="center",
                fontsize=11, color=TEXT_MUTED)
        legend_labels = [f"{l}: {c} คน ({c/total_hc*100:.0f}%)" for l, c in zip(lbls, cnts)]
        ax.legend(wedges, legend_labels, loc="center left", bbox_to_anchor=(0.98, 0.5),
                  frameon=False, fontsize=10.5)
    ax.axis("equal")
    plt.tight_layout(rect=[0, 0, 0.96, 1])
    fig.savefig(out_headcount_png, transparent=True, dpi=220)
    plt.close(fig)

    # Chart 2: Bar chart of total approved + avg/day line across 3 groups
    fig, ax1 = plt.subplots(figsize=(9.2, 3.65), dpi=220)
    fig.patch.set_alpha(0.0)
    ax1.set_facecolor("none")

    x = np.arange(len(group_labels))
    tot_arr = np.array(totals, dtype=float)
    avg_arr = np.array(avg_days, dtype=float)

    bars = ax1.bar(x, tot_arr, width=0.52, color=palette, zorder=3, label="ยอดอนุมัติรวม")
    ymax = max(tot_arr.max(), 1.0) * 1.72
    ax1.set_ylim(0, ymax)
    for bar, v in zip(bars, tot_arr):
        ax1.text(bar.get_x() + bar.get_width() / 2, v + ymax * 0.025,
                 f"{int(round(v)):,}", ha="center", va="bottom",
                 fontsize=10.5, fontweight="bold", color=TEXT_DARK)

    ax1.set_xticks(x)
    ax1.set_xticklabels(group_labels, fontsize=11, fontweight="bold", color=TEXT_DARK)
    ax1.set_ylabel("ยอดอนุมัติรวม (รายการ)", fontsize=10, color=TEXT_MUTED, labelpad=8)
    ax1.yaxis.set_major_formatter(matplotlib.ticker.StrMethodFormatter("{x:,.0f}"))
    ax1.grid(axis="y", color=GRID_COLOR, linestyle="--", linewidth=0.8, zorder=0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["left"].set_color(GRID_COLOR)
    ax1.spines["bottom"].set_color("#CBD5E1")
    ax1.spines["right"].set_visible(False)
    ax1.tick_params(axis="y", colors=TEXT_MUTED, labelsize=9.5)

    ax2 = ax1.twinx()
    valid_avg = avg_arr[avg_arr > 0]
    if len(valid_avg):
        ax2.plot(x, avg_arr, color=CORAL, linewidth=2.6, marker="o", markersize=8,
                 markerfacecolor="white", markeredgewidth=2.2, label="เฉลี่ย/วัน", zorder=5)
        amin, amax = float(valid_avg.min()), float(valid_avg.max())
        span = max(amax - amin, 200.0)
        ax2.set_ylim(amin - span * 3.4, amax + span * 0.55)
        for xi, av in zip(x, avg_arr):
            if av > 0:
                ax2.text(xi, av + span * 0.16, f"{av:,.0f} /วัน",
                         ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=CORAL,
                         bbox=dict(boxstyle="round,pad=0.18", facecolor="white", edgecolor=CORAL, linewidth=1.0, alpha=0.95))
    ax2.set_ylabel("เฉลี่ยต่อวัน", fontsize=10, color=CORAL, labelpad=8)
    ax2.tick_params(axis="y", colors=CORAL, labelsize=9.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_color(CORAL)
    ax2.spines["left"].set_visible(False)
    ax2.spines["bottom"].set_visible(False)

    plt.tight_layout(rect=[0, 0, 1, 0.96])
    fig.savefig(out_perf_png, transparent=True, dpi=220)
    plt.close(fig)
    return out_headcount_png, out_perf_png
