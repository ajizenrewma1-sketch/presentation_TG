"""charts_qc.py — Vibrant modern matplotlib charts & custom trend-arrow icons."""
from __future__ import annotations

from pathlib import Path
from typing import Sequence

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Polygon, Rectangle
import numpy as np

plt.rcParams["font.family"] = ["Noto Sans Thai", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

NAVY = "#284272"
NAVY_SOFT = "#4B6A9B"
SAGE = "#9FB8B2"
CORAL = "#E14D43"
TEAL = "#18A08C"
GREEN = "#16A34A"
TEXT_DARK = "#1E2F4F"
TEXT_MUTED = "#64748B"
GRID_COLOR = "#E5EBF2"


def make_trend_icon(direction: str, out_path: str | Path) -> Path:
    """
    Draw a crisp, watermark-free mini bar chart + zigzag trend arrow icon
    inspired by the user's reference style:
      - direction == 'up' (error increased -> RED arrow pointing UP)
      - direction == 'down' (error decreased -> GREEN arrow pointing DOWN)
    """
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    fig, ax = plt.subplots(figsize=(3.0, 2.5), dpi=240)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 8.6)
    ax.axis("off")

    bar_color = "#1F2937"
    if direction == "up":
        # Error increased -> RED upward arrow
        arrow_color = CORAL
        heights = [2.2, 3.3, 4.4, 5.7]
        pts = np.array([[0.8, 3.1], [3.0, 4.9], [4.3, 4.0], [6.6, 6.2], [7.3, 5.5], [8.5, 6.9]])
        # Draw bars first
        for i, h in enumerate(heights):
            ax.add_patch(FancyBboxPatch(
                (1.1 + i * 2.0, 0.9), 1.35, h,
                boxstyle="round,pad=0.04,rounding_size=0.14",
                facecolor=bar_color, edgecolor="none", zorder=1,
            ))
        # Base line
        ax.plot([0.7, 9.2], [0.65, 0.65], color=bar_color, lw=5.5, solid_capstyle="round", zorder=2)
        # White outline behind arrow for crisp separation
        ax.plot(pts[:, 0], pts[:, 1], color="white", lw=11, solid_joinstyle="miter", solid_capstyle="butt", zorder=3)
        ax.plot(pts[:, 0], pts[:, 1], color=arrow_color, lw=7.2, solid_joinstyle="miter", solid_capstyle="butt", zorder=4)
        # Arrowhead pointing up-right
        head = Polygon([[7.3, 7.35], [9.45, 7.95], [8.95, 5.8]], closed=True,
                       facecolor=arrow_color, edgecolor="white", linewidth=2.2, zorder=5)
        ax.add_patch(head)
    else:
        # Error decreased -> GREEN downward arrow
        arrow_color = GREEN
        heights = [5.7, 4.4, 3.3, 2.2]
        pts = np.array([[0.9, 7.0], [3.2, 5.0], [4.3, 5.8], [6.5, 3.7], [7.2, 4.3], [8.45, 2.9]])
        for i, h in enumerate(heights):
            ax.add_patch(FancyBboxPatch(
                (1.1 + i * 2.0, 0.9), 1.35, h,
                boxstyle="round,pad=0.04,rounding_size=0.14",
                facecolor=bar_color, edgecolor="none", zorder=1,
            ))
        ax.plot([0.7, 9.2], [0.65, 0.65], color=bar_color, lw=5.5, solid_capstyle="round", zorder=2)
        ax.plot(pts[:, 0], pts[:, 1], color="white", lw=11, solid_joinstyle="miter", solid_capstyle="butt", zorder=3)
        ax.plot(pts[:, 0], pts[:, 1], color=arrow_color, lw=7.2, solid_joinstyle="miter", solid_capstyle="butt", zorder=4)
        # Arrowhead pointing down-right
        head = Polygon([[8.85, 4.0], [9.45, 1.85], [7.3, 2.45]], closed=True,
                       facecolor=arrow_color, edgecolor="white", linewidth=2.2, zorder=5)
        ax.add_patch(head)

    plt.tight_layout(pad=0.05)
    fig.savefig(out_path, transparent=True, dpi=240)
    plt.close(fig)
    return out_path


def make_daily_chart(
    days: Sequence[int],
    non_tol: Sequence[float],
    tol: Sequence[float],
    accuracy: Sequence[float],
    out_path: str | Path,
    topic_code: str,
) -> Path:
    """
    Create daily chart showing:
      - Value label on EVERY non-tolerable bar (and non-zero tolerable bar)
      - % label on EVERY accuracy line point (kept clearly above the bars)
    """
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    x = np.arange(len(days))
    nt = np.array(non_tol, dtype=float)
    tl = np.array(tol, dtype=float)
    acc = np.array(accuracy, dtype=float) * 100.0

    peak_idx = int(np.argmax(nt)) if len(nt) and nt.max() > 0 else -1
    bar_colors = [CORAL if i == peak_idx else NAVY for i in range(len(nt))]

    fig, ax1 = plt.subplots(figsize=(17.2, 5.95), dpi=220)
    fig.patch.set_alpha(0.0)
    ax1.set_facecolor("none")

    bar_max = max(nt.max(), tl.max(), 1.0)
    # Give extra headroom so bars sit comfortably in bottom 58% and line floats above!
    ax1.set_ylim(0, bar_max * 2.38)

    has_tol = tl.max() > 0
    if has_tol:
        b_nt = ax1.bar(x - 0.16, nt, width=0.52, color=bar_colors, label="ยอดผิดไม่อนุโลม", zorder=3)
        b_tl = ax1.bar(x + 0.24, tl, width=0.30, color=SAGE, alpha=0.92, label="ยอดผิดอนุโลม", zorder=2)
    else:
        b_nt = ax1.bar(x, nt, width=0.62, color=bar_colors, label="ยอดผิดไม่อนุโลม", zorder=3)
        b_tl = []

    # Label EVERY non-tolerable bar
    for i, bar in enumerate(b_nt):
        val = int(round(nt[i]))
        lbl_color = CORAL if i == peak_idx else TEXT_DARK
        ax1.text(
            bar.get_x() + bar.get_width() / 2,
            nt[i] + bar_max * 0.032,
            f"{val:,}",
            ha="center", va="bottom",
            fontsize=7.8 if val >= 100 else 8.2,
            fontweight="bold", color=lbl_color, zorder=5,
        )

    # Label non-zero tolerable bars cleanly (small muted font)
    if has_tol:
        for i, bar in enumerate(b_tl):
            val = int(round(tl[i]))
            if val > 0:
                ax1.text(
                    bar.get_x() + bar.get_width() / 2,
                    tl[i] + bar_max * 0.024,
                    f"{val:,}",
                    ha="center", va="bottom",
                    fontsize=6.3, color="#526D68", zorder=4,
                )

    ax1.set_xticks(x)
    ax1.set_xticklabels([str(d) for d in days], fontsize=10, fontweight="bold", color=TEXT_DARK)
    ax1.set_xlabel("วันที่", fontsize=11, color=TEXT_MUTED, labelpad=6)
    ax1.set_ylabel("จำนวนรายการผิด (รายการ)", fontsize=11, color=TEXT_DARK, labelpad=10)
    ax1.grid(axis="y", color=GRID_COLOR, linestyle="--", linewidth=0.8, zorder=0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["left"].set_color(GRID_COLOR)
    ax1.spines["bottom"].set_color("#CBD5E1")
    ax1.spines["right"].set_visible(False)
    ax1.tick_params(axis="y", colors=TEXT_MUTED, labelsize=9.5)

    # Secondary axis: % accuracy floating strictly in upper half of chart
    ax2 = ax1.twinx()
    valid_acc = acc[acc > 0]
    if len(valid_acc):
        a_min = float(valid_acc.min())
        a_max = float(valid_acc.max())
        span = max(a_max - a_min, 0.25)
        # Map min accuracy to ~62% of plot height so line never collides with bar labels
        y_top = a_max + span * 0.55
        y_bot = a_min - span * 2.55
        ax2.set_ylim(y_bot, y_top)

        ax2.plot(x, acc, color=TEAL, linewidth=2.6, marker="o", markersize=5.2,
                 markerfacecolor="white", markeredgewidth=2.0,
                 label="% ความถูกต้องรายวัน", zorder=6)

        # Label EVERY point on the accuracy line (alternate above/below gently to prevent crowding)
        for i, val in enumerate(acc):
            if val <= 0:
                continue
            is_up = (i % 2 == 0)
            y_off = span * (0.14 if is_up else -0.17)
            va = "bottom" if is_up else "top"
            ax2.text(
                x[i], val + y_off,
                f"{val:.2f}",
                ha="center", va=va,
                fontsize=6.4, fontweight="bold", color="#0F766E",
                zorder=7,
            )

    ax2.set_ylabel("% ความถูกต้อง", fontsize=11, color=TEAL, labelpad=10)
    ax2.tick_params(axis="y", colors=TEAL, labelsize=9.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_color(TEAL)
    ax2.spines["left"].set_visible(False)
    ax2.spines["bottom"].set_visible(False)

    # Legend
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    from matplotlib.patches import Patch
    handles = h1 + h2 + ([Patch(facecolor=CORAL, label=f"วันสูงสุด (วันที่ {days[peak_idx]})")] if peak_idx >= 0 else [])
    ax1.legend(
        handles=handles, loc="upper center", bbox_to_anchor=(0.5, 1.12),
        ncol=len(handles), frameon=False, fontsize=10.5,
    )

    plt.tight_layout(rect=[0, 0, 1, 0.96])
    fig.savefig(out_path, transparent=True, dpi=220)
    plt.close(fig)
    return out_path


def make_3month_chart(
    month_labels: Sequence[str],
    non_tol_totals: Sequence[float],
    tol_totals: Sequence[float],
    acc_avgs: Sequence[float],
    out_path: str | Path,
) -> Path:
    """Create 3-month comparison grouped bar chart + accuracy trend line."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    x = np.arange(len(month_labels))
    nt = np.array(non_tol_totals, dtype=float)
    tl = np.array(tol_totals, dtype=float)
    acc = np.array(acc_avgs, dtype=float) * 100.0

    fig, ax1 = plt.subplots(figsize=(10.2, 6.2), dpi=220)
    fig.patch.set_alpha(0.0)
    ax1.set_facecolor("none")

    w = 0.34
    b1 = ax1.bar(x - w / 2, nt, width=w, color=NAVY, label="ยอดผิดไม่อนุโลม", zorder=3)
    b2 = ax1.bar(x + w / 2, tl, width=w, color=SAGE, label="ยอดผิดอนุโลม", zorder=3)

    ymax = max(nt.max(), tl.max(), 1) * 1.32
    ax1.set_ylim(0, ymax)
    for bar in b1:
        val = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, val + ymax * 0.02,
                 f"{int(round(val)):,}", ha="center", va="bottom",
                 fontsize=11.5, fontweight="bold", color=NAVY)
    for bar in b2:
        val = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, val + ymax * 0.02,
                 f"{int(round(val)):,}", ha="center", va="bottom",
                 fontsize=11, fontweight="bold", color="#5B736E")

    ax1.set_xticks(x)
    ax1.set_xticklabels(month_labels, fontsize=12, fontweight="bold", color=TEXT_DARK)
    ax1.set_ylabel("จำนวนรายการผิด (รายการ)", fontsize=11.5, color=TEXT_DARK, labelpad=10)
    ax1.grid(axis="y", color=GRID_COLOR, linestyle="--", linewidth=0.8, zorder=0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["left"].set_color(GRID_COLOR)
    ax1.spines["bottom"].set_color("#CBD5E1")
    ax1.spines["right"].set_visible(False)
    ax1.tick_params(axis="y", colors=TEXT_MUTED, labelsize=10.5)

    ax2 = ax1.twinx()
    valid_acc = acc[acc > 0]
    if len(valid_acc):
        ax2.plot(x, acc, color=TEAL, linewidth=3.2, marker="o", markersize=9.5,
                 markerfacecolor="white", markeredgewidth=2.6,
                 label="% ความถูกต้องเฉลี่ย", zorder=4)
        min_a = max(0.0, np.floor(valid_acc.min() * 10) / 10 - 0.3)
        ax2.set_ylim(min_a, 100.28)
        for i, val in enumerate(acc):
            if val > 0:
                ax2.text(x[i], val + (100.28 - min_a) * 0.06,
                         f"{val:.2f}%", ha="center", va="bottom",
                         fontsize=11, fontweight="bold", color=TEAL,
                         bbox=dict(boxstyle="round,pad=0.26", facecolor="white", edgecolor=TEAL, linewidth=1.4, alpha=0.95))

    ax2.set_ylabel("% ความถูกต้อง", fontsize=11.5, color=TEAL, labelpad=10)
    ax2.tick_params(axis="y", colors=TEAL, labelsize=10.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_color(TEAL)
    ax2.spines["left"].set_visible(False)
    ax2.spines["bottom"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper center", bbox_to_anchor=(0.5, 1.12),
               ncol=3, frameon=False, fontsize=11)

    plt.tight_layout(rect=[0, 0, 1, 0.96])
    fig.savefig(out_path, transparent=True, dpi=220)
    plt.close(fig)
    return out_path
