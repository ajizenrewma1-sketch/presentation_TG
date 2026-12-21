"""charts_teams.py — Clean modern matplotlib charts for Section 4 (Main Team Performance)."""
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
SAGE = "#84A9A1"
AMBER = "#F59E0B"
CORAL = "#E14D43"
TEXT_DARK = "#1E2F4F"
TEXT_MUTED = "#64748B"
GRID_COLOR = "#E5EBF2"


def make_team_prod_chart(members: list[dict[str, Any]], out_path: str | Path) -> Path:
    """Horizontal ranked bar chart of Product/Day per member + team average dashed line."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    sorted_m = sorted(members, key=lambda m: m["prod_day"], reverse=False)
    labels = [m["nickname"] for m in sorted_m]
    vals = np.array([m["prod_day"] for m in sorted_m], dtype=float)
    avg_val = float(vals.mean()) if len(vals) else 0.0
    max_idx = len(vals) - 1 if len(vals) else -1

    colors = [TEAL if i == max_idx else NAVY for i in range(len(vals))]

    fig, ax = plt.subplots(figsize=(8.8, 3.00), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    y = np.arange(len(labels))
    bars = ax.barh(y, vals, height=0.58, color=colors, zorder=3)

    if avg_val > 0:
        ax.axvline(avg_val, color=CORAL, linestyle="--", linewidth=2.0, zorder=4)
        ax.text(avg_val, len(labels) - 0.35, f"เฉลี่ยทีม {avg_val:,.0f}",
                ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=CORAL,
                bbox=dict(boxstyle="round,pad=0.18", facecolor="white", edgecolor=CORAL, linewidth=1.0, alpha=0.95))

    xmax = max(vals.max(), avg_val, 1) * 1.24
    ax.set_xlim(0, xmax)

    for i, bar in enumerate(bars):
        w = bar.get_width()
        ax.text(w + xmax * 0.018, bar.get_y() + bar.get_height() / 2,
                f"{w:,.0f} /วัน",
                ha="left", va="center", fontsize=10.5,
                fontweight="bold", color=TEAL if i == max_idx else TEXT_DARK,
                zorder=6,
                bbox=dict(boxstyle="round,pad=0.14", facecolor="white", edgecolor="none", alpha=0.92))

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=11.5, fontweight="bold", color=TEXT_DARK)
    ax.set_xlabel("รายการต่อวันทำงาน (Product / Day)", fontsize=10, color=TEXT_MUTED, labelpad=6)
    ax.grid(axis="x", color=GRID_COLOR, linestyle="--", linewidth=0.8, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color(GRID_COLOR)
    ax.tick_params(axis="x", colors=TEXT_MUTED, labelsize=9.5)

    plt.tight_layout(rect=[0, 0, 1, 0.94])
    fig.savefig(out_path, transparent=True, dpi=220)
    plt.close(fig)
    return out_path


def make_team_mix_chart(members: list[dict[str, Any]], out_path: str | Path) -> Path:
    """Stacked bar chart showing workload mix per member (MLPR, MNPR, Reconfirm, อื่น ๆ)."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    sorted_m = sorted(members, key=lambda m: m["total"], reverse=True)
    labels = [m["nickname"] for m in sorted_m]
    x = np.arange(len(labels))

    mlpr = np.array([m["mlpr"] for m in sorted_m], dtype=float)
    mnpr = np.array([m["mnpr"] for m in sorted_m], dtype=float)
    reconf = np.array([m["reconfirm"] for m in sorted_m], dtype=float)
    others = np.array([m["others"] for m in sorted_m], dtype=float)
    totals = mlpr + mnpr + reconf + others

    fig, ax = plt.subplots(figsize=(8.8, 3.00), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    w = 0.56
    ax.bar(x, mlpr, width=w, color=NAVY, label="MLPR", zorder=3)
    ax.bar(x, mnpr, bottom=mlpr, width=w, color=TEAL, label="MNPR", zorder=3)
    ax.bar(x, reconf, bottom=mlpr + mnpr, width=w, color=SAGE, label="Reconfirm", zorder=3)
    ax.bar(x, others, bottom=mlpr + mnpr + reconf, width=w, color=AMBER, label="งานอื่น ๆ", zorder=3)

    ymax = max(totals.max(), 1) * 1.24
    ax.set_ylim(0, ymax)
    for i, t in enumerate(totals):
        ax.text(x[i], t + ymax * 0.025, f"{int(round(t)):,}",
                ha="center", va="bottom", fontsize=10, fontweight="bold", color=TEXT_DARK)

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=11, fontweight="bold", color=TEXT_DARK)
    ax.set_ylabel("จำนวนรายการ", fontsize=10, color=TEXT_MUTED, labelpad=8)
    ax.grid(axis="y", color=GRID_COLOR, linestyle="--", linewidth=0.8, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(GRID_COLOR)
    ax.spines["bottom"].set_color("#CBD5E1")
    ax.tick_params(axis="y", colors=TEXT_MUTED, labelsize=9.5)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.13), ncol=4, frameon=False, fontsize=10)

    plt.tight_layout(rect=[0, 0, 1, 0.95])
    fig.savefig(out_path, transparent=True, dpi=220)
    plt.close(fig)
    return out_path
