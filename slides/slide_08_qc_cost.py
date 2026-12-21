"""slide_08_qc_cost.py — Section 8: QC / SLA Cost & Savings Trend slide matching exact user reference layout."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.patches import FancyBboxPatch
import numpy as np
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

from slides.slide_03_qc_section import WHITE, _add_rect, _add_text, _clear_shadow

plt.rcParams["font.family"] = ["Noto Sans Thai", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

SIDEBAR_TEAL = RGBColor(0x21, 0x76, 0x82)
TITLE_DARK = RGBColor(0x1E, 0x29, 0x3B)


def _pchip_interpolate(x: np.ndarray, y: np.ndarray, n_sub: int = 28) -> tuple[np.ndarray, np.ndarray]:
    """Smooth shape-preserving cubic Hermite interpolation (never overshoots below zero)."""
    x = np.asarray(x, dtype=float)
    y = np.asarray(y, dtype=float)
    n = len(x)
    if n < 2:
        return x, y
    if n == 2:
        xs = np.linspace(x[0], x[1], n_sub)
        ys = np.interp(xs, x, y)
        return xs, ys

    h = np.diff(x)
    delta = np.diff(y) / h
    d = np.zeros(n)
    for k in range(1, n - 1):
        if delta[k - 1] * delta[k] > 0:
            w1 = 2 * h[k] + h[k - 1]
            w2 = h[k] + 2 * h[k - 1]
            d[k] = (w1 + w2) / (w1 / delta[k - 1] + w2 / delta[k])
    # Endpoint slopes
    d0 = ((2 * h[0] + h[1]) * delta[0] - h[0] * delta[1]) / (h[0] + h[1])
    if np.sign(d0) != np.sign(delta[0]):
        d0 = 0.0
    elif abs(d0) > 3 * abs(delta[0]):
        d0 = 3 * delta[0]
    dn = ((2 * h[-1] + h[-2]) * delta[-1] - h[-1] * delta[-2]) / (h[-1] + h[-2])
    if np.sign(dn) != np.sign(delta[-1]):
        dn = 0.0
    elif abs(dn) > 3 * abs(delta[-1]):
        dn = 3 * delta[-1]
    d[0], d[-1] = d0, dn

    xs_all, ys_all = [], []
    for k in range(n - 1):
        t = np.linspace(0.0, 1.0, n_sub, endpoint=(k == n - 2))
        h00 = 2 * t**3 - 3 * t**2 + 1
        h10 = t**3 - 2 * t**2 + t
        h01 = -2 * t**3 + 3 * t**2
        h11 = t**3 - t**2
        xs_all.append(x[k] + t * h[k])
        ys_all.append(h00 * y[k] + h10 * h[k] * d[k] + h01 * y[k + 1] + h11 * h[k] * d[k + 1])

    xs = np.concatenate(xs_all)
    ys = np.maximum(np.concatenate(ys_all), 0.0)
    return xs, ys


def _make_combo_chart(
    prev_year: str,
    prev_val: float,
    month_labels: list[str],
    month_vals: list[float],
    bar_color: str,
    line_color: str,
    pill_bg: str,
    legend_bar: str,
    legend_line: str,
    y_max: float,
    y_step: float,
    out_path: Path,
) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    n_m = len(month_labels)
    x_all = np.arange(n_m + 1, dtype=float)
    x_lbls = [prev_year] + month_labels

    fig, ax = plt.subplots(figsize=(14.4, 2.72), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("white")

    # Rounded top bar for previous year (x=0)
    bar_w = 0.62
    if prev_val > 0:
        bar_patch = FancyBboxPatch(
            (-bar_w / 2, 0),
            bar_w,
            prev_val,
            boxstyle=f"round,pad=0,rounding_size={0.07}",
            mutation_aspect=y_max / (n_m + 1) * 0.25,
            facecolor=bar_color,
            edgecolor="none",
            zorder=3,
        )
        # Simpler crisp rounded rectangle via rectangle + clipping or standard bar with FancyBboxPatch
        ax.bar([0], [prev_val], width=bar_w, color=bar_color, edgecolor="none", zorder=3)
    ax.text(
        0, prev_val + y_max * 0.045, f"{int(round(prev_val)):,}",
        ha="center", va="bottom", fontsize=9.8, fontweight="bold", color=line_color, zorder=6,
    )

    # Smooth spline line + subtle vertical gradient fill for current year months
    xm = np.arange(1, n_m + 1, dtype=float)
    ym = np.array(month_vals, dtype=float)
    xs, ys = _pchip_interpolate(xm, ym, n_sub=28)

    # Soft gradient fill under curve using stacked translucent polygons
    for frac, alpha in [(1.0, 0.04), (0.66, 0.05), (0.33, 0.06)]:
        ax.fill_between(xs, ys * (1.0 - frac), ys, color=line_color, alpha=alpha, linewidth=0, zorder=2)

    ax.plot(xs, ys, color=line_color, linewidth=2.4, zorder=4)
    ax.scatter(xm, ym, s=56, color=line_color, edgecolor="white", linewidth=1.2, zorder=5)

    # Solid colored pill labels above each dot
    for xi, yi in zip(xm, ym):
        ax.text(
            xi, yi + y_max * 0.085, f"{int(round(yi)):,}",
            ha="center", va="bottom", fontsize=8.8, fontweight="bold", color="white",
            bbox=dict(boxstyle="round,pad=0.28,rounding_size=0.22", facecolor=pill_bg, edgecolor="none"),
            zorder=7,
        )

    ax.set_xlim(-0.62, n_m + 0.55)
    ax.set_ylim(0, y_max)
    ax.set_xticks(x_all)
    ax.set_xticklabels(x_lbls, fontsize=9.8, color="#475569")
    yticks = np.arange(0, y_max + 0.1, y_step)
    ax.set_yticks(yticks)
    ax.yaxis.set_major_formatter(mticker.StrMethodFormatter("{x:,.0f}"))
    ax.tick_params(axis="y", labelsize=9.2, colors="#475569", length=0)
    ax.tick_params(axis="x", length=0, pad=6)

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.spines["bottom"].set_color("#CBD5E1")
    ax.spines["bottom"].set_linewidth(1.0)
    ax.grid(False)

    # Legend centered at bottom matching reference image
    h_bar = plt.Line2D([0], [0], marker="s", color="w", label=legend_bar,
                       markerfacecolor=bar_color, markersize=10.5)
    h_line = plt.Line2D([0], [0], marker="s", color="w", label=legend_line,
                        markerfacecolor="white", markeredgecolor=line_color, markeredgewidth=2.0, markersize=10.0)
    ax.legend(
        handles=[h_bar, h_line],
        loc="upper center", bbox_to_anchor=(0.50, -0.18),
        ncol=2, frameon=False, fontsize=9.2, handletextpad=0.5, columnspacing=1.8,
    )

    plt.subplots_adjust(left=0.068, right=0.985, top=0.91, bottom=0.25)
    fig.savefig(out_path, transparent=False, facecolor="white", dpi=220)
    plt.close(fig)
    return out_path


def _nice_ylim(vals: list[float], baseline: float) -> tuple[float, float]:
    mx = max([baseline] + list(vals), default=100.0)
    if mx <= 1500:
        return 2000.0 if mx < 1600 else 4000.0, 500.0
    if mx <= 4000:
        return 4000.0, 500.0
    if mx <= 40000:
        return 40000.0, 5000.0
    if mx <= 1500000:
        return 1400000.0, 200000.0
    step = 10 ** int(np.floor(np.log10(mx))) / 2
    ymax = np.ceil(mx * 1.2 / step) * step
    return float(ymax), float(step)


def build_qc_cost_slide(
    prs,
    cost_data: dict[str, Any],
    tmp_dir: str | Path,
):
    """Append the exact 1-slide QC / SLA Cost & Savings layout matching user reference image."""
    tmp_dir = Path(tmp_dir)
    tmp_dir.mkdir(parents=True, exist_ok=True)
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    slide = prs.slides.add_slide(blank_layout)

    # White slide canvas background
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = WHITE

    # Left Teal Sidebar (exact ~25% width matching reference image)
    sidebar_w = 5.00
    _add_rect(slide, 0.0, 0.0, sidebar_w, 11.25, fill=SIDEBAR_TEAL, rounded=False)

    _add_text(slide, 0.36, 4.48, 4.35, 0.85, "มูลค่าที่ตรวจสอบได้",
              size=32.0, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    for idx, sub in enumerate(["-> Member", "-> Non-Member", "-> Illegal"]):
        _add_text(slide, 0.36, 5.42 + idx * 0.56, 4.35, 0.50, sub,
                  size=22.0, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

    # Right area: 3 stacked chart sections
    prev_yr = cost_data["prev_year"]
    curr_yr = cost_data["curr_year"]
    base = cost_data["baseline"]
    months = cost_data["months"]
    m_labels = [m["label"] for m in months]

    specs = [
        (
            "1. T+7 (Save เงินที่บริษัทต้องชดเชย)",
            base["t7"], [m["t7"] for m in months],
            "#F59EAD", "#E11D48", "#E11D48",
            f"Avg. {prev_yr} (T+7 Save)", f"(T+7) {curr_yr}",
            "t7",
        ),
        (
            "2. R1-R7 (บริษัทได้ค่าบริหาร Txn เพิ่ม)",
            base["r1_r7"], [m["r1_r7"] for m in months],
            "#6EE7B7", "#059669", "#059669",
            f"Avg. {prev_yr} (R1-R7 Txn)", f"(R1-R7) {curr_yr}",
            "r1r7",
        ),
        (
            "3. Save เงินที่บริษัทถูกปรับ SLA (ร้องเรียนการให้บริการ M-Flow)",
            base["sla"], [m["sla"] for m in months],
            "#93C5FD", "#2563EB", "#2563EB",
            f"Avg. {prev_yr} (SLA Save)", f"ค่าปรับ SLA {curr_yr}",
            "sla",
        ),
    ]

    rx = sidebar_w + 0.28
    chart_w = 20.0 - rx - 0.20
    section_tops = [0.22, 3.88, 7.54]

    for (title, bval, mvals, bar_col, line_col, pill_col, leg_b, leg_l, key), sy in zip(specs, section_tops):
        # Bullet dot + title
        dot = slide.shapes.add_shape(9, Inches(rx), Inches(sy + 0.08), Inches(0.16), Inches(0.16))  # OVAL
        dot.fill.solid()
        dot.fill.fore_color.rgb = RGBColor.from_string(line_col.lstrip("#"))
        dot.line.fill.background()
        _clear_shadow(dot)

        _add_text(slide, rx + 0.26, sy - 0.02, 13.5, 0.36, title,
                  size=15.0, bold=True, color=TITLE_DARK, align=PP_ALIGN.LEFT)

        ymax, ystep = _nice_ylim(mvals, bval)
        png_path = tmp_dir / f"cost_{key}.png"
        _make_combo_chart(
            prev_year=prev_yr,
            prev_val=bval,
            month_labels=m_labels,
            month_vals=mvals,
            bar_color=bar_col,
            line_color=line_col,
            pill_bg=pill_col,
            legend_bar=leg_b,
            legend_line=leg_l,
            y_max=ymax,
            y_step=ystep,
            out_path=png_path,
        )
        slide.shapes.add_picture(str(png_path), Inches(rx), Inches(sy + 0.42), width=Inches(chart_w))

        # Subtle divider line between sections (except after section 3)
        if key != "sla":
            _add_rect(slide, rx, sy + 3.44, chart_w, 0.015, fill=RGBColor(0xE2, 0xE8, 0xF0), rounded=False)

    return slide
