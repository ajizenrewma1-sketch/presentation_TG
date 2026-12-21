"""slide_09_qc_team.py — Section 9: Performance ทีม QC (from sheet '5_กรอก_ทีม_QC')."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

from slides.slide_03_qc_section import (
    BORDER,
    CORAL,
    CORAL_BG,
    CORAL_BORDER,
    NAVY,
    SAGE_BG,
    TEAL,
    TEAL_BG,
    TEAL_BORDER,
    TEXT_DARK,
    TEXT_MUTED,
    WHITE,
    _add_rect,
    _add_text,
    _apply_header,
)

plt.rcParams["font.family"] = ["Noto Sans Thai", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

SAGE_BAR = RGBColor(0x8C, 0xA8, 0xA2)


def _make_qc_prod_chart(members: list[dict[str, Any]], team_avg: float, out_path: Path) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    rows = sorted(members, key=lambda m: m["prod_day"])
    labels = [m["nickname"] for m in rows]
    vals = np.array([m["prod_day"] for m in rows], dtype=float)
    colors = ["#18A08C" if v >= team_avg else "#284272" for v in vals]

    fig, ax = plt.subplots(figsize=(8.8, 3.05), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    y = np.arange(len(rows))
    ax.barh(y, vals, height=0.58, color=colors, zorder=3)

    xmax = max(vals.max(), team_avg) * 1.24
    ax.set_xlim(0, xmax)
    ax.set_ylim(-0.6, len(rows) - 0.15)

    ax.axvline(team_avg, color="#E14D43", linestyle="--", linewidth=1.6, zorder=4)
    ax.text(
        team_avg, len(rows) - 0.32,
        f"เฉลี่ยทีม {team_avg:,.0f}",
        ha="center", va="bottom", fontsize=9.2, fontweight="bold", color="#E14D43",
        bbox=dict(boxstyle="round,pad=0.22", facecolor="#FFF5F5", edgecolor="#E14D43", linewidth=0.9),
        zorder=6,
    )

    for i, v in enumerate(vals):
        ax.text(
            v + xmax * 0.015, y[i], f"{v:,.0f} /วัน",
            ha="left", va="center", fontsize=10.0, fontweight="bold",
            color=("#18A08C" if v >= team_avg else "#1E2F4F"),
            bbox=dict(boxstyle="round,pad=0.14", facecolor="white", edgecolor="none", alpha=0.88),
            zorder=6,
        )

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=10.5, fontweight="bold", color="#1E2F4F")
    ax.xaxis.set_major_formatter(mticker.StrMethodFormatter("{x:,.0f}"))
    ax.tick_params(axis="x", labelsize=9.2, colors="#475569")
    ax.set_xlabel("รายการที่ตรวจต่อวันทำงาน (Product / Day)", fontsize=9.5, color="#64748B", labelpad=4)
    ax.grid(axis="x", color="#E5EBF2", linestyle="--", linewidth=0.8, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color("#CBD5E1")

    plt.tight_layout(rect=[0, 0, 1, 0.96], pad=0.35)
    fig.savefig(out_path, transparent=True, dpi=220)
    plt.close(fig)
    return out_path


def _make_qc_mix_chart(members: list[dict[str, Any]], out_path: Path) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    rows = sorted(members, key=lambda m: m["total"], reverse=True)
    labels = [m["nickname"] for m in rows]
    t7 = np.array([m["t7"] for m in rows], dtype=float)
    r110 = np.array([m["r1_r10"] for m in rows], dtype=float)
    tot = t7 + r110

    fig, ax = plt.subplots(figsize=(8.8, 3.05), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    x = np.arange(len(rows))
    w = 0.56
    ax.bar(x, t7, width=w, color="#284272", label="ยอด QC T+7", zorder=3)
    ax.bar(x, r110, bottom=t7, width=w, color="#18A08C", label="ยอด QC R1-R10", zorder=3)

    ymax = max(tot.max(), 1.0) * 1.24
    ax.set_ylim(0, ymax)
    for i, tv in enumerate(tot):
        ax.text(x[i], tv + ymax * 0.025, f"{int(round(tv)):,}",
                ha="center", va="bottom", fontsize=9.8, fontweight="bold", color="#1E2F4F", zorder=6)

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=10.5, fontweight="bold", color="#1E2F4F")
    ax.yaxis.set_major_formatter(mticker.StrMethodFormatter("{x:,.0f}"))
    ax.tick_params(axis="y", labelsize=9.2, colors="#475569")
    ax.set_ylabel("จำนวนรายการที่ตรวจ", fontsize=9.5, color="#64748B", labelpad=4)
    ax.grid(axis="y", color="#E5EBF2", linestyle="--", linewidth=0.8, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color("#CBD5E1")
    ax.legend(loc="upper center", bbox_to_anchor=(0.50, 1.13), ncol=2, frameon=False, fontsize=9.8)

    plt.tight_layout(rect=[0, 0, 1, 0.93], pad=0.35)
    fig.savefig(out_path, transparent=True, dpi=220)
    plt.close(fig)
    return out_path


def build_qc_team_slide(
    prs,
    qc_team_data: dict[str, Any],
    tmp_dir: str | Path,
):
    """Build 1 cohesive, executive-ready Performance ทีม QC slide."""
    tmp_dir = Path(tmp_dir)
    tmp_dir.mkdir(parents=True, exist_ok=True)
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    slide = prs.slides.add_slide(blank_layout)

    month_th = qc_team_data["month_th"]
    cur = qc_team_data["current"]
    prev = qc_team_data["previous"]

    tot_t7 = sum(m["t7"] for m in cur)
    tot_r110 = sum(m["r1_r10"] for m in cur)
    tot_all = sum(m["total"] for m in cur)
    tot_days = sum(m["work_days"] for m in cur)
    tot_err = sum(m["found_err"] for m in cur)
    team_avg = (tot_all / tot_days) if tot_days > 0 else 0.0

    prev_all = sum(m["total"] for m in prev) if prev else 0.0
    prev_err = sum(m["found_err"] for m in prev) if prev else 0.0
    d_all = tot_all - prev_all
    d_all_pct = (d_all / prev_all * 100.0) if prev_all > 0 else 0.0
    d_err = tot_err - prev_err
    d_err_pct = (d_err / prev_err * 100.0) if prev_err > 0 else 0.0

    sub_all = (f"{'เพิ่มขึ้น' if d_all >= 0 else 'ลดลง'} {abs(d_all):,.0f} จากเดือนก่อน ({abs(d_all_pct):.1f}%)"
               if prev else "ไม่มีข้อมูลเดือนก่อนหน้า")
    sub_err = (f"{'เพิ่มขึ้น' if d_err >= 0 else 'ลดลง'} {abs(d_err):,.0f} จากเดือนก่อน ({abs(d_err_pct):.1f}%)"
               if prev else "รวมรายการที่ทีม QC ตรวจพบ")

    _apply_header(
        slide,
        badge_text="ส่วนที่ 9  |  Performance ทีม QC",
        title_text=f"Performance ทีม QC — รายงานประจำเดือน{month_th}",
        subtitle_text=f"สมาชิกทีม QC ทั้งหมด {len(cur)} คน  |  ข้อมูลจากชีท 5_กรอก_ทีม_QC",
        footer_text=f"MLPR Monthly Report  |  Performance ทีม QC ({month_th})  |  ยอดตรวจรวม = T+7 + R1-R10",
    )

    # Top 4 KPI Cards (matching locked Section 4 style!)
    kpis = [
        ("ยอดตรวจ QC รวมทั้งหมด", f"{int(round(tot_all)):,}", sub_all, NAVY, RGBColor(0xF8, 0xFA, 0xFC), BORDER),
        ("ยอดงานเฉลี่ยต่อวัน (Product / Day)", f"{team_avg:,.0f}", "รายการต่อวันทำงาน (รวมทั้งทีม)", TEAL, TEAL_BG, TEAL_BORDER),
        ("ยอดที่ตรวจพบข้อผิดพลาด (เจอผิด)", f"{int(round(tot_err)):,}", sub_err, CORAL, CORAL_BG, CORAL_BORDER),
        ("จำนวนพนักงานทีม QC", f"{len(cur)} คน", f"T+7: {int(round(tot_t7)):,}  |  R1-R10: {int(round(tot_r110)):,}", SAGE_BAR, SAGE_BG, BORDER),
    ]
    cw = 4.42
    cgap = 0.30
    for i, (kt, kv, ks, kbar, kbg, kbdr) in enumerate(kpis):
        kx = 0.72 + i * (cw + cgap)
        _add_rect(slide, kx, 2.34, cw, 1.48, fill=kbg, line=kbdr, line_pt=1.2, rounded=True, radius=0.10)
        _add_rect(slide, kx + 0.24, 2.48, cw - 0.48, 0.08, fill=kbar, rounded=True, radius=0.45)
        _add_text(slide, kx + 0.26, 2.66, cw - 0.52, 0.30, kt, size=11.8, bold=True, color=TEXT_MUTED)
        _add_text(slide, kx + 0.26, 2.98, cw - 0.52, 0.48, kv, size=26.0, bold=True, color=kbar)
        _add_text(slide, kx + 0.26, 3.44, cw - 0.52, 0.26, ks, size=10.8, color=TEXT_MUTED)

    # Middle 2 Charts
    chart_y = 4.02
    chart_h = 3.52
    card_w = 9.14
    _add_rect(slide, 0.72, chart_y, card_w, chart_h, fill=WHITE, line=BORDER, line_pt=1.2, rounded=True, radius=0.06)
    _add_rect(slide, 0.96, chart_y + 0.16, 0.11, 0.30, fill=TEAL, rounded=True, radius=0.45)
    _add_text(slide, 1.16, chart_y + 0.12, 8.2, 0.36, "จัดอันดับยอดตรวจต่อวัน (Product / Day)", size=15.0, bold=True, color=NAVY)
    p1 = tmp_dir / "qc_team_prod.png"
    _make_qc_prod_chart(cur, team_avg, p1)
    slide.shapes.add_picture(str(p1), Inches(0.88), Inches(chart_y + 0.48), height=Inches(2.94))

    rx = 10.14
    _add_rect(slide, rx, chart_y, card_w, chart_h, fill=WHITE, line=BORDER, line_pt=1.2, rounded=True, radius=0.06)
    _add_rect(slide, rx + 0.24, chart_y + 0.16, 0.11, 0.30, fill=NAVY, rounded=True, radius=0.45)
    _add_text(slide, rx + 0.44, chart_y + 0.12, 8.2, 0.36, "สัดส่วนปริมาณงานตรวจรายบุคคล (T+7 vs R1-R10)", size=15.0, bold=True, color=NAVY)
    p2 = tmp_dir / "qc_team_mix.png"
    _make_qc_mix_chart(cur, p2)
    slide.shapes.add_picture(str(p2), Inches(rx + 0.16), Inches(chart_y + 0.48), height=Inches(2.94))

    # Bottom Summary Table (clean 9 columns, NO หมายเหตุ, blank วันทำงาน in total row)
    ty = 7.72
    th = 2.86
    _add_rect(slide, 0.72, ty, 18.56, th, fill=WHITE, line=BORDER, line_pt=1.2, rounded=True, radius=0.05)

    cols = [
        (0.98, 1.50, "ชื่อเล่น", PP_ALIGN.LEFT),
        (2.50, 3.60, "ชื่อ-นามสกุล", PP_ALIGN.LEFT),
        (6.15, 1.95, "ยอด QC T+7", PP_ALIGN.RIGHT),
        (8.15, 1.95, "ยอด QC R1-R10", PP_ALIGN.RIGHT),
        (10.15, 2.05, "รวมทั้งหมด", PP_ALIGN.RIGHT),
        (12.25, 1.65, "เจอผิด", PP_ALIGN.CENTER),
        (13.95, 1.45, "วันทำงาน", PP_ALIGN.CENTER),
        (15.45, 1.80, "Prod/Day", PP_ALIGN.CENTER),
        (17.30, 1.72, "% สัดส่วน", PP_ALIGN.CENTER),
    ]
    _add_rect(slide, 0.96, ty + 0.16, 18.08, 0.40, fill=NAVY, rounded=True, radius=0.14)
    for cx, cwid, ctxt, cal in cols:
        _add_text(slide, cx, ty + 0.16, cwid, 0.40, ctxt, size=11.0, bold=True, color=WHITE, align=cal)

    sorted_rows = sorted(cur, key=lambda m: m["prod_day"], reverse=True)
    row_h = 0.355
    for idx, m in enumerate(sorted_rows):
        ry = ty + 0.60 + idx * row_h
        bg_c = WHITE if idx % 2 == 0 else SAGE_BG
        _add_rect(slide, 0.96, ry, 18.08, row_h - 0.02, fill=bg_c, rounded=False)
        vals = [
            (m["nickname"], TEXT_DARK, True),
            (m["full_name"], TEXT_MUTED, False),
            (f"{int(round(m['t7'])):,}", TEXT_DARK, False),
            (f"{int(round(m['r1_r10'])):,}", TEXT_DARK, False),
            (f"{int(round(m['total'])):,}", NAVY, True),
            (f"{int(round(m['found_err'])):,}", CORAL, True),
            (f"{int(round(m['work_days']))}", TEXT_DARK, False),
            (f"{m['prod_day']:,.0f}", TEAL if m["prod_day"] >= team_avg else NAVY, True),
            (f"{m['share_pct']:.2f}%", TEXT_DARK, False),
        ]
        for (cx, cwid, _, cal), (vtxt, vcol, vbold) in zip(cols, vals):
            _add_text(slide, cx, ry, cwid, row_h - 0.02, vtxt, size=10.8, bold=vbold, color=vcol, align=cal)

    # Total / Average row (blank วันทำงาน per locked project rule!)
    tot_ry = ty + 0.60 + len(sorted_rows) * row_h + 0.02
    _add_rect(slide, 0.96, tot_ry, 18.08, 0.38, fill=RGBColor(0xE8, 0xF0, 0xF8), rounded=True, radius=0.14)
    tot_vals = [
        (f"รวม / เฉลี่ย ({len(cur)} คน)", NAVY, True),
        ("", NAVY, False),
        (f"{int(round(tot_t7)):,}", NAVY, True),
        (f"{int(round(tot_r110)):,}", NAVY, True),
        (f"{int(round(tot_all)):,}", NAVY, True),
        (f"{int(round(tot_err)):,}", CORAL, True),
        ("", NAVY, False),  # blank วันทำงาน
        (f"{team_avg:,.0f}", TEAL, True),
        ("100.00%", NAVY, True),
    ]
    for (cx, cwid, _, cal), (vtxt, vcol, vbold) in zip(cols, tot_vals):
        _add_text(slide, cx, tot_ry, cwid, 0.38, vtxt, size=11.0, bold=vbold, color=vcol, align=cal)

    _add_text(slide, 16.2, 10.74, 3.05, 0.34, "QC Team | 1 / 1", size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
    return slide
