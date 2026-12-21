"""slide_06_tg_ranking.py — Section 6 Part 2: TG Team Ranking by Product / Day (no weights, no '#' symbols)."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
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
    _add_circle,
    _add_rect,
    _add_text,
    _apply_header,
)

plt.rcParams["font.family"] = ["Noto Sans Thai", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

GOLD = RGBColor(0xD9, 0x9B, 0x06)
GOLD_BG = RGBColor(0xFF, 0xFA, 0xEB)
GOLD_BORDER = RGBColor(0xF6, 0xD5, 0x7A)
SILVER = RGBColor(0x64, 0x74, 0x8B)
SILVER_BG = RGBColor(0xF4, 0xF6, 0xF9)
BRONZE = RGBColor(0xB4, 0x67, 0x2F)
BRONZE_BG = RGBColor(0xFD, 0xF3, 0xEC)
BRONZE_BORDER = RGBColor(0xEB, 0xC6, 0xAC)

TEAM_COLORS = {
    "ทีม 1": RGBColor(0x28, 0x42, 0x72),
    "ทีม 2": RGBColor(0x18, 0xA0, 0x8C),
    "ทีม 3": RGBColor(0xD9, 0x77, 0x06),
    "ทีม 4": RGBColor(0x7C, 0x3A, 0xED),
    "ทีม 5": RGBColor(0x02, 0x84, 0xC7),
}


def rank_tg_members(teams_data: dict[str, Any]) -> dict[str, Any]:
    """Flatten all TG teams and rank strictly by prod_day descending (tie-break: total desc, qc_err asc)."""
    all_members: list[dict[str, Any]] = []
    for t in teams_data["teams"]:
        for m in teams_data["current"].get(t, []):
            row = dict(m)
            row["team"] = t
            all_members.append(row)

    all_members.sort(key=lambda r: (r["prod_day"], r["total"], -r["qc_err"]), reverse=True)
    for idx, r in enumerate(all_members, start=1):
        r["rank"] = idx

    total_work = sum(r["total"] for r in all_members)
    total_days = sum(r["work_days"] for r in all_members)
    dept_avg = (total_work / total_days) if total_days > 0 else 0.0
    total_qc_err = sum(r["qc_err"] for r in all_members)
    total_qc_tol = sum(r["qc_tol"] for r in all_members)

    return {
        "ranked": all_members,
        "count": len(all_members),
        "team_count": len(teams_data["teams"]),
        "total_work": total_work,
        "total_days": total_days,
        "dept_avg": dept_avg,
        "total_qc_err": total_qc_err,
        "total_qc_tol": total_qc_tol,
    }


def _make_tg_top10_chart(top10: list[dict[str, Any]], dept_avg: float, out_path: Path) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    rows = list(reversed(top10))
    labels = [f"{r['rank']}. {r['nickname']} ({r['team']})" for r in rows]
    vals = np.array([r["prod_day"] for r in rows], dtype=float)

    bar_colors = []
    for r in rows:
        if r["rank"] == 1:
            bar_colors.append("#D99B06")
        elif r["rank"] == 2:
            bar_colors.append("#64748B")
        elif r["rank"] == 3:
            bar_colors.append("#B4672F")
        elif r["prod_day"] >= dept_avg:
            bar_colors.append("#18A08C")
        else:
            bar_colors.append("#284272")

    fig, ax = plt.subplots(figsize=(9.62, 5.95), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    y = np.arange(len(rows))
    h = 0.70
    ax.barh(y, vals, height=h, color=bar_colors, zorder=3)

    xmax = max(vals.max(), dept_avg) * 1.18
    ax.set_xlim(0, xmax)
    ax.set_ylim(-0.62, len(rows) - 0.10)

    # Dashed department average reference line
    ax.axvline(dept_avg, color="#E14D43", linestyle="--", linewidth=1.7, zorder=4)
    ax.text(
        dept_avg, len(rows) - 0.30,
        f"เฉลี่ยรวม {dept_avg:,.0f} /วัน",
        ha="center", va="bottom", fontsize=10.2, fontweight="bold", color="#E14D43",
        bbox=dict(boxstyle="round,pad=0.25", facecolor="#FFF5F5", edgecolor="#E14D43", linewidth=1.0),
        zorder=6,
    )

    for i, (r, v) in enumerate(zip(rows, vals)):
        ax.text(
            v + xmax * 0.014, y[i], f"{v:,.0f} /วัน",
            ha="left", va="center", fontsize=11.4, fontweight="bold",
            color=("#B4672F" if r["rank"] == 3 else "#1E2F4F"),
            bbox=dict(boxstyle="round,pad=0.14", facecolor="white", edgecolor="none", alpha=0.85),
            zorder=6,
        )

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=11.2, fontweight="bold", color="#1E2F4F")
    ax.tick_params(axis="x", labelsize=10.5, colors="#475569")
    ax.tick_params(axis="y", pad=6)
    ax.set_xlabel("ยอดการทำงานเฉลี่ยต่อวัน (Product / Day)", fontsize=11.2, fontweight="bold", color="#475569", labelpad=6)
    ax.grid(axis="x", color="#E5EBF2", linestyle="--", linewidth=0.9, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color("#CBD5E1")

    plt.tight_layout(rect=[0.0, 0.0, 0.995, 0.97], pad=0.35)
    fig.savefig(out_path, transparent=True, dpi=220)
    plt.close(fig)
    return out_path


def _add_tg_detail_page(
    prs,
    badge_text: str,
    title_text: str,
    subtitle_text: str,
    footer_text: str,
    page_tag: str,
    rows_list: list[dict[str, Any]],
    dept_avg: float,
):
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    slide = prs.slides.add_slide(blank_layout)
    _apply_header(slide, badge_text, title_text, subtitle_text, footer_text=footer_text)

    # Outer white card
    _add_rect(slide, 0.72, 2.34, 18.56, 8.20, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.04)

    # Header strip
    _add_rect(slide, 1.00, 2.54, 18.00, 0.52, fill=NAVY, rounded=True, radius=0.18)
    hdr_cols = [
        (1.06, 0.90, "อันดับ", PP_ALIGN.CENTER),
        (2.04, 3.60, "ชื่อเล่น — ชื่อ-นามสกุล", PP_ALIGN.LEFT),
        (5.70, 1.25, "ทีม", PP_ALIGN.CENTER),
        (7.00, 1.55, "MLPR", PP_ALIGN.RIGHT),
        (8.60, 1.55, "MNPR", PP_ALIGN.RIGHT),
        (10.22, 1.65, "ยอดงานรวม", PP_ALIGN.RIGHT),
        (11.96, 1.25, "วันทำงาน", PP_ALIGN.CENTER),
        (13.28, 2.20, "เฉลี่ย/วัน (Product/Day)", PP_ALIGN.CENTER),
        (15.60, 1.60, "QC ไม่อนุโลม", PP_ALIGN.CENTER),
        (17.26, 1.58, "QC อนุโลม", PP_ALIGN.CENTER),
    ]
    for cx, cw, ctxt, calign in hdr_cols:
        _add_text(slide, cx, 2.54, cw, 0.52, ctxt, size=11.0, bold=True, color=WHITE, align=calign)

    n = len(rows_list)
    row_gap = 0.06
    avail_h = 7.20
    row_h = min(0.62, (avail_h - row_gap * max(n - 1, 0)) / max(n, 1))
    start_y = 3.16

    for idx, item in enumerate(rows_list):
        ry = start_y + idx * (row_h + row_gap)
        rk = item["rank"]
        if rk == 1:
            r_bg, r_bdr, medal_col, avg_bg, avg_col = GOLD_BG, GOLD_BORDER, GOLD, GOLD, WHITE
        elif rk == 2:
            r_bg, r_bdr, medal_col, avg_bg, avg_col = SILVER_BG, BORDER, SILVER, NAVY, WHITE
        elif rk == 3:
            r_bg, r_bdr, medal_col, avg_bg, avg_col = BRONZE_BG, BRONZE_BORDER, BRONZE, BRONZE, WHITE
        else:
            r_bg = WHITE if idx % 2 == 0 else SAGE_BG
            r_bdr = BORDER
            medal_col = NAVY
            if item["prod_day"] >= dept_avg:
                avg_bg, avg_col = TEAL_BG, TEAL
            else:
                avg_bg, avg_col = RGBColor(0xF1, 0xF5, 0xF9), NAVY

        _add_rect(slide, 1.00, ry, 18.00, row_h, fill=r_bg, line=r_bdr, line_pt=0.95, rounded=True, radius=0.14)

        # Rank circle/pill (NO '#')
        pill_h = min(0.42, row_h - 0.14)
        pill_w = 0.46 if rk < 10 else 0.52
        pill_x = 1.51 - pill_w / 2
        _add_rect(slide, pill_x, ry + (row_h - pill_h) / 2, pill_w, pill_h, fill=medal_col, rounded=True, radius=0.50)
        _add_text(slide, pill_x, ry + (row_h - pill_h) / 2, pill_w, pill_h, f"{rk}",
                  size=12.0, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        # Name (nickname bold + full_name)
        disp_name = f"{item['nickname']}  —  {item['full_name']}" if item.get("full_name") else item["nickname"]
        _add_text(slide, 2.04, ry, 3.60, row_h, disp_name,
                  size=12.0, bold=(rk <= 3), color=TEXT_DARK)

        # Team pill
        t_col = TEAM_COLORS.get(item["team"], NAVY)
        tp_w, tp_h = 0.96, min(0.36, row_h - 0.20)
        tp_x = 5.70 + (1.25 - tp_w) / 2
        _add_rect(slide, tp_x, ry + (row_h - tp_h) / 2, tp_w, tp_h, fill=t_col, rounded=True, radius=0.45)
        _add_text(slide, tp_x, ry + (row_h - tp_h) / 2, tp_w, tp_h, item["team"],
                  size=10.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        # Numeric columns
        _add_text(slide, 7.00, ry, 1.55, row_h, f"{int(round(item['mlpr'])):,}",
                  size=11.8, color=TEXT_DARK, align=PP_ALIGN.RIGHT)
        _add_text(slide, 8.60, ry, 1.55, row_h, f"{int(round(item['mnpr'])):,}",
                  size=11.8, color=TEXT_DARK, align=PP_ALIGN.RIGHT)
        _add_text(slide, 10.22, ry, 1.65, row_h, f"{int(round(item['total'])):,}",
                  size=12.2, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
        _add_text(slide, 11.96, ry, 1.25, row_h, f"{int(round(item['work_days']))} วัน",
                  size=11.8, color=TEXT_DARK, align=PP_ALIGN.CENTER)

        # Highlighted Product/Day pill
        ap_w, ap_h = 1.72, min(0.40, row_h - 0.16)
        ap_x = 13.28 + (2.20 - ap_w) / 2
        _add_rect(slide, ap_x, ry + (row_h - ap_h) / 2, ap_w, ap_h, fill=avg_bg, rounded=True, radius=0.45)
        _add_text(slide, ap_x, ry + (row_h - ap_h) / 2, ap_w, ap_h, f"{item['prod_day']:,.0f} /วัน",
                  size=12.2, bold=True, color=avg_col, align=PP_ALIGN.CENTER)

        # QC errors
        qc_err = int(round(item["qc_err"]))
        qc_tol = int(round(item["qc_tol"]))
        _add_text(slide, 15.60, ry, 1.60, row_h, f"{qc_err:,} รายการ",
                  size=11.5, bold=(qc_err > 0), color=(CORAL if qc_err > 0 else TEAL), align=PP_ALIGN.CENTER)
        _add_text(slide, 17.26, ry, 1.58, row_h, f"{qc_tol:,} รายการ",
                  size=11.5, color=TEXT_MUTED, align=PP_ALIGN.CENTER)

    _add_text(slide, 16.2, 10.74, 3.05, 0.34, page_tag, size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
    return slide


def build_tg_ranking_slides(
    prs,
    teams_data: dict[str, Any],
    tmp_dir: str | Path,
) -> list:
    """Append 3 spacious TG ranking slides: Top 3 + Top 10 chart, Rank 1–11, and Rank 12–22."""
    tmp_dir = Path(tmp_dir)
    tmp_dir.mkdir(parents=True, exist_ok=True)
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]

    month_th = teams_data["month_th"]
    res = rank_tg_members(teams_data)
    ranked = res["ranked"]
    dept_avg = res["dept_avg"]

    chunk_size = 11
    chunks = [ranked[i:i + chunk_size] for i in range(0, len(ranked), chunk_size)]
    total_pages = 1 + len(chunks)

    # ------------------------------------------------------------------
    # SLIDE 1: KPI Strip + Top 3 Podium + Top 10 Horizontal Bar Chart
    # ------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank_layout)
    _apply_header(
        s1,
        badge_text="ส่วนที่ 6  |  จัดอันดับทีม TG (Top 10)",
        title_text=f"จัดอันดับพนักงานทีม TG — รายงานประจำเดือน{month_th}",
        subtitle_text=f"เรียงตามยอดการทำงานเฉลี่ยต่อวัน (Product / Day)  |  รวมทั้งหมด {res['count']} คน จาก {res['team_count']} ทีม (ไม่ใช้น้ำหนักคะแนน)",
        footer_text=f"MLPR Monthly Report  |  เกณฑ์จัดอันดับ: เรียงตามยอดการทำงานเฉลี่ยต่อวัน (Product / Day) จากมากไปน้อย  |  ค่าเฉลี่ยรวมทั้งแผนก {dept_avg:,.0f} รายการ/วัน",
    )

    # Top 3 KPI summary cards
    top1 = ranked[0] if ranked else {"nickname": "-", "team": "-", "prod_day": 0}
    kpi_specs = [
        (0.72, "พนักงานทีม TG ทั้งหมด", f"{res['count']} คน", f"กระจายอยู่ครบ {res['team_count']} ทีมหลัก (ยอดงานรวม {int(round(res['total_work'])):,} รายการ)", NAVY, RGBColor(0xF4, 0xF7, 0xFB), BORDER),
        (7.02, "ค่าเฉลี่ยรวมทั้งแผนก (Product / Day)", f"{dept_avg:,.0f} /วัน", "คำนวณจากยอดงานรวมทั้งหมด หารด้วยวันทำงานรวม", TEAL, TEAL_BG, TEAL_BORDER),
        (13.32, "อันดับ 1 ประจำเดือน", f"{top1['nickname']} ({top1['team']})", f"เฉลี่ย {top1['prod_day']:,.0f} รายการ/วัน  |  รวม {int(round(top1.get('total', 0))):,} รายการ", GOLD, GOLD_BG, GOLD_BORDER),
    ]
    for kx, ktitle, kbig, ksub, kbar, kbg, kbdr in kpi_specs:
        _add_rect(s1, kx, 2.34, 5.96, 1.18, fill=kbg, line=kbdr, line_pt=1.2, rounded=True, radius=0.10)
        _add_rect(s1, kx + 0.22, 2.58, 0.11, 0.70, fill=kbar, rounded=True, radius=0.45)
        _add_text(s1, kx + 0.46, 2.48, 5.30, 0.30, ktitle, size=12.5, bold=True, color=TEXT_DARK)
        _add_text(s1, kx + 0.46, 2.78, 5.30, 0.40, kbig, size=20.0, bold=True, color=kbar)
        _add_text(s1, kx + 0.46, 3.16, 5.30, 0.28, ksub, size=10.8, color=TEXT_MUTED)

    # Left card: Top 3 Podium
    _add_rect(s1, 0.72, 3.74, 8.38, 6.76, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(s1, 0.98, 3.94, 0.12, 0.34, fill=GOLD, rounded=True, radius=0.45)
    _add_text(s1, 1.20, 3.90, 7.50, 0.40, "Top 3 พนักงานทีม TG (Product / Day สูงสุด)",
              size=16.5, bold=True, color=NAVY)

    podium_styles = [
        (GOLD_BG, GOLD_BORDER, GOLD),
        (SILVER_BG, BORDER, SILVER),
        (BRONZE_BG, BRONZE_BORDER, BRONZE),
    ]
    for i, r in enumerate(ranked[:3]):
        py = 4.54 + i * 1.92
        p_bg, p_bdr, p_col = podium_styles[i]
        _add_rect(s1, 0.98, py, 7.86, 1.72, fill=p_bg, line=p_bdr, line_pt=1.4, rounded=True, radius=0.09)
        _add_circle(s1, 1.24, py + 0.34, 1.04, fill=p_col)
        _add_text(s1, 1.24, py + 0.34, 1.04, 1.04, f"{r['rank']}", size=28, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        _add_text(s1, 2.50, py + 0.20, 3.90, 0.42, f"{r['nickname']} ({r['team']})", size=19.0, bold=True, color=TEXT_DARK)
        _add_text(s1, 2.50, py + 0.62, 3.90, 0.30, r.get("full_name", ""), size=12.0, color=TEXT_MUTED)
        _add_text(s1, 6.20, py + 0.18, 2.40, 0.56, f"{r['prod_day']:,.0f}", size=27.0, bold=True, color=p_col, align=PP_ALIGN.RIGHT)
        _add_text(s1, 6.20, py + 0.68, 2.40, 0.28, "รายการ / วัน", size=11.5, bold=True, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)

        pills = [
            (f"รวม {int(round(r['total'])):,} รายการ", NAVY),
            (f"ทำงาน {int(round(r['work_days']))} วัน", TEAL),
            (f"QC ผิด {int(round(r['qc_err'])):,} | อนุโลม {int(round(r['qc_tol'])):,}", CORAL),
        ]
        pill_widths = [2.04, 1.62, 2.30]
        px = 2.50
        for (ptxt, pcolor), pw in zip(pills, pill_widths):
            _add_rect(s1, px, py + 1.12, pw, 0.38, fill=pcolor, rounded=True, radius=0.45)
            _add_text(s1, px, py + 1.12, pw, 0.38, ptxt, size=10.8, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
            px += pw + 0.12

    # Right card: Top 10 Horizontal Bar Chart
    rx = 9.38
    right_w = 9.90
    _add_rect(s1, rx, 3.74, right_w, 6.76, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(s1, rx + 0.26, 3.94, 0.12, 0.34, fill=TEAL, rounded=True, radius=0.45)
    _add_text(s1, rx + 0.48, 3.90, 9.0, 0.40, "Top 10 ยอดการทำงานเฉลี่ยต่อวัน (Product / Day)",
              size=16.5, bold=True, color=NAVY)
    chart_png = tmp_dir / f"tg_rank_top10_{teams_data['target_month']}.png"
    _make_tg_top10_chart(ranked[:10], dept_avg, chart_png)
    s1.shapes.add_picture(str(chart_png), Inches(rx + 0.14), Inches(4.38), width=Inches(9.62))
    _add_text(s1, 16.2, 10.74, 3.05, 0.34, f"Ranking TG | 1 / {total_pages}", size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)

    created = [s1]
    foot = f"MLPR Monthly Report  |  เกณฑ์จัดอันดับ: เรียงตามยอดการทำงานเฉลี่ยต่อวัน (Product / Day)  |  ค่าเฉลี่ยรวมทั้งแผนก {dept_avg:,.0f} รายการ/วัน"

    # ------------------------------------------------------------------
    # SLIDES 2..K: Full TG Detailed Table (11 people / slide)
    # ------------------------------------------------------------------
    for ci, chunk in enumerate(chunks, start=1):
        r_start = chunk[0]["rank"]
        r_end = chunk[-1]["rank"]
        pg_num = 1 + ci
        sl = _add_tg_detail_page(
            prs,
            badge_text=f"ส่วนที่ 6  |  รายละเอียดอันดับทีม TG ({r_start}–{r_end})",
            title_text=f"รายละเอียดอันดับพนักงานทีม TG — อันดับ {r_start} ถึง {r_end} ({month_th})",
            subtitle_text=f"เรียงตามยอดการทำงานเฉลี่ยต่อวัน (Product / Day)  |  สีเขียว = สูงกว่าหรือเท่ากับค่าเฉลี่ยรวม ({dept_avg:,.0f} /วัน)",
            footer_text=foot,
            page_tag=f"Ranking TG | {pg_num} / {total_pages}",
            rows_list=chunk,
            dept_avg=dept_avg,
        )
        created.append(sl)

    return created
