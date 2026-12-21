"""slide_06_temp_ranking.py — ส่วนที่ 6 (การจัดอันดับพนักงาน Temp — 4 สไลด์อ่านง่ายไม่แออัด)
  - Slide 1/4: กติกาเวทน้ำหนัก + Top 3 Podium + กราฟ Top 10 (เฉพาะกลุ่มทำงาน >= 10 วัน)
  - Slide 2/4: รายละเอียดกลุ่มหลัก อันดับ #1–#9 (แสดงครบทั้งผลงานจริง + % ถ่วงน้ำหนัก)
  - Slide 3/4: รายละเอียดกลุ่มหลัก อันดับ #10–#18 (หรือหน้าต่อจนครบ)
  - Slide 4/4: รายละเอียดกลุ่มพิเศษ ทำงาน 1–9 วัน (S1–S7) จัดอันดับแยกกลุ่ม
"""
from __future__ import annotations

import math
from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches

from ranking_engine import score_temp_employees
from slides.slide_03_qc_section import (
    BLUE_BG,
    BORDER,
    CORAL,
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
    _set_dual_font,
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
SLATE = RGBColor(0x6B, 0x72, 0x80)
SLATE_BG = RGBColor(0xF3, 0xF4, 0xF6)


def _make_top10_stacked_chart(top10: list[dict[str, Any]], out_path: Path) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    rows = list(reversed(top10))
    labels = [f"{r['rank']}. {r['full_name']}" for r in rows]
    att = np.array([r["score_att"] for r in rows], dtype=float)
    app = np.array([r["score_app"] for r in rows], dtype=float)
    qc = np.array([r["score_qc"] for r in rows], dtype=float)
    tot = att + app + qc

    fig, ax = plt.subplots(figsize=(9.62, 5.95), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    y = np.arange(len(rows))
    h = 0.72
    ax.barh(y, att, height=h, color="#284272", label="มาทำงาน (10%)", zorder=3)
    ax.barh(y, app, left=att, height=h, color="#18A08C", label="อนุมัติ (25%)", zorder=3)
    ax.barh(y, qc, left=att + app, height=h, color="#E6B84D", label="ยอดผิด QC (65%)", zorder=3)

    xmax = max(tot.max(), 100.0) * 1.14
    ax.set_xlim(0, xmax)
    ax.set_ylim(-0.62, len(rows) - 0.38)
    for i, t in enumerate(tot):
        ax.text(t + xmax * 0.014, y[i], f"{t:.2f}%",
                ha="left", va="center", fontsize=11.4, fontweight="bold", color="#1E2F4F", zorder=6)

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=11.0, fontweight="bold", color="#1E2F4F")
    ax.tick_params(axis="x", labelsize=10.5, colors="#475569")
    ax.tick_params(axis="y", pad=6)
    ax.set_xlabel("คะแนนรวมถ่วงน้ำหนัก (%)", fontsize=11.2, fontweight="bold", color="#475569", labelpad=6)
    ax.grid(axis="x", color="#E5EBF2", linestyle="--", linewidth=0.9, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color("#CBD5E1")
    ax.legend(loc="upper center", bbox_to_anchor=(0.45, 1.095), ncol=3, frameon=False, fontsize=11.2, handlelength=1.8, columnspacing=1.6)

    plt.tight_layout(rect=[0.0, 0.0, 0.995, 0.945], pad=0.30)
    fig.savefig(out_path, transparent=True, dpi=220)
    plt.close(fig)
    return out_path


def _add_detailed_rank_page(
    prs,
    badge_text: str,
    title_text: str,
    subtitle_text: str,
    footer_text: str,
    page_tag: str,
    rows_list: list[dict[str, Any]],
    is_special: bool = False,
):
    """Build a spacious full-width detailed ranking slide showing BOTH raw work stats AND colored % pills."""
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    slide = prs.slides.add_slide(blank_layout)
    _apply_header(slide, badge_text, title_text, subtitle_text, footer_text=footer_text)

    # Outer container card
    _add_rect(slide, 0.72, 2.34, 18.56, 8.20, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)

    # Column header strip (matching card layout cleanly)
    hdr_fill = SLATE if is_special else NAVY
    _add_rect(slide, 1.00, 2.54, 18.00, 0.50, fill=hdr_fill, rounded=True, radius=0.18)
    hdr_cols = [
        (1.06, 0.95, "อันดับ", PP_ALIGN.CENTER),
        (2.10, 4.10, "ชื่อ-นามสกุล", PP_ALIGN.LEFT),
        (6.25, 1.50, "วันทำงาน", PP_ALIGN.CENTER),
        (7.78, 1.75, "เฉลี่ย/วัน", PP_ALIGN.CENTER),
        (9.55, 1.45, "ยอดผิด QC", PP_ALIGN.CENTER),
        (11.15, 5.75, "คะแนนแยกตามน้ำหนัก (มา 10%  |  อนุมัติ 25%  |  QC 65%)", PP_ALIGN.CENTER),
        (16.95, 1.95, "คะแนนรวม", PP_ALIGN.RIGHT),
    ]
    for cx, cw, ctxt, calign in hdr_cols:
        _add_text(slide, cx, 2.54, cw, 0.50, ctxt, size=11.5, bold=True, color=WHITE, align=calign)

    # Spacious per-person horizontal rows (up to 9 rows per slide comfortably!)
    n = len(rows_list)
    row_gap = 0.08
    avail_h = 7.20
    row_h = min(0.73, (avail_h - row_gap * max(n - 1, 0)) / max(n, 1))
    start_y = 3.16

    for idx, item in enumerate(rows_list):
        ry = start_y + idx * (row_h + row_gap)
        rk = item["rank"]
        if is_special:
            r_bg = WHITE if idx % 2 == 0 else SLATE_BG
            r_bdr = BORDER
            medal_col = SLATE
            rank_txt = f"S{rk}"
            tot_col = SLATE
        elif rk == 1:
            r_bg, r_bdr, medal_col, rank_txt, tot_col = GOLD_BG, GOLD_BORDER, GOLD, "1", GOLD
        elif rk == 2:
            r_bg, r_bdr, medal_col, rank_txt, tot_col = SILVER_BG, BORDER, SILVER, "2", NAVY
        elif rk == 3:
            r_bg, r_bdr, medal_col, rank_txt, tot_col = BRONZE_BG, BRONZE_BORDER, BRONZE, "3", BRONZE
        else:
            r_bg = WHITE if idx % 2 == 0 else SAGE_BG
            r_bdr = BORDER
            medal_col = NAVY
            rank_txt = f"{rk}"
            tot_col = TEAL if item["score_total"] >= 80 else (CORAL if item["score_total"] < 50 else NAVY)

        _add_rect(slide, 1.00, ry, 18.00, row_h, fill=r_bg, line=r_bdr, line_pt=1.0, rounded=True, radius=0.14)

        # Rank pill (wide enough for #10-#18 without wrapping)
        pill_h = min(0.46, row_h - 0.18)
        pill_w = 0.60 if len(rank_txt) >= 3 else 0.50
        pill_x = 1.535 - pill_w / 2
        _add_rect(slide, pill_x, ry + (row_h - pill_h) / 2, pill_w, pill_h, fill=medal_col, rounded=True, radius=0.50)
        _add_text(slide, pill_x, ry + (row_h - pill_h) / 2, pill_w, pill_h, rank_txt,
                  size=12.0, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        # Full name
        _add_text(slide, 2.10, ry, 4.10, row_h, item["full_name"],
                  size=13.5, bold=(not is_special and rk <= 3), color=TEXT_DARK)

        # Raw performance stats (exact match to Podium cards!)
        _add_text(slide, 6.25, ry, 1.50, row_h, f"{int(round(item['work_days']))} วัน",
                  size=12.5, bold=False, color=TEXT_DARK, align=PP_ALIGN.CENTER)
        _add_text(slide, 7.78, ry, 1.75, row_h, f"{item['avg_day']:,.0f} /วัน",
                  size=12.5, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
        qc_col = CORAL if item["qc_total"] > 0 else TEAL
        _add_text(slide, 9.55, ry, 1.45, row_h, f"{int(round(item['qc_total'])):,} รายการ",
                  size=12.0, bold=(item["qc_total"] == 0), color=qc_col, align=PP_ALIGN.CENTER)

        # 3 Colored Percentage Breakdown Pills (exact match to Top 3 cards!)
        pill_h = min(0.38, row_h - 0.22)
        pill_y = ry + (row_h - pill_h) / 2
        pills = [
            (f"มาทำงาน {item['score_att']:.2f}%", NAVY),
            (f"อนุมัติ {item['score_app']:.2f}%", TEAL),
            (f"QC {item['score_qc']:.2f}%", GOLD),
        ]
        for pi, (ptxt, pcol) in enumerate(pills):
            px = 11.18 + pi * 1.92
            _add_rect(slide, px, pill_y, 1.82, pill_h, fill=pcol, rounded=True, radius=0.45)
            _add_text(slide, px, pill_y, 1.82, pill_h, ptxt,
                      size=10.2, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        # Total Score %
        _add_text(slide, 16.95, ry, 1.82, row_h, f"{item['score_total']:.2f}%",
                  size=17.5, bold=True, color=tot_col, align=PP_ALIGN.RIGHT)

    _add_text(slide, 16.2, 10.74, 3.05, 0.34, page_tag, size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
    return slide


def build_temp_ranking_slides(
    prs,
    temp_data: dict[str, Any],
    tmp_dir: str | Path,
) -> list:
    """Append 4 spacious slides: Top 3/Top 10, Main #1-#9, Main #10-#18, and Special 1-9 days."""
    tmp_dir = Path(tmp_dir)
    tmp_dir.mkdir(parents=True, exist_ok=True)
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]

    month_th = temp_data["month_th"]
    all_cur = [m for k, _ in temp_data["groups"] for m in temp_data["current"].get(k, [])]
    res = score_temp_employees(all_cur, min_days_main=10)
    main_list = res["ranked_main"]
    spec_list = res["ranked_special"]

    # Chunk main group cleanly (max 9 rows per slide so every row is roomy & crisp)
    per_page = 9
    main_chunks = [main_list[i:i + per_page] for i in range(0, len(main_list), per_page)] or [[]]
    total_pages = 1 + len(main_chunks) + 1

    # ------------------------------------------------------------------
    # SLIDE 1: Weight Rules + Top 3 Podium + Top 10 Stacked Chart
    # ------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank_layout)
    _apply_header(
        s1,
        badge_text="ส่วนที่ 6  |  จัดอันดับพนักงาน Temp (Top 10)",
        title_text=f"จัดอันดับพนักงาน Temp — รายงานประจำเดือน{month_th}",
        subtitle_text=f"จัดอันดับหลักเฉพาะผู้ทำงาน 10 วันขึ้นไป ({len(main_list)} คน)  |  กลุ่ม 1–9 วัน ({len(spec_list)} คน) แยกจัดอันดับต่างหาก",
        footer_text="MLPR Monthly Report  |  เกณฑ์: ทำงาน >= 10 วันขึ้นไปเข้าชิง Top 10 (มา 20 วัน=10%, อนุมัติ 4,500/วัน=25%, ผิด 0=65%)",
    )

    w_cards = [
        ("การมาทำงาน — น้ำหนัก 10%", "เกณฑ์ 20 วัน = 10%", "มาเกิน 20 วัน มีโอกาสได้เกิน 10%", NAVY, BLUE_BG, BORDER),
        ("การอนุมัติ — น้ำหนัก 25%", "เกณฑ์ 4,500 / วัน = 25%", "เฉลี่ยเกิน 4,500/วัน ได้เกิน 25%", TEAL, TEAL_BG, TEAL_BORDER),
        ("ยอดผิด QC — น้ำหนัก 65%", "ไม่ผิดเลย (0) = เต็ม 65%", "กลุ่ม 1–9 วันไม่ถูกนับใน Top 10", GOLD, GOLD_BG, GOLD_BORDER),
    ]
    wc_w, wc_gap = 6.02, 0.25
    for i, (t1, t2, t3, acc, bgc, bdr) in enumerate(w_cards):
        lx = 0.72 + i * (wc_w + wc_gap)
        _add_rect(s1, lx, 2.34, wc_w, 1.18, fill=bgc, line=bdr, line_pt=1.3, rounded=True, radius=0.14)
        _add_rect(s1, lx + 0.22, 2.52, 0.12, 0.82, fill=acc, rounded=True, radius=0.45)
        _add_text(s1, lx + 0.48, 2.46, wc_w - 0.70, 0.34, t1, size=14, bold=True, color=TEXT_DARK)
        _add_text(s1, lx + 0.48, 2.80, wc_w - 0.70, 0.34, t2, size=16, bold=True, color=acc)
        _add_text(s1, lx + 0.48, 3.14, wc_w - 0.70, 0.28, t3, size=11.5, color=TEXT_MUTED)

    left_w = 8.40
    _add_rect(s1, 0.72, 3.74, left_w, 6.76, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(s1, 0.98, 3.94, 0.12, 0.34, fill=GOLD, rounded=True, radius=0.45)
    _add_text(s1, 1.20, 3.90, 7.6, 0.40, "Top 3 พนักงาน Temp (ทำงาน 10 วันขึ้นไป)", size=16.5, bold=True, color=NAVY)

    podium_styles = [
        (GOLD, GOLD_BG, GOLD_BORDER, "1"),
        (SILVER, SILVER_BG, BORDER, "2"),
        (BRONZE, BRONZE_BG, BRONZE_BORDER, "3"),
    ]
    for idx in range(min(3, len(main_list))):
        r = main_list[idx]
        p_col, p_bg, p_bdr, p_num = podium_styles[idx]
        py = 4.48 + idx * 1.94
        _add_rect(s1, 1.00, py, left_w - 0.56, 1.72, fill=p_bg, line=p_bdr, line_pt=1.6, rounded=True, radius=0.10)
        _add_circle(s1, 1.24, py + 0.34, 1.04, fill=p_col)
        _add_text(s1, 1.24, py + 0.34, 1.04, 1.04, f"{p_num}", size=28, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        _add_text(s1, 2.50, py + 0.22, 4.10, 0.46, r["full_name"], size=16.5, bold=True, color=TEXT_DARK)
        _add_text(s1, 6.45, py + 0.18, 2.15, 0.54, f"{r['score_total']:.2f}%", size=26, bold=True, color=p_col, align=PP_ALIGN.RIGHT)
        _add_text(
            s1, 2.50, py + 0.72, 6.00, 0.34,
            f"มาทำงาน {int(round(r['work_days']))} วัน  |  เฉลี่ย {r['avg_day']:,.0f}/วัน  |  ยอดผิด QC {int(round(r['qc_total']))} รายการ",
            size=12, color=TEXT_MUTED,
        )
        pills = [
            (f"มาทำงาน {r['score_att']:.2f}%", NAVY),
            (f"อนุมัติ {r['score_app']:.2f}%", TEAL),
            (f"QC {r['score_qc']:.2f}%", GOLD),
        ]
        for pi, (ptxt, pcolor) in enumerate(pills):
            px = 2.50 + pi * 1.98
            _add_rect(s1, px, py + 1.14, 1.86, 0.38, fill=pcolor, rounded=True, radius=0.45)
            _add_text(s1, px, py + 1.14, 1.86, 0.38, ptxt, size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    rx = 9.38
    right_w = 9.90
    _add_rect(s1, rx, 3.74, right_w, 6.76, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(s1, rx + 0.26, 3.94, 0.12, 0.34, fill=TEAL, rounded=True, radius=0.45)
    _add_text(s1, rx + 0.48, 3.90, 9.0, 0.40, "องค์ประกอบคะแนน Top 10 (กลุ่มทำงาน 10 วันขึ้นไป)",
              size=16.5, bold=True, color=NAVY)
    chart_png = tmp_dir / f"temp_rank_top10_v3_{temp_data['target_month']}.png"
    _make_top10_stacked_chart(main_list[:10], chart_png)
    s1.shapes.add_picture(str(chart_png), Inches(rx + 0.14), Inches(4.36), width=Inches(9.62))
    _add_text(s1, 16.2, 10.74, 3.05, 0.34, f"Ranking Temp | 1 / {total_pages}", size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)

    created = [s1]
    qc_footer = f"สูตร QC (65%) = 65 × (1 - อัตราผิด / อัตราผิดสูงสุด {res['max_err_rate_pct']:.3f}%)  |  ไม่ผิดเลยได้เต็ม 65%"

    # ------------------------------------------------------------------
    # SLIDES 2..K: Main Group Detailed Breakdown (9 people/slide)
    # ------------------------------------------------------------------
    for ci, chunk in enumerate(main_chunks, start=1):
        r_start = chunk[0]["rank"] if chunk else 1
        r_end = chunk[-1]["rank"] if chunk else 1
        pg_num = 1 + ci
        sl = _add_detailed_rank_page(
            prs,
            badge_text=f"ส่วนที่ 6  |  รายละเอียดอันดับกลุ่มหลัก ({r_start}–{r_end})",
            title_text=f"รายละเอียดคะแนนพนักงาน Temp — อันดับ {r_start} ถึง {r_end} ({month_th})",
            subtitle_text=f"กลุ่มหลักทำงาน 10 วันขึ้นไป ({len(main_list)} คน)  |  แสดงทั้งผลงานจริงและ % คะแนนแยกแต่ละส่วนชัดเจน",
            footer_text=qc_footer,
            page_tag=f"Ranking Temp | {pg_num} / {total_pages}",
            rows_list=chunk,
            is_special=False,
        )
        created.append(sl)

    # ------------------------------------------------------------------
    # LAST SLIDE: Special Group (1–9 days) Detailed Breakdown
    # ------------------------------------------------------------------
    sl_sp = _add_detailed_rank_page(
        prs,
        badge_text="ส่วนที่ 6  |  กลุ่มพิเศษ (ทำงาน 1–9 วัน)",
        title_text=f"จัดอันดับแยกกลุ่มพิเศษ (ทำงาน 1–9 วัน) — {month_th}",
        subtitle_text=f"จำนวน {len(spec_list)} คน  |  จัดอันดับ S1–S{len(spec_list)} แยกจากกลุ่มหลัก (ไม่นำมารวมใน Top 10)",
        footer_text=f"{qc_footer}  |  กลุ่มพิเศษไม่ถูกนับรวมใน Top 10",
        page_tag=f"Ranking Temp | {total_pages} / {total_pages}",
        rows_list=spec_list,
        is_special=True,
    )
    created.append(sl_sp)
    return created
