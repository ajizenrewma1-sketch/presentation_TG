"""slide_07_error_ranking.py — Section 7: Error Ranking for Temp (qc_total) and TG (qc_err / non-tolerable only, showing both non-tolerable & tolerable)."""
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
from slides.slide_06_tg_ranking import TEAM_COLORS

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
SLATE = RGBColor(0x64, 0x74, 0x8B)
R1_COL = RGBColor(0xB9, 0x1C, 0x1C)
R1_BG = RGBColor(0xFE, 0xF2, 0xF2)
R1_BDR = RGBColor(0xFC, 0xA5, 0xA5)
R2_COL = RGBColor(0xE1, 0x4D, 0x43)
R2_BG = RGBColor(0xFF, 0xF5, 0xF5)
R2_BDR = RGBColor(0xFD, 0xBA, 0xB4)
R3_COL = RGBColor(0xD9, 0x77, 0x06)
R3_BG = RGBColor(0xFF, 0xF7, 0xED)
R3_BDR = RGBColor(0xFD, 0xBA, 0x74)


def _rank_temp_errors(temp_data: dict[str, Any]) -> dict[str, Any]:
    all_temp = [dict(m) for k, _ in temp_data["groups"] for m in temp_data["current"].get(k, [])]
    # Rank MOST errors first (descending); tie-break: higher approved volume first
    all_temp.sort(key=lambda m: (m["qc_total"], m["total_approved"]), reverse=True)
    for i, m in enumerate(all_temp, start=1):
        m["rank"] = i
        m["err_rate_pct"] = (m["qc_total"] / m["total_approved"] * 100.0) if m["total_approved"] > 0 else 0.0
    total_qc = sum(m["qc_total"] for m in all_temp)
    avg_qc = (total_qc / len(all_temp)) if all_temp else 0.0
    zero_cnt = sum(1 for m in all_temp if int(round(m["qc_total"])) == 0)
    min_row = min(all_temp, key=lambda m: m["qc_total"]) if all_temp else None
    max_row = all_temp[0] if all_temp else None
    return {
        "ranked": all_temp,
        "count": len(all_temp),
        "total_qc": total_qc,
        "avg_qc": avg_qc,
        "zero_cnt": zero_cnt,
        "max_row": max_row,
    }


def _rank_tg_errors(teams_data: dict[str, Any]) -> dict[str, Any]:
    all_tg: list[dict[str, Any]] = []
    for t in teams_data["teams"]:
        for m in teams_data["current"].get(t, []):
            r = dict(m)
            r["team"] = t
            r["err_rate_pct"] = ((r["qc_err"] + r["qc_tol"]) / r["total"] * 100.0) if r["total"] > 0 else 0.0
            all_tg.append(r)
    # Rank strictly by qc_err (อนุมัติผิด / ไม่อนุโลม) DESCENDING; tie-break: higher tolerable, higher total
    all_tg.sort(key=lambda m: (m["qc_err"], m["qc_tol"], m["total"]), reverse=True)
    for i, m in enumerate(all_tg, start=1):
        m["rank"] = i
    total_err = sum(m["qc_err"] for m in all_tg)
    total_tol = sum(m["qc_tol"] for m in all_tg)
    avg_err = (total_err / len(all_tg)) if all_tg else 0.0
    return {
        "ranked": all_tg,
        "count": len(all_tg),
        "team_count": len(teams_data["teams"]),
        "total_err": total_err,
        "total_tol": total_tol,
        "avg_err": avg_err,
    }


def _make_error_bar_chart(
    rows_top: list[dict[str, Any]],
    labels: list[str],
    vals: list[float],
    avg_val: float,
    xlabel: str,
    avg_label: str,
    out_path: Path,
) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    rows_r = list(reversed(rows_top))
    lbl_r = list(reversed(labels))
    val_r = np.array(list(reversed(vals)), dtype=float)

    colors = []
    for r, v in zip(rows_r, val_r):
        if r["rank"] == 1:
            colors.append("#B91C1C")
        elif r["rank"] == 2:
            colors.append("#E14D43")
        elif r["rank"] == 3:
            colors.append("#D97706")
        elif v > avg_val:
            colors.append("#F07167")
        else:
            colors.append("#18A08C")

    fig, ax = plt.subplots(figsize=(9.62, 5.95), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    y = np.arange(len(rows_r))
    h = 0.70
    # Draw minimal stub so 0-error bars are visually anchored cleanly
    draw_vals = np.where(val_r == 0, max(avg_val, 10.0) * 0.015, val_r)
    ax.barh(y, draw_vals, height=h, color=colors, zorder=3)

    xmax = max(val_r.max(), avg_val, 10.0) * 1.24
    ax.set_xlim(0, xmax)
    ax.set_ylim(-0.62, len(rows_r) - 0.10)

    ax.axvline(avg_val, color="#284272", linestyle="--", linewidth=1.6, zorder=4)
    ax.text(
        avg_val, len(rows_r) - 0.30,
        avg_label,
        ha="center", va="bottom", fontsize=10.2, fontweight="bold", color="#284272",
        bbox=dict(boxstyle="round,pad=0.25", facecolor="#F1F5F9", edgecolor="#284272", linewidth=1.0),
        zorder=6,
    )

    for i, v in enumerate(val_r):
        txt = "0 (ไม่ผิด)" if v == 0 else f"{int(round(v)):,} รายการ"
        tcol = "#16A34A" if v == 0 else "#1E2F4F"
        ax.text(
            draw_vals[i] + xmax * 0.016, y[i], txt,
            ha="left", va="center", fontsize=11.0, fontweight="bold", color=tcol,
            bbox=dict(boxstyle="round,pad=0.14", facecolor="white", edgecolor="none", alpha=0.88),
            zorder=6,
        )

    ax.set_yticks(y)
    ax.set_yticklabels(lbl_r, fontsize=10.8, fontweight="bold", color="#1E2F4F")
    ax.tick_params(axis="x", labelsize=10.5, colors="#475569")
    ax.tick_params(axis="y", pad=6)
    ax.set_xlabel(xlabel, fontsize=11.2, fontweight="bold", color="#475569", labelpad=6)
    ax.grid(axis="x", color="#E5EBF2", linestyle="--", linewidth=0.9, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color("#CBD5E1")

    plt.tight_layout(rect=[0.0, 0.0, 0.995, 0.97], pad=0.35)
    fig.savefig(out_path, transparent=True, dpi=220)
    plt.close(fig)
    return out_path


def _add_temp_error_table_page(
    prs, badge_text, title_text, subtitle_text, footer_text, page_tag, rows_list, avg_qc
):
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    slide = prs.slides.add_slide(blank_layout)
    _apply_header(slide, badge_text, title_text, subtitle_text, footer_text=footer_text)

    _add_rect(slide, 0.72, 2.34, 18.56, 8.20, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.04)
    _add_rect(slide, 1.00, 2.52, 18.00, 0.48, fill=NAVY, rounded=True, radius=0.18)
    hdr_cols = [
        (1.06, 0.90, "อันดับ", PP_ALIGN.CENTER),
        (2.08, 4.90, "ชื่อ-นามสกุล", PP_ALIGN.LEFT),
        (7.10, 1.70, "วันทำงาน", PP_ALIGN.CENTER),
        (8.90, 2.20, "ยอดอนุมัติรวม", PP_ALIGN.RIGHT),
        (11.30, 2.20, "เฉลี่ย/วัน", PP_ALIGN.CENTER),
        (13.65, 2.55, "ยอดผิด QC รวม", PP_ALIGN.CENTER),
        (16.35, 2.45, "อัตราผิด (%)", PP_ALIGN.CENTER),
    ]
    for cx, cw, ctxt, calign in hdr_cols:
        _add_text(slide, cx, 2.52, cw, 0.48, ctxt, size=11.2, bold=True, color=WHITE, align=calign)

    n = len(rows_list)
    row_gap = 0.05
    avail_h = 7.26
    row_h = min(0.56, (avail_h - row_gap * max(n - 1, 0)) / max(n, 1))
    start_y = 3.12

    for idx, item in enumerate(rows_list):
        ry = start_y + idx * (row_h + row_gap)
        rk = item["rank"]
        qc = int(round(item["qc_total"]))
        if rk == 1:
            r_bg, r_bdr, medal_col = R1_BG, R1_BDR, R1_COL
        elif rk == 2:
            r_bg, r_bdr, medal_col = R2_BG, R2_BDR, R2_COL
        elif rk == 3:
            r_bg, r_bdr, medal_col = R3_BG, R3_BDR, R3_COL
        else:
            r_bg = WHITE if idx % 2 == 0 else SAGE_BG
            r_bdr = BORDER
            medal_col = NAVY if qc <= avg_qc else CORAL

        _add_rect(slide, 1.00, ry, 18.00, row_h, fill=r_bg, line=r_bdr, line_pt=0.9, rounded=True, radius=0.14)

        pill_h = min(0.38, row_h - 0.14)
        pill_w = 0.44 if rk < 10 else 0.50
        pill_x = 1.51 - pill_w / 2
        _add_rect(slide, pill_x, ry + (row_h - pill_h) / 2, pill_w, pill_h, fill=medal_col, rounded=True, radius=0.50)
        _add_text(slide, pill_x, ry + (row_h - pill_h) / 2, pill_w, pill_h, f"{rk}",
                  size=11.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        _add_text(slide, 2.08, ry, 4.90, row_h, item["full_name"],
                  size=12.0, bold=(rk <= 3), color=TEXT_DARK)
        _add_text(slide, 7.10, ry, 1.70, row_h, f"{int(round(item['work_days']))} วัน",
                  size=11.5, color=TEXT_DARK, align=PP_ALIGN.CENTER)
        _add_text(slide, 8.90, ry, 2.20, row_h, f"{int(round(item['total_approved'])):,}",
                  size=11.8, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
        _add_text(slide, 11.30, ry, 2.20, row_h, f"{item['avg_day']:,.0f} /วัน",
                  size=11.5, color=TEXT_MUTED, align=PP_ALIGN.CENTER)

        # Error count pill
        if qc == 0:
            ebg, ecol, etxt = RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0xA3, 0x4A), "0 รายการ"
        elif qc <= avg_qc:
            ebg, ecol, etxt = TEAL_BG, TEAL, f"{qc:,} รายการ"
        else:
            ebg, ecol, etxt = CORAL_BG, CORAL, f"{qc:,} รายการ"
        ep_w, ep_h = 1.72, min(0.36, row_h - 0.14)
        ep_x = 13.65 + (2.55 - ep_w) / 2
        _add_rect(slide, ep_x, ry + (row_h - ep_h) / 2, ep_w, ep_h, fill=ebg, rounded=True, radius=0.45)
        _add_text(slide, ep_x, ry + (row_h - ep_h) / 2, ep_w, ep_h, etxt,
                  size=11.5, bold=True, color=ecol, align=PP_ALIGN.CENTER)

        _add_text(slide, 16.35, ry, 2.45, row_h, f"{item['err_rate_pct']:.3f}%",
                  size=11.5, bold=(qc > avg_qc), color=(CORAL if qc > avg_qc else TEXT_DARK), align=PP_ALIGN.CENTER)

    _add_text(slide, 16.2, 10.74, 3.05, 0.34, page_tag, size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
    return slide


def _add_tg_error_table_page(
    prs, badge_text, title_text, subtitle_text, footer_text, page_tag, rows_list, avg_err
):
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    slide = prs.slides.add_slide(blank_layout)
    _apply_header(slide, badge_text, title_text, subtitle_text, footer_text=footer_text)

    _add_rect(slide, 0.72, 2.34, 18.56, 8.20, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.04)
    _add_rect(slide, 1.00, 2.54, 18.00, 0.52, fill=NAVY, rounded=True, radius=0.18)
    hdr_cols = [
        (1.06, 0.90, "อันดับ", PP_ALIGN.CENTER),
        (2.04, 4.10, "ชื่อเล่น — ชื่อ-นามสกุล", PP_ALIGN.LEFT),
        (6.22, 1.28, "ทีม", PP_ALIGN.CENTER),
        (7.60, 1.90, "ยอดงานรวม", PP_ALIGN.RIGHT),
        (9.62, 1.45, "วันทำงาน", PP_ALIGN.CENTER),
        (11.18, 2.65, "อนุมัติผิด (ไม่อนุโลม)*", PP_ALIGN.CENTER),
        (13.95, 2.25, "ยอดอนุโลม", PP_ALIGN.CENTER),
        (16.32, 2.48, "อัตราอนุมัติผิดรวม (%)", PP_ALIGN.CENTER),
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
        qe = int(round(item["qc_err"]))
        qt = int(round(item["qc_tol"]))
        if rk == 1:
            r_bg, r_bdr, medal_col = R1_BG, R1_BDR, R1_COL
        elif rk == 2:
            r_bg, r_bdr, medal_col = R2_BG, R2_BDR, R2_COL
        elif rk == 3:
            r_bg, r_bdr, medal_col = R3_BG, R3_BDR, R3_COL
        else:
            r_bg = WHITE if idx % 2 == 0 else SAGE_BG
            r_bdr = BORDER
            medal_col = NAVY if qe <= avg_err else CORAL

        _add_rect(slide, 1.00, ry, 18.00, row_h, fill=r_bg, line=r_bdr, line_pt=0.95, rounded=True, radius=0.14)

        pill_h = min(0.42, row_h - 0.14)
        pill_w = 0.46 if rk < 10 else 0.52
        pill_x = 1.51 - pill_w / 2
        _add_rect(slide, pill_x, ry + (row_h - pill_h) / 2, pill_w, pill_h, fill=medal_col, rounded=True, radius=0.50)
        _add_text(slide, pill_x, ry + (row_h - pill_h) / 2, pill_w, pill_h, f"{rk}",
                  size=12.0, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        disp = f"{item['nickname']}  —  {item['full_name']}" if item.get("full_name") else item["nickname"]
        _add_text(slide, 2.04, ry, 4.10, row_h, disp, size=12.0, bold=(rk <= 3), color=TEXT_DARK)

        t_col = TEAM_COLORS.get(item["team"], NAVY)
        tp_w, tp_h = 0.96, min(0.36, row_h - 0.20)
        tp_x = 6.22 + (1.28 - tp_w) / 2
        _add_rect(slide, tp_x, ry + (row_h - tp_h) / 2, tp_w, tp_h, fill=t_col, rounded=True, radius=0.45)
        _add_text(slide, tp_x, ry + (row_h - tp_h) / 2, tp_w, tp_h, item["team"],
                  size=10.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        _add_text(slide, 7.60, ry, 1.90, row_h, f"{int(round(item['total'])):,}",
                  size=12.0, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
        _add_text(slide, 9.62, ry, 1.45, row_h, f"{int(round(item['work_days']))} วัน",
                  size=11.8, color=TEXT_DARK, align=PP_ALIGN.CENTER)

        # Highlighted NON-TOLERABLE error pill (ranking key!)
        if qe <= 5:
            ebg, ecol = RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0xA3, 0x4A)
        elif qe <= avg_err:
            ebg, ecol = TEAL_BG, TEAL
        else:
            ebg, ecol = CORAL_BG, CORAL
        ep_w, ep_h = 1.88, min(0.40, row_h - 0.16)
        ep_x = 11.18 + (2.65 - ep_w) / 2
        _add_rect(slide, ep_x, ry + (row_h - ep_h) / 2, ep_w, ep_h, fill=ebg, rounded=True, radius=0.45)
        _add_text(slide, ep_x, ry + (row_h - ep_h) / 2, ep_w, ep_h, f"{qe:,} รายการ",
                  size=12.2, bold=True, color=ecol, align=PP_ALIGN.CENTER)

        # Tolerable errors shown clearly (NOT included in ranking!)
        tp2_w, tp2_h = 1.66, min(0.38, row_h - 0.18)
        tp2_x = 13.95 + (2.25 - tp2_w) / 2
        _add_rect(slide, tp2_x, ry + (row_h - tp2_h) / 2, tp2_w, tp2_h, fill=RGBColor(0xF1, 0xF5, 0xF9), rounded=True, radius=0.45)
        _add_text(slide, tp2_x, ry + (row_h - tp2_h) / 2, tp2_w, tp2_h, f"{qt:,} รายการ",
                  size=11.5, color=TEXT_MUTED, align=PP_ALIGN.CENTER)

        _add_text(slide, 16.32, ry, 2.48, row_h, f"{item['err_rate_pct']:.3f}%",
                  size=11.8, bold=(qe > avg_err), color=(CORAL if qe > avg_err else TEXT_DARK), align=PP_ALIGN.CENTER)

    _add_text(slide, 16.2, 10.74, 3.05, 0.34, page_tag, size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
    return slide


def build_error_ranking_slides(
    prs,
    temp_data: dict[str, Any],
    teams_data: dict[str, Any],
    tmp_dir: str | Path,
) -> list:
    """Append 6 spacious slides: Temp Error Ranking (3 slides) + TG Error Ranking (3 slides)."""
    tmp_dir = Path(tmp_dir)
    tmp_dir.mkdir(parents=True, exist_ok=True)
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    month_th = temp_data["month_th"]

    created = []

    # ==================================================================
    # PART A: TEMP ERROR RANKING (3 slides)
    # ==================================================================
    t_res = _rank_temp_errors(temp_data)
    t_list = t_res["ranked"]
    t_chunks = [t_list[:13], t_list[13:]]
    t_chunks = [c for c in t_chunks if c]

    s_t1 = prs.slides.add_slide(blank_layout)
    t_foot = f"MLPR Monthly Report  |  เกณฑ์: เรียงตามยอดผิด QC รวม จากมากไปน้อย (ผิดเยอะสุดอยู่อันดับ 1)  |  เฉลี่ย {t_res['avg_qc']:.1f} รายการ/คน"
    _apply_header(
        s_t1,
        badge_text="ส่วนที่ 7  |  จัดอันดับยอดผิด (พนักงาน Temp)",
        title_text=f"จัดอันดับยอดผิด QC — พนักงาน Temp ({month_th})",
        subtitle_text=f"ใช้ยอดผิด QC รวมจัดอันดับโดยตรง (เรียงจากมากไปน้อย)  |  ทั้งหมด {t_res['count']} คน",
        footer_text=t_foot,
    )

    max_t = t_res["max_row"]
    t_kpis = [
        (0.72, "พนักงาน Temp ทั้งหมด", f"{t_res['count']} คน", f"ไม่พบข้อผิดพลาดเลย (0 รายการ) จำนวน {t_res['zero_cnt']} คน", NAVY, RGBColor(0xF4, 0xF7, 0xFB), BORDER),
        (7.02, "ยอดผิด QC รวมทั้งกลุ่ม", f"{int(round(t_res['total_qc'])):,} รายการ", f"เฉลี่ย {t_res['avg_qc']:.1f} รายการ/คน", TEAL, TEAL_BG, TEAL_BORDER),
        (13.32, "อันดับ 1 ยอดผิดสูงสุด", f"{int(round(max_t['qc_total'])):,} รายการ" if max_t else "-", max_t["full_name"] if max_t else "-", R1_COL, R1_BG, R1_BDR),
    ]
    for kx, kt, kb, ks, kbar, kbg, kbdr in t_kpis:
        _add_rect(s_t1, kx, 2.34, 5.96, 1.18, fill=kbg, line=kbdr, line_pt=1.2, rounded=True, radius=0.10)
        _add_rect(s_t1, kx + 0.22, 2.58, 0.11, 0.70, fill=kbar, rounded=True, radius=0.45)
        _add_text(s_t1, kx + 0.46, 2.48, 5.30, 0.30, kt, size=12.5, bold=True, color=TEXT_DARK)
        _add_text(s_t1, kx + 0.46, 2.78, 5.30, 0.40, kb, size=20.0, bold=True, color=kbar)
        _add_text(s_t1, kx + 0.46, 3.16, 5.30, 0.28, ks, size=10.8, color=TEXT_MUTED)

    _add_rect(s_t1, 0.72, 3.74, 8.38, 6.76, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(s_t1, 0.98, 3.94, 0.12, 0.34, fill=GOLD, rounded=True, radius=0.45)
    _add_text(s_t1, 1.20, 3.90, 7.60, 0.40, "Top 3 ยอดผิด QC สูงที่สุด (พนักงาน Temp)", size=16.5, bold=True, color=NAVY)

    podium_styles = [(R1_BG, R1_BDR, R1_COL), (R2_BG, R2_BDR, R2_COL), (R3_BG, R3_BDR, R3_COL)]
    for i, r in enumerate(t_list[:3]):
        py = 4.54 + i * 1.92
        p_bg, p_bdr, p_col = podium_styles[i]
        _add_rect(s_t1, 0.98, py, 7.86, 1.72, fill=p_bg, line=p_bdr, line_pt=1.4, rounded=True, radius=0.09)
        _add_circle(s_t1, 1.24, py + 0.34, 1.04, fill=p_col)
        _add_text(s_t1, 1.24, py + 0.34, 1.04, 1.04, f"{r['rank']}", size=28, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        _add_text(s_t1, 2.50, py + 0.22, 4.10, 0.44, r["full_name"], size=17.5, bold=True, color=TEXT_DARK)
        _add_text(s_t1, 6.35, py + 0.18, 2.25, 0.56, f"{int(round(r['qc_total'])):,}", size=27.0, bold=True, color=RGBColor(0x16, 0xA3, 0x4A) if r["qc_total"] == 0 else p_col, align=PP_ALIGN.RIGHT)
        _add_text(s_t1, 6.35, py + 0.68, 2.25, 0.28, "รายการผิด", size=11.5, bold=True, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
        pills = [
            (f"อนุมัติ {int(round(r['total_approved'])):,}", NAVY),
            (f"ทำงาน {int(round(r['work_days']))} วัน", TEAL),
            (f"อัตราผิด {r['err_rate_pct']:.3f}%", GOLD),
        ]
        for pi, (ptxt, pcolor) in enumerate(pills):
            px = 2.50 + pi * 1.98
            _add_rect(s_t1, px, py + 1.12, 1.86, 0.38, fill=pcolor, rounded=True, radius=0.45)
            _add_text(s_t1, px, py + 1.12, 1.86, 0.38, ptxt, size=10.8, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    rx = 9.38
    _add_rect(s_t1, rx, 3.74, 9.90, 6.76, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(s_t1, rx + 0.26, 3.94, 0.12, 0.34, fill=TEAL, rounded=True, radius=0.45)
    _add_text(s_t1, rx + 0.48, 3.90, 9.0, 0.40, "Top 10 ยอดผิด QC สูงที่สุด (พนักงาน Temp)", size=16.5, bold=True, color=NAVY)
    t_png = tmp_dir / f"err_temp_top10_{temp_data['target_month']}.png"
    _make_error_bar_chart(
        t_list[:10],
        [f"{r['rank']}. {r['full_name']}" for r in t_list[:10]],
        [r["qc_total"] for r in t_list[:10]],
        t_res["avg_qc"],
        "จำนวนรายการผิด QC รวม (รายการ)",
        f"เฉลี่ย {t_res['avg_qc']:.1f} รายการ",
        t_png,
    )
    s_t1.shapes.add_picture(str(t_png), Inches(rx + 0.14), Inches(4.38), width=Inches(9.62))
    _add_text(s_t1, 16.2, 10.74, 3.05, 0.34, "Error Temp | 1 / 3", size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
    created.append(s_t1)

    for ci, chunk in enumerate(t_chunks, start=1):
        rs, re = chunk[0]["rank"], chunk[-1]["rank"]
        created.append(_add_temp_error_table_page(
            prs,
            badge_text=f"ส่วนที่ 7  |  ยอดผิดพนักงาน Temp ({rs}–{re})",
            title_text=f"รายละเอียดอันดับยอดผิด QC — พนักงาน Temp อันดับ {rs} ถึง {re} ({month_th})",
            subtitle_text=f"เรียงตามยอดผิด QC รวมจากมากไปน้อย  |  สีแดง = สูงกว่าค่าเฉลี่ย ({t_res['avg_qc']:.1f} รายการ)  |  สีเขียว = ต่ำกว่าหรือเท่ากับค่าเฉลี่ย",
            footer_text=t_foot,
            page_tag=f"Error Temp | {1 + ci} / 3",
            rows_list=chunk,
            avg_qc=t_res["avg_qc"],
        ))

    # ==================================================================
    # PART B: TG ERROR RANKING (3 slides) — Non-tolerable ONLY for rank!
    # ==================================================================
    g_res = _rank_tg_errors(teams_data)
    g_list = g_res["ranked"]
    g_chunks = [g_list[:11], g_list[11:]]
    g_chunks = [c for c in g_chunks if c]

    s_g1 = prs.slides.add_slide(blank_layout)
    g_foot = f"MLPR Monthly Report  |  จัดอันดับ: ไม่อนุโลม (มาก→น้อย)  |  อัตราอนุมัติผิด (%) = (ไม่อนุโลม + อนุโลม) ÷ ยอดงานรวม  |  เฉลี่ย {g_res['avg_err']:.1f} รายการ/คน"
    _apply_header(
        s_g1,
        badge_text="ส่วนที่ 7  |  จัดอันดับยอดผิด (ทีม TG)",
        title_text=f"จัดอันดับยอดอนุมัติผิด — พนักงานทีม TG ({month_th})",
        subtitle_text=f"เรียงจากมากไปน้อย โดยใช้ยอดอนุมัติผิด (ไม่อนุโลม) เท่านั้น ไม่นับยอดอนุโลม  |  ทั้งหมด {g_res['count']} คน จาก {g_res['team_count']} ทีม",
        footer_text=g_foot,
    )

    top_g = g_list[0] if g_list else None
    g_kpis = [
        (0.72, "อนุมัติผิดรวม (ไม่อนุโลม) — ใช้จัดอันดับ", f"{int(round(g_res['total_err'])):,} รายการ", f"เฉลี่ย {g_res['avg_err']:.1f} รายการ/คน (จาก {g_res['count']} คน)", CORAL, CORAL_BG, CORAL_BORDER),
        (7.02, "ยอดอนุโลมรวม (แสดงเพื่อประกอบข้อมูล)", f"{int(round(g_res['total_tol'])):,} รายการ", "ไม่ถูกนำไปรวมในการจัดอันดับ", NAVY, RGBColor(0xF4, 0xF7, 0xFB), BORDER),
        (13.32, "อันดับ 1 อนุมัติผิดสูงสุด", f"{top_g['nickname']} ({top_g['team']})" if top_g else "-", f"อนุมัติผิด {int(round(top_g['qc_err'])):,} | อนุโลม {int(round(top_g['qc_tol'])):,} รายการ" if top_g else "-", R1_COL, R1_BG, R1_BDR),
    ]
    for kx, kt, kb, ks, kbar, kbg, kbdr in g_kpis:
        _add_rect(s_g1, kx, 2.34, 5.96, 1.18, fill=kbg, line=kbdr, line_pt=1.2, rounded=True, radius=0.10)
        _add_rect(s_g1, kx + 0.22, 2.58, 0.11, 0.70, fill=kbar, rounded=True, radius=0.45)
        _add_text(s_g1, kx + 0.46, 2.48, 5.30, 0.30, kt, size=12.0, bold=True, color=TEXT_DARK)
        _add_text(s_g1, kx + 0.46, 2.78, 5.30, 0.40, kb, size=20.0, bold=True, color=kbar)
        _add_text(s_g1, kx + 0.46, 3.16, 5.30, 0.28, ks, size=10.8, color=TEXT_MUTED)

    _add_rect(s_g1, 0.72, 3.74, 8.38, 6.76, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(s_g1, 0.98, 3.94, 0.12, 0.34, fill=GOLD, rounded=True, radius=0.45)
    _add_text(s_g1, 1.20, 3.90, 7.60, 0.40, "Top 3 อนุมัติผิดสูงที่สุด (ทีม TG)", size=16.5, bold=True, color=NAVY)

    for i, r in enumerate(g_list[:3]):
        py = 4.54 + i * 1.92
        p_bg, p_bdr, p_col = podium_styles[i]
        _add_rect(s_g1, 0.98, py, 7.86, 1.72, fill=p_bg, line=p_bdr, line_pt=1.4, rounded=True, radius=0.09)
        _add_circle(s_g1, 1.24, py + 0.34, 1.04, fill=p_col)
        _add_text(s_g1, 1.24, py + 0.34, 1.04, 1.04, f"{r['rank']}", size=28, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        _add_text(s_g1, 2.50, py + 0.20, 3.90, 0.42, f"{r['nickname']} ({r['team']})", size=19.0, bold=True, color=TEXT_DARK)
        _add_text(s_g1, 2.50, py + 0.62, 3.90, 0.30, r.get("full_name", ""), size=12.0, color=TEXT_MUTED)
        _add_text(s_g1, 6.20, py + 0.18, 2.40, 0.56, f"{int(round(r['qc_err'])):,}", size=27.0, bold=True, color=p_col, align=PP_ALIGN.RIGHT)
        _add_text(s_g1, 6.20, py + 0.68, 2.40, 0.28, "อนุมัติผิด", size=11.5, bold=True, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)

        pills = [
            (f"อนุมัติผิด {int(round(r['qc_err'])):,} รายการ", CORAL),
            (f"อนุโลม {int(round(r['qc_tol'])):,} รายการ", SLATE),
            (f"รวมงาน {int(round(r['total'])):,}", NAVY),
        ]
        pws = [2.10, 1.98, 1.88]
        px = 2.50
        for (ptxt, pcolor), pw in zip(pills, pws):
            _add_rect(s_g1, px, py + 1.12, pw, 0.38, fill=pcolor, rounded=True, radius=0.45)
            _add_text(s_g1, px, py + 1.12, pw, 0.38, ptxt, size=10.6, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
            px += pw + 0.12

    _add_rect(s_g1, rx, 3.74, 9.90, 6.76, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(s_g1, rx + 0.26, 3.94, 0.12, 0.34, fill=TEAL, rounded=True, radius=0.45)
    _add_text(s_g1, rx + 0.48, 3.90, 9.0, 0.40, "Top 10 อนุมัติผิดสูงที่สุด (ไม่รวมอนุโลม)", size=16.5, bold=True, color=NAVY)
    g_png = tmp_dir / f"err_tg_top10_{teams_data['target_month']}.png"
    _make_error_bar_chart(
        g_list[:10],
        [f"{r['rank']}. {r['nickname']} ({r['team']})" for r in g_list[:10]],
        [r["qc_err"] for r in g_list[:10]],
        g_res["avg_err"],
        "จำนวนรายการอนุมัติผิด — ไม่อนุโลม (รายการ)",
        f"เฉลี่ย {g_res['avg_err']:.1f} รายการ",
        g_png,
    )
    s_g1.shapes.add_picture(str(g_png), Inches(rx + 0.14), Inches(4.38), width=Inches(9.62))
    _add_text(s_g1, 16.2, 10.74, 3.05, 0.34, "Error TG | 1 / 3", size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
    created.append(s_g1)

    for ci, chunk in enumerate(g_chunks, start=1):
        rs, re = chunk[0]["rank"], chunk[-1]["rank"]
        created.append(_add_tg_error_table_page(
            prs,
            badge_text=f"ส่วนที่ 7  |  ยอดผิดทีม TG ({rs}–{re})",
            title_text=f"รายละเอียดยอดอนุมัติผิดและอนุโลม — ทีม TG อันดับ {rs} ถึง {re} ({month_th})",
            subtitle_text=f"*เรียงจากมากไปน้อย ตามคอลัมน์ 'อนุมัติผิด (ไม่อนุโลม)' เท่านั้น  |  แสดงยอดอนุโลมประกอบทุกแถว (ไม่นำมาจัดอันดับ)",
            footer_text=g_foot,
            page_tag=f"Error TG | {1 + ci} / 3",
            rows_list=chunk,
            avg_err=g_res["avg_err"],
        ))

    return created
