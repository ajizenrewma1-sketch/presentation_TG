"""dashboard_data.py — Aggregated metrics and tables powering the MLPR Blue-White Streamlit dashboard."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import pandas as pd

from data_loader_cost import load_qc_cost_data
from data_loader_mlpr import format_month_only_th, load_mlpr_qc_data
from data_loader_qc_team import load_qc_team_data
from data_loader_teams import load_main_team_data
from data_loader_temp import load_temp_data
from ranking_engine import score_temp_employees

TH_MONTH_SHORT = {
    1: "ม.ค.", 2: "ก.พ.", 3: "มี.ค.", 4: "เม.ย.",
    5: "พ.ค.", 6: "มิ.ย.", 7: "ก.ค.", 8: "ส.ค.",
    9: "ก.ย.", 10: "ต.ค.", 11: "พ.ย.", 12: "ธ.ค.",
}


def format_month_short_th(ym: str) -> str:
    y, m = ym.split("-")
    be_short = str(int(y) + 543)[-2:]
    return f"{TH_MONTH_SHORT[int(m)]} {be_short}"


def format_month_full_th(ym: str) -> str:
    y, m = ym.split("-")
    be_full = int(y) + 543
    return f"{format_month_only_th(ym)} {be_full}"


def _pct_change(curr: float, prev: float) -> float | None:
    if prev and abs(prev) > 1e-9:
        return (curr - prev) / prev * 100.0
    return None


def load_dashboard_bundle(xlsx_path: str | Path, target_month: str) -> dict[str, Any]:
    """Load and compute all dashboard summaries once per month/file."""
    p = Path(xlsx_path)
    qc_data = load_mlpr_qc_data(p, target_month)
    teams_data = load_main_team_data(p, target_month)
    temp_data = load_temp_data(p, target_month)
    cost_data = load_qc_cost_data(p)
    qc_team_data = load_qc_team_data(p, target_month)

    month_th = format_month_only_th(target_month)
    month_full_th = format_month_full_th(target_month)
    month_short_th = format_month_short_th(target_month)
    trend_months = qc_data.get("trend_months", [target_month])
    prev_month = teams_data.get("prev_month")

    # ---- Section 1: QC topics (T+7, R1–R10) ----
    topic_names = qc_data.get("topic_names", {})
    curr_md = qc_data.get("monthly_data", {}).get(target_month, {})
    prev_md = qc_data.get("monthly_data", {}).get(prev_month, {}) if prev_month else {}

    t7_curr = curr_md.get("T+7", {})
    t7_prev = prev_md.get("T+7", {})
    t7_total = float(t7_curr.get("qc_total_total", 0) or 0)
    t7_prev_total = float(t7_prev.get("qc_total_total", 0) or 0)

    # ---- Section 2: Main Teams (TG) ----
    tg_all_curr: list[dict[str, Any]] = []
    tg_all_prev: list[dict[str, Any]] = []
    team_summary_rows: list[dict[str, Any]] = []
    for tname in teams_data.get("teams", []):
        mem_c = teams_data.get("current", {}).get(tname, [])
        mem_p = teams_data.get("previous", {}).get(tname, [])
        tg_all_curr.extend(mem_c)
        tg_all_prev.extend(mem_p)
        tot_work = sum(float(m.get("total", 0) or 0) for m in mem_c)
        tot_days = sum(float(m.get("work_days", 0) or 0) for m in mem_c)
        tot_err = sum(float(m.get("qc_err", 0) or 0) for m in mem_c)
        tot_tol = sum(float(m.get("qc_tol", 0) or 0) for m in mem_c)
        avg_pd = (tot_work / tot_days) if tot_days > 0 else 0.0
        team_summary_rows.append({
            "ทีม": tname,
            "จำนวนคน": len(mem_c),
            "วันทำงานรวม": tot_days,
            "ปริมาณงานรวม": tot_work,
            "เฉลี่ยต่อวัน": avg_pd,
            "อนุมัติผิด (ไม่อนุโลม)": tot_err,
            "ยอดอนุโลม": tot_tol,
        })

    tg_total_work = sum(float(m.get("total", 0) or 0) for m in tg_all_curr)
    tg_total_days = sum(float(m.get("work_days", 0) or 0) for m in tg_all_curr)
    tg_dept_avg = (tg_total_work / tg_total_days) if tg_total_days > 0 else 0.0
    tg_prev_work = sum(float(m.get("total", 0) or 0) for m in tg_all_prev)
    tg_total_err = sum(float(m.get("qc_err", 0) or 0) for m in tg_all_curr)
    tg_total_tol = sum(float(m.get("qc_tol", 0) or 0) for m in tg_all_curr)

    # TG Ranking (no weights, strictly Product / Day descending, no '#' symbols)
    tg_ranked_list = sorted(
        tg_all_curr,
        key=lambda x: float(x.get("prod_day", 0) or 0),
        reverse=True,
    )
    tg_ranking_rows = []
    for i, m in enumerate(tg_ranked_list, start=1):
        tg_ranking_rows.append({
            "อันดับ": i,
            "ชื่อเล่น — ชื่อ-นามสกุล": f"{m.get('nickname', '')} — {m.get('full_name', '')}",
            "ทีม": m.get("team", ""),
            "วันทำงาน": float(m.get("work_days", 0) or 0),
            "ปริมาณงานรวม": float(m.get("total", 0) or 0),
            "Product / Day": float(m.get("prod_day", 0) or 0),
            "อนุมัติผิด (ไม่อนุโลม)": float(m.get("qc_err", 0) or 0),
            "ยอดอนุโลม": float(m.get("qc_tol", 0) or 0),
        })

    # TG Error Ranking DESC strictly by qc_err; total err rate = (qc_err + qc_tol) / total * 100
    tg_err_list = sorted(
        tg_all_curr,
        key=lambda x: (float(x.get("qc_err", 0) or 0), float(x.get("qc_tol", 0) or 0)),
        reverse=True,
    )
    tg_err_rows = []
    for i, m in enumerate(tg_err_list, start=1):
        qerr = float(m.get("qc_err", 0) or 0)
        qtol = float(m.get("qc_tol", 0) or 0)
        tot = float(m.get("total", 0) or 0)
        rate = ((qerr + qtol) / tot * 100.0) if tot > 0 else 0.0
        tg_err_rows.append({
            "อันดับ": i,
            "ชื่อเล่น — ชื่อ-นามสกุล": f"{m.get('nickname', '')} — {m.get('full_name', '')}",
            "ทีม": m.get("team", ""),
            "อนุมัติผิด (ไม่อนุโลม)": qerr,
            "ยอดอนุโลม": qtol,
            "ปริมาณงานรวม": tot,
            "อัตราอนุมัติผิดรวม (%)": round(rate, 3),
        })

    # ---- Section 3: Temp Employees ----
    temp_all_curr: list[dict[str, Any]] = []
    temp_group_rows: list[dict[str, Any]] = []
    for gkey, glabel in temp_data.get("groups", []):
        gm = temp_data.get("current", {}).get(gkey, [])
        temp_all_curr.extend(gm)
        gtot = sum(float(x.get("total_approved", 0) or 0) for x in gm)
        gdays = sum(float(x.get("work_days", 0) or 0) for x in gm)
        gerr = sum(float(x.get("qc_total", 0) or 0) for x in gm)
        temp_group_rows.append({
            "กลุ่ม": glabel,
            "จำนวนคน": len(gm),
            "วันทำงานรวม": gdays,
            "อนุมัติรวม": gtot,
            "เฉลี่ย/วัน": (gtot / gdays) if gdays > 0 else 0.0,
            "ยอดผิด QC": gerr,
        })

    temp_total_approved = sum(float(x.get("total_approved", 0) or 0) for x in temp_all_curr)
    temp_total_days = sum(float(x.get("work_days", 0) or 0) for x in temp_all_curr)
    temp_total_err = sum(float(x.get("qc_total", 0) or 0) for x in temp_all_curr)
    temp_avg_day = (temp_total_approved / temp_total_days) if temp_total_days > 0 else 0.0
    temp_scored = score_temp_employees(temp_all_curr, min_days_main=10)
    temp_main = temp_scored.get("ranked_main", [])
    temp_special = temp_scored.get("ranked_special", [])

    def _fmt_temp_rank_df(rows: list[dict[str, Any]], prefix: str = "") -> pd.DataFrame:
        out = []
        for idx, r in enumerate(rows, start=1):
            rk = f"{prefix}{idx}" if prefix else str(idx)
            out.append({
                "อันดับ": rk,
                "ชื่อ-นามสกุล": r.get("full_name", ""),
                "วันทำงาน": float(r.get("work_days", 0) or 0),
                "เฉลี่ย/วัน": float(r.get("avg_day", 0) or 0),
                "ยอดผิด QC": float(r.get("qc_total", 0) or 0),
                "มาทำงาน (10%)": round(float(r.get("score_att", 0) or 0), 2),
                "อนุมัติ (25%)": round(float(r.get("score_app", 0) or 0), 2),
                "ยอดผิด QC (65%)": round(float(r.get("score_qc", 0) or 0), 2),
                "คะแนนรวม (%)": round(float(r.get("score_total", 0) or 0), 2),
            })
        return pd.DataFrame(out)

    # Temp Error Ranking DESC strictly by qc_total (full Thai names, no '#')
    temp_err_list = sorted(
        temp_all_curr,
        key=lambda x: float(x.get("qc_total", 0) or 0),
        reverse=True,
    )
    temp_err_rows = []
    for i, m in enumerate(temp_err_list, start=1):
        tot = float(m.get("total_approved", 0) or 0)
        qtot = float(m.get("qc_total", 0) or 0)
        rate = (qtot / tot * 100.0) if tot > 0 else 0.0
        temp_err_rows.append({
            "อันดับ": i,
            "ชื่อ-นามสกุล": m.get("full_name", ""),
            "วันทำงาน": float(m.get("work_days", 0) or 0),
            "อนุมัติรวม": tot,
            "ยอดผิด QC": qtot,
            "อัตราผิด (%)": round(rate, 3),
        })

    # ---- Section 4: QC Cost & Savings ----
    cost_months = cost_data.get("months", [])
    latest_cost = cost_months[-1] if cost_months else {"raw_label": "-", "t7": 0, "r1_r7": 0, "sla": 0}
    for cm in reversed(cost_months):
        if any(float(cm.get(k, 0) or 0) > 0 for k in ("t7", "r1_r7", "sla")):
            latest_cost = cm
            break

    # ---- Section 5: QC Team ----
    qct_curr = qc_team_data.get("current", [])
    qct_prev = qc_team_data.get("previous", [])
    qct_checked = sum(float(x.get("total", 0) or 0) for x in qct_curr)
    qct_prev_checked = sum(float(x.get("total", 0) or 0) for x in qct_prev)
    qct_t7 = sum(float(x.get("t7", 0) or 0) for x in qct_curr)
    qct_r = sum(float(x.get("r1_r10", 0) or 0) for x in qct_curr)
    qct_days = sum(float(x.get("work_days", 0) or 0) for x in qct_curr)
    qct_found_err = sum(float(x.get("found_err", 0) or 0) for x in qct_curr)
    qct_prev_err = sum(float(x.get("found_err", 0) or 0) for x in qct_prev)
    qct_avg_pd = (qct_checked / qct_days) if qct_days > 0 else 0.0

    qct_sorted = sorted(qct_curr, key=lambda x: float(x.get("prod_day", 0) or 0), reverse=True)
    qct_rows = []
    for i, m in enumerate(qct_sorted, start=1):
        tot = float(m.get("total", 0) or 0)
        qct_rows.append({
            "อันดับ": i,
            "ชื่อเล่น": m.get("nickname", ""),
            "ชื่อ-นามสกุล": m.get("full_name", ""),
            "T+7": float(m.get("t7", 0) or 0),
            "R1–R10": float(m.get("r1_r10", 0) or 0),
            "รวมทั้งหมด": tot,
            "เจอผิด": float(m.get("found_err", 0) or 0),
            "วันทำงาน": float(m.get("work_days", 0) or 0),
            "Product / Day": float(m.get("prod_day", 0) or 0),
        })
    # Add total row with blank วันทำงาน per user preference
    qct_rows.append({
        "อันดับ": "",
        "ชื่อเล่น": f"รวม / เฉลี่ย ({len(qct_curr)} คน)",
        "ชื่อ-นามสกุล": "",
        "T+7": qct_t7,
        "R1–R10": qct_r,
        "รวมทั้งหมด": qct_checked,
        "เจอผิด": qct_found_err,
        "วันทำงาน": None,
        "Product / Day": qct_avg_pd,
    })

    # Slide count estimate matching pptx_builder.py
    n_qc_topics = len(topic_names) if topic_names else 11
    n_teams = len(teams_data.get("teams", []))
    n_temp_groups = len(temp_data.get("groups", []))
    est_slides = (
        1  # cover
        + 1  # agenda
        + n_qc_topics * 3
        + n_teams
        + (1 + n_temp_groups)
        + 4  # temp ranking
        + 3  # tg ranking
        + 6  # error ranking
        + 1  # qc cost
        + 1  # qc team
    )

    return {
        "target_month": target_month,
        "month_th": month_th,
        "month_full_th": month_full_th,
        "month_short_th": month_short_th,
        "trend_months": trend_months,
        "trend_labels": [format_month_short_th(ym) for ym in trend_months],
        "est_slides": est_slides,
        "qc": {
            "raw": qc_data,
            "topic_names": topic_names,
            "t7_total": t7_total,
            "t7_pct_chg": _pct_change(t7_total, t7_prev_total),
        },
        "tg": {
            "raw": teams_data,
            "member_count": len(tg_all_curr),
            "team_count": n_teams,
            "total_work": tg_total_work,
            "pct_chg": _pct_change(tg_total_work, tg_prev_work),
            "total_days": tg_total_days,
            "dept_avg": tg_dept_avg,
            "total_err": tg_total_err,
            "total_tol": tg_total_tol,
            "team_summary_df": pd.DataFrame(team_summary_rows),
            "ranking_df": pd.DataFrame(tg_ranking_rows),
            "error_df": pd.DataFrame(tg_err_rows),
        },
        "temp": {
            "raw": temp_data,
            "member_count": len(temp_all_curr),
            "main_count": len(temp_main),
            "special_count": len(temp_special),
            "total_approved": temp_total_approved,
            "total_days": temp_total_days,
            "avg_day": temp_avg_day,
            "total_err": temp_total_err,
            "zero_err_count": sum(1 for x in temp_all_curr if float(x.get("qc_total", 0) or 0) == 0),
            "group_df": pd.DataFrame(temp_group_rows),
            "main_rank_df": _fmt_temp_rank_df(temp_main),
            "special_rank_df": _fmt_temp_rank_df(temp_special, prefix="S"),
            "error_df": pd.DataFrame(temp_err_rows),
        },
        "cost": {
            "raw": cost_data,
            "latest": latest_cost,
            "months": cost_months,
            "baseline": cost_data.get("baseline", {}),
            "prev_year": cost_data.get("prev_year", "2568"),
            "curr_year": cost_data.get("curr_year", "2569"),
        },
        "qc_team": {
            "raw": qc_team_data,
            "member_count": len(qct_curr),
            "checked_total": qct_checked,
            "checked_pct_chg": _pct_change(qct_checked, qct_prev_checked),
            "t7_total": qct_t7,
            "r_total": qct_r,
            "total_days": qct_days,
            "avg_pd": qct_avg_pd,
            "found_err": qct_found_err,
            "err_pct_chg": _pct_change(qct_found_err, qct_prev_err),
            "df": pd.DataFrame(qct_rows),
            "sorted_members": qct_sorted,
        },
    }
