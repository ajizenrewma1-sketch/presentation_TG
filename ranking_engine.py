"""ranking_engine.py — Weighted performance ranking calculator for Temp & TG teams."""
from __future__ import annotations

from typing import Any


def score_temp_employees(members: list[dict[str, Any]], min_days_main: int = 10) -> dict[str, Any]:
    """
    Compute weighted score for Temp employees:
      1. การมาทำงาน (10%): (work_days / 20) * 10   [uncapped -> >20 days gets >10%]
      2. การอนุมัติ (25%): (avg_day / 4500) * 25    [uncapped -> >4500/day gets >25%]
      3. ยอดผิด QC (65%):  65 * (1 - err_rate / max_err_rate)  [0 errors = 65% max, never >65%]
         where err_rate = qc_total / total_approved

    Ranking split rule:
      - Main group (work_days >= 10): ranked #1..N (eligible for Top 3 & Top 10)
      - Special group (work_days 1..9): ranked separately after main group (excluded from Top 10)
    """
    max_err_rate = 0.0
    for m in members:
        er = (m["qc_total"] / m["total_approved"]) if m["total_approved"] > 0 else 0.0
        if er > max_err_rate:
            max_err_rate = er

    main_group: list[dict[str, Any]] = []
    special_group: list[dict[str, Any]] = []

    for m in members:
        s_att = (m["work_days"] / 20.0) * 10.0
        s_app = (m["avg_day"] / 4500.0) * 25.0
        err_rate = (m["qc_total"] / m["total_approved"]) if m["total_approved"] > 0 else 0.0
        if m["qc_total"] <= 0 or max_err_rate <= 0:
            s_qc = 65.0
        else:
            s_qc = max(0.0, 65.0 * (1.0 - err_rate / max_err_rate))
        total_score = s_att + s_app + s_qc

        row = dict(m)
        row.update({
            "score_att": s_att,
            "score_app": s_app,
            "score_qc": s_qc,
            "err_rate_pct": err_rate * 100.0,
            "score_total": total_score,
            "is_special": m["work_days"] < min_days_main,
        })
        if row["is_special"]:
            special_group.append(row)
        else:
            main_group.append(row)

    main_group.sort(key=lambda r: (r["score_total"], r["avg_day"], -r["qc_total"]), reverse=True)
    for i, row in enumerate(main_group, start=1):
        row["rank"] = i

    special_group.sort(key=lambda r: (r["score_total"], r["avg_day"], -r["qc_total"]), reverse=True)
    for i, row in enumerate(special_group, start=1):
        row["rank"] = i  # independent rank inside special group

    return {
        "max_err_rate_pct": max_err_rate * 100.0,
        "ranked_main": main_group,
        "ranked_special": special_group,
        "ranked": main_group + special_group,
    }
