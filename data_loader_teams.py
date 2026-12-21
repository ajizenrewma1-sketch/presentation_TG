"""data_loader_teams.py — Load main team monthly performance from '3_กรอก_พนักงานทีมหลัก'."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import openpyxl

from data_loader_mlpr import THAI_MONTHS_FULL


def _num(v: Any) -> float:
    if v is None or v == "" or str(v).strip() == "-":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except ValueError:
        return 0.0


def _to_ym(dt: Any) -> str:
    if dt is None:
        return ""
    if hasattr(dt, "strftime"):
        return dt.strftime("%Y-%m")
    s = str(dt).strip()
    return s[:7] if len(s) >= 7 else s


def load_main_team_data(xlsx_path: str | Path, target_month: str) -> dict[str, Any]:
    """Read '3_กรอก_พนักงานทีมหลัก' grouped by month -> team -> list of employee dicts."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["3_กรอก_พนักงานทีมหลัก"]

    by_month_team: dict[str, dict[str, list[dict[str, Any]]]] = {}
    for r in range(5, ws.max_row + 1):
        ym = _to_ym(ws.cell(r, 1).value)
        nick = ws.cell(r, 2).value
        team = ws.cell(r, 3).value
        if not ym or not nick or not team:
            continue

        mlpr = _num(ws.cell(r, 6).value)
        mnpr = _num(ws.cell(r, 7).value)
        reconf = _num(ws.cell(r, 8).value)
        log_v = _num(ws.cell(r, 9).value)
        txn = _num(ws.cell(r, 10).value)
        cctv = _num(ws.cell(r, 11).value)
        temp_q = _num(ws.cell(r, 12).value)
        escort = _num(ws.cell(r, 13).value)
        qc_err = _num(ws.cell(r, 14).value)
        qc_tol = _num(ws.cell(r, 15).value)
        total = _num(ws.cell(r, 16).value) or (mlpr + mnpr + reconf + log_v + txn + cctv + temp_q + escort)
        work_days = _num(ws.cell(r, 17).value)
        prod_day = _num(ws.cell(r, 18).value) or (total / work_days if work_days > 0 else 0.0)
        note = str(ws.cell(r, 19).value or "").strip()

        others = log_v + txn + cctv + temp_q + escort
        emp = {
            "nickname": str(nick).strip(),
            "full_name": str(ws.cell(r, 5).value or "").strip(),
            "team": str(team).strip(),
            "mlpr": mlpr,
            "mnpr": mnpr,
            "reconfirm": reconf,
            "others": others,
            "log": log_v,
            "txn": txn,
            "cctv": cctv,
            "temp_q": temp_q,
            "escort": escort,
            "qc_err": qc_err,
            "qc_tol": qc_tol,
            "total": total,
            "work_days": work_days,
            "prod_day": prod_day,
            "note": note,
        }
        by_month_team.setdefault(ym, {}).setdefault(emp["team"], []).append(emp)

    all_months = sorted(by_month_team.keys())
    if target_month not in by_month_team:
        raise ValueError(f"ไม่พบข้อมูลเดือน '{target_month}' ในชีต 3_กรอก_พนักงานทีมหลัก (มี: {all_months})")

    idx = all_months.index(target_month)
    prev_month = all_months[idx - 1] if idx > 0 else None
    teams = sorted(by_month_team[target_month].keys())

    month_num = int(target_month.split("-")[1]) if "-" in target_month else 0
    return {
        "target_month": target_month,
        "month_th": THAI_MONTHS_FULL.get(month_num, target_month),
        "prev_month": prev_month,
        "all_months": all_months,
        "teams": teams,
        "current": by_month_team[target_month],
        "previous": by_month_team.get(prev_month, {}) if prev_month else {},
    }
