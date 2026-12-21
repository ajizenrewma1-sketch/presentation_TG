"""data_loader_qc_team.py — Load monthly QC team performance from sheet '5_กรอก_ทีม_QC'."""
from __future__ import annotations

import datetime
from pathlib import Path
from typing import Any

import openpyxl

THAI_MONTHS_FULL = [
    "", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
    "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม",
]


def _num(v: Any) -> float:
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def _to_ym(dt: Any) -> str:
    if isinstance(dt, (datetime.datetime, datetime.date)):
        return f"{dt.year:04d}-{dt.month:02d}"
    s = str(dt).strip()
    return s[:7] if len(s) >= 7 else s


def load_qc_team_data(xlsx_path: str | Path, target_month: str) -> dict[str, Any]:
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    ws = wb["5_กรอก_ทีม_QC"]

    by_month: dict[str, list[dict[str, Any]]] = {}
    for r in range(5, ws.max_row + 1):
        dt = ws.cell(r, 1).value
        name = ws.cell(r, 2).value
        if dt is None or name is None or str(name).strip() == "":
            continue
        ym = _to_ym(dt)
        t7 = _num(ws.cell(r, 5).value)
        r110 = _num(ws.cell(r, 6).value)
        total = _num(ws.cell(r, 7).value) or (t7 + r110)
        found_err = _num(ws.cell(r, 8).value)
        work_days = _num(ws.cell(r, 9).value)
        prod_day = _num(ws.cell(r, 10).value) or (total / work_days if work_days > 0 else 0.0)
        share_pct = _num(ws.cell(r, 11).value) * 100.0
        by_month.setdefault(ym, []).append({
            "full_name": str(name).strip(),
            "nickname": str(ws.cell(r, 3).value or name).strip(),
            "status": str(ws.cell(r, 4).value or "ทีม QC").strip(),
            "t7": t7,
            "r1_r10": r110,
            "total": total,
            "found_err": found_err,
            "work_days": work_days,
            "prod_day": prod_day,
            "share_pct": share_pct,
        })

    all_months = sorted(by_month.keys())
    prev_month = None
    if target_month in all_months:
        idx = all_months.index(target_month)
        if idx > 0:
            prev_month = all_months[idx - 1]

    m_num = int(target_month.split("-")[1])
    month_th = THAI_MONTHS_FULL[m_num] if 1 <= m_num <= 12 else target_month

    return {
        "target_month": target_month,
        "month_th": month_th,
        "prev_month": prev_month,
        "all_months": all_months,
        "current": by_month.get(target_month, []),
        "previous": by_month.get(prev_month, []) if prev_month else [],
    }
