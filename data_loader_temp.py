"""data_loader_temp.py — Load Temp employee monthly performance from '4_กรอก_พนักงาน_Temp'."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import openpyxl

from data_loader_mlpr import THAI_MONTHS_FULL

GROUP_DEFS = [
    ("1-9", "กลุ่ม 1–9 วัน", lambda d: 1 <= d <= 9),
    ("10-20", "กลุ่ม 10–20 วัน", lambda d: 10 <= d <= 20),
    ("21+", "กลุ่ม 21 วันขึ้นไป", lambda d: d >= 21),
]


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


def _group_key(work_days: float) -> str:
    for key, _, pred in GROUP_DEFS:
        if pred(work_days):
            return key
    return "1-9"


def load_temp_data(xlsx_path: str | Path, target_month: str) -> dict[str, Any]:
    """Read '4_กรอก_พนักงาน_Temp' grouped by month -> workday bracket -> employee list."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["4_กรอก_พนักงาน_Temp"]

    by_month_grp: dict[str, dict[str, list[dict[str, Any]]]] = {}
    for r in range(5, ws.max_row + 1):
        ym = _to_ym(ws.cell(r, 1).value)
        full_name = ws.cell(r, 2).value
        if not ym or not full_name:
            continue

        nick = str(ws.cell(r, 3).value or "").strip()
        if not nick:
            # Fallback to first token of full name if nickname missing
            nick = str(full_name).strip().split()[0]
        user_code = str(ws.cell(r, 4).value or "").strip()
        work_days = _num(ws.cell(r, 5).value)
        total_approved = _num(ws.cell(r, 6).value)
        avg_day = _num(ws.cell(r, 7).value) or (total_approved / work_days if work_days > 0 else 0.0)
        qc_total = _num(ws.cell(r, 8).value)

        grp = _group_key(work_days)
        emp = {
            "full_name": str(full_name).strip(),
            "nickname": nick,
            "user_code": user_code,
            "work_days": work_days,
            "total_approved": total_approved,
            "avg_day": avg_day,
            "qc_total": qc_total,
            "group": grp,
        }
        by_month_grp.setdefault(ym, {k: [] for k, _, _ in GROUP_DEFS})
        by_month_grp[ym][grp].append(emp)

    all_months = sorted(by_month_grp.keys())
    if target_month not in by_month_grp:
        raise ValueError(f"ไม่พบข้อมูลเดือน '{target_month}' ในชีต 4_กรอก_พนักงาน_Temp (มี: {all_months})")

    idx = all_months.index(target_month)
    prev_month = all_months[idx - 1] if idx > 0 else None
    month_num = int(target_month.split("-")[1]) if "-" in target_month else 0

    return {
        "target_month": target_month,
        "month_th": THAI_MONTHS_FULL.get(month_num, target_month),
        "prev_month": prev_month,
        "groups": [(k, lbl) for k, lbl, _ in GROUP_DEFS],
        "current": by_month_grp[target_month],
        "previous": by_month_grp.get(prev_month, {}) if prev_month else {},
    }
