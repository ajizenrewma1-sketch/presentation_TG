"""data_loader_cost.py — Load QC / SLA cost trend data from sheet '6_กรอก_ค่าใช้จ่าย_QC'."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import openpyxl

THAI_MONTHS_SHORT = [
    "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.",
    "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค.",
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


def _short_month_label(raw: str) -> tuple[str, int | None]:
    """Extract short Thai month label (e.g. 'ม.ค.') and optional 4-digit BE year (e.g. 2569)."""
    s = str(raw).strip()
    be_year = None
    m_yr = re.search(r"(\d{2,4})", s)
    if m_yr:
        y = int(m_yr.group(1))
        if y < 100:
            be_year = 2500 + y
        elif y >= 2400:
            be_year = y
        elif 2000 <= y < 2400:
            be_year = y + 543
    for tm in THAI_MONTHS_SHORT:
        if tm in s:
            return tm, be_year
    return s, be_year


def load_qc_cost_data(xlsx_path: str | Path) -> dict[str, Any]:
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    ws = wb["6_กรอก_ค่าใช้จ่าย_QC"]

    rows: list[dict[str, Any]] = []
    for r in range(5, ws.max_row + 1):
        lbl = ws.cell(r, 1).value
        if lbl is None or str(lbl).strip() == "":
            continue
        t7 = _num(ws.cell(r, 2).value)
        r17 = _num(ws.cell(r, 3).value)
        sla = _num(ws.cell(r, 4).value)
        rows.append({
            "raw_label": str(lbl).strip(),
            "t7": t7,
            "r1_r7": r17,
            "sla": sla,
        })

    if not rows:
        return {"prev_year": "2568", "curr_year": "2569", "baseline": {"t7": 0, "r1_r7": 0, "sla": 0}, "months": []}

    # First data row is ALWAYS previous-year baseline (per user rule)
    baseline = rows[0]
    month_rows = rows[1:]

    detected_year = None
    months = []
    for mr in month_rows:
        short_lbl, yr = _short_month_label(mr["raw_label"])
        if yr and detected_year is None:
            detected_year = yr
        months.append({
            "label": short_lbl,
            "raw_label": mr["raw_label"],
            "t7": mr["t7"],
            "r1_r7": mr["r1_r7"],
            "sla": mr["sla"],
        })

    curr_year = detected_year or 2569
    prev_year = curr_year - 1

    return {
        "prev_year": str(prev_year),
        "curr_year": str(curr_year),
        "baseline": baseline,
        "months": months,
    }
