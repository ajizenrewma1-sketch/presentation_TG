"""data_loader_mlpr.py — Load monthly YYYY-MM T+7 / R1-R10 sheets from MLPR workbook."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import openpyxl

MONTH_SHEET_RE = re.compile(r"^(\d{4})-(\d{2})$")

THAI_MONTHS_FULL = {
    1: "มกราคม", 2: "กุมภาพันธ์", 3: "มีนาคม", 4: "เมษายน",
    5: "พฤษภาคม", 6: "มิถุนายน", 7: "กรกฎาคม", 8: "สิงหาคม",
    9: "กันยายน", 10: "ตุลาคม", 11: "พฤศจิกายน", 12: "ธันวาคม",
}

THAI_MONTHS_SHORT = {
    1: "ม.ค.", 2: "ก.พ.", 3: "มี.ค.", 4: "เม.ย.",
    5: "พ.ค.", 6: "มิ.ย.", 7: "ก.ค.", 8: "ส.ค.",
    9: "ก.ย.", 10: "ต.ค.", 11: "พ.ย.", 12: "ธ.ค.",
}

# Fixed row offsets for each block inside T7_ต้นแบบ / YYYY-MM sheets
BLOCK_STARTS = {
    "non_tol": 7,    # 1. ยอดผิดไม่อนุโลม (R7-R17)
    "tol": 23,       # 2. ยอดผิดอนุโลมต่อวัน (R23-R33)
    "qc_total": 39,  # 3. ยอดตรวจสอบ QC (R39-R49)
    "err_total": 55, # 4. ยอดผิดรวม (R55-R65)
    "accuracy": 71,  # 5. % ความถูกต้องรายวัน (R71-R81)
}
TOPICS_COUNT = 11


def _to_num(val: Any) -> float:
    if val is None or val == "" or str(val).strip() == "-":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).replace(",", "").strip())
    except ValueError:
        return 0.0


def format_month_th(ym: str, short: bool = False) -> str:
    m = MONTH_SHEET_RE.match(ym)
    if not m:
        return ym
    year, month = int(m.group(1)), int(m.group(2))
    name = THAI_MONTHS_SHORT[month] if short else THAI_MONTHS_FULL[month]
    return f"{name} {year}"


def format_month_only_th(ym: str) -> str:
    m = MONTH_SHEET_RE.match(ym)
    if not m:
        return ym
    return THAI_MONTHS_FULL[int(m.group(2))]


def list_available_months(wb) -> list[str]:
    """Return sorted list of YYYY-MM sheet names (excluding T7_ต้นแบบ)."""
    months = [s for s in wb.sheetnames if MONTH_SHEET_RE.match(s)]
    return sorted(months)


def load_topic_names(wb) -> dict[str, str]:
    """Read T+7 and R1-R10 Thai descriptions from '1_ตั้งค่ารายชื่อ'."""
    names: dict[str, str] = {}
    if "1_ตั้งค่ารายชื่อ" not in wb.sheetnames:
        return names
    ws = wb["1_ตั้งค่ารายชื่อ"]
    for r in range(4, ws.max_row + 1):
        code = ws.cell(r, 7).value
        desc = ws.cell(r, 8).value
        if code and str(code).strip() in {
            "T+7", "R1", "R2", "R3", "R4", "R5", "R6", "R7", "R8", "R9", "R10"
        }:
            names[str(code).strip()] = str(desc or "").strip()
    return names


def _parse_month_sheet(ws) -> dict[str, dict[str, Any]]:
    """Extract all 11 topics from one YYYY-MM sheet."""
    # Detect active day columns from Row 6 (starting col 4)
    day_cols: list[tuple[int, int]] = []
    for c in range(4, ws.max_column + 1):
        v = ws.cell(6, c).value
        if isinstance(v, (int, float)) and 1 <= int(v) <= 31:
            day_cols.append((int(v), c))

    topics: dict[str, dict[str, Any]] = {}
    for i in range(TOPICS_COUNT):
        code = str(ws.cell(BLOCK_STARTS["non_tol"] + i, 2).value or "").strip()
        if not code:
            continue

        entry: dict[str, Any] = {
            "code": code,
            "days": [d for d, _ in day_cols],
        }
        for key, start_row in BLOCK_STARTS.items():
            r = start_row + i
            total_val = _to_num(ws.cell(r, 3).value)
            daily_vals = [_to_num(ws.cell(r, c).value) for _, c in day_cols]
            if key == "accuracy":
                entry["accuracy_avg"] = total_val
                entry["accuracy_daily"] = daily_vals
            else:
                entry[f"{key}_total"] = total_val
                entry[f"{key}_daily"] = daily_vals

        topics[code] = entry
    return topics


def load_mlpr_qc_data(xlsx_path: str | Path, target_month: str) -> dict[str, Any]:
    """Load target_month plus up to 2 preceding available months."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    all_months = list_available_months(wb)
    if target_month not in all_months:
        raise ValueError(f"ไม่พบชีต '{target_month}' (มี: {all_months})")

    idx = all_months.index(target_month)
    trend_months = all_months[max(0, idx - 2): idx + 1]
    topic_names = load_topic_names(wb)

    monthly_data = {m: _parse_month_sheet(wb[m]) for m in trend_months}
    return {
        "target_month": target_month,
        "trend_months": trend_months,
        "all_months": all_months,
        "topic_names": topic_names,
        "monthly_data": monthly_data,
    }
