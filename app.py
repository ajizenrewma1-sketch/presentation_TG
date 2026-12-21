"""app.py — MLPR Slide System: Blue-White Liquid Glass Streamlit Dashboard & PPTX Generator."""
from __future__ import annotations

import hashlib
import html
import re
import tempfile
from pathlib import Path
from typing import Any

import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st

from dashboard_data import format_month_full_th, load_dashboard_bundle
from pptx_builder import (
    DEFAULT_QC_TOPICS,
    build_full_presentation,
    get_available_months_from_excel,
)

st.set_page_config(
    page_title="MLPR Slide System — รายงานผลประกอบการประจำเดือน",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------------------------------------------------------------------------
# Blue-White Liquid Glass CSS (with Material Icon protection!)
# ---------------------------------------------------------------------------
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Noto+Sans+Thai:wght@400;500;600;700;800&display=swap');

:root {
  --navy-deep: #142B4F;
  --navy: #1E3A6D;
  --blue: #2563EB;
  --blue-bright: #3B82F6;
  --sky: #0EA5E9;
  --sky-soft: #E0F2FE;
  --bg-top: #F2F7FD;
  --bg-mid: #EBF3FC;
  --bg-bot: #F7FAFF;
  --card-bg: rgba(255, 255, 255, 0.90);
  --card-border: rgba(203, 222, 245, 0.82);
  --text-main: #162A4A;
  --text-muted: #5C7290;
  --green-bg: #DCFCE7;
  --green-fg: #15803D;
  --rose-bg: #FFE4E6;
  --rose-fg: #BE123C;
  --amber-bg: #FEF3C7;
  --amber-fg: #B45309;
  --teal: #0D9488;
}

html {
  scroll-behavior: smooth;
}

/* Apply Thai font without clobbering Streamlit Material Symbols icons */
html, body, .stApp, p, h1, h2, h3, h4, label, input, select, textarea,
button:not([data-testid*="Icon"]),
.stMarkdown, .stMarkdown p, .stMarkdown li, .stMarkdown strong,
[data-testid="stSidebar"] p, [data-testid="stSidebar"] label,
[data-testid="stExpander"] summary p {
  font-family: 'Noto Sans Thai', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif !important;
}

/* Explicitly preserve Streamlit Material icon font (fixes 'arrow_right' overlap!) */
[data-testid="stIconMaterial"],
.material-symbols-rounded,
.material-icons,
[data-testid="stExpanderToggleIcon"] {
  font-family: 'Material Symbols Rounded', 'Material Icons' !important;
  font-weight: normal !important;
  font-style: normal !important;
}

.stApp {
  background:
    radial-gradient(circle at 12% 8%, rgba(186, 220, 255, 0.55), transparent 36%),
    radial-gradient(circle at 88% 12%, rgba(204, 232, 255, 0.65), transparent 40%),
    radial-gradient(circle at 75% 88%, rgba(219, 234, 254, 0.60), transparent 38%),
    linear-gradient(155deg, var(--bg-top) 0%, var(--bg-mid) 52%, var(--bg-bot) 100%);
  color: var(--text-main);
}

.block-container {
  padding-top: 1.1rem !important;
  padding-bottom: 4.5rem !important;
  max-width: 1440px;
}

[data-testid="stSidebar"] {
  background: rgba(255, 255, 255, 0.88) !important;
  backdrop-filter: blur(18px);
  border-right: 1px solid rgba(191, 219, 254, 0.72) !important;
  box-shadow: 4px 0 24px rgba(20, 43, 79, 0.04);
}
[data-testid="stSidebar"] .block-container {
  padding-top: 1rem !important;
}

#MainMenu { visibility: hidden; }
footer { visibility: hidden; }
header[data-testid="stHeader"] { background: transparent !important; }

/* Fix expander header spacing */
[data-testid="stExpander"] details {
  border-radius: 12px !important;
  border: 1px solid rgba(203, 222, 245, 0.85) !important;
  background: rgba(248, 251, 255, 0.85) !important;
}
[data-testid="stExpander"] summary {
  padding: 0.45rem 0.7rem !important;
}

/* Sidebar brand */
.sb-brand {
  display: flex;
  align-items: center;
  gap: 11px;
  padding: 6px 2px 14px 2px;
  border-bottom: 1px solid rgba(203, 222, 245, 0.7);
  margin-bottom: 12px;
}
.sb-logo {
  width: 40px;
  height: 40px;
  border-radius: 12px;
  background: linear-gradient(135deg, #1E3A6D 0%, #2563EB 65%, #0EA5E9 100%);
  color: #FFFFFF;
  font-weight: 800;
  font-size: 16px;
  display: flex;
  align-items: center;
  justify-content: center;
  letter-spacing: -0.5px;
  box-shadow: 0 6px 14px rgba(37, 99, 235, 0.28);
  flex-shrink: 0;
}
.sb-title {
  font-size: 15px;
  font-weight: 800;
  color: var(--navy-deep);
  line-height: 1.15;
}
.sb-sub {
  font-size: 11px;
  color: var(--text-muted);
  margin-top: 2px;
}
.sb-section-label {
  font-size: 11px;
  font-weight: 700;
  color: var(--text-muted);
  letter-spacing: 0.04em;
  text-transform: uppercase;
  margin: 12px 0 6px 0;
}
.sb-status-pill {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  padding: 4px 10px;
  border-radius: 999px;
  font-size: 11.5px;
  font-weight: 600;
  background: var(--green-bg);
  color: var(--green-fg);
  margin-top: 4px;
}
.sb-status-pill.warn {
  background: var(--amber-bg);
  color: var(--amber-fg);
}

/* Quick jump nav */
.sb-nav {
  display: flex;
  flex-direction: column;
  gap: 5px;
  margin-top: 6px;
}
.sb-nav a {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 7px 10px;
  border-radius: 10px;
  text-decoration: none;
  font-size: 12.5px;
  font-weight: 600;
  color: var(--navy);
  background: rgba(241, 246, 253, 0.85);
  border: 1px solid rgba(219, 234, 254, 0.9);
  transition: all 0.16s ease;
}
.sb-nav a:hover {
  background: linear-gradient(90deg, #E0EEFF, #F0F7FF);
  border-color: #93C5FD;
  color: var(--blue);
  transform: translateX(2px);
}
.sb-nav .nav-num {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 20px;
  height: 20px;
  border-radius: 6px;
  background: #DBEAFE;
  color: var(--navy);
  font-size: 10.5px;
  font-weight: 800;
  flex-shrink: 0;
}

/* Hero Banner */
.hero-card {
  position: relative;
  border-radius: 22px;
  padding: 26px 26px 22px 26px;
  background:
    radial-gradient(circle at 86% 18%, rgba(56, 189, 248, 0.45), transparent 44%),
    radial-gradient(circle at 12% 92%, rgba(96, 165, 250, 0.30), transparent 48%),
    linear-gradient(135deg, #102344 0%, #1E3A6D 52%, #2563EB 100%);
  color: #FFFFFF;
  box-shadow: 0 18px 40px rgba(20, 43, 79, 0.22);
  min-height: 256px;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  overflow: hidden;
  border: 1px solid rgba(255, 255, 255, 0.18);
}
.hero-pill {
  display: inline-flex;
  align-items: center;
  gap: 7px;
  padding: 5px 13px;
  border-radius: 999px;
  background: rgba(255, 255, 255, 0.16);
  border: 1px solid rgba(255, 255, 255, 0.25);
  backdrop-filter: blur(8px);
  font-size: 12px;
  font-weight: 600;
  color: #F0F9FF;
  width: fit-content;
}
.hero-dot {
  width: 8px;
  height: 8px;
  border-radius: 999px;
  background: #34D399;
  box-shadow: 0 0 8px #34D399;
}
.hero-title {
  font-size: 30px;
  font-weight: 800;
  line-height: 1.15;
  margin: 14px 0 4px 0;
  letter-spacing: -0.02em;
  color: #FFFFFF;
}
.hero-month {
  font-size: 15.5px;
  font-weight: 600;
  color: #E0F2FE;
  margin-bottom: 14px;
}
.hero-meta {
  font-size: 12px;
  color: rgba(224, 242, 254, 0.88);
  line-height: 1.55;
}

/* Status Panel */
.glass-panel {
  background: var(--card-bg);
  backdrop-filter: blur(18px);
  border: 1px solid var(--card-border);
  border-radius: 22px;
  padding: 20px 22px;
  box-shadow: 0 12px 30px rgba(30, 58, 109, 0.06);
  min-height: 256px;
}
.panel-hdr {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  margin-bottom: 14px;
}
.panel-title {
  font-size: 16.5px;
  font-weight: 800;
  color: var(--navy-deep);
  margin: 0;
  line-height: 1.25;
}
.panel-sub {
  font-size: 11.8px;
  color: var(--text-muted);
  margin-top: 2px;
}
.ready-badge {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  padding: 4px 12px;
  border-radius: 999px;
  background: var(--green-bg);
  color: var(--green-fg);
  font-size: 11.8px;
  font-weight: 700;
  white-space: nowrap;
}
.ready-badge.blue { background: #DBEAFE; color: #1D4ED8; }
.ready-badge.rose { background: var(--rose-bg); color: var(--rose-fg); }

.status-grid {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 10px;
}
.mini-card {
  display: block;
  text-decoration: none !important;
  background: rgba(248, 251, 255, 0.96);
  border: 1px solid rgba(209, 226, 248, 0.85);
  border-radius: 14px;
  padding: 10px 12px;
  transition: all 0.16s ease;
}
.mini-card:hover {
  border-color: #60A5FA;
  background: #FFFFFF;
  box-shadow: 0 8px 18px rgba(37, 99, 235, 0.10);
  transform: translateY(-1px);
}
.mini-top {
  display: flex;
  justify-content: space-between;
  align-items: center;
  margin-bottom: 3px;
}
.mini-tag { font-size: 10.2px; color: var(--text-muted); font-weight: 600; }
.mini-ok { font-size: 10px; font-weight: 700; color: var(--green-fg); }
.mini-name { font-size: 12px; font-weight: 700; color: var(--navy); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.mini-val { font-size: 14.5px; font-weight: 800; color: var(--navy-deep); margin-top: 2px; }

/* Section Header */
.sec-hdr {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin: 22px 0 12px 0;
  padding-top: 6px;
}
.sec-hdr-left { display: flex; align-items: center; gap: 12px; }
.sec-badge {
  width: 34px;
  height: 34px;
  border-radius: 11px;
  background: linear-gradient(135deg, #1E3A6D 0%, #2563EB 100%);
  color: #FFFFFF;
  font-weight: 800;
  font-size: 13px;
  display: flex;
  align-items: center;
  justify-content: center;
  box-shadow: 0 6px 14px rgba(37, 99, 235, 0.25);
  flex-shrink: 0;
}
.sec-badge.alert {
  background: linear-gradient(135deg, #BE123C 0%, #F97316 100%);
  box-shadow: 0 6px 14px rgba(225, 29, 72, 0.22);
}
.sec-badge.teal {
  background: linear-gradient(135deg, #0F766E 0%, #0EA5E9 100%);
  box-shadow: 0 6px 14px rgba(14, 165, 233, 0.22);
}
.sec-title { font-size: 18px; font-weight: 800; color: var(--navy-deep); line-height: 1.2; }
.sec-sub { font-size: 12px; color: var(--text-muted); margin-top: 1px; }

/* KPI Card */
.kpi-card {
  background: rgba(255, 255, 255, 0.92);
  backdrop-filter: blur(14px);
  border: 1px solid rgba(203, 222, 245, 0.85);
  border-radius: 18px;
  padding: 15px 18px;
  box-shadow: 0 8px 22px rgba(30, 58, 109, 0.05);
  height: 100%;
}
.kpi-label { font-size: 12px; font-weight: 600; color: var(--text-muted); margin-bottom: 4px; }
.kpi-val { font-size: 27px; font-weight: 800; color: var(--navy-deep); line-height: 1.15; letter-spacing: -0.02em; }
.kpi-chip {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 3px 9px;
  border-radius: 999px;
  font-size: 11px;
  font-weight: 700;
  margin-top: 7px;
}
.kpi-chip.up { background: var(--green-bg); color: var(--green-fg); }
.kpi-chip.down { background: var(--rose-bg); color: var(--rose-fg); }
.kpi-chip.info { background: #E0F2FE; color: #0369A1; }
.kpi-chip.muted { background: #F1F5F9; color: #475569; }

/* Card Wrapper */
div[data-testid="stVerticalBlockBorderWrapper"] {
  background: rgba(255, 255, 255, 0.92) !important;
  backdrop-filter: blur(14px);
  border: 1px solid rgba(203, 222, 245, 0.85) !important;
  border-radius: 18px !important;
  box-shadow: 0 10px 26px rgba(30, 58, 109, 0.055) !important;
  padding: 14px 16px 12px 16px !important;
}

/* Custom Beautiful Blue-White Glass Tables */
.glass-tbl-wrap {
  width: 100%;
  overflow-x: auto;
  overflow-y: auto;
  border-radius: 13px;
  border: 1px solid rgba(203, 222, 245, 0.85);
  background: #FFFFFF;
}
.glass-tbl {
  width: 100%;
  border-collapse: separate;
  border-spacing: 0;
  font-size: 12.6px;
  color: #1E293B;
  font-family: 'Noto Sans Thai', sans-serif !important;
}
.glass-tbl thead th {
  position: sticky;
  top: 0;
  z-index: 2;
  background: linear-gradient(180deg, #EFF6FF 0%, #E2EEFC 100%);
  color: #1E3A6D;
  font-weight: 700;
  font-size: 12px;
  padding: 10px 12px;
  border-bottom: 1.5px solid #BFDBFE;
  white-space: nowrap;
}
.glass-tbl tbody td {
  padding: 9px 12px;
  border-bottom: 1px solid #EDF3FA;
  vertical-align: middle;
  font-variant-numeric: tabular-nums;
}
.glass-tbl tbody tr:last-child td {
  border-bottom: none;
}
.glass-tbl tbody tr:nth-child(even) {
  background: #F9FCFF;
}
.glass-tbl tbody tr:hover {
  background: #EFF6FF !important;
}
.glass-tbl tbody tr.total-row {
  background: linear-gradient(90deg, #E8F1FD 0%, #EFF6FF 100%) !important;
  font-weight: 800;
  color: #142B4F;
}
.glass-tbl tbody tr.total-row td {
  border-top: 1.5px solid #93C5FD;
  padding: 10px 12px;
}
.t-left { text-align: left; }
.t-center { text-align: center; }
.t-right { text-align: right; }
.t-bold { font-weight: 700; color: #142B4F; }

.rk-pill {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 26px;
  height: 22px;
  padding: 0 7px;
  border-radius: 999px;
  font-size: 11px;
  font-weight: 800;
}
.rk-1 { background: #FEF3C7; color: #B45309; border: 1px solid #FCD34D; }
.rk-2 { background: #E2E8F0; color: #334155; border: 1px solid #CBD5E1; }
.rk-3 { background: #FFEDD5; color: #C2410C; border: 1px solid #FDBA74; }
.rk-n { background: #EFF6FF; color: #1E3A6D; }
.rk-err1 { background: #FFE4E6; color: #BE123C; border: 1px solid #FDA4AF; }
.rk-err2 { background: #FFEDD5; color: #C2410C; border: 1px solid #FDBA74; }
.rk-err3 { background: #FEF3C7; color: #B45309; border: 1px solid #FCD34D; }

.team-pill {
  display: inline-block;
  padding: 2px 9px;
  border-radius: 999px;
  font-size: 11.2px;
  font-weight: 700;
  background: #E0F2FE;
  color: #0369A1;
  white-space: nowrap;
}
.score-pill {
  display: inline-block;
  padding: 2px 8px;
  border-radius: 999px;
  font-size: 11.2px;
  font-weight: 700;
  background: #DBEAFE;
  color: #1D4ED8;
}
.err-text { color: #BE123C; font-weight: 700; }

/* QC Example status pill strip */
.ex-strip {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
  margin: 6px 0 12px 0;
}
.ex-pill {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  padding: 4px 10px;
  border-radius: 999px;
  font-size: 11.5px;
  font-weight: 700;
  background: #F1F5F9;
  color: #475569;
  border: 1px solid #E2E8F0;
}
.ex-pill.active {
  background: #DBEAFE;
  color: #1D4ED8;
  border-color: #93C5FD;
}
.ex-pill.filled {
  background: #DCFCE7;
  color: #15803D;
  border-color: #86EFAC;
}

/* Buttons */
.stDownloadButton > button, .stButton > button[kind="primary"] {
  background: #FFFFFF !important;
  color: #1E3A6D !important;
  border: 1px solid rgba(147, 197, 253, 0.85) !important;
  border-radius: 14px !important;
  font-weight: 800 !important;
  padding: 0.62rem 1rem !important;
  box-shadow: 0 8px 18px rgba(16, 35, 68, 0.16) !important;
  transition: all 0.16s ease !important;
}
.stDownloadButton > button:hover, .stButton > button[kind="primary"]:hover {
  background: #EFF6FF !important;
  border-color: #3B82F6 !important;
  color: #1D4ED8 !important;
  transform: translateY(-1px);
}

/* Floating Go To Top Button */
.go-top-btn {
  position: fixed;
  right: 26px;
  bottom: 24px;
  z-index: 9999;
  display: inline-flex;
  align-items: center;
  gap: 6px;
  padding: 10px 16px;
  border-radius: 999px;
  background: linear-gradient(135deg, #1E3A6D 0%, #2563EB 100%);
  color: #FFFFFF !important;
  text-decoration: none !important;
  font-size: 12.5px;
  font-weight: 700;
  box-shadow: 0 10px 24px rgba(30, 58, 109, 0.30);
  border: 1px solid rgba(255, 255, 255, 0.35);
  transition: all 0.18s ease;
}
.go-top-btn:hover {
  transform: translateY(-3px);
  box-shadow: 0 14px 30px rgba(37, 99, 235, 0.38);
  color: #FFFFFF !important;
}
</style>
""",
    unsafe_allow_html=True,
)

# Top anchor + floating Go To Top button
st.markdown(
    """
<div id="top-anchor"></div>
<a class="go-top-btn" href="#top-anchor" title="กลับขึ้นด้านบนสุด">↑ ขึ้นด้านบน</a>
""",
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Helpers: Google Sheet Export, Formatting & Styled HTML Tables
# ---------------------------------------------------------------------------
SHEET_ID_RE = re.compile(r"/spreadsheets/d/([a-zA-Z0-9-_]+)")


def extract_sheet_id(url_or_id: str) -> str | None:
    s = (url_or_id or "").strip()
    if not s:
        return None
    m = SHEET_ID_RE.search(s)
    if m:
        return m.group(1)
    if re.fullmatch(r"[a-zA-Z0-9-_]{20,}", s):
        return s
    return None


@st.cache_data(ttl=120, show_spinner=False)
def download_gsheet_as_xlsx(sheet_id: str) -> bytes:
    """Download a Google Sheet shared as 'Anyone with the link (Viewer)' as .xlsx bytes."""
    export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    resp = requests.get(export_url, timeout=45, allow_redirects=True)
    if resp.status_code != 200:
        raise RuntimeError(
            f"ไม่สามารถดึงไฟล์จาก Google Sheet ได้ (HTTP {resp.status_code}) — "
            "กรุณาตั้งค่าแชร์เป็น 'ทุกคนที่มีลิงก์ (ผู้มีสิทธิ์อ่าน)'"
        )
    content_type = resp.headers.get("Content-Type", "").lower()
    if "html" in content_type or not resp.content.startswith(b"PK"):
        raise RuntimeError(
            "ไฟล์ที่ได้รับไม่ใช่ Excel (.xlsx) — กรุณาเปิดสิทธิ์แชร์ Google Sheet เป็น "
            "'ทุกคนที่มีลิงก์ (ผู้มีสิทธิ์อ่าน / Viewer)' แล้วลองใหม่อีกครั้งครับ"
        )
    return resp.content


@st.cache_data(show_spinner=False)
def cached_load_bundle(xlsx_bytes: bytes, target_month: str) -> dict[str, Any]:
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tf:
        tf.write(xlsx_bytes)
        tmp_path = Path(tf.name)
    try:
        return load_dashboard_bundle(tmp_path, target_month)
    finally:
        tmp_path.unlink(missing_ok=True)


def _init_qc_examples_state(codes: list[str]) -> dict[str, list[dict[str, Any]]]:
    store = st.session_state.setdefault("qc_error_examples", {})
    for c in codes:
        if c not in store:
            store[c] = [
                {"title": f"ตัวอย่างที่ {i + 1}", "note": "", "image_bytes": None, "ext": ".png"}
                for i in range(3)
            ]
    return store


def _count_filled_slots(slots: list[dict[str, Any]]) -> int:
    return sum(
        1 for s in slots
        if s.get("image_bytes") is not None or (s.get("note") or "").strip()
    )


def _examples_digest(store: dict[str, list[dict[str, Any]]]) -> str:
    h = hashlib.md5()
    for tc in sorted(store.keys()):
        h.update(tc.encode("utf-8"))
        for s in store[tc]:
            h.update((s.get("title") or "").encode("utf-8"))
            h.update((s.get("note") or "").encode("utf-8"))
            ib = s.get("image_bytes")
            if ib:
                h.update(ib[:256])
                h.update(str(len(ib)).encode("ascii"))
    return h.hexdigest()[:10]


@st.cache_data(show_spinner=False)
def cached_build_pptx(
    xlsx_bytes: bytes,
    target_month: str,
    include_tuple: tuple[tuple[str, bool], ...],
    qc_topics_tuple: tuple[str, ...],
    examples_digest: str = "",
    examples_payload: dict[str, list[dict[str, Any]]] | None = None,
) -> tuple[bytes, dict[str, Any]]:
    import shutil
    tmp_dir = Path(tempfile.mkdtemp(prefix="mlpr_st_build_"))
    tmp_xlsx = tmp_dir / "source.xlsx"
    tmp_xlsx.write_bytes(xlsx_bytes)
    out_pptx = tmp_dir / f"MLPR_Monthly_Report_{target_month}.pptx"

    error_examples_map: dict[str, list[dict[str, Any]]] = {}
    if examples_payload:
        for tc, slots in examples_payload.items():
            built_slots: list[dict[str, Any]] = []
            for idx, s in enumerate(slots):
                img_path: str | None = None
                ib = s.get("image_bytes")
                if ib:
                    ext = s.get("ext") or ".png"
                    safe_tc = re.sub(r"[^A-Za-z0-9_-]", "_", tc)
                    fp = tmp_dir / f"ex_{safe_tc}_{idx + 1}{ext}"
                    fp.write_bytes(ib)
                    img_path = str(fp)
                note_txt = (s.get("note") or "").strip()
                built_slots.append({
                    "title": (s.get("title") or f"ตัวอย่างที่ {idx + 1}").strip() or f"ตัวอย่างที่ {idx + 1}",
                    "image_path": img_path,
                    "note": note_txt or "ระบุสาเหตุที่อนุมัติผิด และจุดสังเกตที่ทีม QC ต้องระวัง",
                    "date": "อัปโหลดจากหน้าแดชบอร์ด" if img_path else f"อัปโหลดรูปตัวอย่างที่ {idx + 1}",
                })
            error_examples_map[tc] = built_slots

    try:
        res = build_full_presentation(
            xlsx_path=tmp_xlsx,
            target_month=target_month,
            output_pptx_path=out_pptx,
            include_sections=dict(include_tuple),
            qc_topics=list(qc_topics_tuple),
            error_examples_map=error_examples_map or None,
        )
        return out_pptx.read_bytes(), res
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def fmt_int(v: float | int) -> str:
    return f"{float(v or 0):,.0f}"


def fmt_money_compact(v: float) -> str:
    v = float(v or 0)
    if abs(v) >= 1_000_000:
        return f"฿{v / 1_000_000:,.2f}M"
    return f"฿{v:,.0f}"


def render_glass_table(
    df: pd.DataFrame,
    formats: dict[str, str] | None = None,
    align: dict[str, str] | None = None,
    rank_mode: str | None = None,  # "perf" | "err" | None
    highlight_err_cols: set[str] | None = None,
    pill_cols: set[str] | None = None,
    score_cols: set[str] | None = None,
    bold_cols: set[str] | None = None,
    total_last_row: bool = False,
    max_height_px: int | None = None,
) -> None:
    """Render a crisp Blue-White styled HTML table with zero trailing blank rows."""
    formats = formats or {}
    align = align or {}
    highlight_err_cols = highlight_err_cols or set()
    pill_cols = pill_cols or set()
    score_cols = score_cols or set()
    bold_cols = bold_cols or set()

    cols = list(df.columns)
    thead_cells = []
    for c in cols:
        al = align.get(c, "right" if c in formats else "left")
        thead_cells.append(f'<th class="t-{al}">{html.escape(str(c))}</th>')

    body_rows = []
    n_rows = len(df)
    for r_idx, (_, row) in enumerate(df.iterrows()):
        is_total = total_last_row and (r_idx == n_rows - 1)
        tr_cls = ' class="total-row"' if is_total else ""
        tds = []
        for c in cols:
            val = row[c]
            al = align.get(c, "right" if c in formats else "left")
            if pd.isna(val) or val is None:
                cell_html = ""
            elif c == "อันดับ" and rank_mode and not is_total and str(val).strip() != "":
                raw_s = str(val).strip()
                if rank_mode == "perf":
                    rcls = "rk-1" if raw_s == "1" else ("rk-2" if raw_s == "2" else ("rk-3" if raw_s == "3" else "rk-n"))
                else:
                    rcls = "rk-err1" if raw_s == "1" else ("rk-err2" if raw_s == "2" else ("rk-err3" if raw_s == "3" else "rk-n"))
                cell_html = f'<span class="rk-pill {rcls}">{html.escape(raw_s)}</span>'
                al = "center"
            elif c in pill_cols and str(val).strip() != "":
                cell_html = f'<span class="team-pill">{html.escape(str(val))}</span>'
            elif c in score_cols and not is_total:
                fmt_s = formats.get(c, "{:,.2f}%")
                cell_html = f'<span class="score-pill">{fmt_s.format(float(val))}</span>'
            elif c in formats:
                txt = formats[c].format(float(val))
                if c in highlight_err_cols and float(val) > 0 and not is_total:
                    cell_html = f'<span class="err-text">{txt}</span>'
                elif c in bold_cols:
                    cell_html = f'<span class="t-bold">{txt}</span>'
                else:
                    cell_html = txt
            else:
                txt = html.escape(str(val))
                cell_html = f'<span class="t-bold">{txt}</span>' if c in bold_cols else txt
            tds.append(f'<td class="t-{al}">{cell_html}</td>')
        body_rows.append(f"<tr{tr_cls}>{''.join(tds)}</tr>")

    style_attr = f' style="max-height:{max_height_px}px;"' if max_height_px else ""
    table_html = (
        f'<div class="glass-tbl-wrap"{style_attr}>'
        f'<table class="glass-tbl">'
        f'<thead><tr>{"".join(thead_cells)}</tr></thead>'
        f'<tbody>{"".join(body_rows)}</tbody>'
        f'</table></div>'
    )
    st.markdown(table_html, unsafe_allow_html=True)


def kpi_html(label: str, value: str, chip_text: str = "", chip_cls: str = "info") -> str:
    chip = f'<div class="kpi-chip {chip_cls}">{chip_text}</div>' if chip_text else ""
    return f"""
<div class="kpi-card">
  <div class="kpi-label">{label}</div>
  <div class="kpi-val">{value}</div>
  {chip}
</div>"""


def sec_header(anchor: str, num: str, title: str, subtitle: str, badge_text: str = "✓ ยอดตรง", badge_cls: str = "", num_cls: str = ""):
    st.markdown(
        f"""
<div id="{anchor}" class="sec-hdr">
  <div class="sec-hdr-left">
    <div class="sec-badge {num_cls}">{num}</div>
    <div>
      <div class="sec-title">{title}</div>
      <div class="sec-sub">{subtitle}</div>
    </div>
  </div>
  <div class="ready-badge {badge_cls}">{badge_text}</div>
</div>""",
        unsafe_allow_html=True,
    )


def apply_chart_style(fig: go.Figure, height: int = 290) -> go.Figure:
    fig.update_layout(
        height=height,
        margin=dict(l=12, r=14, t=30, b=14),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Noto Sans Thai, sans-serif", color="#334155", size=12),
        hoverlabel=dict(bgcolor="#1E3A6D", font_color="#FFFFFF", font_size=12),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1.0, bgcolor="rgba(0,0,0,0)"),
    )
    fig.update_xaxes(showgrid=False, linecolor="rgba(203, 213, 225, 0.7)", tickfont=dict(color="#475569", size=11))
    fig.update_yaxes(showgrid=True, gridcolor="rgba(203, 222, 245, 0.55)", zeroline=False, tickfont=dict(color="#64748B", size=11))
    return fig


# ---------------------------------------------------------------------------
# Sidebar Controls
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown(
        """
<div class="sb-brand">
  <div class="sb-logo">ML</div>
  <div>
    <div class="sb-title">MLPR Slide System</div>
    <div class="sb-sub">Blue Glass · Monthly Report</div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    st.markdown('<div class="sb-section-label">แหล่งข้อมูล</div>', unsafe_allow_html=True)
    source_mode = st.radio(
        "แหล่งข้อมูล",
        options=["🔗 Google Sheet", "📁 อัปโหลด .xlsx"],
        horizontal=True,
        label_visibility="collapsed",
    )

    xlsx_bytes: bytes | None = None
    source_label = ""
    if source_mode.startswith("🔗"):
        sheet_url = st.text_input(
            "URL Google Sheet",
            placeholder="https://docs.google.com/spreadsheets/d/...",
            label_visibility="collapsed",
        )
        c_ref, c_st = st.columns([1, 1])
        with c_ref:
            if st.button("↻ รีเฟรช", use_container_width=True):
                st.cache_data.clear()
                st.rerun()
        sheet_id = extract_sheet_id(sheet_url)
        if sheet_id:
            try:
                with st.spinner("กำลังดึงข้อมูล..."):
                    xlsx_bytes = download_gsheet_as_xlsx(sheet_id)
                source_label = f"Google Sheet ({sheet_id[:8]}…)"
                with c_st:
                    st.markdown('<div class="sb-status-pill">✓ เชื่อมต่อแล้ว</div>', unsafe_allow_html=True)
            except Exception as exc:
                with c_st:
                    st.markdown('<div class="sb-status-pill warn">✕ ผิดพลาด</div>', unsafe_allow_html=True)
                st.error(str(exc))
        else:
            with c_st:
                st.markdown('<div class="sb-status-pill warn">รอลิงก์</div>', unsafe_allow_html=True)
    else:
        uploaded = st.file_uploader(
            "อัปโหลดไฟล์ Excel (.xlsx)",
            type=["xlsx"],
            label_visibility="collapsed",
        )
        if uploaded is not None:
            xlsx_bytes = uploaded.getvalue()
            source_label = uploaded.name
            st.markdown('<div class="sb-status-pill">✓ โหลดไฟล์แล้ว</div>', unsafe_allow_html=True)

    if xlsx_bytes is None:
        st.markdown('<div class="sb-section-label">ทางลัดหัวข้อหลัก</div>', unsafe_allow_html=True)
        st.caption("วาง URL Google Sheet หรืออัปโหลดไฟล์ Excel ด้านบน เพื่อดูแดชบอร์ดและดาวน์โหลดสไลด์อัตโนมัติครับ")
        st.stop()

    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tf_m:
        tf_m.write(xlsx_bytes)
        tmp_m = Path(tf_m.name)
    try:
        months = get_available_months_from_excel(tmp_m)
    finally:
        tmp_m.unlink(missing_ok=True)

    if not months:
        st.error("ไม่พบชีทเดือนรูปแบบ YYYY-MM ในไฟล์ที่เลือกครับ")
        st.stop()

    st.markdown('<div class="sb-section-label">เดือนรายงาน</div>', unsafe_allow_html=True)
    months_desc = sorted(months, reverse=True)
    selected_month = st.selectbox(
        "เดือนรายงาน",
        options=months_desc,
        format_func=lambda ym: f"{format_month_full_th(ym)} ({ym})",
        label_visibility="collapsed",
    )

    with st.expander("ตั้งค่าหัวข้อสไลด์ที่ออก", expanded=False):
        inc_cover = st.checkbox("1. หน้าปก", value=True)
        inc_agenda = st.checkbox("2. หน้าสารบัญ", value=True)
        inc_qc = st.checkbox("3. ผลประกอบการ QC", value=True)
        inc_teams = st.checkbox("4. Performance ทีม TG", value=True)
        inc_temp = st.checkbox("5. Performance Temp", value=True)
        inc_rank_temp = st.checkbox("6.1 จัดอันดับ Temp", value=True)
        inc_rank_tg = st.checkbox("6.2 จัดอันดับ TG", value=True)
        inc_err = st.checkbox("7. จัดอันดับยอดผิด", value=True)
        inc_cost = st.checkbox("8. มูลค่าที่ตรวจสอบได้", value=True)
        inc_qc_team = st.checkbox("9. Performance ทีม QC", value=True)
        selected_topics = st.multiselect(
            "หัวข้อ QC (ส่วนที่ 3)",
            options=DEFAULT_QC_TOPICS,
            default=DEFAULT_QC_TOPICS,
        )

    st.markdown('<div class="sb-section-label">ทางลัดหัวข้อหลัก</div>', unsafe_allow_html=True)
    st.markdown(
        """
<div class="sb-nav">
  <a href="#sec-qc"><span class="nav-num">01</span> ผลประกอบการ QC</a>
  <a href="#sec-tg"><span class="nav-num">02</span> Performance ทีม TG</a>
  <a href="#sec-temp"><span class="nav-num">03</span> Performance Temp</a>
  <a href="#sec-rank"><span class="nav-num">04</span> จัดอันดับ Temp &amp; TG</a>
  <a href="#sec-err"><span class="nav-num">05</span> จัดอันดับยอดผิด</a>
  <a href="#sec-cost"><span class="nav-num">06</span> มูลค่าที่ตรวจสอบได้</a>
  <a href="#sec-qct"><span class="nav-num">07</span> Performance ทีม QC</a>
</div>
""",
        unsafe_allow_html=True,
    )

# ---------------------------------------------------------------------------
# Load Data Bundle
# ---------------------------------------------------------------------------
with st.spinner(f"กำลังประมวลผลข้อมูลประจำเดือน {format_month_full_th(selected_month)}..."):
    bundle = cached_load_bundle(xlsx_bytes, selected_month)

include_map = {
    "cover": inc_cover,
    "agenda": inc_agenda,
    "qc_topics": inc_qc,
    "teams": inc_teams,
    "temp_perf": inc_temp,
    "temp_ranking": inc_rank_temp,
    "tg_ranking": inc_rank_tg,
    "error_ranking": inc_err,
    "qc_cost": inc_cost,
    "qc_team": inc_qc_team,
}
active_sec_count = sum(1 for v in include_map.values() if v)
trend_str = " / ".join(bundle["trend_labels"])

# ---------------------------------------------------------------------------
# Top Hero Row
# ---------------------------------------------------------------------------
col_hero, col_ready = st.columns([1.05, 1.38], gap="medium")

with col_hero:
    st.markdown(
        f"""
<div class="hero-card">
  <div>
    <div class="hero-pill"><span class="hero-dot"></span> พร้อมออกสไลด์ {active_sec_count} / 10 ส่วน</div>
    <div class="hero-title">MLPR Monthly Report</div>
    <div class="hero-month">ประจำเดือน {bundle['month_full_th']}</div>
    <div class="hero-meta">
      ทีม TG ({bundle['tg']['member_count']} คน) · Temp ({bundle['temp']['member_count']} คน) · QC ({bundle['qc_team']['member_count']} คน)<br/>
      แหล่งข้อมูล: {source_label} · ย้อนหลัง 3 เดือน: {trend_str}
    </div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )
    st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)
    qc_store_top = _init_qc_examples_state(list(bundle["qc"]["topic_names"].keys()) or DEFAULT_QC_TOPICS)
    ex_dig = _examples_digest(qc_store_top)
    sig = hashlib.md5(xlsx_bytes).hexdigest()[:8]
    pptx_key = f"pptx_cache_{sig}_{selected_month}_{active_sec_count}_{len(selected_topics)}_{ex_dig}"
    c_btn1, c_btn2 = st.columns([1.22, 1.0])
    with c_btn1:
        if st.button(
            f"⬇ สร้าง PowerPoint {bundle['est_slides']} สไลด์ ({bundle['month_short_th']})",
            type="primary",
            use_container_width=True,
        ):
            with st.spinner(f"กำลังสร้างไฟล์สไลด์ประจำเดือน {bundle['month_full_th']}..."):
                p_bytes, p_meta = cached_build_pptx(
                    xlsx_bytes,
                    selected_month,
                    tuple(sorted(include_map.items())),
                    tuple(selected_topics or DEFAULT_QC_TOPICS),
                    examples_digest=ex_dig,
                    examples_payload=qc_store_top,
                )
            st.session_state[pptx_key] = (p_bytes, p_meta)
    with c_btn2:
        if pptx_key in st.session_state:
            p_bytes, p_meta = st.session_state[pptx_key]
            st.download_button(
                label=f"📥 ดาวน์โหลด ({p_meta['total_slides']} หน้า)",
                data=p_bytes,
                file_name=f"MLPR_Monthly_Report_{selected_month}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
            )
        else:
            st.markdown(
                "<div style='padding:10px 12px;border-radius:12px;background:rgba(255,255,255,0.75);"
                "border:1px dashed #93C5FD;font-size:12px;color:#475569;text-align:center;'>"
                "กดปุ่มซ้ายเพื่อสร้างไฟล์ .pptx</div>",
                unsafe_allow_html=True,
            )

with col_ready:
    cost_latest = bundle["cost"]["latest"]
    st.markdown(
        f"""
<div class="glass-panel">
  <div class="panel-hdr">
    <div>
      <div class="panel-title">สถานะความพร้อมข้อมูล 9 หัวข้อหลัก</div>
      <div class="panel-sub">คลิกการ์ดเพื่อเลื่อนไปยังหัวข้อนั้นทันที</div>
    </div>
    <div class="ready-badge">✓ พร้อมทั้งหมด</div>
  </div>
  <div class="status-grid">
    <a class="mini-card" href="#sec-qc">
      <div class="mini-top"><span class="mini-tag">33 สไลด์</span><span class="mini-ok">✓ ยอดตรง</span></div>
      <div class="mini-name">01 ผลประกอบการ QC</div>
      <div class="mini-val">T+7 {fmt_int(bundle['qc']['t7_total'])}</div>
    </a>
    <a class="mini-card" href="#sec-tg">
      <div class="mini-top"><span class="mini-tag">5 สไลด์</span><span class="mini-ok">✓ ยอดตรง</span></div>
      <div class="mini-name">02 ทีมหลัก TG</div>
      <div class="mini-val">{bundle['tg']['member_count']} คน</div>
    </a>
    <a class="mini-card" href="#sec-temp">
      <div class="mini-top"><span class="mini-tag">4 สไลด์</span><span class="mini-ok">✓ ยอดตรง</span></div>
      <div class="mini-name">03 พนักงาน Temp</div>
      <div class="mini-val">{bundle['temp']['member_count']} คน</div>
    </a>
    <a class="mini-card" href="#sec-rank">
      <div class="mini-top"><span class="mini-tag">4 สไลด์</span><span class="mini-ok">✓ พร้อม</span></div>
      <div class="mini-name">04 จัดอันดับ Temp</div>
      <div class="mini-val">{bundle['temp']['main_count']}+{bundle['temp']['special_count']} คน</div>
    </a>
    <a class="mini-card" href="#sec-rank">
      <div class="mini-top"><span class="mini-tag">3 สไลด์</span><span class="mini-ok">✓ พร้อม</span></div>
      <div class="mini-name">05 จัดอันดับทีม TG</div>
      <div class="mini-val">{fmt_int(bundle['tg']['dept_avg'])} /วัน</div>
    </a>
    <a class="mini-card" href="#sec-err">
      <div class="mini-top"><span class="mini-tag">6 สไลด์</span><span class="mini-ok">✓ เรียงมาก→น้อย</span></div>
      <div class="mini-name">06 จัดอันดับยอดผิด</div>
      <div class="mini-val">TG {fmt_int(bundle['tg']['total_err'])}</div>
    </a>
    <a class="mini-card" href="#sec-cost">
      <div class="mini-top"><span class="mini-tag">1 สไลด์</span><span class="mini-ok">✓ พร้อม</span></div>
      <div class="mini-name">07 มูลค่าตรวจสอบได้</div>
      <div class="mini-val">{fmt_money_compact(cost_latest.get('sla', 0))}</div>
    </a>
    <a class="mini-card" href="#sec-qct">
      <div class="mini-top"><span class="mini-tag">1 สไลด์</span><span class="mini-ok">✓ ยอดตรง</span></div>
      <div class="mini-name">08 ทีม QC</div>
      <div class="mini-val">{bundle['qc_team']['member_count']} คน</div>
    </a>
    <a class="mini-card" href="#sec-qct">
      <div class="mini-top"><span class="mini-tag">รวมทั้งชุด</span><span class="mini-ok">✓ พร้อม</span></div>
      <div class="mini-name">09 สไลด์ทั้งหมด</div>
      <div class="mini-val">{bundle['est_slides']} หน้า</div>
    </a>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

# ---------------------------------------------------------------------------
# SECTION 01: ผลประกอบการ QC (T+7, R1–R10)
# ---------------------------------------------------------------------------
qc_names = bundle["qc"]["topic_names"]
qc_codes = list(qc_names.keys()) if qc_names else DEFAULT_QC_TOPICS
qc_curr_all = bundle["qc"]["raw"].get("monthly_data", {}).get(selected_month, {})

sec_header(
    "sec-qc",
    "01",
    "ผลประกอบการ QC — ภาพรวมปริมาณงานรายวัน",
    f"เลือกดูรายละเอียดได้ครบทั้ง {len(qc_codes)} หัวข้อ (T+7, R1–R10) · ย้อนหลัง 3 เดือน {trend_str}",
)

pick_col, _ = st.columns([1.4, 3.6])
with pick_col:
    topic_code = st.selectbox(
        "เลือกหัวข้อ QC",
        options=qc_codes,
        format_func=lambda c: f"{c} — {qc_names.get(c, c)}",
        label_visibility="collapsed",
    )

tc = qc_curr_all.get(topic_code, {})
t_total = float(tc.get("qc_total_total", 0) or 0)
t_non_tol = float(tc.get("non_tol_total", 0) or 0)
t_tol = float(tc.get("tol_total", 0) or 0)
t_acc = float(tc.get("accuracy_avg", 0) or 0) * 100.0
t_daily = tc.get("qc_total_daily", []) or []
t_days = tc.get("days", list(range(1, len(t_daily) + 1)))
d_nonzero = [float(x or 0) for x in t_daily if x is not None and float(x or 0) > 0]
t_avg_day = (sum(d_nonzero) / len(d_nonzero)) if d_nonzero else 0.0
t_min = min(d_nonzero) if d_nonzero else 0.0
t_max = max(d_nonzero) if d_nonzero else 0.0

prev_ym = bundle["tg"]["raw"].get("prev_month")
prev_t = bundle["qc"]["raw"].get("monthly_data", {}).get(prev_ym, {}).get(topic_code, {}) if prev_ym else {}
prev_tot = float(prev_t.get("qc_total_total", 0) or 0)
t_chg = ((t_total - prev_tot) / prev_tot * 100.0) if prev_tot > 0 else None
chg_chip = (
    f"{'↑' if t_chg >= 0 else '↓'} {t_chg:+.1f}% จากเดือนก่อน"
    if t_chg is not None
    else "ไม่มีข้อมูลเดือนก่อน"
)
chg_cls = "up" if (t_chg is not None and t_chg >= 0) else ("down" if t_chg is not None else "muted")

k1, k2, k3, k4 = st.columns(4)
k1.markdown(kpi_html(f"ยอดตรวจรวม ({topic_code})", fmt_int(t_total), chg_chip, chg_cls), unsafe_allow_html=True)
k2.markdown(kpi_html("ผิด (ไม่อนุโลม)", fmt_int(t_non_tol), "ต้องติดตาม", "down" if t_non_tol > 0 else "up"), unsafe_allow_html=True)
k3.markdown(kpi_html("ยอดอนุโลม", fmt_int(t_tol), f"ความแม่นยำ {t_acc:.2f}%", "info"), unsafe_allow_html=True)
k4.markdown(kpi_html(f"เฉลี่ยต่อวัน ({len(d_nonzero)} วัน)", fmt_int(t_avg_day), f"Min {fmt_int(t_min)} · Max {fmt_int(t_max)}", "up"), unsafe_allow_html=True)

st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
ch_l, ch_r = st.columns([1.85, 1.0], gap="medium")
with ch_l:
    with st.container(border=True):
        st.markdown(f"**จำนวนรายการรายวัน — {topic_code} ({bundle['month_full_th']})**")
        fig_daily = go.Figure(
            go.Bar(
                x=[str(d) for d in t_days],
                y=[float(x or 0) for x in t_daily],
                marker_color="#2563EB",
                marker_cornerradius=6,
                hovertemplate="วันที่ %{x}: <b>%{y:,.0f}</b> รายการ<extra></extra>",
            )
        )
        apply_chart_style(fig_daily, height=280)
        st.plotly_chart(fig_daily, use_container_width=True, config={"displayModeBar": False})

with ch_r:
    with st.container(border=True):
        st.markdown("**เปรียบเทียบย้อนหลัง 3 เดือน**")
        t_vals = [
            float(bundle["qc"]["raw"].get("monthly_data", {}).get(ym, {}).get(topic_code, {}).get("qc_total_total", 0) or 0)
            for ym in bundle["trend_months"]
        ]
        bar_cols = ["#0D9488", "#E11D48", "#2563EB"][-len(t_vals):]
        fig_3m = go.Figure(
            go.Bar(
                x=bundle["trend_labels"],
                y=t_vals,
                marker_color=bar_cols,
                marker_cornerradius=9,
                text=[fmt_int(v) for v in t_vals],
                textposition="outside",
                textfont=dict(color="#1E3A6D", size=11),
                hovertemplate="%{x}: <b>%{y:,.0f}</b> รายการ<extra></extra>",
            )
        )
        apply_chart_style(fig_3m, height=280)
        fig_3m.update_yaxes(range=[0, max(t_vals, default=1) * 1.22])
        st.plotly_chart(fig_3m, use_container_width=True, config={"displayModeBar": False})

st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
qc_ex_store = _init_qc_examples_state(qc_codes)
filled_topics_cnt = sum(1 for c in qc_codes if _count_filled_slots(qc_ex_store[c]) > 0)

with st.container(border=True):
    st.markdown(
        f"<div style='display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;'>"
        f"<div style='font-size:15px;font-weight:800;color:#142B4F;'>"
        f"📸 รูปตัวอย่างที่อนุมัติผิด — หัวข้อ {topic_code} (ไปแสดงในสไลด์ 3/3)</div>"
        f"<div class='ready-badge {'blue' if filled_topics_cnt > 0 else ''}'>ใส่แล้ว {filled_topics_cnt} / {len(qc_codes)} หัวข้อ</div>"
        f"</div>"
        f"<div style='font-size:12px;color:#5C7290;'>"
        f"สลับหัวข้อที่ Dropdown ด้านบนเพื่ออัปโหลดรูปและกรอกข้อความแยกตามแต่ละหัวข้อได้ครบทั้ง T+7 ถึง R10 (ระบบจำไว้ให้ระหว่างสลับหัวข้อ)</div>",
        unsafe_allow_html=True,
    )

    pills_html = []
    for c in qc_codes:
        cnt = _count_filled_slots(qc_ex_store[c])
        cls = "ex-pill"
        if c == topic_code:
            cls += " active"
        elif cnt > 0:
            cls += " filled"
        pills_html.append(f'<span class="{cls}">{c} · {cnt}/3</span>')
    st.markdown(f'<div class="ex-strip">{"".join(pills_html)}</div>', unsafe_allow_html=True)

    slot_cols = st.columns(3, gap="medium")
    for idx, scol in enumerate(slot_cols):
        slot = qc_ex_store[topic_code][idx]
        with scol:
            st.markdown(f"**ช่องที่ {idx + 1}**")
            new_title = st.text_input(
                f"ป้ายหัวข้อ {idx + 1}",
                value=slot.get("title", f"ตัวอย่างที่ {idx + 1}"),
                key=f"ex_title_{topic_code}_{idx}",
                placeholder=f"ตัวอย่างที่ {idx + 1}",
                label_visibility="collapsed",
            )
            slot["title"] = new_title

            up = st.file_uploader(
                f"อัปโหลดรูป {topic_code} #{idx + 1}",
                type=["png", "jpg", "jpeg"],
                key=f"ex_file_{topic_code}_{idx}",
                label_visibility="collapsed",
            )
            if up is not None:
                ext = Path(up.name).suffix.lower() or ".png"
                slot["image_bytes"] = up.getvalue()
                slot["ext"] = ext if ext in (".png", ".jpg", ".jpeg") else ".png"

            if slot.get("image_bytes"):
                st.image(slot["image_bytes"], use_container_width=True)
                if st.button("🗑️ ลบรูปนี้", key=f"ex_del_{topic_code}_{idx}", use_container_width=True):
                    slot["image_bytes"] = None
                    st.rerun()
            else:
                st.markdown(
                    "<div style='padding:18px 10px;border-radius:12px;background:#F8FBFF;"
                    "border:1.5px dashed #BFDBFE;text-align:center;font-size:12px;color:#64748B;margin-bottom:8px;'>"
                    "ยังไม่ได้อัปโหลดรูป<br/>(รองรับ JPG / PNG)</div>",
                    unsafe_allow_html=True,
                )

            new_note = st.text_area(
                "สาเหตุ / ข้อสังเกตสำหรับทีม",
                value=slot.get("note", ""),
                key=f"ex_note_{topic_code}_{idx}",
                height=96,
                placeholder="พิมพ์สาเหตุที่อนุมัติผิด และข้อสังเกตที่ทีม QC ต้องระวัง...",
            )
            slot["note"] = new_note

# ---------------------------------------------------------------------------
# SECTION 02: Performance พนักงานทีมหลัก (TG) — Dropdown: ภาพรวม / รายทีม
# ---------------------------------------------------------------------------
tg = bundle["tg"]
tg_team_list = list(tg["raw"].get("teams", []))

sec_header(
    "sec-tg",
    "02",
    "Performance พนักงานทีมหลัก (TG)",
    f"{tg['team_count']} ทีม · {tg['member_count']} คน · เฉลี่ยทั้งแผนก {fmt_int(tg['dept_avg'])} /วัน",
)

tg_pick_col, _ = st.columns([1.4, 3.6])
with tg_pick_col:
    tg_view_opts = ["ภาพรวมทุกทีม"] + tg_team_list
    selected_tg_view = st.selectbox(
        "เลือกดูรายทีมหรือภาพรวม (TG)",
        options=tg_view_opts,
        format_func=lambda x: f"ภาพรวมทุกทีม ({tg['team_count']} ทีม · {tg['member_count']} คน)" if x == "ภาพรวมทุกทีม" else f"{x} ({len(tg['raw']['current'].get(x, []))} คน)",
        label_visibility="collapsed",
    )

if selected_tg_view == "ภาพรวมทุกทีม":
    tg_chg_txt = f"{'↑' if (tg['pct_chg'] or 0) >= 0 else '↓'} {tg['pct_chg']:+.1f}% จากเดือนก่อน" if tg["pct_chg"] is not None else "—"
    tg_chg_cls = "up" if (tg["pct_chg"] or 0) >= 0 else "down"

    k1, k2, k3, k4 = st.columns(4)
    k1.markdown(kpi_html("ปริมาณงานรวมทีม TG", fmt_int(tg["total_work"]), tg_chg_txt, tg_chg_cls), unsafe_allow_html=True)
    k2.markdown(kpi_html("เฉลี่ยต่อวัน (ทั้งแผนก)", f"{tg['dept_avg']:,.0f}", f"{fmt_int(tg['total_days'])} วันทำงานรวม", "info"), unsafe_allow_html=True)
    k3.markdown(kpi_html("อนุมัติผิด (ไม่อนุโลม)", fmt_int(tg["total_err"]), "ใช้จัดอันดับยอดผิด TG", "down"), unsafe_allow_html=True)
    k4.markdown(kpi_html("ยอดอนุโลมรวม", fmt_int(tg["total_tol"]), f"เฉลี่ย {tg['total_err'] / max(tg['member_count'], 1):.1f} ผิด/คน", "muted"), unsafe_allow_html=True)

    st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
    tc_l, tc_r = st.columns([1.1, 1.35], gap="medium")
    with tc_l:
        with st.container(border=True):
            st.markdown("**ค่าเฉลี่ย Product / Day แยกตามทีม**")
            tdf = tg["team_summary_df"]
            fig_t = go.Figure(
                go.Bar(
                    x=tdf["ทีม"],
                    y=tdf["เฉลี่ยต่อวัน"],
                    marker_color=["#1E3A6D", "#2563EB", "#3B82F6", "#0EA5E9", "#0D9488"][:len(tdf)],
                    marker_cornerradius=8,
                    text=[f"{v:,.0f}" for v in tdf["เฉลี่ยต่อวัน"]],
                    textposition="outside",
                    hovertemplate="%{x}: <b>%{y:,.1f}</b> /วัน<extra></extra>",
                )
            )
            fig_t.add_hline(
                y=tg["dept_avg"],
                line_dash="dash",
                line_color="#E11D48",
                annotation_text=f"เฉลี่ย {fmt_int(tg['dept_avg'])}",
                annotation_position="top right",
                annotation_font_color="#E11D48",
            )
            apply_chart_style(fig_t, height=275)
            fig_t.update_yaxes(range=[0, max(tdf["เฉลี่ยต่อวัน"].tolist() + [tg["dept_avg"]], default=1) * 1.18])
            st.plotly_chart(fig_t, use_container_width=True, config={"displayModeBar": False})

    with tc_r:
        with st.container(border=True):
            st.markdown("**สรุปผลงานแยกตามทีม**")
            render_glass_table(
                tdf,
                formats={
                    "จำนวนคน": "{:,.0f}",
                    "วันทำงานรวม": "{:,.0f}",
                    "ปริมาณงานรวม": "{:,.0f}",
                    "เฉลี่ยต่อวัน": "{:,.1f}",
                    "อนุมัติผิด (ไม่อนุโลม)": "{:,.0f}",
                    "ยอดอนุโลม": "{:,.0f}",
                },
                align={"ทีม": "left"},
                pill_cols={"ทีม"},
                bold_cols={"ปริมาณงานรวม", "เฉลี่ยต่อวัน"},
                highlight_err_cols={"อนุมัติผิด (ไม่อนุโลม)"},
            )
else:
    mem_curr = tg["raw"]["current"].get(selected_tg_view, [])
    mem_prev = tg["raw"]["previous"].get(selected_tg_view, [])
    tm_work = sum(float(m.get("total", 0) or 0) for m in mem_curr)
    tm_prev = sum(float(m.get("total", 0) or 0) for m in mem_prev)
    tm_days = sum(float(m.get("work_days", 0) or 0) for m in mem_curr)
    tm_err = sum(float(m.get("qc_err", 0) or 0) for m in mem_curr)
    tm_tol = sum(float(m.get("qc_tol", 0) or 0) for m in mem_curr)
    tm_avg = (tm_work / tm_days) if tm_days > 0 else 0.0
    tm_chg = ((tm_work - tm_prev) / tm_prev * 100.0) if tm_prev > 0 else None
    diff_dept = tm_avg - tg["dept_avg"]

    k1, k2, k3, k4 = st.columns(4)
    k1.markdown(
        kpi_html(
            f"ปริมาณงานรวม ({selected_tg_view})",
            fmt_int(tm_work),
            f"{'↑' if (tm_chg or 0) >= 0 else '↓'} {tm_chg:+.1f}% จากเดือนก่อน" if tm_chg is not None else "ไม่มีข้อมูลเดือนก่อน",
            "up" if (tm_chg or 0) >= 0 else ("down" if tm_chg is not None else "muted"),
        ),
        unsafe_allow_html=True,
    )
    k2.markdown(
        kpi_html(
            f"เฉลี่ยต่อวัน ({selected_tg_view})",
            f"{tm_avg:,.0f}",
            f"{'สูงกว่า' if diff_dept >= 0 else 'ต่ำกว่า'}เฉลี่ยแผนก {abs(diff_dept):,.0f}",
            "up" if diff_dept >= 0 else "down",
        ),
        unsafe_allow_html=True,
    )
    k3.markdown(kpi_html("อนุมัติผิด (ไม่อนุโลม)", fmt_int(tm_err), f"{len(mem_curr)} คนในทีม", "down"), unsafe_allow_html=True)
    k4.markdown(kpi_html("ยอดอนุโลมรวม", fmt_int(tm_tol), f"{fmt_int(tm_days)} วันทำงานรวม", "muted"), unsafe_allow_html=True)

    st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
    mem_sorted = sorted(mem_curr, key=lambda x: float(x.get("prod_day", 0) or 0), reverse=True)
    mem_df = pd.DataFrame([
        {
            "อันดับ": idx,
            "ชื่อเล่น — ชื่อ-นามสกุล": f"{m.get('nickname', '')} — {m.get('full_name', '')}",
            "วันทำงาน": float(m.get("work_days", 0) or 0),
            "ปริมาณงานรวม": float(m.get("total", 0) or 0),
            "Product / Day": float(m.get("prod_day", 0) or 0),
            "อนุมัติผิด (ไม่อนุโลม)": float(m.get("qc_err", 0) or 0),
            "ยอดอนุโลม": float(m.get("qc_tol", 0) or 0),
        }
        for idx, m in enumerate(mem_sorted, start=1)
    ])

    tc_l, tc_r = st.columns([1.05, 1.45], gap="medium")
    with tc_l:
        with st.container(border=True):
            st.markdown(f"**Product / Day รายบุคคล — {selected_tg_view}**")
            bar_cols = ["#1E3A6D", "#2563EB", "#3B82F6", "#0EA5E9", "#0D9488", "#38BDF8"]
            fig_m = go.Figure(
                go.Bar(
                    x=[m.get("nickname", "") for m in mem_sorted],
                    y=[float(m.get("prod_day", 0) or 0) for m in mem_sorted],
                    marker_color=[bar_cols[i % len(bar_cols)] for i in range(len(mem_sorted))],
                    marker_cornerradius=8,
                    text=[f"{float(m.get('prod_day', 0) or 0):,.0f}" for m in mem_sorted],
                    textposition="outside",
                    hovertemplate="%{x}: <b>%{y:,.1f}</b> /วัน<extra></extra>",
                )
            )
            fig_m.add_hline(
                y=tm_avg,
                line_dash="dash",
                line_color="#2563EB",
                annotation_text=f"เฉลี่ยทีม {fmt_int(tm_avg)}",
                annotation_position="top left",
                annotation_font_color="#2563EB",
            )
            fig_m.add_hline(
                y=tg["dept_avg"],
                line_dash="dot",
                line_color="#E11D48",
                annotation_text=f"เฉลี่ยแผนก {fmt_int(tg['dept_avg'])}",
                annotation_position="top right",
                annotation_font_color="#E11D48",
            )
            apply_chart_style(fig_m, height=275)
            max_y = max([float(m.get("prod_day", 0) or 0) for m in mem_sorted] + [tm_avg, tg["dept_avg"]], default=1)
            fig_m.update_yaxes(range=[0, max_y * 1.22])
            st.plotly_chart(fig_m, use_container_width=True, config={"displayModeBar": False})

    with tc_r:
        with st.container(border=True):
            st.markdown(f"**ผลงานรายบุคคล — {selected_tg_view}**")
            render_glass_table(
                mem_df,
                formats={
                    "วันทำงาน": "{:,.0f}",
                    "ปริมาณงานรวม": "{:,.0f}",
                    "Product / Day": "{:,.1f}",
                    "อนุมัติผิด (ไม่อนุโลม)": "{:,.0f}",
                    "ยอดอนุโลม": "{:,.0f}",
                },
                align={"อันดับ": "center", "ชื่อเล่น — ชื่อ-นามสกุล": "left"},
                rank_mode="perf",
                bold_cols={"Product / Day"},
                highlight_err_cols={"อนุมัติผิด (ไม่อนุโลม)"},
            )

# ---------------------------------------------------------------------------
# SECTION 03: Performance พนักงาน Temp
# ---------------------------------------------------------------------------
tmp = bundle["temp"]
sec_header(
    "sec-temp",
    "03",
    "Performance พนักงาน Temp",
    f"พนักงานทั้งหมด {tmp['member_count']} คน (กลุ่มหลัก 10+ วัน: {tmp['main_count']} · กลุ่มพิเศษ 1–9 วัน: {tmp['special_count']})",
)

k1, k2, k3, k4 = st.columns(4)
k1.markdown(kpi_html("อนุมัติรวมทีม Temp", fmt_int(tmp["total_approved"]), f"{fmt_int(tmp['total_days'])} วันทำงานรวม", "info"), unsafe_allow_html=True)
k2.markdown(kpi_html("เฉลี่ยต่อวัน (ถ่วงน้ำหนัก)", f"{tmp['avg_day']:,.0f}", "เกณฑ์มาตรฐาน 4,500 /วัน", "up" if tmp["avg_day"] >= 4500 else "muted"), unsafe_allow_html=True)
k3.markdown(kpi_html("ยอดผิด QC รวม", fmt_int(tmp["total_err"]), f"เฉลี่ย {tmp['total_err'] / max(tmp['member_count'], 1):.1f} /คน", "down"), unsafe_allow_html=True)
k4.markdown(kpi_html("ยอดผิด = 0", f"{tmp['zero_err_count']} คน", "ความแม่นยำ 100%", "up"), unsafe_allow_html=True)

st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
tmp_l, tmp_r = st.columns([1.1, 1.45], gap="medium")
with tmp_l:
    with st.container(border=True):
        st.markdown("**ค่าเฉลี่ย/วัน แยกตามกลุ่มวันทำงาน**")
        gdf = tmp["group_df"]
        fig_g = go.Figure(
            go.Bar(
                x=gdf["กลุ่ม"],
                y=gdf["เฉลี่ย/วัน"],
                marker_color=["#0EA5E9", "#2563EB", "#1E3A6D"][:len(gdf)],
                marker_cornerradius=8,
                text=[f"{v:,.0f}" for v in gdf["เฉลี่ย/วัน"]],
                textposition="outside",
                hovertemplate="%{x}: <b>%{y:,.0f}</b> /วัน<extra></extra>",
            )
        )
        apply_chart_style(fig_g, height=255)
        fig_g.update_yaxes(range=[0, max(gdf["เฉลี่ย/วัน"].tolist(), default=1) * 1.2])
        st.plotly_chart(fig_g, use_container_width=True, config={"displayModeBar": False})

with tmp_r:
    with st.container(border=True):
        st.markdown("**ตารางสรุปตามกลุ่มวันทำงาน**")
        render_glass_table(
            gdf,
            formats={
                "จำนวนคน": "{:,.0f}",
                "วันทำงานรวม": "{:,.0f}",
                "อนุมัติรวม": "{:,.0f}",
                "เฉลี่ย/วัน": "{:,.1f}",
                "ยอดผิด QC": "{:,.0f}",
            },
            align={"กลุ่ม": "left"},
            pill_cols={"กลุ่ม"},
            bold_cols={"อนุมัติรวม", "เฉลี่ย/วัน"},
            highlight_err_cols={"ยอดผิด QC"},
        )

# ---------------------------------------------------------------------------
# SECTION 04: จัดอันดับ Temp & TG (No '#' symbols anywhere)
# ---------------------------------------------------------------------------
sec_header(
    "sec-rank",
    "04",
    "จัดอันดับผลงาน — พนักงาน Temp และทีม TG",
    "Temp คิดน้ำหนัก 10 / 25 / 65% (แยกกลุ่ม 10+ วัน และ 1–9 วัน) · TG เรียงตาม Product / Day มาก→น้อย",
    badge_text="✓ สูตรตรงสไลด์",
    badge_cls="blue",
)

tab_rt, tab_rg = st.tabs([
    f"🏅 พนักงาน Temp ({tmp['main_count']} + {tmp['special_count']} คน)",
    f"🏆 พนักงานทีม TG ({tg['member_count']} คน)",
])

with tab_rt:
    with st.container(border=True):
        top10_t = tmp["main_rank_df"].head(10).iloc[::-1]
        fig_tr = go.Figure()
        fig_tr.add_trace(go.Bar(name="มาทำงาน (10%)", y=top10_t["ชื่อ-นามสกุล"], x=top10_t["มาทำงาน (10%)"], orientation="h", marker_color="#0EA5E9"))
        fig_tr.add_trace(go.Bar(name="อนุมัติ (25%)", y=top10_t["ชื่อ-นามสกุล"], x=top10_t["อนุมัติ (25%)"], orientation="h", marker_color="#2563EB"))
        fig_tr.add_trace(go.Bar(name="ยอดผิด QC (65%)", y=top10_t["ชื่อ-นามสกุล"], x=top10_t["ยอดผิด QC (65%)"], orientation="h", marker_color="#0D9488"))
        fig_tr.update_layout(barmode="stack")
        apply_chart_style(fig_tr, height=340)
        st.markdown("**Top 10 คะแนนรวมพนักงาน Temp (กลุ่มหลัก 10 วันขึ้นไป)**")
        st.plotly_chart(fig_tr, use_container_width=True, config={"displayModeBar": False})

    with st.container(border=True):
        st.markdown("**กลุ่มหลัก (ทำงาน 10 วันขึ้นไป)**")
        render_glass_table(
            tmp["main_rank_df"],
            formats={
                "วันทำงาน": "{:,.0f}",
                "เฉลี่ย/วัน": "{:,.0f}",
                "ยอดผิด QC": "{:,.0f}",
                "มาทำงาน (10%)": "{:.2f}%",
                "อนุมัติ (25%)": "{:.2f}%",
                "ยอดผิด QC (65%)": "{:.2f}%",
                "คะแนนรวม (%)": "{:.2f}%",
            },
            align={"อันดับ": "center", "ชื่อ-นามสกุล": "left"},
            rank_mode="perf",
            score_cols={"คะแนนรวม (%)"},
            highlight_err_cols={"ยอดผิด QC"},
            max_height_px=420,
        )
    if not tmp["special_rank_df"].empty:
        with st.container(border=True):
            st.markdown(f"**กลุ่มพิเศษ (ทำงาน 1–9 วัน · S1–S{len(tmp['special_rank_df'])})**")
            render_glass_table(
                tmp["special_rank_df"],
                formats={
                    "วันทำงาน": "{:,.0f}",
                    "เฉลี่ย/วัน": "{:,.0f}",
                    "ยอดผิด QC": "{:,.0f}",
                    "มาทำงาน (10%)": "{:.2f}%",
                    "อนุมัติ (25%)": "{:.2f}%",
                    "ยอดผิด QC (65%)": "{:.2f}%",
                    "คะแนนรวม (%)": "{:.2f}%",
                },
                align={"อันดับ": "center", "ชื่อ-นามสกุล": "left"},
                rank_mode="perf",
                score_cols={"คะแนนรวม (%)"},
                highlight_err_cols={"ยอดผิด QC"},
            )

with tab_rg:
    with st.container(border=True):
        top10_g = tg["ranking_df"].head(10).iloc[::-1]
        fig_gr = go.Figure(
            go.Bar(
                y=top10_g["ชื่อเล่น — ชื่อ-นามสกุล"],
                x=top10_g["Product / Day"],
                orientation="h",
                marker_color="#2563EB",
                marker_cornerradius=6,
                text=[f"{v:,.0f}" for v in top10_g["Product / Day"]],
                textposition="outside",
                hovertemplate="%{y}: <b>%{x:,.1f}</b> /วัน<extra></extra>",
            )
        )
        fig_gr.add_vline(
            x=tg["dept_avg"],
            line_dash="dash",
            line_color="#E11D48",
            annotation_text=f"เฉลี่ย {fmt_int(tg['dept_avg'])}",
            annotation_font_color="#E11D48",
        )
        apply_chart_style(fig_gr, height=340)
        st.markdown("**Top 10 Product / Day ทีมหลัก (TG)**")
        st.plotly_chart(fig_gr, use_container_width=True, config={"displayModeBar": False})

    with st.container(border=True):
        render_glass_table(
            tg["ranking_df"],
            formats={
                "วันทำงาน": "{:,.0f}",
                "ปริมาณงานรวม": "{:,.0f}",
                "Product / Day": "{:,.1f}",
                "อนุมัติผิด (ไม่อนุโลม)": "{:,.0f}",
                "ยอดอนุโลม": "{:,.0f}",
            },
            align={"อันดับ": "center", "ชื่อเล่น — ชื่อ-นามสกุล": "left", "ทีม": "center"},
            rank_mode="perf",
            pill_cols={"ทีม"},
            bold_cols={"Product / Day"},
            highlight_err_cols={"อนุมัติผิด (ไม่อนุโลม)"},
            max_height_px=440,
        )

# ---------------------------------------------------------------------------
# SECTION 05: จัดอันดับยอดผิด (DESC: Highest first)
# ---------------------------------------------------------------------------
sec_header(
    "sec-err",
    "05",
    "จัดอันดับยอดผิด (เรียงจากผิดมากที่สุด → น้อยที่สุด)",
    "TG จัดอันดับตาม อนุมัติผิด (ไม่อนุโลม) และคำนวณอัตราอนุมัติผิดรวมจาก (ผิด + อนุโลม) ÷ งานรวม",
    badge_text="⚠ เฝ้าระวัง",
    badge_cls="rose",
    num_cls="alert",
)

ec_l, ec_r = st.columns(2, gap="medium")
with ec_l:
    with st.container(border=True):
        st.markdown("**ยอดผิด QC สูงสุด 10 อันดับ — ทีม TG (ไม่อนุโลม)**")
        te10 = tg["error_df"].head(10).iloc[::-1]
        cols_e = ["#F59E0B" if i < 7 else ("#F97316" if i == 7 else ("#FB7185" if i == 8 else "#E11D48")) for i in range(len(te10))]
        fig_eg = go.Figure(
            go.Bar(
                y=te10["ชื่อเล่น — ชื่อ-นามสกุล"],
                x=te10["อนุมัติผิด (ไม่อนุโลม)"],
                orientation="h",
                marker_color=cols_e,
                marker_cornerradius=6,
                text=[fmt_int(v) for v in te10["อนุมัติผิด (ไม่อนุโลม)"]],
                textposition="outside",
            )
        )
        apply_chart_style(fig_eg, height=320)
        st.plotly_chart(fig_eg, use_container_width=True, config={"displayModeBar": False})
        render_glass_table(
            tg["error_df"],
            formats={
                "อนุมัติผิด (ไม่อนุโลม)": "{:,.0f}",
                "ยอดอนุโลม": "{:,.0f}",
                "ปริมาณงานรวม": "{:,.0f}",
                "อัตราอนุมัติผิดรวม (%)": "{:.3f}%",
            },
            align={"อันดับ": "center", "ชื่อเล่น — ชื่อ-นามสกุล": "left", "ทีม": "center"},
            rank_mode="err",
            pill_cols={"ทีม"},
            highlight_err_cols={"อนุมัติผิด (ไม่อนุโลม)"},
            max_height_px=340,
        )

with ec_r:
    with st.container(border=True):
        st.markdown("**ยอดผิด QC สูงสุด 10 อันดับ — พนักงาน Temp**")
        pe10 = tmp["error_df"].head(10).iloc[::-1]
        cols_p = ["#F59E0B" if i < 7 else ("#F97316" if i == 7 else ("#FB7185" if i == 8 else "#E11D48")) for i in range(len(pe10))]
        fig_ep = go.Figure(
            go.Bar(
                y=pe10["ชื่อ-นามสกุล"],
                x=pe10["ยอดผิด QC"],
                orientation="h",
                marker_color=cols_p,
                marker_cornerradius=6,
                text=[fmt_int(v) for v in pe10["ยอดผิด QC"]],
                textposition="outside",
            )
        )
        apply_chart_style(fig_ep, height=320)
        st.plotly_chart(fig_ep, use_container_width=True, config={"displayModeBar": False})
        render_glass_table(
            tmp["error_df"],
            formats={
                "วันทำงาน": "{:,.0f}",
                "อนุมัติรวม": "{:,.0f}",
                "ยอดผิด QC": "{:,.0f}",
                "อัตราผิด (%)": "{:.3f}%",
            },
            align={"อันดับ": "center", "ชื่อ-นามสกุล": "left"},
            rank_mode="err",
            highlight_err_cols={"ยอดผิด QC"},
            max_height_px=340,
        )

# ---------------------------------------------------------------------------
# SECTION 06: มูลค่าที่ตรวจสอบได้ (6_กรอก_ค่าใช้จ่าย_QC)
# ---------------------------------------------------------------------------
cost = bundle["cost"]
cm_list = cost["months"]
base = cost["baseline"]
sec_header(
    "sec-cost",
    "06",
    "มูลค่าที่ตรวจสอบได้ (T+7, R1–R7, SLA)",
    f"เปรียบเทียบฐานปี {cost['prev_year']} กับแนวโน้มรายเดือนปี {cost['curr_year']} · ล่าสุด {cost['latest'].get('raw_label', '-')}",
    badge_text="✓ ข้อมูลครบ",
    badge_cls="blue",
    num_cls="teal",
)

k1, k2, k3 = st.columns(3)
k1.markdown(kpi_html("T+7 (Member · ล่าสุด)", fmt_money_compact(cost["latest"].get("t7", 0)), f"ฐานปี {cost['prev_year']}: {fmt_money_compact(base.get('t7', 0))}", "info"), unsafe_allow_html=True)
k2.markdown(kpi_html("R1–R7 (Non-Member · ล่าสุด)", fmt_money_compact(cost["latest"].get("r1_r7", 0)), f"ฐานปี {cost['prev_year']}: {fmt_money_compact(base.get('r1_r7', 0))}", "info"), unsafe_allow_html=True)
k3.markdown(kpi_html("SLA (Illegal · ล่าสุด)", fmt_money_compact(cost["latest"].get("sla", 0)), f"ฐานปี {cost['prev_year']}: {fmt_money_compact(base.get('sla', 0))}", "up"), unsafe_allow_html=True)

st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
cc1, cc2, cc3 = st.columns(3, gap="medium")
for col, key, title_txt, color_hex in [
    (cc1, "t7", "T+7 (Member)", "#2563EB"),
    (cc2, "r1_r7", "R1–R7 (Non-Member)", "#0EA5E9"),
    (cc3, "sla", "SLA (Illegal)", "#0D9488"),
]:
    with col:
        with st.container(border=True):
            st.markdown(f"**{title_txt}**")
            xs = [f"ปี {cost['prev_year']}"] + [m["label"] for m in cm_list]
            ys = [float(base.get(key, 0) or 0)] + [float(m.get(key, 0) or 0) for m in cm_list]
            fig_c = go.Figure()
            fig_c.add_trace(
                go.Bar(
                    x=[xs[0]],
                    y=[ys[0]],
                    marker_color="#94A3B8",
                    marker_cornerradius=6,
                    showlegend=False,
                )
            )
            fig_c.add_trace(
                go.Scatter(
                    x=xs[1:],
                    y=ys[1:],
                    mode="lines+markers",
                    line=dict(color=color_hex, width=3, shape="spline"),
                    marker=dict(size=7, color=color_hex),
                    fill="tozeroy",
                    fillcolor="rgba(37, 99, 235, 0.10)" if color_hex == "#2563EB" else (
                        "rgba(14, 165, 233, 0.10)" if color_hex == "#0EA5E9" else "rgba(13, 148, 136, 0.10)"
                    ),
                    showlegend=False,
                    hovertemplate="%{x}: <b>฿%{y:,.0f}</b><extra></extra>",
                )
            )
            apply_chart_style(fig_c, height=235)
            st.plotly_chart(fig_c, use_container_width=True, config={"displayModeBar": False})

# ---------------------------------------------------------------------------
# SECTION 07: Performance ทีม QC (5_กรอก_ทีม_QC)
# ---------------------------------------------------------------------------
qct = bundle["qc_team"]
qc_chg_txt = f"{'↑' if (qct['checked_pct_chg'] or 0) >= 0 else '↓'} {qct['checked_pct_chg']:+.1f}% จากเดือนก่อน" if qct["checked_pct_chg"] is not None else "—"
qc_chg_cls = "up" if (qct["checked_pct_chg"] or 0) >= 0 else "down"
err_chg_txt = f"{'↓' if (qct['err_pct_chg'] or 0) <= 0 else '↑'} {qct['err_pct_chg']:+.1f}% จากเดือนก่อน" if qct["err_pct_chg"] is not None else "—"
err_chg_cls = "up" if (qct["err_pct_chg"] or 0) <= 0 else "down"

sec_header(
    "sec-qct",
    "07",
    "Performance ทีม QC",
    f"สมาชิก {qct['member_count']} คน · T+7 {fmt_int(qct['t7_total'])} · R1–R10 {fmt_int(qct['r_total'])}",
)

k1, k2, k3, k4 = st.columns(4)
k1.markdown(kpi_html("งานตรวจรวมทีม QC", fmt_int(qct["checked_total"]), qc_chg_txt, qc_chg_cls), unsafe_allow_html=True)
k2.markdown(kpi_html("เฉลี่ย Product / Day", fmt_int(qct["avg_pd"]), f"{fmt_int(qct['total_days'])} วันทำงานรวม", "info"), unsafe_allow_html=True)
k3.markdown(kpi_html("ยอดเจอผิดทั้งหมด", fmt_int(qct["found_err"]), err_chg_txt, err_chg_cls), unsafe_allow_html=True)
k4.markdown(kpi_html("สัดส่วน T+7", f"{(qct['t7_total'] / max(qct['checked_total'], 1) * 100):.1f}%", f"R1–R10: {fmt_int(qct['r_total'])}", "muted"), unsafe_allow_html=True)

st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
ql, qr = st.columns([1.05, 1.05], gap="medium")
qct_mem = qct["sorted_members"]
with ql:
    with st.container(border=True):
        st.markdown("**อันดับ Product / Day รายบุคคล**")
        names_rev = [m["nickname"] for m in reversed(qct_mem)]
        vals_rev = [float(m.get("prod_day", 0) or 0) for m in reversed(qct_mem)]
        fig_qp = go.Figure(
            go.Bar(
                y=names_rev,
                x=vals_rev,
                orientation="h",
                marker_color="#2563EB",
                marker_cornerradius=7,
                text=[f"{v:,.0f}" for v in vals_rev],
                textposition="outside",
            )
        )
        fig_qp.add_vline(
            x=qct["avg_pd"],
            line_dash="dash",
            line_color="#E11D48",
            annotation_text=f"เฉลี่ย {fmt_int(qct['avg_pd'])}",
            annotation_font_color="#E11D48",
        )
        apply_chart_style(fig_qp, height=270)
        st.plotly_chart(fig_qp, use_container_width=True, config={"displayModeBar": False})

with qr:
    with st.container(border=True):
        st.markdown("**สัดส่วน T+7 เทียบ R1–R10**")
        names_q = [m["nickname"] for m in qct_mem]
        fig_qs = go.Figure()
        fig_qs.add_trace(go.Bar(name="T+7", x=names_q, y=[float(m.get("t7", 0) or 0) for m in qct_mem], marker_color="#1E3A6D", marker_cornerradius=6))
        fig_qs.add_trace(go.Bar(name="R1–R10", x=names_q, y=[float(m.get("r1_r10", 0) or 0) for m in qct_mem], marker_color="#38BDF8", marker_cornerradius=6))
        fig_qs.update_layout(barmode="stack")
        apply_chart_style(fig_qs, height=270)
        st.plotly_chart(fig_qs, use_container_width=True, config={"displayModeBar": False})

with st.container(border=True):
    st.markdown("**ตารางสรุปผลงานทีม QC**")
    render_glass_table(
        qct["df"],
        formats={
            "T+7": "{:,.0f}",
            "R1–R10": "{:,.0f}",
            "รวมทั้งหมด": "{:,.0f}",
            "เจอผิด": "{:,.0f}",
            "วันทำงาน": "{:,.0f}",
            "Product / Day": "{:,.0f}",
        },
        align={"อันดับ": "center", "ชื่อเล่น": "left", "ชื่อ-นามสกุล": "left"},
        rank_mode="perf",
        bold_cols={"รวมทั้งหมด", "Product / Day"},
        total_last_row=True,
    )