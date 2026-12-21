"""app.py — Streamlit web interface for MLPR Slide System (supports Google Sheet URL & .xlsx upload)."""
from __future__ import annotations

import re
import tempfile
from pathlib import Path

import requests
import streamlit as st

from pptx_builder import (
    DEFAULT_QC_TOPICS,
    build_full_presentation,
    get_available_months_from_excel,
)

st.set_page_config(
    page_title="MLPR Slide System — ระบบสร้างสไลด์รายงานประจำเดือน",
    page_icon="📊",
    layout="wide",
)

SHEET_ID_RE = re.compile(r"/spreadsheets/d/([a-zA-Z0-9-_]+)")


def extract_sheet_id(url_or_id: str) -> str | None:
    s = (url_or_id or "").strip()
    if not s:
        return None
    m = SHEET_ID_RE.search(s)
    if m:
        return m.group(1)
    # Allow pasting raw Sheet ID directly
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
            "กรุณาตรวจสอบว่าตั้งค่าแชร์เป็น 'ทุกคนที่มีลิงก์ (ผู้มีสิทธิ์อ่าน)' แล้ว"
        )
    content_type = resp.headers.get("Content-Type", "").lower()
    if "html" in content_type or not resp.content.startswith(b"PK"):
        raise RuntimeError(
            "ไฟล์ที่ได้รับไม่ใช่ Excel (.xlsx) — กรุณาเปิดสิทธิ์แชร์ Google Sheet เป็น "
            "'ทุกคนที่มีลิงก์ (ผู้มีสิทธิ์อ่าน / Viewer)' แล้วลองใหม่อีกครั้งครับ"
        )
    return resp.content


st.title("📊 MLPR Slide System")
st.caption("ระบบสร้างสไลด์รายงานผลประกอบการประจำเดือนอัตโนมัติ (ทีม TG, Temp และ QC)")

source_mode = st.radio(
    "เลือกแหล่งข้อมูล",
    options=["🔗 ใส่ลิงก์ Google Sheet (แนะนำ)", "📁 อัปโหลดไฟล์ Excel (.xlsx)"],
    horizontal=True,
)

xlsx_bytes: bytes | None = None
source_label = ""

if source_mode.startswith("🔗"):
    col_url, col_ref = st.columns([5, 1])
    with col_url:
        sheet_url = st.text_input(
            "วาง URL Google Sheet",
            placeholder="https://docs.google.com/spreadsheets/d/xxxxxxxxxxxxxxxx/edit",
            help="ต้องตั้งค่าแชร์ใน Google Sheet เป็น 'ทุกคนที่มีลิงก์ → ผู้มีสิทธิ์อ่าน (Viewer)'",
        )
    with col_ref:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        if st.button("🔄 รีเฟรชข้อมูล", use_container_width=True):
            st.cache_data.clear()

    sheet_id = extract_sheet_id(sheet_url)
    if sheet_url.strip() and not sheet_id:
        st.warning("รูปแบบ URL ไม่ถูกต้องครับ กรุณาวางลิงก์เต็มจาก Google Sheet (ที่มี `/spreadsheets/d/...`)")
    elif sheet_id:
        try:
            with st.spinner("กำลังดึงข้อมูลล่าสุดจาก Google Sheet..."):
                xlsx_bytes = download_gsheet_as_xlsx(sheet_id)
                source_label = f"Google Sheet ({sheet_id[:10]}...)"
            st.success(f"เชื่อมต่อ Google Sheet สำเร็จ! (ขนาด {len(xlsx_bytes) / 1024:,.1f} KB)")
        except Exception as exc:
            st.error(str(exc))
else:
    uploaded = st.file_uploader(
        "อัปโหลดไฟล์ Excel ต้นฉบับ (`MLPR_Template_กรอกข้อมูลง่าย.xlsx`)",
        type=["xlsx"],
    )
    if uploaded is not None:
        xlsx_bytes = uploaded.getvalue()
        source_label = uploaded.name

if xlsx_bytes is None:
    st.info("วาง URL Google Sheet หรืออัปโหลดไฟล์ Excel เพื่อเลือกเดือนและสร้างสไลด์ PowerPoint ทั้งชุดได้ทันทีครับ")
    st.stop()

with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tf:
    tf.write(xlsx_bytes)
    xlsx_tmp = Path(tf.name)

months = get_available_months_from_excel(xlsx_tmp)
if not months:
    st.error("ไม่พบชีทเดือนรูปแบบ YYYY-MM ในไฟล์ที่เลือก กรุณาตรวจสอบโครงสร้างชีทครับ")
    st.stop()

st.divider()
col_left, col_right = st.columns([1, 2])
with col_left:
    selected_month = st.selectbox(
        "เลือกเดือนที่ต้องการออกรายงาน",
        options=sorted(months, reverse=True),
        index=0,
    )
    selected_topics = st.multiselect(
        "หัวข้อ QC ที่ต้องการสร้าง (ส่วนที่ 3)",
        options=DEFAULT_QC_TOPICS,
        default=DEFAULT_QC_TOPICS,
    )

with col_right:
    st.markdown("**เลือกส่วนของสไลด์ที่ต้องการรวมในรายงาน**")
    c1, c2 = st.columns(2)
    with c1:
        inc_cover = st.checkbox("1. หน้าปก", value=True)
        inc_agenda = st.checkbox("2. หน้าสารบัญ", value=True)
        inc_qc = st.checkbox("3. ผลประกอบการ QC (T+7, R1–R10)", value=True)
        inc_teams = st.checkbox("4. Performance พนักงานทีมหลัก (TG)", value=True)
        inc_temp = st.checkbox("5. Performance พนักงาน Temp", value=True)
    with c2:
        inc_rank_temp = st.checkbox("6.1 จัดอันดับพนักงาน Temp (ถ่วงน้ำหนัก)", value=True)
        inc_rank_tg = st.checkbox("6.2 จัดอันดับทีม TG (เฉลี่ย/วัน)", value=True)
        inc_err = st.checkbox("7. จัดอันดับยอดผิด (Temp & TG)", value=True)
        inc_cost = st.checkbox("8. ยอดค่าใช้จ่าย / มูลค่าที่ตรวจสอบได้", value=True)
        inc_qc_team = st.checkbox("9. Performance ทีม QC", value=True)

if st.button("🚀 สร้างไฟล์สไลด์ PowerPoint (.pptx)", type="primary", use_container_width=True):
    out_pptx = xlsx_tmp.with_name(f"MLPR_Monthly_Report_{selected_month}.pptx")
    with st.spinner(f"กำลังประมวลผลและสร้างสไลด์ประจำเดือน {selected_month}..."):
        res = build_full_presentation(
            xlsx_path=xlsx_tmp,
            target_month=selected_month,
            output_pptx_path=out_pptx,
            include_sections={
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
            },
            qc_topics=selected_topics or DEFAULT_QC_TOPICS,
        )

    st.success(f"สร้างสไลด์เสร็จสมบูรณ์! รวมทั้งหมด **{res['total_slides']} หน้า** ({res['month_th']}) จาก {source_label}")
    with open(out_pptx, "rb") as f:
        st.download_button(
            label=f"⬇️ ดาวน์โหลด {out_pptx.name}",
            data=f.read(),
            file_name=out_pptx.name,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary",
        )
    st.json(res["sections"])
