"""app.py — Streamlit web interface for generating MLPR Monthly Report PowerPoint decks."""
from __future__ import annotations

import tempfile
from pathlib import Path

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

st.title("📊 MLPR Slide System")
st.caption("ระบบสร้างสไลด์รายงานผลประกอบการประจำเดือนอัตโนมัติ (ทีม TG, Temp และ QC)")

uploaded = st.file_uploader(
    "อัปโหลดไฟล์ Excel ต้นฉบับ (`MLPR_Template_กรอกข้อมูลง่าย.xlsx`)",
    type=["xlsx"],
)

if uploaded is None:
    st.info("อัปโหลดไฟล์ Excel เพื่อเลือกเดือนและสร้างสไลด์ PowerPoint ทั้งชุดได้ทันทีครับ")
    st.stop()

with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tf:
    tf.write(uploaded.getbuffer())
    xlsx_tmp = Path(tf.name)

months = get_available_months_from_excel(xlsx_tmp)
if not months:
    st.error("ไม่พบชีทเดือนรูปแบบ YYYY-MM ในไฟล์ Excel ที่อัปโหลด")
    st.stop()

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

    st.success(f"สร้างสไลด์เสร็จสมบูรณ์! รวมทั้งหมด **{res['total_slides']} หน้า** ({res['month_th']})")
    with open(out_pptx, "rb") as f:
        st.download_button(
            label=f"⬇️ ดาวน์โหลด {out_pptx.name}",
            data=f.read(),
            file_name=out_pptx.name,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary",
        )
    st.json(res["sections"])
