from __future__ import annotations

from datetime import date
import os
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

from inventory_report import (
    build_analysis,
    create_excel_report,
    create_powerpoint_report,
    create_word_report,
    save_report_files,
)
from inventory_service import load_workbooks


ROOT = Path(__file__).resolve().parent
LOCAL_OUTPUT_ENABLED = os.getenv("INVENTORY_LOCAL_OUTPUT", "").strip() == "1"

st.set_page_config(
    page_title="불용품 관리 대시보드",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .block-container {padding-top: 1.6rem; padding-bottom: 2rem; max-width: 1440px;}
    [data-testid="stMetric"] {
      background: linear-gradient(135deg, #ffffff 0%, #f5f8fc 100%);
      border: 1px solid #e4eaf2; padding: 18px 20px; border-radius: 14px;
      box-shadow: 0 3px 12px rgba(27, 49, 79, .05);
    }
    [data-testid="stMetricLabel"] {color: #506078;}
    .intro {color:#5d6b80; margin-top:-10px; margin-bottom:22px;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("불용품 관리 대시보드")
st.markdown(
    '<div class="intro">발생부터 재사용·재활용·폐기까지, 업로드한 자료를 같은 조건으로 분석합니다.</div>',
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("분석 데이터")
    uploads = st.file_uploader(
        "Excel 파일 선택",
        type=["xlsx", "xlsm"],
        accept_multiple_files=True,
        help="헤더에 발생 날짜, 품목, 수량, 최종 폐기 및 활용, 최종 금액 열이 있는 파일을 선택하세요.",
    )
    st.caption("개인 PC의 폴더를 웹앱이 임의로 읽지 않습니다. 폴더 일괄 처리는 로컬에서 batch.py를 사용하세요.")

if not uploads:
    st.info("분석할 Excel 파일을 사이드바에서 업로드해 주세요.")
    st.markdown(
        """
        **지원되는 분석 항목**
        - 발생 건수, 수량, 최종 금액
        - 처리 결과(재사용·재활용·폐기)와 발생 사유
        - 월별·품목별 집계, 중복 및 데이터 검증

        목표 생산량, 불량률, 원인 등 파일에 없는 지표는 계산하거나 추정하지 않습니다.
        """
    )
    st.stop()

try:
    with st.spinner("파일을 읽고 데이터 품질을 확인하고 있습니다..."):
        frames, validation = load_workbooks(uploads)
except Exception as exc:
    st.error(f"파일을 불러오지 못했습니다: {exc}")
    st.caption("Excel 형식과 필수 열(발생 날짜, 품목, 수량, 최종 폐기 및 활용, 최종 금액)을 확인해 주세요.")
    st.stop()

all_records = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
if all_records.empty:
    st.warning("분석할 수 있는 정상 데이터가 없습니다. 데이터 검증 결과를 확인해 주세요.")
    if not validation.empty:
        st.dataframe(validation, use_container_width=True, hide_index=True)
    st.stop()

with st.sidebar:
    st.divider()
    st.header("분석 조건")
    min_date = all_records["발생일자"].min().date()
    max_date = all_records["발생일자"].max().date()
    selected_dates = st.date_input(
        "발생 기간",
        value=(min_date, max_date),
        min_value=min_date,
        max_value=max_date,
    )
    item_values = sorted(all_records["품목"].dropna().astype(str).unique())
    disposition_values = sorted(all_records["처리결과"].dropna().astype(str).unique())
    reason_values = sorted(all_records["발생사유"].dropna().astype(str).unique())
    selected_items = st.multiselect("품목", item_values, default=item_values)
    selected_dispositions = st.multiselect("최종 처리 결과", disposition_values, default=disposition_values)
    selected_reasons = st.multiselect("발생 사유", reason_values, default=reason_values)

if isinstance(selected_dates, tuple) and len(selected_dates) == 2:
    start_date, end_date = selected_dates
elif isinstance(selected_dates, list) and len(selected_dates) == 2:
    start_date, end_date = selected_dates
else:
    start_date = end_date = selected_dates if isinstance(selected_dates, date) else min_date

filtered = all_records.loc[
    all_records["발생일자"].dt.date.between(start_date, end_date)
    & all_records["품목"].astype(str).isin(selected_items)
    & all_records["처리결과"].astype(str).isin(selected_dispositions)
    & all_records["발생사유"].astype(str).isin(selected_reasons)
].copy()
analysis = build_analysis(filtered, validation, start_date, end_date)

st.caption(
    f"분석 기간: {start_date:%Y-%m-%d} ~ {end_date:%Y-%m-%d} · "
    f"조건 적용 후 {len(filtered):,}건 · 원본 파일 {len(uploads)}개"
)

if filtered.empty:
    st.warning("선택한 조건에 해당하는 데이터가 없습니다. 사이드바의 필터를 조정해 주세요.")
else:
    kpis = analysis["kpis"]
    cols = st.columns(4)
    cols[0].metric("처리 기록", f'{kpis["건수"]:,}건')
    cols[1].metric("처리 수량", f'{kpis["수량"]:,}')
    cols[2].metric("최종 금액 합계", f'{kpis["금액"]:,.0f}')
    cols[3].metric("재활용·매각 비중", f'{kpis["재활용비중"]:.1f}%')

    chart_left, chart_right = st.columns(2)
    with chart_left:
        st.subheader("월별 처리 현황")
        monthly = analysis["월별"]
        if not monthly.empty:
            fig = px.bar(
                monthly,
                x="월",
                y="건수",
                color="처리결과",
                barmode="stack",
                color_discrete_sequence=["#168C83", "#5384D6", "#E6A23C", "#9AA6B2"],
            )
            fig.update_layout(margin=dict(l=5, r=5, t=15, b=5), legend_title_text="")
            st.plotly_chart(fig, use_container_width=True)
    with chart_right:
        st.subheader("처리 결과 구성")
        disposition = analysis["처리별"]
        if not disposition.empty:
            fig = px.pie(
                disposition,
                names="처리결과",
                values="건수",
                hole=0.56,
                color_discrete_sequence=["#168C83", "#5384D6", "#E6A23C", "#9AA6B2"],
            )
            fig.update_layout(margin=dict(l=5, r=5, t=15, b=5), legend_title_text="")
            st.plotly_chart(fig, use_container_width=True)

    st.subheader("품목별 분석")
    st.dataframe(analysis["품목별"], use_container_width=True, hide_index=True)

    left, right = st.columns(2)
    with left:
        st.subheader("연도별 분석")
        st.dataframe(analysis["연도별"], use_container_width=True, hide_index=True)
        st.subheader("발생 사유 분석")
        st.dataframe(analysis["사유별"], use_container_width=True, hide_index=True)
    with right:
        st.subheader("월별 분석")
        st.dataframe(monthly, use_container_width=True, hide_index=True)

st.subheader("분석 의견 및 확인 사항")
for note in analysis["의견"]:
    st.write(f"• {note}")

with st.expander("데이터 검증 결과", expanded=not validation.empty):
    if validation.empty:
        st.success("중복 또는 필수값 오류가 발견되지 않았습니다.")
    else:
        st.dataframe(validation, use_container_width=True, hide_index=True)

st.subheader("보고서 생성")
filter_signature = (
    int(pd.util.hash_pandas_object(all_records, index=True).sum()),
    start_date.isoformat(),
    end_date.isoformat(),
    tuple(selected_items),
    tuple(selected_dispositions),
    tuple(selected_reasons),
)
if st.button("Word·Excel·PPT 보고서 생성", type="primary"):
    try:
        with st.spinner("Word·Excel·PowerPoint 보고서를 준비하고 있습니다..."):
            word_bytes = create_word_report(analysis, ROOT / "templates" / "company_report_template.docx")
            excel_bytes = create_excel_report(analysis)
            powerpoint_bytes = create_powerpoint_report(analysis)
            saved_paths = None
            if LOCAL_OUTPUT_ENABLED:
                saved_paths = save_report_files(
                    word_bytes, excel_bytes, ROOT / "output", powerpoint_bytes
                )
        st.session_state["generated_reports"] = {
            "signature": filter_signature,
            "word": word_bytes,
            "excel": excel_bytes,
            "powerpoint": powerpoint_bytes,
            "saved_paths": saved_paths,
        }
    except Exception as exc:
        st.error(f"보고서 생성에 실패했습니다: {exc}")

generated = st.session_state.get("generated_reports")
if generated and generated["signature"] == filter_signature:
    report_col, excel_col, powerpoint_col = st.columns(3)
    report_col.download_button(
        "Word 보고서 다운로드",
        data=generated["word"],
        file_name=f"불용품_분석보고서_{start_date:%Y%m%d}_{end_date:%Y%m%d}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        use_container_width=True,
    )
    excel_col.download_button(
        "Excel 분석 자료 다운로드",
        data=generated["excel"],
        file_name=f"불용품_분석자료_{start_date:%Y%m%d}_{end_date:%Y%m%d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    powerpoint_col.download_button(
        "PPT 보고서 다운로드",
        data=generated["powerpoint"],
        file_name=f"불용품_분석보고서_{start_date:%Y%m%d}_{end_date:%Y%m%d}.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        use_container_width=True,
    )
    if generated["saved_paths"]:
        st.success(f"로컬 output 폴더에 저장했습니다: {generated['saved_paths'][0].parent}")
    else:
        st.caption("다운로드 파일은 현재 화면과 동일한 필터 조건입니다. Cloud 모드에서는 서버 폴더에 저장하지 않습니다.")
else:
    st.caption("보고서를 생성하면 현재 조건에 맞는 Word·Excel·PPT 파일을 다운로드할 수 있습니다.")
