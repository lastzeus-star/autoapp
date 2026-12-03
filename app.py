from __future__ import annotations

import os
from datetime import date
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

from report_engine import (
    analyze,
    build_opinions,
    create_excel_analysis,
    create_word_report,
    filter_data,
    load_excel_files,
    load_folder,
)


ROOT = Path(__file__).resolve().parent
TEMPLATE = ROOT / "templates" / "report_template.docx"
st.set_page_config(page_title="제조 생산실적 분석", page_icon="🏭", layout="wide")

st.markdown(
    """
    <style>
    .stApp { background: #f5f7fb; }
    [data-testid="stMetric"] {
      background: white; border: 1px solid #e3eaf3; padding: 16px 18px;
      border-radius: 12px; box-shadow: 0 2px 8px rgba(20,50,80,.05);
    }
    .main-title { color:#17365d; font-weight:750; letter-spacing:-.03em; }
    </style>
    """,
    unsafe_allow_html=True,
)
st.markdown('<h1 class="main-title">🏭 제조 생산실적 분석·보고 자동화</h1>', unsafe_allow_html=True)
st.caption("엑셀 데이터를 검증·통합하고, 필터 조건에 맞는 분석 결과와 보고서를 생성합니다.")

cloud_env = any(
    os.environ.get(key, "").lower() in {"1", "true", "yes"}
    for key in ("IS_STREAMLIT_CLOUD", "STREAMLIT_SHARING")
)
local_paths_allowed = os.name == "nt" and os.environ.get("MANUFACTURING_AX_LOCAL_MODE") == "1" and not cloud_env

with st.sidebar:
    st.header("① 데이터 입력")
    modes = ["엑셀 파일 업로드"] + (["로컬 폴더"] if local_paths_allowed else [])
    input_mode = st.radio("입력 방식", modes)
    if cloud_env:
        st.info("클라우드에서는 파일 업로드와 다운로드만 지원합니다.")
    folder_value = ""
    uploads = None
    if input_mode == "로컬 폴더" and local_paths_allowed:
        folder_value = st.text_input("분석 대상 폴더 경로", value=str(ROOT / "input"), help="폴더 안의 .xlsx, .xlsm, .xls 파일을 읽습니다.")
        if st.button("폴더에서 파일 불러오기", type="primary", use_container_width=True):
            try:
                with st.spinner("엑셀 파일을 탐색하고 검증하는 중입니다..."):
                    result = load_folder(folder_value)
                st.session_state["load_result"] = result
            except Exception as exc:
                st.error(f"폴더를 처리하지 못했습니다. 경로와 파일을 확인하세요.\n\n{exc}")
    else:
        uploads = st.file_uploader(
            "생산실적 엑셀 파일 (여러 파일 선택 가능)",
            type=["xlsx", "xlsm", "xls"],
            accept_multiple_files=True,
            help="첫 번째 시트의 필수 열: 일자, 생산라인, 품목, 계획수량, 생산수량, 불량수량, 정지시간(분)",
        )
        if st.button("업로드 파일 분석", type="primary", use_container_width=True, disabled=not uploads):
            with st.spinner("업로드 파일을 통합하고 검증하는 중입니다..."):
                st.session_state["load_result"] = load_excel_files(uploads or [])

    st.divider()
    st.header("② 분석 조건")
    result = st.session_state.get("load_result")
    if result is None or result.data.empty:
        st.caption("먼저 데이터를 불러오세요.")
    else:
        data = result.data
        earliest = data["일자"].min().date()
        latest = data["일자"].max().date()
        selected_period = st.date_input("분석 기간", value=(earliest, latest), min_value=earliest, max_value=latest)
        lines = st.multiselect("생산라인", sorted(data["생산라인"].dropna().unique()), default=sorted(data["생산라인"].dropna().unique()))
        products = st.multiselect("제품", sorted(data["품목"].dropna().unique()), default=sorted(data["품목"].dropna().unique()))
        attainment_target = st.number_input("생산 달성률 목표 (%)", min_value=0.0, max_value=300.0, value=100.0, step=1.0)
        defect_limit = st.number_input("불량률 허용 기준 (%)", min_value=0.0, max_value=100.0, value=2.0, step=0.1)

st.markdown("#### 데이터 파일")
load_result = st.session_state.get("load_result")
if load_result is None:
    st.info("왼쪽에서 엑셀 파일을 업로드하거나 로컬 입력 폴더를 지정해 시작하세요.")
    st.stop()

file_col, row_col, issue_col = st.columns(3)
file_col.metric("확인한 파일", len(load_result.files))
row_col.metric("정상 통합 행", len(load_result.data))
issue_col.metric("검증·중복 항목", len(load_result.issues))
with st.expander("파일 목록 및 데이터 미리보기", expanded=True):
    st.write("**분석 대상 파일:** " + (", ".join(load_result.files) if load_result.files else "없음"))
    if not load_result.data.empty:
        st.dataframe(load_result.data.head(100), use_container_width=True, hide_index=True)
    if not load_result.issues.empty:
        st.warning("일부 행/파일은 오류 또는 이상값으로 분석에서 제외되었거나 중복으로 제거되었습니다.")
        st.dataframe(load_result.issues, use_container_width=True, hide_index=True)
    elif load_result.data.empty:
        st.error("분석 가능한 데이터가 없습니다. 오류 내역과 필수 열 이름을 확인하세요.")

if load_result.data.empty:
    st.stop()

if isinstance(selected_period, tuple) and len(selected_period) == 2:
    start_date, end_date = selected_period
elif isinstance(selected_period, date):
    start_date = end_date = selected_period
else:
    start_date, end_date = data["일자"].min().date(), data["일자"].max().date()

filtered = filter_data(
    load_result.data, start_date, end_date,
    lines if lines else [],
    products if products else [],
)
analysis = analyze(filtered, attainment_target, defect_limit)
total = analysis["total"]

st.markdown("### 생산실적 요약")
kpi_specs = [
    ("계획 생산수량", total["계획수량"], "개"),
    ("실제 생산수량", total["생산수량"], "개"),
    ("생산 달성률", total["달성률(%)"], "%"),
    ("불량수량", total["불량수량"], "개"),
    ("불량률", total["불량률(%)"], "%"),
    ("양품수량", total["양품수량"], "개"),
    ("누적 정지시간", total["정지시간(분)"], "분"),
]
kpi_cols = st.columns(4)
for idx, (label, value, unit) in enumerate(kpi_specs):
    formatted = f"{value:,.2f}{unit}" if unit == "%" else f"{value:,.0f}{unit}"
    kpi_cols[idx % 4].metric(label, formatted)

status_cols = st.columns(2)
attainment_state = "정상" if total["달성률(%)"] >= attainment_target else "주의"
defect_state = "정상" if total["불량률(%)"] <= defect_limit else "기준 초과"
if attainment_state == "정상":
    status_cols[0].success(f"달성률 상태: {attainment_state} (목표 {attainment_target:.1f}%)")
else:
    status_cols[0].warning(f"달성률 상태: {attainment_state} (목표 {attainment_target:.1f}%)")
if defect_state == "정상":
    status_cols[1].success(f"불량률 상태: {defect_state} (허용 {defect_limit:.2f}%)")
else:
    status_cols[1].error(f"불량률 상태: {defect_state} (허용 {defect_limit:.2f}%)")

st.markdown("### 인터랙티브 분석")
dates = analysis["dates"]
line_stats = analysis["lines"]
product_stats = analysis["products"]
chart1, chart2 = st.columns(2)
if filtered.empty:
    st.info("선택한 필터 조건에 해당하는 데이터가 없습니다. 조건을 변경하세요.")
else:
    with chart1:
        st.plotly_chart(px.line(dates, x="일자", y=["계획수량", "생산수량"], markers=True, title="일자별 계획·생산 실적 추이"), use_container_width=True)
    with chart2:
        st.plotly_chart(px.bar(line_stats, x="생산라인", y=["계획수량", "생산수량"], barmode="group", title="생산라인별 계획 대비 실적"), use_container_width=True)
    chart3, chart4 = st.columns(2)
    with chart3:
        st.plotly_chart(px.bar(line_stats, x="생산라인", y="불량률(%)", title="생산라인별 불량률", color="불량률(%)", color_continuous_scale="RdYlGn_r"), use_container_width=True)
    with chart4:
        st.plotly_chart(px.bar(product_stats, x="품목", y="생산수량", title="제품별 생산수량", color="생산수량", color_continuous_scale="Blues"), use_container_width=True)
    chart5, chart6 = st.columns(2)
    with chart5:
        st.plotly_chart(px.bar(product_stats, x="품목", y="불량률(%)", title="제품별 불량률", color="불량률(%)", color_continuous_scale="RdYlGn_r"), use_container_width=True)
    with chart6:
        st.plotly_chart(px.bar(line_stats, x="생산라인", y="정지시간(분)", title="생산라인별 설비 정지시간", color="정지시간(분)", color_continuous_scale="Oranges"), use_container_width=True)

st.markdown("### 분석표")
line_tab, product_tab, date_tab = st.tabs(["생산라인별", "제품별", "날짜별"])
with line_tab:
    st.dataframe(line_stats, use_container_width=True, hide_index=True)
    below = analysis["below_target"]
    above = analysis["above_defect"]
    if not below.empty:
        st.warning("생산 달성률 목표 미달 생산라인")
        st.dataframe(below, use_container_width=True, hide_index=True)
    if not above.empty:
        st.error("불량률 허용 기준 초과 생산라인")
        st.dataframe(above, use_container_width=True, hide_index=True)
with product_tab:
    st.dataframe(product_stats, use_container_width=True, hide_index=True)
with date_tab:
    st.dataframe(dates, use_container_width=True, hide_index=True)

opinions = build_opinions(analysis)
st.markdown("### 자동 분석 의견 및 후속 조치")
for text in opinions["opinions"]:
    st.write(f"- {text}")
for text in opinions["checks"]:
    st.info(f"확인 사항: {text}")
for text in opinions["followups"]:
    st.write(f"**후속 조치:** {text}")

st.markdown("### 보고서 생성 및 다운로드")
st.caption("현재 화면의 기간·라인·제품 필터와 기준값을 동일하게 적용해 Word/Excel을 생성합니다.")
word_bytes = create_word_report(filtered, analysis, load_result.issues, TEMPLATE)
excel_bytes = create_excel_analysis(filtered, analysis, load_result.issues)
download_left, download_right = st.columns(2)
stamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
download_left.download_button("📄 Word 보고서 다운로드", word_bytes, f"생산실적_분석보고서_{stamp}.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
download_right.download_button("📊 Excel 분석 자료 다운로드", excel_bytes, f"생산실적_분석자료_{stamp}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

if input_mode == "로컬 폴더" and local_paths_allowed:
    if st.button("현재 조건으로 output 폴더에 저장"):
        from report_engine import save_outputs
        word_path, excel_path = save_outputs(ROOT / "output", filtered, analysis, load_result.issues, TEMPLATE)
        st.success(f"저장 완료: {word_path.name}, {excel_path.name}")
