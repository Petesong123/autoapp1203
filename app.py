from __future__ import annotations

import os
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

import plotly.express as px
import streamlit as st

from report_engine import (
    apply_filters,
    analyze_production,
    build_insights,
    discover_excel_files,
    export_excel_report,
    find_report_template,
    generate_word_report,
    load_production_files,
)


ROOT = Path(__file__).resolve().parent
LOCAL_MODE = os.environ.get("MANUFACTURING_LOCAL_MODE") == "1"

st.set_page_config(
    page_title="생산실적 분석 · 업무보고",
    page_icon="🏭",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .block-container {padding-top: 1.6rem; padding-bottom: 2rem; max-width: 1500px;}
    [data-testid="stMetric"] {background:#f4f7fb; border:1px solid #e3eaf3;
        border-radius:12px; padding:14px 16px; min-height:110px;}
    [data-testid="stMetricLabel"] {color:#516174; font-weight:600;}
    h1, h2, h3 {color:#15283f;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("🏭 생산실적 분석 · 업무보고")
st.caption("엑셀 생산 데이터를 통합·검증하고, 동일한 분석 조건으로 대시보드와 보고서를 생성합니다.")

with st.sidebar:
    st.header("데이터 불러오기")
    uploaded_files = st.file_uploader(
        "생산실적 엑셀 파일 (여러 파일 선택 가능)",
        type=["xlsx", "xlsm"],
        accept_multiple_files=True,
        help="필수 열: 일자, 생산라인, 품목, 계획수량, 생산수량, 불량수량, 정지시간(분)",
    )
    chosen_paths: list[Path] = []
    if LOCAL_MODE:
        st.divider()
        st.subheader("로컬 폴더")
        input_path = st.text_input("분석할 폴더 경로", value=str(ROOT / "input"))
        if st.button("폴더에서 엑셀 탐색", use_container_width=True):
            folder = Path(input_path).expanduser()
            try:
                chosen_paths = discover_excel_files(folder)
                st.session_state["local_files"] = [str(p) for p in chosen_paths]
                st.session_state["local_folder"] = str(folder)
                if chosen_paths:
                    st.success(f"{len(chosen_paths)}개 파일을 찾았습니다.")
                else:
                    st.warning("폴더에 .xlsx 또는 .xlsm 파일이 없습니다.")
            except (OSError, ValueError) as exc:
                st.error(f"폴더를 확인할 수 없습니다: {exc}")
        local_files = st.session_state.get("local_files", [])
        if local_files:
            st.caption("선택된 로컬 파일")
            for name in local_files:
                st.write(f"• {Path(name).name}")
    st.divider()
    st.header("분석 조건")
    target_rate = st.number_input("생산 달성률 목표 (%)", min_value=0.0, max_value=500.0, value=95.0, step=1.0)
    defect_limit = st.number_input("허용 불량률 (%)", min_value=0.0, max_value=100.0, value=2.0, step=0.1)

sources: list[tuple[str, bytes | Path]] = [
    (f.name, f.getvalue()) for f in (uploaded_files or [])
]
sources.extend((Path(p).name, Path(p)) for p in st.session_state.get("local_files", []))

if not sources and (not LOCAL_MODE or "local_files" not in st.session_state):
    if LOCAL_MODE:
        input_dir = ROOT / "input"
        demo_paths = discover_excel_files(input_dir) if input_dir.is_dir() else []
    else:
        demo_paths = [
            ROOT / "input" / name
            for name in ("production_A.xlsx", "production_B.xlsx", "production_C.xlsx")
            if (ROOT / "input" / name).is_file()
        ]
    sources.extend((path.name, path) for path in demo_paths)
    if demo_paths:
        if LOCAL_MODE:
            st.info("input 폴더의 기본 엑셀 데이터를 표시 중입니다. 다른 폴더나 파일을 선택할 수 있습니다.")
        else:
            st.info("현재는 저장소에 포함된 production_A/B/C 실습용 더미 데이터를 표시 중입니다.")

if not sources:
    st.info("사이드바에서 엑셀 파일을 업로드하거나, 로컬 실행 모드에서 분석 폴더를 선택하세요.")
    st.markdown(
        """
        **빠른 시작**
        1. `run_local.bat`을 실행합니다.
        2. 브라우저에서 입력 파일을 업로드하거나 `input` 폴더를 선택합니다.
        3. 분석 조건을 조정하고 Word·Excel 결과물을 내려받습니다.
        """
    )
    st.stop()

with st.spinner("파일 통합 및 데이터 검증 중..."):
    loaded = load_production_files(sources)

if not loaded.issues.empty:
    with st.expander(f"데이터 검증 결과 · {len(loaded.issues)}건", expanded=loaded.data.empty):
        st.dataframe(loaded.issues, use_container_width=True, hide_index=True)

if loaded.data.empty:
    st.error("분석 가능한 데이터가 없습니다. 파일의 필수 열과 데이터 오류를 확인하세요.")
    st.stop()

with st.expander(f"처리 파일 {len(loaded.files_loaded)}개 · 미리보기", expanded=False):
    st.write("**분석 대상 파일**", ", ".join(loaded.files_loaded))
    st.dataframe(loaded.data.head(100), use_container_width=True, hide_index=True)

date_min = loaded.data["일자"].min().date()
date_max = loaded.data["일자"].max().date()
with st.sidebar:
    st.subheader("분석 대상 필터")
    selected_dates = st.date_input(
        "분석 기간",
        value=(date_min, date_max),
        min_value=date_min,
        max_value=date_max,
    )
    all_lines = sorted(loaded.data["생산라인"].astype(str).unique())
    all_products = sorted(loaded.data["품목"].astype(str).unique())
    selected_lines = st.multiselect("생산라인", all_lines, default=all_lines)
    selected_products = st.multiselect("제품", all_products, default=all_products)

if isinstance(selected_dates, (tuple, list)) and len(selected_dates) == 2:
    start_date, end_date = selected_dates
elif isinstance(selected_dates, date):
    start_date = end_date = selected_dates
else:
    start_date, end_date = date_min, date_max

filtered = apply_filters(
    loaded.data,
    start_date=start_date,
    end_date=end_date,
    lines=selected_lines,
    products=selected_products,
)
if filtered.empty:
    st.warning("현재 필터 조건에 해당하는 생산 데이터가 없습니다.")
    st.stop()

analysis = analyze_production(filtered, target_rate, defect_limit)
insights = build_insights(analysis, target_rate, defect_limit)

st.subheader("핵심 생산 KPI")
kpi = analysis["summary"]
cards = [
    ("계획 생산수량", f"{kpi['계획수량']:,.0f}"),
    ("실제 생산수량", f"{kpi['생산수량']:,.0f}"),
    ("생산 달성률", f"{kpi['달성률']:.1f}%", "정상" if kpi["달성률"] >= target_rate else "목표 미달"),
    ("불량수량", f"{kpi['불량수량']:,.0f}"),
    ("불량률", f"{kpi['불량률']:.2f}%", "정상" if kpi["불량률"] <= defect_limit else "기준 초과"),
    ("양품수량", f"{kpi['양품수량']:,.0f}"),
    ("누적 정지시간", f"{kpi['정지시간(분)']:,.0f}분"),
]
cols = st.columns(7)
for col, card in zip(cols, cards):
    col.metric(card[0], card[1], card[2] if len(card) == 3 else None)

st.subheader("보고서 미리보기 및 다운로드")
st.caption(f"보고서 필터: {start_date} ~ {end_date} · {len(selected_lines)}개 라인 · {len(selected_products)}개 품목")
template_path = find_report_template(ROOT)
if template_path is None:
    st.warning(
        "Word 양식을 찾지 못했습니다. 저장소 루트의 templates/report_template.docx, "
        "루트의 report_template.docx 또는 manufacturing_ax/templates/를 확인하세요. "
        "기본 양식으로 보고서를 생성합니다."
    )
else:
    st.caption(f"Word 양식: {template_path.relative_to(ROOT) if ROOT in template_path.parents else template_path.name}")
word_bytes = generate_word_report(
    filtered, analysis, insights, loaded.issues, target_rate, defect_limit,
    template_path=template_path,
)
excel_bytes = export_excel_report(filtered, analysis, loaded.issues)
download_timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

with st.expander("Word 보고서 미리보기 · 현재 필터 적용", expanded=True):
    st.markdown("### 생산실적 분석 보고서")
    st.caption(f"분석 대상 기간: {start_date} ~ {end_date}")
    st.markdown(
        f"**분석 개요:** {len(filtered):,}건, 생산라인 {filtered['생산라인'].nunique()}개, "
        f"품목 {filtered['품목'].nunique()}개를 분석했습니다."
    )
    st.markdown(
        f"**종합 실적:** 계획 {kpi['계획수량']:,.0f} · 실제 {kpi['생산수량']:,.0f} · "
        f"달성률 {kpi['달성률']:.2f}% · 불량 {kpi['불량수량']:,.0f} "
        f"({kpi['불량률']:.2f}%) · 양품 {kpi['양품수량']:,.0f} · "
        f"정지 {kpi['정지시간(분)']:,.0f}분"
    )
    st.markdown("**생산라인별 분석**")
    st.dataframe(analysis["생산라인별"], use_container_width=True, hide_index=True)
    st.markdown("**제품별 분석**")
    st.dataframe(analysis["제품별"], use_container_width=True, hide_index=True)
    st.markdown("**종합 의견 및 후속 조치**")
    for item in insights:
        st.markdown(f"- {item}")
st.info("Word 버튼은 .docx 파일을 다운로드합니다. 보고서 내용은 위 미리보기에서 확인할 수 있습니다.")

download_col1, download_col2 = st.columns(2)
download_col1.download_button(
    "Word 업무 보고서 다운로드", word_bytes,
    file_name=f"생산실적_분석보고서_{download_timestamp}.docx",
    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    use_container_width=True,
)
download_col2.download_button(
    "Excel 분석 자료 다운로드", excel_bytes,
    file_name=f"생산실적_분석자료_{download_timestamp}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
)

if LOCAL_MODE and st.button("Word·Excel 파일을 output 폴더에 저장", type="primary"):
    from report_engine import save_local_outputs

    saved = save_local_outputs(
        filtered, analysis, insights, loaded.issues, target_rate, defect_limit,
        ROOT / "output", ROOT / "templates" / "report_template.docx",
    )
    st.success(f"결과물을 저장했습니다: {saved[0].name}, {saved[1].name}")

st.subheader("생산 현황 시각화")
left, right = st.columns(2)
with left:
    daily = analysis["날짜별"]
    fig = px.line(
        daily, x="일자", y=["계획수량", "생산수량"], markers=True,
        title="일자별 계획 대비 생산 실적", labels={"value": "수량", "variable": "구분"},
        color_discrete_map={"계획수량": "#91a4b7", "생산수량": "#147d92"},
    )
    st.plotly_chart(fig, use_container_width=True)
with right:
    line = analysis["생산라인별"]
    fig = px.bar(
        line, x="생산라인", y=["계획수량", "생산수량"], barmode="group",
        title="생산라인별 계획 대비 실적", labels={"value": "수량", "variable": "구분"},
        color_discrete_map={"계획수량": "#91a4b7", "생산수량": "#147d92"},
    )
    st.plotly_chart(fig, use_container_width=True)
left, right = st.columns(2)
with left:
    fig = px.bar(
        line, x="생산라인", y="불량률", title="생산라인별 불량률",
        labels={"불량률": "불량률 (%)"}, color="불량률",
        color_continuous_scale=["#41a88a", "#f0b44d", "#d95757"],
    )
    fig.add_hline(y=defect_limit, line_dash="dash", line_color="#c24141", annotation_text="허용 기준")
    st.plotly_chart(fig, use_container_width=True)
with right:
    product = analysis["제품별"]
    fig = px.bar(
        product, x="품목", y="생산수량", title="제품별 생산수량 비교",
        labels={"생산수량": "수량"}, color="생산수량", color_continuous_scale="Teal",
    )
    st.plotly_chart(fig, use_container_width=True)
left, right = st.columns(2)
with left:
    fig = px.bar(
        product, x="품목", y="불량률", title="제품별 불량률 비교",
        labels={"불량률": "불량률 (%)"}, color="불량률",
        color_continuous_scale=["#41a88a", "#f0b44d", "#d95757"],
    )
    fig.add_hline(y=defect_limit, line_dash="dash", line_color="#c24141", annotation_text="허용 기준")
    st.plotly_chart(fig, use_container_width=True)
with right:
    fig = px.bar(
        line, x="생산라인", y="정지시간(분)", title="생산라인별 설비 정지시간",
        labels={"정지시간(분)": "분"}, color="정지시간(분)", color_continuous_scale="Oranges",
    )
    st.plotly_chart(fig, use_container_width=True)

st.subheader("분석 의견 및 관리 항목")
for item in insights:
    st.markdown(f"- {item}")
tab_line, tab_product, tab_date = st.tabs(["생산라인별 분석", "제품별 분석", "날짜별 분석"])
with tab_line:
    st.dataframe(analysis["생산라인별"], use_container_width=True, hide_index=True)
with tab_product:
    st.dataframe(analysis["제품별"], use_container_width=True, hide_index=True)
with tab_date:
    st.dataframe(analysis["날짜별"], use_container_width=True, hide_index=True)
