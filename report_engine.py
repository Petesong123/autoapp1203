from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
import tempfile
from typing import Iterable, Sequence

import matplotlib

matplotlib.use("Agg")
from matplotlib import font_manager
import matplotlib.pyplot as plt
import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


REQUIRED_COLUMNS = [
    "일자", "생산라인", "품목", "계획수량", "생산수량", "불량수량", "정지시간(분)"
]
NUMERIC_COLUMNS = ["계획수량", "생산수량", "불량수량", "정지시간(분)"]
ALIASES = {
    "일자": {"일자", "날짜", "date"},
    "생산라인": {"생산라인", "라인", "production line"},
    "품목": {"품목", "제품", "product"},
    "계획수량": {"계획수량", "생산계획수량", "planned quantity", "plan quantity"},
    "생산수량": {"생산수량", "실제생산수량", "actual quantity", "production quantity"},
    "불량수량": {"불량수량", "불량품수량", "defect quantity"},
    "정지시간(분)": {"정지시간(분)", "정지시간", "설비정지시간(분)", "downtime (min)"},
}
HEADER_LOOKUP = {
    alias.strip().casefold(): canonical
    for canonical, aliases in ALIASES.items()
    for alias in aliases | {canonical}
}
ISSUE_COLUMNS = ["파일명", "행", "심각도", "항목", "내용"]
REPORT_TIME_FORMAT = "%Y%m%d_%H%M%S"


@dataclass
class LoadResult:
    data: pd.DataFrame
    issues: pd.DataFrame
    files_seen: list[str]
    files_loaded: list[str]


def discover_excel_files(folder: str | Path) -> list[Path]:
    path = Path(folder).expanduser()
    if not path.exists():
        raise ValueError(f"폴더가 존재하지 않습니다: {path}")
    if not path.is_dir():
        raise ValueError(f"폴더 경로가 아닙니다: {path}")
    return sorted(
        p for p in path.iterdir()
        if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm"} and not p.name.startswith("~$")
    )


def _issue(file_name: str, row: object, severity: str, item: str, content: str) -> dict:
    return {"파일명": file_name, "행": row, "심각도": severity, "항목": item, "내용": content}


def load_production_files(sources: Iterable[tuple[str, bytes | Path]]) -> LoadResult:
    """Load spreadsheets, report row/file validation issues, and deduplicate exact records."""
    frames: list[pd.DataFrame] = []
    issues: list[dict] = []
    files_seen: list[str] = []
    files_loaded: list[str] = []

    for file_name, source in sources:
        files_seen.append(file_name)
        try:
            payload = source.read_bytes() if isinstance(source, Path) else source
            frame = pd.read_excel(BytesIO(payload), sheet_name=0, dtype=object)
        except Exception as exc:
            issues.append(_issue(file_name, "-", "오류", "파일 읽기", f"엑셀을 읽지 못했습니다: {exc}"))
            continue

        renamed: dict[object, str] = {}
        for column in frame.columns:
            key = str(column).strip().casefold()
            if key in HEADER_LOOKUP:
                renamed[column] = HEADER_LOOKUP[key]
        frame = frame.rename(columns=renamed)
        missing = [column for column in REQUIRED_COLUMNS if column not in frame.columns]
        if missing:
            issues.append(
                _issue(file_name, "-", "오류", "필수 열 누락", f"필수 열이 없습니다: {', '.join(missing)}")
            )
            continue
        frame = frame[REQUIRED_COLUMNS].copy()
        frame["_source"] = file_name
        frame["_source_row"] = range(2, len(frame) + 2)
        files_loaded.append(file_name)
        frames.append(frame)

    if not frames:
        return LoadResult(pd.DataFrame(columns=REQUIRED_COLUMNS), pd.DataFrame(issues, columns=ISSUE_COLUMNS),
                          files_seen, files_loaded)

    data = pd.concat(frames, ignore_index=True)
    valid = pd.Series(True, index=data.index)
    parsed_dates = pd.to_datetime(data["일자"], errors="coerce")
    for index in data.index[parsed_dates.isna()]:
        issues.append(_issue(data.at[index, "_source"], data.at[index, "_source_row"], "오류",
                             "일자", "날짜가 비어 있거나 날짜 형식으로 해석할 수 없습니다."))
        valid.at[index] = False
    data["일자"] = parsed_dates

    for column in ["생산라인", "품목"]:
        empty = data[column].isna() | data[column].astype(str).str.strip().eq("")
        for index in data.index[empty]:
            issues.append(_issue(data.at[index, "_source"], data.at[index, "_source_row"], "오류",
                                 column, "필수 값이 비어 있습니다."))
        valid.loc[empty] = False
        data[column] = data[column].astype("string").str.strip()

    for column in NUMERIC_COLUMNS:
        original = data[column]
        numeric = pd.to_numeric(original, errors="coerce")
        invalid = original.isna() | numeric.isna()
        for index in data.index[invalid]:
            issues.append(_issue(data.at[index, "_source"], data.at[index, "_source_row"], "오류",
                                 column, f"숫자로 해석할 수 없습니다: {original.at[index]!r}"))
        valid.loc[invalid] = False
        data[column] = numeric

    negative = data[NUMERIC_COLUMNS].lt(0).any(axis=1)
    for index in data.index[negative]:
        columns = [c for c in NUMERIC_COLUMNS if data.at[index, c] < 0]
        issues.append(_issue(data.at[index, "_source"], data.at[index, "_source_row"], "오류",
                             "음수 수량/시간", f"음수 값이 포함되어 분석에서 제외했습니다: {', '.join(columns)}"))
    valid.loc[negative] = False

    excessive_defects = data["불량수량"] > data["생산수량"]
    for index in data.index[excessive_defects]:
        issues.append(_issue(data.at[index, "_source"], data.at[index, "_source_row"], "오류",
                             "불량수량 초과", "불량수량이 생산수량보다 커 분석에서 제외했습니다."))
    valid.loc[excessive_defects] = False

    candidates = data.loc[valid].copy()
    duplicate_mask = candidates.duplicated(subset=REQUIRED_COLUMNS, keep="first")
    for index in candidates.index[duplicate_mask]:
        issues.append(_issue(candidates.at[index, "_source"], candidates.at[index, "_source_row"], "주의",
                             "중복 데이터", "동일한 생산실적 행이 이미 있어 중복 행을 제외했습니다."))
    candidates = candidates.loc[~duplicate_mask]
    candidates = candidates[REQUIRED_COLUMNS + ["_source", "_source_row"]].reset_index(drop=True)
    return LoadResult(candidates, pd.DataFrame(issues, columns=ISSUE_COLUMNS), files_seen, files_loaded)


def apply_filters(
    data: pd.DataFrame,
    start_date: date | datetime | None = None,
    end_date: date | datetime | None = None,
    lines: Sequence[str] | None = None,
    products: Sequence[str] | None = None,
) -> pd.DataFrame:
    filtered = data.copy()
    if start_date is not None:
        filtered = filtered.loc[filtered["일자"].dt.date >= start_date]
    if end_date is not None:
        filtered = filtered.loc[filtered["일자"].dt.date <= end_date]
    if lines is not None:
        filtered = filtered.loc[filtered["생산라인"].isin(lines)]
    if products is not None:
        filtered = filtered.loc[filtered["품목"].isin(products)]
    return filtered.reset_index(drop=True)


def _ratio(numerator: float, denominator: float) -> float:
    return float(numerator / denominator * 100) if denominator else 0.0


def _group_metrics(data: pd.DataFrame, keys: list[str]) -> pd.DataFrame:
    grouped = data.groupby(keys, dropna=False, as_index=False)[NUMERIC_COLUMNS].sum()
    grouped["달성률"] = grouped.apply(
        lambda r: _ratio(r["생산수량"], r["계획수량"]), axis=1
    )
    grouped["불량률"] = grouped.apply(
        lambda r: _ratio(r["불량수량"], r["생산수량"]), axis=1
    )
    grouped["양품수량"] = grouped["생산수량"] - grouped["불량수량"]
    return grouped


def analyze_production(data: pd.DataFrame, target_rate: float = 95.0, defect_limit: float = 2.0) -> dict:
    if data.empty:
        raise ValueError("생산실적 분석을 수행할 데이터가 없습니다.")
    totals = data[NUMERIC_COLUMNS].sum()
    summary = {
        "계획수량": float(totals["계획수량"]),
        "생산수량": float(totals["생산수량"]),
        "달성률": _ratio(totals["생산수량"], totals["계획수량"]),
        "불량수량": float(totals["불량수량"]),
        "불량률": _ratio(totals["불량수량"], totals["생산수량"]),
        "양품수량": float(totals["생산수량"] - totals["불량수량"]),
        "정지시간(분)": float(totals["정지시간(분)"]),
        "데이터행수": int(len(data)),
    }
    lines = _group_metrics(data, ["생산라인"]).sort_values("생산라인").reset_index(drop=True)
    products = _group_metrics(data, ["품목"]).sort_values("품목").reset_index(drop=True)
    daily = _group_metrics(data, ["일자"]).sort_values("일자").reset_index(drop=True)
    for frame in (lines, products):
        frame["달성상태"] = frame["달성률"].map(lambda v: "목표 미달" if v < target_rate else "목표 달성")
        frame["불량상태"] = frame["불량률"].map(lambda v: "기준 초과" if v > defect_limit else "기준 이내")
    return {
        "summary": summary,
        "생산라인별": lines,
        "제품별": products,
        "날짜별": daily,
        "목표미달_라인": lines.loc[lines["달성률"] < target_rate].copy(),
        "불량초과_라인": lines.loc[lines["불량률"] > defect_limit].copy(),
        "목표미달_제품": products.loc[products["달성률"] < target_rate].copy(),
        "불량초과_제품": products.loc[products["불량률"] > defect_limit].copy(),
    }


def build_insights(analysis: dict, target_rate: float, defect_limit: float) -> list[str]:
    summary = analysis["summary"]
    lines = analysis["생산라인별"]
    comments = [
        f"전체 생산 달성률은 {summary['달성률']:.1f}%로, 설정 목표 {target_rate:.1f}% "
        f"{'이상입니다.' if summary['달성률'] >= target_rate else '에 미달합니다.'}",
        f"전체 불량률은 {summary['불량률']:.2f}%로, 허용 기준 {defect_limit:.2f}% "
        f"{'이내입니다.' if summary['불량률'] <= defect_limit else '을 초과합니다.'}",
    ]
    if not lines.empty:
        best = lines.sort_values(["달성률", "생산수량"], ascending=[False, False]).iloc[0]
        comments.append(f"생산 달성률이 가장 높은 라인은 {best['생산라인']}({best['달성률']:.1f}%)입니다.")
        focus = lines.loc[(lines["달성률"] < target_rate) | (lines["불량률"] > defect_limit)]
        if focus.empty:
            comments.append("설정한 달성률·불량률 기준을 벗어난 라인은 없습니다.")
        else:
            names = ", ".join(focus["생산라인"].astype(str))
            comments.append(f"집중 관리 대상 라인: {names}. 실적·불량 추이를 우선 확인하세요.")
    comments.append(
        f"누적 설비 정지시간은 {summary['정지시간(분)']:,.0f}분입니다. "
        "정지 발생 시각·설비·사유 기록과 생산 영향의 추가 확인이 필요합니다."
    )
    if summary["달성률"] < target_rate:
        comments.append("후속 조치: 목표 미달 라인의 일자별 계획·실적 편차와 교대별 작업 기록을 대조하세요.")
    if summary["불량률"] > defect_limit:
        comments.append("후속 조치: 불량 유형·공정·검사 결과를 분류하고 재발 구간을 확인한 뒤 개선 조치를 수립하세요.")
    else:
        comments.append("후속 조치: 현재 기준을 유지하면서 불량 및 정지시간의 추이를 정기적으로 점검하세요.")
    comments.append("제공된 데이터만으로 원인을 단정할 수 없으며, 원인 판단은 현장 기록과 추가 확인이 필요합니다.")
    return comments


def _format_table(frame: pd.DataFrame, columns: Sequence[str], limit: int = 50) -> list[list[str]]:
    result: list[list[str]] = []
    for _, row in frame.loc[:, list(columns)].head(limit).iterrows():
        values = []
        for column in columns:
            value = row[column]
            if column == "일자":
                values.append(pd.Timestamp(value).strftime("%Y-%m-%d"))
            elif column in {"달성률", "불량률"}:
                values.append(f"{float(value):.2f}%")
            elif isinstance(value, (int, float)):
                values.append(f"{value:,.0f}")
            else:
                values.append(str(value))
        result.append(values)
    return result


def _chart_images(analysis: dict) -> tuple[BytesIO, BytesIO]:
    line = analysis["생산라인별"]
    product = analysis["제품별"]
    korean_font = None
    for candidate in ("Malgun Gothic", "Noto Sans CJK KR", "Noto Sans CJK JP"):
        try:
            font_manager.findfont(candidate, fallback_to_default=False)
            korean_font = candidate
            break
        except ValueError:
            continue
    if korean_font:
        plt.rcParams["font.family"] = korean_font
    plt.rcParams["axes.unicode_minus"] = False

    first = BytesIO()
    fig, ax = plt.subplots(figsize=(8, 3.6))
    positions = range(len(line))
    ax.bar([p - 0.18 for p in positions], line["계획수량"], width=0.36, label="Planned", color="#91a4b7")
    ax.bar([p + 0.18 for p in positions], line["생산수량"], width=0.36, label="Actual", color="#147d92")
    line_labels = line["생산라인"].astype(str).tolist() if korean_font else [
        f"Line {index + 1}" for index in positions
    ]
    ax.set_xticks(list(positions), line_labels)
    ax.set_ylabel("Quantity")
    ax.set_title("Production plan vs actual by line")
    ax.legend(frameon=False)
    fig.tight_layout()
    fig.savefig(first, format="png", dpi=150)
    plt.close(fig)
    first.seek(0)

    second = BytesIO()
    fig, ax = plt.subplots(figsize=(8, 3.6))
    colors = ["#d95757" if v == "기준 초과" else "#147d92" for v in product["불량상태"]]
    product_labels = product["품목"].astype(str).tolist() if korean_font else [
        f"Product {index + 1}" for index in range(len(product))
    ]
    ax.bar(product_labels, product["생산수량"], color=colors)
    ax.set_ylabel("Quantity")
    ax.set_title("Production quantity by product")
    fig.tight_layout()
    fig.savefig(second, format="png", dpi=150)
    plt.close(fig)
    second.seek(0)
    return first, second


def _find_placeholder(document: Document, marker: str):
    for paragraph in document.paragraphs:
        if marker in paragraph.text:
            return paragraph
    raise ValueError(f"Word 양식에 자리표시자가 없습니다: {marker}")


def _insert_table(document: Document, marker: str, headers: Sequence[str], rows: list[list[str]]) -> None:
    paragraph = _find_placeholder(document, marker)
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for index, title in enumerate(headers):
        cell = table.rows[0].cells[index]
        cell.text = title
        for run in cell.paragraphs[0].runs:
            run.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "173B57")
        cell._tc.get_or_add_tcPr().append(shading)
    for row in rows:
        cells = table.add_row().cells
        for index, value in enumerate(row):
            cells[index].text = value
    paragraph._p.addnext(table._tbl)
    paragraph._p.getparent().remove(paragraph._p)


def _insert_picture(document: Document, marker: str, image: BytesIO) -> None:
    paragraph = _find_placeholder(document, marker)
    image_paragraph = document.add_paragraph()
    image_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    image_paragraph.add_run().add_picture(image, width=Inches(6.2))
    paragraph._p.addnext(image_paragraph._p)
    paragraph._p.getparent().remove(paragraph._p)


def _replace_text(document: Document, replacements: dict[str, str]) -> None:
    for paragraph in document.paragraphs:
        for run in paragraph.runs:
            for marker, value in replacements.items():
                if marker in run.text:
                    run.text = run.text.replace(marker, value)


def create_report_template(path: str | Path) -> Path:
    output = Path(path)
    output.parent.mkdir(parents=True, exist_ok=True)
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    normal = document.styles["Normal"]
    normal.font.name = "맑은 고딕"
    normal.font.size = Pt(9)
    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("{{TITLE}}")
    run.bold = True
    run.font.size = Pt(20)
    run.font.color.rgb = RGBColor(23, 59, 87)
    document.add_paragraph("작성일: {{CREATED}}    분석 대상 기간: {{PERIOD}}")
    document.add_heading("1. 분석 개요", level=1)
    document.add_paragraph("{{OVERVIEW}}")
    document.add_heading("2. 종합 생산실적 및 주요 KPI", level=1)
    document.add_paragraph("{{KPI_TABLE}}")
    document.add_heading("3. 생산라인별 실적 분석", level=1)
    document.add_paragraph("{{LINE_SUMMARY}}")
    document.add_paragraph("{{LINE_TABLE}}")
    document.add_paragraph("{{LINE_CHART}}")
    document.add_heading("4. 제품별 실적 분석", level=1)
    document.add_paragraph("{{PRODUCT_SUMMARY}}")
    document.add_paragraph("{{PRODUCT_TABLE}}")
    document.add_paragraph("{{PRODUCT_CHART}}")
    document.add_heading("5. 주요 문제점 및 확인 사항", level=1)
    document.add_paragraph("{{ISSUES}}")
    document.add_heading("6. 종합 분석 의견", level=1)
    document.add_paragraph("{{INSIGHTS}}")
    document.add_heading("7. 개선방안 및 후속 조치", level=1)
    document.add_paragraph("{{ACTIONS}}")
    document.add_paragraph("※ 본 자료는 입력된 생산실적 데이터에 기반하며, 원인은 현장 기록으로 추가 확인해야 합니다.")
    document.save(output)
    return output


def find_report_template(project_root: str | Path) -> Path | None:
    root = Path(project_root)
    template_dirs: list[Path] = []
    for parent in (root, root / "manufacturing_ax"):
        if parent.is_dir():
            template_dirs.extend(
                child for child in parent.iterdir()
                if child.is_dir() and child.name.casefold() == "templates"
            )

    docx_files = [
        file
        for directory in template_dirs
        for file in directory.iterdir()
        if file.is_file() and file.suffix.casefold() == ".docx"
    ]
    for file in docx_files:
        if file.name.casefold() == "report_template.docx":
            return file
    for candidate in (root / "report_template.docx", root / "manufacturing_ax" / "report_template.docx"):
        if candidate.is_file():
            return candidate
    if len(docx_files) == 1:
        return docx_files[0]
    return None


def generate_word_report(
    data: pd.DataFrame,
    analysis: dict,
    insights: Sequence[str],
    issues: pd.DataFrame,
    target_rate: float,
    defect_limit: float,
    template_path: str | Path | None,
) -> bytes:
    template = Path(template_path) if template_path is not None else None
    if template is not None and template.is_file():
        document = Document(template)
    else:
        with tempfile.TemporaryDirectory(prefix="manufacturing_ax_template_") as temp_dir:
            fallback = create_report_template(Path(temp_dir) / "report_template.docx")
            document = Document(fallback)
    dates = data["일자"].dt.date
    period = f"{dates.min():%Y-%m-%d} ~ {dates.max():%Y-%m-%d}"
    summary = analysis["summary"]
    lines = analysis["생산라인별"]
    products = analysis["제품별"]
    replacements = {
        "{{TITLE}}": "생산실적 분석 보고서",
        "{{CREATED}}": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "{{PERIOD}}": period,
        "{{OVERVIEW}}": (
            f"분석 대상 {len(data):,}건, 생산라인 {data['생산라인'].nunique()}개, "
            f"품목 {data['품목'].nunique()}개입니다. 달성률 목표는 {target_rate:.1f}%, "
            f"허용 불량률은 {defect_limit:.2f}%로 설정했습니다."
        ),
        "{{LINE_SUMMARY}}": f"라인별 달성률 및 불량률을 집계 기준(수량 합계)으로 비교했습니다. 정지시간 합계는 {summary['정지시간(분)']:,.0f}분입니다.",
        "{{PRODUCT_SUMMARY}}": f"제품별 생산량·불량률은 개별 행 비율의 평균이 아닌 각 제품의 수량 합계로 계산했습니다.",
        "{{ISSUES}}": (
            f"목표 미달 라인 {len(analysis['목표미달_라인'])}개, 불량률 기준 초과 라인 "
            f"{len(analysis['불량초과_라인'])}개입니다. 입력 검증 또는 중복 내역은 {len(issues)}건입니다. "
            + (
                " 주요 확인 항목: " + " / ".join(
                    f"{row['파일명']} {row['행']}행 {row['항목']}: {row['내용']}"
                    for _, row in issues.head(8).iterrows()
                ) + "."
                if not issues.empty else " 데이터 검증 오류는 확인되지 않았습니다."
            )
            + " 원인은 제공 데이터만으로 판단할 수 없으며, 생산·검사·설비 기록 확인이 필요합니다."
        ),
        "{{INSIGHTS}}": "\n".join(f"• {text}" for text in insights),
        "{{ACTIONS}}": "\n".join(f"• {text}" for text in insights if text.startswith("후속 조치:")),
    }
    _replace_text(document, replacements)
    kpi_rows = [
        ["계획 생산수량", f"{summary['계획수량']:,.0f}"],
        ["실제 생산수량", f"{summary['생산수량']:,.0f}"],
        ["생산 달성률", f"{summary['달성률']:.2f}%"],
        ["불량수량 / 불량률", f"{summary['불량수량']:,.0f} / {summary['불량률']:.2f}%"],
        ["양품수량", f"{summary['양품수량']:,.0f}"],
        ["누적 설비 정지시간", f"{summary['정지시간(분)']:,.0f}분"],
    ]
    _insert_table(document, "{{KPI_TABLE}}", ["지표", "결과"], kpi_rows)
    line_columns = ["생산라인", "계획수량", "생산수량", "달성률", "불량수량", "불량률", "정지시간(분)"]
    _insert_table(document, "{{LINE_TABLE}}", line_columns, _format_table(lines, line_columns))
    product_columns = ["품목", "계획수량", "생산수량", "달성률", "불량수량", "불량률"]
    _insert_table(document, "{{PRODUCT_TABLE}}", product_columns, _format_table(products, product_columns))
    chart_line, chart_product = _chart_images(analysis)
    _insert_picture(document, "{{LINE_CHART}}", chart_line)
    _insert_picture(document, "{{PRODUCT_CHART}}", chart_product)
    result = BytesIO()
    document.save(result)
    return result.getvalue()


def _excel_safe(value):
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    return value


def export_excel_report(data: pd.DataFrame, analysis: dict, issues: pd.DataFrame) -> bytes:
    summary = analysis["summary"]
    summary_frame = pd.DataFrame(
        [
            ("계획 생산수량", summary["계획수량"]),
            ("실제 생산수량", summary["생산수량"]),
            ("생산 달성률 (%)", summary["달성률"]),
            ("불량수량", summary["불량수량"]),
            ("불량률 (%)", summary["불량률"]),
            ("양품수량", summary["양품수량"]),
            ("누적 설비 정지시간 (분)", summary["정지시간(분)"]),
            ("분석 행 수", summary["데이터행수"]),
        ],
        columns=["지표", "값"],
    )
    raw = data.drop(columns=["_source_row"], errors="ignore").rename(columns={"_source": "원본 파일"})
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl", datetime_format="yyyy-mm-dd") as writer:
        summary_frame.to_excel(writer, sheet_name="종합 요약", index=False)
        raw.to_excel(writer, sheet_name="통합 생산실적", index=False)
        analysis["생산라인별"].to_excel(writer, sheet_name="생산라인별 분석", index=False)
        analysis["제품별"].to_excel(writer, sheet_name="제품별 분석", index=False)
        analysis["날짜별"].to_excel(writer, sheet_name="날짜별 분석", index=False)
        issues.to_excel(writer, sheet_name="이상 항목 및 데이터 검증 결과", index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="173B57")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for column_cells in ws.columns:
                letter = get_column_letter(column_cells[0].column)
                longest = max((len(str(cell.value or "")) for cell in column_cells), default=10)
                ws.column_dimensions[letter].width = min(max(longest + 2, 12), 42)
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    if cell.column > 1 and isinstance(cell.value, (int, float)):
                        cell.number_format = "#,##0.00" if "%" in str(ws.cell(1, cell.column).value) or cell.column > 2 else "#,##0"
            if ws.title in {"생산라인별 분석", "제품별 분석"}:
                headers = {cell.value: cell.column for cell in ws[1]}
                for row_index in range(2, ws.max_row + 1):
                    attainment_status = ws.cell(row_index, headers["달성상태"]).value
                    defect_status = ws.cell(row_index, headers["불량상태"]).value
                    if attainment_status == "목표 미달":
                        for cell in ws[row_index]:
                            cell.fill = PatternFill("solid", fgColor="FFF2CC")
                    if defect_status == "기준 초과":
                        ws.cell(row_index, headers["불량률"]).fill = PatternFill("solid", fgColor="F4CCCC")
        for row_index in range(2, writer.book["통합 생산실적"].max_row + 1):
            writer.book["통합 생산실적"].cell(row_index, 1).number_format = "yyyy-mm-dd"
        for row_index in range(2, writer.book["날짜별 분석"].max_row + 1):
            writer.book["날짜별 분석"].cell(row_index, 1).number_format = "yyyy-mm-dd"
    return output.getvalue()


def _write_unique_output(folder: str | Path, stem: str, suffix: str, content: bytes) -> Path:
    directory = Path(folder)
    directory.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime(REPORT_TIME_FORMAT)
    counter = 1
    while True:
        suffix_counter = "" if counter == 1 else f"_{counter - 1:02d}"
        candidate = directory / f"{stem}_{timestamp}{suffix_counter}{suffix}"
        try:
            with candidate.open("xb") as output:
                output.write(content)
            return candidate
        except FileExistsError:
            counter += 1


def save_local_outputs(
    data: pd.DataFrame,
    analysis: dict,
    insights: Sequence[str],
    issues: pd.DataFrame,
    target_rate: float,
    defect_limit: float,
    output_dir: str | Path,
    template_path: str | Path,
) -> tuple[Path, Path]:
    word_content = generate_word_report(data, analysis, insights, issues, target_rate, defect_limit, template_path)
    excel_content = export_excel_report(data, analysis, issues)
    word_path = _write_unique_output(output_dir, "생산실적_분석보고서", ".docx", word_content)
    excel_path = _write_unique_output(output_dir, "생산실적_분석자료", ".xlsx", excel_content)
    return word_path, excel_path
