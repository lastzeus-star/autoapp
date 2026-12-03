"""Production data validation, analysis, and report generation."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Iterable, Mapping, Sequence

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


REQUIRED_COLUMNS = ["일자", "생산라인", "품목", "계획수량", "생산수량", "불량수량", "정지시간(분)"]
NUMERIC_COLUMNS = ["계획수량", "생산수량", "불량수량", "정지시간(분)"]
ALIASES = {
    "일자": ("일자", "날짜", "생산일자", "생산일"),
    "생산라인": ("생산라인", "라인", "생산 라인"),
    "품목": ("품목", "제품", "제품명", "품목명"),
    "계획수량": ("계획수량", "생산계획수량", "계획 생산수량"),
    "생산수량": ("생산수량", "실제생산수량", "실적수량", "생산 실적"),
    "불량수량": ("불량수량", "불량 수량"),
    "정지시간(분)": ("정지시간(분)", "정지시간", "설비정지시간(분)", "비가동시간(분)"),
}
KEY_COLUMNS = ["일자", "생산라인", "품목"]


@dataclass
class LoadResult:
    data: pd.DataFrame
    issues: pd.DataFrame
    files: list[str] = field(default_factory=list)


def _issue(source: str, row: object, kind: str, detail: str) -> dict[str, object]:
    return {"파일": source, "행": row, "구분": kind, "내용": detail}


def _canonicalize_columns(frame: pd.DataFrame) -> pd.DataFrame:
    normalized = {str(col).strip().replace(" ", "").lower(): col for col in frame.columns}
    rename: dict[object, str] = {}
    for canonical, aliases in ALIASES.items():
        for alias in aliases:
            found = normalized.get(alias.strip().replace(" ", "").lower())
            if found is not None:
                rename[found] = canonical
                break
    return frame.rename(columns=rename)


def _validate_frame(frame: pd.DataFrame, source: str) -> tuple[pd.DataFrame, list[dict[str, object]]]:
    issues: list[dict[str, object]] = []
    frame = _canonicalize_columns(frame.copy())
    missing = [column for column in REQUIRED_COLUMNS if column not in frame.columns]
    if missing:
        missing_text = ", ".join(missing)
        return pd.DataFrame(columns=REQUIRED_COLUMNS), [
            _issue(source, "-", "필수 열 누락", f"필수 열을 찾을 수 없습니다: {missing_text}")
        ]

    frame = frame[REQUIRED_COLUMNS].copy()
    frame["_원본행"] = range(2, len(frame) + 2)
    parsed_dates = pd.to_datetime(frame["일자"], errors="coerce")
    for idx in frame.index[parsed_dates.isna()]:
        issues.append(_issue(source, frame.at[idx, "_원본행"], "날짜 오류", f"일자 값이 비었거나 날짜로 변환할 수 없습니다: {frame.at[idx, '일자']!r}"))
    frame["일자"] = parsed_dates.dt.normalize()

    for col in NUMERIC_COLUMNS:
        original = frame[col]
        converted = pd.to_numeric(original, errors="coerce")
        invalid_numeric = converted.isna() | converted.isin([float("inf"), float("-inf")])
        for idx in frame.index[invalid_numeric]:
            issues.append(_issue(source, frame.at[idx, "_원본행"], "숫자 오류", f"{col} 값이 비었거나 숫자가 아닙니다: {original.at[idx]!r}"))
        frame[col] = converted.mask(invalid_numeric)

    for col in ["생산라인", "품목"]:
        empty = frame[col].isna() | frame[col].astype(str).str.strip().eq("")
        for idx in frame.index[empty]:
            issues.append(_issue(source, frame.at[idx, "_원본행"], "필수값 누락", f"{col} 값이 비어 있습니다."))
        frame[col] = frame[col].astype("string").str.strip()

    invalid = frame["일자"].isna() | frame[NUMERIC_COLUMNS].isna().any(axis=1)
    invalid |= frame["생산라인"].isna() | frame["품목"].isna()
    frame = frame.loc[~invalid].copy()

    for idx, row in frame.iterrows():
        for col in NUMERIC_COLUMNS:
            if row[col] < 0:
                issues.append(_issue(source, row["_원본행"], "음수 값", f"{col}이(가) 음수입니다: {row[col]}"))
        if row["불량수량"] > row["생산수량"]:
            issues.append(_issue(source, row["_원본행"], "수량 이상", f"불량수량({row['불량수량']:g})이 생산수량({row['생산수량']:g})보다 큽니다."))

    negative = (frame[NUMERIC_COLUMNS] < 0).any(axis=1)
    too_many_defects = frame["불량수량"] > frame["생산수량"]
    frame = frame.loc[~negative & ~too_many_defects].drop(columns="_원본행")
    return frame, issues


def load_excel_files(files: Iterable[object]) -> LoadResult:
    """Read paths or Streamlit uploaded files, combine sheets, and record validation issues."""
    valid_parts: list[pd.DataFrame] = []
    issues: list[dict[str, object]] = []
    names: list[str] = []
    for file in files:
        name = Path(str(getattr(file, "name", file))).name
        names.append(name)
        try:
            if isinstance(file, (str, Path)):
                raw = pd.read_excel(Path(file), sheet_name=0)
            else:
                file.seek(0)
                raw = pd.read_excel(file, sheet_name=0)
        except Exception as exc:
            issues.append(_issue(name, "-", "파일 읽기 오류", f"첫 번째 시트를 읽지 못했습니다: {exc}"))
            continue
        valid, file_issues = _validate_frame(raw, name)
        valid_parts.append(valid)
        issues.extend(file_issues)

    combined = pd.concat(valid_parts, ignore_index=True) if valid_parts else pd.DataFrame(columns=REQUIRED_COLUMNS)
    if not combined.empty:
        duplicate_mask = combined.duplicated(subset=REQUIRED_COLUMNS, keep="first")
        for idx in combined.index[duplicate_mask]:
            row = combined.loc[idx]
            issues.append(_issue("통합 데이터", int(idx) + 2, "중복 데이터", f"{row['일자'].date()} / {row['생산라인']} / {row['품목']} 중복 행을 제외했습니다."))
        combined = combined.drop_duplicates(subset=REQUIRED_COLUMNS, keep="first")
        conflict_mask = combined.duplicated(subset=KEY_COLUMNS, keep=False)
        for idx in combined.index[conflict_mask]:
            row = combined.loc[idx]
            issues.append(_issue("통합 데이터", int(idx) + 2, "동일 키 복수기록", f"{row['일자'].date()} / {row['생산라인']} / {row['품목']}에 값이 다른 기록이 있습니다. 원본 확인을 위해 자동 제외하지 않았습니다."))
        combined = combined.reset_index(drop=True)
        combined = combined.sort_values(["일자", "생산라인", "품목"]).reset_index(drop=True)
    return LoadResult(combined, pd.DataFrame(issues, columns=["파일", "행", "구분", "내용"]), names)


def load_folder(folder: str | Path) -> LoadResult:
    path = Path(folder).expanduser()
    if not path.exists() or not path.is_dir():
        raise FileNotFoundError(f"입력 폴더를 찾을 수 없습니다: {path}")
    files = sorted(
        p for p in path.iterdir()
        if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm", ".xls"}
        and not p.name.startswith("~$")
    )
    if not files:
        raise FileNotFoundError(f"입력 폴더에 Excel 파일이 없습니다: {path}")
    return load_excel_files(files)


def filter_data(
    data: pd.DataFrame,
    start_date: object | None = None,
    end_date: object | None = None,
    lines: Sequence[str] | None = None,
    products: Sequence[str] | None = None,
) -> pd.DataFrame:
    filtered = data.copy()
    if not pd.api.types.is_datetime64_any_dtype(filtered["일자"]):
        filtered["일자"] = pd.to_datetime(filtered["일자"], errors="coerce")
    if start_date is not None:
        filtered = filtered.loc[filtered["일자"] >= pd.Timestamp(start_date)]
    if end_date is not None:
        filtered = filtered.loc[filtered["일자"] <= pd.Timestamp(end_date)]
    if lines is not None:
        filtered = filtered.loc[filtered["생산라인"].isin(lines)]
    if products is not None:
        filtered = filtered.loc[filtered["품목"].isin(products)]
    return filtered.reset_index(drop=True)


def _ratio(numerator: float, denominator: float) -> float:
    return numerator / denominator * 100 if denominator else 0.0


def _aggregate(frame: pd.DataFrame, by: str | list[str] | None = None) -> pd.DataFrame:
    columns = [by] if isinstance(by, str) else by
    if frame.empty:
        names = (columns or []) + ["계획수량", "생산수량", "불량수량", "양품수량", "정지시간(분)", "달성률(%)", "불량률(%)"]
        return pd.DataFrame(columns=names)
    grouped = (
        frame.groupby(columns, as_index=False, dropna=False)[NUMERIC_COLUMNS].sum()
        if columns else frame[NUMERIC_COLUMNS].sum().to_frame().T
    )
    grouped["양품수량"] = grouped["생산수량"] - grouped["불량수량"]
    grouped["달성률(%)"] = grouped.apply(lambda r: _ratio(r["생산수량"], r["계획수량"]), axis=1)
    grouped["불량률(%)"] = grouped.apply(lambda r: _ratio(r["불량수량"], r["생산수량"]), axis=1)
    return grouped


def analyze(data: pd.DataFrame, attainment_target: float = 100.0, defect_limit: float = 2.0) -> dict[str, object]:
    total = _aggregate(data).iloc[0].to_dict() if not data.empty else {
        "계획수량": 0, "생산수량": 0, "불량수량": 0, "양품수량": 0, "정지시간(분)": 0,
        "달성률(%)": 0.0, "불량률(%)": 0.0,
    }
    lines = _aggregate(data, "생산라인")
    products = _aggregate(data, "품목")
    dates = _aggregate(data, "일자")
    if not dates.empty:
        dates = dates.sort_values("일자").reset_index(drop=True)
    lines["목표상태"] = lines["달성률(%)"].apply(lambda v: "목표 미달" if v < attainment_target else "정상")
    lines["불량상태"] = lines["불량률(%)"].apply(lambda v: "기준 초과" if v > defect_limit else "정상")
    products["목표상태"] = products["달성률(%)"].apply(lambda v: "목표 미달" if v < attainment_target else "정상")
    products["불량상태"] = products["불량률(%)"].apply(lambda v: "기준 초과" if v > defect_limit else "정상")
    return {
        "total": total,
        "lines": lines,
        "products": products,
        "dates": dates,
        "attainment_target": float(attainment_target),
        "defect_limit": float(defect_limit),
        "below_target": lines.loc[lines["달성률(%)"] < attainment_target].copy(),
        "above_defect": lines.loc[lines["불량률(%)"] > defect_limit].copy(),
    }


def build_opinions(analysis: Mapping[str, object]) -> dict[str, list[str]]:
    total = analysis["total"]
    assert isinstance(total, dict)
    target = float(analysis["attainment_target"])
    defect_limit = float(analysis["defect_limit"])
    lines = analysis["lines"]
    assert isinstance(lines, pd.DataFrame)
    opinions: list[str] = []
    followups: list[str] = []
    checks: list[str] = []

    if total["계획수량"] == 0:
        opinions.append("계획수량 합계가 0이므로 달성률을 유효하게 판단할 수 없습니다.")
        checks.append("계획수량 입력 및 집계 범위를 확인하십시오.")
    elif total["달성률(%)"] >= target:
        opinions.append(f"전체 생산 달성률은 {total['달성률(%)']:.1f}%로 설정 목표 {target:.1f}%를 달성했습니다.")
    else:
        opinions.append(f"전체 생산 달성률은 {total['달성률(%)']:.1f}%로 설정 목표 {target:.1f}%에 미달했습니다.")
        followups.append("미달 라인의 일자별 계획·실적 차이를 확인하고 생산계획 및 가동 자원 배분을 재검토하십시오.")

    if total["생산수량"] == 0:
        opinions.append("생산수량 합계가 0이므로 불량률을 유효하게 판단할 수 없습니다.")
        checks.append("생산수량과 불량수량 입력을 확인하십시오.")
    elif total["불량률(%)"] > defect_limit:
        opinions.append(f"전체 불량률은 {total['불량률(%)']:.2f}%로 허용 기준 {defect_limit:.2f}%를 초과했습니다.")
        followups.append("불량 다발 품목·생산일·공정 조건을 추가 확인한 뒤 원인과 개선 효과를 검증하십시오.")
    else:
        opinions.append(f"전체 불량률은 {total['불량률(%)']:.2f}%로 허용 기준 {defect_limit:.2f}% 이내입니다.")

    if lines.empty:
        opinions.append("선택 조건에 해당하는 생산 데이터가 없습니다.")
        checks.append("분석 기간, 생산라인, 품목 필터 및 업로드 파일을 확인하십시오.")
    else:
        best = lines.sort_values(["달성률(%)", "생산수량"], ascending=False).iloc[0]
        opinions.append(f"라인 기준 달성률이 가장 높은 생산라인은 {best['생산라인']}({best['달성률(%)']:.1f}%)입니다.")
        focus = lines.loc[(lines["달성률(%)"] < target) | (lines["불량률(%)"] > defect_limit)]
        if not focus.empty:
            names = ", ".join(focus["생산라인"].astype(str))
            opinions.append(f"집중 관리 대상 생산라인은 {names}입니다.")
            checks.append(f"{names}의 계획 미달 또는 불량률 초과에 대한 현장 기록과 품질 자료를 확인하십시오.")
        else:
            opinions.append("설정한 달성률·불량률 기준에 해당하는 집중 관리 생산라인은 없습니다.")

    if total["정지시간(분)"] > 0:
        most_stopped = lines.sort_values("정지시간(분)", ascending=False).iloc[0]
        opinions.append(f"누적 설비 정지시간은 {total['정지시간(분)']:,.0f}분이며, 최대 정지 라인은 {most_stopped['생산라인']}({most_stopped['정지시간(분)']:,.0f}분)입니다.")
        followups.append("정지 발생 시각·설비·정지 사유 기록을 대조해 반복 정지 여부와 정비 우선순위를 확인하십시오.")
    else:
        opinions.append("집계된 설비 정지시간은 0분입니다.")

    checks.append("수량·정지시간 합계는 제공 파일의 기록값 기준이며, 입력 누락 여부는 원본 생산일보와 대조가 필요합니다.")
    if not followups:
        followups.append("현재 기준 충족 상태를 유지하고 정기적으로 실적·불량·정지시간 추이를 점검하십시오.")
    return {"opinions": opinions, "checks": checks, "followups": followups}


def _chart_bytes(analysis: Mapping[str, object]) -> bytes | None:
    lines = analysis["lines"]
    products = analysis["products"]
    dates = analysis["dates"]
    assert isinstance(lines, pd.DataFrame) and isinstance(products, pd.DataFrame) and isinstance(dates, pd.DataFrame)
    if lines.empty:
        return None
    plt.rcParams["font.family"] = "Malgun Gothic"
    plt.rcParams["axes.unicode_minus"] = False
    fig, axes = plt.subplots(1, 2, figsize=(11, 4.2))
    if not dates.empty:
        axes[0].plot(dates["일자"], dates["생산수량"], marker="o", label="생산수량")
        axes[0].plot(dates["일자"], dates["계획수량"], marker="o", label="계획수량")
        axes[0].tick_params(axis="x", rotation=35)
        axes[0].legend()
        axes[0].set_title("일자별 계획 대비 생산")
    axes[1].bar(lines["생산라인"].astype(str), lines["달성률(%)"], color="#2780c2")
    axes[1].axhline(float(analysis["attainment_target"]), color="#d9534f", linestyle="--", label="목표")
    axes[1].set_title("생산라인별 달성률")
    axes[1].set_ylabel("%")
    axes[1].legend()
    fig.tight_layout()
    buffer = BytesIO()
    fig.savefig(buffer, format="png", dpi=150, bbox_inches="tight")
    plt.close(fig)
    return buffer.getvalue()


def _insert_table_after(paragraph: object, headers: Sequence[str], rows: Iterable[Sequence[object]]) -> None:
    document = paragraph._parent
    table = document.add_table(rows=1, cols=len(headers), width=Inches(6.5))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for cell, value in zip(table.rows[0].cells, headers):
        cell.text = str(value)
        for run in cell.paragraphs[0].runs:
            run.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "17365D")
        cell._tc.get_or_add_tcPr().append(shading)
    for row in rows:
        cells = table.add_row().cells
        for cell, value in zip(cells, row):
            cell.text = str(value)
            for paragraph_item in cell.paragraphs:
                paragraph_item.paragraph_format.space_after = Pt(0)
                for run in paragraph_item.runs:
                    run.font.size = Pt(9)
    paragraph._p.addnext(table._tbl)


def _find_placeholder(document: object, token: str) -> object | None:
    for paragraph in document.paragraphs:
        if token in paragraph.text:
            return paragraph
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if token in paragraph.text:
                        return paragraph
    return None


def _replace_text(document: object, token: str, replacement: str) -> None:
    paragraph = _find_placeholder(document, token)
    if paragraph is not None:
        paragraph.text = paragraph.text.replace(token, replacement)


def create_word_report(
    data: pd.DataFrame,
    analysis: Mapping[str, object],
    issues: pd.DataFrame | None = None,
    template_path: str | Path | None = None,
) -> bytes:
    if template_path and Path(template_path).exists():
        doc = Document(str(template_path))
    else:
        doc = Document()
        doc.add_heading("제조기업 생산실적 분석 보고서", 0)
        for token in ["{{GENERATED_AT}}", "{{PERIOD}}", "{{OVERVIEW}}", "{{KPI_TABLE}}", "{{LINE_TABLE}}", "{{PRODUCT_TABLE}}", "{{CHARTS}}", "{{ISSUES}}", "{{OPINION}}", "{{ACTIONS}}"]:
            doc.add_paragraph(token)

    total = analysis["total"]
    assert isinstance(total, dict)
    if data.empty:
        period = "데이터 없음"
    else:
        period = f"{data['일자'].min():%Y-%m-%d} ~ {data['일자'].max():%Y-%m-%d}"
    _replace_text(doc, "{{REPORT_TITLE}}", "제조기업 생산실적 분석 보고서")
    _replace_text(doc, "{{GENERATED_AT}}", datetime.now().strftime("%Y-%m-%d %H:%M"))
    _replace_text(doc, "{{PERIOD}}", period)
    _replace_text(doc, "{{OVERVIEW}}", f"분석 대상 {len(data):,}건, 생산라인 {data['생산라인'].nunique() if not data.empty else 0}개, 품목 {data['품목'].nunique() if not data.empty else 0}종을 집계했습니다.")

    metrics = [
        ("계획 생산수량", f"{total['계획수량']:,.0f}"), ("실제 생산수량", f"{total['생산수량']:,.0f}"),
        ("생산 달성률", f"{total['달성률(%)']:.2f}%"), ("불량수량", f"{total['불량수량']:,.0f}"),
        ("불량률", f"{total['불량률(%)']:.2f}%"), ("양품수량", f"{total['양품수량']:,.0f}"),
        ("설비 정지시간", f"{total['정지시간(분)']:,.0f}분"),
    ]
    marker = _find_placeholder(doc, "{{KPI_TABLE}}")
    if marker is not None:
        _insert_table_after(marker, ["지표", "값"], metrics)
        marker.text = "주요 KPI 요약"

    for token, key, label in [
        ("{{LINE_TABLE}}", "lines", "생산라인별 실적 분석"),
        ("{{PRODUCT_TABLE}}", "products", "제품별 실적 분석"),
    ]:
        marker = _find_placeholder(doc, token)
        table_data = analysis[key]
        assert isinstance(table_data, pd.DataFrame)
        if marker is not None:
            marker.text = label
            rows = [
                (r.iloc[0], f"{r['계획수량']:,.0f}", f"{r['생산수량']:,.0f}", f"{r['달성률(%)']:.1f}%", f"{r['불량수량']:,.0f}", f"{r['불량률(%)']:.2f}%", f"{r['정지시간(분)']:,.0f}")
                for _, r in table_data.iterrows()
            ]
            _insert_table_after(marker, [table_data.columns[0], "계획", "생산", "달성률", "불량", "불량률", "정지(분)"], rows)

    chart_marker = _find_placeholder(doc, "{{CHARTS}}")
    if chart_marker is not None:
        chart_marker.text = "주요 시각화"
        image = _chart_bytes(analysis)
        if image:
            chart_marker.add_run().add_picture(BytesIO(image), width=Inches(6.2))

    review = build_opinions(analysis)
    _replace_text(doc, "{{ISSUES}}", "\n".join(f"• {v}" for v in review["checks"]))
    _replace_text(doc, "{{OPINION}}", "\n".join(f"• {v}" for v in review["opinions"]))
    _replace_text(doc, "{{ACTIONS}}", "\n".join(f"• {v}" for v in review["followups"]))
    if issues is not None and not issues.empty:
        _replace_text(doc, "{{VALIDATION_SUMMARY}}", f"데이터 검증 과정에서 {len(issues)}건의 오류·주의 항목을 기록했습니다. 상세 내용은 생성된 Excel의 '이상 항목 및 데이터 검증 결과' 시트를 확인하십시오.")
    else:
        _replace_text(doc, "{{VALIDATION_SUMMARY}}", "데이터 검증 오류·주의 항목이 없습니다.")

    output = BytesIO()
    doc.save(output)
    return output.getvalue()


def _excel_safe(value: object) -> object:
    if pd.isna(value):
        return None
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    if hasattr(value, "item"):
        return value.item()
    return value


def create_excel_analysis(
    data: pd.DataFrame,
    analysis: Mapping[str, object],
    issues: pd.DataFrame | None = None,
) -> bytes:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "종합 요약"
    summary.append(["제조기업 생산실적 분석"])
    summary.append(["분석 기간", f"{data['일자'].min():%Y-%m-%d} ~ {data['일자'].max():%Y-%m-%d}" if not data.empty else "데이터 없음"])
    summary.append(["기준", f"달성률 목표 {analysis['attainment_target']:.1f}% / 불량률 허용 {analysis['defect_limit']:.2f}%"])
    summary.append([])
    summary.append(["지표", "값"])
    total = analysis["total"]
    for key, label in [
        ("계획수량", "계획 생산수량"), ("생산수량", "실제 생산수량"), ("달성률(%)", "생산 달성률(%)"),
        ("불량수량", "불량수량"), ("불량률(%)", "불량률(%)"), ("양품수량", "양품수량"), ("정지시간(분)", "설비 정지시간(분)"),
    ]:
        summary.append([label, total[key]])
    opinion_sheet_rows = build_opinions(analysis)
    summary.append([])
    summary.append(["자동 분석 의견"])
    for sentence in opinion_sheet_rows["opinions"] + opinion_sheet_rows["checks"] + opinion_sheet_rows["followups"]:
        summary.append([sentence])

    sheets: list[tuple[str, pd.DataFrame]] = [
        ("통합 생산실적", data),
        ("생산라인별 분석", analysis["lines"]),
        ("제품별 분석", analysis["products"]),
        ("날짜별 분석", analysis["dates"]),
        ("이상 항목 및 데이터 검증 결과", issues if issues is not None else pd.DataFrame(columns=["파일", "행", "구분", "내용"])),
    ]
    for title, frame in sheets:
        ws = workbook.create_sheet(title)
        for col_idx, name in enumerate(frame.columns, 1):
            ws.cell(1, col_idx, name)
        for row_idx, values in enumerate(frame.itertuples(index=False, name=None), 2):
            for col_idx, value in enumerate(values, 1):
                ws.cell(row_idx, col_idx, _excel_safe(value))
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="center")

    dark_blue = PatternFill("solid", fgColor="17365D")
    light_blue = PatternFill("solid", fgColor="D9EAF7")
    red_fill = PatternFill("solid", fgColor="F4CCCC")
    yellow_fill = PatternFill("solid", fgColor="FFF2CC")
    thin_gray = Side(style="thin", color="D9E1F2")
    for ws in workbook.worksheets:
        ws.freeze_panes = "A2" if ws.title != "종합 요약" else "A5"
        ws.sheet_view.showGridLines = False
        for cell in ws[1]:
            cell.fill = dark_blue
            cell.font = Font(name="맑은 고딕", bold=True, color="FFFFFF", size=11)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 24
        for row in ws.iter_rows():
            for cell in row:
                cell.border = Border(bottom=thin_gray)
                if isinstance(cell.value, (int, float)):
                    cell.number_format = '#,##0;[Red]-#,##0;0'
                if isinstance(cell.value, (pd.Timestamp,)):
                    cell.number_format = "yyyy-mm-dd"
        for col_idx in range(1, ws.max_column + 1):
            values = [len(str(ws.cell(r, col_idx).value or "")) for r in range(1, min(ws.max_row, 200) + 1)]
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max(values, default=10) + 2, 12), 38)
        ws.auto_filter.ref = ws.dimensions if ws.max_row >= 2 else None
        headers = {cell.value: cell.column for cell in ws[1]}
        for percent_header in ("달성률(%)", "불량률(%)"):
            if percent_header in headers:
                for row_index in range(2, ws.max_row + 1):
                    ws.cell(row_index, headers[percent_header]).number_format = '0.00"%"'
        if "일자" in headers:
            for row_index in range(2, ws.max_row + 1):
                ws.cell(row_index, headers["일자"]).number_format = "yyyy-mm-dd"
        if "달성률(%)" in headers and ws.max_row >= 2:
            col = get_column_letter(headers["달성률(%)"])
            ws.conditional_formatting.add(f"{col}2:{col}{ws.max_row}", CellIsRule(operator="lessThan", formula=[str(analysis["attainment_target"])], fill=red_fill))
        if "불량률(%)" in headers and ws.max_row >= 2:
            col = get_column_letter(headers["불량률(%)"])
            ws.conditional_formatting.add(f"{col}2:{col}{ws.max_row}", CellIsRule(operator="greaterThan", formula=[str(analysis["defect_limit"])], fill=yellow_fill))

    summary.merge_cells("A1:B1")
    summary["A1"].font = Font(name="맑은 고딕", size=16, bold=True, color="FFFFFF")
    summary["A1"].alignment = Alignment(horizontal="center")
    summary.column_dimensions["A"].width = 38
    summary.column_dimensions["B"].width = 28
    for cell in summary[5]:
        cell.fill = light_blue
        cell.font = Font(bold=True, color="17365D")
    for row_index in range(6, summary.max_row + 1):
        label = summary.cell(row_index, 1).value
        if label in ("생산 달성률(%)", "불량률(%)"):
            summary.cell(row_index, 2).number_format = '0.00"%"'

    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def unique_output_path(folder: str | Path, stem: str, suffix: str, now: datetime | None = None) -> Path:
    directory = Path(folder)
    directory.mkdir(parents=True, exist_ok=True)
    stamp = (now or datetime.now()).strftime("%Y%m%d_%H%M%S")
    base = directory / f"{stem}_{stamp}{suffix}"
    candidate = base
    index = 1
    while candidate.exists():
        candidate = directory / f"{stem}_{stamp}_{index:02d}{suffix}"
        index += 1
    return candidate


def _write_unique_bytes(folder: str | Path, stem: str, suffix: str, content: bytes) -> Path:
    while True:
        path = unique_output_path(folder, stem, suffix)
        try:
            with path.open("xb") as file:
                file.write(content)
            return path
        except FileExistsError:
            continue


def save_outputs(
    output_dir: str | Path,
    data: pd.DataFrame,
    analysis: Mapping[str, object],
    issues: pd.DataFrame | None = None,
    template_path: str | Path | None = None,
) -> tuple[Path, Path]:
    word_bytes = create_word_report(data, analysis, issues, template_path)
    excel_bytes = create_excel_analysis(data, analysis, issues)
    word_path = _write_unique_bytes(output_dir, "생산실적_분석보고서", ".docx", word_bytes)
    excel_path = _write_unique_bytes(output_dir, "생산실적_분석자료", ".xlsx", excel_bytes)
    return word_path, excel_path
