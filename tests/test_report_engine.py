from io import BytesIO
from datetime import datetime

import pandas as pd

from report_engine import analyze, create_excel_analysis, create_word_report, filter_data, load_excel_files, unique_output_path


def sample_frame() -> pd.DataFrame:
    return pd.DataFrame(
        [
            ["2026-01-01", "A라인", "제품X", 100, 90, 2, 10],
            ["2026-01-01", "B라인", "제품Y", 100, 120, 3, 5],
        ],
        columns=["일자", "생산라인", "품목", "계획수량", "생산수량", "불량수량", "정지시간(분)"],
    )


def test_weighted_ratios_use_total_quantities_and_zero_denominators():
    result = analyze(sample_frame(), 95, 2)
    assert result["total"]["달성률(%)"] == 105
    assert result["total"]["불량률(%)"] == 5 / 210 * 100
    assert result["total"]["양품수량"] == 205
    empty = analyze(sample_frame().iloc[0:0])
    assert empty["total"]["달성률(%)"] == 0
    assert empty["total"]["불량률(%)"] == 0


def test_duplicate_and_invalid_rows_are_reported_and_excluded():
    frame = pd.concat(
        [
            sample_frame(),
            sample_frame().iloc[[0]],
            pd.DataFrame([["2026-01-02", "A라인", "제품X", 100, 10, 11, 0]], columns=sample_frame().columns),
        ],
        ignore_index=True,
    )
    buffer = BytesIO()
    frame.to_excel(buffer, index=False)
    buffer.seek(0)
    buffer.name = "test.xlsx"
    loaded = load_excel_files([buffer])
    assert len(loaded.data) == 2
    assert set(loaded.issues["구분"]) == {"중복 데이터", "수량 이상"}


def test_missing_required_column_is_actionable():
    frame = sample_frame().drop(columns="품목")
    buffer = BytesIO()
    frame.to_excel(buffer, index=False)
    buffer.seek(0)
    buffer.name = "missing.xlsx"
    loaded = load_excel_files([buffer])
    assert loaded.data.empty
    assert "필수 열 누락" in loaded.issues.iloc[0]["구분"]
    assert "품목" in loaded.issues.iloc[0]["내용"]


def test_filter_is_reflected_in_word_and_excel_artifacts():
    frame = sample_frame()
    filtered = filter_data(frame, "2026-01-01", "2026-01-01", ["A라인"], ["제품X"])
    result = analyze(filtered, 100, 2)
    assert result["total"]["생산수량"] == 90
    word = create_word_report(filtered, result)
    excel = create_excel_analysis(filtered, result)
    assert word[:2] == b"PK"
    assert excel[:2] == b"PK"


def test_empty_filter_selects_no_rows():
    assert filter_data(sample_frame(), lines=[]).empty


def test_invalid_numeric_values_are_reported_and_excluded():
    frame = sample_frame()
    frame["계획수량"] = frame["계획수량"].astype(object)
    frame.loc[0, "계획수량"] = "문자"
    frame.loc[1, "생산수량"] = -1
    buffer = BytesIO()
    frame.to_excel(buffer, index=False)
    buffer.seek(0)
    buffer.name = "invalid.xlsx"
    loaded = load_excel_files([buffer])
    assert loaded.data.empty
    assert {"숫자 오류", "음수 값"}.issubset(set(loaded.issues["구분"]))


def test_empty_filter_can_still_generate_excel():
    filtered = filter_data(sample_frame(), lines=[])
    result = analyze(filtered)
    excel = create_excel_analysis(filtered, result)
    assert excel[:2] == b"PK"


def test_unreadable_workbook_is_reported():
    buffer = BytesIO(b"not an Excel workbook")
    buffer.name = "broken.xlsx"
    loaded = load_excel_files([buffer])
    assert loaded.data.empty
    assert loaded.issues.iloc[0]["구분"] == "파일 읽기 오류"


def test_output_filename_adds_suffix_instead_of_overwriting(tmp_path):
    timestamp = datetime(2026, 1, 2, 3, 4, 5)
    first = unique_output_path(tmp_path, "report", ".docx", timestamp)
    first.touch()
    second = unique_output_path(tmp_path, "report", ".docx", timestamp)
    assert first.name == "report_20260102_030405.docx"
    assert second.name == "report_20260102_030405_01.docx"
