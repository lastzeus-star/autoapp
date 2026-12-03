from __future__ import annotations

import argparse
import sys
from pathlib import Path

from report_engine import analyze, load_folder, save_outputs


ROOT = Path(__file__).resolve().parent


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="입력 폴더 생산실적 통합·분석 및 보고서 생성")
    parser.add_argument("--input-dir", type=Path, default=ROOT / "input", help="Excel 파일 입력 폴더")
    parser.add_argument("--output-dir", type=Path, default=ROOT / "output", help="보고서 저장 폴더")
    parser.add_argument("--attainment-target", type=float, default=100.0, help="달성률 목표(%%)")
    parser.add_argument("--defect-limit", type=float, default=2.0, help="불량률 허용 기준(%%)")
    args = parser.parse_args(argv)
    try:
        loaded = load_folder(args.input_dir)
        if loaded.data.empty:
            print("오류: 분석 가능한 정상 데이터가 없습니다.")
            if not loaded.issues.empty:
                print(loaded.issues.to_string(index=False))
            return 2
        result = analyze(loaded.data, args.attainment_target, args.defect_limit)
        word_path, excel_path = save_outputs(
            args.output_dir, loaded.data, result, loaded.issues, ROOT / "templates" / "report_template.docx"
        )
        print(f"처리 파일: {len(loaded.files)}개")
        print(f"정상 통합 데이터: {len(loaded.data):,}행")
        print(f"검증·중복 항목: {len(loaded.issues)}건")
        print(f"계획/생산/달성률: {result['total']['계획수량']:,.0f} / {result['total']['생산수량']:,.0f} / {result['total']['달성률(%)']:.2f}%")
        print(f"불량/불량률: {result['total']['불량수량']:,.0f} / {result['total']['불량률(%)']:.2f}%")
        print(f"Word 보고서: {word_path}")
        print(f"Excel 분석 자료: {excel_path}")
        if not loaded.issues.empty:
            print("\n검증·중복 세부 내역:")
            print(loaded.issues.to_string(index=False))
        return 0
    except Exception as exc:
        print(f"처리 오류: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
