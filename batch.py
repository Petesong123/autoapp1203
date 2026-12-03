from __future__ import annotations

import argparse
import sys
from pathlib import Path

from report_engine import (
    analyze_production,
    build_insights,
    discover_excel_files,
    load_production_files,
    save_local_outputs,
)


def main(argv: list[str] | None = None) -> int:
    project_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description="폴더 내 생산실적 엑셀을 통합·분석하고 보고서를 생성합니다.")
    parser.add_argument("--input-dir", type=Path, default=project_dir / "input", help="입력 엑셀 폴더")
    parser.add_argument("--output-dir", type=Path, default=project_dir / "output", help="결과물 저장 폴더")
    parser.add_argument("--target-rate", type=float, default=95.0, help="달성률 목표(%, 기본 95)")
    parser.add_argument("--defect-limit", type=float, default=2.0, help="허용 불량률(%, 기본 2)")
    args = parser.parse_args(argv)
    try:
        paths = discover_excel_files(args.input_dir)
    except ValueError as exc:
        print(f"[오류] {exc}", file=sys.stderr)
        return 2
    if not paths:
        print(f"[오류] 입력 폴더에 .xlsx 또는 .xlsm 파일이 없습니다: {args.input_dir}", file=sys.stderr)
        return 2

    print(f"[1/3] {len(paths)}개 엑셀 파일 검색")
    loaded = load_production_files((path.name, path) for path in paths)
    for issue in loaded.issues.itertuples(index=False):
        print(f"[검증 {issue.심각도}] {issue.파일명} / {issue.행}행 / {issue.항목}: {issue.내용}")
    if loaded.data.empty:
        print("[오류] 검증 후 분석 가능한 데이터가 없습니다.", file=sys.stderr)
        return 1

    print(f"[2/3] {len(loaded.data)}행 통합 데이터 분석")
    analysis = analyze_production(loaded.data, args.target_rate, args.defect_limit)
    insights = build_insights(analysis, args.target_rate, args.defect_limit)
    print(f"      달성률 {analysis['summary']['달성률']:.2f}% · 불량률 {analysis['summary']['불량률']:.2f}%")

    print("[3/3] Word·Excel 보고서 생성")
    template = project_dir / "templates" / "report_template.docx"
    try:
        paths_out = save_local_outputs(
            loaded.data, analysis, insights, loaded.issues, args.target_rate, args.defect_limit,
            args.output_dir, template,
        )
    except (OSError, ValueError) as exc:
        print(f"[오류] 결과물 생성 실패: {exc}", file=sys.stderr)
        return 1
    print(f"[완료] Word: {paths_out[0]}")
    print(f"[완료] Excel: {paths_out[1]}")
    if not loaded.issues.empty:
        print(f"[주의] 검증 알림 {len(loaded.issues)}건을 Excel 검증 시트에 기록했습니다.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
