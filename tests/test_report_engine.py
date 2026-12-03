from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

import pandas as pd
from docx import Document
from openpyxl import load_workbook

from report_engine import (
    REQUIRED_COLUMNS,
    analyze_production,
    apply_filters,
    build_insights,
    export_excel_report,
    find_report_template,
    generate_word_report,
    load_production_files,
    _write_unique_output,
)


PROJECT = Path(__file__).resolve().parents[1]
SAMPLE_DIR = PROJECT / "input"


class ProductionAnalysisTests(unittest.TestCase):
    def test_sample_workbooks_merge_and_weighted_rates(self):
        paths = sorted(SAMPLE_DIR.glob("production_*.xlsx"))
        result = load_production_files((p.name, p) for p in paths)
        self.assertEqual(len(result.files_loaded), 3)
        self.assertEqual(len(result.data), 63)
        analysis = analyze_production(result.data, 95, 2)
        self.assertEqual(analysis["summary"]["계획수량"], 63000)
        self.assertEqual(analysis["summary"]["생산수량"], result.data["생산수량"].sum())
        expected = result.data["불량수량"].sum() / result.data["생산수량"].sum() * 100
        self.assertAlmostEqual(analysis["summary"]["불량률"], expected)

    def test_filters_drive_analysis_subset(self):
        result = load_production_files((p.name, p) for p in sorted(SAMPLE_DIR.glob("production_*.xlsx")))
        filtered = apply_filters(
            result.data, start_date=pd.Timestamp("2026-11-02").date(),
            end_date=pd.Timestamp("2026-11-05").date(), lines=["A라인"], products=["베어링"],
        )
        self.assertEqual(len(filtered), 4)
        analysis = analyze_production(filtered)
        self.assertEqual(analysis["summary"]["데이터행수"], 4)
        self.assertEqual(analysis["summary"]["계획수량"], 4000)

    def test_zero_denominators_return_zero_rates(self):
        frame = pd.DataFrame(
            [["2026-11-02", "A라인", "부품", 0, 0, 0, 3]],
            columns=REQUIRED_COLUMNS,
        )
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "zero.xlsx"
            frame.to_excel(path, index=False)
            loaded = load_production_files([(path.name, path)])
        analysis = analyze_production(loaded.data)
        self.assertEqual(analysis["summary"]["달성률"], 0)
        self.assertEqual(analysis["summary"]["불량률"], 0)

    def test_report_template_is_found_in_supported_repository_layouts(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            nested_templates = root / "manufacturing_ax" / "Templates"
            nested_templates.mkdir(parents=True)
            expected = nested_templates / "Report_Template.docx"
            expected.write_bytes(b"placeholder")
            self.assertEqual(find_report_template(root), expected)

    def test_existing_output_files_are_never_overwritten(self):
        with tempfile.TemporaryDirectory() as temp:
            first = _write_unique_output(temp, "report", ".txt", b"first")
            second = _write_unique_output(temp, "report", ".txt", b"second")
            self.assertNotEqual(first, second)
            self.assertEqual(first.read_bytes(), b"first")
            self.assertEqual(second.read_bytes(), b"second")

    def test_invalid_and_duplicate_rows_are_reported_and_excluded(self):
        valid = ["2026-11-02", "A라인", "부품", 10, 9, 1, 0]
        rows = [valid, valid, ["bad-date", "A라인", "부품", 10, 9, 1, 0],
                ["2026-11-03", "A라인", "부품", 10, -1, 0, 0],
                ["2026-11-04", "A라인", "부품", 10, 2, 3, 0],
                ["2026-11-05", "A라인", "부품", 10, "oops", 0, 0]]
        frame = pd.DataFrame(rows, columns=REQUIRED_COLUMNS)
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "mixed.xlsx"
            frame.to_excel(path, index=False)
            result = load_production_files([(path.name, path)])
        self.assertEqual(len(result.data), 1)
        self.assertEqual(len(result.issues), 6)
        self.assertIn("중복 데이터", set(result.issues["항목"]))
        self.assertIn("음수 수량/시간", set(result.issues["항목"]))

    def test_missing_columns_and_broken_file_report_errors(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "missing.xlsx"
            pd.DataFrame({"일자": ["2026-11-02"]}).to_excel(path, index=False)
            result = load_production_files([
                (path.name, path), ("broken.xlsx", b"not an xlsx archive")
            ])
        self.assertTrue(result.data.empty)
        self.assertIn("필수 열 누락", set(result.issues["항목"]))
        self.assertIn("파일 읽기", set(result.issues["항목"]))

    def test_report_outputs_use_filtered_analysis_and_expected_sheets(self):
        loaded = load_production_files(
            (p.name, p) for p in sorted(SAMPLE_DIR.glob("production_*.xlsx"))
        )
        data = apply_filters(loaded.data, lines=["A라인"])
        analysis = analyze_production(data, 95, 2)
        insights = build_insights(analysis, 95, 2)
        word = generate_word_report(
            data, analysis, insights, loaded.issues, 95, 2,
            PROJECT / "templates" / "report_template.docx",
        )
        doc = Document(__import__("io").BytesIO(word))
        self.assertTrue(any("생산실적 분석 보고서" in p.text for p in doc.paragraphs))
        with tempfile.TemporaryDirectory() as temp:
            fallback_word = generate_word_report(
                data, analysis, insights, loaded.issues, 95, 2,
                Path(temp) / "missing-template.docx",
            )
        fallback_doc = Document(__import__("io").BytesIO(fallback_word))
        self.assertEqual(len(fallback_doc.tables), 3)
        self.assertEqual(len(fallback_doc.inline_shapes), 2)
        excel = export_excel_report(data, analysis, loaded.issues)
        with tempfile.TemporaryDirectory() as temp:
            output_path = Path(temp) / "report.xlsx"
            output_path.write_bytes(excel)
            workbook = load_workbook(output_path, read_only=True, data_only=True)
            self.assertEqual(workbook.sheetnames, [
                "종합 요약", "통합 생산실적", "생산라인별 분석",
                "제품별 분석", "날짜별 분석", "이상 항목 및 데이터 검증 결과",
            ])
            self.assertEqual(workbook["통합 생산실적"].max_row, len(data) + 1)
            workbook.close()


if __name__ == "__main__":
    unittest.main()
