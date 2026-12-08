#!/usr/bin/env python3
"""Unit tests offline (mock Google API) cho sheets_tool.py."""

from __future__ import annotations

import json
import subprocess
import sys
import unittest
from pathlib import Path
from unittest.mock import MagicMock

import sheets_tool as st

TOOL_PATH = Path(__file__).resolve().parent / "sheets_tool.py"


class TestNormalizationAndValidation(unittest.TestCase):
    def test_normalize_vietnamese_name(self):
        self.assertEqual(st.normalize_name("  Đỗ  Đức   Trọng "), "do duc trong")
        self.assertEqual(st.normalize_name("Thoòng Thúy Hường"), "thoong thuy huong")

    def test_a1_range_normalization(self):
        self.assertEqual(st.normalize_a1_range("Trang tính1!a1:d5"), "'Trang tính1'!A1:D5")
        self.assertEqual(st.normalize_a1_range("'Trang tính1'!A2:J2"), "'Trang tính1'!A2:J2")
        self.assertEqual(st.normalize_a1_range("118!a1"), "'118'!A1")
        self.assertEqual(st.normalize_a1_range("b2:e10"), "B2:E10")
        self.assertEqual(st.normalize_a1_range("Trang tính1", allow_sheet_only=True), "'Trang tính1'")

    def test_invalid_a1_range(self):
        with self.assertRaises(st.ToolError) as ctx:
            st.normalize_a1_range("Trang tính1!invalid_cell")
        self.assertEqual(ctx.exception.code, "INVALID_RANGE")

    def test_validate_values_2d(self):
        self.assertEqual(st.validate_values_2d('[["a", 1, null, true]]'), [["a", 1, "", True]])
        with self.assertRaises(st.ToolError) as ctx1:
            st.validate_values_2d('["not_2d"]')
        self.assertEqual(ctx1.exception.code, "INVALID_VALUES")
        with self.assertRaises(st.ToolError) as ctx2:
            st.validate_values_2d("[]")
        self.assertEqual(ctx2.exception.code, "INVALID_VALUES")


class TestStudentResolution(unittest.TestCase):
    def test_all_32_students_loaded(self):
        cfg = st.load_config()
        self.assertEqual(len(cfg["students"]), 32)

    def test_exact_and_accentless_match(self):
        r1 = st.resolve_student(student="tran dieu huyen")
        self.assertEqual(r1["spreadsheet_id"], "1AIQd_DKwYeA72y5KZIzXSJIDZCiY8AiaJa6W7-t_cQY")
        self.assertEqual(r1["match_type"], "exact")
        self.assertFalse(r1["routed_to_fallback"])

    def test_partial_unique_match(self):
        r = st.resolve_student(student="Diệu Huyền")
        self.assertEqual(r["name"], "Trần Diệu Huyền")
        self.assertEqual(r["match_type"], "partial_unique")

    def test_ambiguous_match_raises(self):
        with self.assertRaises(st.ToolError) as ctx:
            st.resolve_student(student="Ngọc")
        self.assertEqual(ctx.exception.code, "AMBIGUOUS_STUDENT")
        self.assertGreaterEqual(len(ctx.exception.details["candidates"]), 2)

    def test_not_found_and_typo_suggestion(self):
        with self.assertRaises(st.ToolError) as ctx:
            st.resolve_student(student="Nguyễn Bảo Ngọcc")
        self.assertEqual(ctx.exception.code, "STUDENT_NOT_FOUND")
        self.assertIn("Nguyễn Bảo Ngọc", ctx.exception.details["possible_typo_suggestions"])

    def test_fallback_to_checking_note_tong_hop(self):
        r = st.resolve_student(student="Phạm Bùi Nam Khánh", use_fallback=True)
        self.assertEqual(r["name"], "Checking Note Tổng Hợp")
        self.assertEqual(r["spreadsheet_id"], "12MiBw_RMGL4pF8gYl4vGidQTrLcVuB1aOxOA2M57Sb8")
        self.assertTrue(r["routed_to_fallback"])
        self.assertEqual(r["match_type"], "fallback")

    def test_direct_url_extraction(self):
        r = st.resolve_student(
            spreadsheet_id="https://docs.google.com/spreadsheets/d/12MiBw_RMGL4pF8gYl4vGidQTrLcVuB1aOxOA2M57Sb8/edit?usp=drivesdk"
        )
        self.assertEqual(r["spreadsheet_id"], "12MiBw_RMGL4pF8gYl4vGidQTrLcVuB1aOxOA2M57Sb8")
        self.assertEqual(r["name"], "Checking Note Tổng Hợp")


class TestMockedSheetsAPI(unittest.TestCase):
    def setUp(self):
        self.mock_sheets = MagicMock()
        self.tool = st.GoogleSheetsAgentTool(sheets_service=self.mock_sheets)

    def test_info(self):
        self.mock_sheets.spreadsheets().get().execute.return_value = {
            "spreadsheetId": "1wXuko0f5PhLt2tOGNudhNX9f83J6n8vcjY798qW6k44",
            "properties": {"title": "Bùi Duy Bách", "locale": "vi_VN", "timeZone": "Asia/Ho_Chi_Minh"},
            "sheets": [
                {"properties": {"sheetId": 0, "title": "Trang tính1", "index": 0, "gridProperties": {"rowCount": 1000, "columnCount": 26}}}
            ],
        }
        res = self.tool.get_spreadsheet_info(student="Bùi Duy Bách")
        self.assertTrue(res["ok"])
        self.assertEqual(res["data"]["sheets"][0]["title"], "Trang tính1")

    def test_read_range(self):
        self.mock_sheets.spreadsheets().values().get().execute.return_value = {
            "range": "'Trang tính1'!A1:B2",
            "values": [["Ngày", "Nội dung"], ["06/12/26", "Unit 1"]],
        }
        res = self.tool.read_values(student="Hà Anh Khoa", a1_range="Trang tính1!A1:B2")
        self.assertTrue(res["ok"])
        self.assertEqual(res["data"]["row_count"], 2)

    def test_append_fallback(self):
        self.mock_sheets.spreadsheets().values().append().execute.return_value = {
            "tableRange": "'Trang tính1'!A1:J1",
            "updates": {
                "updatedRange": "'Trang tính1'!A2:J2",
                "updatedRows": 1,
                "updatedColumns": 10,
                "updatedCells": 10,
                "updatedData": {"values": [["1", "06/12/26", "Tùng", "Reading", "Phạm Bùi Nam Khánh - Unit 2", "", "", "17:00", "19:00", 2]]},
            },
        }
        res = self.tool.append_values(
            student="Phạm Bùi Nam Khánh",
            a1_range="Trang tính1!A1",
            values=[["1", "06/12/26", "Tùng", "Reading", "Phạm Bùi Nam Khánh - Unit 2", "", "", "17:00", "19:00", 2]],
            use_fallback=True,
        )
        self.assertTrue(res["ok"])
        self.assertTrue(res["target"]["routed_to_fallback"])
        self.assertEqual(res["target"]["spreadsheet_id"], "12MiBw_RMGL4pF8gYl4vGidQTrLcVuB1aOxOA2M57Sb8")
        self.assertEqual(res["data"]["updated_range"], "'Trang tính1'!A2:J2")

    def test_update_range(self):
        self.mock_sheets.spreadsheets().values().update().execute.return_value = {
            "updatedRange": "'Trang tính1'!A2:C2",
            "updatedRows": 1,
            "updatedColumns": 3,
            "updatedCells": 3,
            "updatedData": {"values": [["06/12/26", "Đức", "Writing"]]},
        }
        res = self.tool.update_values(
            student="Vũ Minh Châu",
            a1_range="Trang tính1!A2:C2",
            values=[["06/12/26", "Đức", "Writing"]],
        )
        self.assertTrue(res["ok"])
        self.assertEqual(res["data"]["updated_cells"], 3)


class TestCLISmoke(unittest.TestCase):
    def _run(self, *args: str) -> tuple[int, dict]:
        proc = subprocess.run(
            [sys.executable, str(TOOL_PATH), *args],
            capture_output=True,
            text=True,
            check=False,
        )
        return proc.returncode, json.loads(proc.stdout)

    def test_cli_list(self):
        code, data = self._run("list")
        self.assertEqual(code, 0)
        self.assertTrue(data["ok"])
        self.assertEqual(data["student_count"], 32)

    def test_cli_dry_run_append_fallback(self):
        code, data = self._run(
            "append",
            "--student", "Học Sinh Ngoài Danh Sách",
            "--fallback",
            "--range", "Trang tính1!A1",
            "--values", '[["1", "06/12/26", "Đức", "Reading", "Học Sinh Ngoài Danh Sách - Unit 1"]]',
            "--dry-run",
        )
        self.assertEqual(code, 0)
        self.assertTrue(data["ok"])
        self.assertTrue(data["dry_run"])
        self.assertTrue(data["target"]["routed_to_fallback"])
        self.assertEqual(data["target"]["spreadsheet_id"], "12MiBw_RMGL4pF8gYl4vGidQTrLcVuB1aOxOA2M57Sb8")
        self.assertEqual(data["request"]["range"], "'Trang tính1'!A1")

    def test_cli_error_exit_code(self):
        code, data = self._run("resolve", "--student", "Không Tồn Tại")
        self.assertEqual(code, 1)
        self.assertFalse(data["ok"])
        self.assertEqual(data["error"]["code"], "STUDENT_NOT_FOUND")

    def test_cli_schema(self):
        code, data = self._run("schema")
        self.assertEqual(code, 0)
        self.assertEqual(len(data["tools"]), 5)


if __name__ == "__main__":
    unittest.main(verbosity=2)
