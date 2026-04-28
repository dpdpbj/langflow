import importlib.util
from io import BytesIO
from pathlib import Path

import openpyxl
import pytest

COMPONENT_PATH = Path(__file__).parent.parent / "my_custom_components" / "data_processing" / "excel_sheet_parser.py"

spec = importlib.util.spec_from_file_location("excel_sheet_parser", COMPONENT_PATH)
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)
ExcelSheetParser = mod.ExcelSheetParser


def _make_workbook_with_data(rows_data, merged_ranges=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for r_idx, row in enumerate(rows_data, start=1):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)
    if merged_ranges:
        for rng in merged_ranges:
            ws.merge_cells(rng)
    return wb


class TestEscapeNewlines:
    def test_string_with_newlines(self):
        assert ExcelSheetParser._escape_newlines("a\nb\r\nc") == "a\\nb\\nc"

    def test_non_string(self):
        assert ExcelSheetParser._escape_newlines(42) == 42

    def test_none(self):
        assert ExcelSheetParser._escape_newlines(None) is None


class TestClassifyMerge:
    def test_horizontal(self):
        class MockRange:
            min_row = max_row = 1
            min_col = 1
            max_col = 3
        assert ExcelSheetParser._classify_merge(MockRange()) == "horizontal"

    def test_vertical(self):
        class MockRange:
            min_row = 1
            max_row = 3
            min_col = max_col = 1
        assert ExcelSheetParser._classify_merge(MockRange()) == "vertical"

    def test_block(self):
        class MockRange:
            min_row = 1
            max_row = 3
            min_col = 1
            max_col = 3
        assert ExcelSheetParser._classify_merge(MockRange()) == "block"


class TestBuildRowsData:
    def test_simple_table(self):
        rows = [
            ["Name", "Age"],
            ["Alice", 30],
            ["Bob", 25],
        ]
        wb = _make_workbook_with_data(rows)
        result = ExcelSheetParser._build_rows_data(wb["Sheet1"])
        assert result == [["Name", "Age"], ["Alice", "30"], ["Bob", "25"]]

    def test_empty_sheet(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        result = ExcelSheetParser._build_rows_data(ws)
        assert result == []

    def test_horizontal_merge(self):
        rows = [
            ["Merged Header", None, None],
            ["A", "B", "C"],
        ]
        wb = _make_workbook_with_data(rows, merged_ranges=["A1:C1"])
        result = ExcelSheetParser._build_rows_data(wb["Sheet1"])
        assert len(result) == 2
        assert result[0] == ["Merged Header"]
        assert result[1] == ["A", "B", "C"]

    def test_vertical_merge(self):
        rows = [
            ["Group", "Value"],
            ["G1", 10],
            [None, 20],
        ]
        wb = _make_workbook_with_data(rows, merged_ranges=["A2:A3"])
        result = ExcelSheetParser._build_rows_data(wb["Sheet1"])
        assert result[1][0] == "G1"
        assert result[2][0] == "G1"


class TestResolveSheets:
    def test_empty_returns_all(self):
        available = ["Sheet1", "Sheet2"]
        assert ExcelSheetParser._resolve_sheets("", available) == available

    def test_single_name(self):
        assert ExcelSheetParser._resolve_sheets("Sheet1", ["Sheet1", "Sheet2"]) == ["Sheet1"]

    def test_json_array(self):
        assert ExcelSheetParser._resolve_sheets('["Sheet1","Sheet2"]', ["Sheet1", "Sheet2"]) == ["Sheet1", "Sheet2"]

    def test_invalid_returns_error_string(self):
        with pytest.raises(ValueError, match="not found"):
            ExcelSheetParser._resolve_sheets("NotExists", ["Sheet1"])


class TestRowToTsvLine:
    def test_simple(self):
        assert ExcelSheetParser._row_to_tsv_line(["a", "b", "c"]) == "a\tb\tc"

    def test_with_newlines(self):
        result = ExcelSheetParser._row_to_tsv_line(["a\nb", "c"])
        assert '"a\nb"' in result


class TestIsCnCategory:
    def test_chinese_number(self):
        assert ExcelSheetParser._is_cn_category(["一、项目概述", "detail"]) is True

    def test_not_chinese_number(self):
        assert ExcelSheetParser._is_cn_category(["普通行", "detail"]) is False

    def test_empty(self):
        assert ExcelSheetParser._is_cn_category([]) is False


class TestCollectLines:
    def test_simple_table(self):
        rows = [["Header"], ["val1"], ["val2"]]
        result = ExcelSheetParser._collect_lines(rows, lambda r: ",".join(r))
        assert len(result) == 3

    def test_with_cn_category_grouping(self):
        rows = [
            ["Header"],
            ["一、标题1"],
            ["sub1"],
            ["二、标题2"],
            ["sub2"],
        ]
        result = ExcelSheetParser._collect_lines(rows, lambda r: ",".join(r))
        assert len(result) == 5


class TestParseExcelIntegration:
    def test_parse_simple_excel(self, tmp_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "TestSheet"
        ws.append(["Name", "Age"])
        ws.append(["Alice", 30])
        ws.append(["Bob", 25])
        file_path = tmp_path / "test.xlsx"
        wb.save(file_path)

        from unittest.mock import patch

        def mock_download(self, url):
            return file_path.read_bytes()

        with patch.object(ExcelSheetParser, "_download_file", mock_download):
            comp = ExcelSheetParser()
            comp.file_url = "http://fake-url/test.xlsx"
            comp.sheet_name = ""
            comp.max_rows = 20
            result = comp.parse_excel()

        assert "sheets" in result.data
        assert "parts" in result.data
        assert "text" in result.data
        assert "TestSheet" in result.data["sheets"]
        assert "Alice" in result.data["text"]
        assert "Bob" in result.data["text"]

    def test_parse_specific_sheet(self, tmp_path):
        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "First"
        ws1.append(["A", "B"])
        ws2 = wb.create_sheet("Second")
        ws2.append(["C", "D"])
        file_path = tmp_path / "multi.xlsx"
        wb.save(file_path)

        from unittest.mock import patch

        def mock_download(self, url):
            return file_path.read_bytes()

        with patch.object(ExcelSheetParser, "_download_file", mock_download):
            comp = ExcelSheetParser()
            comp.file_url = "http://fake-url/multi.xlsx"
            comp.sheet_name = "Second"
            comp.max_rows = 20
            result = comp.parse_excel()

        assert "Second" in result.data["sheets"]
        assert "First" not in result.data["sheets"]

    def test_invalid_sheet_returns_error(self, tmp_path):
        wb = openpyxl.Workbook()
        file_path = tmp_path / "empty.xlsx"
        wb.save(file_path)

        from unittest.mock import patch

        def mock_download(self, url):
            return file_path.read_bytes()

        with patch.object(ExcelSheetParser, "_download_file", mock_download):
            comp = ExcelSheetParser()
            comp.file_url = "http://fake-url/empty.xlsx"
            comp.sheet_name = "NotExists"
            comp.max_rows = 20
            result = comp.parse_excel()

        assert "error" in result.data
        assert "not found" in result.data["error"]

    def test_empty_sheet(self, tmp_path):
        wb = openpyxl.Workbook()
        file_path = tmp_path / "blank.xlsx"
        wb.save(file_path)

        from unittest.mock import patch

        def mock_download(self, url):
            return file_path.read_bytes()

        with patch.object(ExcelSheetParser, "_download_file", mock_download):
            comp = ExcelSheetParser()
            comp.file_url = "http://fake-url/blank.xlsx"
            comp.sheet_name = ""
            comp.max_rows = 20
            result = comp.parse_excel()

        assert "message" in result.data
        assert "empty" in result.data["message"].lower()
