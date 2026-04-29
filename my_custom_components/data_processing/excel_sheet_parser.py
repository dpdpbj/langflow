import json
from io import BytesIO

import httpx
import openpyxl
from lfx.custom.custom_component.component import Component
from lfx.io import IntInput, MessageTextInput, Output
from lfx.schema.data import Data

# Two-column rows where the first cell is a digit are treated as sub-category starts
_NUMERIC_CATEGORY_COL_COUNT = 2


class ExcelSheetParser(Component):
    display_name = "Excel Sheet Parser"
    description = "Parse Excel file from HTTP URL into TSV text"
    icon = "file-spreadsheet"
    name = "ExcelSheetParser"

    inputs = [
        MessageTextInput(
            name="file_url",
            display_name="File URL",
            info="HTTP download link for the Excel file",
            required=True,
        ),
        MessageTextInput(
            name="sheet_name",
            display_name="Sheet Name",
            info='Sheet name, or JSON array like ["Sheet1","Sheet2"]. Empty = all sheets',
            value="",
            required=False,
        ),
        IntInput(
            name="max_rows",
            display_name="Max Rows Per Chunk",
            info="Maximum rows per output chunk",
            value=20,
            required=False,
        ),
    ]

    outputs = [
        Output(display_name="Result", name="result", method="parse_excel"),
    ]

    def parse_excel(self) -> Data:
        try:
            file_bytes = self._download_file(self.file_url)
        except (OSError, httpx.HTTPError) as e:
            return Data(data={"error": f"Download failed: {e}"})

        try:
            wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
        except (OSError, openpyxl.utils.exceptions.InvalidFileException) as e:
            return Data(data={"error": f"Failed to parse Excel: {e}"})

        try:
            target_sheets = self._resolve_sheets(self.sheet_name, wb.sheetnames)
        except ValueError as e:
            return Data(data={"error": str(e)})

        sheets = {}
        parts = {}

        for name in target_sheets:
            ws = wb[name]
            rows_data = self._build_rows_data(ws)
            if not rows_data:
                continue
            all_lines = self._collect_lines(rows_data, self._row_to_tsv_line)
            full_text = "\n".join(all_lines)
            sheets[name] = full_text
            part_list = []
            for i in range(0, len(all_lines), self.max_rows):
                chunk = "\n".join(all_lines[i : i + self.max_rows])
                part_list.append(chunk)
            parts[name] = part_list

        if not sheets:
            return Data(data={"message": "All sheets are empty"})

        merged_text = "\n".join(sheets.values())
        return Data(
            data={
                "sheets": sheets,
                "parts": parts,
                "text": merged_text,
            }
        )

    @staticmethod
    def _download_file(url: str) -> bytes:
        with httpx.Client(timeout=60, follow_redirects=True) as client:
            resp = client.get(url)
            resp.raise_for_status()
            return resp.content

    @staticmethod
    def _resolve_sheets(sheet_name: str | None, available: list) -> list:
        if not sheet_name or not sheet_name.strip():
            return available
        stripped = sheet_name.strip()
        if stripped.startswith("[") and stripped.endswith("]"):
            try:
                parsed = json.loads(stripped)
                if isinstance(parsed, list):
                    names = [str(item) for item in parsed]
                elif parsed is None:
                    return available
                else:
                    names = [sheet_name]
            except (json.JSONDecodeError, ValueError):
                names = [sheet_name]
        else:
            names = [sheet_name]
        invalid = [s for s in names if s not in available]
        if invalid:
            msg = f"Sheet {invalid} not found. Available: {available}"
            raise ValueError(msg)
        return names

    @staticmethod
    def _escape_newlines(val):
        if isinstance(val, str):
            return val.replace("\r\n", "\\n").replace("\r", "\\n").replace("\n", "\\n")
        return val

    @staticmethod
    def _classify_merge(merge_range):
        if merge_range.min_row == merge_range.max_row:
            return "horizontal"
        if merge_range.min_col == merge_range.max_col:
            return "vertical"
        return "block"

    @staticmethod
    def _build_rows_data(ws) -> list[list[str]]:
        merge_info = {}
        for merge_range in ws.merged_cells.ranges:
            val = ws.cell(merge_range.min_row, merge_range.min_col).value
            merge_info[merge_range] = {
                "val": val,
                "type": ExcelSheetParser._classify_merge(merge_range),
                "min_row": merge_range.min_row,
                "min_col": merge_range.min_col,
                "max_row": merge_range.max_row,
                "max_col": merge_range.max_col,
            }

        cell_values = {}
        for row_idx in range(1, ws.max_row + 1):
            for col_idx in range(1, ws.max_column + 1):
                cell_values[(row_idx, col_idx)] = ws.cell(row_idx, col_idx).value

        for info in merge_info.values():
            val = info["val"]
            if info["type"] == "horizontal":
                cell_values[(info["min_row"], info["min_col"])] = val
                for c in range(info["min_col"] + 1, info["max_col"] + 1):
                    cell_values[(info["min_row"], c)] = None
            elif info["type"] == "vertical":
                for r in range(info["min_row"], info["max_row"] + 1):
                    cell_values[(r, info["min_col"])] = val
            else:
                cell_values[(info["min_row"], info["min_col"])] = val
                for r in range(info["min_row"], info["max_row"] + 1):
                    for c in range(info["min_col"], info["max_col"] + 1):
                        if r == info["min_row"] and c == info["min_col"]:
                            continue
                        cell_values[(r, c)] = None

        horizontal_merge_rows = set()
        for info in merge_info.values():
            if info["type"] == "horizontal":
                horizontal_merge_rows.add(info["min_row"])

        rows_data = []
        for row_idx in range(1, ws.max_row + 1):
            row_data = []
            has_value = False
            for col_idx in range(1, ws.max_column + 1):
                val = cell_values.get((row_idx, col_idx))
                if val is not None:
                    has_value = True
                val = ExcelSheetParser._escape_newlines(val)
                row_data.append(str(val) if val is not None else "")
            if not has_value:
                continue
            if row_idx in horizontal_merge_rows:
                compressed = [cell for cell in row_data if cell]
                rows_data.append(compressed)
            else:
                rows_data.append(row_data)

        return rows_data

    _CN_NUMS = ["零、", "一、", "二、", "三、", "四、", "五、", "六、", "七、", "八、", "九、", "十、"]

    @staticmethod
    def _is_cn_category(fields):
        content = fields[0].strip() if fields else ""
        return any(content.startswith(cn_num) for cn_num in ExcelSheetParser._CN_NUMS)

    @staticmethod
    def _collect_lines(rows_data, line_formatter) -> list[str]:
        all_lines = [line_formatter(rows_data[0])]

        pending_standalone = []

        def flush_standalone():
            nonlocal pending_standalone
            if pending_standalone:
                all_lines.extend(pending_standalone)
                pending_standalone = []

        current_group = []
        in_cn_category = False

        def flush_group():
            nonlocal current_group, in_cn_category
            if current_group:
                all_lines.extend(current_group)
                current_group = []
            in_cn_category = False

        for row in rows_data[1:]:
            if ExcelSheetParser._is_cn_category(row):
                flush_standalone()
                flush_group()
                current_group = [line_formatter(row)]
                in_cn_category = True
            elif not in_cn_category and len(row) == _NUMERIC_CATEGORY_COL_COUNT and row[0].strip().isdigit():
                flush_standalone()
                flush_group()
                current_group = [line_formatter(row)]
            elif current_group:
                current_group.append(line_formatter(row))
            else:
                pending_standalone.append(line_formatter(row))

        flush_standalone()
        flush_group()
        return all_lines

    @staticmethod
    def _row_to_tsv_line(fields):
        parts = []
        for f in fields:
            s = str(f)
            s = s.replace("\\n", "\n")
            if "\n" in s:
                parts.append(f'"{s}"')
            else:
                parts.append(s)
        return "\t".join(parts)
