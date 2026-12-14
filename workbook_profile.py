"""Summarize the structure and quality of worksheets without metric mappings."""

from collections import Counter
from datetime import date, datetime, time, timedelta
from hashlib import sha256
import json
import re

from openpyxl.utils import get_column_letter

from workbook_reader import excel_path, open_workbook


MAX_ROWS = 50_000
MAX_CELLS = 2_000_000
MAX_VISIBLE_COLUMNS = 256
ERROR_TEXT = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!"}


def populated(value):
    return value is not None and (not isinstance(value, str) or bool(value.strip()))


def kind(value):
    if isinstance(value, bool):
        return "布尔"
    if isinstance(value, (int, float)):
        return "数值"
    if isinstance(value, (date, datetime, time, timedelta)):
        return "日期/时间"
    if isinstance(value, str) and value in ERROR_TEXT:
        return "Excel 错误"
    return "文本"


def looks_like_header(values):
    cells = [cell for cell in values if populated(cell)]
    if not cells or any(not isinstance(cell, str) for cell in cells):
        return False
    normalized = [cell.strip().casefold() for cell in cells]
    return len(set(normalized)) == len(normalized) and all(
        len(cell) <= 100 and not re.match(r"^\d{4}[-/]\d+|^\d+[.,]?\d*$", cell) for cell in normalized
    )


def trim(row):
    end = next((index for index in range(len(row), 0, -1) if populated(row[index - 1])), 0)
    return row[:end]


def sheet_profile(raw_path, sheet_name, header=None):
    if not isinstance(sheet_name, str):
        raise ValueError("请选择要查看的工作表。")
    if header is not None and (type(header) is not int or not 0 <= header <= 1_048_576):
        raise ValueError("请输入有效的表头行号，填 0 表示无表头。")
    with open_workbook(excel_path(raw_path)) as book:
        sheets = {sheet.title: sheet for sheet in book}
        if sheet_name not in sheets:
            raise ValueError("工作簿中找不到这张表，请重新读入。")
        sheet = sheets[sheet_name]
        sheet.reset_dimensions()
        if header is None:
            preview = list(sheet.iter_rows(max_row=12, values_only=True))
            header = next((row for row, cells in enumerate(preview, 1) if looks_like_header(cells)
                           and sum(populated(value) for value in cells) >= 2), 0)
            if not header and preview and looks_like_header(preview[0]):
                header = 1
        names = trim(next(sheet.iter_rows(min_row=header, max_row=header, values_only=True), ())) if header else ()
        scanned = data_rows = duplicates = used = 0
        width = len(names)
        fingerprints = set()
        types = {}
        limited = False
        for raw_row in sheet.iter_rows(min_row=header + 1, values_only=True):
            row = trim(raw_row)
            if scanned >= MAX_ROWS or used + len(row) > MAX_CELLS:
                limited = True
                break
            scanned += 1
            used += len(row)
            if not row:
                continue
            data_rows += 1
            width = max(width, len(row))
            signature = sha256(json.dumps(
                [(kind(v), v) if populated(v) else None for v in row], ensure_ascii=False, default=str
            ).encode()).digest()
            if signature in fingerprints:
                duplicates += 1
            fingerprints.add(signature)
            for col, value in enumerate(row):
                if populated(value):
                    types.setdefault(col, Counter())[kind(value)] += 1
    columns = []
    for col in range(min(width, MAX_VISIBLE_COLUMNS)):
        counts = types.get(col, Counter())
        label = get_column_letter(col + 1)
        columns.append({"letter": label,
                        "name": str(names[col]).strip() if col < len(names) and populated(names[col]) else f"列 {label}",
                        "types": dict(counts), "missing": data_rows - sum(counts.values())})
    return {
        "sheet": sheet_name, "header": header, "rows": data_rows, "width": width, "scanned": scanned,
        "duplicates": duplicates, "missing": data_rows * width - sum(sum(count.values()) for count in types.values()),
        "limited": limited, "columns": columns,
    }
