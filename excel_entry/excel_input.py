from __future__ import annotations

from datetime import date, datetime, time
from pathlib import Path
import re

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .domain import Record, Value


NUMERIC_LIKE = re.compile(
    r"^[-+]?[\d,]+(\.\d+)?$"                                  # 金额/账号
    r"|^\d{4}[-/]\d{1,2}[-/]\d{1,2}(\s+\d{1,2}:\d{2}(:\d{2})?)?$"  # 日期时间
)

# 回单末尾说明的常见措辞：命中这些词才按长文本处理，避免把超长摘要当注脚
NOTE_HINTS = ("请勿", "仅供", "说明：", "说明:", "注：", "注:", "温馨提示", "本回单", "注意事项", "备忘")


def is_sparse_note(values) -> bool:
    """判断末尾稀疏行是否是“说明/注脚”。

    只允许 1–2 个非空单元格、不能含金额或日期；
    命中注脚措辞时 16 字即可，否则必须长到 120 字以上。
    这样“金额 + 超长摘要”这类真实数据行不会被静默丢弃。
    """
    present = [value for value in values if value is not None and str(value).strip()]
    if not present or len(present) > 2:
        return False
    texts = [str(value).strip() for value in present]
    if any(NUMERIC_LIKE.match(text) for text in texts):
        return False
    longest = max(texts, key=len)
    if any(hint in longest for hint in NOTE_HINTS):
        return len(longest) >= 16
    return len(longest) >= 120


def trailing_note_rows(rows):
    """Return sparse note rows found at the end, ignoring blank/single-cell tails."""
    trimmed = set()
    for row_number, values in reversed(rows):
        present = sum(value is not None and bool(str(value).strip()) for value in values)
        if present < 2:
            continue
        if is_sparse_note(values):
            trimmed.add(row_number)
            continue
        break
    return trimmed


def _ensure_dimensions(sheet):
    if sheet.max_row is not None and sheet.max_column is not None:
        return
    try:
        sheet.calculate_dimension(force=True)
    except UnboundLocalError:
        # Empty worksheets have no parsed row from which openpyxl can infer bounds.
        sheet._max_row = sheet._max_column = 0


def cell_value(cell, cached, path: Path, sheet: str, coordinate: str) -> Value:
    source = f"{path} | {sheet}!{coordinate}"
    value = cached.value if cell.data_type == "f" else cell.value
    state = "ok"
    if cell.data_type == "f" and value is None:
        return Value("", source, "formula_missing")
    if cached.data_type == "e" or cell.data_type == "e":
        state = "error"
    if value is None:
        return Value("", source, "blank")
    if isinstance(value, (datetime, date, time)):
        # Match supplied date precision instead of appending invented milliseconds.
        fmt = cell.number_format.lower()
        if isinstance(value, datetime):
            text = value.strftime("%Y-%m-%d")
            if value.time() != time() or any(x in fmt for x in ("h", "s")):
                text += value.strftime(" %H:%M:%S" if "s" in fmt or value.second else " %H:%M")
                if value.microsecond:
                    text += f".{value.microsecond:06d}".rstrip("0")
        else:
            text = value.isoformat()
    elif isinstance(value, (int, float)):
        text = format(value, ".15g") if isinstance(value, float) else str(value)
        if isinstance(value, float) and value.is_integer():
            text = str(int(value))
        if re.fullmatch(r"0+", cell.number_format) and float(value).is_integer():
            text = text.zfill(len(cell.number_format))
        if abs(value) >= 10**15:
            state = "precision"
    else:
        text = str(value)
    return Value(text, source, state)


def inspect_excel(path: Path):
    with path.open("rb") as stream:
        book = load_workbook(stream, read_only=True, data_only=False)
        try:
            result = {}
            for sheet in book.worksheets:
                _ensure_dimensions(sheet)
                preview = [["" if cell.value is None else str(cell.value)
                            for cell in row]
                           for row in sheet.iter_rows(max_row=min(sheet.max_row, 12))] if sheet.max_row else []
                row_data = []
                for row_number, row in enumerate(sheet.iter_rows(), 1):
                    values = [cell.value for cell in row]
                    row_data.append((row_number, values))
                populated_rows = []
                candidate_rows = []
                trimmed_notes = trailing_note_rows(row_data)
                for row_number, values in row_data:
                    present = sum(bool(value is not None and str(value).strip()) for value in values)
                    if present:
                        populated_rows.append(row_number)
                    if present >= 2 and row_number not in trimmed_notes:
                        candidate_rows.append(row_number)
                last_data_row = candidate_rows[-1] if candidate_rows else 0
                result[sheet.title] = {
                    "rows": sheet.max_row,
                    "columns": sheet.max_column,
                    "preview": preview,
                    "populated_rows": populated_rows,
                    "candidate_rows": candidate_rows,
                    "last_data_row": last_data_row or sheet.max_row,
                }
            return result
        finally:
            book.close()


def read_excel(path: Path, sheet: str, header_row: int, first_row: int | None = None,
               last_row: int | None = None, progress=None) -> list[Record]:
    path = path.resolve()
    formulas = load_workbook(path, read_only=True, data_only=False)
    cached = None
    try:
        cached = load_workbook(path, read_only=True, data_only=True)
        ws, cache = formulas[sheet], cached[sheet]
        _ensure_dimensions(ws)
        _ensure_dimensions(cache)
        if not ws.max_row or not ws.max_column:
            raise ValueError("工作表为空")
        if not 1 <= header_row <= ws.max_row:
            raise ValueError("表头行超出工作表范围")
        header_cells = next(ws.iter_rows(min_row=header_row, max_row=header_row))
        raw_headers = [str(cell.value).strip() if cell.value is not None else f"列{i}" for i, cell in enumerate(header_cells, 1)]
        counts = {}
        headers = []
        for header in raw_headers:
            counts[header] = counts.get(header, 0) + 1
            headers.append(header if counts[header] == 1 else f"{header} ({counts[header]})")
        start, end = first_row or header_row + 1, last_row or ws.max_row
        if start <= header_row or end < start or end > ws.max_row:
            raise ValueError("数据行范围错误")
        source_rows = list(zip(ws.iter_rows(min_row=start, max_row=end),
                               cache.iter_rows(min_row=start, max_row=end)))
        row_data = [(row_number, [cell.value for cell in row])
                    for row_number, (row, _) in enumerate(source_rows, start)]
        trimmed_notes = trailing_note_rows(row_data)
        records = []
        for row_number, (row, cache_row) in enumerate(source_rows, start):
            if progress is not None and (row_number - start) % 500 == 0 and row_number > start:
                progress(f"正在解析第 {row_number} 行（共 {end - start + 1} 行）…")
            populated = sum(cell.value is not None and bool(str(cell.value).strip()) for cell in row)
            if populated < 2 or row_number in trimmed_notes:
                continue
            if [str(cell.value).strip() if cell.value is not None else f"列{i}" for i, cell in enumerate(row, 1)] == raw_headers:
                continue
            fields = {header: cell_value(cell, cache_cell, path, sheet, f"{get_column_letter(index)}{row_number}")
                      for index, (header, cell, cache_cell) in enumerate(zip(headers, row, cache_row), 1)}
            records.append(Record(fields))
        return records
    finally:
        formulas.close()
        if cached is not None:
            cached.close()
