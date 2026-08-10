"""Unified read-only adapters for distribution workbooks (.xlsx/.xlsm/.xls)."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Iterator

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


class InputWorkbookError(ValueError):
    """Raised when a distribution workbook cannot be read safely."""


@dataclass(frozen=True)
class InputCell:
    row: int
    column: int
    raw_value: object
    display_value: str
    value: object
    data_type: str
    is_date: bool = False

    @property
    def coordinate(self) -> str:
        return f"{get_column_letter(self.column)}{self.row}"


class InputSheet:
    def __init__(self, title: str, rows: list[list[InputCell]], merged_ranges: list[str] | None = None):
        self.title = title
        self._rows = rows
        self.max_row = len(rows)
        self.max_column = max((len(row) for row in rows), default=0)
        self.merged_ranges = merged_ranges or []

    def cell(self, row: int, column: int) -> InputCell:
        if row <= 0 or column <= 0:
            raise IndexError("Spreadsheet coordinates are 1-based")
        if row <= self.max_row and column <= len(self._rows[row - 1]):
            return self._rows[row - 1][column - 1]
        return InputCell(row, column, None, "", None, "n", False)

    def iter_rows(self, min_row: int = 1, max_row: int | None = None) -> Iterator[tuple[InputCell, ...]]:
        end = min(max_row or self.max_row, self.max_row)
        for row in range(max(1, min_row), end + 1):
            yield tuple(self.cell(row, column) for column in range(1, self.max_column + 1))


class InputWorkbook:
    def __init__(self, sheets: list[InputSheet], close_callback=None):
        self.worksheets = sheets
        self.sheetnames = [sheet.title for sheet in sheets]
        self._close_callback = close_callback

    def close(self) -> None:
        if self._close_callback:
            self._close_callback()
            self._close_callback = None


def _open_openxml(path: Path, data_only: bool) -> InputWorkbook:
    workbook = load_workbook(path, read_only=False, data_only=data_only)
    sheets = []
    for ws in workbook.worksheets:
        rows = []
        for row_number in range(1, ws.max_row + 1):
            row = []
            for column in range(1, ws.max_column + 1):
                cell = ws.cell(row_number, column)
                value = cell.value
                row.append(InputCell(
                    row_number, column, value, "" if value is None else str(value), value,
                    getattr(cell, "data_type", "n"), bool(getattr(cell, "is_date", False)),
                ))
            rows.append(row)
        merged = [str(area) for area in ws.merged_cells.ranges]
        sheets.append(InputSheet(ws.title, rows, merged))
    return InputWorkbook(sheets, workbook.close)


def _open_xls(path: Path) -> InputWorkbook:
    try:
        import xlrd
    except ImportError as error:
        raise RuntimeError("Для читання .xls потрібна локальна залежність xlrd") from error

    try:
        workbook = xlrd.open_workbook(path, on_demand=True, formatting_info=False)
    except Exception as error:
        raise InputWorkbookError(f"Не вдалося прочитати legacy .xls: {path.name}") from error
    sheets = []
    for source in workbook.sheets():
        rows = []
        for row_index in range(source.nrows):
            row = []
            for column_index in range(source.ncols):
                source_cell = source.cell(row_index, column_index)
                raw = source_cell.value
                value = raw
                is_date = source_cell.ctype == xlrd.XL_CELL_DATE
                if is_date:
                    try:
                        value = xlrd.xldate.xldate_as_datetime(raw, workbook.datemode)
                    except (ValueError, OverflowError):
                        value = raw
                if source_cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    value = bool(raw)
                data_type = "f" if source_cell.ctype == xlrd.XL_CELL_ERROR else "n" if isinstance(value, (int, float)) else "s"
                row.append(InputCell(
                    row_index + 1, column_index + 1, raw,
                    "" if value is None else str(value), value, data_type,
                    is_date or isinstance(value, (date, datetime)),
                ))
            rows.append(row)
        merged = [
            f"{get_column_letter(first_column + 1)}{first_row + 1}:{get_column_letter(last_column)}{last_row}"
            for first_row, last_row, first_column, last_column in source.merged_cells
        ]
        sheets.append(InputSheet(source.name, rows, merged))
    return InputWorkbook(sheets, workbook.release_resources)


def open_input_workbook(path: Path, *, data_only: bool) -> InputWorkbook:
    suffix = path.suffix.casefold()
    if suffix == ".xls":
        return _open_xls(path)
    if suffix in {".xlsx", ".xlsm"}:
        return _open_openxml(path, data_only)
    raise ValueError(f"Непідтримуваний формат роздатки: {path.suffix}")
