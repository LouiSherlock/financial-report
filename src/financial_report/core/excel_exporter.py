from __future__ import annotations

import re
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from financial_report.core.pdf_extractor import ExtractedTable


def _sheet_title(value: str, used: set[str]) -> str:
    cleaned = re.sub(r"[\\/*?:\[\]]", "_", value).strip("'") or "表格"
    cleaned = cleaned[:31]
    candidate = cleaned
    suffix = 2
    while candidate.casefold() in used:
        ending = f"_{suffix}"
        candidate = f"{cleaned[: 31 - len(ending)]}{ending}"
        suffix += 1
    used.add(candidate.casefold())
    return candidate


def _write_text(cell, value: object) -> None:
    cell.value = value
    # PDF content is untrusted input. Keep formula-looking strings as text.
    if isinstance(value, str):
        cell.data_type = "s"


def export_tables_to_excel(
    destination: str | Path,
    tables_by_document: Iterable[tuple[str, list[ExtractedTable]]],
) -> Path:
    """Write each extracted table to its own sheet and add a source index."""
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    workbook.remove(workbook.active)
    used_titles: set[str] = set()
    source_rows: list[tuple[str, str, str, int, int, int, int]] = []

    for filename, tables in tables_by_document:
        for table in tables:
            title = _sheet_title(
                f"{Path(filename).stem}_P{table.page}_T{table.index}", used_titles
            )
            sheet = workbook.create_sheet(title)
            for row_number, row in enumerate(table.rows, start=1):
                for column_number, value in enumerate(row, start=1):
                    _write_text(sheet.cell(row_number, column_number), value)
            sheet.freeze_panes = "A2"
            if table.rows and table.rows[0]:
                sheet.auto_filter.ref = sheet.dimensions
            for column_number in range(1, max((len(row) for row in table.rows), default=0) + 1):
                values = [
                    str(row[column_number - 1] or "")
                    for row in table.rows
                    if len(row) >= column_number
                ]
                width = min(max((len(value) for value in values), default=8) + 2, 42)
                sheet.column_dimensions[get_column_letter(column_number)].width = max(width, 10)
            source_rows.append(
                (
                    filename,
                    table.engine,
                    table.strategy,
                    table.page,
                    table.index,
                    len(table.rows),
                    len(table.rows[0]) if table.rows else 0,
                )
            )

    source_sheet = workbook.create_sheet(_sheet_title("数据来源", used_titles))
    headers = ["PDF 文件", "引擎", "策略", "页码", "表格编号", "行数", "列数"]
    source_sheet.append(headers)
    for cell in source_sheet[1]:
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = PatternFill("solid", fgColor="253B53")
        cell.alignment = Alignment(vertical="center")
    for row in source_rows:
        next_row = source_sheet.max_row + 1
        for column_number, value in enumerate(row, start=1):
            _write_text(source_sheet.cell(next_row, column_number), value)
    source_sheet.freeze_panes = "A2"
    source_sheet.auto_filter.ref = source_sheet.dimensions
    for column, width in zip("ABCDEFG", [38, 16, 16, 12, 14, 12, 12]):
        source_sheet.column_dimensions[column].width = width

    if not source_rows:
        empty_sheet = workbook.create_sheet(_sheet_title("说明", used_titles))
        empty_sheet["A1"] = "当前项目尚无已提取的表格。"

    workbook.save(destination)
    return destination
