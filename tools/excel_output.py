#!/usr/bin/env python3
"""Shared helpers for generated Excel output files."""

from __future__ import annotations

from collections.abc import Iterable, Iterator
from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.styles.builtins import styles as builtin_styles
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

from tools.excel_rows import discard_empty_cells


ROW_PROBLEM_SEPARATOR = "；"
PROBLEM_BASE_HEADERS = ("行号", "source原文", "target原文", "问题描述")
HEADER_FILL = PatternFill(fill_type="solid", fgColor="D9EAF7")
HEADER_FONT = Font(bold=True)
HEADER_ALIGNMENT = Alignment(vertical="center", wrap_text=True)
BODY_ALIGNMENT = Alignment(vertical="top", wrap_text=True)


def load_workbook_for_editing(input_file: str | Path):
    """Load an editable workbook without dropping VBA from .xlsm files."""
    input_path = Path(input_file)
    workbook = load_workbook(
        input_path,
        keep_vba=input_path.suffix.casefold() == ".xlsm",
    )
    for worksheet in workbook.worksheets:
        discard_empty_cells(worksheet)
    return workbook


def validate_distinct_source_target_columns(
    source_column: str,
    target_column: str,
) -> None:
    """Reject a configuration that would compare one column with itself."""
    if source_column.strip().upper() == target_column.strip().upper():
        raise ValueError("source 列和 target 列不能相同。")


def validate_report_output_path(input_file: str | Path, output_file: str | Path) -> None:
    """Reject path aliases and existing hard links to the input workbook."""
    input_path = Path(input_file).expanduser().resolve()
    output_path = Path(output_file).expanduser().resolve()
    if input_path == output_path or (
        output_path.exists() and input_path.samefile(output_path)
    ):
        raise ValueError("检查报告输出路径不能与输入文件相同，请选择新的文件。")


def find_last_value_row(
    worksheet,
    columns: Iterable[str],
    *,
    start_row: int = 1,
) -> int:
    """Return the last row containing a value in the selected columns."""
    if start_row < 1:
        raise ValueError("开始行必须大于等于 1。")

    column_indexes = {
        column_index_from_string(column.strip().upper()) for column in columns
    }
    if not column_indexes:
        return start_row - 1

    return max(
        (
            cell.row
            for cell in iter_value_cells(worksheet)
            if cell.row >= start_row and cell.column in column_indexes
        ),
        default=start_row - 1,
    )


def iter_value_cells(worksheet) -> Iterator[object]:
    """Yield stored cells with values without expanding worksheet dimensions."""
    # Editable openpyxl worksheets keep instantiated cells in a sparse mapping.
    # Reading it avoids walking through blank dimensions reported by max_row or
    # max_column. The project pins openpyxl to the compatible 3.x release line.
    for cell in worksheet._cells.values():
        if cell.value is not None:
            yield cell


def existing_cell_value(worksheet, row: int, column: int) -> object:
    """Read a sparse editable sheet without creating a missing cell."""
    # Same pinned openpyxl 3.x sparse storage contract as iter_value_cells.
    cell = worksheet._cells.get((row, column))
    return None if cell is None else cell.value


def value_row_numbers(worksheet, columns: Iterable[str], *, start_row: int = 1) -> list[int]:
    """Return ordered rows with a stored value in either selected column.

    Empty strings, zero, booleans and formulas are values; only None is skipped.
    The last returned row preserves the existing span-based summary counts.
    """
    if start_row < 1:
        raise ValueError("开始行必须大于等于 1。")
    indexes = {column_index_from_string(column.strip().upper()) for column in columns}
    return sorted({cell.row for cell in iter_value_cells(worksheet)
                   if cell.row >= start_row and cell.column in indexes})


def rebuild_output_sheet(workbook, current_sheet_name: str, sheet_name: str):
    if current_sheet_name == sheet_name:
        raise ValueError(f"数据工作表名称不能为 {sheet_name}")
    if sheet_name in workbook.sheetnames:
        del workbook[sheet_name]
    return workbook.create_sheet(title=sheet_name)


def join_unique_text(values, separator: str = ROW_PROBLEM_SEPARATOR) -> str:
    """Join non-empty text values once, preserving their first-seen order."""
    unique_values: list[str] = []
    seen: set[str] = set()
    for value in values:
        text = str(value).strip() if value is not None else ""
        if text and text not in seen:
            seen.add(text)
            unique_values.append(text)
    return separator.join(unique_values)


def write_output_table(
    workbook,
    *,
    current_sheet_name: str,
    sheet_name: str,
    headers,
    rows,
    row_link_target_column: str | None = None,
    format_output: bool = True,
):
    """Write an output table, optionally applying user-facing formatting."""
    worksheet = rebuild_output_sheet(workbook, current_sheet_name, sheet_name)
    normalized_headers = tuple(headers)
    for column_index, header in enumerate(normalized_headers, start=1):
        cell = worksheet.cell(1, column_index, header)
        if format_output:
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = HEADER_ALIGNMENT

    max_lengths = [len(str(header)) for header in normalized_headers]
    for row_index, row in enumerate(rows, start=2):
        for column_index, value in enumerate(row, start=1):
            cell = worksheet.cell(row_index, column_index, value)
            if format_output:
                cell.alignment = BODY_ALIGNMENT
            if format_output and value is not None:
                max_lengths[column_index - 1] = max(
                    max_lengths[column_index - 1],
                    max(len(line) for line in str(value).splitlines() or [""]),
                )

    if not format_output:
        return worksheet

    preferred_widths = {1: 10, 2: 52, 3: 52, 4: 48}
    for column_index, max_length in enumerate(max_lengths, start=1):
        width = preferred_widths.get(column_index, min(max(max_length + 2, 12), 30))
        worksheet.column_dimensions[get_column_letter(column_index)].width = width

    worksheet.freeze_panes = "A2"
    if normalized_headers:
        last_column = get_column_letter(len(normalized_headers))
        worksheet.auto_filter.ref = f"A1:{last_column}{max(worksheet.max_row, 1)}"
    if row_link_target_column:
        add_row_number_hyperlinks(
            worksheet,
            target_sheet_name=current_sheet_name,
            target_column=row_link_target_column,
        )
    return worksheet


def add_row_number_hyperlinks(
    worksheet,
    *,
    target_sheet_name: str,
    target_column: str,
) -> None:
    """Link first-column source row numbers to cells in the original data sheet."""
    normalized_target_column = target_column.strip().upper()
    column_index_from_string(normalized_target_column)
    escaped_sheet_name = target_sheet_name.replace("'", "''")
    workbook = worksheet.parent
    needs_hyperlink_style = "Hyperlink" not in workbook.named_styles
    for output_row in range(2, worksheet.max_row + 1):
        row_cell = worksheet.cell(output_row, 1)
        raw_source_row = row_cell.value
        if isinstance(raw_source_row, bool):
            continue
        try:
            source_row = int(raw_source_row)
        except (TypeError, ValueError):
            continue
        if source_row < 1:
            continue
        row_cell.hyperlink = Hyperlink(
            ref=row_cell.coordinate,
            location=f"'{escaped_sheet_name}'!{normalized_target_column}{source_row}",
            display=str(raw_source_row),
        )
        if needs_hyperlink_style:
            # Assigning a missing built-in by name binds openpyxl's global
            # NamedStyle to this workbook, retaining every sheet after close.
            workbook.add_named_style(copy(builtin_styles["Hyperlink"]))
            needs_hyperlink_style = False
        row_cell.style = "Hyperlink"
        row_cell.alignment = Alignment(vertical="top", wrap_text=True)


def build_prefixed_output_path(input_file: str | Path, prefix: str) -> Path:
    input_path = Path(input_file).expanduser()
    return input_path.with_name(f"{prefix}{input_path.name}")
