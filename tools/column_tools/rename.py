"""Header edits for an existing column, with no Excel imports at startup."""


def validate_rename(header_row: int, new_header: str) -> None:
    if type(header_row) is not int or not 1 <= header_row <= 1048576:
        raise ValueError("表头所在行必须是 1–1048576 的整数。")
    if not isinstance(new_header, str) or not new_header.strip():
        raise ValueError("请填写新表头名称，不能只含空白。")
    if len(new_header) > 32767:
        raise ValueError("新表头名称不能超过 32767 个字符。")


def rename_header(worksheet, column: int, header_row: int, new_header: str) -> None:
    validate_rename(header_row, new_header)
    if header_row > worksheet.Rows.Count:
        raise ValueError("表头所在行超出当前工作簿的行范围。")
    cell = worksheet.Cells(header_row, column)
    if cell.MergeCells and cell.Address != cell.MergeArea.Cells(1, 1).Address:
        raise ValueError("请指定合并表头的左上角单元格。")
    # Enter literal text even for names like "=target" or "001", then restore the format.
    original_format = cell.NumberFormat
    cell.NumberFormat = "@"
    # Excel consumes the first apostrophe as a text prefix even in text-formatted cells.
    cell.Value2 = "'" + new_header if new_header.startswith("'") else new_header
    cell.NumberFormat = original_format
    if cell.HasFormula or cell.Value2 != new_header:
        raise ValueError("Excel 未能按原文写入新表头名称。")
