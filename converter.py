"""
DBF to XLSX Converter Module

Handles parsing of DBF files and conversion to XLSX format.
"""

import tempfile
import os
from io import BytesIO
from typing import BinaryIO
from datetime import date, datetime

from dbfread import DBF
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, Border, Side


def convert_dbf_to_xlsx(
    dbf_file: BinaryIO,
    encoding: str = "latin-1"
) -> BytesIO:
    """
    Convert a DBF file to XLSX format.

    Args:
        dbf_file: File-like object containing DBF data.
        encoding: Character encoding for the DBF file (default: latin-1).

    Returns:
        BytesIO buffer containing the XLSX file data.

    Raises:
        ValueError: If the DBF file is invalid or cannot be parsed.
    """
    # dbfread requires a file path, so save to temp file
    temp_path = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".dbf", delete=False) as tf:
            temp_path = tf.name
            tf.write(dbf_file.read())

        dbf = DBF(
            temp_path,
            encoding=encoding,
            ignore_missing_memofile=True,
            load=True
        )
    except Exception as e:
        # Clean up temp file on error
        if temp_path and os.path.exists(temp_path):
            try:
                os.unlink(temp_path)
            except OSError:
                pass
        raise ValueError(f"Failed to parse DBF file: {str(e)}")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Data"

    # Define styles
    header_font = Font(bold=True, color="FFFFFF")
    header_fill_color = "2B579A"  # Dark blue
    header_alignment = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )

    # Write header row
    field_names = dbf.field_names
    for col_idx, field_name in enumerate(field_names, start=1):
        cell = sheet.cell(row=1, column=col_idx, value=field_name)
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = thin_border
        # Set header background via pattern fill
        from openpyxl.styles import PatternFill
        cell.fill = PatternFill(
            start_color=header_fill_color,
            end_color=header_fill_color,
            fill_type="solid"
        )

    # Write data rows
    for row_idx, record in enumerate(dbf, start=2):
        for col_idx, field_name in enumerate(field_names, start=1):
            value = record.get(field_name)
            # Handle special types
            cell_value = _convert_value(value)
            cell = sheet.cell(row=row_idx, column=col_idx, value=cell_value)
            cell.border = thin_border

    # Auto-adjust column widths
    _auto_adjust_columns(sheet, field_names)

    # Freeze header row
    sheet.freeze_panes = "A2"

    # Write to buffer
    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    # Clean up temp file after successful processing
    if temp_path and os.path.exists(temp_path):
        try:
            os.unlink(temp_path)
        except OSError:
            pass

    return output


def _convert_value(value):
    """
    Convert DBF field value to Excel-compatible type.

    Args:
        value: The value from the DBF record.

    Returns:
        Converted value suitable for Excel.
    """
    if value is None:
        return ""
    if isinstance(value, (date, datetime)):
        return value
    if isinstance(value, bytes):
        try:
            return value.decode("utf-8")
        except UnicodeDecodeError:
            try:
                return value.decode("latin-1")
            except UnicodeDecodeError:
                return str(value)
    if isinstance(value, (int, float)):
        return value
    return str(value)


def _auto_adjust_columns(sheet, field_names: list) -> None:
    """
    Auto-adjust column widths based on content.

    Args:
        sheet: The openpyxl worksheet.
        field_names: List of field names (headers).
    """
    for col_idx, field_name in enumerate(field_names, start=1):
        max_length = len(str(field_name))
        column_letter = get_column_letter(col_idx)

        # Sample first 100 rows for width calculation
        for row in range(2, min(102, sheet.max_row + 1)):
            cell_value = sheet.cell(row=row, column=col_idx).value
            if cell_value:
                max_length = max(max_length, len(str(cell_value)))

        # Set width with padding, cap at 50
        adjusted_width = min(max_length + 2, 50)
        sheet.column_dimensions[column_letter].width = adjusted_width
