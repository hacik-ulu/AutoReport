"""Build a formatted, formula-safe Excel workbook in memory."""

from datetime import date, datetime
from io import BytesIO

import pandas as pd
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from autoreport.data import Profile


def _write_row(sheet, values) -> None:
    sheet.append([None] * len(values))
    # Assign fields individually so any text, including an Excel error token,
    # is stored as a literal cell rather than a formula or an error.
    for column, value in enumerate(values, start=1):
        cell = sheet.cell(sheet.max_row, column)
        if isinstance(value, str):
            cell.value = ILLEGAL_CHARACTERS_RE.sub("", value)
            cell.data_type = "s"
        elif not pd.isna(value):
            cell.value = value
            if isinstance(value, (date, datetime)):
                cell.number_format = (
                    "dd.mm.yyyy hh:mm" if isinstance(value, datetime) else "dd.mm.yyyy"
                )


def _format_sheet(sheet, widths: list[int]) -> None:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_view.showGridLines = False
    sheet.row_dimensions[1].height = 27
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="173563")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(vertical="center")
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width


def build_report(frame: pd.DataFrame, before: Profile, after: Profile) -> bytes:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Özet"
    for row in [
        ("Gösterge", "Önce", "Sonra"),
        ("Satır", before.rows, after.rows),
        ("Sütun", before.columns, after.columns),
        ("Eksik hücre", before.missing_cells, after.missing_cells),
        ("Yinelenen satır", before.duplicate_rows, after.duplicate_rows),
    ]:
        _write_row(summary, row)
    _format_sheet(summary, [27, 15, 15])

    quality = workbook.create_sheet("Eksik Değerler")
    _write_row(quality, ("Sütun", "Önce", "Sonra"))
    for (column, original), current in zip(before.missing_by_column.items(), after.missing_by_column):
        _write_row(quality, (str(column), int(original), int(current)))
    _format_sheet(quality, [32, 15, 15])

    data = workbook.create_sheet("Veri")
    _write_row(data, tuple(map(str, frame.columns)))
    for row in frame.itertuples(index=False, name=None):
        _write_row(data, row)
    widths = [min(38, max(15, len(str(column)) + 4)) for column in frame.columns]
    _format_sheet(data, widths)
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()
