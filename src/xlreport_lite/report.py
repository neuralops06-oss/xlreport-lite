"""The lite Report: a beautifully styled data sheet from any CSV or records.

Full edition adds KPI dashboards (live Excel formulas), charts, data bars,
themes and 5 ready-made templates — see the README for the link.
"""

from __future__ import annotations

import logging
from pathlib import Path
from typing import Any, Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .data import DataTable

logger = logging.getLogger(__name__)

# Fixed "corporate" palette (the full edition has 4 themes + custom branding).
PRIMARY = "1F3864"
HEADER_FONT_COLOR = "FFFFFF"
GRID = "D9D9D9"
FONT_NAME = "Arial"
BASE_SIZE = 10

_FULL_EDITION_NOTE = (
    " This feature is part of the full xlreport toolkit "
    "(KPI dashboards, charts, data bars, themes, 5 templates)."
)


class Report:
    """Two lines from raw data to a styled, filterable Excel sheet."""

    def __init__(self, table: DataTable, title: str = "Report") -> None:
        self._table = table
        self._title = title

    @classmethod
    def from_records(cls, records: Iterable[dict[str, Any]], title: str = "Report") -> "Report":
        return cls(DataTable.from_records(records), title=title)

    @classmethod
    def from_csv(
        cls,
        path: str | Path,
        title: str = "Report",
        delimiter: str = ",",
        encoding: str = "utf-8-sig",
    ) -> "Report":
        return cls(DataTable.from_csv(path, delimiter=delimiter, encoding=encoding), title=title)

    # ------------------------------------------------------------------ #
    # Full-edition features surface a helpful pointer instead of a crash.
    # ------------------------------------------------------------------ #
    def kpi(self, *_args: Any, **_kwargs: Any) -> "Report":
        raise NotImplementedError("KPI dashboards are not in the lite edition." + _FULL_EDITION_NOTE)

    def chart(self, *_args: Any, **_kwargs: Any) -> "Report":
        raise NotImplementedError("Charts are not in the lite edition." + _FULL_EDITION_NOTE)

    def data_bars(self, *_args: Any, **_kwargs: Any) -> "Report":
        raise NotImplementedError("Data bars are not in the lite edition." + _FULL_EDITION_NOTE)

    def theme(self, *_args: Any, **_kwargs: Any) -> "Report":
        raise NotImplementedError("Themes are not in the lite edition." + _FULL_EDITION_NOTE)

    # ------------------------------------------------------------------ #
    def save(self, path: str | Path) -> Path:
        """Write a single styled data sheet: coloured header, auto-filter,
        frozen pane, number formats, fitted column widths."""
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)

        table = self._table
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Data"

        side = Side(style="thin", color=GRID)
        border = Border(left=side, right=side, top=side, bottom=side)
        header_font = Font(name=FONT_NAME, bold=True, color=HEADER_FONT_COLOR, size=BASE_SIZE + 1)
        header_fill = PatternFill("solid", fgColor=PRIMARY)
        body_font = Font(name=FONT_NAME, size=BASE_SIZE)

        sheet.append(table.columns)
        for cell in sheet[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        sheet.row_dimensions[1].height = 22

        for row in table.rows:
            sheet.append(list(row))

        last_row = sheet.max_row
        n_cols = len(table.columns)
        for excel_row in sheet.iter_rows(min_row=2, max_row=last_row, max_col=n_cols):
            for idx, cell in enumerate(excel_row):
                cell.font = body_font
                cell.border = border
                if table.is_numeric(table.columns[idx]) and isinstance(cell.value, float):
                    cell.number_format = "#,##0.00"

        for idx, col in enumerate(table.columns, start=1):
            longest = max(
                [len(str(col))] + [len(str(v)) for v in table.column_values(col) if v is not None]
            )
            sheet.column_dimensions[get_column_letter(idx)].width = min(max(longest + 3, 10), 50)

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = f"A1:{get_column_letter(n_cols)}{last_row}"

        workbook.save(path)
        logger.info("Saved styled sheet: %s (%d rows)", path, len(table))
        return path
