"""Data layer: a tiny, dependency-free table that feeds every report.

``DataTable`` accepts the two shapes people actually have their data in:

    DataTable.from_records([{"product": "A", "revenue": 120.5}, ...])
    DataTable.from_csv("sales.csv", delimiter=";")

Column types (number vs text) are inferred so the writer knows how to format
and what is legal to aggregate. No pandas required — openpyxl is the only
dependency of the whole toolkit.
"""

from __future__ import annotations

import csv
from pathlib import Path
from typing import Any, Iterable, Sequence


class DataTable:
    """An ordered, column-typed, in-memory table."""

    def __init__(self, columns: Sequence[str], rows: Sequence[Sequence[Any]]) -> None:
        if not columns:
            raise ValueError("DataTable needs at least one column.")
        seen: set[str] = set()
        for col in columns:
            if col in seen:
                raise ValueError(f"Duplicate column name: {col!r}")
            seen.add(col)

        width = len(columns)
        for i, row in enumerate(rows):
            if len(row) != width:
                raise ValueError(
                    f"Row {i} has {len(row)} values but the table has {width} columns."
                )

        self.columns: list[str] = list(columns)
        self.rows: list[list[Any]] = [list(r) for r in rows]
        self._numeric: dict[str, bool] = self._infer_numeric()

    # ------------------------------------------------------------------ #
    # Constructors
    # ------------------------------------------------------------------ #
    @classmethod
    def from_records(cls, records: Iterable[dict[str, Any]]) -> "DataTable":
        """Build from a list of dicts. Column order follows the first record."""
        records = list(records)
        if not records:
            raise ValueError("Cannot build a DataTable from zero records.")
        columns = list(records[0].keys())
        rows = [[record.get(col) for col in columns] for record in records]
        return cls(columns, rows)

    @classmethod
    def from_csv(
        cls,
        path: str | Path,
        delimiter: str = ",",
        encoding: str = "utf-8-sig",
    ) -> "DataTable":
        """Read a CSV with a header row. Numeric-looking values are converted."""
        path = Path(path)
        with path.open(newline="", encoding=encoding) as handle:
            reader = csv.reader(handle, delimiter=delimiter)
            try:
                header = next(reader)
            except StopIteration:
                raise ValueError(f"{path} is empty.") from None
            rows = [[_coerce(value) for value in row] for row in reader if any(row)]
        if not rows:
            raise ValueError(f"{path} contains a header but no data rows.")
        return cls([h.strip() for h in header], rows)

    # ------------------------------------------------------------------ #
    # Introspection
    # ------------------------------------------------------------------ #
    def __len__(self) -> int:
        return len(self.rows)

    def column_index(self, name: str) -> int:
        """0-based index of a column; raises with the available names on miss."""
        try:
            return self.columns.index(name)
        except ValueError:
            available = ", ".join(self.columns)
            raise KeyError(f"No column {name!r}. Available: {available}") from None

    def is_numeric(self, name: str) -> bool:
        self.column_index(name)  # validate
        return self._numeric[name]

    def column_values(self, name: str) -> list[Any]:
        idx = self.column_index(name)
        return [row[idx] for row in self.rows]

    # ------------------------------------------------------------------ #
    # Internals
    # ------------------------------------------------------------------ #
    def _infer_numeric(self) -> dict[str, bool]:
        result: dict[str, bool] = {}
        for idx, col in enumerate(self.columns):
            values = [row[idx] for row in self.rows if row[idx] is not None and row[idx] != ""]
            result[col] = bool(values) and all(
                isinstance(v, (int, float)) and not isinstance(v, bool) for v in values
            )
        return result


def _coerce(value: str) -> Any:
    """'42' -> 42, '3.14' -> 3.14, anything else stays a stripped string."""
    text = value.strip()
    if not text:
        return None
    try:
        return int(text)
    except ValueError:
        pass
    try:
        return float(text)
    except ValueError:
        return text
