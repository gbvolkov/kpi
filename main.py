from __future__ import annotations

import argparse
import re
import sqlite3
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.worksheet.worksheet import Worksheet


METHOD_SHEET = "Методика расчета"
VALUES_SHEET = "Филиал в г.СПб"
KPI_NAME_HEADER = "НАИМЕНОВАНИЕ KPI"

METHOD_COLUMNS = [
    ("kpi_name", KPI_NAME_HEADER),
    (
        "calculation_method",
        "МЕТОДИКА РАСЧЕТА",
    ),
    ("note", "ПРИМЕЧАНИЕ"),
]

VALUE_COLUMNS = [
    ("department_1", "ПОДРАЗДЕЛЕНИЕ_1"),
    ("department_2", "ПОДРАЗДЕЛЕНИЕ_2"),
    ("department_3", "ПОДРАЗДЕЛЕНИЕ_3"),
    ("department_4", "ПОДРАЗДЕЛЕНИЕ_4"),
    ("department_5", "ПОДРАЗДЕЛЕНИЕ_5"),
    ("department_6", "ПОДРАЗДЕЛЕНИЕ_6"),
    ("department_7", "ПОДРАЗДЕЛЕНИЕ_7"),
    ("department_8", "ПОДРАЗДЕЛЕНИЕ_8"),
    (
        "responsibility_center",
        "ЦЕНТР ОТВЕТСТВЕННОСТИ",
    ),
    (
        "employee_group",
        "ГРУППА РАБОТНИКОВ",
    ),
    (
        "position_group",
        "ГРУППА ДОЛЖНОСТЕЙ",
    ),
    ("position", "ДОЛЖНОСТЬ"),
    ("kpi_name", KPI_NAME_HEADER),
    (
        "calculation_detail",
        "ДЕТАЛИЗАЦИЯ РАСЧЕТА",
    ),
    ("business_line", "ЛИНИЯ БИЗНЕСА"),
    ("pool", "ПУЛ"),
    (
        "other_analytics",
        "ПРОЧАЯ АНАЛИТИКА",
    ),
    (
        "calculation_frequency",
        "ПЕРИОДИЧНОСТЬ РАСЧЕТА",
    ),
    (
        "calculation_specifics",
        "СПЕЦИФИКА РАСЧЕТА",
    ),
    ("analytics_1", "АНАЛИТИКА 1"),
    ("analytics_2", "АНАЛИТИКА 2"),
    ("analytics_3", "АНАЛИТИКА 3"),
    ("analytics_4", "АНАЛИТИКА 4"),
]

CELL_REFERENCE = re.compile(r"^\$?[A-Za-z]{1,3}\$?(\d+)(?::\$?[A-Za-z]{1,3}\$?\d+)?$")


def convert_kpi_xlsx_to_sqlite(
    xlsx_path: str | Path = "kpi.xlsx",
    sqlite_path: str | Path = "kpi.sqlite",
) -> Path:
    """Convert the configured KPI workbook into a SQLite database."""
    xlsx_path = Path(xlsx_path)
    sqlite_path = Path(sqlite_path)
    if sqlite_path.parent != Path("."):
        sqlite_path.parent.mkdir(parents=True, exist_ok=True)

    workbook = load_workbook(xlsx_path, data_only=False, read_only=False)
    try:
        method_sheet = workbook[METHOD_SHEET]
        values_sheet = workbook[VALUES_SHEET]

        method_rows = _read_method_rows(method_sheet)
        method_source_rows = {row["source_row"] for row in method_rows}
        value_rows = _read_value_rows(values_sheet, method_source_rows)
    finally:
        workbook.close()

    connection = sqlite3.connect(sqlite_path)
    try:
        connection.execute("PRAGMA foreign_keys = ON")
        _create_schema(connection)
        _insert_rows(
            connection,
            "kpi_method",
            ["source_row", "kpi_name", "calculation_method", "note"],
            method_rows,
        )
        _insert_rows(connection, "kpi_values", _value_db_columns(), value_rows)
        connection.commit()
    finally:
        connection.close()

    return sqlite_path


def _create_schema(connection: sqlite3.Connection) -> None:
    connection.execute("DROP TABLE IF EXISTS kpi_values")
    connection.execute("DROP TABLE IF EXISTS kpi_method")
    connection.execute(
        """
        CREATE TABLE kpi_method (
            source_row INTEGER PRIMARY KEY,
            kpi_name TEXT,
            calculation_method TEXT,
            note TEXT
        )
        """
    )
    connection.execute(
        """
        CREATE TABLE kpi_values (
            source_row INTEGER PRIMARY KEY,
            department_1 TEXT,
            department_2 TEXT,
            department_3 TEXT,
            department_4 TEXT,
            department_5 TEXT,
            department_6 TEXT,
            department_7 TEXT,
            department_8 TEXT,
            responsibility_center TEXT,
            employee_group TEXT,
            position_group TEXT,
            position TEXT,
            kpi_name TEXT,
            kpi_method_ref INTEGER,
            calculation_detail TEXT,
            business_line TEXT,
            pool TEXT,
            other_analytics TEXT,
            calculation_frequency TEXT,
            calculation_specifics TEXT,
            analytics_1 TEXT,
            analytics_2 TEXT,
            analytics_3 TEXT,
            analytics_4 TEXT,
            FOREIGN KEY (kpi_method_ref) REFERENCES kpi_method (source_row)
        )
        """
    )
    connection.execute(
        "CREATE INDEX idx_kpi_values_kpi_method_ref ON kpi_values (kpi_method_ref)"
    )
    connection.execute("CREATE INDEX idx_kpi_values_kpi_name ON kpi_values (kpi_name)")


def _read_method_rows(sheet: Worksheet) -> list[dict[str, Any]]:
    header_row = _find_header_row(sheet, KPI_NAME_HEADER)
    header_positions = _header_positions(sheet, header_row, METHOD_COLUMNS)
    rows = []

    for row_index in range(header_row + 1, sheet.max_row + 1):
        row = {
            db_column: _sqlite_value(sheet.cell(row_index, column_index).value)
            for db_column, column_index in header_positions.items()
        }
        if _is_empty(row):
            continue
        row["source_row"] = row_index
        rows.append(row)

    return rows


def _read_value_rows(
    sheet: Worksheet,
    method_source_rows: set[int],
) -> list[dict[str, Any]]:
    header_row = _find_header_row(sheet, KPI_NAME_HEADER)
    header_positions = _header_positions(sheet, header_row, VALUE_COLUMNS)
    kpi_column = header_positions["kpi_name"]
    rows = []

    for row_index in range(header_row + 1, sheet.max_row + 1):
        row = {
            db_column: _sqlite_value(sheet.cell(row_index, column_index).value)
            for db_column, column_index in header_positions.items()
        }
        if _is_empty(row):
            continue

        kpi_cell = sheet.cell(row_index, kpi_column)
        row["source_row"] = row_index
        row["kpi_method_ref"] = _method_ref_from_hyperlink(kpi_cell, method_source_rows)
        rows.append(row)

    return rows


def _insert_rows(
    connection: sqlite3.Connection,
    table: str,
    columns: list[str],
    rows: list[dict[str, Any]],
) -> None:
    if not rows:
        return

    column_list = ", ".join(columns)
    placeholders = ", ".join("?" for _ in columns)
    values = ([row.get(column) for column in columns] for row in rows)
    connection.executemany(
        f"INSERT INTO {table} ({column_list}) VALUES ({placeholders})",
        values,
    )


def _find_header_row(sheet: Worksheet, header: str) -> int:
    max_rows = min(sheet.max_row, 100)
    max_columns = min(sheet.max_column, 100)
    for row_index in range(1, max_rows + 1):
        for column_index in range(1, max_columns + 1):
            if _header_text(sheet.cell(row_index, column_index).value) == header:
                return row_index
    raise ValueError(f"Header {header!r} was not found in sheet {sheet.title!r}.")


def _header_positions(
    sheet: Worksheet,
    header_row: int,
    columns: list[tuple[str, str]],
) -> dict[str, int]:
    max_columns = min(sheet.max_column, 100)
    sheet_headers = {
        _header_text(sheet.cell(header_row, column_index).value): column_index
        for column_index in range(1, max_columns + 1)
        if sheet.cell(header_row, column_index).value is not None
    }
    missing = [
        expected_header
        for _, expected_header in columns
        if expected_header not in sheet_headers
    ]
    if missing:
        raise ValueError(
            f"Missing expected columns in sheet {sheet.title!r}: {', '.join(missing)}"
        )

    return {
        db_column: sheet_headers[expected_header]
        for db_column, expected_header in columns
    }


def _method_ref_from_hyperlink(cell: Cell, method_source_rows: set[int]) -> int | None:
    if cell.hyperlink is None:
        return None

    for raw_reference in (cell.hyperlink.location, cell.hyperlink.target):
        if raw_reference is None:
            continue
        reference = str(raw_reference)
        if "#" in reference:
            reference = reference.split("#", 1)[1]
        reference = reference.lstrip("#")

        sheet_name = None
        cell_reference = reference
        if "!" in reference:
            sheet_name, cell_reference = reference.rsplit("!", 1)
            sheet_name = sheet_name.strip("'")

        if sheet_name is not None and sheet_name != METHOD_SHEET:
            continue

        match = CELL_REFERENCE.match(cell_reference.strip())
        if match is None:
            continue

        row_index = int(match.group(1))
        if row_index in method_source_rows:
            return row_index

    return None


def _sqlite_value(value: Any) -> Any:
    if value is None:
        return None
    if value == "":
        return None
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.isoformat()
    if isinstance(value, timedelta):
        return value.total_seconds()
    return value


def _header_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _is_empty(row: dict[str, Any]) -> bool:
    return all(value is None for value in row.values())


def _value_db_columns() -> list[str]:
    columns = ["source_row"]
    for db_column, _ in VALUE_COLUMNS:
        columns.append(db_column)
        if db_column == "kpi_name":
            columns.append("kpi_method_ref")
    return columns


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert kpi.xlsx to SQLite.")
    parser.add_argument("xlsx_path", nargs="?", default="kpi.xlsx")
    parser.add_argument("sqlite_path", nargs="?", default="kpi.sqlite")
    args = parser.parse_args()

    sqlite_path = convert_kpi_xlsx_to_sqlite(args.xlsx_path, args.sqlite_path)
    print(f"Created {sqlite_path}")


if __name__ == "__main__":
    main()
