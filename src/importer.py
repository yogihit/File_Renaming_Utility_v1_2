from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import load_workbook

from .models import FileRecord
from .exporter import HEADERS


def _clean(value) -> str:
    return "" if value is None else str(value).strip()


def _from_headers(headers: list[str]) -> dict[str, int]:
    normalized = {_clean(v).casefold(): i for i, v in enumerate(headers)}
    required = {h.casefold(): h for h in HEADERS}
    missing = [required[key] for key in required if key not in normalized]
    if missing:
        raise ValueError("Missing required columns: " + ", ".join(missing))
    return {key: normalized[key] for key in required}


def _make_record(row: tuple, idx: dict[str, int], row_number: int) -> FileRecord:
    def value(key: str) -> str:
        pos = idx[key]
        return _clean(row[pos] if pos < len(row) else "")

    return FileRecord(
        file_path=value("file path"),
        file_name=value("file name"),
        new_file_name=value("new file name"),
        extension=value("extension"),
        row_number=row_number,
    )


def read_xlsx(path: str) -> list[FileRecord]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        try:
            headers = list(next(rows))
        except StopIteration:
            return []
        idx = _from_headers(headers)
        records: list[FileRecord] = []
        for excel_row, row in enumerate(rows, start=2):
            if not row or all(_clean(v) == "" for v in row):
                continue
            records.append(_make_record(row, idx, excel_row))
        return records
    finally:
        wb.close()


def read_csv(path: str) -> list[FileRecord]:
    with open(path, "r", newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        try:
            headers = next(reader)
        except StopIteration:
            return []
        idx = _from_headers(headers)
        records: list[FileRecord] = []
        for csv_row, row in enumerate(reader, start=2):
            if not row or all(_clean(v) == "" for v in row):
                continue
            records.append(_make_record(row, idx, csv_row))
        return records


def read_import_file(path: str) -> list[FileRecord]:
    suffix = Path(path).suffix.casefold()
    if suffix == ".xlsx":
        return read_xlsx(path)
    if suffix == ".csv":
        return read_csv(path)
    raise ValueError("Unsupported file type. Select an .xlsx or .csv file.")


def read_rollback_column_b(path: str) -> dict[int, str]:
    """Read only Column B (File Name) from an exported Excel/CSV file."""
    suffix = Path(path).suffix.casefold()
    values: dict[int, str] = {}
    if suffix == ".xlsx":
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.active
            rows = ws.iter_rows(values_only=True)
            headers = list(next(rows, ()))
            normalized = [_clean(v).casefold() for v in headers]
            try:
                b_idx = normalized.index("file name")
            except ValueError as exc:
                raise ValueError("Column B (File Name) was not found in the selected Excel file.") from exc
            for row_number, row in enumerate(rows, start=2):
                values[row_number] = _clean(row[b_idx] if b_idx < len(row) else "")
        finally:
            wb.close()
        return values
    if suffix == ".csv":
        with open(path, "r", newline="", encoding="utf-8-sig") as f:
            reader = csv.reader(f)
            headers = next(reader, [])
            normalized = [_clean(v).casefold() for v in headers]
            try:
                b_idx = normalized.index("file name")
            except ValueError as exc:
                raise ValueError("Column B (File Name) was not found in the selected CSV file.") from exc
            for row_number, row in enumerate(reader, start=2):
                values[row_number] = _clean(row[b_idx] if b_idx < len(row) else "")
        return values
    raise ValueError("Unsupported file type. Select an .xlsx or .csv file.")
