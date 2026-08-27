from __future__ import annotations

import csv
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook

from .exporter import HEADERS
from .validator import clean_windows_filename


def _clean(value) -> str:
    return "" if value is None else str(value)


def _header_indices(headers) -> dict[str, int]:
    normalized = {_clean(v).strip().casefold(): i for i, v in enumerate(headers)}
    required = {h.casefold(): h for h in HEADERS}
    missing = [required[k] for k in required if k not in normalized]
    if missing:
        raise ValueError("Missing required columns: " + ", ".join(missing))
    return {key: normalized[key] for key in required}


def _clean_rows(rows: list[list], idx: dict[str, int]) -> tuple[int, int, list[dict]]:
    changed = 0
    unchanged = 0
    details: list[dict] = []
    seen: defaultdict[tuple[str, str, str], list[int]] = defaultdict(list)

    for row_number, row in enumerate(rows, start=2):
        while len(row) < len(HEADERS):
            row.append("")
        source_path = _clean(row[idx["file path"]]).strip()
        current_name = _clean(row[idx["file name"]]).strip()
        new_name = _clean(row[idx["new file name"]])
        extension = _clean(row[idx["extension"]]).strip()
        cleaned_name, actions = clean_windows_filename(new_name)
        row[idx["new file name"]] = cleaned_name
        if cleaned_name != new_name:
            changed += 1
            details.append({"row": row_number, "before": new_name, "after": cleaned_name, "actions": actions})
        else:
            unchanged += 1
        seen[(source_path.casefold(), cleaned_name.casefold(), extension.casefold())].append(row_number)

    duplicates = [rows_ for rows_ in seen.values() if len(rows_) > 1]
    return changed, unchanged, [{"rows": r} for r in duplicates], details


def clean_xlsx(source_path: str) -> tuple[str, dict]:
    src = Path(source_path)
    out = src.with_name(f"{src.stem}_Cleaned{src.suffix}")
    wb = load_workbook(src)
    try:
        ws = wb.active
        headers = [cell.value for cell in ws[1]]
        idx = _header_indices(headers)
        rows = [list(row) for row in ws.iter_rows(min_row=2, values_only=True)]
        changed, unchanged, duplicate_info, details = _clean_rows(rows, idx)
        for excel_row, row in enumerate(rows, start=2):
            ws.cell(excel_row, idx["new file name"] + 1).value = row[idx["new file name"]]
        wb.save(out)
    finally:
        wb.close()
    return str(out), {"changed": changed, "unchanged": unchanged, "duplicates": duplicate_info, "details": details}


def clean_csv(source_path: str) -> tuple[str, dict]:
    src = Path(source_path)
    out = src.with_name(f"{src.stem}_Cleaned{src.suffix}")
    with open(src, "r", newline="", encoding="utf-8-sig") as f:
        rows = list(csv.reader(f))
    if not rows:
        raise ValueError("The CSV file is empty.")
    idx = _header_indices(rows[0])
    data = rows[1:]
    changed, unchanged, duplicate_info, details = _clean_rows(data, idx)
    with open(out, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerows([rows[0], *data])
    return str(out), {"changed": changed, "unchanged": unchanged, "duplicates": duplicate_info, "details": details}


def clean_import_file(source_path: str) -> tuple[str, dict]:
    suffix = Path(source_path).suffix.casefold()
    if suffix == ".xlsx":
        return clean_xlsx(source_path)
    if suffix == ".csv":
        return clean_csv(source_path)
    raise ValueError("Unsupported file type. Select an .xlsx or .csv file.")
