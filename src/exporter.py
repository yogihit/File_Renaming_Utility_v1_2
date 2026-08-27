from __future__ import annotations

import csv
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

HEADERS = ["File Path", "File Name", "New File Name", "Extension"]


def scan_folders(folders: Iterable[str]) -> list[tuple[str, str, str]]:
    """Return folder path, filename without extension, and extension."""
    rows: list[tuple[str, str, str]] = []
    seen: set[str] = set()
    for folder in folders:
        root = Path(folder)
        if not root.is_dir():
            continue
        try:
            for path in root.rglob("*"):
                try:
                    if path.is_file():
                        key = str(path.absolute()).casefold()
                        if key not in seen:
                            seen.add(key)
                            rows.append((str(path.parent), path.stem, path.suffix))
                except OSError:
                    continue
        except OSError:
            continue
    rows.sort(key=lambda item: (item[0].casefold(), item[1].casefold(), item[2].casefold()))
    return rows


def _style_header(ws) -> None:
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")


def _rows_for_export(rows: Iterable[tuple[str, str, str]]):
    for file_path, file_name, extension in rows:
        yield [file_path, file_name, file_name, extension]


def export_xlsx(rows: Iterable[tuple[str, str, str]], output_path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "File List"
    ws.append(HEADERS)
    _style_header(ws)
    for row in _rows_for_export(rows):
        ws.append(row)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col, width in {"A": 60, "B": 40, "C": 40, "D": 18}.items():
        ws.column_dimensions[col].width = width
    wb.save(output_path)


def export_csv(rows: Iterable[tuple[str, str, str]], output_path: str) -> None:
    with open(output_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(HEADERS)
        writer.writerows(_rows_for_export(rows))
