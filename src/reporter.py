from __future__ import annotations

import csv
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from .models import RenameReport

REPORT_HEADERS = ["Status", "File Path", "Original File", "New File", "Message"]


def _report_rows(report: RenameReport):
    for result in report.results:
        yield [
            result.status.value,
            result.record.file_path,
            result.record.file_name,
            result.record.new_file_name,
            result.message,
        ]


def save_report(report: RenameReport, output_dir: str, preferred_format: str = "xlsx", prefix: str = "File_Rename_Report") -> str:
    out = Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    if preferred_format.casefold() == "csv":
        path = out / f"{prefix}_{stamp}.csv"
        with path.open("w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(REPORT_HEADERS)
            writer.writerows(_report_rows(report))
        return str(path)

    path = out / f"{prefix}_{stamp}.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Rename Report"
    ws.append(REPORT_HEADERS)
    fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = fill
    for row in _report_rows(report):
        ws.append(row)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col, width in {"A": 18, "B": 60, "C": 40, "D": 40, "E": 70}.items():
        ws.column_dimensions[col].width = width
    wb.save(path)
    return str(path)
