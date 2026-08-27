from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

from .models import FileRecord, RenameReport, ValidationResult, ValidationStatus

TRANSACTION_PREFIX = "File_Rename_Transaction_"
TRANSACTION_SUFFIX = ".json"


def _transaction_path(output_dir: str, timestamp: str) -> Path:
    return Path(output_dir) / f"{TRANSACTION_PREFIX}{timestamp}{TRANSACTION_SUFFIX}"


def save_transaction(import_path: str, report: RenameReport, output_dir: str) -> str | None:
    entries = []
    for result in report.results:
        if result.status == ValidationStatus.READY and result.message == "Renamed successfully":
            record = result.record
            entries.append({
                "file_path": record.file_path,
                "original_name": record.file_name,
                "new_name": record.new_file_name,
                "extension": record.original_extension,
                "row_number": record.row_number,
            })
    if not entries:
        return None
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    path = _transaction_path(output_dir, timestamp)
    payload = {
        "version": 2,
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "import_path": str(Path(import_path).resolve()),
        "rolled_back": False,
        "entries": entries,
    }
    path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    return str(path)


def _load_transaction(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def find_latest_transaction(import_path: str) -> tuple[Path, dict] | None:
    folder = Path(import_path).resolve().parent
    expected = str(Path(import_path).resolve()).casefold()
    candidates: list[tuple[Path, dict]] = []
    for path in folder.glob(f"{TRANSACTION_PREFIX}*{TRANSACTION_SUFFIX}"):
        try:
            data = _load_transaction(path)
            if str(data.get("import_path", "")).casefold() == expected and not data.get("rolled_back", False):
                candidates.append((path, data))
        except (OSError, ValueError, TypeError):
            continue
    if not candidates:
        return None
    candidates.sort(key=lambda item: item[0].name.casefold(), reverse=True)
    return candidates[0]


def mark_rolled_back(path: Path, data: dict) -> None:
    data["rolled_back"] = True
    data["rolled_back_at"] = datetime.now().isoformat(timespec="seconds")
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


def rollback_records(import_path: str, transaction_path: Path, transaction_data: dict) -> list[ValidationResult]:
    """Read only Column B and use the stored transaction for path, current name, and extension."""
    from .importer import read_rollback_column_b

    column_b = read_rollback_column_b(import_path)
    results: list[ValidationResult] = []
    for entry in transaction_data.get("entries", []):
        row_number = int(entry.get("row_number", 0) or 0)
        original_name = column_b.get(row_number, "")
        expected_original = str(entry.get("original_name", ""))
        file_path = str(entry["file_path"])
        current_name = str(entry["new_name"])
        extension = str(entry.get("extension", ""))

        if not original_name:
            original_name = expected_original
        if original_name.casefold() != expected_original.casefold():
            record = FileRecord(file_path, original_name, current_name, extension, row_number)
            results.append(ValidationResult(record, ValidationStatus.ERROR, "Column B no longer matches the original file name stored in the rename transaction."))
            continue

        current = Path(file_path) / (current_name + extension)
        original = Path(file_path) / (original_name + extension)
        record = FileRecord(file_path, original_name, current_name, extension, row_number)
        if not current.exists():
            results.append(ValidationResult(record, ValidationStatus.NOT_FOUND, "Renamed file cannot be found for rollback."))
        elif original.exists():
            results.append(ValidationResult(record, ValidationStatus.CONFLICT, "Original file name already exists. Rollback would overwrite it."))
        else:
            results.append(ValidationResult(record, ValidationStatus.READY, "Ready for rollback."))
    return results


def execute_rollback(results: list[ValidationResult]) -> RenameReport:
    import os

    report = RenameReport([])
    for result in results:
        if result.status != ValidationStatus.READY:
            report.results.append(result)
            continue
        current = Path(result.record.file_path) / result.record.target_full_filename
        original = Path(result.record.file_path) / result.record.source_full_filename
        try:
            if not current.exists():
                report.results.append(ValidationResult(result.record, ValidationStatus.NOT_FOUND, "Renamed file disappeared before rollback."))
                continue
            if original.exists():
                report.results.append(ValidationResult(result.record, ValidationStatus.CONFLICT, "Original file appeared before rollback."))
                continue
            os.rename(current, original)
            report.results.append(ValidationResult(result.record, ValidationStatus.READY, "Rollback successful"))
        except PermissionError as exc:
            report.results.append(ValidationResult(result.record, ValidationStatus.ERROR, f"Permission/access error: {exc}"))
        except OSError as exc:
            report.results.append(ValidationResult(result.record, ValidationStatus.ERROR, f"Rollback failed: {exc}"))
    return report
