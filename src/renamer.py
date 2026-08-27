from __future__ import annotations

import os
from pathlib import Path

from .models import RenameReport, ValidationResult, ValidationStatus
from .validator import resolve_existing_source_path


def rename_files(validation_results: list[ValidationResult]) -> RenameReport:
    report = RenameReport([])
    for result in validation_results:
        if result.status != ValidationStatus.READY:
            report.results.append(result)
            continue
        source = resolve_existing_source_path(result.record)
        target = Path(result.record.target_full_path)
        try:
            if source is None or not source.exists():
                report.results.append(ValidationResult(result.record, ValidationStatus.NOT_FOUND, "Original file disappeared before rename."))
                continue
            if target.exists():
                report.results.append(ValidationResult(result.record, ValidationStatus.CONFLICT, "Target appeared before rename."))
                continue
            os.rename(source, target)
            report.results.append(ValidationResult(result.record, ValidationStatus.READY, "Renamed successfully"))
        except PermissionError as exc:
            report.results.append(ValidationResult(result.record, ValidationStatus.ERROR, f"Permission/access error: {exc}"))
        except OSError as exc:
            report.results.append(ValidationResult(result.record, ValidationStatus.ERROR, f"Rename failed: {exc}"))
    return report
