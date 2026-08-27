from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path


class ValidationStatus(str, Enum):
    READY = "Ready"
    NO_CHANGE = "No Change"
    NOT_FOUND = "Not Found"
    CONFLICT = "Conflict"
    INVALID_NAME = "Invalid Name"
    ERROR = "Error"


@dataclass(frozen=True)
class FileRecord:
    file_path: str
    file_name: str
    new_file_name: str
    extension: str = ""
    row_number: int = 0
    original_extension_override: str | None = None

    @property
    def original_extension(self) -> str:
        """Return the extension the record should use for filesystem operations."""
        if self.original_extension_override:
            extension = self.original_extension_override.strip()
        else:
            extension = self.extension.strip()
        if extension:
            return extension if extension.startswith(".") else f".{extension}"
        return Path(self.file_name).suffix

    @property
    def source_full_filename(self) -> str:
        return self.file_name + self.original_extension

    @property
    def target_full_filename(self) -> str:
        return self.new_file_name + self.original_extension

    @property
    def source_full_path(self) -> str:
        return str(Path(self.file_path) / self.source_full_filename)

    @property
    def target_full_path(self) -> str:
        return str(Path(self.file_path) / self.target_full_filename)


@dataclass
class ValidationResult:
    record: FileRecord
    status: ValidationStatus
    message: str = ""


@dataclass
class ValidationSummary:
    total: int = 0
    ready: int = 0
    no_change: int = 0
    not_found: int = 0
    conflicts: int = 0
    invalid_names: int = 0
    errors: int = 0

    def add(self, status: ValidationStatus) -> None:
        self.total += 1
        if status == ValidationStatus.READY:
            self.ready += 1
        elif status == ValidationStatus.NO_CHANGE:
            self.no_change += 1
        elif status == ValidationStatus.NOT_FOUND:
            self.not_found += 1
        elif status == ValidationStatus.CONFLICT:
            self.conflicts += 1
        elif status == ValidationStatus.INVALID_NAME:
            self.invalid_names += 1
        elif status == ValidationStatus.ERROR:
            self.errors += 1

    @property
    def critical_errors(self) -> int:
        return self.not_found + self.conflicts + self.invalid_names + self.errors

    @property
    def can_rename(self) -> bool:
        return self.critical_errors == 0 and self.ready > 0


@dataclass
class RenameReport:
    results: list[ValidationResult] = field(default_factory=list)

    @property
    def total(self) -> int:
        return len(self.results)

    @property
    def successful(self) -> int:
        return sum(
            r.status == ValidationStatus.READY and r.message in {"Renamed successfully", "Rollback successful"}
            for r in self.results
        )

    @property
    def no_change(self) -> int:
        return sum(r.status == ValidationStatus.NO_CHANGE for r in self.results)

    @property
    def failed(self) -> int:
        return sum(r.status == ValidationStatus.ERROR for r in self.results)

    @property
    def conflicts(self) -> int:
        return sum(r.status == ValidationStatus.CONFLICT for r in self.results)

    @property
    def invalid_names(self) -> int:
        return sum(r.status == ValidationStatus.INVALID_NAME for r in self.results)
