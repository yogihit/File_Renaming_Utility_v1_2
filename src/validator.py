from __future__ import annotations

import os
import re
import unicodedata
from pathlib import Path
from typing import Iterable

from .models import FileRecord, ValidationResult, ValidationStatus, ValidationSummary

_INVALID_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}



_INVALID_REPLACEMENT = " - "

def clean_windows_filename(name: str) -> tuple[str, list[str]]:
    """Clean a base filename for Windows without changing its extension.

    Returns the cleaned name and a list of cleanup actions.
    """
    original = "" if name is None else str(name)
    text = unicodedata.normalize("NFKC", original)
    actions: list[str] = []

    # Remove control/format characters.
    cleaned_chars: list[str] = []
    for ch in text:
        cat = unicodedata.category(ch)
        if cat.startswith("C"):
            if ch in {"\t", "\r", "\n"}:
                cleaned_chars.append(" ")
            else:
                actions.append("removed hidden/control character")
            continue
        cleaned_chars.append(ch)
    text = "".join(cleaned_chars)

    # Replace Windows-forbidden filename characters. Use a readable separator.
    if _INVALID_CHARS.search(text):
        text = _INVALID_CHARS.sub(_INVALID_REPLACEMENT, text)
        actions.append("replaced Windows-invalid characters")

    # Normalize whitespace, including non-breaking spaces.
    normalized_ws = " ".join(text.replace("\u00a0", " ").split())
    if normalized_ws != text:
        text = normalized_ws
        actions.append("normalized whitespace")

    # Windows does not allow trailing spaces or periods.
    stripped = text.rstrip(" .")
    if stripped != text:
        text = stripped
        actions.append("removed trailing spaces/periods")

    # Reserved device names, with or without an apparent extension, are invalid.
    if text:
        stem = Path(text).stem
        if stem.upper() in _RESERVED_NAMES:
            text = f"{text}_"
            actions.append("fixed reserved Windows device name")

    if not text and original:
        text = "Renamed_File"
        actions.append("replaced empty/invalid filename")

    return text, actions

def is_windows_filename_clean(name: str) -> bool:
    return windows_filename_error(name) is None

def windows_filename_error(name: str) -> str | None:
    if name == "":
        return "New file name is blank."
    if name in {".", ".."}:
        return "New file name cannot be '.' or '..'."
    if _INVALID_CHARS.search(name):
        return "New file name contains characters not allowed by Windows."
    if name[-1] in {" ", "."}:
        return "Windows file names cannot end with a space or period."
    if Path(name).suffix:
        # The extension is controlled separately in Column D. Keep this informational only.
        pass
    if name.upper() in _RESERVED_NAMES:
        return "New file name uses a reserved Windows device name."
    if len(name) > 255:
        return "New file name exceeds the Windows 255-character component limit."
    return None


def _key(path: str) -> str:
    return os.path.normcase(os.path.abspath(path))


def _same_name(a: str, b: str) -> bool:
    return os.path.normcase(a) == os.path.normcase(b)


def _name_key(name: str) -> str:
    return unicodedata.normalize("NFC", name).casefold()


def _loose_name_key(name: str) -> str:
    """Normalize harmless Unicode, invisible-character, and whitespace differences."""
    text = unicodedata.normalize("NFKC", name)
    cleaned: list[str] = []
    for ch in text:
        category = unicodedata.category(ch)
        # Drop Unicode formatting/control characters that can appear after
        # copy/paste through Excel or other applications.
        if category.startswith("C") and ch not in {"\t", "\r", "\n"}:
            continue
        if ch.isspace() or ch == "\u00a0":
            cleaned.append(" ")
        else:
            cleaned.append(ch)
    text = "".join(cleaned)
    text = " ".join(text.split())
    return text.casefold()


def resolve_existing_source_path(record: FileRecord) -> Path | None:
    """Resolve the source file reliably from the exported path/name/extension.

    First use the exact reconstructed filename. If that fails, search the target
    folder using case-insensitive Unicode-normalized filename matching. This
    handles harmless differences introduced by Windows/Excel while avoiding
    broad or fuzzy filename matching.
    """
    expected = Path(record.source_full_path)
    if expected.is_file():
        return expected

    folder = Path(record.file_path)
    if not folder.is_dir():
        return None

    expected_name = record.source_full_filename
    expected_key = _name_key(expected_name)
    loose_expected_key = _loose_name_key(expected_name)
    expected_ext = _normalize_extension(record.original_extension)
    expected_stem = record.file_name
    try:
        loose_matches: list[Path] = []
        for item in folder.iterdir():
            try:
                if not item.is_file():
                    continue
                # First fallback: exact Unicode-normalized filename match.
                if _name_key(item.name) == expected_key:
                    return item

                # Second fallback: normalize harmless whitespace/Unicode differences,
                # while keeping the extension and base-name boundaries explicit.
                if _loose_name_key(item.name) == loose_expected_key:
                    loose_matches.append(item)
                    continue

                # Final fallback: compare stem and extension independently after
                # normalization. This handles Excel/Windows whitespace variants
                # without doing fuzzy or partial filename matching.
                if (
                    _loose_name_key(item.stem) == _loose_name_key(expected_stem)
                    and _name_key(item.suffix) == _name_key(expected_ext)
                ):
                    loose_matches.append(item)
            except OSError:
                continue
        if len(loose_matches) == 1:
            return loose_matches[0]
        return None
    except OSError:
        return None


def _is_locked_or_in_use(path: Path) -> bool:
    if os.name != "nt":
        return False
    try:
        import msvcrt
        with open(path, "r+b") as f:
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
        return False
    except (OSError, IOError):
        return True


def original_extension(record: FileRecord) -> str:
    return record.original_extension


def _normalize_extension(value: str) -> str:
    value = value.strip()
    if not value:
        return ""
    return value if value.startswith(".") else f".{value}"


def _detect_actual_extension(record: FileRecord) -> str:
    """Best-effort detection of the actual source extension when Column D was changed."""
    entered_ext = _normalize_extension(record.extension)
    candidate = Path(record.file_path) / f"{record.file_name}{entered_ext}"
    if candidate.is_file():
        return entered_ext

    try:
        matches = [
            item for item in Path(record.file_path).iterdir()
            if item.is_file() and item.stem.casefold() == record.file_name.casefold()
        ]
    except OSError:
        return entered_ext

    if len(matches) == 1:
        return matches[0].suffix
    return entered_ext


def changed_extension_records(records: Iterable[FileRecord]) -> list[FileRecord]:
    """Return records where Column D differs from the best-detected actual extension."""
    changed: list[FileRecord] = []
    for record in records:
        entered_ext = _normalize_extension(record.extension)
        actual_ext = _detect_actual_extension(record)
        if entered_ext.casefold() != actual_ext.casefold():
            changed.append(record)
    return changed


def normalize_records_to_original_extension(records: Iterable[FileRecord]) -> list[FileRecord]:
    """Ignore a modified Column D value and use the detected original extension."""
    normalized: list[FileRecord] = []
    for r in records:
        actual_ext = _detect_actual_extension(r)
        normalized.append(
            FileRecord(
                file_path=r.file_path,
                file_name=r.file_name,
                new_file_name=r.new_file_name,
                extension=actual_ext,
                row_number=r.row_number,
                original_extension_override=actual_ext,
            )
        )
    return normalized

def validate_records(records: Iterable[FileRecord]) -> tuple[list[ValidationResult], ValidationSummary]:
    records = list(records)
    summary = ValidationSummary()
    results: list[ValidationResult] = []

    target_map: dict[str, list[int]] = {}
    source_map: dict[str, list[int]] = {}
    for record in records:
        source_map.setdefault(_key(record.source_full_path), []).append(record.row_number)
        if record.new_file_name.strip():
            target_map.setdefault(_key(record.target_full_path), []).append(record.row_number)

    for record in records:
        source_path = Path(record.source_full_path)
        target_path = Path(record.target_full_path)
        status = ValidationStatus.READY
        message = "Ready for rename."

        duplicate_sources = source_map.get(_key(record.source_full_path), [])
        if len(duplicate_sources) > 1:
            status = ValidationStatus.ERROR
            message = f"Duplicate source record. Rows: {', '.join(map(str, duplicate_sources))}."
        else:
            resolved_source = resolve_existing_source_path(record)
            if resolved_source is None:
                status = ValidationStatus.NOT_FOUND
                message = f"Original file cannot be found. Checked: {record.source_full_path}"
            elif not record.new_file_name.strip():
                status = ValidationStatus.INVALID_NAME
                message = "New file name is blank."
            else:
                filename_error = windows_filename_error(record.new_file_name)
                if filename_error:
                    status = ValidationStatus.INVALID_NAME
                    message = filename_error
                elif _same_name(record.file_name, record.new_file_name):
                    status = ValidationStatus.NO_CHANGE
                    message = "New name is the same as the current name."
                else:
                    duplicate_targets = target_map.get(_key(record.target_full_path), [])
                    if len(duplicate_targets) > 1:
                        status = ValidationStatus.CONFLICT
                        message = f"Duplicate target name in import data. Rows: {', '.join(map(str, duplicate_targets))}."
                    elif target_path.exists():
                        status = ValidationStatus.CONFLICT
                        message = "Target file name already exists in the destination folder."
                    elif not os.access(resolved_source, os.W_OK):
                        status = ValidationStatus.ERROR
                        message = "Source file is not writable or access was denied."
                    elif _is_locked_or_in_use(resolved_source):
                        status = ValidationStatus.ERROR
                        message = "File appears to be locked or in use."
                    else:
                        try:
                            resolved_source.parent.resolve(strict=True)
                        except OSError as exc:
                            status = ValidationStatus.ERROR
                            message = f"Destination folder is inaccessible: {exc}."

        summary.add(status)
        results.append(ValidationResult(record, status, message))

    return results, summary
