from __future__ import annotations

from contextlib import closing
from dataclasses import dataclass
from datetime import datetime, timezone
import os
from pathlib import Path
import sqlite3
from tempfile import SpooledTemporaryFile
from typing import BinaryIO, Iterable
from uuid import uuid4
import zipfile


@dataclass(frozen=True)
class PdfPackageHistoryEntry:
    package_id: int
    created_at: str
    output_filename: str
    selected_count: int
    merged_count: int
    page_count: int
    bookmark_count: int
    duplicate_count: int
    failed_count: int
    issue_count: int
    archive_filename: str | None


def history_database_path() -> Path:
    local_app_data = os.environ.get("LOCALAPPDATA")
    root = Path(local_app_data) if local_app_data else Path.home() / "AppData" / "Local"
    return root / "PanelBoardAutoDocFetch" / "pdf_history.sqlite3"


def _resolved_database_path(database_path: Path | None) -> Path:
    return Path(database_path) if database_path is not None else history_database_path()


def _connect(database_path: Path | None) -> sqlite3.Connection:
    path = _resolved_database_path(database_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    return sqlite3.connect(path, timeout=10)


def _ensure_schema(connection: sqlite3.Connection) -> None:
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS pdf_packages (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            created_at TEXT NOT NULL,
            output_filename TEXT NOT NULL,
            selected_count INTEGER NOT NULL,
            merged_count INTEGER NOT NULL,
            page_count INTEGER NOT NULL,
            bookmark_count INTEGER NOT NULL,
            duplicate_count INTEGER NOT NULL,
            failed_count INTEGER NOT NULL,
            issue_count INTEGER NOT NULL,
            archive_filename TEXT
        )
        """
    )
    columns = {
        row[1] for row in connection.execute("PRAGMA table_info(pdf_packages)")
    }
    if "archive_filename" not in columns:
        connection.execute("ALTER TABLE pdf_packages ADD COLUMN archive_filename TEXT")


def _validate_entry(
    output_filename: str,
    counts: tuple[int, ...],
) -> None:
    if not output_filename.strip() or any(
        type(count) is not int or count < 0 for count in counts
    ):
        raise ValueError("A PDF history entry needs a filename and non-negative integer totals.")


def _insert_entry(
    *,
    created_at: str,
    output_filename: str,
    counts: tuple[int, ...],
    archive_filename: str | None,
    database_path: Path | None,
) -> PdfPackageHistoryEntry:
    with closing(_connect(database_path)) as connection:
        with connection:
            _ensure_schema(connection)
            cursor = connection.execute(
                """
                INSERT INTO pdf_packages (
                    created_at, output_filename, selected_count, merged_count,
                    page_count, bookmark_count, duplicate_count, failed_count,
                    issue_count, archive_filename
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (created_at, output_filename, *counts, archive_filename),
            )
            package_id = cursor.lastrowid
    return PdfPackageHistoryEntry(
        package_id,
        created_at,
        output_filename,
        *counts,
        archive_filename,
    )


def _package_directory(database_path: Path | None) -> Path:
    return _resolved_database_path(database_path).parent / "packages"


def _new_archive_filename() -> str:
    timestamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    return f"package-{timestamp}-{uuid4().hex}.pdf"


def _write_package_file(
    pdf_data: bytes,
    archive_filename: str,
    database_path: Path | None,
) -> Path:
    directory = _package_directory(database_path)
    directory.mkdir(parents=True, exist_ok=True)
    destination = directory / archive_filename
    temporary = directory / f".{archive_filename}.tmp"
    try:
        temporary.write_bytes(pdf_data)
        temporary.replace(destination)
    except OSError as error:
        try:
            temporary.unlink(missing_ok=True)
        except OSError as cleanup_error:
            raise OSError(
                f"Could not write the PDF archive and the temporary file remains at "
                f"{temporary}: {cleanup_error}"
            ) from error
        raise
    return destination


def _remove_package_file(path: Path, error: Exception) -> None:
    try:
        path.unlink(missing_ok=True)
    except OSError as cleanup_error:
        raise OSError(
            f"History could not be saved and the unused PDF copy remains at "
            f"{path}: {cleanup_error}"
        ) from error


def record_pdf_package(
    *,
    output_filename: str,
    selected_count: int,
    merged_count: int,
    page_count: int,
    bookmark_count: int,
    duplicate_count: int,
    failed_count: int,
    issue_count: int,
    database_path: Path | None = None,
) -> PdfPackageHistoryEntry:
    counts = (
        selected_count,
        merged_count,
        page_count,
        bookmark_count,
        duplicate_count,
        failed_count,
        issue_count,
    )
    _validate_entry(output_filename, counts)
    return _insert_entry(
        created_at=datetime.now(timezone.utc).isoformat(timespec="seconds"),
        output_filename=output_filename,
        counts=counts,
        archive_filename=None,
        database_path=database_path,
    )


def archive_pdf_package(
    pdf_data: bytes,
    *,
    output_filename: str,
    selected_count: int,
    merged_count: int,
    page_count: int,
    bookmark_count: int,
    duplicate_count: int,
    failed_count: int,
    issue_count: int,
    database_path: Path | None = None,
) -> PdfPackageHistoryEntry:
    counts = (
        selected_count,
        merged_count,
        page_count,
        bookmark_count,
        duplicate_count,
        failed_count,
        issue_count,
    )
    _validate_entry(output_filename, counts)
    if not isinstance(pdf_data, bytes) or not pdf_data:
        raise ValueError("A PDF package must contain non-empty PDF data.")

    created_at = datetime.now(timezone.utc).isoformat(timespec="seconds")
    archive_filename = _new_archive_filename()
    package_path = _write_package_file(pdf_data, archive_filename, database_path)
    try:
        return _insert_entry(
            created_at=created_at,
            output_filename=output_filename,
            counts=counts,
            archive_filename=archive_filename,
            database_path=database_path,
        )
    except (OSError, sqlite3.Error, ValueError) as error:
        _remove_package_file(package_path, error)
        raise


def _entry_from_row(row: tuple) -> PdfPackageHistoryEntry:
    return PdfPackageHistoryEntry(*row)


def load_pdf_history(
    *, database_path: Path | None = None
) -> list[PdfPackageHistoryEntry]:
    with closing(_connect(database_path)) as connection:
        with connection:
            _ensure_schema(connection)
            rows = connection.execute(
                """
                SELECT id, created_at, output_filename, selected_count, merged_count,
                       page_count, bookmark_count, duplicate_count, failed_count,
                       issue_count, archive_filename
                FROM pdf_packages
                ORDER BY id DESC
                """
            ).fetchall()
    return [_entry_from_row(row) for row in rows]


def package_file_path(
    archive_filename: str | None, *, database_path: Path | None = None
) -> Path | None:
    if not archive_filename:
        return None
    if (
        Path(archive_filename).name != archive_filename
        or "/" in archive_filename
        or "\\" in archive_filename
    ):
        raise ValueError("Invalid archived PDF filename.")
    return _package_directory(database_path) / archive_filename


def attach_pdf_to_history(
    package_id: int,
    pdf_data: bytes,
    *,
    database_path: Path | None = None,
) -> PdfPackageHistoryEntry:
    if not isinstance(pdf_data, bytes) or not pdf_data:
        raise ValueError("A PDF package must contain non-empty PDF data.")
    entries = load_pdf_history(database_path=database_path)
    entry = next((item for item in entries if item.package_id == package_id), None)
    if entry is None:
        raise ValueError(f"PDF history package {package_id} was not found.")
    existing_path = package_file_path(
        entry.archive_filename, database_path=database_path
    )
    if existing_path and existing_path.is_file():
        return entry

    archive_filename = _new_archive_filename()
    package_path = _write_package_file(pdf_data, archive_filename, database_path)
    try:
        with closing(_connect(database_path)) as connection:
            with connection:
                _ensure_schema(connection)
                cursor = connection.execute(
                    """
                    UPDATE pdf_packages
                    SET archive_filename = ?
                    WHERE id = ? AND (archive_filename IS NULL OR archive_filename = ?)
                    """,
                    (archive_filename, package_id, entry.archive_filename),
                )
                if cursor.rowcount != 1:
                    raise ValueError("The PDF history entry changed while it was being archived.")
    except (OSError, sqlite3.Error, ValueError) as error:
        _remove_package_file(package_path, error)
        raise

    updated = next(
        item
        for item in load_pdf_history(database_path=database_path)
        if item.package_id == package_id
    )
    return updated


def download_filename(entry: PdfPackageHistoryEntry) -> str:
    original_name = Path(entry.output_filename).name
    stem = Path(original_name).stem or "PDF package"
    suffix = Path(original_name).suffix or ".pdf"
    timestamp = datetime.fromisoformat(entry.created_at).astimezone().strftime(
        "%Y-%m-%d %H-%M-%S"
    )
    return f"{stem} - {timestamp} - Package {entry.package_id}{suffix}"


def create_pdf_history_zip(
    entries: Iterable[PdfPackageHistoryEntry],
    *,
    database_path: Path | None = None,
) -> BinaryIO:
    output = SpooledTemporaryFile(max_size=8 * 1024 * 1024, mode="w+b")
    with zipfile.ZipFile(output, mode="w", compression=zipfile.ZIP_STORED) as bundle:
        for entry in entries:
            path = package_file_path(
                entry.archive_filename, database_path=database_path
            )
            if path is None or not path.is_file():
                raise FileNotFoundError(
                    f"The archived PDF for package {entry.package_id} is missing."
                )
            bundle.write(path, arcname=download_filename(entry))
    output.seek(0)
    return output
