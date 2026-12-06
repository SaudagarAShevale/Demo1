from __future__ import annotations

from contextlib import closing
from pathlib import Path
import tempfile
import unittest

import sqlite3
import zipfile

from components.history.storage import (
    archive_pdf_package,
    attach_pdf_to_history,
    create_pdf_history_zip,
    download_filename,
    load_pdf_history,
    package_file_path,
    record_pdf_package,
)


class PdfPackageHistoryTests(unittest.TestCase):
    def test_existing_metadata_database_is_migrated_without_losing_entries(self):
        with tempfile.TemporaryDirectory() as folder:
            database_path = Path(folder) / "history.sqlite3"
            with closing(sqlite3.connect(database_path)) as connection:
                with connection:
                    connection.execute(
                        """
                        CREATE TABLE pdf_packages (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            created_at TEXT NOT NULL,
                            output_filename TEXT NOT NULL,
                            selected_count INTEGER NOT NULL,
                            merged_count INTEGER NOT NULL,
                            page_count INTEGER NOT NULL,
                            bookmark_count INTEGER NOT NULL,
                            duplicate_count INTEGER NOT NULL,
                            failed_count INTEGER NOT NULL,
                            issue_count INTEGER NOT NULL
                        )
                        """
                    )
                    connection.execute(
                        """
                        INSERT INTO pdf_packages (
                            created_at, output_filename, selected_count, merged_count,
                            page_count, bookmark_count, duplicate_count, failed_count,
                            issue_count
                        ) VALUES ('2026-12-05T00:00:00+00:00', 'prior.pdf', 2, 2, 3, 2, 0, 0, 0)
                        """
                    )

            entries = load_pdf_history(database_path=database_path)

        self.assertEqual(len(entries), 1)
        self.assertEqual(entries[0].output_filename, "prior.pdf")
        self.assertIsNone(entries[0].archive_filename)

    def test_package_totals_persist_and_load_newest_first(self):
        with tempfile.TemporaryDirectory() as folder:
            database_path = Path(folder) / "history.sqlite3"
            record_pdf_package(
                output_filename="Combined Trip Curves.pdf",
                selected_count=12,
                merged_count=10,
                page_count=84,
                bookmark_count=10,
                duplicate_count=2,
                failed_count=0,
                issue_count=0,
                database_path=database_path,
            )
            record_pdf_package(
                output_filename="Combined Trip Curves.pdf",
                selected_count=5,
                merged_count=4,
                page_count=31,
                bookmark_count=4,
                duplicate_count=0,
                failed_count=1,
                issue_count=1,
                database_path=database_path,
            )

            entries = load_pdf_history(database_path=database_path)

        self.assertEqual(len(entries), 2)
        self.assertEqual(entries[0].merged_count, 4)
        self.assertEqual(entries[0].failed_count, 1)
        self.assertEqual(entries[1].selected_count, 12)
        self.assertEqual(entries[1].page_count, 84)

    def test_archived_packages_are_individually_stored_and_included_in_zip(self):
        pdf_data = b"%PDF-1.7 package bytes"
        with tempfile.TemporaryDirectory() as folder:
            database_path = Path(folder) / "history.sqlite3"
            first = archive_pdf_package(
                pdf_data,
                output_filename="Combined Trip Curves.pdf",
                selected_count=2,
                merged_count=2,
                page_count=7,
                bookmark_count=2,
                duplicate_count=0,
                failed_count=0,
                issue_count=0,
                database_path=database_path,
            )
            second = archive_pdf_package(
                pdf_data,
                output_filename="Combined Trip Curves.pdf",
                selected_count=3,
                merged_count=2,
                page_count=9,
                bookmark_count=2,
                duplicate_count=1,
                failed_count=0,
                issue_count=0,
                database_path=database_path,
            )

            self.assertNotEqual(download_filename(first), download_filename(second))
            self.assertIn(f"Package {first.package_id}.pdf", download_filename(first))
            first_path = package_file_path(
                first.archive_filename, database_path=database_path
            )
            self.assertIsNotNone(first_path)
            self.assertEqual(first_path.read_bytes(), pdf_data)

            zipped = create_pdf_history_zip(
                [first, second], database_path=database_path
            )
            with zipfile.ZipFile(zipped) as archive:
                self.assertEqual(
                    set(archive.namelist()),
                    {download_filename(first), download_filename(second)},
                )
                self.assertEqual(
                    archive.read(download_filename(first)),
                    pdf_data,
                )

    def test_legacy_history_entry_can_be_attached_without_adding_a_duplicate(self):
        with tempfile.TemporaryDirectory() as folder:
            database_path = Path(folder) / "history.sqlite3"
            legacy = record_pdf_package(
                output_filename="Combined Trip Curves.pdf",
                selected_count=1,
                merged_count=1,
                page_count=4,
                bookmark_count=1,
                duplicate_count=0,
                failed_count=0,
                issue_count=0,
                database_path=database_path,
            )

            attached = attach_pdf_to_history(
                legacy.package_id,
                b"%PDF-1.7 prior package",
                database_path=database_path,
            )
            entries = load_pdf_history(database_path=database_path)

        self.assertEqual(attached.package_id, legacy.package_id)
        self.assertIsNotNone(attached.archive_filename)
        self.assertEqual(len(entries), 1)


if __name__ == "__main__":
    unittest.main()
