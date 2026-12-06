from __future__ import annotations

from datetime import datetime
from pathlib import Path
import sqlite3
from typing import BinaryIO, Callable

import streamlit as st

from .storage import (
    PdfPackageHistoryEntry,
    create_pdf_history_zip,
    download_filename,
    load_pdf_history,
    package_file_path,
)


def _package_download_data(path: Path) -> Callable[[], bytes]:
    def read_package():
        with path.open("rb") as package_file:
            return package_file.read()

    return read_package


def _history_zip_download_data(
    entries: list[PdfPackageHistoryEntry],
) -> Callable[[], BinaryIO]:
    def create_zip():
        return create_pdf_history_zip(entries)

    return create_zip


@st.dialog("PDF package history", width="large")
def show_pdf_history() -> None:
    try:
        entries = load_pdf_history()
    except (OSError, sqlite3.Error) as error:
        st.error(f"Could not load the saved PDF history: {error}")
        return

    st.caption("Saved on this device. Download a previous package or get all saved packages as one ZIP.")
    if not entries:
        st.info("No completed PDF packages yet. Create a bookmarked PDF to start your history.")
        return

    archived_entries = []
    unavailable_entries = []
    try:
        for entry in entries:
            path = package_file_path(entry.archive_filename)
            if path and path.is_file():
                archived_entries.append((entry, path))
            else:
                unavailable_entries.append(entry)
    except ValueError as error:
        st.error(f"Could not read the saved PDF history: {error}")
        return

    if unavailable_entries:
        st.warning(
            f"{len(unavailable_entries)} older package(s) do not have an archived PDF copy."
        )
    if not archived_entries:
        st.info("There are no archived PDF files available to download.")
        return

    package_label = "package" if len(archived_entries) == 1 else "packages"
    st.download_button(
        f"Download all {len(archived_entries)} {package_label} as ZIP",
        data=_history_zip_download_data(
            [entry for entry, _ in archived_entries]
        ),
        file_name="PanelBoard PDF Packages.zip",
        mime="application/zip",
        key="download_all_history",
        on_click="ignore",
        type="primary",
        width="stretch",
    )
    for entry, path in archived_entries:
        with st.container(border=True):
            details, download = st.columns([4, 1])
            with details:
                created_at = datetime.fromisoformat(entry.created_at).astimezone()
                st.markdown(f"**{download_filename(entry)}**")
                st.caption(
                    f"{created_at:%Y-%m-%d %H:%M} · {entry.selected_count} selected · "
                    f"{entry.merged_count} merged · {entry.page_count} pages · "
                    f"{entry.bookmark_count} bookmarks · {entry.duplicate_count} duplicates · "
                    f"{entry.failed_count} failed"
                )
            with download:
                st.download_button(
                    "Download PDF",
                    data=_package_download_data(path),
                    file_name=download_filename(entry),
                    mime="application/pdf",
                    key=f"history_download_{entry.package_id}",
                    on_click="ignore",
                    width="stretch",
                )
