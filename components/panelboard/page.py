from __future__ import annotations

from hashlib import sha256
from pathlib import Path
import sqlite3
import zipfile

import pandas as pd
import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

from components.history.page import show_pdf_history
from components.history.storage import archive_pdf_package
from components.panelboard.excel_ops import (
    clear_summary_sheet,
    import_summary,
    read_summary_grid,
    refresh_database,
    remove_duplicates,
    schedule_sheet_names,
    update_summary_grid,
)
from components.panelboard.matching import read_match_results, run_matching
from components.panelboard.pdf_ops import merge_pdfs
from components.panelboard.progress import ProgressCallback


PDF_OUTPUT_FILENAME = "Combined Trip Curves.pdf"


def _show_error(error: Exception) -> None:
    st.error(f"Could not complete this action: {error}")


def _progress_tracker(label: str, container=st) -> ProgressCallback:
    progress_slot = container.empty()
    progress_slot.progress(0, text=f"{label} — 0%")
    previous = (0, label)

    def update(percent: int, message: str) -> None:
        nonlocal previous
        value = max(0, min(100, int(percent)))
        if (value, message) == previous:
            return
        if value == 100:
            progress_slot.success(f"✓ {message}")
        else:
            progress_slot.progress(value, text=f"{message} — {value}%")
        previous = (value, message)

    return update


def _current_workbook() -> tuple[bytes, str]:
    data = st.session_state.get("current_workbook")
    filename = st.session_state.get("current_filename")
    if not data or not filename:
        raise ValueError("Load the document-database workbook first.")
    return data, filename


def _store_workbook(
    data: bytes,
    filename: str,
    *,
    force: bool = False,
    source_path: str | None = None,
) -> None:
    fingerprint = sha256(data).hexdigest()
    st.session_state["database_lookup_data"] = data
    if source_path:
        st.session_state["database_source_path"] = source_path
        st.session_state["database_source_fingerprint"] = fingerprint
    else:
        st.session_state.pop("database_source_path", None)
        st.session_state.pop("database_source_fingerprint", None)
    if force or st.session_state.get("database_fingerprint") != fingerprint:
        st.session_state["database_fingerprint"] = fingerprint
        st.session_state["current_workbook"] = clear_summary_sheet(data, filename)
        st.session_state["current_filename"] = filename
        st.session_state.pop("last_pdf", None)
        st.success(f"Database loaded: {filename}")


def _match_result_row_style(row) -> list[str]:
    status = row.get("Match Status")
    if status in {"Matched", "Frame Instruction"}:
        style = "background-color: #dcfce7; color: #166534"
    elif status in {"Unmatched", "Frame Instruction Missing"}:
        style = "background-color: #fee2e2; color: #991b1b"
    else:
        style = "background-color: #fef3c7; color: #854d0e"
    return [style] * len(row)


def _summary_grid_row_style(row, status_columns: set[str]) -> list[str]:
    statuses = {
        str(row[column]).strip()
        for column in status_columns
        if str(row[column]).strip()
    }
    if statuses.intersection({"Matched", "Match Found", "Instruction Found"}):
        style = "background-color: #dcfce7; color: #166534"
    elif statuses.intersection(
        {"Unmatched", "No Match Found", "No Instruction Found", "Frame Instruction Missing"}
    ):
        style = "background-color: #fee2e2; color: #991b1b"
    elif "Curve Skipped" in statuses:
        style = "background-color: #fef3c7; color: #854d0e"
    else:
        style = ""
    return [style] * len(row)


def render_panelboard() -> None:
    hero_column, tools_column, history_column = st.columns([4, 1, 1])
    with hero_column:
        st.markdown(
            '<div class="hero"><h1>⚡ &nbsp;PanelBoard Auto Doc Fetch</h1>'
            "<p>Follow the steps from top to bottom</p></div>",
            unsafe_allow_html=True,
        )
    with tools_column:
        if st.button("🏠 Tools", key="back_to_tools", width="stretch"):
            st.session_state["active_tool"] = "home"
            st.rerun()
    with history_column:
        if st.button("🕘 History", key="open_history", width="stretch"):
            show_pdf_history()

    st.markdown(
        '<div class="step step-blue"><span>STEP 1</span> PREPARE DATA</div>',
        unsafe_allow_html=True,
    )
    refresh_clicked = st.button(
        "↻  Refresh database\nClean text and update links", key="refresh"
    )
    refresh_progress_slot = st.empty()

    st.markdown(
        '<div class="step step-blue"><span>INPUTS</span> Select the document database and schedule</div>',
        unsafe_allow_html=True,
    )
    with st.expander("Workbook inputs", expanded=True):
        database_col, schedule_col = st.columns(2)
        with database_col:
            database_source = st.radio(
                "Database source",
                ("Load from local path", "Choose a file manually"),
                horizontal=True,
                key="database_source",
            )
            if database_source == "Load from local path":
                database_path = st.text_input(
                    "Local path to document database workbook",
                    value=r"C:\Users\E0836602\OneDrive - Eaton\Documents\Sauda\Kaizen\Macro _ PDF Time Current Curves Database.xlsm",
                    help="Enter the workbook path or a folder containing .xlsx/.xlsm workbooks.",
                    key="database_path",
                )
                if (
                    not st.session_state.get("database_path_autoload_checked")
                    and not st.session_state.get("current_workbook")
                ):
                    st.session_state["database_path_autoload_checked"] = True
                    initial_path = Path(database_path).expanduser()
                    if initial_path.is_file() and initial_path.suffix.lower() in {".xlsx", ".xlsm"}:
                        try:
                            _store_workbook(
                                initial_path.read_bytes(),
                                initial_path.name,
                                force=True,
                                source_path=str(initial_path),
                            )
                        except (OSError, zipfile.BadZipFile, InvalidFileException) as error:
                            _show_error(error)
                if (
                    not st.session_state.get("database_source_path")
                    and st.session_state.get("current_filename") == Path(database_path).name
                    and Path(database_path).is_file()
                ):
                    try:
                        source_bytes = Path(database_path).read_bytes()
                        st.session_state["database_source_path"] = str(Path(database_path))
                        st.session_state["database_source_fingerprint"] = sha256(
                            source_bytes
                        ).hexdigest()
                        st.session_state["database_lookup_data"] = source_bytes
                    except OSError as error:
                        _show_error(error)
                if st.button("Load database from path", key="load_database_path"):
                    progress = _progress_tracker("Loading database workbook")
                    try:
                        progress(8, "Checking workbook path")
                        target = Path(database_path).expanduser()
                        if target.is_dir():
                            candidates = sorted(
                                file
                                for file in target.iterdir()
                                if file.is_file()
                                and file.suffix.lower() in {".xlsx", ".xlsm"}
                                and not file.name.startswith("~$")
                            )
                            if not candidates:
                                raise ValueError("No .xlsx or .xlsm workbook was found in that folder.")
                            st.session_state["database_path_candidates"] = [
                                str(file) for file in candidates
                            ]
                            if len(candidates) == 1:
                                progress(35, "Reading database workbook")
                                workbook_data = candidates[0].read_bytes()
                                progress(80, "Loading workbook into dashboard")
                                _store_workbook(
                                    workbook_data,
                                    candidates[0].name,
                                    force=True,
                                    source_path=str(candidates[0]),
                                )
                                progress(100, "Database workbook loaded")
                            else:
                                progress(100, "Choose a workbook from the list")
                                st.info("Several workbooks were found. Choose one below.")
                        else:
                            if target.suffix.lower() not in {".xlsx", ".xlsm"}:
                                raise ValueError("Select an .xlsx or .xlsm workbook.")
                            if not target.is_file():
                                raise FileNotFoundError(f"Workbook not found: {target}")
                            st.session_state.pop("database_path_candidates", None)
                            progress(35, "Reading database workbook")
                            workbook_data = target.read_bytes()
                            progress(80, "Loading workbook into dashboard")
                            _store_workbook(
                                workbook_data,
                                target.name,
                                force=True,
                                source_path=str(target),
                            )
                            progress(100, "Database workbook loaded")
                    except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
                        _show_error(error)

                candidates = st.session_state.get("database_path_candidates", [])
                if len(candidates) > 1:
                    selected_path = st.selectbox(
                        "Workbook found in folder",
                        candidates,
                        format_func=lambda value: Path(value).name,
                        key="database_path_selection",
                    )
                    if st.button("Load selected workbook", key="load_selected_database"):
                        progress = _progress_tracker("Loading database workbook")
                        try:
                            selected_file = Path(selected_path)
                            progress(20, "Validating selected workbook")
                            workbook_data = selected_file.read_bytes()
                            progress(75, "Loading workbook into dashboard")
                            _store_workbook(
                                workbook_data,
                                selected_file.name,
                                force=True,
                                source_path=str(selected_file),
                            )
                            st.session_state.pop("database_path_candidates", None)
                            progress(100, "Database workbook loaded")
                        except (OSError, zipfile.BadZipFile, InvalidFileException) as error:
                            _show_error(error)
            else:
                database_upload = st.file_uploader(
                    "Document database workbook (.xlsx / .xlsm)",
                    type=["xlsx", "xlsm"],
                    key="database_upload",
                )
                if database_upload:
                    _store_workbook(database_upload.getvalue(), database_upload.name)
        with schedule_col:
            schedule_upload = st.file_uploader(
                "Panel schedule workbook (.xlsx / .xlsm / .xls / .csv)",
                type=["xlsx", "xlsm", "csv"],
                key="schedule_upload",
            )
            st.caption("Upload the schedule workbook here whenever you import a new sheet.")
        schedule_sheet = None
        if schedule_upload:
            try:
                schedule_sheets = schedule_sheet_names(schedule_upload.getvalue(), schedule_upload.name)
                schedule_sheet = st.selectbox("Schedule sheet", schedule_sheets, key="schedule_sheet")
            except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
                _show_error(error)
        st.caption(
            "The panel schedule can be selected here each time you import. If the database "
            "already has a prepared Summary, you can skip schedule import."
        )
        if st.session_state.get("current_filename", "").lower().endswith(".xlsm"):
            st.warning(
                "Processing an .xlsm may remove unsupported Excel shapes or drawings "
                "from the downloaded copy. The source workbook is not modified."
            )


    if refresh_clicked:
        progress = _progress_tracker("Refreshing database", refresh_progress_slot)
        try:
            data, filename = _current_workbook()
            source_path = st.session_state.get("database_source_path")
            source_changed = False
            if source_path:
                source_file = Path(source_path)
                if not source_file.is_file():
                    raise FileNotFoundError(f"Database workbook not found: {source_file}")
                latest_data = source_file.read_bytes()
                latest_fingerprint = sha256(latest_data).hexdigest()
                source_changed = (
                    latest_fingerprint
                    != st.session_state.get("database_source_fingerprint")
                )
                refreshed, sheet_count, cell_count = refresh_database(
                    latest_data,
                    source_file.name,
                    progress_callback=progress,
                )
                st.session_state["current_filename"] = source_file.name
                st.session_state["database_fingerprint"] = latest_fingerprint
                st.session_state["database_source_fingerprint"] = latest_fingerprint
                st.session_state["database_lookup_data"] = latest_data
            else:
                refreshed, sheet_count, cell_count = refresh_database(
                    data,
                    filename,
                    progress_callback=progress,
                )
            refreshed = clear_summary_sheet(refreshed, filename)
            st.session_state["current_workbook"] = refreshed
            st.session_state.pop("last_pdf", None)
            st.success(
                f"Refreshed {sheet_count} sheets; updated {cell_count} cells/links. "
                "The previous Summary and match results were cleared."
            )
            if source_path:
                if source_changed:
                    st.info(
                        "New saved workbook changes were detected and loaded. "
                        "Upload and import the schedule again before matching."
                    )
                else:
                    st.info(
                        "Reloaded the database workbook from its saved path. No external "
                        "changes were detected; upload and import a schedule to continue."
                    )
            else:
                st.info(
                    "This database was manually uploaded, so Refresh can only process "
                    "the uploaded copy. Re-upload it to include external changes, then "
                    "import a schedule to continue."
                )
        except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
            _show_error(error)

    if st.button(
        "⇤  Import Sheet summary\nRead schedule and build Summary",
        key="import",
        disabled=not schedule_upload or not schedule_sheet,
    ):
        try:
            if not schedule_upload or not schedule_sheet:
                raise ValueError("Upload a schedule workbook and select its sheet.")
            progress = _progress_tracker("Importing schedule")
            data, filename = _current_workbook()
            result = import_summary(
                data,
                filename,
                schedule_upload.getvalue(),
                schedule_upload.name,
                schedule_sheet,
                progress_callback=progress,
            )
            st.session_state["current_workbook"] = result.data
            st.success(
                f"Summary created: {result.breaker_items} breaker items and "
                f"{result.device_items} meter/SPD rows."
            )
        except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
            _show_error(error)

    current_data = st.session_state.get("current_workbook")
    current_filename = st.session_state.get("current_filename", "")
    if current_data:
        try:
            summary_columns, summary_rows = read_summary_grid(current_data, current_filename)
        except ValueError:
            st.info("Import a schedule to create a Summary preview.")
        else:
            st.markdown("### Summary preview / edit")
            st.caption("Edit cells in the grid, then save your changes into the processed workbook.")
            editor_frame = pd.DataFrame(
                summary_rows, columns=summary_columns, dtype=object
            ).fillna("")
            status_columns: set[str] = set()
            for row_index, row in enumerate(summary_rows[:-1]):
                if str(row[0] or "").strip().casefold().startswith("sheet/column:"):
                    for column, header in zip(summary_columns, summary_rows[row_index + 1]):
                        if str(header or "").strip().casefold() in {"match found", "match status"}:
                            status_columns.add(column)
            styled_editor_frame = editor_frame.style.apply(
                lambda row: _summary_grid_row_style(row, status_columns),
                axis=1,
            )
            with st.form(key=f"summary_form_{sha256(current_data).hexdigest()}"):
                edited_frame = st.data_editor(
                    styled_editor_frame,
                    key=f"summary_editor_{sha256(current_data).hexdigest()}",
                    num_rows="fixed",
                    hide_index=True,
                    use_container_width=True,
                    height=420,
                )
                save_edits = st.form_submit_button("Save Summary edits")
            if save_edits:
                try:
                    progress = _progress_tracker("Saving Summary edits")
                    edited_rows = edited_frame.astype(object).where(
                        pd.notna(edited_frame), None
                    ).values.tolist()
                    updated_data, changed_cells = update_summary_grid(
                        current_data,
                        current_filename,
                        summary_rows,
                        edited_rows,
                        progress_callback=progress,
                    )
                    if changed_cells:
                        st.session_state["current_workbook"] = updated_data
                        st.success(f"Saved {changed_cells} edited Summary cell(s).")
                    else:
                        st.info("No Summary changes to save.")
                except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
                    _show_error(error)

            if st.button("▤  Remove Duplicate\nClean repeated breaker entries", key="dedupe"):
                try:
                    progress = _progress_tracker("Removing duplicate rows")
                    data, filename = _current_workbook()
                    cleaned, duplicate_count, sections = remove_duplicates(
                        data,
                        filename,
                        progress_callback=progress,
                    )
                    st.session_state["current_workbook"] = cleaned
                    st.success(
                        f"Processed {sections} breaker sections; removed {duplicate_count} duplicate rows."
                    )
                except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
                    _show_error(error)


    st.markdown(
        '<div class="step step-green"><span>STEP 2</span> MATCH INSTRUCTIONS &amp; TECH DATA (IL &amp; TD)</div>',
        unsafe_allow_html=True,
    )
    il_col, il_curve_col = st.columns(2)
    td_col, td_curve_col = st.columns(2)
    with il_col:
        if st.button(
            "▣  Run For IL\nMatch instruction leaflets only",
            key="run_il",
            width="stretch",
        ):
            try:
                progress = _progress_tracker("Matching IL instructions")
                data, filename = _current_workbook()
                result = run_matching(
                    data,
                    filename,
                    "IL",
                    skip_curves=True,
                    lookup_data=st.session_state.get("database_lookup_data"),
                    progress_callback=progress,
                )
                st.session_state["current_workbook"] = result.data
                st.success(f"IL instruction matching: {result.matched} matched, {result.unmatched} unmatched.")
                for warning in result.warnings:
                    st.warning(warning)
            except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
                _show_error(error)
    with il_curve_col:
        if st.button(
            "⌁  Run For IL With Curves\nInstructions + trip curves",
            key="run_il_curves",
            width="stretch",
        ):
            try:
                progress = _progress_tracker("Matching IL instructions and curves")
                data, filename = _current_workbook()
                result = run_matching(
                    data,
                    filename,
                    "IL",
                    lookup_data=st.session_state.get("database_lookup_data"),
                    progress_callback=progress,
                )
                st.session_state["current_workbook"] = result.data
                st.success(f"IL curve matching: {result.matched} matched, {result.unmatched} unmatched.")
                for warning in result.warnings:
                    st.warning(warning)
            except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
                _show_error(error)
    with td_col:
        if st.button(
            "▢  Run For TD\nMatch technical data only",
            key="run_td",
            width="stretch",
        ):
            try:
                progress = _progress_tracker("Matching TD technical data")
                data, filename = _current_workbook()
                result = run_matching(
                    data,
                    filename,
                    "TD",
                    skip_curves=True,
                    lookup_data=st.session_state.get("database_lookup_data"),
                    progress_callback=progress,
                )
                st.session_state["current_workbook"] = result.data
                st.success(f"TD technical-data matching: {result.matched} matched, {result.unmatched} unmatched.")
                for warning in result.warnings:
                    st.warning(warning)
            except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
                _show_error(error)
    with td_curve_col:
        if st.button(
            "⌁  Run For TD With Curves\nTechnical data + trip curves",
            key="run_td_curves",
            width="stretch",
        ):
            try:
                progress = _progress_tracker("Matching TD technical data and curves")
                data, filename = _current_workbook()
                result = run_matching(
                    data,
                    filename,
                    "TD",
                    lookup_data=st.session_state.get("database_lookup_data"),
                    progress_callback=progress,
                )
                st.session_state["current_workbook"] = result.data
                st.success(f"TD curve matching: {result.matched} matched, {result.unmatched} unmatched.")
                for warning in result.warnings:
                    st.warning(warning)
            except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
                _show_error(error)

    match_data = st.session_state.get("current_workbook")
    match_filename = st.session_state.get("current_filename", "")
    if match_data:
        st.markdown("### Match Results Preview")
        try:
            match_records = read_match_results(match_data, match_filename)
        except ValueError:
            st.info("Import a schedule and run matching to populate the results preview.")
        else:
            matched_records = [
                row for row in match_records
                if row.get("Match Status") in {"Matched", "Frame Instruction"}
            ]
            unmatched_records = [
                row for row in match_records
                if row.get("Match Status") in {"Unmatched", "Frame Instruction Missing"}
            ]
            skipped_records = [
                row for row in match_records if row.get("Match Status") == "Curve Skipped"
            ]
            metric_cols = st.columns(3)
            metric_cols[0].metric("Matched", len(matched_records))
            metric_cols[1].metric("Not matched", len(unmatched_records))
            metric_cols[2].metric("Skipped", len(skipped_records))

            matched_tab, unmatched_tab, skipped_tab = st.tabs(
                [
                    f"Matched ({len(matched_records)})",
                    f"Not matched ({len(unmatched_records)})",
                    f"Skipped ({len(skipped_records)})",
                ]
            )
            preview_columns = [
                "Schedule Column",
                "Catalog Number",
                "Frame Type",
                "Meter Number",
                "SPD Number",
                "Unclassified",
                "Number of Poles",
                "Trip Rating (A)",
                "Trip Unit Type",
                "Amps",
                "Match Status",
                "Matched Sheet",
                "Book mark Name",
                "Match Reason",
            ]
            for tab, records, empty_message in (
                (matched_tab, matched_records, "No matched records yet."),
                (unmatched_tab, unmatched_records, "No unmatched records."),
                (skipped_tab, skipped_records, "No skipped records."),
            ):
                with tab:
                    if records:
                        frame = pd.DataFrame(records)
                        columns = [column for column in preview_columns if column in frame.columns]
                        st.dataframe(
                            frame[columns].style.apply(_match_result_row_style, axis=1),
                            hide_index=True,
                            use_container_width=True,
                        )
                    else:
                        st.info(empty_message)


    st.markdown(
        '<div class="step step-orange"><span>STEP 3</span> CREATE FINAL PDF</div>',
        unsafe_allow_html=True,
    )
    with st.expander("Synced SharePoint PDF folder", expanded=False):
        local_pdf_root = st.text_input(
            "Local folder containing the synced PDFs",
            value=r"C:\Users\E0836602\OneDrive - Eaton\Customer Service & Technical Support - Others-TD - Breaker Curves Database for Kaizen",
            help="Use the local OneDrive-synced library folder. SharePoint URLs are resolved to matching files here before trying a network download.",
            key="local_pdf_root",
        )
    if st.button("↓  Zip PDF File\nDownload and merge selected documents into one bookmarked PDF", key="zip_pdf"):
        try:
            progress = _progress_tracker("Creating bookmarked PDF")
            data, filename = _current_workbook()
            result = merge_pdfs(
                data,
                filename,
                local_pdf_root=local_pdf_root,
                progress_callback=progress,
            )
            st.session_state["current_workbook"] = result.workbook_data
            st.session_state["last_pdf"] = result.pdf_data
            st.success(
                f"Merged {result.merged} unique documents; skipped {result.duplicates} duplicates; "
                f"added {result.divider_pages} divider page(s)."
            )
            for failure in result.failures:
                st.warning(failure)
            if result.pdf_data is not None:
                try:
                    archive_pdf_package(
                        result.pdf_data,
                        output_filename=PDF_OUTPUT_FILENAME,
                        selected_count=result.selected_count,
                        merged_count=result.merged,
                        page_count=result.page_count,
                        bookmark_count=result.merged,
                        duplicate_count=result.duplicates,
                        failed_count=max(
                            0,
                            result.selected_count - result.duplicates - result.merged,
                        ),
                        issue_count=len(result.failures),
                    )
                except (OSError, sqlite3.Error, ValueError) as error:
                    st.error(
                        f"The PDF was created, but its History entry could not be saved: {error}"
                    )
                else:
                    st.info("This PDF package has been added to History.")
            else:
                st.info("No PDF package was created, so no History entry was added.")
        except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
            _show_error(error)


    current_data = st.session_state.get("current_workbook")
    current_filename = st.session_state.get("current_filename", "PanelBoard-Processed.xlsx")
    if current_data:
        stem, _, suffix = current_filename.rpartition(".")
        output_filename = f"{stem or 'PanelBoard'}-Processed.{suffix or 'xlsx'}"
        st.download_button(
            "⬇  Download processed workbook",
            data=current_data,
            file_name=output_filename,
            mime="application/vnd.ms-excel.sheet.macroEnabled.12" if suffix.casefold() == "xlsm" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_workbook",
        )
    if st.session_state.get("last_pdf"):
        st.download_button(
            "⬇  Download combined bookmarked PDF",
            data=st.session_state["last_pdf"],
            file_name=PDF_OUTPUT_FILENAME,
            mime="application/pdf",
            key="download_pdf",
            type="primary",
            width="stretch",
        )

    footer_text, footer_about = st.columns([3, 2])
    with footer_text:
        st.markdown(
            '<div class="app-footer"><strong>PanelBoard Auto Doc Fetch</strong>'
            " &nbsp;·&nbsp; Document matching and bookmarked PDF export</div>",
            unsafe_allow_html=True,
        )
    with footer_about:
        with st.popover("ⓘ About this tool"):
            st.markdown("### PanelBoard Auto Doc Fetch")
            st.caption("Macro _ PDF Time Current Curves Database")
            st.markdown("Created by **Saudagar A. Shevale**")
            st.caption("Document matching, Summary editing, and bookmarked PDF export.")
