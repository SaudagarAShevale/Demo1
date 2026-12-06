from __future__ import annotations

from collections import OrderedDict
import csv
from copy import copy
from dataclasses import dataclass
from io import BytesIO
import re
from typing import Any, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.worksheet import Worksheet

from .progress import ProgressCallback, report_progress


HEADER_FILL = PatternFill("solid", fgColor="005493")
WHITE_BOLD = Font(color="FFFFFF", bold=True)
TITLE_FONT = Font(color="005493", bold=True, size=12)
SKIP_SHEETS = {
    "summary",
    "refresh data",
    "refresh report",
    "removed duplicates",
    "button",
    "hv_data",
}


@dataclass(frozen=True)
class SummaryResult:
    data: bytes
    workbook_name: str
    sections_written: int
    breaker_items: int
    device_items: int


def load_excel(data: bytes, filename: str, *, data_only: bool = False):
    extension = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""
    if extension in {"xls", "xlsb"}:
        raise ValueError("Legacy .xls/.xlsb files are not supported; save the schedule as .xlsx or .csv.")
    keep_vba = filename.lower().endswith(".xlsm")
    return load_workbook(
        BytesIO(data),
        data_only=data_only,
        keep_links=True,
        keep_vba=keep_vba,
    )


def load_schedule(data: bytes, filename: str):
    if filename.lower().endswith(".csv"):
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = data.decode("cp1252")
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "CSV"
        for row in csv.reader(text.splitlines()):
            worksheet.append(row)
        return workbook
    return load_excel(data, filename, data_only=True)


def schedule_sheet_names(data: bytes, filename: str) -> list[str]:
    workbook = load_schedule(data, filename)
    return workbook.sheetnames


def save_excel(workbook, filename: str) -> bytes:
    stream = BytesIO()
    workbook.save(stream)
    return stream.getvalue()


def clear_summary_sheet(data: bytes, filename: str) -> bytes:
    workbook = load_excel(data, filename)
    if "Summary" not in workbook.sheetnames:
        return data

    del workbook["Summary"]
    if not any(sheet.sheet_state == "visible" for sheet in workbook.worksheets):
        workbook.create_sheet()
    return save_excel(workbook, filename)


def read_summary_grid(data: bytes, filename: str) -> tuple[list[str], list[list[Any]]]:
    workbook = load_excel(data, filename, data_only=True)
    if "Summary" not in workbook.sheetnames:
        raise ValueError("Summary sheet not found. Import a schedule first.")
    worksheet = workbook["Summary"]
    columns = [
        worksheet.cell(1, column).column_letter
        for column in range(1, worksheet.max_column + 1)
    ]
    rows = [
        [worksheet.cell(row, column).value for column in range(1, worksheet.max_column + 1)]
        for row in range(1, worksheet.max_row + 1)
    ]
    return columns, rows


def update_summary_grid(
    data: bytes,
    filename: str,
    original_rows: list[list[Any]],
    edited_rows: list[list[Any]],
    *,
    progress_callback: ProgressCallback | None = None,
) -> tuple[bytes, int]:
    report_progress(progress_callback, 0, "Preparing Summary edits")
    if len(original_rows) != len(edited_rows) or any(
        len(original) != len(edited)
        for original, edited in zip(original_rows, edited_rows)
    ):
        raise ValueError("The edited Summary grid dimensions do not match the workbook.")

    workbook = load_excel(data, filename)
    report_progress(progress_callback, 8, "Workbook loaded")
    if "Summary" not in workbook.sheetnames:
        raise ValueError("Summary sheet not found. Import a schedule first.")
    worksheet = workbook["Summary"]
    changed = 0
    total_rows = max(1, len(original_rows))
    for row_index, (original, edited) in enumerate(
        zip(original_rows, edited_rows), start=1
    ):
        for column_index, (old_value, new_value) in enumerate(
            zip(original, edited), start=1
        ):
            if old_value is None and new_value in (None, ""):
                continue
            if old_value == new_value:
                continue
            cell = worksheet.cell(row_index, column_index)
            cell.value = None if new_value == "" else new_value
            cell.hyperlink = (
                new_value
                if isinstance(new_value, str)
                and new_value.lower().startswith(("http://", "https://"))
                else None
            )
            changed += 1
        report_progress(
            progress_callback,
            8 + int(82 * row_index / total_rows),
            "Applying Summary edits",
        )
    if changed:
        report_progress(progress_callback, 94, "Saving processed workbook")
        updated_data = save_excel(workbook, filename)
        report_progress(progress_callback, 100, "Summary edits complete")
        return updated_data, changed
    report_progress(progress_callback, 100, "No Summary changes to save")
    return data, 0


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\xa0", " ").replace("\t", " ")
    return re.sub(r"\s+", " ", text).strip()


def normalize_header(value: Any) -> str:
    return clean_text(value).upper()


def find_header_col(
    worksheet: Worksheet, row: int, aliases: Iterable[str]
) -> int | None:
    alias_set = {normalize_header(alias) for alias in aliases}
    for col in range(1, worksheet.max_column + 1):
        if normalize_header(worksheet.cell(row, col).value) in alias_set:
            return col
    return None


def find_header_row(
    worksheet: Worksheet,
    required_groups: Iterable[Iterable[str]],
    *,
    max_rows: int = 20,
) -> int | None:
    for row in range(1, min(max_rows, worksheet.max_row) + 1):
        if all(find_header_col(worksheet, row, group) for group in required_groups):
            return row
    return None


def link_address(cell) -> str:
    hyperlink = getattr(cell, "hyperlink", None)
    if hyperlink and hyperlink.target:
        return str(hyperlink.target).strip()
    value = clean_text(cell.value)
    formula = re.match(r'^=HYPERLINK\(\s*"([^"]+)"', value, re.IGNORECASE)
    if formula:
        return formula.group(1).strip()
    match = re.search(r"https?://[^\s\"<>]+", value, re.IGNORECASE)
    if match:
        return match.group(0).rstrip(".,;)")
    return value


def _preserve_summary_sheet(source_data: bytes, filename: str, workbook) -> None:
    source_workbook = load_excel(source_data, filename)
    if "Summary" not in source_workbook.sheetnames:
        return
    source = source_workbook["Summary"]
    insert_at = min(source_workbook.index(source), len(workbook.worksheets))
    if "Summary" in workbook.sheetnames:
        old_index = workbook.index(workbook["Summary"])
        del workbook["Summary"]
        insert_at = min(old_index, len(workbook.worksheets))
    target = workbook.create_sheet("Summary", insert_at)
    target.sheet_view.showGridLines = source.sheet_view.showGridLines
    target.freeze_panes = source.freeze_panes
    target.sheet_state = source.sheet_state
    target.auto_filter.ref = source.auto_filter.ref
    for row in source.iter_rows():
        for original in row:
            cell = target.cell(original.row, original.column, original.value)
            if original.has_style:
                cell._style = copy(original._style)
            if original.hyperlink:
                cell._hyperlink = copy(original.hyperlink)
            if original.comment:
                cell.comment = copy(original.comment)
    for key, dimension in source.column_dimensions.items():
        target.column_dimensions[key].width = dimension.width
        target.column_dimensions[key].hidden = dimension.hidden
    for key, dimension in source.row_dimensions.items():
        target.row_dimensions[key].height = dimension.height
        target.row_dimensions[key].hidden = dimension.hidden
    for merged_range in source.merged_cells.ranges:
        target.merge_cells(str(merged_range))


def refresh_database(
    data: bytes,
    filename: str,
    *,
    preserve_summary_data: bytes | None = None,
    progress_callback: ProgressCallback | None = None,
) -> tuple[bytes, int, int]:
    report_progress(progress_callback, 0, "Loading database workbook")
    workbook = load_excel(data, filename)
    report_progress(progress_callback, 5, "Database workbook loaded")
    if preserve_summary_data is not None:
        _preserve_summary_sheet(preserve_summary_data, filename, workbook)
    cells_updated = 0
    range_frames: dict[str, str] = {}
    refresh_sheets: list[tuple[Worksheet, int]] = []

    for index, worksheet in enumerate(workbook.worksheets, start=1):
        compact_name = re.sub(r"[\s_-]+", "", worksheet.title).casefold()
        header_row = None
        if worksheet.title.casefold().strip() not in SKIP_SHEETS and "import" not in compact_name:
            header_row = find_header_row(
                worksheet,
                (("Book mark Name", "Bookmark Name", "Frame Type"),),
            )
        if header_row is not None:
            refresh_sheets.append((worksheet, header_row))
        total_sheets = max(1, len(workbook.worksheets))
        report_progress(
            progress_callback,
            5 + int(7 * index / total_sheets),
            "Scanning database sheets",
        )

    total_rows = sum(
        max(0, worksheet.max_row - header_row)
        for worksheet, header_row in refresh_sheets
    )
    completed_rows = 0
    for worksheet, header_row in refresh_sheets:
        frame_col = find_header_col(worksheet, header_row, ("Frame Type",))
        rating_col = find_header_col(
            worksheet,
            header_row,
            ("Trip Rating (A)", "Ampere Rating", "Amp Rating", "Rating"),
        )
        amps_col = find_header_col(worksheet, header_row, ("Amps", "Amp", "Ampere"))
        link_cols = {
            col
            for col in range(1, worksheet.max_column + 1)
            if any(
                marker in normalize_header(worksheet.cell(header_row, col).value)
                for marker in ("FOLDER", "PATH", "LINK")
            )
            or normalize_header(worksheet.cell(header_row, col).value) == "PDF"
        }

        for row in range(header_row + 1, worksheet.max_row + 1):
            for col in range(1, worksheet.max_column + 1):
                cell = worksheet.cell(row, col)
                if cell.data_type == "f" or not isinstance(cell.value, str):
                    continue
                old_value = cell.value
                text = old_value.replace("\xa0", " ").replace("\t", " ")
                if col == frame_col:
                    text = re.sub(r"[\r\n]+", ";", text)
                    text = re.sub(r"\s*;\s*", ";", text)
                    text = re.sub(r";{2,}", ";", text)
                else:
                    text = re.sub(r"[\r\n]+", " ", text)
                if col in (rating_col, amps_col):
                    text = text.replace("\u2013", "-").replace("\u2014", "-")
                text = re.sub(r" {2,}", " ", text).strip()
                if text != old_value:
                    cell.value = text
                    cells_updated += 1

                if col in link_cols:
                    target = link_address(cell)
                    if target.lower().startswith(("http://", "https://")):
                        if not cell.hyperlink or cell.hyperlink.target != target:
                            cell.hyperlink = target
                            cells_updated += 1

            if frame_col and (rating_col or amps_col):
                rating = clean_text(
                    worksheet.cell(row, rating_col).value if rating_col else ""
                )
                if not rating or rating == "-":
                    rating = clean_text(
                        worksheet.cell(row, amps_col).value if amps_col else ""
                    )
                if is_rating_range(rating):
                    for token in frame_tokens(
                        worksheet.cell(row, frame_col).value
                    ):
                        range_frames.setdefault(token, worksheet.title)
            completed_rows += 1
            row_progress = (
                int(70 * completed_rows / total_rows)
                if total_rows
                else 70
            )
            report_progress(
                progress_callback,
                12 + row_progress,
                "Cleaning database rows and links",
            )

    report_progress(progress_callback, 85, "Building the refresh index")
    data_sheet = next(
        (
            sheet
            for sheet in workbook.worksheets
            if clean_text(sheet.title).casefold() == "refresh data"
        ),
        None,
    )
    if data_sheet is None:
        data_sheet = workbook.create_sheet("Refresh Data")
    data_sheet.delete_rows(1, data_sheet.max_row)
    data_sheet["A1"] = "Range Frame Tokens"
    data_sheet["B1"] = "Sheet"
    data_sheet["D1"] = "Last Refresh"
    from datetime import datetime

    data_sheet["D2"] = datetime.now()
    for row, (token, sheet_name) in enumerate(sorted(range_frames.items()), start=2):
        data_sheet.cell(row, 1, token)
        data_sheet.cell(row, 2, sheet_name)
    data_sheet.sheet_state = "hidden"

    workbook.calculation.calcMode = "auto"
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    report_progress(progress_callback, 95, "Saving refreshed workbook")
    updated_data = save_excel(workbook, filename)
    report_progress(progress_callback, 100, "Database refresh complete")
    return updated_data, len(refresh_sheets), cells_updated


def is_rating_range(value: Any) -> bool:
    text = clean_text(value).upper()
    text = text.replace("AMPS", "").replace("AMP", "").replace("A", "")
    text = text.replace("\u2013", "-").replace("\u2014", "-").replace(" ", "")
    match = re.fullmatch(r"(\d+(?:\.\d+)?)-(\d+(?:\.\d+)?)", text)
    return bool(match and float(match.group(1)) < float(match.group(2)))


def frame_tokens(value: Any) -> list[str]:
    text = clean_text(value).upper().replace("FRAME", "")
    tokens: list[str] = []
    for part in re.split(r"[,/\\&;]", text):
        candidates = [part, *re.split(r"[-\s]+", part)]
        for candidate in candidates:
            token = re.sub(r"[^A-Z0-9]", "", candidate)
            if token and token not in tokens:
                tokens.append(token)
    return tokens


def _add_distinct(existing: str, new_value: Any) -> str:
    value = clean_text(new_value)
    if not value:
        return existing
    if not existing:
        return value
    if any(part.strip().casefold() == value.casefold() for part in existing.split(" / ")):
        return existing
    return f"{existing} / {value}"


def _split_entries(text: str) -> list[str]:
    text = re.sub(r"[\r\n]+", ";", text)
    text = re.sub(r"\bQty\b", ";Qty", text, flags=re.IGNORECASE)
    return [part.strip() for part in text.split(";") if part.strip()]


def parse_breaker(value: Any) -> list[str] | None:
    text = clean_text(value)
    if not text:
        return None
    qty = re.match(r"^Qty\.?\s*[:=\-]?\s*(\d+)\s*[xX]?\s*[:=\-]?\s*(.*)$", text, re.I)
    if qty:
        text = qty.group(2)
    parts = [clean_text(part) for part in text.split(",")]
    catalog = parts[0] if parts else ""
    if not catalog:
        return None
    frame = poles = trip = trip_unit = amps = kaic = ""
    trip_unit_pattern = re.compile(
        r"^(TMTU|TMT|TM|ETU|MCP|LS|LSI|LSIG|LSG|LI|LIG|ALSI)$|"
        r"PXR|DIGITRIP|ELECTRONIC|THERMAL|MAGNETIC",
        re.I,
    )
    for part in parts[1:]:
        token = clean_text(part)
        if not token:
            continue
        if re.fullmatch(r"\d+(?:\.\d+)?\s*k\s*A\s*(I\s*C)?", token, re.I):
            kaic = _add_distinct(kaic, token)
        elif re.fullmatch(r"\d\s*-?\s*(P|POLE|POLES)", token, re.I):
            poles = poles or re.search(r"\d", token).group(0)
        elif re.fullmatch(r"\d+(?:\.\d+)?\s*(A|AMP|AMPS)?", token, re.I):
            if not trip:
                trip = token
            elif not amps:
                amps = token
        elif re.match(r"^Frame\b", token, re.I):
            frame = frame or token
        elif trip_unit_pattern.search(token):
            trip_unit = _add_distinct(trip_unit, token)
        elif re.fullmatch(r"[A-Za-z]+(?:-[A-Za-z]+)*", token):
            frame = frame or token
    return [catalog, frame, poles, trip, trip_unit, amps, kaic]


def _guess_device_kind(value: str) -> str:
    upper = value.upper()
    if "SPD" in upper or "SURGE" in upper or re.match(
        r"^(CVX|CPS|SPC|SP1|SP2|PSPD|EGSPD)", upper
    ):
        return "S"
    if "METER" in upper or re.match(r"^(PXM|IQ|PM|EMH|PQ|MTR)", upper):
        return "M"
    return ""


def _strip_device_label(value: str) -> tuple[str, str]:
    text = re.sub(r"^\s*Qty\.?\s*[:=\-]?\s*\d+\s*[:=\-]?\s*", "", value, flags=re.I)
    kind = ""
    meter = re.match(r"^\s*(Power\s+)?Meter(\s*(Number|No\.?|#))?\s*[:=\-]\s*", text, re.I)
    if meter:
        kind = "M"
        text = text[meter.end() :]
    spd = re.match(
        r"^\s*(SPD|Surge(\s+Protective\s+Device)?)(\s*(Number|No\.?|#))?\s*[:=\-]\s*",
        text,
        re.I,
    )
    if spd:
        kind = "S"
        text = text[spd.end() :]
    return clean_text(text), kind


def _write_section(worksheet: Worksheet, start_row: int, column_letter: str,
                   headers: list[str], rows: list[list[Any]]) -> int:
    worksheet.cell(start_row, 1, f"Sheet/Column: {column_letter}").font = TITLE_FONT
    header_row = start_row + 1
    for col, value in enumerate(headers, start=1):
        cell = worksheet.cell(header_row, col, value)
        cell.fill = HEADER_FILL
        cell.font = WHITE_BOLD
        cell.alignment = Alignment(vertical="center")
    data_row = header_row + 1
    if not rows:
        worksheet.cell(data_row, 1, "No breaker data found" if column_letter in "EFG" else "No Meter/SPD data found")
        return data_row + 1
    for row_offset, values in enumerate(rows):
        for col, value in enumerate(values, start=1):
            worksheet.cell(data_row + row_offset, col, value)
    return data_row + len(rows)


def import_summary(
    database_data: bytes,
    database_filename: str,
    schedule_data: bytes,
    schedule_filename: str,
    sheet_name: str,
    *,
    progress_callback: ProgressCallback | None = None,
) -> SummaryResult:
    report_progress(progress_callback, 0, "Loading workbooks")
    workbook = load_excel(database_data, database_filename)
    schedule_book = load_schedule(schedule_data, schedule_filename)
    report_progress(progress_callback, 8, "Workbooks loaded")
    if sheet_name not in schedule_book.sheetnames:
        raise ValueError(f"Schedule sheet {sheet_name!r} does not exist.")
    source = schedule_book[sheet_name]
    header_row = 1
    for row in range(1, min(20, source.max_row) + 1):
        if clean_text(source.cell(row, 1).value).casefold() == "item no" or "main breaker" in clean_text(source.cell(row, 5).value).casefold():
            header_row = row
            break
    last_row = max(
        (source.cell(row, col).row for col in (5, 6, 7, 9, 10)
         for row in range(source.max_row, header_row, -1)
         if source.cell(row, col).value not in (None, "")),
        default=header_row,
    )
    if last_row <= header_row:
        raise ValueError(f"No schedule data found below row {header_row} in {sheet_name!r}.")

    total_rows = max(1, last_row - header_row) * 5
    processed_rows = 0

    breaker_sections: list[tuple[str, list[list[str]]]] = []
    for col, letter in ((5, "E"), (6, "F"), (7, "G")):
        grouped: OrderedDict[str, list[str]] = OrderedDict()
        for row in range(header_row + 1, last_row + 1):
            for entry in _split_entries(clean_text(source.cell(row, col).value)):
                record = parse_breaker(entry)
                if not record:
                    continue
                key = f"{record[0].casefold()}|{record[4].casefold()}"
                if key not in grouped:
                    grouped[key] = [record[0], "", "", "", "", "", ""]
                for index in range(1, 7):
                    grouped[key][index] = _add_distinct(grouped[key][index], record[index])
            processed_rows += 1
            report_progress(
                progress_callback,
                8 + int(70 * processed_rows / total_rows),
                "Reading breaker schedule rows",
            )
        breaker_sections.append(
            (letter, [values[:6] for values in grouped.values()])
        )

    device_sections: list[tuple[str, list[list[str]]]] = []
    for col, letter in ((9, "I"), (10, "J")):
        meters: OrderedDict[str, str] = OrderedDict()
        spds: OrderedDict[str, str] = OrderedDict()
        unclassified: OrderedDict[str, str] = OrderedDict()
        for row in range(header_row + 1, last_row + 1):
            text = clean_text(source.cell(row, col).value)
            for part in re.split(r"[;\r\n]+", text):
                value, kind = _strip_device_label(part)
                if not value:
                    continue
                kind = kind or _guess_device_kind(value)
                destination = meters if kind == "M" else spds if kind == "S" else unclassified
                destination.setdefault(value.casefold(), value)
            processed_rows += 1
            report_progress(
                progress_callback,
                8 + int(70 * processed_rows / total_rows),
                "Reading meter and SPD rows",
            )
        count = max(len(meters), len(spds), len(unclassified))
        headers = ["Meter Number", "SPD Number"]
        if unclassified:
            headers.append("Unclassified (check)")
        rows: list[list[str]] = []
        meter_values, spd_values, unc_values = list(meters.values()), list(spds.values()), list(unclassified.values())
        for index in range(count):
            rows.append([
                meter_values[index] if index < len(meter_values) else "",
                spd_values[index] if index < len(spd_values) else "",
                *([unc_values[index] if index < len(unc_values) else ""] if unclassified else []),
            ])
        device_sections.append((letter, rows))

    if "Summary" in workbook.sheetnames:
        del workbook["Summary"]
    summary = workbook.create_sheet("Summary")
    summary.sheet_view.showGridLines = False
    report_progress(progress_callback, 82, "Building the Summary sheet")
    row_index = 1
    for letter, rows in breaker_sections:
        row_index = _write_section(
            summary,
            row_index,
            letter,
            ["Catalog Number", "Frame Type", "Number of Poles", "Trip Rating (A)", "Trip Unit Type", "Amps"],
            rows,
        )
        row_index += 1
    for letter, rows in device_sections:
        headers = ["Meter Number", "SPD Number"]
        if rows and len(rows[0]) > 2:
            headers.append("Unclassified (check)")
        row_index = _write_section(summary, row_index, letter, headers, rows)
        row_index += 1
    for column in range(1, summary.max_column + 1):
        max_width = max(
            (len(clean_text(summary.cell(row, column).value)) for row in range(1, summary.max_row + 1)),
            default=10,
        )
        summary.column_dimensions[summary.cell(1, column).column_letter].width = min(max_width + 2, 48)
    report_progress(progress_callback, 95, "Saving imported Summary")
    result_data = save_excel(workbook, database_filename)
    report_progress(progress_callback, 100, "Schedule import complete")
    return SummaryResult(
        data=result_data,
        workbook_name=database_filename,
        sections_written=5,
        breaker_items=sum(len(rows) for _, rows in breaker_sections),
        device_items=sum(len(rows) for _, rows in device_sections),
    )


def _summary_sections(worksheet: Worksheet) -> list[tuple[str, int, int]]:
    sections: list[tuple[str, int, int]] = []
    for row in range(1, worksheet.max_row + 1):
        value = clean_text(worksheet.cell(row, 1).value)
        match = re.match(r"^Sheet/Column:\s*(\w+)$", value, re.I)
        if not match:
            continue
        end = row + 1
        while end + 1 <= worksheet.max_row:
            next_value = clean_text(worksheet.cell(end + 1, 1).value)
            if not next_value or next_value.casefold().startswith("sheet/column:"):
                break
            end += 1
        sections.append((match.group(1).upper(), row + 1, end))
    return sections


def remove_duplicates(
    data: bytes,
    filename: str,
    *,
    progress_callback: ProgressCallback | None = None,
) -> tuple[bytes, int, int]:
    report_progress(progress_callback, 0, "Loading Summary")
    workbook = load_excel(data, filename)
    report_progress(progress_callback, 8, "Summary loaded")
    if "Summary" not in workbook.sheetnames:
        raise ValueError("Summary sheet not found. Import the schedule first.")
    worksheet = workbook["Summary"]
    sections = [section for section in _summary_sections(worksheet) if section[0] in {"E", "F", "G"}]
    if not sections:
        raise ValueError("No breaker sections for columns E, F, or G were found.")

    seen: dict[tuple[str, ...], str] = {}
    delete_rows: list[int] = []
    all_duplicate_rows: dict[int, int] = {}
    duplicates = 0
    valid_sections = [
        section
        for section in sections
        if normalize_header(worksheet.cell(section[1], 1).value) == "CATALOG NUMBER"
    ]
    total_scan_rows = sum(
        max(0, end_row - header_row)
        for _, header_row, end_row in valid_sections
    )
    scanned_rows = 0
    processed_sections: list[tuple[str, int, int, int, list[int]]] = []
    total_shift_rows = sum(
        end_row - header_row + 1
        for _, header_row, end_row in valid_sections
    )
    shifted_rows = 0
    for letter, header_row, end_row in sections:
        first_header = normalize_header(worksheet.cell(header_row, 1).value)
        if first_header != "CATALOG NUMBER":
            continue
        kept_here = 0
        section_duplicates: list[int] = []
        for row in range(header_row + 1, end_row + 1):
            scanned_rows += 1
            report_progress(
                progress_callback,
                10 + int(40 * scanned_rows / max(1, total_scan_rows)),
                "Checking breaker rows for duplicates",
            )
            first = clean_text(worksheet.cell(row, 1).value)
            if first.casefold() in {"no breaker data found", "all items already listed above"}:
                continue
            key = tuple(clean_text(worksheet.cell(row, col).value).upper() for col in range(2, 7))
            if not any(key):
                continue
            if key in seen:
                duplicates += 1
                section_duplicates.append(row)
            else:
                seen[key] = letter
                kept_here += 1
        processed_sections.append(
            (letter, header_row, end_row, kept_here, section_duplicates)
        )

    report_progress(progress_callback, 50, "Cleaning duplicate columns")
    for letter, header_row, end_row, kept_here, section_duplicates in processed_sections:
        for row in range(header_row, end_row + 1):
            for col in range(1, worksheet.max_column):
                worksheet.cell(row, col).value = worksheet.cell(row, col + 1).value
                worksheet.cell(row, col).hyperlink = worksheet.cell(row, col + 1).hyperlink
            worksheet.cell(row, worksheet.max_column).value = None
            worksheet.cell(row, worksheet.max_column).hyperlink = None
            shifted_rows += 1
            report_progress(
                progress_callback,
                50 + int(32 * shifted_rows / max(1, total_shift_rows)),
                "Cleaning duplicate columns",
            )
        if section_duplicates and kept_here == 0:
            all_duplicate_rows[section_duplicates[0]] = end_row
            delete_rows.extend(section_duplicates[1:])
        else:
            delete_rows.extend(section_duplicates)

    for row, end_row in all_duplicate_rows.items():
        for col in range(1, worksheet.max_column + 1):
            worksheet.cell(row, col).value = None
            worksheet.cell(row, col).hyperlink = None
        worksheet.cell(row, 1, "All items already listed above")
        worksheet.cell(row, 1).font = Font(italic=True, color="808080")
    total_deletions = max(1, len(delete_rows))
    for index, row in enumerate(sorted(delete_rows, reverse=True), start=1):
        worksheet.delete_rows(row)
        report_progress(
            progress_callback,
            83 + int(7 * index / total_deletions),
            "Removing duplicate rows",
        )
    report_progress(progress_callback, 92, "Saving cleaned workbook")
    cleaned_data = save_excel(workbook, filename)
    report_progress(progress_callback, 100, "Duplicate cleanup complete")
    return cleaned_data, duplicates, len(sections)
