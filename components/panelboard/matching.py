from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
import re
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

from .excel_ops import (
    find_header_col,
    find_header_row,
    frame_tokens,
    link_address,
    load_excel,
    normalize_header,
    save_excel,
)
from .progress import ProgressCallback, report_progress


OUTPUT_HEADERS = (
    "Match Status",
    "Match Found",
    "Matched Sheet",
    "Frame Match",
    "Book mark Name",
    "Curve Destination Folder",
    "Match Reason",
)
MATCH_FILL = PatternFill("solid", fgColor="E2F0D9")
MISS_FILL = PatternFill("solid", fgColor="FCE4D6")
PXR_KEY = "PXR Trip Unit"


@dataclass(frozen=True)
class Section:
    letter: str
    title_row: int
    header_row: int
    end_row: int
    kind: str


@dataclass(frozen=True)
class Curve:
    sheet: str
    frame: str
    poles: str
    trip: str
    trip_rating: str
    amps: str
    bookmark: str
    link: str


@dataclass(frozen=True)
class Document:
    sheet: str
    frame: str
    bookmark: str
    link: str
    row: int


@dataclass(frozen=True)
class MatchResult:
    data: bytes
    matched: int
    unmatched: int
    skipped: int
    warnings: tuple[str, ...]


def _text(value: Any) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\xa0", " ")).strip()


def _find_summary_sections(worksheet) -> list[Section]:
    sections: list[Section] = []
    for row in range(1, worksheet.max_row + 1):
        title = _text(worksheet.cell(row, 1).value)
        match = re.fullmatch(r"Sheet/Column:\s*(\w+)", title, re.I)
        if not match:
            continue
        header_row = row + 1
        frame_col = find_header_col(worksheet, header_row, ("Frame Type",))
        meter_col = find_header_col(worksheet, header_row, ("Meter Number",))
        spd_col = find_header_col(worksheet, header_row, ("SPD Number",))
        kind = "B" if frame_col else "M" if meter_col or spd_col else ""
        if not kind:
            continue
        end_row = header_row + 1
        while end_row <= worksheet.max_row:
            first = _text(worksheet.cell(end_row, 1).value)
            row_has_values = any(_text(cell.value) for cell in worksheet[end_row])
            if first.casefold().startswith("sheet/column:") or not row_has_values:
                break
            end_row += 1
        sections.append(
            Section(match.group(1).upper(), row, header_row, end_row - 1, kind)
        )
    return sections


def read_match_results(data: bytes, filename: str) -> list[dict[str, Any]]:
    workbook = load_excel(data, filename, data_only=True)
    if "Summary" not in workbook.sheetnames:
        raise ValueError("Summary sheet not found. Import a schedule first.")
    worksheet = workbook["Summary"]
    fields = (
        ("Catalog Number", ("Catalog Number",)),
        ("Meter Number", ("Meter Number",)),
        ("SPD Number", ("SPD Number",)),
        ("Unclassified", ("Unclassified (check)", "Unclassified")),
        ("Frame Type", ("Frame Type",)),
        ("Number of Poles", ("Number of Poles", "No of poles", "Poles")),
        ("Trip Rating (A)", ("Trip Rating (A)", "Ampere Rating", "Amp Rating", "Rating")),
        ("Trip Unit Type", ("Trip Unit Type", "Type or trip unit", "Trip Unit", "Trip Type")),
        ("Amps", ("Amps", "Amp", "Ampere")),
        ("Match Status", ("Match Status",)),
        ("Match Found", ("Match Found",)),
        ("Matched Sheet", ("Matched Sheet",)),
        ("Frame Match", ("Frame Match",)),
        ("Book mark Name", ("Book mark Name",)),
        ("Curve Destination Folder", ("Curve Destination Folder",)),
        ("Match Reason", ("Match Reason",)),
    )
    results: list[dict[str, Any]] = []
    for section in _find_summary_sections(worksheet):
        columns = {
            label: find_header_col(worksheet, section.header_row, aliases)
            for label, aliases in fields
        }
        status_col = columns["Match Status"]
        if not status_col:
            continue
        for row in range(section.header_row + 1, section.end_row + 1):
            status = _text(worksheet.cell(row, status_col).value)
            if status not in {
                "Matched",
                "Unmatched",
                "Frame Instruction",
                "Frame Instruction Missing",
                "Curve Skipped",
            }:
                continue
            result = {"Schedule Column": section.letter}
            for label, column in columns.items():
                if column:
                    result[label] = worksheet.cell(row, column).value
            results.append(result)
    return results


def clear_match_results(data: bytes, filename: str) -> bytes:
    workbook = load_excel(data, filename)
    if "Summary" not in workbook.sheetnames:
        return data

    worksheet = workbook["Summary"]
    instruction_statuses = {"Frame Instruction", "Frame Instruction Missing"}
    for row in range(worksheet.max_row, 0, -1):
        if any(_text(cell.value) in instruction_statuses for cell in worksheet[row]):
            worksheet.delete_rows(row)

    for section in _find_summary_sections(worksheet):
        output_columns = [
            column
            for header in OUTPUT_HEADERS
            if (column := find_header_col(worksheet, section.header_row, (header,)))
        ]
        for row in range(section.header_row + 1, section.end_row + 1):
            for column in output_columns:
                cell = worksheet.cell(row, column)
                cell.value = None
                cell.hyperlink = None
                cell.fill = PatternFill(fill_type=None)

    return save_excel(workbook, filename)


def _norm_trip(value: Any) -> str:
    text = _text(value).upper().replace("THERMAL-MAGNETIC", "TM")
    text = text.replace("-", " ").replace("_", " ")
    text = text.replace("THERMAL MAGNETIC", "TM").replace("THERMAL MAG", "TM")
    text = text.replace("TMTU", "TM").replace("T M", "TM")
    for token in ("10", "20", "25", "35"):
        text = text.replace(f"PXR{token}", f"PXR {token}")
    return re.sub(r"\s+", " ", text).strip()


def _norm_rating(value: Any) -> str:
    text = _text(value).upper().replace("AMPS", "").replace("AMP", "").replace("A", "")
    return text.replace("\u2013", "-").replace("\u2014", "-").replace(" ", "").strip()


def _norm_poles(value: Any) -> str:
    return "".join(re.findall(r"\d", _text(value)))


def _frame_alias(value: Any) -> str:
    return re.sub(r"[\s\-_.(),]", "", _text(value).upper().replace("FRAME", ""))


def _frame_aliases(value: Any) -> list[str]:
    aliases: list[str] = []
    for token in frame_tokens(value):
        alias = _frame_alias(token)
        if alias and alias not in aliases:
            aliases.append(alias)
    return aliases


def _trip_is_tm(value: str) -> bool:
    text = _norm_trip(value)
    return text in {"TM", "TMTU"} or "THERMAL MAGNETIC" in text or "THERMAL MAG" in text


def _trip_is_electronic(value: str) -> bool:
    text = _norm_trip(value)
    return any(
        marker in text
        for marker in (
            "PXR10", "PXR 10", "PXR20", "PXR 20", "PXR25", "PXR 25",
            "PXR35", "PXR 35", "310+", "520", "1150", "ALSIG", "LSIG",
            "LSIA", "LSI", "ELECTRONIC",
        )
    )


def _electronic_base(value: str) -> str:
    text = _norm_trip(value)
    for base in ("PXR 10", "PXR 20", "PXR 25", "PXR 35", "310+", "520", "1150"):
        if base in text:
            return base
    return ""


def _trip_matches(input_trip: str, database_trip: str) -> bool:
    left, right = _norm_trip(input_trip), _norm_trip(database_trip)
    if not left or not right:
        return False
    if _trip_is_tm(left) and _trip_is_tm(right):
        return True
    if _trip_is_electronic(left) and _trip_is_electronic(right):
        left_base, right_base = _electronic_base(left), _electronic_base(right)
        if left_base and right_base and left_base == right_base:
            return True
        if left == right or left in right or right in left:
            return True
    return left == right


def _rating_score(input_rating: str, database_rating: str, allow_range: bool) -> int:
    input_value, database_value = _norm_rating(input_rating), _norm_rating(database_rating)
    if not input_value or not database_value:
        return 0
    if input_value == database_value:
        return 300
    input_options = [part.strip() for part in re.split(r"[/,]", input_value)]
    database_options = [part.strip() for part in re.split(r"[/,]", database_value)]
    if len(database_options) > 1:
        return 200 if any(option in database_options for option in input_options) else 0
    if len(input_options) > 1:
        return 200 if database_value in input_options else 0
    if allow_range and "-" in database_value:
        bounds = database_value.split("-")
        try:
            if len(bounds) == 2:
                low, high, current = map(float, (*bounds, input_value))
                return 100 if low <= current <= high else 0
        except ValueError:
            return 0
    return 0


def _curve_ratings(record: Curve, source: str) -> list[str]:
    if source == "Trip Rating (A)":
        ratings = [record.trip_rating]
    elif source == "Amps":
        ratings = [record.amps or record.trip_rating]
        ratings.extend(
            _norm_rating(rating)
            for rating in re.findall(
                r"(?<!\w)\d+(?:\s*[-\u2013\u2014]\s*\d+)?\s*A(?!\w)",
                record.bookmark,
                re.I,
            )
        )
    else:
        ratings = [record.trip_rating or record.amps]
    return list(dict.fromkeys(rating for rating in ratings if rating))


def _excluded_database_sheet(name: str) -> bool:
    normalized = re.sub(r"[\s_-]+", "", name).casefold()
    return any(
        token in normalized
        for token in ("instruction", "removedduplicate", "import", "meterstechdata", "metertechdata")
    )


def _curve_records(
    workbook,
    summary_name: str,
    *,
    progress_callback: ProgressCallback | None = None,
) -> list[Curve]:
    records: list[Curve] = []
    curve_sheets: list[tuple[Any, int, dict[str, int | None]]] = []
    for worksheet in workbook.worksheets:
        if worksheet.title == summary_name or _excluded_database_sheet(worksheet.title):
            continue
        header_row = find_header_row(
            worksheet,
            (("Frame Type",), ("No of poles", "Number of Poles", "Poles")),
        )
        if not header_row:
            continue
        columns = {
            "frame": find_header_col(worksheet, header_row, ("Frame Type",)),
            "poles": find_header_col(worksheet, header_row, ("No of poles", "Number of Poles", "Poles")),
            "trip": find_header_col(worksheet, header_row, ("Type or trip unit", "Trip Unit Type", "Trip Unit", "Trip Type")),
            "trip_rating": find_header_col(worksheet, header_row, ("Trip Rating (A)", "Ampere Rating", "Amp Rating", "Rating")),
            "amps": find_header_col(worksheet, header_row, ("Amps", "Amp", "Ampere")),
            "bookmark": find_header_col(worksheet, header_row, ("Book mark Name", "Bookmark Name", "Book Mark Name")),
            "link": find_header_col(worksheet, header_row, ("Curve Destination Folder", "Curve Destination", "Destination Folder", "PDF Path", "PDF", "File Path")),
        }
        if not all(columns[key] for key in ("frame", "poles", "trip", "link")):
            continue
        curve_sheets.append((worksheet, header_row, columns))

    total_rows = sum(
        max(0, worksheet.max_row - header_row)
        for worksheet, header_row, _ in curve_sheets
    )
    processed_rows = 0
    report_progress(progress_callback, 20, "Scanning linked curve records")
    for worksheet, header_row, columns in curve_sheets:
        for row in range(header_row + 1, worksheet.max_row + 1):
            processed_rows += 1
            report_progress(
                progress_callback,
                20 + int(12 * processed_rows / max(1, total_rows)),
                "Scanning linked curve records",
            )
            frame = _text(worksheet.cell(row, columns["frame"]).value)
            poles = _norm_poles(worksheet.cell(row, columns["poles"]).value)
            trip = _norm_trip(worksheet.cell(row, columns["trip"]).value)
            if not frame or not poles or not trip:
                continue
            row_text = " ".join(_text(cell.value).upper() for cell in worksheet[row])
            if not row_text.strip() or any(
                marker in row_text for marker in ("NO SUB FEEDER DATA FOUND", "NO DATA FOUND", "DATA NOT FOUND")
            ):
                continue
            link = link_address(worksheet.cell(row, columns["link"]))
            if not link:
                continue
            get_value = lambda key: worksheet.cell(row, columns[key]).value if columns[key] else ""
            records.append(
                Curve(
                    worksheet.title,
                    frame,
                    poles,
                    trip,
                    _norm_rating(get_value("trip_rating")),
                    _norm_rating(get_value("amps")),
                    _text(get_value("bookmark")),
                    link,
                )
            )
    report_progress(progress_callback, 32, "Curve database ready")
    return records


def _find_document_sheet(workbook, mode: str, is_meter: bool = False):
    desired = "METER" if is_meter else "DOC"
    for worksheet in workbook.worksheets:
        name = re.sub(r"[\s_-]+", "", worksheet.title).upper()
        if desired not in name:
            continue
        if is_meter:
            if mode == "TD" and "TECH" in name:
                return worksheet
            if mode == "IL" and "INSTRUCTION" in name and "TECH" not in name:
                return worksheet
        elif "INSTRUCTION" in name and (("TECH" in name) == (mode == "TD")):
            return worksheet
    return None


def _document_columns(worksheet, *, meter: bool = False):
    header_row = None
    for row in range(1, min(30, worksheet.max_row) + 1):
        bookmark_col = find_header_col(worksheet, row, ("Book mark Name", "Bookmark Name", "Book Mark Name", "Bookmark"))
        frame_col = find_header_col(worksheet, row, ("Frame Type", "Frame", "Frame Name", "Breaker Frame"))
        if bookmark_col and (meter or frame_col):
            header_row = row
            break
    if not header_row:
        return None
    return (
        header_row,
        find_header_col(worksheet, header_row, ("Frame Type", "Frame", "Frame Name", "Breaker Frame")),
        find_header_col(worksheet, header_row, ("Book mark Name", "Bookmark Name", "Book Mark Name", "Bookmark")),
        find_header_col(worksheet, header_row, ("Frame Destination Folder", "Doc Destination Folder", "Instruction Destination Folder", "Items Destination Folder", "Item Destination Folder", "Curve Destination Folder", "Destination Folder", "PDF Path", "File Path", "Link")),
        find_header_col(worksheet, header_row, ("Meters", "Meter", "Meter Type", "Items", "Item", "Device")),
    )


def _is_pxr_document(frame: str, bookmark: str) -> bool:
    return "PXR" in frame.upper() or "PXR" in bookmark.upper() or "POWER XPERT RELEASE" in bookmark.upper()


def _document_frame_score(frame_key: str, doc_frame: str) -> int:
    doc_frame = re.sub(r"Tech\s*Data", "", doc_frame, flags=re.I)
    target = _frame_alias(frame_key)
    if not target or not doc_frame.strip():
        return 0
    if _frame_alias(doc_frame) == target:
        return 300
    return 100 if target in _frame_aliases(doc_frame) else 0


def _frame_documents(workbook, mode: str, keys: list[str]) -> tuple[list[dict[str, Any]], str | None]:
    document_sheet = _find_document_sheet(workbook, mode)
    if not document_sheet:
        sheet_name = "Doc Instruction Tech Data" if mode == "TD" else "Doc_Instruction"
        return (
            [
                {"frame": key, "bookmark": "", "link": "", "sheet": sheet_name, "found": False}
                for key in keys
            ],
            f"Document instruction sheet for {mode} was not found.",
        )
    columns = _document_columns(document_sheet)
    if not columns:
        return (
            [
                {"frame": key, "bookmark": "", "link": "", "sheet": document_sheet.title, "found": False}
                for key in keys
            ],
            f"Frame Type / Book mark Name headers were not found in {document_sheet.title}.",
        )
    header, frame_col, bookmark_col, link_col, _ = columns
    if not frame_col or not bookmark_col or not link_col:
        return (
            [
                {"frame": key, "bookmark": "", "link": "", "sheet": document_sheet.title, "found": False}
                for key in keys
            ],
            f"Document frame, bookmark, or link header was not found in {document_sheet.title}.",
        )
    candidates: list[dict[str, Any]] = []
    best_for: dict[str, dict[str, Any]] = {}
    for frame_key in keys:
        best: dict[str, Any] | None = None
        best_score = 0
        for row in range(header + 1, document_sheet.max_row + 1):
            frame = _text(document_sheet.cell(row, frame_col).value) if frame_col else ""
            bookmark = _text(document_sheet.cell(row, bookmark_col).value)
            if not bookmark:
                continue
            is_pxr = _is_pxr_document(frame, bookmark)
            if frame_key == PXR_KEY:
                score = 300 if is_pxr else 0
            elif is_pxr:
                score = 0
            else:
                score = _document_frame_score(frame_key, frame)
            if score <= best_score:
                continue
            link = link_address(document_sheet.cell(row, link_col))
            if not link:
                continue
            best_score = score
            best = {
                "frame": frame_key,
                "bookmark": bookmark,
                "link": link,
                "sheet": document_sheet.title,
                "found": True,
            }
            if score >= 300:
                break
        best_for[frame_key] = best or {
            "frame": frame_key,
            "bookmark": "",
            "link": "",
            "sheet": document_sheet.title,
            "found": False,
        }
    deduplicated: dict[str, dict[str, Any]] = {}
    for frame_key in keys:
        item = best_for[frame_key]
        unique_key = (
            "DOC|" + item["bookmark"].casefold()
            if item["found"]
            else "MISSING|" + frame_key.casefold()
        )
        old = deduplicated.get(unique_key)
        if old is None:
            deduplicated[unique_key] = item
        elif frame_key == PXR_KEY:
            deduplicated[unique_key] = item
    candidates = list(deduplicated.values())
    return candidates, None


def _meter_document(item_text: str, section_name: str, *, tech: bool) -> str:
    compact = item_text.upper().replace(" ", "").replace("-", "")
    if section_name == "SPD INFORMATION" or "SPD" in compact:
        return "SPD" if tech else "Eaton Integrated SPD Series Instructions"
    if any(key in compact for key in ("PXBCM", "BCM", "BRANCHCIRCUIT")):
        return "PXBCM" if tech else "Eaton Power Xpert Branch Circuit Monitor Instructions"
    if "PXMP" in compact or "MULTIPOINT" in compact:
        return "PXMP" if tech else "Eaton Power Xpert Multi Point Meter PXMP Instructions"
    for model in ("350", "3000", "2000", "1000"):
        if f"PXM{model}" in compact or f"METER{model}" in compact:
            return f"PXM{model}" if tech else {
                "350": "Eaton Power Xpert Meter 350 DIN-Rail Power Meter Instructions",
                "3000": "Eaton Power Xpert Meter 3000 User Manual",
                "2000": "Eaton Power Xpert Meter 2000 User Manual",
                "1000": "Eaton Power Xpert Meter 1000 User Manual",
            }[model]
    if "PXE" in compact:
        return "PXE" if tech else "Eaton PXE Meter Instructions"
    return ""


def _lookup_instruction(docs: dict[str, tuple[str, str]], target: str) -> tuple[str, str] | None:
    normalized = target.casefold().strip()
    if not normalized:
        return None
    if normalized in docs:
        return docs[normalized]
    for key, value in docs.items():
        if len(key) >= 20 and (key.startswith(normalized) or normalized.startswith(key)):
            return value
    return None


def _meter_match(workbook, worksheet, section: Section, row: int, mode: str):
    meter_col = find_header_col(worksheet, section.header_row, ("Meter Number",))
    spd_col = find_header_col(worksheet, section.header_row, ("SPD Number",))
    unc_col = find_header_col(worksheet, section.header_row, ("Unclassified (check)", "Unclassified"))
    item = ""
    item_type = ""
    if meter_col and _text(worksheet.cell(row, meter_col).value):
        item = _text(worksheet.cell(row, meter_col).value)
        item_type = "METER INFORMATION"
    elif spd_col and _text(worksheet.cell(row, spd_col).value):
        item = _text(worksheet.cell(row, spd_col).value)
        item_type = "SPD INFORMATION"
    elif unc_col and _text(worksheet.cell(row, unc_col).value):
        item = _text(worksheet.cell(row, unc_col).value)
        item_type = "UNCLASSIFIED"
    if not item or item.casefold() == "no meter/spd data found":
        return None
    sheet = _find_document_sheet(workbook, mode, is_meter=True)
    if not sheet:
        return {"status": "Unmatched", "found": "No Match Found", "reason": f"Meter/SPD document sheet for {mode} was not found."}
    columns = _document_columns(sheet, meter=True)
    if not columns:
        return {"status": "Unmatched", "found": "No Match Found", "reason": f"Bookmark header was not found in {sheet.title}."}
    header, _, bookmark_col, link_col, key_col = columns
    if not link_col:
        return {"status": "Unmatched", "found": "No Match Found", "reason": f"Document link header was not found in {sheet.title}."}
    tech = mode == "TD"
    target = _meter_document(item, item_type, tech=tech)
    if not target:
        return {"status": "Unmatched", "found": "No Match Found", "reason": f"No meter/SPD document rule for {item!r}."}
    if tech:
        if not key_col:
            return {"status": "Unmatched", "found": "No Match Found", "reason": f"Meters header was not found in {sheet.title}."}
        match_row = None
        key_norm = re.sub(r"[\s_-]+", "", target).casefold()
        for candidate_row in range(header + 1, sheet.max_row + 1):
            candidate = re.sub(r"[\s_-]+", "", _text(sheet.cell(candidate_row, key_col).value)).casefold()
            if key_norm in candidate:
                match_row = candidate_row
                break
        if match_row is None:
            return {"status": "Unmatched", "found": "No Match Found", "reason": f"No {target} Tech Data row was found in {sheet.title}."}
        bookmark = _text(sheet.cell(match_row, bookmark_col).value)
        link = link_address(sheet.cell(match_row, link_col))
    else:
        docs: dict[str, tuple[str, str]] = {}
        for candidate_row in range(header + 1, sheet.max_row + 1):
            bookmark = _text(sheet.cell(candidate_row, bookmark_col).value)
            link = link_address(sheet.cell(candidate_row, link_col))
            if bookmark and link:
                docs.setdefault(bookmark.casefold(), (bookmark, link))
        found = _lookup_instruction(docs, target)
        if not found:
            return {"status": "Unmatched", "found": "No Match Found", "reason": f"{target!r} was not found or has no link in {sheet.title}."}
        bookmark, link = found
    if not bookmark:
        return {"status": "Unmatched", "found": "No Match Found", "reason": f"Matched {target!r}, but its bookmark is blank."}
    if not link:
        return {"status": "Unmatched", "found": "No Match Found", "reason": f"Matched {target!r}, but its link is blank."}
    return {
        "status": "Matched",
        "found": "Match Found",
        "sheet": sheet.title,
        "frame": "SPD" if item_type == "SPD INFORMATION" or "SPD" in target.upper() else "Meter",
        "bookmark": bookmark,
        "link": link,
        "reason": f"{item!r} matched to {bookmark} ({sheet.title})",
    }


def _split_meter_rows(worksheet, section: Section) -> None:
    columns = [
        find_header_col(worksheet, section.header_row, ("Meter Number",)),
        find_header_col(worksheet, section.header_row, ("SPD Number",)),
        find_header_col(worksheet, section.header_row, ("Unclassified (check)", "Unclassified")),
    ]
    for row in range(section.end_row, section.header_row, -1):
        populated = [
            (column, _text(worksheet.cell(row, column).value))
            for column in columns
            if column and _text(worksheet.cell(row, column).value)
        ]
        if len(populated) < 2:
            continue
        for column, value in reversed(populated[1:]):
            worksheet.insert_rows(row + 1)
            worksheet.cell(row + 1, column, value)
            worksheet.cell(row, column).value = None


def run_matching(
    data: bytes,
    filename: str,
    mode: str,
    *,
    skip_curves: bool = False,
    lookup_data: bytes | None = None,
    progress_callback: ProgressCallback | None = None,
) -> MatchResult:
    if mode not in {"IL", "TD"}:
        raise ValueError("Mode must be IL or TD.")
    report_progress(progress_callback, 0, "Loading Summary workbook")
    workbook = load_excel(data, filename)
    lookup_workbook = load_excel(
        lookup_data if lookup_data is not None else data,
        filename,
        data_only=True,
    )
    report_progress(progress_callback, 10, "Workbooks loaded")
    if "Summary" not in workbook.sheetnames:
        raise ValueError("Summary sheet not found. Import the schedule first.")
    worksheet = workbook["Summary"]

    # Remove document rows from a previous run before rebuilding the match results.
    for row in range(worksheet.max_row, 0, -1):
        row_values = {_text(cell.value) for cell in worksheet[row]}
        if row_values.intersection({"Frame Instruction", "Frame Instruction Missing"}):
            worksheet.delete_rows(row)
    sections = _find_summary_sections(worksheet)
    if not sections:
        raise ValueError("No breaker, meter, or SPD sections were found in Summary.")
    for section in reversed(sections):
        if section.kind == "M":
            _split_meter_rows(worksheet, section)
    sections = _find_summary_sections(worksheet)
    report_progress(progress_callback, 15, "Preparing matching sections")

    output_col = next(
        (
            col
            for section in sections
            if (col := find_header_col(worksheet, section.header_row, ("Match Status",)))
        ),
        max(
            (worksheet.cell(section.header_row, worksheet.max_column).column for section in sections),
            default=worksheet.max_column,
        )
        + 1,
    )
    for section in sections:
        for offset, title in enumerate(OUTPUT_HEADERS):
            cell = worksheet.cell(section.header_row, output_col + offset, title)
            cell.fill = PatternFill("solid", fgColor="005493")
            cell.font = Font(color="FFFFFF", bold=True)

    for section in sections:
        for row in range(section.header_row + 1, section.end_row + 1):
            for col in range(output_col, output_col + len(OUTPUT_HEADERS)):
                worksheet.cell(row, col).value = None
                worksheet.cell(row, col).hyperlink = None
                worksheet.cell(row, col).fill = PatternFill(fill_type=None)

    curve_db = (
        []
        if skip_curves
        else _curve_records(
            lookup_workbook,
            worksheet.title,
            progress_callback=progress_callback,
        )
    )
    if skip_curves:
        report_progress(progress_callback, 32, "Instruction-only mode selected")
    instructions: dict[str, int] = {}
    matched = unmatched = skipped = 0
    warnings: list[str] = []
    total_schedule_rows = sum(
        max(0, section.end_row - section.header_row)
        for section in sections
    )
    processed_schedule_rows = 0

    def report_schedule_progress(fraction: float = 0.0) -> None:
        position = processed_schedule_rows - 1 + fraction
        percent = 32 + int(
            53 * position / max(1, total_schedule_rows)
        )
        report_progress(
            progress_callback,
            percent,
            "Matching schedule entries",
        )

    for section in sections:
        if section.kind == "B":
            frame_col = find_header_col(worksheet, section.header_row, ("Frame Type",))
            poles_col = find_header_col(worksheet, section.header_row, ("Number of Poles", "No of poles", "Poles"))
            rating_col = find_header_col(worksheet, section.header_row, ("Trip Rating (A)", "Ampere Rating", "Amp Rating", "Rating"))
            trip_col = find_header_col(worksheet, section.header_row, ("Trip Unit Type", "Type or trip unit", "Trip Unit", "Trip Type"))
            amps_col = find_header_col(worksheet, section.header_row, ("Amps", "Amp", "Ampere"))
            if not frame_col or not poles_col or not trip_col:
                warnings.append(f"Required breaker headers are missing in Summary section {section.letter}.")
                continue
            for row in range(section.header_row + 1, section.end_row + 1):
                processed_schedule_rows += 1
                report_schedule_progress()
                row_text = " ".join(_text(worksheet.cell(row, col).value) for col in range(1, output_col))
                if not row_text.strip() or any(marker in row_text.upper() for marker in ("NO BREAKER DATA FOUND", "ALL ITEMS ALREADY LISTED ABOVE")):
                    continue
                frame = _text(worksheet.cell(row, frame_col).value)
                poles = _norm_poles(worksheet.cell(row, poles_col).value)
                trip_raw = _text(worksheet.cell(row, trip_col).value)
                trip = _norm_trip(trip_raw) or "TM"
                if skip_curves:
                    if not frame:
                        _write_output(
                            worksheet, row, output_col,
                            ("Unmatched", "No Match Found", "", "", "", "",
                             "No Match - Frame Type Missing (frame document cannot be selected)"),
                        )
                        unmatched += 1
                        continue
                    if frame:
                        instructions.setdefault(frame, row)
                    if "PXR" in trip:
                        instructions[PXR_KEY] = row
                    _write_output(
                        worksheet, row, output_col,
                        ("Curve Skipped", "Not Searched", "", frame, "", "",
                         "Run without curves - frame / trip unit document collected below"),
                    )
                    skipped += 1
                    continue

                if not frame or not poles:
                    reason = "No Match - Frame Type Missing" if not frame else "No Match - Number of Poles Missing"
                    _write_output(worksheet, row, output_col, ("Unmatched", "No Match Found", "", "", "", "", reason))
                    unmatched += 1
                    continue
                trip_rating = _norm_rating(worksheet.cell(row, rating_col).value) if rating_col else ""
                amps = _norm_rating(worksheet.cell(row, amps_col).value) if amps_col else ""
                if _trip_is_tm(trip):
                    selected_rating, source, allow_range = trip_rating, "Trip Rating (A)", True
                    missing_reason = "No Match - Required Trip Rating (A) Missing"
                elif _trip_is_electronic(trip):
                    selected_rating, source, allow_range = amps, "Amps", False
                    missing_reason = "No Match - Required Amps Missing"
                else:
                    selected_rating, source, allow_range = trip_rating or amps, "Selected Rating", True
                    missing_reason = "No Match - Required Selected Rating Missing"
                if not selected_rating:
                    _write_output(worksheet, row, output_col, ("Unmatched", "No Match Found", "", "", "", "", missing_reason))
                    unmatched += 1
                    continue

                input_aliases = _frame_aliases(frame)
                candidates: list[tuple[int, Curve, str]] = []
                frame_candidates: list[tuple[Curve, str]] = []
                pole_candidates: list[tuple[Curve, str]] = []
                trip_candidates: list[tuple[Curve, str]] = []
                curve_step = max(1, len(curve_db) // 10)
                for curve_index, record in enumerate(curve_db, start=1):
                    if curve_index % curve_step == 0:
                        report_schedule_progress(curve_index / max(1, len(curve_db)))
                    matched_frame = next(
                        (alias for alias in input_aliases if alias in _frame_aliases(record.frame)),
                        "",
                    )
                    if not matched_frame:
                        continue
                    frame_candidates.append((record, matched_frame))
                    if record.poles != poles:
                        continue
                    pole_candidates.append((record, matched_frame))
                    if not _trip_matches(trip, record.trip):
                        continue
                    trip_candidates.append((record, matched_frame))
                    score = max(
                        (
                            _rating_score(selected_rating, database_rating, allow_range)
                            for database_rating in _curve_ratings(record, source)
                        ),
                        default=0,
                    )
                    if score:
                        candidates.append((score, record, matched_frame))
                if not candidates:
                    if not frame_candidates:
                        reason = (
                            f"No Match - no linked curve record lists frame alias {frame!r}."
                        )
                    elif not pole_candidates:
                        reason = (
                            f"No Match - frame {frame!r} is in the database, but no "
                            f"{poles}-pole curve record exists."
                        )
                    elif not trip_candidates:
                        reason = (
                            f"No Match - frame {frame!r} has a {poles}-pole curve, but "
                            f"no matching trip-unit record for {trip!r}."
                        )
                    else:
                        available_ratings = set()
                        for record, _ in trip_candidates:
                            available_ratings.update(_curve_ratings(record, source))
                        available = sorted(available_ratings)
                        reason = (
                            f"No Match - selected {source} {selected_rating!r} does not "
                            f"match the database rating(s): {', '.join(available) or 'none'}."
                        )
                    _write_output(
                        worksheet, row, output_col,
                        ("Unmatched", "No Match Found", "", "", "", "", reason),
                    )
                    unmatched += 1
                    continue
                score, best, matched_frame = max(candidates, key=lambda entry: entry[0])
                reason = (
                    "Best match selected: exact rating match"
                    if score >= 300
                    else "Best match selected: selectable slash/comma rating matched"
                    if score >= 200
                    else "Best match selected: approved range rating matched"
                ) + f" with Frame, Poles, Trip Unit, {source}"
                if len(candidates) > 1:
                    reason += f" | Multiple possible matches found: {len(candidates)}"
                _write_output(
                    worksheet, row, output_col,
                    ("Matched", "Match Found", best.sheet, matched_frame, best.bookmark, best.link, reason),
                    hyperlink=True,
                )
                if matched_frame:
                    instructions.setdefault(matched_frame, row)
                if "PXR" in trip or "PXR" in best.bookmark.upper():
                    instructions[PXR_KEY] = row
                matched += 1
        else:
            for row in range(section.header_row + 1, section.end_row + 1):
                processed_schedule_rows += 1
                report_schedule_progress()
                result = _meter_match(lookup_workbook, worksheet, section, row, mode)
                if result:
                    values = (
                        result.get("status", "Unmatched"),
                        result.get("found", "No Match Found"),
                        result.get("sheet", ""),
                        result.get("frame", ""),
                        result.get("bookmark", ""),
                        result.get("link", ""),
                        result.get("reason", ""),
                    )
                    _write_output(worksheet, row, output_col, values, hyperlink=bool(result.get("link")))
                    if result.get("status") == "Matched":
                        matched += 1
                    else:
                        unmatched += 1

    report_progress(progress_callback, 86, "Collecting instruction documents")
    if instructions:
        frame_rows, warning = _frame_documents(lookup_workbook, mode, list(instructions))
    else:
        frame_rows, warning = [], None
    if warning:
        warnings.append(warning)
    insertion_items: list[tuple[int, dict[str, Any]]] = []
    for item in frame_rows:
        insertion_items.append((instructions[item["frame"]], item))
    insertion_items.sort(key=lambda pair: (-pair[0], pair[1]["frame"] != PXR_KEY))
    for anchor_row, item in insertion_items:
        target_row = anchor_row + 1
        worksheet.insert_rows(target_row)
        frame_col = next(
            (
                find_header_col(worksheet, section.header_row, ("Frame Type",))
                for section in sections
                if section.kind == "B"
                and section.header_row < anchor_row <= section.end_row
            ),
            None,
        )
        if frame_col:
            worksheet.cell(target_row, frame_col, item["frame"])
        values = (
            "Frame Instruction" if item["found"] else "Frame Instruction Missing",
            "Instruction Found" if item["found"] else "No Instruction Found",
            item["sheet"],
            item["frame"],
            item["bookmark"],
            item["link"],
            (
                f"Document collected from {item['sheet']} for Frame {item['frame']}"
                if item["found"]
                else f"No document row with a bookmark and link found for {item['frame']} in {item['sheet']}"
            ),
        )
        _write_output(worksheet, target_row, output_col, values, hyperlink=item["found"])
        if item["found"]:
            matched += 1
        else:
            unmatched += 1

    _synchronize_output_hyperlinks(worksheet)

    report_progress(progress_callback, 93, "Finalizing match results")
    for column in range(1, worksheet.max_column + 1):
        letter = worksheet.cell(1, column).column_letter
        width = min(
            max(
                (len(_text(worksheet.cell(row, column).value)) for row in range(1, worksheet.max_row + 1)),
                default=8,
            ) + 2,
            55,
        )
        worksheet.column_dimensions[letter].width = max(worksheet.column_dimensions[letter].width or 0, width)

    report_progress(progress_callback, 97, "Saving matching results")
    result_data = save_excel(workbook, filename)
    report_progress(progress_callback, 100, "Matching complete")
    return MatchResult(
        result_data,
        matched,
        unmatched,
        skipped,
        tuple(dict.fromkeys(warnings)),
    )


def _write_output(worksheet, row: int, start_col: int, values, *, hyperlink: bool = False):
    for offset, value in enumerate(values):
        cell = worksheet.cell(row, start_col + offset)
        cell.value = value
        if offset == 5 and hyperlink and value:
            cell.hyperlink = str(value)
            cell.style = "Hyperlink"
        if values[0] in {"Matched", "Frame Instruction"}:
            cell.fill = MATCH_FILL
        elif values[0] in {"Unmatched", "Frame Instruction Missing"}:
            cell.fill = MISS_FILL


def _synchronize_output_hyperlinks(worksheet) -> None:
    for section in _find_summary_sections(worksheet):
        status_col = find_header_col(
            worksheet, section.header_row, ("Match Status",)
        )
        link_col = find_header_col(
            worksheet, section.header_row, ("Curve Destination Folder",)
        )
        if not status_col or not link_col:
            continue
        for row in range(section.header_row + 1, section.end_row + 1):
            link_cell = worksheet.cell(row, link_col)
            status = _text(worksheet.cell(row, status_col).value)
            if status in {"Matched", "Frame Instruction"} and _text(link_cell.value):
                link_cell.hyperlink = str(link_cell.value)
            else:
                link_cell.hyperlink = None
