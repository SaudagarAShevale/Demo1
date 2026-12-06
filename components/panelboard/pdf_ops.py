from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
import os
import re
from urllib.parse import unquote, urlparse
from urllib.request import Request, urlopen

from openpyxl import load_workbook
from pypdf import PdfReader, PdfWriter

from .excel_ops import find_header_col, link_address, load_excel, save_excel
from .progress import ProgressCallback, report_progress


@dataclass(frozen=True)
class PdfResult:
    pdf_data: bytes | None
    workbook_data: bytes
    merged: int
    duplicates: int
    divider_pages: int
    failures: tuple[str, ...]
    selected_count: int = 0
    page_count: int = 0


def _text(value) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("\xa0", " ")).strip()


def _summary_link(cell) -> str:
    value = _text(cell.value)
    if value.lower().startswith(("http://", "https://", "file://")) or re.match(
        r"^(?:[A-Za-z]:[\\/]|\\\\)", value
    ):
        return value
    return link_address(cell)


def _document_key(name: str, row: int) -> tuple:
    upper = name.upper()
    compact = re.sub(r"[ \-_]", "", upper)
    if re.search(r"\bFDP[WB]\b", upper):
        return (2, 1, 0, "", row)

    family = 0
    if re.search(r"\bNRX\b", upper):
        family = 3
    elif "MAGNUM" in upper:
        family = 2 if re.search(r"\bSB\b", upper) else 1
    elif re.search(r"\bMDS\b", upper):
        family = 1
    elif re.search(r"QUICK\s*-?\s*LAG|MINIATURE|\b(QBHW|QBH|QHP|BAB)(?=\d|\b)", upper):
        family = 40
    else:
        frame_match = re.search(r"\bFRAME\s*-?\s*(?:SIZE\s*-?\s*)?([1-6])\b", upper)
        if frame_match:
            family = 10 + (6 - int(frame_match.group(1)))
        elif "POWER DEFENSE" in upper or re.search(r"\bPDG", upper):
            family = 9
        else:
            series = re.search(r"\b(EG|[RNMLKJFG])\s*-?\s*FRAME\b|\bFRAME\s*-?\s*(EG|[RNMLKJFG])\b", upper)
            if series:
                letter = next(item for item in series.groups() if item)
                family = {"R": 21, "N": 22, "M": 23, "L": 24, "K": 25, "J": 26, "F": 27, "EG": 28, "G": 29}[letter]
            else:
                model = re.search(
                    r"\b(HMDL|MDL|HRD|RD|HND|ND|HLD|LD|LG|HKD|KD|HJD|JD|HFDE|HFD|FDB|FDE|FD|EGB|EGE|EGH|EGS|EG|GHB|GHC|GHQ|GD|GB|GC)(?=\d|\b)",
                    upper,
                )
                if model:
                    value = model.group(1)
                    if value.endswith("RD"):
                        series_name = "R"
                    elif value.endswith("ND"):
                        series_name = "N"
                    elif value.endswith("MDL"):
                        series_name = "M"
                    elif value in {"LD", "HLD", "LG"}:
                        series_name = "L"
                    elif value.endswith("KD"):
                        series_name = "K"
                    elif value.endswith("JD"):
                        series_name = "J"
                    elif "FD" in value:
                        series_name = "F"
                    elif value.startswith("EG"):
                        series_name = "EG"
                    elif value == "GHQ":
                        series_name = "GHQ"
                    else:
                        series_name = "G"
                    family = {
                        "R": 21, "N": 22, "M": 23, "L": 24, "K": 25, "J": 26,
                        "F": 27, "EG": 28, "G": 29, "GHQ": 30,
                    }[series_name]

    is_trip_doc = "CURVE" not in upper and (
        "POWER XPERT RELEASE" in upper
        or (
            ("TRIP UNIT" in upper or "DIGITRIP" in upper)
            and re.search(r"\b(1150|520|PXR|310\+|210\+)", upper)
        )
    )
    if is_trip_doc and family == 9 and ("PXR" in upper or "POWER XPERT RELEASE" in upper):
        family = 17
    if family or is_trip_doc or "BREAKER" in upper or "TRIP CURVE" in upper:
        subrank = 2 if is_trip_doc else 1 if "CURVE" in upper else 0
        if family == 0:
            family = 17 if "PXR" in upper or "POWER XPERT RELEASE" in upper else 45
        amp_values = [int(value) for value in re.findall(r"(\d+)\s*A\b", upper)]
        range_values = re.findall(r"(\d+)\s*-\s*(\d+)\s*A\b", upper)
        amp_values.extend(int(high) for _, high in range_values)
        amps = max(amp_values, default=0)
        pole_match = re.search(r"\b(\d)\s*P\b", upper)
        poles = int(pole_match.group(1)) if pole_match else 0
        detail = (-poles, -amps) if family == 40 else (-amps, _trip_rank(upper), -poles, _frame_number(upper))
        return (1, family, subrank, detail, row)

    meter_ranks = (
        ("IQANALYZER", 1), ("IQDP", 2), ("PXMP", 3), ("MULTIPOINT", 3),
        ("PXM4000", 4), ("PXM6000", 4), ("PXM8000", 4),
        ("PXM2000", 5), ("PXM2250", 5), ("PXM2260", 5), ("PXM2270", 5),
        ("PXM2280", 5), ("PXM2290", 5), ("PXM3000", 6), ("PXM1100", 7),
        ("PXM1000", 8), ("PXM350", 9), ("IQ250", 10), ("IQ260", 10),
        ("IQ100", 11), ("IQ130", 11), ("IQ140", 11), ("IQ150", 11),
        ("IQ35M", 12), ("POWERLOGIC", 13), ("ION6200", 13), ("NEXUS", 14),
        ("SHARK", 14), ("ALLENBRADLEY", 15), ("POWERMONITOR", 15),
        ("PXBCM", 18), ("PXE", 18),
    )
    for token, rank in meter_ranks:
        if token in compact:
            return (3, rank, 0, "", row)
    if "PRCE" in compact:
        return (4, 1, 0, "", row)
    if "PRC2000" in compact:
        return (4, 3 if "DISPLAY" in upper else 2, 0, "", row)
    if "PRC1000" in compact:
        return (4, 4, 0, "", row)
    if "PRC750" in compact:
        return (4, 5 if "DISPLAY" in upper else 6, 0, "", row)
    if "PROTECTIVE RELAY" in upper or re.search(r"\bEDR", upper):
        return (5, 1, 0, "", row)
    if "SPD" in upper or "SURGE" in upper:
        rank = 1 if "INTEGRATED" in upper or "SPD SERIES" in upper else 2 if re.search(r"\bSPC\b", upper) else 3 if "CVX" in compact else 4
        return (6, rank, 0, "", row)
    for token, rank in (("PSG480F", 1), ("PSG480E", 2), ("PSG240F", 3), ("PSG240E", 4), ("PSG120E", 5), ("PS5R", 6), ("POWERSUPPLY", 7)):
        if token in compact:
            return (7, rank, 0, "", row)
    if any(token in upper for token in ("CONTROL SWITCH", "AUX")):
        return (8, 1, 0, "", row)
    if any(token in upper for token in ("ARREST", "POWER FACTOR", "CAPACITOR")):
        return (8, 2, 0, "", row)
    if any(token in upper for token in ("CURRENT TRANSFORMER", "VOLTAGE TRANSFORMER", "POTENTIAL TRANSFORMER", "CONTROL POWER TRANSFORMER")):
        return (8, 3, 0, "", row)
    return (9, 0, 0, "", row)


def _trip_rank(value: str) -> int:
    upper = value.upper()
    if any(token in upper for token in ("PXR", "LSIG", "LSI", "ELECTRONIC", "DIGITRIP", "ETU")):
        return 1
    return 2 if "THERMAL MAGNETIC" in upper or "TMTU" in upper or re.search(r"\bTM\b", upper) else 3


def _frame_number(value: str) -> int:
    match = re.search(r"Frame\s*(\d+)", value, re.I)
    return int(match.group(1)) if match else 0


def _fetch_document(target: str, local_pdf_root: str = "") -> bytes:
    parsed = urlparse(target)
    if parsed.scheme in {"http", "https"}:
        synced_path = _synced_file(target, local_pdf_root)
        if synced_path:
            with open(synced_path, "rb") as source:
                data = source.read()
        else:
            request = Request(target, headers={"User-Agent": "PanelBoard-Auto-Doc-Fetch/1.0"})
            with urlopen(request, timeout=40) as response:
                data = response.read()
    elif parsed.scheme == "file":
        path = unquote(parsed.path)
        if os.name == "nt" and re.match(r"^/[A-Za-z]:", path):
            path = path[1:]
        with open(path, "rb") as source:
            data = source.read()
    else:
        with open(target, "rb") as source:
            data = source.read()
    if b"%PDF" not in data[:1024]:
        if re.search(rb"<html|<!doctype", data[:1024], re.I):
            raise ValueError("the link returned a sign-in/HTML page instead of a PDF")
        raise ValueError("the linked file is not a valid PDF")
    return data


def _synced_file(target: str, local_pdf_root: str = "") -> str:
    path = unquote(urlparse(target).path)
    if local_pdf_root:
        segments = [part for part in path.split("/") if part]
        library_index = next(
            (
                index
                for index, part in enumerate(segments)
                if part.casefold() == "breaker curves database for kaizen"
            ),
            -1,
        )
        if library_index >= 0:
            relative_path = segments[library_index + 1 :]
            root = os.path.realpath(local_pdf_root)
            candidate = os.path.realpath(os.path.join(root, *relative_path))
            try:
                is_within_root = os.path.commonpath((root, candidate)) == root
            except ValueError:
                is_within_root = False
            if is_within_root and os.path.isfile(candidate):
                return candidate

    match = re.search(r"/(?:Shared Documents|Documents)/(.+)$", path, re.I)
    if not match:
        return ""
    segments = [part for part in match.group(1).split("/") if part]
    roots = [
        os.path.join(os.environ.get("USERPROFILE", ""), "Eaton"),
        os.environ.get("OneDriveCommercial", ""),
    ]
    for root in roots:
        if not root or not os.path.isdir(root):
            continue
        for offset in range(len(segments)):
            candidate = os.path.join(root, *segments[offset:])
            if os.path.isfile(candidate):
                return candidate
    return ""


def _collect_documents(workbook, worksheet):
    collected: list[tuple[str, str, int]] = []
    seen_urls: dict[str, int] = {}
    seen_names: dict[str, int] = {}
    duplicates = 0
    for row in range(1, worksheet.max_row + 1):
        link_col = find_header_col(worksheet, row, ("Curve Destination Folder",))
        if not link_col:
            continue
        bookmark_col = find_header_col(worksheet, row, ("Book mark Name", "Bookmark Name", "Book Mark Name"))
        status_col = find_header_col(worksheet, row, ("Match Status",))
        if not bookmark_col:
            continue
        for doc_row in range(row + 1, worksheet.max_row + 1):
            if worksheet.row_dimensions[doc_row].hidden:
                continue
            status = _text(worksheet.cell(doc_row, status_col).value) if status_col else ""
            if not _text(worksheet.cell(doc_row, 1).value) and not status:
                break
            if status and status not in {"Matched", "Frame Instruction"}:
                continue
            bookmark = _text(worksheet.cell(doc_row, bookmark_col).value)
            link = _summary_link(worksheet.cell(doc_row, link_col))
            if not bookmark or not link:
                continue
            url_key, name_key = link.strip().casefold(), bookmark.casefold()
            if (url_key and url_key in seen_urls) or name_key in seen_names:
                duplicates += 1
                continue
            seen_urls[url_key] = doc_row
            seen_names[name_key] = doc_row
            collected.append((bookmark, link, doc_row))
    return collected, duplicates


def _divider_link(workbook) -> str:
    if "Divider" not in workbook.sheetnames:
        return ""
    worksheet = workbook["Divider"]
    for row in range(1, min(20, worksheet.max_row) + 1):
        col = find_header_col(worksheet, row, ("Frame Destination Folder", "Curve Destination Folder"))
        if not col:
            continue
        for data_row in range(row + 1, worksheet.max_row + 1):
            target = link_address(worksheet.cell(data_row, col))
            if target:
                return target
    return ""


def merge_pdfs(
    data: bytes,
    filename: str,
    *,
    local_pdf_root: str = "",
    progress_callback: ProgressCallback | None = None,
) -> PdfResult:
    report_progress(progress_callback, 0, "Loading documents for merge")
    workbook = load_excel(data, filename)
    if "Summary" not in workbook.sheetnames:
        raise ValueError("Summary sheet not found. Run matching before creating the final PDF.")
    if local_pdf_root and not os.path.isdir(local_pdf_root):
        raise ValueError(f"Synced PDF folder not found: {local_pdf_root}")
    worksheet = workbook["Summary"]
    documents, duplicates = _collect_documents(workbook, worksheet)
    report_progress(progress_callback, 12, "Preparing selected PDF documents")
    status_col = next(
        (
            existing
            for row in range(1, worksheet.max_row + 1)
            if find_header_col(worksheet, row, ("Curve Destination Folder",))
            and (existing := find_header_col(worksheet, row, ("Merge Status",)))
        ),
        max(
            (
                worksheet.cell(row, worksheet.max_column).column
                for row in range(1, worksheet.max_row + 1)
                if find_header_col(worksheet, row, ("Curve Destination Folder",))
            ),
            default=worksheet.max_column,
        ) + 1,
    )
    for row in range(1, worksheet.max_row + 1):
        if find_header_col(worksheet, row, ("Curve Destination Folder",)):
            worksheet.cell(row, status_col, "Merge Status")
        else:
            worksheet.cell(row, status_col).value = None

    writer = PdfWriter()
    failures: list[str] = []
    bookmarks: list[tuple[str, object]] = []
    successful = 0
    divider_pages = 0
    divider_bytes: bytes | None = None
    divider_link = _divider_link(workbook)
    if divider_link:
        report_progress(progress_callback, 15, "Loading divider page")
        try:
            divider_bytes = _fetch_document(divider_link, local_pdf_root)
            divider_reader = PdfReader(BytesIO(divider_bytes), strict=False)
            if not divider_reader.pages:
                raise ValueError("the divider PDF has no pages")
        except Exception as exc:
            failures.append(f"Divider page was not added: {exc}")
            divider_bytes = None

    if not documents:
        failures.append("No rows with a bookmark and document link were found in Summary.")

    ordered = sorted(documents, key=lambda item: _document_key(item[0], item[2]))
    total_documents = max(1, len(ordered))
    for index, (bookmark, target, row) in enumerate(ordered, start=1):
        report_progress(
            progress_callback,
            18 + int(68 * (index - 1) / total_documents),
            f"Merging PDF {index} of {len(ordered)}",
        )
        try:
            pdf_data = _fetch_document(target, local_pdf_root)
            reader = PdfReader(BytesIO(pdf_data), strict=False)
            if reader.is_encrypted:
                raise ValueError("the PDF is password-protected")
            if not reader.pages:
                raise ValueError("the PDF has no pages")
            page_number = len(writer.pages)
            for page in reader.pages:
                writer.add_page(page)
            bookmarks.append((bookmark, writer.pages[page_number]))
            successful += 1
            worksheet.cell(row, status_col, f"Merged - page {page_number + 1}")
            if divider_bytes:
                divider_reader = PdfReader(BytesIO(divider_bytes), strict=False)
                for page in divider_reader.pages:
                    writer.add_page(page)
                    divider_pages += 1
        except Exception as exc:
            message = f"Row {row} - {bookmark}: {exc}"
            failures.append(message)
            worksheet.cell(row, status_col, f"NOT MERGED: {exc}")

    pdf_output: bytes | None = None
    if successful:
        report_progress(progress_callback, 89, "Writing PDF bookmarks")
        for title, page in bookmarks:
            writer.add_outline_item(title=title, page_number=page)
        output = BytesIO()
        writer.write(output)
        pdf_output = output.getvalue()
    report_progress(progress_callback, 95, "Saving merge status to workbook")
    updated_workbook = save_excel(workbook, filename)
    report_progress(progress_callback, 100, "PDF merge complete")
    return PdfResult(
        pdf_output,
        updated_workbook,
        successful,
        duplicates,
        divider_pages,
        tuple(failures),
        selected_count=len(documents) + duplicates,
        page_count=len(writer.pages),
    )
