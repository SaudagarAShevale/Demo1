from __future__ import annotations

from io import BytesIO
import os
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

from openpyxl import Workbook, load_workbook
from pypdf import PdfReader, PdfWriter

from components.panelboard.excel_ops import (
    clear_summary_sheet,
    import_summary,
    is_rating_range,
    parse_breaker,
    read_summary_grid,
    refresh_database,
    remove_duplicates,
    save_excel,
    update_summary_grid,
)
from components.panelboard.matching import clear_match_results, read_match_results, run_matching
from components.panelboard.pdf_ops import _synced_file, merge_pdfs


def workbook_bytes(workbook: Workbook) -> bytes:
    stream = BytesIO()
    workbook.save(stream)
    return stream.getvalue()


class ExcelWorkflowTests(unittest.TestCase):
    def test_clear_summary_sheet_preserves_database_and_source_data(self):
        workbook = Workbook()
        curves = workbook.active
        curves.title = "Curve Data"
        curves["A1"] = "GHB"
        summary = workbook.create_sheet("Summary")
        summary["A1"] = "Sheet/Column: E"
        summary["A2"] = "Old schedule data"
        original_data = workbook_bytes(workbook)

        fresh_data = clear_summary_sheet(original_data, "database.xlsx")
        fresh_workbook = load_workbook(BytesIO(fresh_data), data_only=True)
        original_workbook = load_workbook(BytesIO(original_data), data_only=True)

        self.assertNotIn("Summary", fresh_workbook.sheetnames)
        self.assertEqual(fresh_workbook["Curve Data"]["A1"].value, "GHB")
        self.assertEqual(original_workbook["Summary"]["A2"].value, "Old schedule data")
        with self.assertRaises(ValueError):
            read_summary_grid(fresh_data, "database.xlsx")

    def test_clear_only_summary_workbook_remains_valid(self):
        workbook = Workbook()
        workbook.active.title = "Summary"
        workbook.active["A1"] = "Old schedule data"

        fresh_data = clear_summary_sheet(workbook_bytes(workbook), "database.xlsx")
        fresh_workbook = load_workbook(BytesIO(fresh_data), data_only=True)

        self.assertNotIn("Summary", fresh_workbook.sheetnames)
        self.assertTrue(fresh_workbook.active.sheet_state == "visible")

    def test_parse_breaker_quantity_x_and_trip_type(self):
        parsed = parse_breaker("Qty 3 x PDG23P0100, Frame 2, 3P, 100A, PXR 20")
        self.assertIsNotNone(parsed)
        self.assertEqual(parsed[0], "PDG23P0100")
        self.assertEqual(parsed[2], "3")
        self.assertEqual(parsed[4], "PXR 20")

    def test_rating_range_validation(self):
        self.assertTrue(is_rating_range("100-400 A"))
        self.assertFalse(is_rating_range("400-100"))
        self.assertFalse(is_rating_range("100/200"))

    def test_import_summary_builds_expected_sections(self):
        database = Workbook()
        database.active.title = "Curve Data"
        source = Workbook()
        schedule = source.active
        schedule.title = "Panel Data"
        schedule["A1"] = "Item No"
        schedule["E2"] = "Qty 2 x PDG23P0100, GHB, 3P, 100A, TM"
        schedule["I2"] = "Meter: PXM1000"
        progress_values = []
        result = import_summary(
            workbook_bytes(database),
            "database.xlsx",
            workbook_bytes(source),
            "schedule.xlsx",
            "Panel Data",
            progress_callback=lambda percent, _: progress_values.append(percent),
        )
        imported = load_workbook(BytesIO(result.data), data_only=True)
        summary = imported["Summary"]
        self.assertEqual(summary["A1"].value, "Sheet/Column: E")
        self.assertEqual(summary["A3"].value, "PDG23P0100")
        self.assertEqual(summary["A3"].value, summary.cell(3, 1).value)
        self.assertTrue(any("Sheet/Column: I" == summary.cell(row, 1).value for row in range(1, summary.max_row + 1)))
        self.assertEqual(progress_values[0], 0)
        self.assertEqual(progress_values[-1], 100)
        self.assertEqual(progress_values, sorted(progress_values))

    def test_summary_grid_edits_are_saved_without_replacing_unchanged_cells(self):
        workbook = Workbook()
        summary = workbook.active
        summary.title = "Summary"
        summary.append(["Sheet/Column: E"])
        summary.append(["Frame Type", "Trip Rating (A)"])
        summary.append(["GHB", "100A"])
        summary["B3"].hyperlink = "https://example.test/curve.pdf"
        original_data = workbook_bytes(workbook)
        columns, original_rows = read_summary_grid(original_data, "database.xlsx")
        edited_rows = [row[:] for row in original_rows]
        edited_rows[2][1] = "150A"
        progress_values = []

        updated_data, changed = update_summary_grid(
            original_data,
            "database.xlsx",
            original_rows,
            edited_rows,
            progress_callback=lambda percent, _: progress_values.append(percent),
        )
        updated = load_workbook(BytesIO(updated_data))["Summary"]
        self.assertEqual(columns[:2], ["A", "B"])
        self.assertEqual(changed, 1)
        self.assertEqual(updated["B3"].value, "150A")
        self.assertEqual(updated["B3"].hyperlink, None)
        self.assertEqual(updated["A3"].value, "GHB")
        self.assertEqual(progress_values[0], 0)
        self.assertEqual(progress_values[-1], 100)
        self.assertEqual(progress_values, sorted(progress_values))

    def test_deduplicate_removes_catalog_and_duplicate_across_sections(self):
        workbook = Workbook()
        summary = workbook.active
        summary.title = "Summary"
        for letter in ("E", "F"):
            summary.append([f"Sheet/Column: {letter}"])
            summary.append(["Catalog Number", "Frame Type", "Number of Poles", "Trip Rating (A)", "Trip Unit Type", "Amps"])
            summary.append(["Cat1", "GHB", "3", "100", "TM", "100"])
            if letter == "E":
                summary.append([])
        progress_values = []
        cleaned, duplicates, _ = remove_duplicates(
            workbook_bytes(workbook),
            "database.xlsx",
            progress_callback=lambda percent, _: progress_values.append(percent),
        )
        updated = load_workbook(BytesIO(cleaned), data_only=True)["Summary"]
        self.assertEqual(duplicates, 1)
        headers = [updated.cell(row, 1).value for row in range(1, updated.max_row + 1)]
        self.assertIn("Frame Type", headers)
        self.assertNotIn("Catalog Number", headers)
        self.assertEqual(progress_values[0], 0)
        self.assertEqual(progress_values[-1], 100)
        self.assertEqual(progress_values, sorted(progress_values))

    def test_refresh_creates_hidden_range_frame_index(self):
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "Curve Data"
        worksheet.append(["Frame Type", "Trip Rating (A)", "Book mark Name", "PDF Path"])
        worksheet.append(["GHB / GHC", "100–400 A", "GHB curve", "https://example.test/curve.pdf"])
        progress_values = []
        refreshed, sheets, updated = refresh_database(
            workbook_bytes(workbook),
            "database.xlsx",
            progress_callback=lambda percent, _: progress_values.append(percent),
        )
        result = load_workbook(BytesIO(refreshed), data_only=True)
        self.assertEqual(sheets, 1)
        self.assertGreater(updated, 0)
        self.assertEqual(result["Refresh Data"].sheet_state, "hidden")
        self.assertEqual(result["Refresh Data"]["A2"].value, "GHB")
        self.assertEqual(progress_values[0], 0)
        self.assertEqual(progress_values[-1], 100)
        self.assertEqual(progress_values, sorted(progress_values))

    def test_refresh_keeps_summary_and_uses_new_curve_entries(self):
        database = Workbook()
        curves = database.active
        curves.title = "Curve Data"
        curves.append(["Frame Type", "No of poles", "Trip Rating (A)", "Type or trip unit", "Book mark Name", "Curve Destination Folder"])
        curves.append(["GHB", "3", "100", "TM", "GHB 100A curve", r"C:\docs\GHB-curve.pdf"])

        current = Workbook()
        summary = current.active
        summary.title = "Summary"
        summary.append(["Sheet/Column: E"])
        summary.append(["Frame Type", "Number of Poles", "Trip Rating (A)", "Trip Unit Type", "Amps"])
        summary.append(["GHB", "3", "100A", "TM", "100A"])

        refreshed, _, _ = refresh_database(
            workbook_bytes(database),
            "database.xlsx",
            preserve_summary_data=workbook_bytes(current),
        )
        matched = run_matching(refreshed, "database.xlsx", "IL")
        self.assertIn(
            "Matched",
            {row["Match Status"] for row in read_match_results(matched.data, "database.xlsx")},
        )
        summary_after = load_workbook(BytesIO(matched.data), data_only=True)["Summary"]
        self.assertEqual(summary_after["A3"].value, "GHB")


class MatchingTests(unittest.TestCase):
    def test_clear_match_results_preserves_schedule_and_removes_generated_rows(self):
        workbook = Workbook()
        summary = workbook.active
        summary.title = "Summary"
        summary.append(["Sheet/Column: E"])
        summary.append(
            [
                "Frame Type",
                "Number of Poles",
                "Trip Rating (A)",
                "Trip Unit Type",
                "Amps",
                "Match Status",
                "Match Found",
                "Matched Sheet",
                "Frame Match",
                "Book mark Name",
                "Curve Destination Folder",
                "Match Reason",
            ]
        )
        summary.append(
            [
                "GHB",
                "3",
                "100A",
                "TM",
                "100A",
                "Matched",
                "Match Found",
                "Curve Data",
                "GHB",
                "GHB 100A",
                r"C:\docs\GHB.pdf",
                "Exact frame match",
            ]
        )
        summary.append(
            [
                None,
                None,
                None,
                None,
                None,
                "Frame Instruction",
                "Instruction Found",
                "Doc_Instruction",
                "GHB",
                "GHB instruction",
                r"C:\docs\GHB-instruction.pdf",
                "Frame instruction",
            ]
        )

        cleared = clear_match_results(workbook_bytes(workbook), "database.xlsx")
        updated = load_workbook(BytesIO(cleared), data_only=True)["Summary"]

        self.assertEqual(read_match_results(cleared, "database.xlsx"), [])
        self.assertEqual(updated["A3"].value, "GHB")
        self.assertEqual(updated["B3"].value, "3")
        self.assertEqual(updated["F2"].value, "Match Status")
        self.assertIsNone(updated["F3"].value)
        self.assertEqual(updated.max_row, 3)

    def test_match_results_preview_separates_matched_and_unmatched_rows(self):
        workbook = Workbook()
        curves = workbook.active
        curves.title = "Curve Data"
        curves.append(["Frame Type", "Number of Poles", "Trip Rating (A)", "Type or trip unit", "Book mark Name", "Curve Destination Folder"])
        curves.append(["GHB", "3", "100", "TM", "GHB 100A curve", r"C:\docs\GHB-curve.pdf"])
        summary = workbook.create_sheet("Summary")
        summary.append(["Sheet/Column: E"])
        summary.append(["Frame Type", "Number of Poles", "Trip Rating (A)", "Trip Unit Type", "Amps"])
        summary.append(["GHB", "3", "100A", "TM", "100A"])
        summary.append(["GHQ", "1", "20A", "TM", "20A"])

        progress_values = []
        result = run_matching(
            workbook_bytes(workbook),
            "database.xlsx",
            "IL",
            progress_callback=lambda percent, _: progress_values.append(percent),
        )
        preview = read_match_results(result.data, "database.xlsx")
        statuses = {row["Match Status"] for row in preview}
        self.assertIn("Matched", statuses)
        self.assertIn("Unmatched", statuses)
        unmatched = next(row for row in preview if row["Match Status"] == "Unmatched")
        self.assertIn("frame alias", unmatched["Match Reason"])
        self.assertEqual(progress_values[0], 0)
        self.assertEqual(progress_values[-1], 100)
        self.assertEqual(progress_values, sorted(progress_values))

    def test_formula_backed_curve_rating_uses_cached_value(self):
        workbook = Workbook()
        curves = workbook.active
        curves.title = "Curve Data"
        curves.append(["Frame Type", "Number of Poles", "Trip Rating (A)", "Type or trip unit", "Book mark Name", "Curve Destination Folder"])
        curves.append(["GHB", "3", '="15-100"', "TM", "GHB 3P 15-100A curve", r"C:\docs\GHB-curve.pdf"])
        summary = workbook.create_sheet("Summary")
        summary.append(["Sheet/Column: E"])
        summary.append(["Frame Type", "Number of Poles", "Trip Rating (A)", "Trip Unit Type", "Amps"])
        summary.append(["GHB", "3", "100A", "TMTU", "100A"])
        docs = workbook.create_sheet("Doc_Instruction")
        docs.append(["Frame Type", "Book mark Name", "Frame Destination Folder"])
        docs.append(["GHB", "GHB instruction", r"C:\docs\GHB-manual.pdf"])

        data = workbook_bytes(workbook)
        with zipfile.ZipFile(BytesIO(data), "r") as source:
            files = {name: source.read(name) for name in source.namelist()}
        namespace = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        sheet = ET.fromstring(files["xl/worksheets/sheet1.xml"])
        rating = sheet.find(".//x:c[@r='C2']", namespace)
        self.assertIsNotNone(rating)
        rating.set("t", "str")
        cached_value = rating.find("x:v", namespace)
        if cached_value is None:
            cached_value = ET.SubElement(rating, f"{{{namespace['x']}}}v")
        cached_value.text = "15-100"
        files["xl/worksheets/sheet1.xml"] = ET.tostring(sheet, encoding="utf-8", xml_declaration=True)
        cached_data = BytesIO()
        with zipfile.ZipFile(cached_data, "w", zipfile.ZIP_DEFLATED) as target:
            for name, content in files.items():
                target.writestr(name, content)

        original_data = cached_data.getvalue()
        refreshed_data, _, _ = refresh_database(original_data, "database.xlsx")
        result = run_matching(
            refreshed_data,
            "database.xlsx",
            "IL",
            lookup_data=original_data,
        )
        updated = load_workbook(BytesIO(result.data), data_only=True)["Summary"]
        calculation = load_workbook(BytesIO(refreshed_data)).calculation
        self.assertTrue(calculation.fullCalcOnLoad)
        self.assertTrue(calculation.forceFullCalc)
        self.assertEqual(result.unmatched, 0)
        self.assertEqual(updated.cell(3, 6).value, "Matched")
        self.assertEqual(updated.cell(3, 10).value, "GHB 3P 15-100A curve")

    def test_electronic_rating_options_match_bookmark_rating(self):
        workbook = Workbook()
        curves = workbook.active
        curves.title = "Frame 2"
        curves.append(["Frame Type", "No of poles", "Trip Rating (A)", "Type or trip unit", "Book mark Name", "Curve Destination Folder"])
        curves.append(["Frame 2", "3", "200", "PXR 10", "Frame 2 3P 225A PXR 10 LSI Trip Curve", r"C:\docs\225A.pdf"])
        curves.append(["Frame 2", "3", "100", "PXR 10", "Frame 2 3P 100A PXR 10 LSI Trip Curve", r"C:\docs\100A.pdf"])
        summary = workbook.create_sheet("Summary")
        summary.append(["Sheet/Column: E"])
        summary.append(["Catalog Number", "Frame Type", "Number of Poles", "Trip Rating (A)", "Trip Unit Type", "Amps"])
        summary.append(["PDG23M0200", "Frame 2", "3", "200A", "PXR10 LSI", "225A"])
        summary.append(["PDG23M0015", "Frame 2", "3", "15A", "PXR10 LSI", "100A / 225A"])

        result = run_matching(workbook_bytes(workbook), "database.xlsx", "IL")
        matches = [
            row
            for row in read_match_results(result.data, "database.xlsx")
            if row.get("Catalog Number")
        ]

        self.assertEqual([row["Match Status"] for row in matches], ["Matched", "Matched"])
        self.assertIn("225A", matches[0]["Book mark Name"])
        self.assertIn("selectable slash/comma rating", matches[1]["Match Reason"])

    def test_strict_curve_match_and_frame_instruction(self):
        workbook = Workbook()
        curves = workbook.active
        curves.title = "Curve Data"
        curves.append(["Frame Type", "Number of Poles", "Trip Rating (A)", "Type or trip unit", "Book mark Name", "Curve Destination Folder"])
        curves.append(["GHB", "3", "100", "TM", "GHB 100A curve", r"C:\docs\GHB-curve.pdf"])
        docs = workbook.create_sheet("Doc_Instruction")
        docs.append(["Frame Type", "Book mark Name", "Frame Destination Folder"])
        docs.append(["GHB", "GHB instruction", r"C:\docs\GHB-manual.pdf"])
        summary = workbook.create_sheet("Summary")
        summary.append(["Sheet/Column: E"])
        summary.append(["Catalog Number", "Frame Type", "Number of Poles", "Trip Rating (A)", "Trip Unit Type", "Amps"])
        summary.append(["PDG23P0100", "GHB", "3", "100", "TM", "100"])
        result = run_matching(workbook_bytes(workbook), "database.xlsx", "IL")
        updated = load_workbook(BytesIO(result.data), data_only=True)["Summary"]
        self.assertEqual(result.unmatched, 0)
        self.assertEqual(updated.cell(3, 7).value, "Matched")
        self.assertEqual(updated.cell(3, 11).value, "GHB 100A curve")
        self.assertEqual(updated.cell(4, 7).value, "Frame Instruction")
        self.assertEqual(updated.cell(4, 2).value, "GHB")
        self.assertEqual(updated.cell(4, 11).value, "GHB instruction")

    def test_instruction_row_insertion_preserves_each_match_link(self):
        workbook = Workbook()
        curves = workbook.active
        curves.title = "Curve Data"
        curves.append(["Frame Type", "Number of Poles", "Trip Rating (A)", "Type or trip unit", "Book mark Name", "Curve Destination Folder"])
        curves.append(["GHB", "3", "100", "TM", "GHB 100A curve", r"C:\docs\GHB-100.pdf"])
        curves.append(["GHB", "3", "200", "TM", "GHB 200A curve", r"C:\docs\GHB-200.pdf"])
        docs = workbook.create_sheet("Doc_Instruction")
        docs.append(["Frame Type", "Book mark Name", "Frame Destination Folder"])
        docs.append(["GHB", "GHB instruction", r"C:\docs\GHB-instruction.pdf"])
        summary = workbook.create_sheet("Summary")
        summary.append(["Sheet/Column: E"])
        summary.append(["Catalog Number", "Frame Type", "Number of Poles", "Trip Rating (A)", "Trip Unit Type", "Amps"])
        summary.append(["PDG23P0100", "GHB", "3", "100", "TM", "100"])
        summary.append(["PDG23P0200", "GHB", "3", "200", "TM", "200"])

        result = run_matching(workbook_bytes(workbook), "database.xlsx", "IL")
        updated = load_workbook(BytesIO(result.data))["Summary"]
        rows_by_status = {}
        for row in range(3, updated.max_row + 1):
            status = updated.cell(row, 7).value
            if status in {"Matched", "Frame Instruction"}:
                rows_by_status[(status, updated.cell(row, 11).value)] = row

        expected_links = {
            ("Matched", "GHB 100A curve"): r"C:\docs\GHB-100.pdf",
            ("Frame Instruction", "GHB instruction"): r"C:\docs\GHB-instruction.pdf",
            ("Matched", "GHB 200A curve"): r"C:\docs\GHB-200.pdf",
        }
        for key, expected_link in expected_links.items():
            row = rows_by_status[key]
            self.assertEqual(updated.cell(row, 12).hyperlink.target, expected_link)

    def test_meter_and_spd_on_same_source_row_are_matched_separately(self):
        workbook = Workbook()
        workbook.remove(workbook.active)
        instructions = workbook.create_sheet("Meters Instruction")
        instructions.append(["Book mark Name", "Items Destination Folder"])
        instructions.append(["Eaton Power Xpert Meter 1000 User Manual", r"C:\docs\meter.pdf"])
        instructions.append(["Eaton Integrated SPD Series Instructions", r"C:\docs\spd.pdf"])
        summary = workbook.create_sheet("Summary")
        summary.append(["Sheet/Column: I"])
        summary.append(["Meter Number", "SPD Number"])
        summary.append(["PXM1000", "SPD unit"])
        summary.append(["PXM9999", None])
        result = run_matching(workbook_bytes(workbook), "database.xlsx", "IL")
        updated = load_workbook(BytesIO(result.data), data_only=True)["Summary"]
        statuses = [
            updated.cell(row, 3).value
            for row in range(3, updated.max_row + 1)
            if updated.cell(row, 3).value == "Matched"
        ]
        self.assertEqual(len(statuses), 2)
        matches = read_match_results(result.data, "database.xlsx")
        meter_match = next(row for row in matches if row.get("Meter Number") == "PXM1000")
        spd_match = next(row for row in matches if row.get("SPD Number") == "SPD unit")
        meter_miss = next(row for row in matches if row.get("Meter Number") == "PXM9999")
        self.assertEqual(meter_match["Match Status"], "Matched")
        self.assertEqual(spd_match["Match Status"], "Matched")
        self.assertEqual(meter_miss["Match Status"], "Unmatched")


class PdfWorkflowTests(unittest.TestCase):
    def test_bookmarks_target_each_source_pdf_first_page_with_divider_pages(self):
        def make_pdf(page_count: int, width: int) -> bytes:
            writer = PdfWriter()
            for _ in range(page_count):
                writer.add_blank_page(width=width, height=100)
            output = BytesIO()
            writer.write(output)
            return output.getvalue()

        with tempfile.TemporaryDirectory() as folder:
            document_paths = [
                os.path.join(folder, name)
                for name in ("doc-a.pdf", "doc-b.pdf", "divider.pdf")
            ]
            for path, pdf_data in zip(
                document_paths,
                (make_pdf(2, 100), make_pdf(3, 200), make_pdf(1, 50)),
            ):
                with open(path, "wb") as target:
                    target.write(pdf_data)

            workbook = Workbook()
            summary = workbook.active
            summary.title = "Summary"
            summary.append(["Sheet/Column: E"])
            summary.append(["Match Status", "Book mark Name", "Curve Destination Folder"])
            summary.append(["Matched", "Doc A", document_paths[0]])
            summary.append(["Matched", "Doc B", document_paths[1]])
            divider = workbook.create_sheet("Divider")
            divider.append(["Frame Destination Folder"])
            divider.append([document_paths[2]])

            result = merge_pdfs(workbook_bytes(workbook), "database.xlsx")

        merged_reader = PdfReader(BytesIO(result.pdf_data))
        self.assertEqual(result.selected_count, 2)
        self.assertEqual(result.page_count, 7)
        destinations = {
            item.title: merged_reader.get_destination_page_number(item)
            for item in merged_reader.outline
        }
        self.assertEqual(len(merged_reader.pages), 7)
        self.assertEqual(
            merged_reader.pages[destinations["Doc A"]].mediabox.width,
            100,
        )
        self.assertEqual(
            merged_reader.pages[destinations["Doc B"]].mediabox.width,
            200,
        )

    def test_merge_deduplicates_and_adds_bookmark(self):
        pdf_writer = PdfWriter()
        pdf_writer.add_blank_page(width=100, height=100)
        pdf_stream = BytesIO()
        pdf_writer.write(pdf_stream)
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, "manual.pdf")
            with open(path, "wb") as target:
                target.write(pdf_stream.getvalue())

            workbook = Workbook()
            summary = workbook.active
            summary.title = "Summary"
            summary.append(["Sheet/Column: E"])
            summary.append(["Match Status", "Book mark Name", "Curve Destination Folder"])
            summary.append(["Matched", "GHB instruction", path])
            summary.append(["Matched", "GHB instruction", path])
            progress_values = []
            result = merge_pdfs(
                workbook_bytes(workbook),
                "database.xlsx",
                progress_callback=lambda percent, _: progress_values.append(percent),
            )

        self.assertEqual(result.merged, 1)
        self.assertEqual(result.duplicates, 1)
        self.assertEqual(result.selected_count, 2)
        self.assertEqual(result.page_count, 1)
        self.assertIsNotNone(result.pdf_data)
        merged_reader = PdfReader(BytesIO(result.pdf_data))
        self.assertEqual(len(merged_reader.pages), 1)
        self.assertTrue(merged_reader.outline)
        self.assertEqual(progress_values[0], 0)
        self.assertEqual(progress_values[-1], 100)
        self.assertEqual(progress_values, sorted(progress_values))

    def test_merge_prefers_summary_link_value_over_stale_hyperlink(self):
        def make_pdf(width: int) -> bytes:
            writer = PdfWriter()
            writer.add_blank_page(width=width, height=100)
            output = BytesIO()
            writer.write(output)
            return output.getvalue()

        with tempfile.TemporaryDirectory() as folder:
            correct_path = os.path.join(folder, "correct.pdf")
            stale_path = os.path.join(folder, "stale.pdf")
            for path, pdf_data in (
                (correct_path, make_pdf(100)),
                (stale_path, make_pdf(200)),
            ):
                with open(path, "wb") as target:
                    target.write(pdf_data)

            workbook = Workbook()
            summary = workbook.active
            summary.title = "Summary"
            summary.append(["Sheet/Column: E"])
            summary.append(["Match Status", "Book mark Name", "Curve Destination Folder"])
            summary.append(["Matched", "Correct document", correct_path])
            summary["C3"].hyperlink = stale_path

            result = merge_pdfs(workbook_bytes(workbook), "database.xlsx")

        merged_reader = PdfReader(BytesIO(result.pdf_data))
        self.assertEqual(result.merged, 1)
        self.assertEqual(merged_reader.pages[0].mediabox.width, 100)

    def test_power_xpert_release_trip_unit_doc_follows_power_defense_curves(self):
        pdf_writer = PdfWriter()
        pdf_writer.add_blank_page(width=100, height=100)
        pdf_stream = BytesIO()
        pdf_writer.write(pdf_stream)

        release_doc = (
            "Eaton Power Xpert Release Trip Units For Power Defense "
            "Circuit Breaker Instructions"
        )
        entries = [release_doc]
        for frame in range(6, 0, -1):
            entries.extend(
                (
                    f"Eaton Power Defense Frame {frame} Breaker Instructions",
                    f"Power Defense Frame {frame} 3P 100A Trip Curve",
                )
            )
        entries.append("Eaton GHB Breaker Instructions")

        with tempfile.TemporaryDirectory() as folder:
            workbook = Workbook()
            summary = workbook.active
            summary.title = "Summary"
            summary.append(["Sheet/Column: E"])
            summary.append(["Match Status", "Book mark Name", "Curve Destination Folder"])
            for index, bookmark in enumerate(entries):
                path = os.path.join(folder, f"{index}.pdf")
                with open(path, "wb") as target:
                    target.write(pdf_stream.getvalue())
                summary.append(["Matched", bookmark, path])

            result = merge_pdfs(workbook_bytes(workbook), "database.xlsx")

        merged_reader = PdfReader(BytesIO(result.pdf_data))
        titles = [item.title for item in merged_reader.outline]
        expected = []
        for frame in range(6, 0, -1):
            expected.extend(
                (
                    f"Eaton Power Defense Frame {frame} Breaker Instructions",
                    f"Power Defense Frame {frame} 3P 100A Trip Curve",
                )
            )
        expected.extend((release_doc, "Eaton GHB Breaker Instructions"))
        self.assertEqual(titles, expected)

    def test_sharepoint_url_uses_pdf_from_synced_library_folder(self):
        pdf_writer = PdfWriter()
        pdf_writer.add_blank_page(width=100, height=100)
        pdf_stream = BytesIO()
        pdf_writer.write(pdf_stream)

        with tempfile.TemporaryDirectory() as folder:
            local_path = os.path.join(folder, "Frame 4", "curve.pdf")
            os.makedirs(os.path.dirname(local_path))
            with open(local_path, "wb") as target:
                target.write(pdf_stream.getvalue())

            workbook = Workbook()
            summary = workbook.active
            summary.title = "Summary"
            summary.append(["Sheet/Column: E"])
            summary.append(["Match Status", "Book mark Name", "Curve Destination Folder"])
            summary.append(
                [
                    "Matched",
                    "Frame 4 curve",
                    "https://eaton.sharepoint.com/sites/test/Shared%20Documents/TST/"
                    "20.Reference/Breaker%20Curves%20Database%20for%20Kaizen/"
                    "Frame%204/curve.pdf?web=1",
                ]
            )
            result = merge_pdfs(
                workbook_bytes(workbook),
                "database.xlsx",
                local_pdf_root=folder,
            )

        self.assertEqual(result.merged, 1)
        self.assertEqual(result.failures, ())
        self.assertEqual(len(PdfReader(BytesIO(result.pdf_data)).pages), 1)

    def test_sharepoint_url_cannot_escape_synced_library_folder(self):
        with tempfile.TemporaryDirectory() as folder:
            root = os.path.join(folder, "library")
            os.mkdir(root)
            outside_file = os.path.join(folder, "outside.pdf")
            with open(outside_file, "wb") as target:
                target.write(b"not a PDF")
            url = (
                "https://eaton.sharepoint.com/Breaker%20Curves%20Database%20for%20Kaizen/"
                "../outside.pdf"
            )

            self.assertEqual(_synced_file(url, root), "")


if __name__ == "__main__":
    unittest.main()
