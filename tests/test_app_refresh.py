from __future__ import annotations

from io import BytesIO
from pathlib import Path
import unittest

from openpyxl import Workbook
from streamlit.testing.v1 import AppTest

from components.panelboard.excel_ops import read_summary_grid
from components.panelboard.matching import read_match_results


APP_PATH = Path(__file__).resolve().parents[1] / "app.py"


class RefreshUiTests(unittest.TestCase):
    def test_new_dashboard_session_clears_previous_workflow_state(self):
        workbook = Workbook()
        workbook.active.title = "Summary"
        workbook.active["A1"] = "Old schedule data"
        stream = BytesIO()
        workbook.save(stream)

        app = AppTest.from_file(str(APP_PATH), default_timeout=30)
        app.session_state["current_workbook"] = stream.getvalue()
        app.session_state["current_filename"] = "old.xlsx"
        app.session_state["last_pdf"] = b"stale-pdf"
        app.run()

        self.assertFalse(app.exception)
        self.assertTrue(any(button.key == "open_panelboard" for button in app.button))
        self.assertTrue(any(button.key == "open_swdb" for button in app.button))
        self.assertNotIn("last_pdf", app.session_state)
        self.assertNotEqual(app.session_state.get("current_filename"), "old.xlsx")

        next(button for button in app.button if button.key == "open_panelboard").click().run()
        self.assertFalse(app.exception)
        self.assertEqual(app.session_state["active_tool"], "panelboard")
        self.assertTrue(any(button.key == "open_history" for button in app.button))
        current_data = app.session_state.get("current_workbook")
        if current_data:
            with self.assertRaises(ValueError):
                read_summary_grid(
                    current_data,
                    app.session_state["current_filename"],
                )
        next(button for button in app.button if button.key == "back_to_tools").click().run()
        self.assertFalse(app.exception)
        self.assertEqual(app.session_state["active_tool"], "home")
        self.assertTrue(any(button.key == "open_panelboard" for button in app.button))

    def test_refresh_button_clears_schedule_summary_and_match_preview(self):
        workbook = Workbook()
        curves = workbook.active
        curves.title = "Curve Data"
        curves.append(["Frame Type", "Trip Rating (A)", "Book mark Name", "PDF Path"])
        curves.append(["GHB", "100", "GHB curve", r"C:\docs\curve.pdf"])
        summary = workbook.create_sheet("Summary")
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
                "GHB curve",
                r"C:\docs\curve.pdf",
                "Previous match",
            ]
        )
        stream = BytesIO()
        workbook.save(stream)

        app = AppTest.from_file(str(APP_PATH), default_timeout=30).run()
        next(button for button in app.button if button.key == "open_panelboard").click().run()
        app.session_state["database_path_autoload_checked"] = True
        app.session_state["current_workbook"] = stream.getvalue()
        app.session_state["current_filename"] = "test.xlsx"
        app.session_state["last_pdf"] = b"stale-pdf"
        app.session_state["database_source_path"] = None
        app.session_state["database_source_fingerprint"] = None
        app.run()
        self.assertFalse(app.exception)

        next(button for button in app.button if button.key == "refresh").click().run()

        self.assertFalse(app.exception)
        with self.assertRaises(ValueError):
            read_summary_grid(app.session_state["current_workbook"], "test.xlsx")
        with self.assertRaises(ValueError):
            read_match_results(app.session_state["current_workbook"], "test.xlsx")
        self.assertNotIn("last_pdf", app.session_state)
        self.assertTrue(
            any("previous Summary and match results were cleared" in success.value for success in app.success)
        )
        self.assertEqual(len(app.get("progress")), 0)

        next(button for button in app.button if button.key == "refresh").click().run()
        self.assertFalse(app.exception)
        self.assertTrue(
            any("Database refresh complete" in success.value for success in app.success)
        )
        self.assertEqual(len(app.get("progress")), 0)


if __name__ == "__main__":
    unittest.main()
