import base64
import sqlite3
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from desktop_app import DesktopApi, create_color_seed_database


class DesktopSeedDatabaseTests(unittest.TestCase):
    def test_seed_database_contains_saved_colors_but_no_uploaded_employee_data(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "source.db"
            destination = Path(folder) / "seed" / "attendance.db"
            connection = sqlite3.connect(source)
            connection.execute(
                "CREATE TABLE attendance_colors (name TEXT PRIMARY KEY, value TEXT NOT NULL)"
            )
            connection.execute(
                "INSERT INTO attendance_colors VALUES ('normal_in', '#123456')"
            )
            connection.execute("CREATE TABLE attendance_template (content BLOB)")
            connection.execute("INSERT INTO attendance_template VALUES (X'0102')")
            connection.execute("CREATE TABLE payroll (employee_id TEXT)")
            connection.execute("INSERT INTO payroll VALUES ('private-employee')")
            connection.commit()
            connection.close()

            create_color_seed_database(source, destination)

            connection = sqlite3.connect(destination)
            tables = {
                row[0] for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                )
            }
            colors = connection.execute(
                "SELECT name, value FROM attendance_colors"
            ).fetchall()
            connection.close()
            self.assertEqual(tables, {"attendance_colors"})
            self.assertEqual(colors, [("normal_in", "#123456")])


class SaveDialogWindow:
    def __init__(self, selection):
        self.selection = selection
        self.dialog_args = None

    def create_file_dialog(self, dialog_type, **kwargs):
        self.dialog_args = (dialog_type, kwargs)
        return self.selection


class DesktopReportDialogTests(unittest.TestCase):
    def test_save_dialog_uses_suggested_name_and_saves_user_selected_path(self):
        with tempfile.TemporaryDirectory() as folder:
            target = Path(folder) / "Renamed Attendance Report"
            window = SaveDialogWindow((str(target),))
            api = DesktopApi()
            webview = SimpleNamespace(
                FileDialog=SimpleNamespace(SAVE=30),
                windows=[window],
            )

            with patch.dict(sys.modules, {"webview": webview}):
                result = api.save_report(
                    "Nov 01 - Nov 30 Monthly Attendance.xlsx",
                    base64.b64encode(b"excel workbook bytes").decode("ascii"),
                )

            saved_path = target.with_suffix(".xlsx")
            self.assertEqual(result, {"saved": True, "filename": saved_path.name})
            self.assertEqual(saved_path.read_bytes(), b"excel workbook bytes")
            self.assertEqual(window.dialog_args[0], webview.FileDialog.SAVE)
            self.assertEqual(
                window.dialog_args[1]["save_filename"],
                "Nov 01 - Nov 30 Monthly Attendance.xlsx",
            )
            self.assertEqual(
                window.dialog_args[1]["file_types"],
                ("Excel workbook (*.xlsx)",),
            )

    def test_cancelled_save_dialog_does_not_create_a_file(self):
        window = SaveDialogWindow(None)
        api = DesktopApi()
        webview = SimpleNamespace(
            FileDialog=SimpleNamespace(SAVE=30),
            windows=[window],
        )

        with patch.dict(sys.modules, {"webview": webview}):
            result = api.save_report(
                "Nov 30 - Dec 05 Weekly Attendance.xlsx",
                base64.b64encode(b"excel workbook bytes").decode("ascii"),
            )

        self.assertEqual(result, {"saved": False})

