import base64
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from desktop_app import DesktopApi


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

