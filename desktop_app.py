from __future__ import annotations

import base64
import binascii
import ctypes
import os
import queue
import sqlite3
import socket
import sys
import threading
import time
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any

import uvicorn


HOST = "127.0.0.1"
PORT = 8000
URL = f"http://{HOST}:{PORT}/"
APP_NAME = "AttendancePayroll"


class DesktopApi:
    def save_report(self, filename: str, encoded_content: str) -> dict[str, Any]:
        if not filename or not encoded_content:
            raise ValueError("The report filename and content are required.")
        try:
            contents = base64.b64decode(encoded_content, validate=True)
        except (binascii.Error, ValueError) as error:
            raise ValueError("The report data could not be decoded.") from error
        if not contents:
            raise ValueError("The Excel report is empty.")

        import webview

        if not webview.windows:
            raise RuntimeError("The desktop save dialog is not ready.")
        suggested_name = Path(filename).name
        selected_paths = webview.windows[0].create_file_dialog(
            webview.FileDialog.SAVE,
            save_filename=suggested_name,
            file_types=("Excel workbook (*.xlsx)",),
        )
        if not selected_paths:
            return {"saved": False}

        destination = Path(selected_paths[0])
        if destination.suffix.casefold() != ".xlsx":
            destination = destination.with_suffix(".xlsx")
        destination.write_bytes(contents)
        return {"saved": True, "filename": destination.name}


class SplashScreen:
    def __init__(self) -> None:
        self._stop_event = threading.Event()
        self._ready_event = threading.Event()
        self._status_queue: queue.Queue[str] = queue.Queue()
        self._thread = threading.Thread(target=self._run, name="attendance-splash", daemon=True)
        self._root = None

    def start(self) -> None:
        self._thread.start()
        self._ready_event.wait(timeout=5)

    def set_status(self, message: str) -> None:
        self._status_queue.put(message)

    def stop(self) -> None:
        self._stop_event.set()

    def join(self) -> None:
        if self._thread.is_alive():
            self._thread.join(timeout=2)

    def _run(self) -> None:
        import tkinter as tk

        root = tk.Tk()
        root.title("Attendance & Payroll")
        root.overrideredirect(True)
        root.configure(background="#0B1F33")
        width, height = 560, 340
        x = (root.winfo_screenwidth() - width) // 2
        y = (root.winfo_screenheight() - height) // 2
        root.geometry(f"{width}x{height}+{x}+{y}")
        root.attributes("-topmost", True)

        canvas = tk.Canvas(
            root, width=width, height=height, background="#0B1F33",
            highlightthickness=0,
        )
        canvas.pack()
        canvas.create_rectangle(0, 0, 8, height, fill="#38B76A", outline="")

        canvas.create_oval(42, 42, 88, 88, fill="#173B5B", outline="#2C5677", width=2)
        canvas.create_text(65, 65, text="AP", fill="#9FE3B6", font=("Segoe UI", 13, "bold"))
        canvas.create_text(
            105, 50, anchor="w", text="LOCAL HR WORKSPACE",
            fill="#84A9C6", font=("Segoe UI", 9, "bold"),
        )
        canvas.create_text(
            105, 72, anchor="w", text="Attendance & Payroll",
            fill="#FFFFFF", font=("Segoe UI", 19, "bold"),
        )
        canvas.create_text(
            44, 125, anchor="w", text="Your workspace is getting ready",
            fill="#D6E4EF", font=("Segoe UI", 13),
        )
        canvas.create_text(
            44, 153, anchor="w", text="Attendance  ·  Leave  ·  Payroll",
            fill="#8EA9BE", font=("Segoe UI", 10),
        )

        days = ("M", "T", "W", "T", "F", "S")
        tile_ids = []
        for index, day in enumerate(days):
            left = 44 + index * 47
            canvas.create_text(
                left + 17, 210, text=day, fill="#8EA9BE",
                font=("Segoe UI", 9, "bold"),
            )
            tile_ids.append(canvas.create_rectangle(
                left, 226, left + 34, 260, fill="#173B5B", outline="#284B69", width=1,
            ))
        canvas.create_text(
            44, 294, anchor="w", text="Starting local attendance service…",
            fill="#AAC1D3", font=("Segoe UI", 10), tags="status",
        )
        bar_x1, bar_y1, bar_x2, bar_y2 = 44, 316, 516, 321
        canvas.create_rectangle(bar_x1, bar_y1, bar_x2, bar_y2, fill="#1D3A54", outline="")
        progress = canvas.create_rectangle(
            bar_x1, bar_y1, bar_x1 + 74, bar_y2, fill="#40C875", outline="",
        )

        phase = 0
        alpha = 0.0
        self._root = root

        def animate() -> None:
            nonlocal phase, alpha
            if self._stop_event.is_set():
                root.destroy()
                return

            try:
                status = self._status_queue.get_nowait()
            except queue.Empty:
                status = None
            if status:
                canvas.itemconfigure("status", text=status)

            phase += 1
            active_tile = (phase // 6) % len(tile_ids)
            for index, tile in enumerate(tile_ids):
                canvas.itemconfigure(
                    tile,
                    fill="#31A967" if index == active_tile else "#173B5B",
                    outline="#73D99C" if index == active_tile else "#284B69",
                )
            travel = bar_x2 - bar_x1 - 74
            progress_x = bar_x1 + ((phase * 5) % max(1, travel))
            canvas.coords(progress, progress_x, bar_y1, progress_x + 74, bar_y2)

            alpha = min(1.0, alpha + 0.12)
            try:
                root.attributes("-alpha", alpha)
            except tk.TclError:
                pass
            root.after(70, animate)

        root.update_idletasks()
        self._ready_event.set()
        root.after(0, animate)
        root.mainloop()


def runtime_root() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent


def user_data_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA")
    if not base:
        raise RuntimeError("Windows Local AppData is unavailable.")
    folder = Path(base) / APP_NAME
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def create_color_seed_database(source: Path, destination: Path) -> None:
    source_connection = sqlite3.connect(source)
    try:
        colors = source_connection.execute(
            "SELECT name, value FROM attendance_colors"
        ).fetchall()
    finally:
        source_connection.close()

    destination.parent.mkdir(parents=True, exist_ok=True)
    if destination.exists():
        destination.unlink()
    destination_connection = sqlite3.connect(destination)
    try:
        destination_connection.execute(
            "CREATE TABLE attendance_colors (name TEXT PRIMARY KEY, value TEXT NOT NULL)"
        )
        destination_connection.executemany(
            "INSERT INTO attendance_colors(name, value) VALUES(?, ?)", colors,
        )
        destination_connection.commit()
    finally:
        destination_connection.close()


def show_error(message: str) -> None:
    if sys.platform == "win32":
        ctypes.windll.user32.MessageBoxW(None, message, "Attendance & Payroll", 0x10)


def port_is_available() -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as listener:
        return listener.connect_ex((HOST, PORT)) != 0


def wait_for_server(server_thread: threading.Thread, timeout: float = 30) -> None:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if not server_thread.is_alive():
            raise RuntimeError("The local attendance server stopped before it was ready.")
        try:
            with urllib.request.urlopen(URL + "api/health", timeout=1) as response:
                if response.status == 200:
                    return
        except (urllib.error.URLError, TimeoutError, OSError):
            time.sleep(0.2)
    raise RuntimeError("The local attendance server did not start in time.")


def main() -> None:
    splash = SplashScreen()
    splash.start()
    try:
        splash.set_status("Preparing local data…")
        data_dir = user_data_dir()
        os.environ["ATTENDANCE_DB_PATH"] = str(data_dir / "attendance.db")
        shipped_db = runtime_root() / "attendance.db"
        user_db = data_dir / "attendance.db"
        if not user_db.exists() and shipped_db.exists():
            user_db.write_bytes(shipped_db.read_bytes())

        if not port_is_available():
            raise RuntimeError(
                "Port 8000 is already in use. Close the other app using that port, then try again."
            )

        splash.set_status("Loading attendance and payroll…")
        from app import app
        import webview

        splash.set_status("Starting local attendance service…")
        server = uvicorn.Server(uvicorn.Config(
            app, host=HOST, port=PORT, log_level="error", access_log=False,
        ))
        server_thread = threading.Thread(target=server.run, name="attendance-api", daemon=True)
        server_thread.start()
        wait_for_server(server_thread)

        splash.set_status("Opening your workspace…")
        window = webview.create_window(
            "Attendance & Payroll",
            URL,
            width=1280,
            height=850,
            min_size=(900, 600),
            text_select=True,
            js_api=DesktopApi(),
        )

        def stop_server() -> None:
            server.should_exit = True
            server_thread.join(timeout=10)

        window.events.closed += stop_server
        window.events.loaded += splash.stop
        try:
            webview.start(debug=False)
        finally:
            stop_server()
    except Exception as error:
        show_error(str(error))
        raise
    finally:
        splash.stop()
        splash.join()


if __name__ == "__main__":
    main()
