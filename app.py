from __future__ import annotations

import csv
import io
import os
import re
import sqlite3
import zipfile
from copy import copy
from calendar import month_abbr, monthrange
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import xlrd
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel
from pydantic import BaseModel, Field


ROOT = Path(__file__).resolve().parent
DB_PATH = Path(os.environ.get("ATTENDANCE_DB_PATH", Path(__file__).with_name("attendance.db")))
STATIC_PATH = ROOT / "static"
STATUS_FILL = {
    "IN": "C6EFCE",
    "OUT": "FCE4D6",
    "EARLY": "8B5A2B",
    "LATE": "8B5A2B",
    "A": "F4CCCC",
    "L": "548235",
    "O": "5B9BD5",
    "E": "FFF2CC",
}
DEFAULT_ATTENDANCE_COLORS = {
    "normal_in": "#C6EFCE",
    "normal_out": "#CABAAE",
    "late_early": "#8B5A2B",
    "overtime_in": "#C6EFCE",
    "overtime_out": "#CABAAE",
    "absent": "#F4CCCC",
    "leave": "#548235",
    "day_off": "#5B9BD5",
    "error": "#FFF2CC",
}
DEFAULT_WORKING_DAYS = {0, 1, 2, 3, 4, 5}
EARLY_OUT_GRACE_MINUTES = 5
OVERTIME_IN_BEFORE = time(7, 44, 59)
NORMAL_IN_START = time(7, 45)
LATE_IN_AFTER = time(8, 31)
OVERTIME_OUT_AFTER = time(17, 15)


def db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute(
        """CREATE TABLE IF NOT EXISTS leaves (
            id INTEGER PRIMARY KEY AUTOINCREMENT, employee_id TEXT NOT NULL,
            leave_type TEXT NOT NULL, start_date TEXT NOT NULL, end_date TEXT NOT NULL,
            paid INTEGER NOT NULL DEFAULT 1, note TEXT NOT NULL DEFAULT ''
        )"""
    )
    conn.execute(
        """CREATE TABLE IF NOT EXISTS overrides (
            employee_id TEXT NOT NULL, work_date TEXT NOT NULL, status TEXT,
            in_time TEXT, out_time TEXT, note TEXT NOT NULL DEFAULT '',
            PRIMARY KEY(employee_id, work_date)
        )"""
    )
    conn.execute(
        """CREATE TABLE IF NOT EXISTS payroll (
            employee_id TEXT PRIMARY KEY, monthly_salary REAL NOT NULL DEFAULT 0,
            currency TEXT NOT NULL DEFAULT '', workdays_per_month REAL NOT NULL DEFAULT 26,
            tax_deduction REAL NOT NULL DEFAULT 0, other_deductions REAL NOT NULL DEFAULT 0,
            working_days TEXT NOT NULL DEFAULT ''
        )"""
    )
    conn.execute(
        """CREATE TABLE IF NOT EXISTS attendance_colors (
            name TEXT PRIMARY KEY, value TEXT NOT NULL
        )"""
    )
    conn.execute(
        """CREATE TABLE IF NOT EXISTS attendance_template (
            id INTEGER PRIMARY KEY CHECK(id = 1), filename TEXT NOT NULL,
            content BLOB NOT NULL, updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        )"""
    )
    payroll_columns = {row["name"] for row in conn.execute("PRAGMA table_info(payroll)")}
    if "working_days" not in payroll_columns:
        conn.execute("ALTER TABLE payroll ADD COLUMN working_days TEXT NOT NULL DEFAULT ''")
    return conn


def get_attendance_colors() -> dict[str, str]:
    conn = db()
    stored = {row["name"]: row["value"] for row in
              conn.execute("SELECT name,value FROM attendance_colors").fetchall()}
    conn.close()
    return {**DEFAULT_ATTENDANCE_COLORS, **stored}


def save_attendance_colors(colors: dict[str, str]) -> dict[str, str]:
    normalized = {name: value.upper() for name, value in colors.items()}
    conn = db()
    conn.executemany(
        "INSERT INTO attendance_colors(name,value) VALUES(?,?) "
        "ON CONFLICT(name) DO UPDATE SET value=excluded.value",
        normalized.items(),
    )
    conn.commit()
    conn.close()
    return get_attendance_colors()


def get_saved_template() -> tuple[bytes, str] | None:
    conn = db()
    row = conn.execute("SELECT content,filename FROM attendance_template WHERE id=1").fetchone()
    conn.close()
    return (bytes(row["content"]), row["filename"]) if row else None


def save_attendance_template(filename: str, content: bytes) -> list[dict[str, Any]]:
    employees = extract_employees(content, filename, [])
    conn = db()
    conn.execute(
        """INSERT INTO attendance_template(id,filename,content,updated_at)
        VALUES(1,?,?,CURRENT_TIMESTAMP)
        ON CONFLICT(id) DO UPDATE SET filename=excluded.filename,
        content=excluded.content,updated_at=CURRENT_TIMESTAMP""",
        (filename, sqlite3.Binary(content)),
    )
    conn.executemany(
        """INSERT INTO payroll(employee_id,monthly_salary) VALUES(?,?)
        ON CONFLICT(employee_id) DO UPDATE SET monthly_salary=excluded.monthly_salary""",
        [(employee["id"], employee["salary"]) for employee in employees if employee.get("salary") is not None],
    )
    conn.commit()
    conn.close()
    return employees


def normalize_id(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if not text:
        return ""
    try:
        number = Decimal(text.replace(",", ""))
        if number.is_finite() and number == number.to_integral_value():
            return str(int(number))
        if number.is_finite():
            return format(number.normalize(), "f")
    except InvalidOperation:
        pass
    return re.sub(r"\s+", "", text).casefold()


def excel_id_value(value: Any) -> Any:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = Decimal(str(value))
        return int(number) if number == number.to_integral_value() else float(number)
    if isinstance(value, str):
        try:
            number = Decimal(value.strip().replace(",", ""))
            if number.is_finite():
                return int(number) if number == number.to_integral_value() else float(number)
        except InvalidOperation:
            pass
    return value


def is_numeric_id(value: Any) -> bool:
    try:
        return Decimal(normalize_id(value)).is_finite()
    except InvalidOperation:
        return False


def parse_datetime(value: Any, epoch: datetime | None = None) -> datetime | None:
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, date):
        return datetime.combine(value, time.min)
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            return from_excel(value, epoch or datetime(1899, 12, 30))
        except (OverflowError, ValueError):
            return None
    raw = str(value or "").strip()
    if not raw:
        return None
    formats = (
        "%m/%d/%Y %I:%M:%S %p",
        "%m/%d/%Y %I:%M %p",
        "%m/%d/%Y %H:%M:%S",
        "%m/%d/%Y %H:%M",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%dT%H:%M",
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M",
    )
    for fmt in formats:
        try:
            return datetime.strptime(raw, fmt)
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(raw.replace("Z", "+00:00")).replace(tzinfo=None)
    except ValueError:
        return None


def infer_punch_date(value: Any) -> date | None:
    raw = str(value or "").strip()
    for candidate, fmt in (
        (raw[:10], "%m/%d/%Y"),
        (raw[:10], "%Y-%m-%d"),
        (raw[:10], "%d/%m/%Y"),
    ):
        try:
            return datetime.strptime(candidate, fmt).date()
        except ValueError:
            continue
    return None


def normalize_header(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value or "").strip().casefold())


def parse_rows(rows: list[list[Any]], epoch: datetime | None = None) -> tuple[list[dict[str, Any]], list[str]]:
    header_row = -1
    pairs: list[tuple[int, int]] = []
    for row_index, row in enumerate(rows[:30]):
        values = [normalize_header(value) for value in row]
        id_columns = [i for i, value in enumerate(values) if value in {"no", "id", "employeeid", "number", "cardno"}]
        time_columns = [i for i, value in enumerate(values) if value in {"datetime", "punchdatetime", "timestamp"}]
        found = []
        for id_column in id_columns:
            next_id = min((column for column in id_columns if column > id_column), default=len(values))
            time_column = next((column for column in time_columns if id_column < column < next_id), None)
            if time_column is not None:
                found.append((id_column, time_column))
        if found:
            header_row, pairs = row_index, found
            break
    if header_row < 0:
        raise ValueError("No matching 'No.' and 'Date/Time' column pair was found in the upload.")

    punches: list[dict[str, Any]] = []
    warnings: list[str] = []
    malformed = 0
    for row_number, row in enumerate(rows[header_row + 1 :], start=header_row + 2):
        for id_column, time_column in pairs:
            employee_id = normalize_id(row[id_column] if id_column < len(row) else None)
            source_id = excel_id_value(row[id_column] if id_column < len(row) else None)
            raw_time = row[time_column] if time_column < len(row) else None
            if not employee_id and not raw_time:
                continue
            if not employee_id or not raw_time:
                continue
            punched_at = parse_datetime(raw_time, epoch)
            if punched_at is None:
                malformed += 1
                inferred_date = infer_punch_date(raw_time)
                if inferred_date:
                    punches.append({"id": employee_id, "source_id": source_id,
                                    "at": datetime.combine(inferred_date, time.min), "invalid": True})
                continue
            punches.append({"id": employee_id, "source_id": source_id, "at": punched_at, "invalid": False})
    if malformed:
        warnings.append(f"{malformed} punch row(s) had an invalid Date/Time and could not be assigned to a day.")
    if not punches:
        warnings.append("No valid punches were found in the selected date range.")
    return punches, warnings


def read_punch_file(filename: str, content: bytes) -> tuple[list[dict[str, Any]], list[str]]:
    suffix = Path(filename).suffix.casefold()
    if suffix == ".csv":
        try:
            text = content.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = content.decode("latin-1")
        rows = list(csv.reader(io.StringIO(text)))
        return parse_rows(rows)
    if suffix == ".xls":
        book = xlrd.open_workbook(file_contents=content)
        punches: list[dict[str, Any]] = []
        warnings: list[str] = []
        for sheet in book.sheets():
            rows: list[list[Any]] = []
            for row_index in range(sheet.nrows):
                row = []
                for column in range(sheet.ncols):
                    cell = sheet.cell(row_index, column)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        row.append(xlrd.xldate.xldate_as_datetime(cell.value, book.datemode))
                    else:
                        row.append(cell.value)
                rows.append(row)
            try:
                found, sheet_warnings = parse_rows(rows)
            except ValueError:
                continue
            punches.extend(found)
            warnings.extend(sheet_warnings)
        if not punches:
            raise ValueError("No sheet contained a matching 'No.' and 'Date/Time' column pair.")
        return punches, warnings
    if suffix in {".xlsx", ".xlsm"}:
        book = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
        all_punches: list[dict[str, Any]] = []
        warnings: list[str] = []
        for sheet in book.worksheets:
            try:
                found, sheet_warnings = parse_rows([list(row) for row in sheet.iter_rows(values_only=True)], book.epoch)
            except ValueError:
                continue
            all_punches.extend(found)
            warnings.extend(sheet_warnings)
        book.close()
        if not all_punches:
            raise ValueError("No sheet contained a matching 'No.' and 'Date/Time' column pair.")
        return all_punches, warnings
    raise ValueError("Punch logs must be .xlsx, .xls, or .csv.")


def extract_employees(template: bytes | None, filename: str | None, punches: list[dict[str, Any]]) -> list[dict[str, Any]]:
    if not template:
        raise ValueError(
            "Upload an employee roster in Attendance setup before processing attendance."
        )
    if template:
        if Path(filename or "").suffix.casefold() not in {".xlsx", ".xlsm"}:
            raise ValueError("The attendance template must be an .xlsx or .xlsm workbook.")
        book = load_workbook(io.BytesIO(template), read_only=True, data_only=True, keep_vba=Path(filename or "").suffix.casefold() == ".xlsm")
        sheet = next((s for s in book.worksheets if "weekly" in s.title.casefold() and "attend" in s.title.casefold()),
                     book.worksheets[0])
        header_candidates = []
        for header_row in range(1, min(sheet.max_row, 30) + 1):
            headers = [normalize_header(sheet.cell(header_row, column).value)
                       for column in range(1, sheet.max_column + 1)]
            name_columns = [index + 1 for index, value in enumerate(headers)
                            if value in {"name", "employeename", "fullname"}]
            id_columns = [index + 1 for index, value in enumerate(headers)
                          if value in {"employeeid", "id", "staffid", "machineid", "employeenumber", "number", "no"}]
            salary_columns = [index + 1 for index, value in enumerate(headers)
                              if value in {"salary", "monthlysalary",
                                           "basicsalary", "basesalary", "monthlysalaryoptional", "salaryoptional"}]
            if name_columns and id_columns:
                preferred_id = next((column for column in id_columns
                                     if headers[column - 1] in {"employeeid", "id", "staffid", "machineid",
                                                                "employeenumber"}), id_columns[0])
                header_candidates.append((header_row, name_columns[0], preferred_id,
                                          salary_columns[0] if salary_columns else None))
        if not header_candidates:
            if "weekly" in sheet.title.casefold() and "attend" in sheet.title.casefold():
                header_row, name_column, id_column, salary_column = 3, 2, 3, None
            else:
                book.close()
                raise ValueError(
                    "Roster templates need a header row with Employee Name and Employee ID columns. "
                    "Download the sample roster template to see the required layout."
                )
        else:
            header_row, name_column, id_column, salary_column = header_candidates[-1]
        employees = []
        seen = set()
        for row in range(header_row + 1, sheet.max_row + 1):
            raw_id = sheet.cell(row, id_column).value
            raw_name = sheet.cell(row, name_column).value
            if raw_id is None and raw_name is None:
                continue
            employee_id = normalize_id(raw_id)
            if not employee_id:
                book.close()
                raise ValueError(f"Employee ID is missing in roster row {row}.")
            if employee_id in seen:
                continue
            raw_salary = sheet.cell(row, salary_column).value if salary_column else None
            salary = None
            if raw_salary not in (None, ""):
                try:
                    salary_decimal = Decimal(str(raw_salary).replace(",", "").replace("$", "").strip())
                    if not salary_decimal.is_finite() or salary_decimal <= 0:
                        raise InvalidOperation
                    salary = float(salary_decimal)
                except (InvalidOperation, ValueError):
                    book.close()
                    raise ValueError(f"Salary in roster row {row} must be greater than zero.")
            seen.add(employee_id)
            employee = {
                "id": employee_id,
                "name": str(raw_name or employee_id).strip(),
                "lookup_value": excel_id_value(raw_id),
            }
            if salary is not None:
                employee["salary"] = salary
            employees.append(employee)
        book.close()
        if not employees:
            raise ValueError("No employee IDs were found in column C from row 4 of the template.")
        return employees

def month_dates(month: str) -> list[date]:
    try:
        year, month_number = (int(part) for part in month.split("-", 1))
        return [
            work_date for day in range(1, monthrange(year, month_number)[1] + 1)
            if (work_date := date(year, month_number, day)).weekday() != 6
        ]
    except (ValueError, TypeError):
        raise ValueError("Month must use YYYY-MM format.")


def week_dates(start: date, day_count: int = 6) -> list[date]:
    dates = []
    current = start
    while len(dates) < day_count:
        if current.weekday() != 6:
            dates.append(current)
        current += timedelta(days=1)
    return dates


def report_filename(dates: list[date], mode: str) -> str:
    if not dates:
        raise ValueError("At least one report date is required.")
    if mode == "monthly":
        start = date(dates[0].year, dates[0].month, 1)
        end = date(dates[0].year, dates[0].month,
                   monthrange(dates[0].year, dates[0].month)[1])
        report_type = "Monthly"
    elif mode == "weekly":
        start, end = dates[0], dates[-1]
        report_type = "Weekly"
    else:
        raise ValueError("Mode must be weekly or monthly.")
    start_label = f"{month_abbr[start.month]} {start.day:02d}"
    end_label = f"{month_abbr[end.month]} {end.day:02d}"
    return f"{start_label} - {end_label} {report_type} Attendance.xlsx"


def format_minutes_as_duration(minutes: float | int | None) -> str:
    if minutes is None:
        return ""
    total_minutes = int(round(minutes))
    if minutes > 0:
        total_minutes = max(1, total_minutes)
    hours, remaining_minutes = divmod(max(total_minutes, 0), 60)
    if hours and remaining_minutes:
        return f"{hours}hr {remaining_minutes}min"
    if hours:
        return f"{hours}hr"
    return f"{remaining_minutes}min"


def collect_review(punches: list[dict[str, Any]], employees: list[dict[str, str]], dates: list[date],
                   start_time: str, end_time: str, grace_minutes: int) -> dict[str, Any]:
    ids = {e["id"] for e in employees}
    by_day: dict[tuple[str, date], list[datetime]] = {}
    invalid_days: set[tuple[str, date]] = set()
    for punch in punches:
        if punch["id"] in ids:
            key = (punch["id"], punch["at"].date())
            if punch.get("invalid"):
                invalid_days.add(key)
            else:
                by_day.setdefault(key, []).append(punch["at"])
    conn = db()
    leave_rows = conn.execute("SELECT * FROM leaves").fetchall()
    override_rows = conn.execute("SELECT * FROM overrides").fetchall()
    payroll_rows = conn.execute("SELECT employee_id,working_days FROM payroll").fetchall()
    conn.close()
    employee_workdays = {
        row["employee_id"]: {int(day) for day in row["working_days"].split(",") if day != ""}
        for row in payroll_rows
    }
    leave_map: dict[tuple[str, date], sqlite3.Row] = {}
    for leave in leave_rows:
        current = date.fromisoformat(leave["start_date"])
        last = date.fromisoformat(leave["end_date"])
        while current <= last:
            leave_map[(leave["employee_id"], current)] = leave
            current += timedelta(days=1)
    overrides = {(row["employee_id"], date.fromisoformat(row["work_date"])): row for row in override_rows}
    try:
        shift_in = time.fromisoformat(start_time) if start_time else None
        shift_out = time.fromisoformat(end_time) if end_time else None
    except ValueError:
        raise ValueError("Shift times must use HH:MM format.")

    unmatched = sorted({p["id"] for p in punches} - ids)
    missing_in, missing_out = [], []
    result = []
    for employee in employees:
        employee_days = []
        counts = {
            "Time": 0, "A": 0, "L": 0, "O": 0, "E": 0,
            "early_in_days": 0, "early_in_minutes": 0,
            "late_in_days": 0, "late_minutes": 0, "early_leave_days": 0,
            "early_leave_minutes": 0,
        }
        late_minutes_known = shift_in is not None
        early_minutes_known = shift_out is not None
        for work_date in dates:
            times = sorted(by_day.get((employee["id"], work_date), []))
            morning_punches = [punched_at for punched_at in times if punched_at.time() < time(12)]
            afternoon_punches = [punched_at for punched_at in times if punched_at.time() >= time(12)]
            ignore_out = work_date.weekday() == 5
            first = morning_punches[0].strftime("%H:%M:%S") if morning_punches else None
            last = afternoon_punches[-1].strftime("%H:%M:%S") if afternoon_punches and not ignore_out else None
            has_punch = bool(morning_punches or (afternoon_punches and not ignore_out))
            key = (employee["id"], work_date)
            leave = leave_map.get(key)
            override = overrides.get(key)
            workdays = employee_workdays.get(employee["id"], DEFAULT_WORKING_DAYS)
            scheduled_day_off = bool(workdays) and work_date.weekday() not in workdays and not has_punch
            status = "L" if leave else "E" if key in invalid_days else "O" if scheduled_day_off else "A" if not has_punch else "Time"
            note = f'{leave["leave_type"]} leave' if leave else ""
            if override and override["status"]:
                status = override["status"]
                note = override["note"] or "Manual status override"
            elif override and (override["in_time"] or override["out_time"]) and not leave:
                status = "Time"
            if override:
                first = time.fromisoformat(override["in_time"]).strftime("%H:%M:%S") if override["in_time"] else first
                if not ignore_out:
                    last = time.fromisoformat(override["out_time"]).strftime("%H:%M:%S") if override["out_time"] else last
            in_status = out_status = status
            day_late_minutes = 0 if late_minutes_known else None
            day_early_minutes = 0 if early_minutes_known else None
            day_early_in_minutes = 0 if shift_in is not None else None
            if status == "Time":
                if shift_in and first:
                    punch_time = time.fromisoformat(first)
                    start = datetime.combine(work_date, shift_in)
                    punched_at = datetime.combine(work_date, punch_time)
                    grace_end = start + timedelta(minutes=grace_minutes)
                    if punch_time > LATE_IN_AFTER:
                        in_status = "LATE"
                        day_late_minutes = (punched_at - grace_end).total_seconds() / 60
                        counts["late_in_days"] += 1
                        counts["late_minutes"] += day_late_minutes
                    elif punched_at < start:
                        in_status = "EARLY"
                        day_early_in_minutes = round((start - punched_at).total_seconds() / 60, 2)
                        counts["early_in_days"] += 1
                        counts["early_in_minutes"] += day_early_in_minutes
                elif not first:
                    in_status = "A"
                if shift_out and last and not ignore_out:
                    latest_punch = datetime.combine(work_date, time.fromisoformat(last))
                    latest_allowed_checkout = datetime.combine(work_date, shift_out) - timedelta(
                        minutes=EARLY_OUT_GRACE_MINUTES
                    )
                    if latest_punch < latest_allowed_checkout:
                        out_status = "LATE"
                        day_early_minutes = (latest_allowed_checkout - latest_punch).total_seconds() / 60
                        counts["early_leave_days"] += 1
                        counts["early_leave_minutes"] += day_early_minutes
                elif not last and not ignore_out:
                    out_status = "A"
                if not first:
                    missing_in.append({"id": employee["id"], "name": employee["name"], "date": work_date.isoformat()})
                if not last and not ignore_out:
                    missing_out.append({"id": employee["id"], "name": employee["name"], "date": work_date.isoformat()})
            counts[status if status in counts else "A"] += 1
            employee_days.append({
                "date": work_date.isoformat(), "in": first, "out": last,
                "status": status, "in_status": in_status, "out_status": out_status, "note": note,
                "manual_in": bool(override and override["in_time"]),
                "manual_out": bool(override and override["out_time"]),
                "ignore_out": ignore_out,
                "early_in_minutes": day_early_in_minutes,
                "late_minutes": day_late_minutes,
                "early_leave_minutes": day_early_minutes,
            })
        result.append({"id": employee["id"], "name": employee["name"], "days": employee_days, "counts": counts})
    return {"employees": result, "unmatched_ids": unmatched, "missing_in": missing_in,
            "missing_out": missing_out, "dates": [d.isoformat() for d in dates]}


def _copy_cell_style(source: Any, target: Any) -> None:
    if source.has_style:
        target.font = copy(source.font)
        target.fill = copy(source.fill)
        target.border = copy(source.border)
        target.alignment = copy(source.alignment)
        target.number_format = source.number_format
        target.protection = copy(source.protection)


def _write_attendance_cell(cell: Any, value: Any, status: str, is_input: bool,
                           colors: dict[str, str]) -> None:
    cell.value = value
    status_key = status if status in STATUS_FILL else "IN" if is_input else "OUT"
    if status_key == "LATE":
        color_name = "late_early"
        cell.font = Font(name=cell.font.name, size=cell.font.sz, bold=True, color="FFFFFF")
    elif status_key == "A":
        color_name = "absent"
    elif status_key == "L":
        color_name = "leave"
    elif status_key == "O":
        color_name = "day_off"
    elif status_key == "E":
        color_name = "error"
    elif is_input:
        punch_time = value.time() if isinstance(value, datetime) else None
        color_name = "overtime_in" if punch_time and punch_time < OVERTIME_IN_BEFORE else "normal_in"
    else:
        punch_time = value.time() if isinstance(value, datetime) else None
        color_name = "overtime_out" if punch_time and punch_time > OVERTIME_OUT_AFTER else "normal_out"
    cell.fill = PatternFill(fill_type="solid", fgColor=f"FF{colors[color_name].lstrip('#')}")


def export_workbook(template: bytes | None, template_filename: str | None, review: dict[str, Any],
                    dates: list[date], punches: list[dict[str, Any]], mode: str,
                    shift_start: str = "08:00", shift_end: str = "17:00",
                    colors: dict[str, str] | None = None) -> tuple[bytes, str, str]:
    attendance_colors = colors or DEFAULT_ATTENDANCE_COLORS
    template_book = load_workbook(io.BytesIO(template), data_only=False) if template else None
    template_main = None
    if template_book:
        template_main = next(
            (sheet for sheet in template_book.worksheets
             if "weekly" in sheet.title.casefold() and "attend" in sheet.title.casefold()),
            template_book.worksheets[0],
        )

    book = Workbook()
    sheet = book.active
    sheet.title = "Monthly Attendance" if mode == "monthly" else "Weekly Attendace"
    employees = review["employees"]
    day_count = len(dates)
    summary_start = 4 + day_count * 2
    summary_headers = ["Absent days", "Early IN", "Early OUT", "Late time"]
    date_format = "mm-dd-yy"
    time_format = "h:mm AM/PM"

    sheet.merge_cells("A1:C1")
    sheet["A1"] = "Employee Attendance"
    sheet.merge_cells("A2:C2")
    sheet["A2"] = None
    for column, header in enumerate(("No.", "Name", "ID"), start=1):
        cell = sheet.cell(3, column, header)
        if template_main:
            _copy_cell_style(template_main.cell(3, column), cell)
        cell.font = copy(cell.font)
        cell.font = Font(name=cell.font.name, size=cell.font.sz, bold=True,
                         italic=cell.font.italic, color=cell.font.color)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    if template_main:
        for column in range(1, 4):
            letter = get_column_letter(column)
            width = template_main.column_dimensions[letter].width
            if width:
                sheet.column_dimensions[letter].width = width
        for row in (1, 2):
            for column in range(1, 4):
                _copy_cell_style(template_main.cell(row, column), sheet.cell(row, column))
        sheet.row_dimensions[1].height = template_main.row_dimensions[1].height or 22
        sheet.row_dimensions[2].height = template_main.row_dimensions[2].height or 20
        sheet.row_dimensions[3].height = template_main.row_dimensions[3].height or 24

    for day_index, work_date in enumerate(dates):
        column = 4 + day_index * 2
        source_column = 4 + (day_index % 6) * 2
        for offset in (0, 1):
            if template_main:
                for row in (1, 2, 3):
                    _copy_cell_style(template_main.cell(row, source_column + offset),
                                     sheet.cell(row, column + offset))
                source_width = template_main.column_dimensions[get_column_letter(source_column + offset)].width
                if source_width:
                    sheet.column_dimensions[get_column_letter(column + offset)].width = source_width
        sheet.merge_cells(start_row=1, start_column=column, end_row=1, end_column=column + 1)
        sheet.merge_cells(start_row=2, start_column=column, end_row=2, end_column=column + 1)
        sheet.cell(1, column, datetime.combine(work_date, time.min)).number_format = date_format
        sheet.cell(2, column, work_date.strftime("%A"))
        sheet.cell(3, column, "IN")
        sheet.cell(3, column + 1, "OUT")
        for cell in (sheet.cell(1, column), sheet.cell(2, column)):
            cell.alignment = Alignment(horizontal="center", vertical="center")

    for index, header in enumerate(summary_headers):
        column = summary_start + index
        cell = sheet.cell(3, column, header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="243B53")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet.column_dimensions[get_column_letter(column)].width = max(15, len(header) + 2)

    for employee_index, employee in enumerate(employees):
        row = employee_index + 4
        source_row = employee_index + 4
        for column, value in enumerate((employee_index + 1, employee["name"],
                                        excel_id_value(employee.get("lookup_value", employee["id"]))), start=1):
            cell = sheet.cell(row, column, value)
            if template_main:
                _copy_cell_style(template_main.cell(source_row, column), cell)
        day_map = {item["date"]: item for item in employee["days"]}
        for day_index, work_date in enumerate(dates):
            day = day_map[work_date.isoformat()]
            column = 4 + day_index * 2
            if day["status"] in {"L", "O", "E"}:
                in_value = (datetime.combine(work_date, time.fromisoformat(day["in"]))
                            if day["in"] else day["status"])
                if day.get("ignore_out"):
                    out_value = None
                elif day["out"]:
                    out_value = datetime.combine(work_date, time.fromisoformat(day["out"]))
                else:
                    out_value = day["status"]
                in_status = day["status"]
                out_status = "OUT" if day.get("ignore_out") else day["status"]
            else:
                in_value = (datetime.combine(work_date, time.fromisoformat(day["in"]))
                            if day["in"] else "A")
                out_value = (datetime.combine(work_date, time.fromisoformat(day["out"]))
                             if day["out"] else (None if day.get("ignore_out") else "A"))
                in_status = day["in_status"] if day["in"] else "A"
                out_status = day["out_status"] if day["out"] else ("OUT" if day.get("ignore_out") else "A")
            in_cell, out_cell = sheet.cell(row, column), sheet.cell(row, column + 1)
            if template_main:
                source_column = 4 + (day_index % 6) * 2
                _copy_cell_style(template_main.cell(source_row, source_column), in_cell)
                _copy_cell_style(template_main.cell(source_row, source_column + 1), out_cell)
            in_cell.number_format = out_cell.number_format = time_format
            _write_attendance_cell(in_cell, in_value, in_status, True, attendance_colors)
            _write_attendance_cell(out_cell, out_value, out_status, False, attendance_colors)

        counts = employee["counts"]
        summary_values = (
            counts["A"], format_minutes_as_duration(counts["early_in_minutes"]),
            format_minutes_as_duration(counts["early_leave_minutes"]),
            format_minutes_as_duration(counts["late_minutes"]),
        )
        for index, value in enumerate(summary_values):
            cell = sheet.cell(row, summary_start + index, value)
            if template_main:
                _copy_cell_style(template_main.cell(source_row, 1), cell)
            cell.number_format = "0"

    total_row = len(employees) + 4
    sheet.cell(total_row, 2, "TOTAL")
    for index in range(len(summary_headers)):
        column = summary_start + index
        if index == 0:
            total = sum(employee["counts"]["A"] for employee in employees)
        elif index == 1:
            total = sum(employee["counts"]["early_in_minutes"] for employee in employees)
        elif index == 2:
            total = sum(employee["counts"]["early_leave_minutes"] for employee in employees)
        else:
            total = sum(employee["counts"]["late_minutes"] for employee in employees)
        sheet.cell(total_row, column, total if index == 0 else format_minutes_as_duration(total)).number_format = "0"
        sheet.cell(total_row, column).font = Font(bold=True)
        sheet.cell(total_row, column).fill = PatternFill(fill_type="solid", fgColor="D9EAF7")

    sheet.freeze_panes = "D4"
    sheet.sheet_view.showGridLines = template_main.sheet_view.showGridLines if template_main else True
    sheet.auto_filter.ref = f"A3:{get_column_letter(summary_start + len(summary_headers) - 1)}{total_row - 1}"
    sheet.print_title_rows = "1:3"
    output = io.BytesIO()
    book.save(output)
    output.seek(0)
    filename = report_filename(dates, mode)
    media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return output.getvalue(), filename, media_type


app = FastAPI(title="Attendance & Payroll", version="1.0.0")
app.mount("/static", StaticFiles(directory=STATIC_PATH), name="static")


class LeaveRequest(BaseModel):
    employee_id: str
    leave_type: str = Field(min_length=1, max_length=50)
    start_date: date
    end_date: date
    paid: bool = True
    note: str = ""


class OverrideRequest(BaseModel):
    employee_id: str
    work_date: date
    status: str | None = None
    in_time: str | None = None
    out_time: str | None = None
    note: str = ""


class PayrollRequest(BaseModel):
    employee_id: str
    monthly_salary: float = Field(gt=0)
    currency: str = ""
    workdays_per_month: float = Field(default=26, gt=0, le=31)
    tax_deduction: float = Field(default=0, ge=0)
    other_deductions: float = Field(default=0, ge=0)
    working_days: list[int] = Field(default_factory=list)


class AttendanceColorSettings(BaseModel):
    normal_in: str = Field(pattern=r"^#[0-9A-Fa-f]{6}$")
    normal_out: str = Field(pattern=r"^#[0-9A-Fa-f]{6}$")
    late_early: str = Field(pattern=r"^#[0-9A-Fa-f]{6}$")
    overtime_in: str = Field(pattern=r"^#[0-9A-Fa-f]{6}$")
    overtime_out: str = Field(pattern=r"^#[0-9A-Fa-f]{6}$")
    absent: str = Field(pattern=r"^#[0-9A-Fa-f]{6}$")
    leave: str = Field(pattern=r"^#[0-9A-Fa-f]{6}$")
    day_off: str = Field(pattern=r"^#[0-9A-Fa-f]{6}$")
    error: str = Field(pattern=r"^#[0-9A-Fa-f]{6}$")


@app.get("/")
def home() -> FileResponse:
    return FileResponse(STATIC_PATH / "index.html")


@app.get("/api/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.get("/api/settings/colors")
def read_attendance_colors() -> dict[str, str]:
    return get_attendance_colors()


@app.put("/api/settings/colors")
def update_attendance_colors(settings: AttendanceColorSettings) -> dict[str, str]:
    return save_attendance_colors(settings.model_dump())


@app.get("/api/template")
def read_attendance_template() -> dict[str, Any]:
    saved = get_saved_template()
    if saved is None:
        return {"configured": False, "filename": None, "updated_at": None,
                "employee_count": 0, "salary_count": 0}
    content, filename = saved
    employees = extract_employees(content, filename, [])
    conn = db()
    row = conn.execute("SELECT updated_at FROM attendance_template WHERE id=1").fetchone()
    conn.close()
    return {"configured": True, "filename": filename, "updated_at": row["updated_at"],
            "employee_count": len(employees),
            "salary_count": sum(employee.get("salary") is not None for employee in employees),
            "employees": employees}


@app.get("/api/template/sample")
def download_roster_template() -> StreamingResponse:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["Employee ID", "Employee Name", "Monthly Salary (optional)"])
    for index in range(1, 6):
        sheet.append([f"SAMPLE-{index:03}", f"Example Employee {index}", None])
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1769AA")
        cell.alignment = Alignment(horizontal="center")
    sheet.column_dimensions["A"].width = 20
    sheet.column_dimensions["B"].width = 30
    sheet.column_dimensions["C"].width = 30
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = "A1:C6"
    stream = io.BytesIO()
    workbook.save(stream)
    workbook.close()
    stream.seek(0)
    return StreamingResponse(
        stream,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="employee-roster-template.xlsx"'},
    )


@app.put("/api/template")
async def update_attendance_template(template: UploadFile = File(...)) -> dict[str, Any]:
    filename = Path(template.filename or "").name
    try:
        employees = save_attendance_template(filename, await template.read())
    except (ValueError, InvalidFileException, zipfile.BadZipFile) as error:
        raise HTTPException(400, str(error))
    conn = db()
    row = conn.execute("SELECT updated_at FROM attendance_template WHERE id=1").fetchone()
    conn.close()
    return {"configured": True, "filename": filename, "updated_at": row["updated_at"],
            "employee_count": len(employees),
            "salary_count": sum(employee.get("salary") is not None for employee in employees),
            "employees": employees}


@app.get("/api/leaves")
def list_leaves() -> list[dict[str, Any]]:
    conn = db()
    rows = [dict(row) for row in conn.execute("SELECT * FROM leaves ORDER BY start_date DESC").fetchall()]
    conn.close()
    return rows


@app.post("/api/leaves")
def add_leave(leave: LeaveRequest) -> dict[str, Any]:
    if leave.end_date < leave.start_date:
        raise HTTPException(422, "End date must be on or after start date.")
    conn = db()
    cursor = conn.execute(
        "INSERT INTO leaves(employee_id,leave_type,start_date,end_date,paid,note) VALUES(?,?,?,?,?,?)",
        (normalize_id(leave.employee_id), leave.leave_type.strip(), leave.start_date.isoformat(),
         leave.end_date.isoformat(), int(leave.paid), leave.note.strip()),
    )
    conn.commit()
    row = dict(conn.execute("SELECT * FROM leaves WHERE id=?", (cursor.lastrowid,)).fetchone())
    conn.close()
    return row


@app.put("/api/leaves/{leave_id}")
def update_leave(leave_id: int, leave: LeaveRequest) -> dict[str, Any]:
    if leave.end_date < leave.start_date:
        raise HTTPException(422, "End date must be on or after start date.")
    conn = db()
    cursor = conn.execute(
        """UPDATE leaves SET employee_id=?,leave_type=?,start_date=?,end_date=?,paid=?,note=?
        WHERE id=?""",
        (normalize_id(leave.employee_id), leave.leave_type.strip(), leave.start_date.isoformat(),
         leave.end_date.isoformat(), int(leave.paid), leave.note.strip(), leave_id),
    )
    conn.commit()
    row = conn.execute("SELECT * FROM leaves WHERE id=?", (leave_id,)).fetchone()
    conn.close()
    if not cursor.rowcount:
        raise HTTPException(404, "Leave request not found.")
    return dict(row)


@app.delete("/api/leaves/{leave_id}")
def delete_leave(leave_id: int) -> dict[str, bool]:
    conn = db()
    cursor = conn.execute("DELETE FROM leaves WHERE id=?", (leave_id,))
    conn.commit()
    conn.close()
    if not cursor.rowcount:
        raise HTTPException(404, "Leave request not found.")
    return {"deleted": True}


@app.get("/api/payroll")
def list_payroll() -> list[dict[str, Any]]:
    conn = db()
    rows = [dict(row) for row in conn.execute("SELECT * FROM payroll ORDER BY employee_id").fetchall()]
    conn.close()
    return rows


@app.put("/api/payroll")
def save_payroll(settings: PayrollRequest) -> dict[str, Any]:
    if any(day < 0 or day > 6 for day in settings.working_days):
        raise HTTPException(422, "Working weekdays must use values from 0 (Monday) to 6 (Sunday).")
    conn = db()
    conn.execute(
        """INSERT INTO payroll(employee_id,monthly_salary,currency,workdays_per_month,tax_deduction,other_deductions,working_days)
        VALUES(?,?,?,?,?,?,?) ON CONFLICT(employee_id) DO UPDATE SET monthly_salary=excluded.monthly_salary,
        currency=excluded.currency,workdays_per_month=excluded.workdays_per_month,
        tax_deduction=excluded.tax_deduction,other_deductions=excluded.other_deductions,
        working_days=excluded.working_days""",
        (normalize_id(settings.employee_id), settings.monthly_salary, settings.currency.strip(),
         settings.workdays_per_month, settings.tax_deduction, settings.other_deductions,
         ",".join(str(day) for day in sorted(set(settings.working_days)))),
    )
    conn.commit()
    row = dict(conn.execute("SELECT * FROM payroll WHERE employee_id=?", (normalize_id(settings.employee_id),)).fetchone())
    conn.close()
    return row


@app.delete("/api/payroll")
def delete_payroll(employee_id: str) -> dict[str, bool]:
    normalized_id = normalize_id(employee_id)
    conn = db()
    cursor = conn.execute("DELETE FROM payroll WHERE employee_id=?", (normalized_id,))
    conn.commit()
    conn.close()
    if not cursor.rowcount:
        raise HTTPException(404, "Payroll profile not found.")
    return {"deleted": True}


@app.put("/api/overrides")
def save_override(override: OverrideRequest) -> dict[str, Any]:
    if override.status not in {None, "L", "O", "E"}:
        raise HTTPException(422, "Status override must be L, O, E, or blank.")
    for label, value in (("IN", override.in_time), ("OUT", override.out_time)):
        if value:
            try:
                time.fromisoformat(value)
            except ValueError:
                raise HTTPException(422, f"{label} override must use HH:MM format.")
    conn = db()
    conn.execute(
        """INSERT INTO overrides(employee_id,work_date,status,in_time,out_time,note) VALUES(?,?,?,?,?,?)
        ON CONFLICT(employee_id,work_date) DO UPDATE SET status=excluded.status,
        in_time=excluded.in_time,out_time=excluded.out_time,note=excluded.note""",
        (normalize_id(override.employee_id), override.work_date.isoformat(), override.status,
         override.in_time, override.out_time, override.note.strip()),
    )
    conn.commit()
    conn.close()
    return {"saved": True}


async def resolve_attendance_template(template: UploadFile | None) -> tuple[bytes | None, str | None]:
    if template is not None:
        return await template.read(), Path(template.filename or "").name
    saved = get_saved_template()
    return saved if saved is not None else (None, None)


@app.post("/api/preview")
async def preview(
    punch_file: UploadFile = File(...),
    template: UploadFile | None = File(None),
    mode: str = Form("monthly"),
    month: str = Form("2026-11"),
    week_start: str = Form("2026-11-02"),
    shift_start: str = Form("08:00"),
    shift_end: str = Form("17:00"),
    grace_minutes: int = Form(30),
) -> dict[str, Any]:
    try:
        punches, warnings = read_punch_file(punch_file.filename or "", await punch_file.read())
        template_bytes, template_filename = await resolve_attendance_template(template)
        employees = extract_employees(template_bytes, template_filename, punches)
        if mode == "monthly":
            dates = month_dates(month)
        elif mode == "weekly":
            start = date.fromisoformat(week_start)
            dates = week_dates(start)
        else:
            raise ValueError("Mode must be weekly or monthly.")
        included_punches = [p for p in punches if p["at"].date() in set(dates)]
        review = collect_review(included_punches, employees, dates, shift_start, shift_end, grace_minutes)
        review.update({"warnings": warnings, "mode": mode, "employee_count": len(employees),
                       "punch_count": len(included_punches), "date_start": dates[0].isoformat(),
                       "date_end": dates[-1].isoformat(), "colors": get_attendance_colors()})
        return review
    except (ValueError, xlrd.XLRDError, InvalidFileException, zipfile.BadZipFile) as error:
        raise HTTPException(400, str(error))


@app.post("/api/export")
async def export(
    punch_file: UploadFile = File(...),
    template: UploadFile | None = File(None),
    mode: str = Form("monthly"),
    month: str = Form("2026-11"),
    week_start: str = Form("2026-11-02"),
    shift_start: str = Form("08:00"),
    shift_end: str = Form("17:00"),
    grace_minutes: int = Form(30),
) -> StreamingResponse:
    try:
        punches, _ = read_punch_file(punch_file.filename or "", await punch_file.read())
        template_bytes, template_filename = await resolve_attendance_template(template)
        employees = extract_employees(template_bytes, template_filename, punches)
        if mode == "monthly":
            dates = month_dates(month)
        elif mode == "weekly":
            dates = week_dates(date.fromisoformat(week_start))
        else:
            raise ValueError("Mode must be weekly or monthly.")
        included_punches = [p for p in punches if p["at"].date() in set(dates)]
        review = collect_review(included_punches, employees, dates, shift_start, shift_end, grace_minutes)
        colors = get_attendance_colors()
        contents, filename, media_type = export_workbook(template_bytes, template_filename,
                                                          review, dates, included_punches, mode,
                                                          shift_start, shift_end, colors)
        return StreamingResponse(io.BytesIO(contents), media_type=media_type,
                                 headers={"Content-Disposition": f'attachment; filename="{filename}"'})
    except (ValueError, xlrd.XLRDError, InvalidFileException, zipfile.BadZipFile) as error:
        raise HTTPException(400, str(error))


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="127.0.0.1", port=8000, reload=False)
