# Attendance & Payroll workspace

A local Python/FastAPI application for reviewing time-clock exports, recording leave, configuring employee payroll inputs, and exporting weekly or monthly Excel reports.

## Run on Windows

```powershell
py -m pip install -r requirements.txt
py app.py
```

Open http://127.0.0.1:8000. The SQLite database (`attendance.db`) is created beside the app and stays on this computer.

## Standalone desktop app

Run `.\build_desktop.ps1` in PowerShell to build `dist\AttendancePayroll.exe`. The script installs desktop packaging requirements and creates a single-file, windowed executable. It includes the web UI and the current saved roster/settings database. On first run, the database is copied into `%LOCALAPPDATA%\AttendancePayroll` so later changes persist without writing inside the executable.

Launching the desktop app starts the local service at `127.0.0.1:8000` and opens it in a dedicated app window without browser navigation controls. Closing the window shuts down the service. Port 8000 must be free before launch. The Windows machine must have the Microsoft Edge WebView2 Runtime installed.

## Attendance workflow

1. Select the machine export (`.xls`, `.xlsx`, or `.csv`). The importer detects repeated `No.` / `Date/Time` pairs and reads all workbook sheets.
2. The employee roster is always loaded from the saved default template in Attendance setup. Upload or replace it there when employee names or IDs change. The legacy weekly workbook is read from columns B/C starting at row 4; headed rosters are read using their Employee Name and Employee ID columns. Numeric IDs such as `00102` and `102.0` are normalized to the same key.
3. Select a month or a six-day week, build the preview, review unmatched IDs and missing punches, and save the workbook. The Excel export stays disabled until a non-empty punch file is selected; its status and color indicate whether the required file is ready. In the standalone app, choose the save location and filename in the Save dialog.
4. Record leave, manual `L` / `O` / `E` status changes, or corrected IN/OUT times in the app. Empty IN/OUT cells in the preview are time-picker buttons; cells with punch times remain read-only. These records persist locally and apply to later previews and exports.

Exports are `.xlsx` workbooks containing exactly one formula-free sheet. Weekly mode includes only six dates from the selected start date, skipping Sundays; monthly mode includes every date in the selected month except Sundays. Suggested filenames identify the period and report, for example `Nov 30 - Dec 05 Weekly Attendance.xlsx` or `Nov 01 - Nov 30 Monthly Attendance.xlsx`. Each day has IN and OUT columns, followed by absent-day, early-IN, early-OUT, and late-duration columns. When a template is uploaded, its layout and cell formatting are reused, while attendance fill colors come from saved color settings; extra sheets, formulas, and VBA are not included.

The default shift is 08:00–17:00 with 30 minutes' grace for IN. IN is late only after 08:31:00; early OUT counts only before 16:55:00. Punches before 07:44:59 and after 17:15:00 are marked as overtime and use the normal IN/OUT colors by default. Punch times display without seconds. Summary durations use compact labels such as `45min`, `2hr`, or `1hr 23min`. Punches before 12:00 are classified as IN; punches at or after 12:00 are classified as OUT. Saturday OUT punches are ignored and are not reported as missing. Only late IN and early OUT cells are highlighted as late; early arrivals and the summary totals are not. A day with one punch is shown as missing its opposite punch; invalid timestamps with a recognizable date are marked `E`.

The Attendance setup tab provides an Excel-style theme/standard color palette, a custom color dialog, and a visible swatch and hex value for every setting. Choices are saved locally and applied to previews and exports. It also stores the default employee workbook used by attendance, leave, payroll, and manual review.

Download the sample roster workbook from Attendance setup before preparing a roster. It contains five example rows with `Employee ID`, `Employee Name`, and optional `Monthly Salary` columns. Replace the sample rows before importing. A nonblank salary updates that employee's monthly base salary in Payroll while preserving currency, workdays, and deduction settings; blank salary cells leave any existing salary unchanged. Uploading a replacement template updates the default roster.

For each employee/day, the earliest valid pre-noon punch is used for IN and the latest valid noon-or-later punch is used for OUT. Intermediate punches in each period are ignored.

## Leave and payroll

Leave types include Annual, Sick, Maternity, Paternity, Unpaid, Compassionate, and Other; users can mark leave paid or unpaid. Employee selection on the Leave and Payroll tabs and in Manual review override is searchable by either name or ID and displays `Name (ID)`. Employee payroll profiles store monthly base salary, currency, workdays per month, working weekdays, and two deduction inputs. A roster's optional salary column can initialize/update payroll salaries without replacing the other saved profile settings. Payroll profiles remain available in the app; the attendance export is intentionally limited to the requested single-sheet attendance/time summary.

This is an attendance processor and configurable payroll estimate—not a jurisdiction-specific statutory payroll engine. It does not infer tax, overtime, benefits, pension, or employment-law rules. Confirm the organization’s payroll policy and review calculations before payment. Set shift hours, salary, currency, and deductions to match your local policy.

## Tests

```powershell
py -m unittest discover -s tests -v
```
