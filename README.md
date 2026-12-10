# Attendance & Payroll

A local Python/FastAPI application for processing time-clock exports, reviewing attendance, recording leave, configuring employee payroll inputs, and exporting Excel reports.

## Requirements

- Windows
- Python 3.10 or later
- Microsoft Edge WebView2 Runtime when using the standalone desktop app

## Run the local web app

```powershell
py -m pip install -r requirements.txt
py app.py
```

Open <http://127.0.0.1:8000>. The app stores its data in `attendance.db` beside the application by default. Keep this file private: it may contain employee rosters, payroll profiles, leave, and attendance corrections.

## Build and run the standalone app

Build the Windows executable from PowerShell:

```powershell
.\build_desktop.ps1
```

The executable is created at `dist\AttendancePayroll.exe`. The build packages the web UI and a fresh database containing the saved attendance color settings only; it does not package the project’s employee roster, payroll profiles, leave, or attendance corrections. A new installation therefore starts without employee data. Upload your own roster in **Attendance setup** before processing attendance.

On first launch, the app copies this clean database to `%LOCALAPPDATA%\AttendancePayroll\attendance.db`. Later changes are saved there and persist between launches. Existing local app data is not erased by rebuilding or updating the executable. The app starts a local service on `127.0.0.1:8000` and opens it in a dedicated window; that port must be available.

## Prepare your employee roster

1. In **Attendance setup**, download the sample roster workbook or prepare an `.xlsx` / `.xlsm` workbook with **Employee ID** and **Employee Name** columns. **Monthly Salary** is optional. In the standalone app, downloading the sample opens a Save dialog.
2. Replace all sample rows with your actual employees, then upload and save the workbook in **Attendance setup**.
3. This saved roster is used by attendance, leave, payroll, and manual review. Attendance preview and export require a roster; employee IDs are not inferred from punch logs.

An optional nonblank salary updates that employee’s base salary in Payroll while preserving other saved payroll settings. Upload a replacement roster when employees or IDs change.

## Process attendance

1. Select a machine punch export (`.xls`, `.xlsx`, or `.csv`). The importer reads all workbook sheets and supports repeated `No.` / `Date/Time` column pairs.
2. Choose a month or a six-day week, set the shift and grace period, then build the preview. Review unmatched IDs, missing punches, and other warnings.
3. Save the Excel report. In the standalone app, choose the output path and filename in the Save dialog.
4. Record leave, manual `L` / `O` / `E` status changes, or corrected IN/OUT times in the app. These changes are saved locally and apply to later previews and exports.

Exports are `.xlsx` workbooks containing one formula-free sheet. Weekly mode includes six dates from the selected start date, skipping Sundays; monthly mode includes every date in the selected month except Sundays. The report includes daily IN/OUT columns and absent-day, early-IN, early-OUT, and late-duration summaries. When a report template is uploaded, its layout and cell formatting are reused, but extra sheets, formulas, and VBA are not included.

Punches before 12:00 are classified as IN; punches at or after 12:00 are classified as OUT. The earliest valid IN and latest valid OUT are used. Saturday OUT punches are ignored. IN is late only after 08:31:00; early OUT counts before 16:55:00. Punches before 07:44:59 and after 17:15:00 are marked as overtime. A single punch is reported as missing its opposite punch; invalid timestamps with a recognizable date are marked `E`.

Attendance colors are configurable in **Attendance setup** and apply to previews and exports. The standalone app starts with the saved color settings but no employee roster. Color settings and other app changes are stored locally.

## Leave and payroll

Leave types include Annual, Sick, Maternity, Paternity, Unpaid, Compassionate, and Other; leave can be marked paid or unpaid. Leave records and payroll profiles can be edited or deleted from their respective tables. Monthly base salary must be greater than zero; optional salary values in uploaded rosters must also be positive when provided. Employee payroll profiles store monthly base salary, currency, workdays per month, working weekdays, and deduction inputs. These controls are shared by the web and standalone apps. Payroll values are estimates and are not jurisdiction-specific: the app does not infer statutory tax, overtime, benefits, pension, or employment-law rules. Confirm your organization’s policy and review calculations before payment.

## Tests

```powershell
py -m unittest discover -s tests -v
```
