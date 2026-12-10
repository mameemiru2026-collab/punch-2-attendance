import io
import tempfile
import unittest
import asyncio
from datetime import date, datetime
from pathlib import Path

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook

import app


class AttendanceTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.original_db = app.DB_PATH
        app.DB_PATH = Path(self.temp.name) / "test.sqlite"

    def tearDown(self):
        app.DB_PATH = self.original_db
        self.temp.cleanup()

    def test_normalizes_numeric_and_text_ids(self):
        self.assertEqual(app.normalize_id("00102.0"), app.normalize_id(102))
        self.assertEqual(app.normalize_id("  Employee A "), "employeea")
        self.assertEqual(app.excel_id_value("00102"), 102)

    def test_attendance_colors_are_saved_and_used_in_export(self):
        colors = app.get_attendance_colors()
        self.assertEqual(colors["normal_in"], "#C6EFCE")
        self.assertEqual(colors["normal_out"], "#CABAAE")
        self.assertEqual(colors["overtime_in"], colors["normal_in"])
        self.assertEqual(colors["overtime_out"], colors["normal_out"])
        colors.update({
            "normal_in": "#AABBCC", "normal_out": "#DDEEFF",
            "late_early": "#654321", "overtime_in": "#112233",
            "overtime_out": "#445566",
        })
        app.save_attendance_colors(colors)
        self.assertEqual(app.get_attendance_colors(), colors)

        work_date = date(2026, 11, 2)
        employees = [
            {"id": "1", "name": "Early OT"},
            {"id": "2", "name": "Late"},
            {"id": "3", "name": "Normal"},
        ]
        punches = [
            {"id": "1", "at": datetime(2026, 11, 2, 7, 30)},
            {"id": "1", "at": datetime(2026, 11, 2, 17, 20)},
            {"id": "2", "at": datetime(2026, 11, 2, 8, 32)},
            {"id": "2", "at": datetime(2026, 11, 2, 16, 54)},
            {"id": "3", "at": datetime(2026, 11, 2, 8, 0)},
            {"id": "3", "at": datetime(2026, 11, 2, 17, 0)},
        ]
        review = app.collect_review(punches, employees, [work_date], "08:00", "17:00", 30)
        contents, _, _ = app.export_workbook(
            None, None, review, [work_date], punches, "weekly", colors=colors,
        )
        workbook = load_workbook(io.BytesIO(contents), data_only=False)
        sheet = workbook.active
        self.assertEqual(sheet["D4"].fill.fgColor.rgb, "FF112233")
        self.assertEqual(sheet["E4"].fill.fgColor.rgb, "FF445566")
        self.assertEqual(sheet["D5"].fill.fgColor.rgb, "FF654321")
        self.assertEqual(sheet["E5"].fill.fgColor.rgb, "FF654321")
        self.assertEqual(sheet["D6"].fill.fgColor.rgb, "FFAABBCC")
        self.assertEqual(sheet["E6"].fill.fgColor.rgb, "FFDDEEFF")
        workbook.close()

    def test_export_api_uses_saved_manual_times_and_attendance_colors(self):
        client = TestClient(app.app)
        roster = Workbook()
        roster.active.title = "Employees"
        roster.active.append(["Employee ID", "Employee Name"])
        roster.active.append(["1", "Alex"])
        roster_stream = io.BytesIO()
        roster.save(roster_stream)
        roster.close()
        response = client.put(
            "/api/template",
            files={"template": ("roster.xlsx", roster_stream.getvalue(),
                                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        )
        self.assertEqual(response.status_code, 200)

        colors = app.get_attendance_colors()
        colors.update({"normal_in": "#112233", "normal_out": "#445566", "leave": "#778899"})
        response = client.put("/api/settings/colors", json=colors)
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json()["normal_in"], "#112233")

        punch_csv = (
            b"No.,Date/Time\n1,11/02/2026 5:00:00 PM\n"
            b"1,11/03/2026 5:00:00 PM\n1,11/09/2026 5:00:00 PM\n"
        )
        form_data = {
            "mode": "weekly", "week_start": "2026-11-02", "month": "2026-11",
            "shift_start": "08:00", "shift_end": "17:00", "grace_minutes": "30",
        }
        for work_date, status in (("2026-11-02", None), ("2026-11-03", "L")):
            response = client.put("/api/overrides", json={
                "employee_id": "1", "work_date": work_date, "status": status,
                "in_time": "08:15", "out_time": "17:00", "note": "",
            })
            self.assertEqual(response.status_code, 200)

        preview = client.post("/api/preview", data=form_data,
                              files={"punch_file": ("punch.csv", punch_csv, "text/csv")})
        self.assertEqual(preview.status_code, 200)
        self.assertEqual(preview.json()["punch_count"], 2)
        self.assertEqual((preview.json()["date_start"], preview.json()["date_end"]),
                         ("2026-11-02", "2026-11-07"))
        preview_days = preview.json()["employees"][0]["days"]
        self.assertEqual((preview_days[0]["in"], preview_days[0]["out"]), ("08:15:00", "17:00:00"))
        self.assertEqual((preview_days[1]["in"], preview_days[1]["out"]), ("08:15:00", "17:00:00"))

        response = client.post("/api/export", data=form_data,
                               files={"punch_file": ("punch.csv", punch_csv, "text/csv")})
        self.assertEqual(response.status_code, 200)
        self.assertIn(
            'filename="Nov 02 - Nov 07 Weekly Attendance.xlsx"',
            response.headers["content-disposition"],
        )
        workbook = load_workbook(io.BytesIO(response.content), data_only=False)
        sheet = workbook.active
        self.assertEqual(sheet["D4"].value, datetime(2026, 11, 2, 8, 15))
        self.assertEqual(sheet["E4"].value, datetime(2026, 11, 2, 17))
        self.assertEqual(sheet["F4"].value, datetime(2026, 11, 3, 8, 15))
        self.assertEqual(sheet["G4"].value, datetime(2026, 11, 3, 17))
        self.assertEqual(sheet["D4"].fill.fgColor.rgb, "FF112233")
        self.assertEqual(sheet["E4"].fill.fgColor.rgb, "FF445566")
        self.assertEqual(sheet["F4"].fill.fgColor.rgb, "FF778899")
        self.assertEqual(sheet["G4"].fill.fgColor.rgb, "FF778899")
        workbook.close()

    def test_saved_attendance_template_can_be_replaced(self):
        template_book = Workbook()
        main = template_book.active
        main.title = "Weekly Attendace"
        main.cell(4, 2, "Alex")
        main.cell(4, 3, 1001)
        stream = io.BytesIO()
        template_book.save(stream)
        first = stream.getvalue()
        employees = app.save_attendance_template("roster.xlsx", first)
        self.assertEqual(employees[0]["id"], "1001")
        saved, filename = app.get_saved_template()
        self.assertEqual((saved, filename), (first, "roster.xlsx"))

        main.cell(5, 2, "Sam")
        main.cell(5, 3, 1002)
        stream = io.BytesIO()
        template_book.save(stream)
        second = stream.getvalue()
        employees = app.save_attendance_template("roster-updated.xlsx", second)
        self.assertEqual([employee["id"] for employee in employees], ["1001", "1002"])
        self.assertEqual(app.get_saved_template(), (second, "roster-updated.xlsx"))
        template_book.close()

    def test_sample_roster_download_has_headers_and_five_example_rows(self):
        response = app.download_roster_template()

        async def read_body():
            return b"".join([chunk async for chunk in response.body_iterator])

        contents = asyncio.run(read_body())
        self.assertIn("employee-roster-template.xlsx", response.headers["content-disposition"])
        workbook = load_workbook(io.BytesIO(contents), read_only=True, data_only=True)
        sheet = workbook["Employees"]
        self.assertEqual([cell.value for cell in sheet[1]],
                         ["Employee ID", "Employee Name", "Monthly Salary (optional)"])
        employees = app.extract_employees(contents, "employee-roster-template.xlsx", [])
        self.assertEqual(len(employees), 5)
        self.assertEqual(employees[0]["id"], "sample-001")
        workbook.close()

    def test_static_sample_roster_download_is_a_valid_workbook(self):
        sample_path = app.STATIC_PATH / "employee-roster-template.xlsx"
        self.assertTrue(sample_path.is_file())
        employees = app.extract_employees(sample_path.read_bytes(), sample_path.name, [])
        self.assertEqual(len(employees), 5)
        self.assertEqual(employees[0]["name"], "Example Employee 1")

    def test_sample_roster_download_endpoint_returns_an_excel_attachment(self):
        response = TestClient(app.app).get("/api/template/sample")

        self.assertEqual(response.status_code, 200)
        self.assertIn("attachment; filename=\"employee-roster-template.xlsx\"",
                      response.headers["content-disposition"])
        self.assertEqual(
            response.headers["content-type"],
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        employees = app.extract_employees(response.content, "employee-roster-template.xlsx", [])
        self.assertEqual(len(employees), 5)

    def test_leave_records_can_be_edited_and_deleted(self):
        client = TestClient(app.app)
        payload = {
            "employee_id": "1001", "leave_type": "Annual", "start_date": "2026-12-01",
            "end_date": "2026-12-02", "paid": True, "note": "Original note",
        }
        created = client.post("/api/leaves", json=payload)
        self.assertEqual(created.status_code, 200)

        updated_payload = {
            **payload, "leave_type": "Sick", "start_date": "2026-12-03",
            "end_date": "2026-12-04", "paid": False, "note": "Updated note",
        }
        updated = client.put(f"/api/leaves/{created.json()['id']}", json=updated_payload)
        self.assertEqual(updated.status_code, 200)
        self.assertEqual(updated.json()["leave_type"], "Sick")
        self.assertEqual(updated.json()["paid"], 0)
        self.assertEqual(updated.json()["note"], "Updated note")

        deleted = client.delete(f"/api/leaves/{created.json()['id']}")
        self.assertEqual(deleted.status_code, 200)
        self.assertEqual(client.get("/api/leaves").json(), [])
        self.assertEqual(client.put(f"/api/leaves/{created.json()['id']}", json=payload).status_code, 404)

    def test_payroll_salary_must_be_positive_and_profiles_can_be_deleted(self):
        client = TestClient(app.app)
        payload = {
            "employee_id": "1001", "monthly_salary": 0, "currency": "USD",
            "workdays_per_month": 26, "tax_deduction": 0, "other_deductions": 0,
            "working_days": [0, 1, 2, 3, 4, 5],
        }
        self.assertEqual(client.put("/api/payroll", json=payload).status_code, 422)

        payload["monthly_salary"] = 2500
        created = client.put("/api/payroll", json=payload)
        self.assertEqual(created.status_code, 200)
        payload["monthly_salary"] = 2750
        updated = client.put("/api/payroll", json=payload)
        self.assertEqual(updated.status_code, 200)
        self.assertEqual(updated.json()["monthly_salary"], 2750)

        deleted = client.delete("/api/payroll", params={"employee_id": "1001"})
        self.assertEqual(deleted.status_code, 200)
        self.assertEqual(client.get("/api/payroll").json(), [])
        self.assertEqual(
            client.delete("/api/payroll", params={"employee_id": "1001"}).status_code,
            404,
        )

    def test_roster_import_rejects_zero_monthly_salary(self):
        workbook = Workbook()
        workbook.active.title = "Employees"
        workbook.active.append(["Employee ID", "Employee Name", "Monthly Salary"])
        workbook.active.append(["1001", "Example", 0])
        stream = io.BytesIO()
        workbook.save(stream)

        with self.assertRaisesRegex(ValueError, "greater than zero"):
            app.extract_employees(stream.getvalue(), "roster.xlsx", [])
        workbook.close()

    def test_preview_requires_an_employee_roster(self):
        response = TestClient(app.app).post(
            "/api/preview",
            data={
                "mode": "weekly",
                "week_start": "2026-11-02",
                "month": "2026-11",
                "shift_start": "08:00",
                "shift_end": "17:00",
                "grace_minutes": "30",
            },
            files={"punch_file": ("punch.csv", b"No.,Date/Time\n1,11/02/2026 8:00 AM\n", "text/csv")},
        )

        self.assertEqual(response.status_code, 400)
        self.assertIn("Upload an employee roster", response.json()["detail"])

    def test_header_roster_imports_optional_salary_without_resetting_payroll(self):
        conn = app.db()
        conn.execute(
            """INSERT INTO payroll(employee_id,monthly_salary,currency,workdays_per_month,
            tax_deduction,other_deductions,working_days) VALUES(?,?,?,?,?,?,?)""",
            ("1", 1000, "USD", 24, 50, 10, "0,1,2,3,4"),
        )
        conn.execute(
            "INSERT INTO payroll(employee_id,monthly_salary,currency) VALUES(?,?,?)",
            ("2", 2400, "EUR"),
        )
        conn.commit()
        conn.close()
        roster = Workbook()
        sheet = roster.active
        sheet.title = "Employees"
        sheet.append(["Employee ID", "Employee Name", "Monthly Salary (optional)"])
        sheet.append(["1", "Alex", 2750])
        sheet.append(["2", "Sam", None])
        stream = io.BytesIO()
        roster.save(stream)

        imported = app.save_attendance_template("roster.xlsx", stream.getvalue())

        self.assertEqual(imported[0]["salary"], 2750.0)
        conn = app.db()
        alex = conn.execute("SELECT * FROM payroll WHERE employee_id='1'").fetchone()
        sam = conn.execute("SELECT * FROM payroll WHERE employee_id='2'").fetchone()
        conn.close()
        self.assertEqual((alex["monthly_salary"], alex["currency"], alex["workdays_per_month"],
                          alex["tax_deduction"], alex["other_deductions"], alex["working_days"]),
                         (2750, "USD", 24, 50, 10, "0,1,2,3,4"))
        self.assertEqual((sam["monthly_salary"], sam["currency"]), (2400, "EUR"))
        roster.close()

    def test_nonweekly_roster_requires_employee_name_and_id_headers(self):
        workbook = Workbook()
        workbook.active.title = "Employees"
        workbook.active.append(["Staff Number", "Full Name"])
        workbook.active.append(["A1", "Alex"])
        stream = io.BytesIO()
        workbook.save(stream)
        with self.assertRaisesRegex(ValueError, "Employee Name and Employee ID"):
            app.extract_employees(stream.getvalue(), "roster.xlsx", [])
        workbook.close()

    def test_parses_multiple_no_datetime_pairs_and_marks_corrupt_dates(self):
        rows = [
            ["No.", "Date/Time", "", "No.", "Date/Time"],
            ["001", "11/02/2026 7:00:00 AM", "", 2, "11/03/2026 broken"],
        ]
        punches, warnings = app.parse_rows(rows)
        self.assertEqual([p["id"] for p in punches], ["1", "2"])
        self.assertEqual(punches[0]["at"], datetime(2026, 11, 2, 7))
        self.assertFalse(punches[0]["invalid"])
        self.assertTrue(punches[1]["invalid"])
        self.assertTrue(warnings)

    def test_single_punch_is_reported_as_missing_out(self):
        review = app.collect_review(
            [{"id": "1", "at": datetime(2026, 11, 2, 7, 30)}],
            [{"id": "1", "name": "Alex"}],
            [date(2026, 11, 2)], "", "", 0,
        )
        self.assertEqual(review["employees"][0]["days"][0]["in"], "07:30:00")
        self.assertIsNone(review["employees"][0]["days"][0]["out"])
        self.assertEqual(len(review["missing_out"]), 1)

    def test_punches_before_noon_are_in_and_noon_or_later_are_out(self):
        work_date = date(2026, 11, 2)
        punches = [
            {"id": "1", "at": datetime(2026, 11, 2, 12, 0)},
            {"id": "1", "at": datetime(2026, 11, 2, 17, 2)},
        ]
        review = app.collect_review(
            punches, [{"id": "1", "name": "Tamiru Yitbarek"}],
            [work_date], "08:00", "17:00", 30,
        )
        day = review["employees"][0]["days"][0]
        self.assertIsNone(day["in"])
        self.assertEqual(day["out"], "17:02:00")
        self.assertEqual(day["status"], "Time")
        self.assertEqual(day["in_status"], "A")
        self.assertEqual(review["missing_in"], [
            {"id": "1", "name": "Tamiru Yitbarek", "date": work_date.isoformat()}
        ])
        self.assertEqual(review["missing_out"], [])

        contents, _, _ = app.export_workbook(
            None, None, review, [work_date], punches, "weekly",
        )
        workbook = load_workbook(io.BytesIO(contents), data_only=False)
        self.assertEqual(workbook.active["D4"].value, "A")
        self.assertEqual(workbook.active["E4"].value, datetime(2026, 11, 2, 17, 2))
        self.assertEqual(workbook.active["D4"].fill.fgColor.rgb, "FFF4CCCC")
        workbook.close()

    def test_sundays_are_excluded_from_monthly_and_weekly_dates(self):
        monthly_dates = app.month_dates("2026-11")
        self.assertEqual(len(monthly_dates), 25)
        self.assertTrue(all(work_date.weekday() != 6 for work_date in monthly_dates))
        self.assertEqual(
            app.week_dates(date(2026, 11, 1)),
            [date(2026, 11, day) for day in (2, 3, 4, 5, 6, 7)],
        )

    def test_report_filenames_describe_the_selected_attendance_period(self):
        weekly_dates = app.week_dates(date(2026, 11, 30))
        self.assertEqual(
            app.report_filename(weekly_dates, "weekly"),
            "Nov 30 - Dec 05 Weekly Attendance.xlsx",
        )
        self.assertEqual(
            app.report_filename(app.month_dates("2026-11"), "monthly"),
            "Nov 01 - Nov 30 Monthly Attendance.xlsx",
        )

    def test_multiple_punches_use_only_earliest_in_and_latest_out(self):
        punches = [
            {"id": "1", "at": datetime(2026, 11, 2, 8, 40)},
            {"id": "1", "at": datetime(2026, 11, 2, 12, 0)},
            {"id": "1", "at": datetime(2026, 11, 2, 13, 0)},
            {"id": "1", "at": datetime(2026, 11, 2, 17, 15)},
        ]
        review = app.collect_review(
            punches, [{"id": "1", "name": "Alex"}], [date(2026, 11, 2)], "08:00", "17:00", 10,
        )
        day = review["employees"][0]["days"][0]
        self.assertEqual((day["in"], day["out"]), ("08:40:00", "17:15:00"))
        self.assertEqual((day["late_minutes"], day["early_leave_minutes"]), (30, 0))
        self.assertEqual(review["employees"][0]["counts"]["late_in_days"], 1)

    def test_grace_early_arrival_early_out_and_saturday_rules(self):
        dates = [date(2026, 11, 2), date(2026, 11, 3), date(2026, 11, 5), date(2026, 11, 7)]
        punches = [
            {"id": "1", "at": datetime(2026, 11, 2, 8, 45)},
            {"id": "1", "at": datetime(2026, 11, 2, 16, 50)},
            {"id": "1", "at": datetime(2026, 11, 3, 5, 30)},
            {"id": "1", "at": datetime(2026, 11, 3, 16, 55)},
            {"id": "1", "at": datetime(2026, 11, 5, 8, 30)},
            {"id": "1", "at": datetime(2026, 11, 5, 16, 55)},
            {"id": "1", "at": datetime(2026, 11, 7, 8, 20)},
            {"id": "1", "at": datetime(2026, 11, 7, 17, 5)},
        ]
        review = app.collect_review(
            punches, [{"id": "1", "name": "Alex"}], dates, "08:00", "17:00", 30,
        )
        employee = review["employees"][0]
        self.assertEqual(employee["days"][0]["late_minutes"], 15)
        self.assertEqual(employee["days"][0]["early_leave_minutes"], 5)
        self.assertEqual(employee["days"][1]["late_minutes"], 0)
        self.assertEqual(employee["days"][1]["early_leave_minutes"], 0)
        self.assertEqual(employee["days"][2]["late_minutes"], 0)
        self.assertEqual(employee["days"][2]["early_leave_minutes"], 0)
        self.assertEqual(employee["counts"]["early_in_minutes"], 150)
        self.assertIsNone(employee["days"][3]["out"])
        self.assertTrue(employee["days"][3]["ignore_out"])
        self.assertEqual(review["missing_out"], [])
        contents, _, _ = app.export_workbook(None, None, review, dates, punches, "weekly")
        workbook = load_workbook(io.BytesIO(contents), data_only=False)
        self.assertIsNone(workbook.active["K4"].value)
        workbook.close()

    def test_late_in_and_early_out_boundaries_and_highlights(self):
        work_date = date(2026, 11, 2)
        employees = [{"id": "1", "name": "Alex"}]
        dates = [work_date]
        cases = [
            (datetime(2026, 11, 2, 7, 30), datetime(2026, 11, 2, 17, 0), False, False),
            (datetime(2026, 11, 2, 8, 30, 59), datetime(2026, 11, 2, 16, 55), False, False),
            (datetime(2026, 11, 2, 8, 31), datetime(2026, 11, 2, 16, 55), False, False),
            (datetime(2026, 11, 2, 8, 31, 1), datetime(2026, 11, 2, 16, 54, 59), True, True),
            (datetime(2026, 11, 2, 8, 31, 1), datetime(2026, 11, 2, 17, 15, 1), True, False),
        ]
        for check_in, check_out, late_in, early_out in cases:
            with self.subTest(check_in=check_in, check_out=check_out):
                punches = [{"id": "1", "at": check_in}, {"id": "1", "at": check_out}]
                review = app.collect_review(punches, employees, dates, "08:00", "17:00", 30)
                day = review["employees"][0]["days"][0]
                self.assertEqual(day["in_status"] == "LATE", late_in)
                self.assertEqual(day["out_status"] == "LATE", early_out)
                self.assertEqual(day["early_leave_minutes"] > 0, early_out)
                contents, _, _ = app.export_workbook(None, None, review, dates, punches, "weekly")
                workbook = load_workbook(io.BytesIO(contents), data_only=False)
                sheet = workbook.active
                self.assertEqual(sheet["D4"].number_format, "h:mm AM/PM")
                self.assertNotIn("s", sheet["D4"].number_format.casefold())
                self.assertEqual(sheet["D4"].fill.fgColor.rgb.endswith("8B5A2B"), late_in)
                self.assertEqual(sheet["E4"].fill.fgColor.rgb.endswith("8B5A2B"), early_out)
                if not late_in:
                    self.assertEqual(sheet["D4"].fill.fgColor.rgb, "FFC6EFCE")
                self.assertFalse(sheet["I4"].fill.fgColor.rgb.endswith("8B5A2B"))
                workbook.close()

    def test_minute_totals_format_as_hours_and_minutes(self):
        self.assertEqual(app.format_minutes_as_duration(45), "45min")
        self.assertEqual(app.format_minutes_as_duration(120), "2hr")
        self.assertEqual(app.format_minutes_as_duration(83), "1hr 23min")
        self.assertEqual(app.format_minutes_as_duration(0), "0min")

    def test_review_retains_seconds_but_excel_hides_them(self):
        review = app.collect_review(
            [{"id": "1", "at": datetime(2026, 11, 2, 8, 30, 59)},
             {"id": "1", "at": datetime(2026, 11, 2, 17, 0, 59)}],
            [{"id": "1", "name": "Alex"}], [date(2026, 11, 2)], "08:00", "17:00", 30,
        )
        day = review["employees"][0]["days"][0]
        self.assertEqual((day["in"], day["out"]), ("08:30:59", "17:00:59"))
        self.assertEqual(day["in_status"], "Time")
        self.assertEqual(day["out_status"], "Time")
        contents, _, _ = app.export_workbook(
            None, None, review, [date(2026, 11, 2)], [], "weekly",
        )
        workbook = load_workbook(io.BytesIO(contents), data_only=False)
        self.assertEqual(workbook.active["D4"].value, datetime(2026, 11, 2, 8, 30, 59))
        self.assertEqual(workbook.active["D4"].number_format, "h:mm AM/PM")
        workbook.close()

    def test_monthly_summary_uses_compact_duration_labels(self):
        work_date = date(2026, 11, 2)
        punches = [
            {"id": "1", "at": datetime(2026, 11, 2, 8, 31, 1)},
            {"id": "1", "at": datetime(2026, 11, 2, 16, 0)},
        ]
        review = app.collect_review(punches, [{"id": "1", "name": "Alex"}],
                                    [work_date], "08:00", "17:00", 30)
        contents, _, _ = app.export_workbook(None, None, review, [work_date], punches, "weekly")
        workbook = load_workbook(io.BytesIO(contents), data_only=False)
        sheet = workbook.active
        self.assertEqual(sheet["D4"].value, datetime(2026, 11, 2, 8, 31, 1))
        self.assertEqual(sheet["E4"].value, datetime(2026, 11, 2, 16, 0))
        self.assertEqual(sheet["G4"].value, "0min")
        self.assertEqual(sheet["H4"].value, "55min")
        self.assertEqual(sheet["I4"].value, "1min")
        self.assertTrue(sheet["D4"].fill.fgColor.rgb.endswith("8B5A2B"))
        self.assertTrue(sheet["D4"].font.bold)
        self.assertTrue(sheet["E4"].font.bold)
        self.assertFalse(sheet["I4"].fill.fgColor.rgb.endswith("8B5A2B"))
        workbook.close()

    def test_saved_work_schedule_marks_nonworking_days_off(self):
        conn = app.db()
        conn.execute(
            "INSERT INTO payroll(employee_id,working_days) VALUES('1','0,1,2,3,4,5')"
        )
        conn.commit()
        conn.close()
        review = app.collect_review(
            [], [{"id": "1", "name": "Alex"}],
            [date(2026, 11, 1), date(2026, 11, 2)], "", "", 0,
        )
        self.assertEqual(review["employees"][0]["days"][0]["status"], "O")
        self.assertEqual(review["employees"][0]["days"][1]["status"], "A")

    def test_leave_and_status_override_take_priority(self):
        conn = app.db()
        conn.execute(
            "INSERT INTO leaves(employee_id,leave_type,start_date,end_date,paid) VALUES(?,?,?,?,?)",
            ("1", "Annual", "2026-11-02", "2026-11-02", 1),
        )
        conn.commit()
        conn.close()
        review = app.collect_review(
            [{"id": "1", "at": datetime(2026, 11, 2, 8)}],
            [{"id": "1", "name": "Alex"}], [date(2026, 11, 2)], "", "", 0,
        )
        self.assertEqual(review["employees"][0]["days"][0]["status"], "L")
        self.assertEqual(review["employees"][0]["counts"]["L"], 1)

    def test_monthly_export_is_one_formula_free_sheet(self):
        review = app.collect_review(
            [{"id": "1", "at": datetime(2026, 11, 2, 8)},
             {"id": "1", "at": datetime(2026, 11, 2, 17)}],
            [{"id": "1", "name": "Alex"}], [date(2026, 11, 2)], "08:00", "17:00", 30,
        )
        contents, _, _ = app.export_workbook(
            None, None, review, [date(2026, 11, 2)],
            [{"id": "1", "at": datetime(2026, 11, 2, 8), "invalid": False},
             {"id": "1", "at": datetime(2026, 11, 2, 17), "invalid": False}],
            "monthly",
        )
        book = load_workbook(io.BytesIO(contents), data_only=False)
        self.assertEqual(book.sheetnames, ["Monthly Attendance"])
        sheet = book.active
        self.assertEqual(sheet["D1"].value, datetime(2026, 11, 2))
        self.assertEqual(sheet["D2"].value, "Monday")
        self.assertEqual(sheet["D3"].value, "IN")
        self.assertEqual(sheet["E3"].value, "OUT")
        self.assertEqual(sheet["D4"].value, datetime(2026, 11, 2, 8))
        self.assertEqual(sheet["E4"].value, datetime(2026, 11, 2, 17))
        self.assertEqual((sheet["F3"].value, sheet["I3"].value), ("Absent days", "Late time"))
        self.assertEqual(sheet["F4"].value, 0)
        self.assertEqual(sheet.max_column, 9)
        self.assertFalse(any(isinstance(cell.value, str) and cell.value.startswith("=")
                             for row in sheet.iter_rows() for cell in row))
        book.close()

    def test_export_source_sheets_ignore_middle_punches(self):
        punches = [
            {"id": "1", "at": datetime(2026, 11, 2, 8, 0)},
            {"id": "1", "at": datetime(2026, 11, 2, 12, 0)},
            {"id": "1", "at": datetime(2026, 11, 2, 13, 0)},
            {"id": "1", "at": datetime(2026, 11, 2, 17, 0)},
        ]
        employees = [{"id": "1", "name": "Alex", "lookup_value": 1}]
        review = app.collect_review(punches, employees, [date(2026, 11, 2)], "", "", 0)
        content, _, _ = app.export_workbook(None, None, review, [date(2026, 11, 2)], punches, "weekly")
        book = load_workbook(io.BytesIO(content), data_only=False)
        self.assertEqual(book.sheetnames, ["Weekly Attendace"])
        self.assertEqual(book.active["D4"].value, datetime(2026, 11, 2, 8))
        self.assertEqual(book.active["E4"].value, datetime(2026, 11, 2, 17))
        book.close()

    def test_absent_day_count_is_in_the_single_sheet_summary(self):
        review = app.collect_review([], [{"id": "1", "name": "Alex"}], [date(2026, 11, 2)], "", "", 0)
        contents, _, _ = app.export_workbook(None, None, review, [date(2026, 11, 2)], [], "monthly")
        book = load_workbook(io.BytesIO(contents), data_only=False)
        self.assertEqual(book.active["F4"].value, 1)
        book.close()

    def test_template_employee_names_and_merged_date_headers_are_supported(self):
        template_book = Workbook()
        main = template_book.active
        main.title = "Weekly Attendace"
        main.append(["No", "Name", "ID"])
        main.append(["No", "Name", "ID"])
        main.append(["", "", "", "IN", "OUT"])
        main.append([1, "Alex Employee", "001"])
        main.merge_cells("D1:E1")
        main.merge_cells("D2:E2")
        for title in ("Sheet1", "Sheet2", "Sheet3", "Sheet4"):
            template_book.create_sheet(title)
        output = io.BytesIO()
        template_book.save(output)
        template = output.getvalue()
        punches = [
            {"id": "1", "at": datetime(2026, 11, 2, 8), "invalid": False},
            {"id": "1", "at": datetime(2026, 11, 2, 17), "invalid": False},
        ]
        employees = app.extract_employees(template, "hr-template.xlsx", punches)
        self.assertEqual(employees, [{"id": "1", "name": "Alex Employee", "lookup_value": 1}])
        review = app.collect_review(punches, employees, [date(2026, 11, 2)], "", "", 0)
        content, _, _ = app.export_workbook(template, "hr-template.xlsx", review,
                                             [date(2026, 11, 2)], punches, "weekly")
        result = load_workbook(io.BytesIO(content), data_only=False)
        self.assertEqual(result.sheetnames, ["Weekly Attendace"])
        self.assertEqual(result["Weekly Attendace"]["B4"].value, "Alex Employee")
        self.assertEqual(result["Weekly Attendace"]["D4"].value, datetime(2026, 11, 2, 8))
        self.assertIn("D1:E1", {str(item) for item in result["Weekly Attendace"].merged_cells.ranges})
        self.assertFalse(any(isinstance(cell.value, str) and cell.value.startswith("=")
                             for row in result.active.iter_rows() for cell in row))
        result.close()


if __name__ == "__main__":
    unittest.main()
