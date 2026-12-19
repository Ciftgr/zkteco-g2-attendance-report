import tempfile
import unittest
from pathlib import Path

import openpyxl

import attendance_report


class TestEdgeCases(unittest.TestCase):
    def test_malformed_and_blank_lines_are_skipped(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            dat_path = Path(tmpdir) / "messy.dat"
            dat_path.write_text(
                "\n"
                "101\t2026-12-01 08:00:00\t0\t1\t0\n"
                "BAD_LINE\n"
                "102\tNOT-A-DATE\t0\t1\t0\n"
                "   \n"
                "101\t2026-12-01 17:05:00\t1\t1\t0\n",
                encoding="utf-8",
            )
            df = attendance_report.parse_zk_log(str(dat_path))
            self.assertEqual(len(df), 2)
            self.assertTrue((df["user_id"] == "101").all())

    def test_missing_employees_file_falls_back_to_employee_id(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            dat_path = Path(tmpdir) / "attlog.dat"
            out_path = Path(tmpdir) / "report.xlsx"
            missing_roster = Path(tmpdir) / "does_not_exist.csv"

            dat_path.write_text(
                "205\t2026-12-02 08:15:00\t0\t1\t0\n",
                encoding="utf-8",
            )
            attendance_report.generate_report(
                input_file=str(dat_path),
                output_file=str(out_path),
                employees_file=str(missing_roster),
            )

            wb = openpyxl.load_workbook(out_path, data_only=False)
            ws = wb["Pointage 1-15"]
            self.assertEqual(ws.cell(row=2, column=1).value, "205")
            self.assertEqual(ws.cell(row=2, column=2).value, "205")

    def test_csv_header_aliases_are_normalized(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            csv_path = Path(tmpdir) / "aliases.csv"
            csv_path.write_text(
                "AC-No,Date/Time,State\n"
                "301,2026-12-03 08:30:00,Check-In\n"
                "301,2026-12-03 17:30:00,Check-Out\n",
                encoding="utf-8",
            )
            df = attendance_report.parse_zk_log(str(csv_path))
            self.assertEqual(len(df), 2)
            self.assertEqual(df["user_id"].iloc[0], "301")

    def test_multi_month_log_builds_pointage_for_latest_month(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            dat_path = Path(tmpdir) / "multi_month.dat"
            out_path = Path(tmpdir) / "report.xlsx"
            dat_path.write_text(
                "101\t2026-11-28 08:00:00\t0\t1\t0\n"
                "101\t2026-12-05 08:00:00\t0\t1\t0\n",
                encoding="utf-8",
            )
            attendance_report.generate_report(
                input_file=str(dat_path),
                output_file=str(out_path),
                employees_file=str(Path(tmpdir) / "none.csv"),
            )
            wb = openpyxl.load_workbook(out_path, data_only=False)
            self.assertIn("Pointage 16-31", wb.sheetnames)
            self.assertEqual(wb["Daily Punches"].max_row, 3)  # header + 2 dates


if __name__ == "__main__":
    unittest.main()





