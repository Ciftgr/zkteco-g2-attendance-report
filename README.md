# zkteco-g2-attendance-report
## Known Edge Cases & Limitations

- **Multiple punches per day:** If an employee badges in and out multiple times on the same date (for example, morning arrival and evening departure), `Daily Punches` collapses them into a single row showing `first_punch`, `last_punch`, and `punch_count`, and the `Pointage` grids mark the employee as **`P`**.
- **Malformed or blank lines in `.dat`/`.txt`:** Empty lines, rows with fewer than 2 columns, and unparseable timestamps are silently skipped (`errors="coerce"`) rather than crashing the report.
- **CSV column name variations:** The parser normalizes headers case-insensitively and accepts common ZKTeco export aliases (`user id`, `userid`, `employeeid`, `ac-no`, `time`, `date/time`, `datetime`, `status`, `state`).
- **Missing `employees.csv`:** The roster file is optional. If absent, the script still runs and falls back to displaying numeric `EmployeeID` values in place of full names.
- **Single-month `Pointage` grids:** `Pointage 1-15` and `Pointage 16-28/29/30/31` are built for the **most recent month** detected in the log (`latest_date`). If an export spans multiple months, older months still appear in `Daily Punches` and `Summary` counts.
- **Overnight shifts & timezones:** Punches are grouped by local calendar date as exported by the terminal; overnight shifts crossing midnight are split across two dates, and no timezone conversion is applied.
- **Excel formula evaluation:** `openpyxl` writes live `=COUNTIF(...)` and `=SUM(...)` formula strings without pre-calculating cached values. Open the `.xlsx` file in Microsoft Excel or LibreOffice Calc to recalculate totals.
