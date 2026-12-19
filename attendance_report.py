import calendar
from datetime import date
from pathlib import Path
import pandas as pd
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def parse_zk_log(input_file: str) -> pd.DataFrame:
    """Parse ZKTeco G2 exported .dat/.txt (tab/space-delimited) or .csv logs."""
    path = Path(input_file)
    if not path.exists():
        raise FileNotFoundError(f"Log file not found: {input_file}")

    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path)
        df.columns = [c.strip().lower() for c in df.columns]
        rename_map = {
            "user id": "user_id",
            "userid": "user_id",
            "employeeid": "user_id",
            "ac-no": "user_id",
            "time": "timestamp",
            "date/time": "timestamp",
            "datetime": "timestamp",
            "status": "status_code",
            "state": "status_code",
        }
        df = df.rename(columns=rename_map)
        if {"user_id", "timestamp"}.issubset(df.columns):
            df["user_id"] = df["user_id"].astype(str).str.strip()
            df["timestamp"] = pd.to_datetime(df["timestamp"], errors="coerce")
            df["date"] = df["timestamp"].dt.date
            return df.dropna(subset=["user_id", "date"])

    # Standard ZKTeco .dat / .txt format:
    # <UserID> <YYYY-MM-DD HH:MM:SS> <Status> <VerifyMode> <WorkCode>
    rows = []
    with path.open("r", encoding="utf-8", errors="replace") as handle:
        for raw_line in handle:
            line = raw_line.strip()
            if not line:
                continue
            parts = line.split()
            if len(parts) < 2:
                continue
            user_id = parts[0].strip()
            timestamp_str = (
                f"{parts[1]} {parts[2]}"
                if len(parts) >= 3 and ":" in parts[2]
                else parts[1]
            )
            status_code = parts[3] if len(parts) >= 4 else "0"
            timestamp = pd.to_datetime(timestamp_str, errors="coerce")
            if pd.isna(timestamp):
                continue
            rows.append(
                {
                    "user_id": user_id,
                    "timestamp": timestamp,
                    "date": timestamp.date(),
                    "status_code": str(status_code),
                }
            )

    return pd.DataFrame(rows)


def load_employees(employees_file: str = "employees.csv") -> pd.DataFrame:
    """Optional roster mapping ZKTeco UserID to Name and Role."""
    path = Path(employees_file)
    if not path.exists():
        return pd.DataFrame(columns=["user_id", "Name", "Role"])
    roster = pd.read_csv(path)
    roster.columns = [c.strip() for c in roster.columns]
    id_col = next(
        (c for c in roster.columns if c.lower() in {"userid", "user_id", "employeeid", "id"}),
        None,
    )
    if not id_col:
        return pd.DataFrame(columns=["user_id", "Name", "Role"])
    roster = roster.rename(columns={id_col: "user_id"})
    roster["user_id"] = roster["user_id"].astype(str).str.strip()
    if "Name" not in roster.columns:
        roster["Name"] = roster["user_id"]
    if "Role" not in roster.columns:
        roster["Role"] = ""
    return roster[["user_id", "Name", "Role"]].drop_duplicates(subset=["user_id"])


def build_pointage_grid(
    daily: pd.DataFrame,
    roster: pd.DataFrame,
    user_ids: list[str],
    year: int,
    month: int,
    start_day: int,
    end_day: int,
) -> pd.DataFrame:
    """Build a bi-weekly Feuille de Pointage matrix with 'P' (Present) and 'A' (Absent)."""
    roster_map = roster.set_index("user_id").to_dict(orient="index") if not roster.empty else {}

    month_daily = daily[
        daily["date"].apply(lambda d: d.year == year and d.month == month and start_day <= d.day <= end_day)
    ]
    present_lookup = {
        uid: set(group["date"].apply(lambda d: d.day))
        for uid, group in month_daily.groupby("user_id")
    }

    day_cols = [str(d) for d in range(start_day, end_day + 1)]
    grid_rows = []
    for uid in user_ids:
        info = roster_map.get(uid, {})
        present_days = present_lookup.get(uid, set())
        row = {
            "EmployeeID": uid,
            "Name": info.get("Name", uid),
            "Role": info.get("Role", ""),
        }
        for d in range(start_day, end_day + 1):
            row[str(d)] = "P" if d in present_days else "A"
        row["Total P"] = None
        row["Total A"] = None
        row["Observations"] = ""
        grid_rows.append(row)

    ordered_cols = ["EmployeeID", "Name", "Role"] + day_cols + ["Total P", "Total A", "Observations"]
    return pd.DataFrame(grid_rows, columns=ordered_cols)


def style_pointage_sheet(ws, year: int, month: int, start_day: int, end_day: int) -> None:
    """Apply header styling, weekend shading, COUNTIF totals, bottom summary row, and P/A rules."""
    max_row = ws.max_row
    if max_row < 2:
        return

    header_fill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    weekend_header_fill = PatternFill(start_color="374151", end_color="374151", fill_type="solid")
    weekend_cell_fill = PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid")
    footer_fill = PatternFill(start_color="F3F4F6", end_color="F3F4F6", fill_type="solid")
    total_font = Font(bold=True)
    top_thin_border = Border(
        top=Side(style="thin", color="374151"),
        bottom=Side(style="double", color="1F2937"),
    )

    present_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    present_font = Font(color="166534", bold=True)
    absent_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    absent_font = Font(color="991B1B", bold=True)

    day_count = end_day - start_day + 1
    first_day_col = 4  # After EmployeeID, Name, Role
    last_day_col = first_day_col + day_count - 1
    total_p_col = last_day_col + 1
    total_a_col = last_day_col + 2

    first_day_letter = get_column_letter(first_day_col)
    last_day_letter = get_column_letter(last_day_col)
    total_p_letter = get_column_letter(total_p_col)
    total_a_letter = get_column_letter(total_a_col)

    ws.freeze_panes = f"{first_day_letter}2"

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        col_letter = get_column_letter(col_idx)

        if first_day_col <= col_idx <= last_day_col:
            day_num = start_day + (col_idx - first_day_col)
            is_weekend = date(year, month, day_num).weekday() >= 5
            cell.fill = weekend_header_fill if is_weekend else header_fill
            ws.column_dimensions[col_letter].width = 5.5

            if is_weekend:
                for row_idx in range(2, max_row + 1):
                    ws.cell(row=row_idx, column=col_idx).fill = weekend_cell_fill
        else:
            cell.fill = header_fill
            if col_idx == 2:
                ws.column_dimensions[col_letter].width = 24
            elif col_idx == 3:
                ws.column_dimensions[col_letter].width = 18
            elif col_idx == ws.max_column:
                ws.column_dimensions[col_letter].width = 24
            else:
                ws.column_dimensions[col_letter].width = 12

    for row_idx in range(2, max_row + 1):
        for col_idx in range(first_day_col, last_day_col + 1):
            ws.cell(row=row_idx, column=col_idx).alignment = Alignment(horizontal="center", vertical="center")

        p_cell = ws.cell(row=row_idx, column=total_p_col)
        p_cell.value = f'=COUNTIF({first_day_letter}{row_idx}:{last_day_letter}{row_idx},"P")'
        p_cell.alignment = Alignment(horizontal="center", vertical="center")
        p_cell.font = total_font

        a_cell = ws.cell(row=row_idx, column=total_a_col)
        a_cell.value = f'=COUNTIF({first_day_letter}{row_idx}:{last_day_letter}{row_idx},"A")'
        a_cell.alignment = Alignment(horizontal="center", vertical="center")
        a_cell.font = total_font

    totals_row = max_row + 1
    ws.cell(row=totals_row, column=1, value="TOTAL").font = total_font
    ws.cell(row=totals_row, column=2, value="Headcount Present").font = total_font

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=totals_row, column=col_idx)
        cell.fill = footer_fill
        cell.border = top_thin_border
        if col_idx >= first_day_col:
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.font = total_font

    for col_idx in range(first_day_col, last_day_col + 1):
        col_letter = get_column_letter(col_idx)
        ws.cell(row=totals_row, column=col_idx).value = f'=COUNTIF({col_letter}2:{col_letter}{max_row},"P")'

    ws.cell(row=totals_row, column=total_p_col).value = f"=SUM({total_p_letter}2:{total_p_letter}{max_row})"
    ws.cell(row=totals_row, column=total_a_col).value = f"=SUM({total_a_letter}2:{total_a_letter}{max_row})"

    day_range = f"{first_day_letter}2:{last_day_letter}{max_row}"
    ws.conditional_formatting.add(
        day_range,
        CellIsRule(operator="equal", formula=['"P"'], stopIfTrue=True, fill=present_fill, font=present_font),
    )
    ws.conditional_formatting.add(
        day_range,
        CellIsRule(operator="equal", formula=['"A"'], stopIfTrue=True, fill=absent_fill, font=absent_font),
    )


def generate_report(
    input_file: str = "attlog.dat",
    output_file: str = "attendance_summary.xlsx",
    employees_file: str = "employees.csv",
) -> None:
    logs = parse_zk_log(input_file)
    if logs.empty:
        raise ValueError(f"No valid attendance records found in {input_file}")

    daily = (
        logs.groupby(["user_id", "date"], as_index=False)
        .agg(
            first_punch=("timestamp", "min"),
            last_punch=("timestamp", "max"),
            punch_count=("timestamp", "count"),
        )
    )

    all_dates = sorted(daily["date"].unique())
    total_working_days = len(all_dates)

    latest_date = all_dates[-1]
    target_year, target_month = latest_date.year, latest_date.month
    last_day_of_month = calendar.monthrange(target_year, target_month)[1]

    roster = load_employees(employees_file)
    user_ids = sorted(set(daily["user_id"]).union(set(roster["user_id"])))

    summary_rows = []
    for uid in user_ids:
        user_days = daily[daily["user_id"] == uid]
        present_days = user_days["date"].nunique()
        absent_days = max(total_working_days - present_days, 0)
        rate = round((absent_days / total_working_days) * 100, 1) if total_working_days else 0.0
        summary_rows.append(
            {
                "EmployeeID": uid,
                "Days Present": present_days,
                "Days Absent": absent_days,
                "Total Days": total_working_days,
                "Absenteeism Rate (%)": rate,
            }
        )

    summary = pd.DataFrame(summary_rows)
    if not roster.empty:
        summary = roster.merge(summary, left_on="user_id", right_on="EmployeeID", how="right")
        summary["Name"] = summary["Name"].fillna(summary["EmployeeID"])
        summary["Role"] = summary["Role"].fillna("")
        cols = ["EmployeeID", "Name", "Role", "Days Present", "Days Absent", "Total Days", "Absenteeism Rate (%)"]
    else:
        cols = ["EmployeeID", "Days Present", "Days Absent", "Total Days", "Absenteeism Rate (%)"]
    summary = summary[cols].sort_values("EmployeeID")

    sheet_1_15 = "Pointage 1-15"
    sheet_16_end = f"Pointage 16-{last_day_of_month}"

    grid_1_15 = build_pointage_grid(daily, roster, user_ids, target_year, target_month, 1, 15)
    grid_16_end = build_pointage_grid(daily, roster, user_ids, target_year, target_month, 16, last_day_of_month)

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        summary.to_excel(writer, index=False, sheet_name="Summary")
        grid_1_15.to_excel(writer, index=False, sheet_name=sheet_1_15)
        grid_16_end.to_excel(writer, index=False, sheet_name=sheet_16_end)
        daily.sort_values(["date", "user_id"]).to_excel(writer, index=False, sheet_name="Daily Punches")

        wb = writer.book
        style_pointage_sheet(wb[sheet_1_15], target_year, target_month, 1, 15)
        style_pointage_sheet(wb[sheet_16_end], target_year, target_month, 16, last_day_of_month)

    print(
        f"Report saved to {output_file} "
        f"({target_year}-{target_month:02d}, {total_working_days} active dates detected)"
    )


if __name__ == "__main__":
    generate_report()
