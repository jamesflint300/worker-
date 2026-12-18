import os
import re
import math
import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def parse_time_value(val):
    """Parse Excel time values (time, datetime, float fraction, or string) into minutes from midnight."""
    if val is None or str(val).strip() == "":
        return None
    if isinstance(val, datetime.datetime):
        return val.hour * 60 + val.minute + val.second / 60.0
    if isinstance(val, datetime.time):
        return val.hour * 60 + val.minute + val.second / 60.0
    if isinstance(val, (int, float)):
        # Excel stores time as fraction of a 24-hour day
        frac = float(val) % 1.0
        return frac * 24.0 * 60.0

    s = str(val).strip().upper()
    s = re.sub(r"\s+", " ", s)
    for fmt in ("%H:%M:%S", "%H:%M", "%I:%M:%S %p", "%I:%M %p", "%I:%M%p", "%I:%M:%S%p"):
        try:
            dt = datetime.datetime.strptime(s, fmt)
            return dt.hour * 60 + dt.minute + dt.second / 60.0
        except ValueError:
            continue
    return None


def format_minutes(mins):
    """Format minutes from midnight as HH:MM."""
    if mins is None:
        return "-"
    total_m = int(round(mins)) % (24 * 60)
    h = total_m // 60
    m = total_m % 60
    return f"{h:02d}:{m:02d}"


def safe_float(val, default=0.0):
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return default


def format_date_value(val):
    if val is None:
        return ""
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime("%Y-%m-%d")
    return str(val).strip()


def find_column_map(headers):
    """Map flexible Excel column headers to internal field names."""
    normalized = [str(h).strip().lower() if h is not None else "" for h in headers]

    def match_any(keywords):
        for idx, h in enumerate(normalized):
            for kw in keywords:
                if kw == h or kw in h:
                    return idx
        return None

    return {
        "worker_id": match_any(["worker id", "emp id", "employee id", "card no", "id no", "id"]),
        "name": match_any(["worker name", "employee name", "full name", "name"]),
        "department": match_any(["department", "dept", "section", "line", "designation"]),
        "date": match_any(["date", "work date", "day"]),
        "in_time": match_any(["in time", "in-time", "check in", "entry", "in"]),
        "out_time": match_any(["out time", "out-time", "check out", "exit", "out"]),
        "basic": match_any(["basic salary", "basic pay", "basic"]),
        "ot_rate": match_any(["ot rate", "overtime rate", "hourly rate", "rate"]),
    }


def apply_rounding(hours, mode):
    if hours <= 0:
        return 0.0
    if mode == "half_floor":
        return math.floor(hours * 2.0) / 2.0
    if mode == "half_nearest":
        return round(hours * 2.0) / 2.0
    if mode == "hour_floor":
        return float(math.floor(hours))
    return round(hours, 2)


def calculate_overtime_from_excel(
    input_path,
    duty_hours=8.0,
    break_hours=1.0,
    rate_mode="excel_or_104",
    custom_divisor=104.0,
    rounding_mode="exact",
    max_ot_hours=None,
):
    wb = openpyxl.load_workbook(input_path, data_only=True)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise ValueError("Excel sheet is empty.")

    # Find header row (first non-empty row with at least 3 cells)
    header_idx = 0
    for idx, r in enumerate(rows):
        non_empty = sum(1 for c in r if c is not None and str(c).strip() != "")
        if non_empty >= 3:
            header_idx = idx
            break

    col_map = find_column_map(rows[header_idx])
    if col_map["in_time"] is None or col_map["out_time"] is None:
        raise ValueError(
            "Could not find 'In Time' and 'Out Time' columns in the Excel file.\n"
            "Please check the sample template for the expected column names."
        )

    daily_records = []
    summary_map = {}

    for r in rows[header_idx + 1:]:
        if all(c is None or str(c).strip() == "" for c in r):
            continue

        def get_cell(key):
            idx = col_map.get(key)
            if idx is None or idx >= len(r):
                return None
            return r[idx]

        worker_id = str(get_cell("worker_id") or "").strip()
        name = str(get_cell("name") or "").strip()
        department = str(get_cell("department") or "").strip()
        date_str = format_date_value(get_cell("date"))
        in_min = parse_time_value(get_cell("in_time"))
        out_min = parse_time_value(get_cell("out_time"))
        basic_salary = safe_float(get_cell("basic"), 0.0)
        excel_ot_rate = safe_float(get_cell("ot_rate"), 0.0)

        # Skip total rows if user accidentally included one
        if worker_id.lower() in ("total", "grand total") or name.lower() in ("total", "grand total"):
            continue

        if not worker_id and not name:
            continue

        # Determine OT Rate
        if rate_mode == "always_104":
            ot_rate = round(basic_salary / 104.0, 2) if basic_salary > 0 else 0.0
        elif rate_mode == "custom_divisor":
            div = custom_divisor if custom_divisor > 0 else 104.0
            ot_rate = round(basic_salary / div, 2) if basic_salary > 0 else 0.0
        else:  # excel_or_104
            if excel_ot_rate > 0:
                ot_rate = round(excel_ot_rate, 2)
            elif basic_salary > 0:
                ot_rate = round(basic_salary / 104.0, 2)
            else:
                ot_rate = 0.0

        if in_min is None or out_min is None:
            status = "Absent / Missing Time"
            total_stay = 0.0
            applied_break = 0.0
            net_worked = 0.0
            regular_hrs = 0.0
            ot_hrs = 0.0
            ot_amount = 0.0
        else:
            diff_min = out_min - in_min
            if diff_min < 0:
                diff_min += 24 * 60  # Overnight shift
            total_stay = round(diff_min / 60.0, 2)
            # Deduct lunch break only if worker stayed more than 5 hours
            applied_break = break_hours if total_stay > 5.0 else 0.0
            net_worked = max(0.0, round(total_stay - applied_break, 2))
            regular_hrs = min(net_worked, duty_hours)
            raw_ot = max(0.0, net_worked - duty_hours)
            ot_hrs = apply_rounding(raw_ot, rounding_mode)
            if max_ot_hours is not None and max_ot_hours > 0:
                ot_hrs = min(ot_hrs, max_ot_hours)
            ot_amount = round(ot_hrs * ot_rate, 2)
            status = "Present"

        rec = {
            "worker_id": worker_id or "-",
            "name": name or "-",
            "department": department or "-",
            "date": date_str or "-",
            "in_time": format_minutes(in_min),
            "out_time": format_minutes(out_min),
            "total_stay": total_stay,
            "break_hrs": applied_break,
            "net_worked": net_worked,
            "regular_hrs": regular_hrs,
            "ot_hrs": ot_hrs,
            "basic_salary": basic_salary,
            "ot_rate": ot_rate,
            "ot_amount": ot_amount,
            "status": status,
        }
        daily_records.append(rec)

        key = (rec["worker_id"], rec["name"])
        if key not in summary_map:
            summary_map[key] = {
                "worker_id": rec["worker_id"],
                "name": rec["name"],
                "department": rec["department"],
                "present_days": 0,
                "total_worked": 0.0,
                "total_ot_hrs": 0.0,
                "basic_salary": basic_salary,
                "ot_rate": ot_rate,
                "total_ot_amount": 0.0,
            }
        s = summary_map[key]
        if status == "Present":
            s["present_days"] += 1
        s["total_worked"] = round(s["total_worked"] + net_worked, 2)
        s["total_ot_hrs"] = round(s["total_ot_hrs"] + ot_hrs, 2)
        s["total_ot_amount"] = round(s["total_ot_amount"] + ot_amount, 2)
        if basic_salary > 0:
            s["basic_salary"] = basic_salary
        if ot_rate > 0:
            s["ot_rate"] = ot_rate

    return daily_records, list(summary_map.values())


def export_result_excel(output_path, daily_records, summary_records):
    wb = openpyxl.Workbook()

    header_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    sub_fill = PatternFill(start_color="F0FDFA", end_color="F0FDFA", fill_type="solid")
    total_fill = PatternFill(start_color="CCFBF1", end_color="CCFBF1", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=11, bold=True, color="111827")
    normal_font = Font(name="Calibri", size=10, color="1F2937")
    thin_border = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )

    # --- Sheet 1: Daily OT Calculation ---
    ws1 = wb.active
    ws1.title = "Daily OT Calculation"
    headers1 = [
        "Worker ID", "Worker Name", "Department", "Date",
        "In Time", "Out Time", "Total Stay (Hrs)", "Break (Hrs)",
        "Net Worked (Hrs)", "Regular (Hrs)", "OT Hours",
        "Basic Salary", "OT Rate", "OT Amount", "Status"
    ]
    ws1.append(headers1)
    ws1.freeze_panes = "A2"

    for col_idx in range(1, len(headers1) + 1):
        cell = ws1.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws1.row_dimensions[1].height = 24

    for idx, rec in enumerate(daily_records, start=2):
        row_vals = [
            rec["worker_id"], rec["name"], rec["department"], rec["date"],
            rec["in_time"], rec["out_time"], rec["total_stay"], rec["break_hrs"],
            rec["net_worked"], rec["regular_hrs"], rec["ot_hrs"],
            rec["basic_salary"], rec["ot_rate"], rec["ot_amount"], rec["status"]
        ]
        ws1.append(row_vals)
        is_even = (idx % 2 == 0)
        for col_idx in range(1, len(headers1) + 1):
            c = ws1.cell(row=idx, column=col_idx)
            c.font = normal_font
            c.border = thin_border
            if is_even:
                c.fill = sub_fill
            if col_idx in (7, 8, 9, 10, 11):
                c.number_format = "0.00"
                c.alignment = Alignment(horizontal="right")
            elif col_idx in (12, 13, 14):
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right")
            elif col_idx in (1, 4, 5, 6, 15):
                c.alignment = Alignment(horizontal="center")

    # Grand Total row for Sheet 1
    last_row1 = len(daily_records) + 1
    tot_row1 = last_row1 + 1
    ws1.cell(row=tot_row1, column=1, value="GRAND TOTAL")
    if daily_records:
        ws1.cell(row=tot_row1, column=9,
