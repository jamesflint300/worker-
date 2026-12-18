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
        ws1.cell(row=tot_row1, column=9, value=f"=SUM(I2:I{last_row1})")
        ws1.cell(row=tot_row1, column=10, value=f"=SUM(J2:J{last_row1})")
        ws1.cell(row=tot_row1, column=11, value=f"=SUM(K2:K{last_row1})")
        ws1.cell(row=tot_row1, column=14, value=f"=SUM(N2:N{last_row1})")

    for col_idx in range(1, len(headers1) + 1):
        c = ws1.cell(row=tot_row1, column=col_idx)
        c.fill = total_fill
        c.font = bold_font
        c.border = thin_border
        if col_idx in (9, 10, 11):
            c.number_format = "0.00"
            c.alignment = Alignment(horizontal="right")
        elif col_idx == 14:
            c.number_format = "#,##0.00"
            c.alignment = Alignment(horizontal="right")

    # --- Sheet 2: Worker Summary ---
    ws2 = wb.create_sheet(title="Worker Summary")
    headers2 = [
        "Worker ID", "Worker Name", "Department", "Present Days",
        "Total Worked (Hrs)", "Total OT Hours", "Basic Salary",
        "OT Rate", "Total OT Payable"
    ]
    ws2.append(headers2)
    ws2.freeze_panes = "A2"

    for col_idx in range(1, len(headers2) + 1):
        cell = ws2.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws2.row_dimensions[1].height = 24

    for idx, s in enumerate(summary_records, start=2):
        ws2.append([
            s["worker_id"], s["name"], s["department"], s["present_days"],
            s["total_worked"], s["total_ot_hrs"], s["basic_salary"],
            s["ot_rate"], s["total_ot_amount"]
        ])
        is_even = (idx % 2 == 0)
        for col_idx in range(1, len(headers2) + 1):
            c = ws2.cell(row=idx, column=col_idx)
            c.font = normal_font
            c.border = thin_border
            if is_even:
                c.fill = sub_fill
            if col_idx in (5, 6):
                c.number_format = "0.00"
                c.alignment = Alignment(horizontal="right")
            elif col_idx in (7, 8, 9):
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right")
            elif col_idx in (1, 4):
                c.alignment = Alignment(horizontal="center")

    last_row2 = len(summary_records) + 1
    tot_row2 = last_row2 + 1
    ws2.cell(row=tot_row2, column=1, value="GRAND TOTAL")
    if summary_records:
        ws2.cell(row=tot_row2, column=4, value=f"=SUM(D2:D{last_row2})")
        ws2.cell(row=tot_row2, column=5, value=f"=SUM(E2:E{last_row2})")
        ws2.cell(row=tot_row2, column=6, value=f"=SUM(F2:F{last_row2})")
        ws2.cell(row=tot_row2, column=9, value=f"=SUM(I2:I{last_row2})")

    for col_idx in range(1, len(headers2) + 1):
        c = ws2.cell(row=tot_row2, column=col_idx)
        c.fill = total_fill
        c.font = bold_font
        c.border = thin_border
        if col_idx in (5, 6):
            c.number_format = "0.00"
            c.alignment = Alignment(horizontal="right")
        elif col_idx == 9:
            c.number_format = "#,##0.00"
            c.alignment = Alignment(horizontal="right")
        elif col_idx == 4:
            c.alignment = Alignment(horizontal="center")

    # Auto-fit column widths for both sheets
    for ws in (ws1, ws2):
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val = str(cell.value or "")
                if val.startswith("="):
                    val = "123456.00"
                if len(val) > max_len:
                    max_len = len(val)
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 30)

    wb.save(output_path)


def create_sample_template(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Worker Attendance"
    headers = ["Worker ID", "Worker Name", "Department", "Date", "In Time", "Out Time", "Basic Salary", "OT Rate"]
    ws.append(headers)

    header_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center")

    sample_rows = [
        ["W-101", "Md. Rahim Uddin", "Sewing", "2026-12-01", "08:00", "19:00", 8300, 79.81],
        ["W-102", "Fatema Begum", "Sewing", "2026-12-01", "08:00", "20:30", 8500, 81.73],
        ["W-103", "Kamal Hossain", "Cutting", "2026-12-01", "08:00", "17:00", 9200, ""],
        ["W-104", "Nasrin Akter", "Finishing", "2026-12-01", "08:00", "21:00", 7800, ""],
        ["W-105", "Sajib Mia", "Quality", "2026-12-01", "08:00", "19:30", 9500, 91.35],
        ["W-101", "Md. Rahim Uddin", "Sewing", "2026-12-02", "08:00", "20:00", 8300, 79.81],
        ["W-102", "Fatema Begum", "Sewing", "2026-12-02", "08:00", "19:00", 8500, 81.73],
        ["W-103", "Kamal Hossain", "Cutting", "2026-12-02", "", "", 9200, ""],
    ]
    for row in sample_rows:
        ws.append(row)

    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 4, 14)

    wb.save(path)


class OvertimeApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Factory Overtime Calculator - Windows App")
        self.geometry("1080x680")
        self.minsize(960, 600)
        self.configure(bg="#F1F5F9")

        self.input_path = tk.StringVar()
        self.duty_hours = tk.StringVar(value="8.0")
        self.break_hours = tk.StringVar(value="1.0")
        self.rate_mode = tk.StringVar(value="excel_or_104")
        self.custom_divisor = tk.StringVar(value="104")
        self.rounding_mode = tk.StringVar(value="exact")
        self.max_ot_enabled = tk.BooleanVar(value=False)
        self.max_ot_val = tk.StringVar(value="2.0")

        self.daily_records = []
        self.summary_records = []

        self._build_ui()

    def _build_ui(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", rowheight=26, font=("Segoe UI", 9))
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#0F766E", foreground="white")

        # Header
        header = tk.Frame(self, bg="#0F766E", pady=14, padx=20)
        header.pack(fill="x")
        tk.Label(
            header, text="Factory Worker Overtime Calculator",
            font=("Segoe UI", 17, "bold"), bg="#0F766E", fg="white"
        ).pack(anchor="w")
        tk.Label(
            header, text="Upload Attendance Excel -> Auto Calculate Overtime -> Export Formatted Excel Report",
            font=("Segoe UI", 9), bg="#0F766E", fg="#CCFBF1"
        ).pack(anchor="w")

        # Main Container
        main = tk.Frame(self, bg="#F1F5F9", padx=16, pady=12)
        main.pack(fill="both", expand=True)

        # 1. File Selection Card
        file_frame = tk.LabelFrame(main, text=" 1. Input Excel File ", font=("Segoe UI", 10, "bold"), bg="white", padx=12, pady=10)
        file_frame.pack(fill="x", pady=(0, 10))

        tk.Entry(file_frame, textvariable=self.input_path, font=("Segoe UI", 10), width=65, state="readonly").pack(side="left", padx=(0, 8), ipady=4, fill="x", expand=True)
        tk.Button(file_frame, text="Browse Excel (.xlsx)", command=self.browse_file, bg="#0F766E", fg="white", font=("Segoe UI", 9, "bold"), padx=12, pady=5, relief="flat").pack(side="left", padx=(0, 8))
        tk.Button(file_frame, text="Download Sample Template", command=self.save_sample_template, bg="#2563EB", fg="white", font=("Segoe UI", 9, "bold"), padx=12, pady=5, relief="flat").pack(side="left")

        # 2. Settings Card
        cfg_frame = tk.LabelFrame(main, text=" 2. Calculation Settings ", font=("Segoe UI", 10, "bold"), bg="white", padx=12, pady=10)
        cfg_frame.pack(fill="x", pady=(0, 10))

        row1 = tk.Frame(cfg_frame, bg="white")
        row1.pack(fill="x", pady=(0, 6))

        tk.Label(row1, text="Regular Duty (Hrs):", bg="white", font=("Segoe UI", 9)).pack(side="left")
        tk.Entry(row1, textvariable=self.duty_hours, width=6, font=("Segoe UI", 9)).pack(side="left", padx=(4, 16))

        tk.Label(row1, text="Lunch Break (Hrs):", bg="white", font=("Segoe UI", 9)).pack(side="left")
        tk.Entry(row1, textvariable=self.break_hours, width=6, font=("Segoe UI", 9)).pack(side="left", padx=(4, 16))

        tk.Label(row1, text="OT Rate Rule:", bg="white", font=("Segoe UI", 9)).pack(side="left")
        rate_cb = ttk.Combobox(
            row1, textvariable=self.rate_mode, state="readonly", width=28,
            values=["excel_or_104", "always_104", "custom_divisor"]
        )
        rate_cb.pack(side="left", padx=(4, 10))

        tk.Label(row1, text="Custom Divisor:", bg="white", font=("Segoe UI", 9)).pack(side="left")
        tk.Entry(row1, textvariable=self.custom_divisor, width=7, font=("Segoe UI", 9)).pack(side="left", padx=(4, 0))

        row2 = tk.Frame(cfg_frame, bg="white")
        row2.pack(fill="x")

        tk.Label(row2, text="OT Rounding:", bg="white", font=("Segoe UI", 9)).pack(side="left")
        ttk.Combobox(
            row2, textvariable=self.rounding_mode, state="readonly", width=18,
            values=["exact", "half_floor", "half_nearest", "hour_floor"]
        ).pack(side="left", padx=(4, 18))

        tk.Checkbutton(row2, text="Limit Max Daily OT (Hrs):", variable=self.max_ot_enabled, bg="white", font=("Segoe UI", 9)).pack(side="left")
        tk.Entry(row2, textvariable=self.max_ot_val, width=6, font=("Segoe UI", 9)).pack(side="left", padx=(4, 18))

        tk.Label(
            row2,
            text="Note: excel_or_104 uses Excel 'OT Rate' if given, otherwise Basic / 104 (BD Labor Law).",
            bg="white", fg="#64748B", font=("Segoe UI", 8)
        ).pack(side="left")

        # 3. Action Buttons & Summary Bar
        action_bar = tk.Frame(main, bg="#F1F5F9")
        action_bar.pack(fill="x", pady=(0, 8))

        tk.Button(
            action_bar, text="Calculate Overtime", command=self.run_calculation,
            bg="#059669", fg="white", font=("Segoe UI", 10, "bold"), padx=18, pady=7, relief="flat"
        ).pack(side="left", padx=(0, 10))

        self.btn_export = tk.Button(
            action_bar, text="Export Result Excel (.xlsx)", command=self.export_excel,
            bg="#0F766E", fg="white", font=("Segoe UI", 10, "bold"), padx=18, pady=7, relief="flat", state="disabled"
        )
        self.btn_export.pack(side="left", padx=(0, 16))

        self.lbl_summary = tk.Label(
            action_bar, text="Select an Excel file and click 'Calculate Overtime'.",
            bg="#F1F5F9", fg="#0F172A", font=("Segoe UI", 10, "bold")
        )
        self.lbl_summary.pack(side="left")

        # 4. Preview Table
        table_frame = tk.Frame(main, bg="white", bd=1, relief="solid")
        table_frame.pack(fill="both", expand=True)

        cols = ("id", "name", "dept", "date", "in", "out", "worked", "ot_hrs", "basic", "rate", "amount", "status")
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings")
        headings = {
            "id": ("ID", 75), "name": ("Worker Name", 145), "dept": ("Dept", 90),
            "date": ("Date", 90), "in": ("In", 60), "out": ("Out", 60),
            "worked": ("Net Hrs", 65), "ot_hrs": ("OT Hrs", 65), "basic": ("Basic", 80),
            "rate": ("OT Rate", 70), "amount": ("OT Amount", 90), "status": ("Status", 110)
        }
        for k, (title, w) in headings.items():
            self.tree.heading(k, text=title)
            self.tree.column(k, width=w, anchor="center" if k in ("id", "date", "in", "out", "status") else "e" if k in ("worked", "ot_hrs", "basic", "rate", "amount") else "w")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

    def browse_file(self):
        path = filedialog.askopenfilename(
            title="Select Worker Attendance Excel File",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if path:
            self.input_path.set(path)

    def save_sample_template(self):
        path = filedialog.asksaveasfilename(
            title="Save Sample Input Excel Template",
            defaultextension=".xlsx",
            initialfile="Sample_Input_Workers.xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if path:
            try:
                create_sample_template(path)
                messagebox.showinfo("Saved", f"Sample template saved successfully:\n{path}")
            except Exception as e:
                messagebox.showerror("Error", f"Could not save template:\n{e}")

    def run_calculation(self):
        path = self.input_path.get().strip()
        if not path or not os.path.exists(path):
            messagebox.showwarning("Missing File", "Please select an input Excel (.xlsx) file first.")
            return
        try:
            duty = float(self.duty_hours.get())
            brk = float(self.break_hours.get())
            div = float(self.custom_divisor.get() or 104.0)
            max_ot = float(self.max_ot_val.get()) if self.max_ot_enabled.get() else None

            self.daily_records, self.summary_records = calculate_overtime_from_excel(
                input_path=path,
                duty_hours=duty,
                break_hours=brk,
                rate_mode=self.rate_mode.get(),
                custom_divisor=div,
                rounding_mode=self.rounding_mode.get(),
                max_ot_hours=max_ot,
            )

            for item in self.tree.get_children():
                self.tree.delete(item)

            for r in self.daily_records:
                self.tree.insert("", "end", values=(
                    r["worker_id"], r["name"], r["department"], r["date"],
                    r["in_time"], r["out_time"], f"{r['net_worked']:.2f}",
                    f"{r['ot_hrs']:.2f}", f"{r['basic_salary']:,.2f}",
                    f"{r['ot_rate']:,.2f}", f"{r['ot_amount']:,.2f}", r["status"]
                ))

            total_ot_hrs = sum(r["ot_hrs"] for r in self.daily_records)
            total_ot_amt = sum(r["ot_amount"] for r in self.daily_records)
            self.lbl_summary.config(
                text=f"Workers: {len(self.summary_records)}  |  Rows: {len(self.daily_records)}  |  Total OT: {total_ot_hrs:.2f} Hrs  |  Total Payable: {total_ot_amt:,.2f} BDT"
            )
            self.btn_export.config(state="normal")
        except Exception as e:
            messagebox.showerror("Calculation Error", str(e))

    def export_excel(self):
        if not self.daily_records:
            return
        default_name = f"Overtime_Result_{datetime.date.today().strftime('%Y-%m-%d')}.xlsx"
        path = filedialog.asksaveasfilename(
            title="Save Overtime Result Excel",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if path:
            try:
                export_result_excel(path, self.daily_records, self.summary_records)
                messagebox.showinfo("Success", f"Overtime Excel report saved successfully!\n\n{path}")
            except Exception as e:
                messagebox.showerror("Export Error", f"Could not save Excel file:\n{e}")


if __name__ == "__main__":
    app = OvertimeApp()
    app.mainloop()
