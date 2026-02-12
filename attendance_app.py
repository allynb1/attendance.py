import pandas as pd
from datetime import datetime, time
import tkinter as tk
from tkinter import filedialog, messagebox
from tkcalendar import DateEntry

# -----------------------------
# CONFIG
# -----------------------------
SHIFT_1_START = time(8, 0)
SHIFT_2_START = time(13, 0)
SHIFT_1_GRACE_MINUTES = 5

# Mon–Sat are default working days
WORKING_DAYS = [0, 1, 2, 3, 4, 5]

REQUIRED_COLUMNS = [
    'AC-No.',
    'Name',
    'Date',
    'Clock In 1',
    'Clock Out 1',
    'Clock In 2',
    'Clock Out 2'
]

# -----------------------------
# CORE HELPERS
# -----------------------------
def validate_columns(df):
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required column(s): {', '.join(missing)}")

def normalize_time(value):
    if pd.isna(value):
        return None
    if isinstance(value, time):
        return value
    if isinstance(value, datetime):
        return value.time()
    if isinstance(value, str):
        for fmt in ("%H:%M:%S", "%H:%M"):
            try:
                return datetime.strptime(value.strip(), fmt).time()
            except ValueError:
                pass
    return None

def total_minutes_worked(clock_in, clock_out):
    start = normalize_time(clock_in)
    end = normalize_time(clock_out)
    if start is None or end is None:
        return 0
    delta = (
        datetime.combine(datetime.today(), end) -
        datetime.combine(datetime.today(), start)
    )
    return int(delta.total_seconds() // 60)

def minutes_to_hhmm(minutes):
    return f"{minutes // 60:02d}:{minutes % 60:02d}"

def minutes_late(actual_time, shift_start, grace_minutes=0):
    actual = normalize_time(actual_time)
    if actual is None:
        return 0

    shift_start_dt = datetime.combine(datetime.today(), shift_start)
    grace_end = shift_start_dt + pd.Timedelta(minutes=grace_minutes)
    actual_dt = datetime.combine(datetime.today(), actual)

    if actual_dt > grace_end:
        return int((actual_dt - grace_end).total_seconds() // 60)

    return 0


# -----------------------------
# CALENDAR BUILDER (WITH SUNDAY LOGIC)
# -----------------------------
def build_calendar(start_date, end_date):
    return [
        d.date() for d in pd.date_range(start_date, end_date)
        if d.weekday() in WORKING_DAYS
    ]

# -----------------------------
# ATTENDANCE PROCESSOR
# -----------------------------
def process_attendance(df, start_date, end_date):
    validate_columns(df)
    df['Date'] = pd.to_datetime(df['Date'])

    employees = df[['AC-No.', 'Name']].drop_duplicates()
    calendar = build_calendar(start_date, end_date)
    records = []

    # Precompute Sundays in range
    sundays = [
        d.date() for d in pd.date_range(start_date, end_date)
        if d.weekday() == 6
    ]

    for _, emp in employees.iterrows():
        emp_id = emp['AC-No.']
        emp_name = emp['Name']
        emp_df = df[df['AC-No.'] == emp_id]

        # ---------------- MON–SAT (REQUIRED DAYS) ----------------
        for day in calendar:
            row = emp_df[emp_df['Date'].dt.date == day]

            if row.empty:
                records.append({
                    'AC-No.': emp_id,
                    'Name': emp_name,
                    'Date': day,
                    'Clock In 1': None,
                    'Clock Out 1': None,
                    'Clock In 2': None,
                    'Clock Out 2': None,
                    'Late Minutes S1': 0,
                    'Late Minutes S2': 0,
                    'Total Late Minutes': 0,
                    'Total Hours Worked (HH:MM)': '00:00',
                    'Attendance Status': 'ABSENT'
                })
                continue

            r = row.iloc[0]
            ci1, co1 = r['Clock In 1'], r['Clock Out 1']
            ci2, co2 = r['Clock In 2'], r['Clock Out 2']

            t1 = minutes_late(ci1, SHIFT_1_START, SHIFT_1_GRACE_MINUTES)
            t2 = minutes_late(ci2, SHIFT_2_START, 0)
            m1 = total_minutes_worked(ci1, co1)
            m2 = total_minutes_worked(ci2, co2)

            total_minutes = m1 + m2
            total_hours_hhmm = minutes_to_hhmm(total_minutes)
            total_late = t1 + t2

            status = 'TARDY' if total_late > 0 else 'PRESENT'

            records.append({
                'AC-No.': emp_id,
                'Name': emp_name,
                'Date': day,
                'Clock In 1': ci1,
                'Clock Out 1': co1,
                'Clock In 2': ci2,
                'Clock Out 2': co2,
                'Late Minutes S1': t1,
                'Late Minutes S2': t2,
                'Total Late Minutes': total_late,
                'Total Hours Worked (HH:MM)': total_hours_hhmm,
                'Attendance Status': status
            })

        # ---------------- SUNDAY (OPTIONAL DAY, PER EMPLOYEE) ----------------
        for day in sundays:
            row = emp_df[emp_df['Date'].dt.date == day]

            # If employee did NOT work Sunday → ignore
            if row.empty:
                continue

            r = row.iloc[0]
            ci1, co1 = r['Clock In 1'], r['Clock Out 1']
            ci2, co2 = r['Clock In 2'], r['Clock Out 2']

            t1 = minutes_late(ci1, SHIFT_1_START, SHIFT_1_GRACE_MINUTES)
            t2 = minutes_late(ci2, SHIFT_2_START, 0)
            m1 = total_minutes_worked(ci1, co1)
            m2 = total_minutes_worked(ci2, co2)

            total_minutes = m1 + m2
            total_hours_hhmm = minutes_to_hhmm(total_minutes)
            total_late = t1 + t2

            status = 'TARDY' if total_late > 0 else 'PRESENT'

            records.append({
                'AC-No.': emp_id,
                'Name': emp_name,
                'Date': day,
                'Clock In 1': ci1,
                'Clock Out 1': co1,
                'Clock In 2': ci2,
                'Clock Out 2': co2,
                'Late Minutes S1': t1,
                'Late Minutes S2': t2,
                'Total Late Minutes': total_late,
                'Total Hours Worked (HH:MM)': total_hours_hhmm,
                'Attendance Status': status
            })

    return pd.DataFrame(records)

# -----------------------------
# EXPORT
# -----------------------------
def export_excel(df, path):
    with pd.ExcelWriter(path, engine='xlsxwriter') as writer:
        df.to_excel(writer, sheet_name='Payroll Attendance', index=False)
        df[df['Attendance Status'] == 'TARDY'].to_excel(
            writer, sheet_name='Tardy Report', index=False
        )
        df[df['Attendance Status'] == 'ABSENT'].to_excel(
            writer, sheet_name='Absence Report', index=False
        )

# -----------------------------
# UI
# -----------------------------
class AttendanceApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Attendance Processor")
        self.file_path = None

        tk.Button(root, text="Upload Biometric File", command=self.load_file).pack(pady=5)

        tk.Label(root, text="Start Date").pack()
        self.start_date = DateEntry(root)
        self.start_date.pack()

        tk.Label(root, text="End Date").pack()
        self.end_date = DateEntry(root)
        self.end_date.pack()

        tk.Button(root, text="Generate Excel Report", command=self.generate).pack(pady=10)

    def load_file(self):
        self.file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if self.file_path:
            messagebox.showinfo("Loaded", "Biometric file loaded successfully")

    def generate(self):
        if not self.file_path:
            messagebox.showerror("Error", "Please upload a biometric file")
            return
        try:
            df = pd.read_excel(self.file_path)
            result = process_attendance(
                df,
                self.start_date.get_date(),
                self.end_date.get_date()
            )
        except Exception as e:
            messagebox.showerror("Error", str(e))
            return

        save_path = filedialog.asksaveasfilename(defaultextension=".xlsx")
        if save_path:
            export_excel(result, save_path)
            messagebox.showinfo("Done", "Payroll-ready attendance generated!")

# -----------------------------
# RUN
# -----------------------------
if __name__ == "__main__":
    root = tk.Tk()
    AttendanceApp(root)
    root.mainloop()
