"""
Time Clock - logs clock-in / clock-out times straight into an Excel sheet.

The timesheet (timesheet.xlsx) is created next to the program the first time
you clock in. Each row = one shift: Date | Name | Clock In | Clock Out | Hours.
"""
import os
import sys
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

HEADERS = ["Date", "Name", "Clock In", "Clock Out", "Hours Worked"]
FILE_NAME = "timesheet.xlsx"


def app_dir():
    if getattr(sys, "frozen", False):          # running as .exe
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


XLSX_PATH = os.path.join(app_dir(), FILE_NAME)


# ----------------------------------------------------------------- Excel logic
def _style_row(ws, row):
    ws.cell(row, 1).number_format = "yyyy-mm-dd"
    ws.cell(row, 3).number_format = "h:mm AM/PM"
    ws.cell(row, 4).number_format = "h:mm AM/PM"
    ws.cell(row, 5).number_format = "0.00"
    for c in range(1, 6):
        ws.cell(row, c).font = Font(name="Arial", size=10)


def _open_or_create(path):
    if os.path.exists(path):
        return load_workbook(path)
    wb = Workbook()
    ws = wb.active
    ws.title = "Timesheet"
    ws.append(HEADERS)
    for c in range(1, 6):
        cell = ws.cell(1, c)
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="305496")
        cell.alignment = Alignment(horizontal="center")
    for col, w in zip("ABCDE", (13, 22, 12, 12, 14)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    return wb


def clock_in(name, path=XLSX_PATH, now=None):
    now = now or datetime.now()
    wb = _open_or_create(path)
    ws = wb.active
    # Block double clock-in
    for r in range(ws.max_row, 1, -1):
        if ws.cell(r, 2).value == name and ws.cell(r, 4).value is None:
            raise ValueError(f"{name} is already clocked in "
                             f"since {ws.cell(r, 3).value:%I:%M %p}.")
    r = ws.max_row + 1
    ws.cell(r, 1, now.date())
    ws.cell(r, 2, name)
    ws.cell(r, 3, now.time().replace(microsecond=0))
    ws.cell(r, 5, f'=IF(D{r}="","",ROUND((D{r}-C{r})*24,2))')
    _style_row(ws, r)
    wb.save(path)
    return now


def clock_out(name, path=XLSX_PATH, now=None):
    now = now or datetime.now()
    if not os.path.exists(path):
        raise ValueError("No timesheet yet - clock in first.")
    wb = load_workbook(path)
    ws = wb.active
    for r in range(ws.max_row, 1, -1):
        if ws.cell(r, 2).value == name and ws.cell(r, 4).value is None:
            ws.cell(r, 4, now.time().replace(microsecond=0))
            wb.save(path)
            return now
    raise ValueError(f"{name} is not clocked in.")


def recent_rows(path=XLSX_PATH, limit=12):
    if not os.path.exists(path):
        return []
    ws = load_workbook(path).active
    rows = []
    for r in range(ws.max_row, 1, -1):
        d, n, i, o = (ws.cell(r, c).value for c in range(1, 5))
        if n is None:
            continue
        rows.append((
            d.strftime("%Y-%m-%d") if d else "",
            n,
            i.strftime("%I:%M %p") if i else "",
            o.strftime("%I:%M %p") if o else "-- working --",
        ))
        if len(rows) >= limit:
            break
    return rows


# ------------------------------------------------------------------------- GUI
def main():
    import tkinter as tk
    from tkinter import messagebox, ttk

    root = tk.Tk()
    root.title("Time Clock")
    root.geometry("520x470")
    root.resizable(False, False)

    clock_lbl = tk.Label(root, font=("Arial", 26, "bold"))
    clock_lbl.pack(pady=(14, 0))
    date_lbl = tk.Label(root, font=("Arial", 11), fg="#555")
    date_lbl.pack()

    def tick():
        n = datetime.now()
        clock_lbl.config(text=n.strftime("%I:%M:%S %p"))
        date_lbl.config(text=n.strftime("%A, %B %d, %Y"))
        root.after(1000, tick)

    frm = tk.Frame(root)
    frm.pack(pady=12)
    tk.Label(frm, text="Name:", font=("Arial", 11)).grid(row=0, column=0, padx=6)
    name_var = tk.StringVar()
    entry = tk.Entry(frm, textvariable=name_var, font=("Arial", 12), width=24)
    entry.grid(row=0, column=1)
    entry.focus()

    status = tk.Label(root, font=("Arial", 10), fg="#2e7d32")

    cols = ("Date", "Name", "In", "Out")
    tree = ttk.Treeview(root, columns=cols, show="headings", height=10)
    for c, w in zip(cols, (90, 150, 90, 130)):
        tree.heading(c, text=c)
        tree.column(c, width=w, anchor="center")

    def refresh():
        tree.delete(*tree.get_children())
        for row in recent_rows():
            tree.insert("", "end", values=row)

    def act(fn, verb):
        name = name_var.get().strip()
        if not name:
            messagebox.showwarning("Name needed", "Please enter your name.")
            return
        try:
            t = fn(name)
        except PermissionError:
            messagebox.showerror(
                "Excel file is open",
                f"Close {FILE_NAME} in Excel and try again.")
            return
        except ValueError as e:
            messagebox.showinfo("Time Clock", str(e))
            return
        status.config(text=f"{name} clocked {verb} at {t:%I:%M %p}")
        refresh()

    btns = tk.Frame(root)
    btns.pack(pady=4)
    tk.Button(btns, text="Clock In", width=13, height=2, bg="#4caf50", fg="white",
              font=("Arial", 11, "bold"),
              command=lambda: act(clock_in, "in")).grid(row=0, column=0, padx=8)
    tk.Button(btns, text="Clock Out", width=13, height=2, bg="#e53935", fg="white",
              font=("Arial", 11, "bold"),
              command=lambda: act(clock_out, "out")).grid(row=0, column=1, padx=8)
    tk.Button(btns, text="Open Excel", width=11, height=2,
              command=lambda: os.path.exists(XLSX_PATH) and os.startfile(XLSX_PATH)
              ).grid(row=0, column=2, padx=8)

    status.pack(pady=6)
    tree.pack(padx=12, pady=4)
    entry.bind("<Return>", lambda e: act(clock_in, "in"))

    refresh()
    tick()
    root.mainloop()


if __name__ == "__main__":
    main()
