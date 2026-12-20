import pandas as pd

VALID = {"M", "E", "N", "OFF"}

df = pd.read_excel("roster.xlsx", index_col="Employee")

print("=== Invalid codes ===")
for emp, row in df.iterrows():
    for day, code in row.items():
        if code not in VALID:
            print(f"{emp} - {day}: '{code}'")

MIN = {"M": 3, "E": 3, "N": 2}

print("\n=== Coverage gaps ===")
for day in df.columns:
    for shift, need in MIN.items():
        have = (df[day] == shift).sum()
        if have < need:
            print(f"{day} - {shift}: {have}/{need}")

HOURS = 8

print("\n=== Hours & days off ===")
for emp, row in df.iterrows():
    work = row.isin(["M", "E", "N"]).sum()
    off = (row == "OFF").sum()
    hours = work * HOURS
    flag = ""
    if off == 0:
        flag = "  <-- no day off!"
    elif hours > 40:
        flag = "  <-- over 40h"
    print(f"{emp}: {hours}h, {off} off{flag}")

from openpyxl.styles import PatternFill

RED = PatternFill("solid", fgColor="F8B4B4")
YELLOW = PatternFill("solid", fgColor="FDE68A")

cov = pd.DataFrame({day: {s: (df[day] == s).sum() for s in MIN} for day in df.columns})
cov.index.name = "Shift"

hrs = pd.DataFrame({
    "Hours": df.isin(["M", "E", "N"]).sum(axis=1) * HOURS,
    "Days off": (df == "OFF").sum(axis=1),
})

with pd.ExcelWriter("report.xlsx", engine="openpyxl") as xw:
    df.to_excel(xw, sheet_name="Roster")
    cov.to_excel(xw, sheet_name="Coverage")
    hrs.to_excel(xw, sheet_name="Hours")

    ws = xw.sheets["Roster"]
    for r, (emp, row) in enumerate(df.iterrows(), start=2):
        for c, code in enumerate(row, start=2):
            if code not in VALID:
                ws.cell(r, c).fill = RED

    ws = xw.sheets["Coverage"]
    for r, s in enumerate(cov.index, start=2):
        for c, day in enumerate(cov.columns, start=2):
            if cov.loc[s, day] < MIN[s]:
                ws.cell(r, c).fill = RED

    ws = xw.sheets["Hours"]
    for r, emp in enumerate(hrs.index, start=2):
        if hrs.loc[emp, "Days off"] == 0 or hrs.loc[emp, "Hours"] > 40:
            for c in range(1, 4):
                ws.cell(r, c).fill = YELLOW

print("\nReport saved: report.xlsx")
