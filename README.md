# Roster Checker

A Python tool that checks a weekly shift roster in Excel and produces a colour-coded report.

## What it checks
- Invalid shift codes (anything other than M, E, N, OFF)
- Coverage gaps: days where a shift has fewer staff than the minimum (M: 3, E: 3, N: 2)
- Weekly hours and days off per employee, flagging anyone with no day off or more than 40 hours

## Output
`report.xlsx` with three sheets (Roster, Coverage, Hours). Problems are highlighted in red or yellow.

## How to run
```
pip install -r requirements.txt
python3 make_sample.py
python3 check.py
```

## Tech
Python, pandas, openpyxl

All employee names in the sample data are fictional.
