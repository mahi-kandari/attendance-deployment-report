# Automated Attendance & Staff Deployment Reporting Tool

Python tool that turns a raw attendance/deployment Excel or CSV export into a
formatted multi-sheet Excel report, flagging absences, incomplete records and
unassigned duties — automating ~5 hours/week of manual Excel reporting.

## Stack
Python · Pandas · OpenPyXL

## Usage
```bash
pip install pandas openpyxl
python attendance_report.py sample_attendance.xlsx -o attendance_report.xlsx
```

## Input columns
`Employee ID, Employee Name, Date, Status, Duty Assigned, Location, Shift`
(Status: Present / Absent / Leave / Half Day)

## Output sheets
- **Overview** — totals, absences, flagged and unassigned counts
- **Employee Summary** — per-employee present/absent/leave and attendance %
- **Absences** — every absent record
- **Incomplete Records** — missing dates/names, unknown status, present without duty/location
- **Unassigned Duties** — present staff with no duty assigned
- **Deployment** — staff deployed per location and duty
- **Clean Data** — validated data with an Issue column

Formatting: titled sheets, styled headers, frozen panes, filters,
auto-sized columns and colour flags for problem rows.

## Advanced features
- **Site Shortage** — required vs deployed guards per site on the latest date, shortage highlighted
- **Reliever Plan** — unassigned present guards auto-matched to short-staffed sites; flags when a reliever/short-term hire must be called
- **Payroll Estimate** — per-guard pay estimate from shift wages (night premium, half-day 50%)
- **Weekly Trend** — present/absent/leave per week with a line chart
- **Deployment chart** — bar chart of staff deployed by location & duty
- **Duplicates** — same guard marked twice on one day
