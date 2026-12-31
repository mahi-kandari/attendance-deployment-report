"""Automated attendance & staff deployment reporting tool.

Reads a raw attendance/deployment Excel or CSV export, flags absences,
incomplete records and unassigned duties, and writes a formatted
multi-sheet Excel report with OpenPyXL.

Usage:
    python attendance_report.py input.xlsx
    python attendance_report.py input.csv -o report.xlsx

Expected columns (case-insensitive, extra columns are kept):
    Employee ID, Employee Name, Date, Status, Duty Assigned, Location, Shift
Status values: Present / Absent / Leave / Half Day (anything else is flagged).
"""
import argparse
import sys
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

REQUIRED = ["employee id", "employee name", "date", "status"]
VALID_STATUS = {"present", "absent", "leave", "half day"}
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TITLE_FONT = Font(size=14, bold=True, color="1F3864")
FLAG_FILL = PatternFill("solid", fgColor="FCE4E4")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")


def load(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path) if path.suffix.lower() in {".xlsx", ".xls"} else pd.read_csv(path)
    df.columns = [str(c).strip() for c in df.columns]
    lower = {c.lower(): c for c in df.columns}
    missing = [c for c in REQUIRED if c not in lower]
    if missing:
        sys.exit(f"Missing required columns: {missing}. Found: {list(df.columns)}")
    rename = {lower[c]: c.title() for c in lower}
    df = df.rename(columns=rename)
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df["Status"] = df["Status"].astype(str).str.strip().str.title()
    for col in ("Duty Assigned", "Location", "Shift"):
        if col not in df.columns:
            df[col] = ""
        df[col] = df[col].fillna("").astype(str).str.strip()
    return df


def analyse(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    df = df.copy()
    issues = []
    for _, r in df.iterrows():
        flags = []
        if pd.isna(r["Date"]):
            flags.append("Missing/invalid date")
        if not str(r["Employee Name"]).strip() or str(r["Employee Name"]).lower() == "nan":
            flags.append("Missing employee name")
        if r["Status"].lower() not in VALID_STATUS:
            flags.append(f"Unknown status: {r['Status']}")
        if r["Status"] == "Present" and not r["Duty Assigned"]:
            flags.append("Present but no duty assigned")
        if r["Status"] == "Present" and not r["Location"]:
            flags.append("Present but no location")
        issues.append("; ".join(flags))
    df["Issue"] = issues

    absences = df[df["Status"] == "Absent"]
    incomplete = df[df["Issue"] != ""]
    unassigned = df[(df["Status"] == "Present") & (df["Duty Assigned"] == "")]

    summary = (
        df.groupby(["Employee Id", "Employee Name"])["Status"]
        .value_counts().unstack(fill_value=0).reset_index()
    )
    for col in ("Present", "Absent", "Leave", "Half Day"):
        if col not in summary.columns:
            summary[col] = 0
    summary["Total Days"] = summary[["Present", "Absent", "Leave", "Half Day"]].sum(axis=1)
    summary["Attendance %"] = (
        (summary["Present"] + 0.5 * summary["Half Day"]) / summary["Total Days"].replace(0, pd.NA) * 100
    ).round(1)
    summary = summary.sort_values("Attendance %")

    deployment = (
        df[df["Status"] == "Present"]
        .groupby(["Location", "Duty Assigned"]).size().reset_index(name="Staff Deployed")
        .sort_values(["Location", "Staff Deployed"], ascending=[True, False])
    )

    overview = pd.DataFrame([
        ["Total records", len(df)],
        ["Employees", df["Employee Id"].nunique()],
        ["Date range", f"{df['Date'].min():%d %b %Y} – {df['Date'].max():%d %b %Y}"],
        ["Present", int((df["Status"] == "Present").sum())],
        ["Absent", len(absences)],
        ["On leave", int((df["Status"] == "Leave").sum())],
        ["Incomplete / flagged records", len(incomplete)],
        ["Present but unassigned duty", len(unassigned)],
    ], columns=["Metric", "Value"])

    cols = [c for c in df.columns if c != "Issue"] + ["Issue"]
    return {
        "Overview": overview,
        "Employee Summary": summary,
        "Absences": absences[cols],
        "Incomplete Records": incomplete[cols],
        "Unassigned Duties": unassigned[cols],
        "Deployment": deployment,
        "Clean Data": df[cols],
    }


def write_report(sheets: dict[str, pd.DataFrame], out: Path) -> None:
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=name, index=False, startrow=1)
            ws = writer.sheets[name]
            ws["A1"] = f"Attendance & Deployment Report — {name}"
            ws["A1"].font = TITLE_FONT
            for cell in ws[2]:
                cell.fill, cell.font = HEADER_FILL, HEADER_FONT
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.freeze_panes = "A3"
            ws.auto_filter.ref = ws.dimensions
            for i, col in enumerate(frame.columns, 1):
                width = min(max(len(str(col)) + 2, frame[col].astype(str).str.len().max() + 2 if len(frame) else 12), 42)
                ws.column_dimensions[get_column_letter(i)].width = width
            if name in {"Absences", "Incomplete Records", "Unassigned Duties"}:
                for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
                    for cell in row:
                        cell.fill = FLAG_FILL
            if name == "Employee Summary" and "Attendance %" in frame.columns:
                idx = list(frame.columns).index("Attendance %") + 1
                for row in range(3, ws.max_row + 1):
                    v = ws.cell(row=row, column=idx).value
                    if isinstance(v, (int, float)):
                        ws.cell(row=row, column=idx).fill = OK_FILL if v >= 90 else FLAG_FILL


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("input", help="Raw attendance .xlsx or .csv file")
    ap.add_argument("-o", "--output", default="attendance_report.xlsx")
    args = ap.parse_args()
    df = load(Path(args.input))
    sheets = analyse(df)
    write_report(sheets, Path(args.output))
    print(f"Report written to {args.output}")
    print(sheets["Overview"].to_string(index=False))


if __name__ == "__main__":
    main()
