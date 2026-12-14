"""Builds the two spreadsheets of the Programming System as .xlsx files.

Upload them to Drive (converted to Google Sheets). Run:
    python3 tools/build_sheets.py ledger out/Programming_Ledger.xlsx
    python3 tools/build_sheets.py memberdata out/Member_Data.xlsx \
        LEDGER_ID INBOX_FOLDER_ID PROCESSED_FOLDER_ID

No member data is ever written by this script. Column positions in the
Events tab must match the EV constant in apps-script/ProgrammingSystem.gs.
"""
import datetime
import sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

PURPLE = "5B2C83"  # SigEp purple
RED = "C8102E"     # SigEp red
HEAD_FILL = PatternFill("solid", fgColor=PURPLE)
SCRIPT_FILL = PatternFill("solid", fgColor="EDE7F3")   # columns the script writes
CALC_FILL = PatternFill("solid", fgColor="F3F3F3")     # formula columns
HEAD_FONT = Font(bold=True, color="FFFFFF")
ROWS = 300

PILLARS = ["Brotherhood", "Philanthropy", "Service", "Social", "Mixer",
           "Professional / Balanced Man", "Recruitment", "Wellness", "Campus involvement"]
STATUSES = ["Idea", "Brief drafted", "Approved", "Scheduled", "Done", "Reviewed", "Cancelled"]
SERIES = ["Chili Feed", "Cowboys", "Formal", "Songfest", "Hippodrome", "Zach's Week",
          "WASAC - SAAW", "Mixers", "Weekly Programming", "Pilot", "Other"]


def header(ws, cols, widths=None):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=1, column=i, value=c)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(c, 16)
    ws.freeze_panes = "B2"
    ws.row_dimensions[1].height = 34


def dropdown(ws, col, values):
    dv = DataValidation(type="list", formula1='"' + ",".join(values) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"{col}2:{col}{ROWS + 1}")


def build_ledger(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Events"
    cols = ["Event ID", "Date", "Event Name", "Series", "Pillar", "Owner", "Status",
            "Purpose (one sentence)", "Who it's for", "Success Target", "Target Attendance",
            "Budget ($)", "Actual Cost ($)",
            "Active Members (at event)", "RSVP Yes (members)", "Members Checked In", "Guests Checked In",
            "Attendance Rate", "No-shows", "No-show Rate", "Cost per Attendee",
            "Feedback Responses", "Avg Rating (1-5)", "Would Return %", "Hit Target?",
            "Feedback Link", "Brief Link", "After-Action Link", "Notes"]
    widths = {"Event ID": 32, "Event Name": 26, "Purpose (one sentence)": 40, "Success Target": 30,
              "Who it's for": 20, "Feedback Link": 24, "Brief Link": 20, "After-Action Link": 20, "Notes": 30}
    header(ws, cols, widths)
    script_cols = ["N", "O", "P", "Q", "S", "V", "W", "X", "Z"]
    calc_cols = ["R", "T", "U"]
    for r in range(2, ROWS + 2):
        ws[f"R{r}"] = f'=IF(OR(N{r}="",P{r}=""),"",P{r}/N{r})'
        ws[f"T{r}"] = f'=IF(OR(O{r}="",O{r}=0,S{r}=""),"",S{r}/O{r})'
        ws[f"U{r}"] = f'=IF(OR(M{r}="",N(P{r})+N(Q{r})=0),"",M{r}/(N(P{r})+N(Q{r})))'
        for c in script_cols:
            ws[f"{c}{r}"].fill = SCRIPT_FILL
        for c in calc_cols:
            ws[f"{c}{r}"].fill = CALC_FILL
        ws[f"B{r}"].number_format = "yyyy-mm-dd"
        for c in ["L", "M", "U"]:
            ws[f"{c}{r}"].number_format = '"$"#,##0.00'
        for c in ["R", "T", "X"]:
            ws[f"{c}{r}"].number_format = "0%"
    dropdown(ws, "D", SERIES)
    dropdown(ws, "E", PILLARS)
    dropdown(ws, "G", STATUSES)
    dropdown(ws, "Y", ["Yes", "Partly", "No"])
    # One worked example drawn from the 2027 calendar so the format is obvious.
    ex = ["2027-04-02-68th-formal", datetime.date(2027, 4, 2), "68th Formal", "Formal", "Brotherhood", "", "Scheduled",
          "EXAMPLE ROW - replace with the real brief", "", "", ""]
    for i, v in enumerate(ex, 1):
        ws.cell(row=2, column=i, value=v)

    d = wb.create_sheet("Dashboard")
    d.column_dimensions["A"].width = 34
    for c in "BCDE":
        d.column_dimensions[c].width = 18
    d["A1"] = "Programming dashboard"
    d["A1"].font = Font(bold=True, size=14, color=PURPLE)
    d["A2"] = "Reads from the Events tab. Blank until events have attendance or feedback."
    d["A2"].font = Font(italic=True, color="666666")
    kpis = [
        ("Events done or reviewed", '=COUNTIF(Events!G2:G301,"Done")+COUNTIF(Events!G2:G301,"Reviewed")', None),
        ("Average attendance rate", '=IFERROR(AVERAGE(Events!R2:R301),"")', "0%"),
        ("Average no-show rate", '=IFERROR(AVERAGE(Events!T2:T301),"")', "0%"),
        ("Average feedback rating (1-5)", '=IFERROR(AVERAGE(Events!W2:W301),"")', "0.00"),
        ("Feedback responses collected", '=SUM(Events!V2:V301)', None),
        ("Actual spend recorded ($)", '=SUM(Events!M2:M301)', '"$"#,##0'),
        ("Done events missing an after-action note", '=COUNTIFS(Events!G2:G301,"Done",Events!AB2:AB301,"")', None),
        ("Events that hit their target", '=COUNTIF(Events!Y2:Y301,"Yes")', None),
    ]
    for i, (label, f, fmt) in enumerate(kpis, 4):
        d[f"A{i}"], d[f"B{i}"] = label, f
        d[f"B{i}"].font = Font(bold=True)
        if fmt:
            d[f"B{i}"].number_format = fmt
    start = 4 + len(kpis) + 2
    for j, h in enumerate(["By pillar", "Events", "Avg attendance", "Avg rating", "Spend ($)"]):
        c = d.cell(row=start, column=j + 1, value=h)
        c.fill, c.font = HEAD_FILL, HEAD_FONT
    for k, p in enumerate(PILLARS, start + 1):
        d[f"A{k}"] = p
        d[f"B{k}"] = f'=COUNTIF(Events!E2:E301,A{k})'
        d[f"C{k}"] = f'=IFERROR(AVERAGEIFS(Events!R2:R301,Events!E2:E301,A{k}),"")'
        d[f"D{k}"] = f'=IFERROR(AVERAGEIFS(Events!W2:W301,Events!E2:E301,A{k}),"")'
        d[f"E{k}"] = f'=SUMIF(Events!E2:E301,A{k},Events!M2:M301)'
        d[f"C{k}"].number_format = "0%"
        d[f"D{k}"].number_format = "0.00"
        d[f"E{k}"].number_format = '"$"#,##0'

    h = wb.create_sheet("How to use")
    h.column_dimensions["A"].width = 110
    lines = [
        ("How this ledger works", True),
        ("One row per event. The Event ID ties everything together: the calendar, the Flare attendance PDF, the feedback form and the event's Drive folder.", False),
        ("Event ID format: YYYY-MM-DD-short-name, lowercase, hyphens. Example: 2027-01-21-thursday-volleyball", False),
        ("", False),
        ("Before an event (intentionality)", True),
        ("1. Add the row and fill Purpose, Who it's for, Success Target, Target Attendance and Budget. No purpose, no event.", False),
        ("2. Copy the Event Brief template into the event's series folder and link it in Brief Link.", False),
        ("3. Put the Event ID on the first line of the Google Calendar event description.", False),
        ("", False),
        ("After an event (impact)", True),
        ("4. In Flare, export the full guest list as PDF, sorted by name. Rename it to the Event ID (2027-01-21-thursday-volleyball.pdf).", False),
        ("5. Drop it in Restricted - Member Data / Attendance Exports. Within an hour, the purple columns fill in automatically.", False),
        ("6. Post the Feedback Link in Flare that night. Ratings roll up here automatically.", False),
        ("7. Within 72 hours: fill Actual Cost, Hit Target?, and write the After-Action note.", False),
        ("", False),
        ("Column colours", True),
        ("White: you fill. Purple: the script fills, don't type here. Grey: formulas.", False),
        ("", False),
        ("This sheet holds counts only. Names and contact details live in the restricted Member Data sheet.", False),
    ]
    for i, (t, bold) in enumerate(lines, 1):
        h[f"A{i}"] = t
        h[f"A{i}"].alignment = Alignment(wrap_text=True)
        if bold:
            h[f"A{i}"].font = Font(bold=True, color=PURPLE, size=12)
    wb.save(path)


def build_member_data(path, ledger_id, inbox_id, processed_id):
    wb = Workbook()
    r = wb.active
    r.title = "Roster"
    header(r, ["Member ID", "Last Name", "First Name", "Preferred Name", "Flare Name (only if different)",
               "Status", "Pledge Class", "Grad Year", "Email", "Phone", "Date Joined", "Notes"],
           {"Flare Name (only if different)": 24, "Email": 28, "Notes": 30})
    dropdown(r, "F", ["Active", "New Member", "Alumni", "Inactive", "Abroad / Away"])
    for i in range(2, ROWS + 2):
        r[f"K{i}"].number_format = "yyyy-mm-dd"
        r[f"J{i}"].number_format = "@"

    a = wb.create_sheet("Attendance")
    header(a, ["Event ID", "Event Date", "Event Name", "Member ID", "Name (as exported)", "RSVP",
               "Checked In", "Check-in Time", "Type", "Source File", "Imported At"],
           {"Event ID": 32, "Name (as exported)": 24, "Source File": 34, "Event Name": 24})
    s = wb.create_sheet("Member Summary")
    header(s, ["Member ID", "Name", "Status", "Tracked Events Since Joining", "Attended", "Attendance %",
               "RSVP Yes", "No-shows", "Last Attended", "Flag"], {"Name": 24, "Flag": 30})
    lg = wb.create_sheet("Import Log")
    header(lg, ["Imported At", "File Name", "File ID", "Event ID", "Rows Parsed", "Members Matched",
                "Guests / Unmatched", "Status", "Notes"], {"File Name": 34, "Event ID": 32, "Notes": 60})
    rw = wb.create_sheet("Raw Text")
    header(rw, ["Imported At", "File Name", "Event ID", "Extracted Text"], {"Extracted Text": 100})

    st = wb.create_sheet("Settings")
    header(st, ["Key", "Value", "What it does"], {"Key": 28, "Value": 40, "What it does": 80})
    settings = [
        ("LEDGER_SPREADSHEET_ID", ledger_id, "Programming Ledger file ID. Counts get written there."),
        ("INBOX_FOLDER_ID", inbox_id, "Attendance Exports folder. Drop Flare PDFs here."),
        ("PROCESSED_FOLDER_ID", processed_id, "Imported PDFs are moved here."),
        ("FEEDBACK_FORM_ID", "", "Filled in by 'Create feedback form (one time)'."),
        ("ACTIVE_STATUSES", "Active,New Member", "Roster statuses that count as active members."),
        ("REACH_OUT_AFTER_MISSED", 4, "Flag an active member who missed this many most recent tracked events."),
        ("AUTO_EMAIL_FEEDBACK", False, "TRUE = email the feedback link to checked-in members after import (events in the last 3 days only)."),
        ("EXPORT_TYPE", "full guest list", "'full guest list' or 'check-ins only'."),
        ("CHECKED_IN_KEYWORDS", "checked in,attended,present", "Words in the PDF that mean someone checked in."),
        ("TIME_MEANS_CHECKED_IN", True, "TRUE = a time next to a name means they checked in."),
        ("RSVP_YES_KEYWORDS", "going,yes,attending", "Words that mean RSVP yes."),
        ("RSVP_MAYBE_KEYWORDS", "maybe", "Words that mean RSVP maybe."),
        ("RSVP_NO_KEYWORDS", "not going,can't go,cant go,declined", "Words that mean RSVP no."),
    ]
    for row in settings:
        st.append(list(row))
    wb.save(path)


if __name__ == "__main__":
    kind, out = sys.argv[1], sys.argv[2]
    if kind == "ledger":
        build_ledger(out)
    else:
        build_member_data(out, *sys.argv[3:6])
