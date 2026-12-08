"""
Builds a richly formatted executive Excel workbook (Student_Micro_Performance_2027.xlsx)
and an interactive web dashboard (student_performance_dashboard.html) by merging:
  1. Micro-level placement stats from Haveloc /student-stats (dec3_student_stats.json)
  2. Academic profile data from Haveloc /students (dec3_student_academics.json)
  3. Round-level absenteeism & attendance from Job Tracker (dec3_job_tracker_absences.json)
Filters strictly for Enrolled & Eligible B.Tech 2027 students (ASE, Bengaluru - CSE, CSE-AI, AI&DS).
"""

import os
import json
import argparse
import datetime
import statistics
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

from .utils.normalizer import normalize_roll_number, normalize_branch

WORKSPACE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

DEPT_CONFIGS = {
    "cse": {
        "stats_json": os.path.join(WORKSPACE_DIR, "dec3_student_stats.json"),
        "acad_json": os.path.join(WORKSPACE_DIR, "dec3_student_academics.json"),
        "jt_json": os.path.join(WORKSPACE_DIR, "dec3_job_tracker_absences.json"),
        "output_xlsx": os.path.join(WORKSPACE_DIR, "Student_Micro_Performance_2027.xlsx"),
        "output_html": os.path.join(WORKSPACE_DIR, "student_performance_dashboard.html"),
        "dept_label": "CSE, CSE-AI, AI & DS",
        "branches": [
            ("CSE", "Computer Science and Engineering", "#38bdf8"),
            ("CSE – AI", "Computer Science and Engineering - Artificial Intelligence", "#34d399"),
            ("AI & DS", "Artificial Intelligence and Data Science", "#fb923c"),
        ],
    },
    "mech": {
        "stats_json": os.path.join(WORKSPACE_DIR, "Mech", "mech_student_stats.json"),
        "acad_json": os.path.join(WORKSPACE_DIR, "Mech", "mech_student_academics.json"),
        "jt_json": os.path.join(WORKSPACE_DIR, "Mech", "mech_job_tracker_absences.json"),
        "output_xlsx": os.path.join(WORKSPACE_DIR, "Mech", "Student_Micro_Performance_2027.xlsx"),
        "output_html": os.path.join(WORKSPACE_DIR, "Mech", "student_performance_dashboard.html"),
        "dept_label": "Mechanical Engineering & Robotics and AI",
        "branches": [
            ("Mechanical", "Mechanical Engineering", "#38bdf8"),
            ("Robotics & AI", "Robotics and Artificial Intelligence", "#fb923c"),
        ],
    },
    "me": {
        "stats_json": os.path.join(WORKSPACE_DIR, "Mech", "mech_student_stats.json"),
        "acad_json": os.path.join(WORKSPACE_DIR, "Mech", "mech_student_academics.json"),
        "jt_json": os.path.join(WORKSPACE_DIR, "Mech", "mech_job_tracker_absences.json"),
        "output_xlsx": os.path.join(WORKSPACE_DIR, "Mech", "ME_Student_Micro_Performance_2027.xlsx"),
        "output_html": os.path.join(WORKSPACE_DIR, "Mech", "me_performance_dashboard.html"),
        "dept_label": "Mechanical Engineering (ME)",
        "branch_filter": "Mechanical Engineering",
        "branches": [
            ("Mechanical", "Mechanical Engineering", "#38bdf8"),
        ],
    },
    "rae": {
        "stats_json": os.path.join(WORKSPACE_DIR, "Mech", "mech_student_stats.json"),
        "acad_json": os.path.join(WORKSPACE_DIR, "Mech", "mech_student_academics.json"),
        "jt_json": os.path.join(WORKSPACE_DIR, "Mech", "mech_job_tracker_absences.json"),
        "output_xlsx": os.path.join(WORKSPACE_DIR, "Mech", "RAE_Student_Micro_Performance_2027.xlsx"),
        "output_html": os.path.join(WORKSPACE_DIR, "Mech", "rae_performance_dashboard.html"),
        "dept_label": "Robotics and Artificial Intelligence (RAE)",
        "branch_filter": "Robotics and Artificial Intelligence",
        "branches": [
            ("Robotics & AI", "Robotics and Artificial Intelligence", "#fb923c"),
        ],
    },
}

# Color Palette
NAVY = "0D1B2A"
DARK_BLUE = "14213D"
TEAL = "0F766E"
ORANGE = "C2410C"
SLATE_BG = "F8FAFC"
BORDER_HEX = "CBD5E1"
WHITE = "FFFFFF"

GREEN_BG, GREEN_FG = "DCFCE7", "166534"
AMBER_BG, AMBER_FG = "FEF3C7", "92400E"
RED_BG, RED_FG = "FEE2E2", "991B1B"
BLUE_BG, BLUE_FG = "E0F2FE", "075985"

THIN_BORDER = Border(
    left=Side(style="thin", color=BORDER_HEX),
    right=Side(style="thin", color=BORDER_HEX),
    top=Side(style="thin", color=BORDER_HEX),
    bottom=Side(style="thin", color=BORDER_HEX),
)


def parse_int_safe(val):
    if val is None or str(val).strip() in ["", "—", "-", "None", "null"]:
        return 0
    try:
        return int(round(float(str(val).strip())))
    except (ValueError, TypeError):
        return 0


def parse_float_safe(val):
    if val is None or str(val).strip() in ["", "—", "-", "None", "null"]:
        return None
    try:
        return round(float(str(val).strip()), 2)
    except (ValueError, TypeError):
        return None


def clean_skills(val):
    if not val or str(val).strip() in ["", "—", "-"]:
        return "—"
    return str(val).replace(":#*#:", ", ").strip()


def format_ctc(val):
    if not val or str(val).strip() in ["", "0", "0.0", "—", "-"]:
        return "—"
    try:
        f = float(str(val).replace(",", "").strip())
        if f <= 0:
            return "—"
        if f >= 1000:
            return f"₹ {int(round(f)):,}"
        return f"₹ {f:.2f} LPA"
    except (ValueError, TypeError):
        return str(val).strip()


def load_students(cfg):
    with open(cfg["stats_json"], "r", encoding="utf-8") as f:
        stats_data = json.load(f)
    with open(cfg["acad_json"], "r", encoding="utf-8") as f:
        acad_data = json.load(f)
    jt_by_roll = {}
    if os.path.exists(cfg["jt_json"]):
        with open(cfg["jt_json"], "r", encoding="utf-8") as f:
            jt_by_roll = json.load(f)

    acad_by_roll = {}
    for r in acad_data["rows"]:
        parts = r[0].split("\n")
        roll = normalize_roll_number(parts[-1] if len(parts) > 1 else parts[0])
        acad_by_roll[roll] = {
            "cgpa": parse_float_safe(r[4]),
            "curr_arrears": parse_int_safe(r[5]),
            "arrears_hist": parse_int_safe(r[6]),
            "tenth_pct": parse_float_safe(r[7]),
            "twelfth_pct": parse_float_safe(r[8]),
        }

    sh = stats_data["headers"]
    idx = {name: i for i, name in enumerate(sh)}

    students = []
    branch_filter = cfg.get("branch_filter")
    for r in stats_data["rows"]:
        if r[idx["Enrolled"]] != "Yes" or r[idx["Is Eligible"]] != "Yes":
            continue
        roll = normalize_roll_number(r[idx["Roll Number"]])
        norm_br = normalize_branch(r[idx["Branch"]], roll)
        if branch_filter and norm_br != branch_filter:
            continue
        acad = acad_by_roll.get(roll, {})

        elig_cnt = parse_int_safe(r[idx["Eligible Job Count"]])
        app_cnt = parse_int_safe(r[idx["Applied Count"]])
        elig_not_app = parse_int_safe(r[idx["Eligible Not Applied Count"]])
        elig_not_app_seq = parse_int_safe(r[idx["Eligible Not Applied Sequential Count"]])
        invited_cnt = parse_int_safe(r[idx["Invited Count"]])
        shortlisted_cnt = parse_int_safe(r[idx["Shortlisted Count"]])
        rejected_cnt = parse_int_safe(r[idx["Rejected Count"]])

        jt = jt_by_roll.get(roll, {})
        attended_rounds = jt.get("attended_rounds", 0)
        absent_cnt = jt.get("absent_count", parse_int_safe(r[idx["Absent Count"]]))
        absent_details = ", ".join(jt.get("absent_details", [])) or "—"
        round_att_rate = (
            round((attended_rounds / (attended_rounds + absent_cnt) * 100), 1)
            if (attended_rounds + absent_cnt) > 0
            else 100.0
        )

        not_int_cnt = parse_int_safe(r[idx["Not Interested Count"]])
        not_elig_cnt = parse_int_safe(r[idx["Not Eligible Job Count"]])
        offer_cnt = parse_int_safe(r[idx["Offer Count"]])
        app_rate = round((app_cnt / elig_cnt * 100), 1) if elig_cnt > 0 else 0.0
        shortlist_rate = round((shortlisted_cnt / app_cnt * 100), 1) if app_cnt > 0 else 0.0

        students.append({
            "roll": roll,
            "name": r[idx["Name"]].strip(),
            "branch": normalize_branch(r[idx["Branch"]], roll),
            "section": r[idx["Section"]].strip() or "—",
            "gender": r[idx["Gender"]].strip() or "—",
            "email": r[idx["Email Id"]].strip(),
            "phone": r[idx["Contact Number"]].strip() or "—",
            "cgpa": acad.get("cgpa"),
            "curr_arrears": acad.get("curr_arrears", 0),
            "arrears_hist": acad.get("arrears_hist", 0),
            "tenth_pct": acad.get("tenth_pct"),
            "twelfth_pct": acad.get("twelfth_pct"),
            "status": "Placed" if offer_cnt > 0 else "Unplaced",
            "offer_cnt": offer_cnt,
            "company": r[idx["Company Name"]].strip() or "—",
            "job_title": r[idx["Job Title"]].strip() or "—",
            "job_type": r[idx["Job Type"]].strip() or "—",
            "ctc": format_ctc(r[idx["Offered CTC"]]),
            "offered_date": r[idx["Offered Date"]].strip()[:10] if r[idx["Offered Date"]].strip() not in ["", "—"] else "—",
            "elig_cnt": elig_cnt,
            "app_cnt": app_cnt,
            "app_rate": app_rate,
            "elig_not_app": elig_not_app,
            "elig_not_app_seq": elig_not_app_seq,
            "not_elig_cnt": not_elig_cnt,
            "invited_cnt": invited_cnt,
            "shortlisted_cnt": shortlisted_cnt,
            "shortlist_rate": shortlist_rate,
            "rejected_cnt": rejected_cnt,
            "attended_rounds": attended_rounds,
            "absent_cnt": absent_cnt,
            "round_att_rate": round_att_rate,
            "absent_details": absent_details,
            "not_int_cnt": not_int_cnt,
            "skills": clean_skills(r[idx["Technical Skills"]]),
            "certs": clean_skills(r[idx["Certifications"]]),
        })

    students.sort(key=lambda x: x["roll"])
    return students


def style_data_sheet(ws, headers, rows, freeze_cell="D2", col_widths=None, status_col=None, absent_col=None, app_rate_col=None):
    """Apply consistent executive table styling, auto-filter, freeze panes, and conditional highlights."""
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze_cell

    header_fill = PatternFill("solid", fgColor=DARK_BLUE)
    header_font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    zebra_fill = PatternFill("solid", fgColor=SLATE_BG)
    white_fill = PatternFill("solid", fgColor=WHITE)
    data_font = Font(name="Calibri", size=10, color="1E293B")
    bold_font = Font(name="Calibri", size=10, bold=True, color="0F172A")

    ws.append(headers)
    ws.row_dimensions[1].height = 28
    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    for r_offset, r in enumerate(rows, 2):
        ws.append(r)
        ws.row_dimensions[r_offset].height = 21
        row_fill = zebra_fill if r_offset % 2 == 0 else white_fill
        for c_idx, val in enumerate(r, 1):
            cell = ws.cell(row=r_offset, column=c_idx)
            cell.fill = row_fill
            cell.font = bold_font if c_idx in [2, 3] else data_font
            cell.border = THIN_BORDER
            if isinstance(val, (int, float)) or (isinstance(val, str) and (val.endswith("%") or val.startswith("₹"))):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in [1, 2, 5, 6, 10, 11, 14, 15]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

        # Conditional pill styling
        if status_col:
            sc = ws.cell(row=r_offset, column=status_col)
            if sc.value == "Placed":
                sc.fill = PatternFill("solid", fgColor=GREEN_BG)
                sc.font = Font(name="Calibri", size=10, bold=True, color=GREEN_FG)
            else:
                sc.fill = PatternFill("solid", fgColor=AMBER_BG)
                sc.font = Font(name="Calibri", size=10, bold=True, color=AMBER_FG)
            sc.alignment = Alignment(horizontal="center", vertical="center")

        if absent_col:
            ac = ws.cell(row=r_offset, column=absent_col)
            try:
                av = int(ac.value)
                if av >= 2:
                    ac.fill = PatternFill("solid", fgColor=RED_BG)
                    ac.font = Font(name="Calibri", size=10, bold=True, color=RED_FG)
                elif av == 1:
                    ac.fill = PatternFill("solid", fgColor=AMBER_BG)
                    ac.font = Font(name="Calibri", size=10, bold=True, color=AMBER_FG)
            except Exception:
                pass

        if app_rate_col:
            rc = ws.cell(row=r_offset, column=app_rate_col)
            try:
                rv = float(str(rc.value).replace("%", ""))
                if rv < 30.0:
                    rc.fill = PatternFill("solid", fgColor=RED_BG)
                    rc.font = Font(name="Calibri", size=10, bold=True, color=RED_FG)
            except Exception:
                pass

    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"

    # Smart column widths
    for c_idx, h in enumerate(headers, 1):
        if col_widths and h in col_widths:
            w = col_widths[h]
        else:
            max_len = max([len(str(h))] + [len(str(r[c_idx - 1])) for r in rows[:80]])
            w = min(max(max_len + 4, 11), 38)
        ws.column_dimensions[get_column_letter(c_idx)].width = w


def build_executive_dashboard(wb, students, cfg):
    ws = wb.active
    ws.title = "Executive_Dashboard"
    ws.views.sheetView[0].showGridLines = False

    # Banner
    ws.merge_cells("B2:M2")
    ws["B2"] = "STUDENT MICRO-PERFORMANCE & ABSENTEEISM DASHBOARD — BATCH 2027"
    ws["B2"].font = Font(name="Calibri", size=16, bold=True, color=WHITE)
    ws["B2"].fill = PatternFill("solid", fgColor=NAVY)
    ws["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 34

    ws.merge_cells("B3:M3")
    ws["B3"] = (
        f"Amrita School of Engineering, Bengaluru • B.Tech ({cfg['dept_label']}) • "
        f"Enrolled & Eligible Cohort (N = {len(students)}) • Generated {datetime.datetime.now().strftime('%d %b %Y')}"
    )
    ws["B3"].font = Font(name="Calibri", size=10, italic=True, color="CBD5E1")
    ws["B3"].fill = PatternFill("solid", fgColor=NAVY)
    ws["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[3].height = 20

    placed = [s for s in students if s["status"] == "Placed"]
    unplaced = [s for s in students if s["status"] == "Unplaced"]
    total_abs = sum(s["absent_cnt"] for s in students)
    stud_with_abs = sum(1 for s in students if s["absent_cnt"] > 0)
    avg_app_rate = statistics.mean(s["app_rate"] for s in students)
    avg_cgpa_pl = statistics.mean(s["cgpa"] for s in placed if s["cgpa"] is not None)
    avg_cgpa_un = statistics.mean(s["cgpa"] for s in unplaced if s["cgpa"] is not None)

    # KPI Cards Row (Rows 5-7)
    kpis = [
        ("B", "C", "ENROLLED & ELIGIBLE", str(len(students)), "Opted-out excluded", DARK_BLUE),
        ("D", "E", "PLACED STUDENTS", f"{len(placed)} ({len(placed)/len(students)*100:.2f}%)", f"Avg CGPA: {avg_cgpa_pl:.2f}", TEAL),
        ("F", "G", "UNPLACED STUDENTS", str(len(unplaced)), f"Avg CGPA: {avg_cgpa_un:.2f}", ORANGE),
        ("H", "I", "AVG APPLICATION RATE", f"{avg_app_rate:.1f}%", f"Avg {statistics.mean(s['app_cnt'] for s in students):.1f} / {statistics.mean(s['elig_cnt'] for s in students):.0f} drives", DARK_BLUE),
        ("J", "K", "STUDENTS WITH ABSENCES", f"{stud_with_abs} ({stud_with_abs/len(students)*100:.1f}%)", f"{total_abs} missed rounds (JT)", "991B1B"),
        ("L", "M", "SHORTLISTS (PLACED VS UNP)", f"{statistics.mean(s['shortlisted_cnt'] for s in placed):.1f} vs {statistics.mean(s['shortlisted_cnt'] for s in unplaced):.1f}", "Avg rounds shortlisted", TEAL),
    ]
    ws.row_dimensions[5].height = 18
    ws.row_dimensions[6].height = 28
    ws.row_dimensions[7].height = 18

    for c1, c2, lbl, val, sub, color in kpis:
        ws.merge_cells(f"{c1}5:{c2}5")
        ws.merge_cells(f"{c1}6:{c2}6")
        ws.merge_cells(f"{c1}7:{c2}7")

        ws[f"{c1}5"] = lbl
        ws[f"{c1}5"].font = Font(name="Calibri", size=9, bold=True, color="64748B")
        ws[f"{c1}5"].alignment = Alignment(horizontal="center", vertical="center")

        ws[f"{c1}6"] = val
        ws[f"{c1}6"].font = Font(name="Calibri", size=16, bold=True, color=color)
        ws[f"{c1}6"].alignment = Alignment(horizontal="center", vertical="center")

        ws[f"{c1}7"] = sub
        ws[f"{c1}7"].font = Font(name="Calibri", size=9, color="475569")
        ws[f"{c1}7"].alignment = Alignment(horizontal="center", vertical="center")

        for r_i in [5, 6, 7]:
            for col_l in [c1, c2]:
                cell = ws[f"{col_l}{r_i}"]
                cell.fill = PatternFill("solid", fgColor=SLATE_BG)
                cell.border = THIN_BORDER

    # Section 1: Branch-Wise Performance Table (Rows 9-13)
    ws.merge_cells("B9:I9")
    ws["B9"] = "1. BRANCH-WISE PLACEMENT & ENGAGEMENT BREAKDOWN"
    ws["B9"].font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    ws["B9"].fill = PatternFill("solid", fgColor=DARK_BLUE)
    ws["B9"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[9].height = 24

    b_headers = ["Branch", "Eligible", "Placed", "Unplaced", "Placed %", "Avg Applied", "App Rate %", "Absences (JT)"]
    ws.row_dimensions[10].height = 22
    for offset, h in enumerate(b_headers):
        cell = ws.cell(row=10, column=2 + offset, value=h)
        cell.font = Font(name="Calibri", size=10, bold=True, color=DARK_BLUE)
        cell.fill = PatternFill("solid", fgColor="E2E8F0")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    branches = [(short_b, full_b) for short_b, full_b, _ in cfg["branches"]]
    for r_off, (short_b, full_b) in enumerate(branches, 11):
        grp = [s for s in students if s["branch"] == full_b]
        pl = sum(1 for s in grp if s["status"] == "Placed")
        un = len(grp) - pl
        vals = [
            short_b, len(grp), pl, un,
            round(pl / len(grp) * 100, 1) if grp else 0,
            round(statistics.mean(s["app_cnt"] for s in grp), 1) if grp else 0,
            round(statistics.mean(s["app_rate"] for s in grp), 1) if grp else 0,
            sum(s["absent_cnt"] for s in grp),
        ]
        ws.row_dimensions[r_off].height = 20
        for c_off, v in enumerate(vals):
            cell = ws.cell(row=r_off, column=2 + c_off, value=v)
            cell.font = Font(name="Calibri", size=10, bold=(c_off == 0), color="0F172A")
            cell.alignment = Alignment(horizontal="left" if c_off == 0 else "center", vertical="center")
            cell.border = THIN_BORDER

    # Section 2: CGPA Band Performance Table (Rows 15-22)
    ws.merge_cells("B15:I15")
    ws["B15"] = "2. CGPA BAND CONVERSION & SHORTLISTING ANALYSIS"
    ws["B15"].font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    ws["B15"].fill = PatternFill("solid", fgColor=TEAL)
    ws["B15"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[15].height = 24

    c_headers = ["CGPA Band", "Eligible", "Placed", "Unplaced", "Placed %", "Avg Applied", "Avg Shortlists", "Absences (JT)"]
    ws.row_dimensions[16].height = 22
    for offset, h in enumerate(c_headers):
        cell = ws.cell(row=16, column=2 + offset, value=h)
        cell.font = Font(name="Calibri", size=10, bold=True, color=DARK_BLUE)
        cell.fill = PatternFill("solid", fgColor="E2E8F0")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    bands = [
        ("9.00+", lambda c: c >= 9.0),
        ("8.50 – 8.99", lambda c: 8.5 <= c < 9.0),
        ("8.00 – 8.49", lambda c: 8.0 <= c < 8.5),
        ("7.50 – 7.99", lambda c: 7.5 <= c < 8.0),
        ("7.00 – 7.49", lambda c: 7.0 <= c < 7.5),
        ("< 7.00", lambda c: c < 7.0),
    ]
    for r_off, (b_lbl, pred) in enumerate(bands, 17):
        grp = [s for s in students if s["cgpa"] is not None and pred(s["cgpa"])]
        pl = sum(1 for s in grp if s["status"] == "Placed")
        un = len(grp) - pl
        vals = [
            b_lbl, len(grp), pl, un,
            round(pl / len(grp) * 100, 1) if grp else 0,
            round(statistics.mean(s["app_cnt"] for s in grp), 1) if grp else 0,
            round(statistics.mean(s["shortlisted_cnt"] for s in grp), 1) if grp else 0,
            sum(s["absent_cnt"] for s in grp),
        ]
        ws.row_dimensions[r_off].height = 20
        for c_off, v in enumerate(vals):
            cell = ws.cell(row=r_off, column=2 + c_off, value=v)
            cell.font = Font(name="Calibri", size=10, bold=(c_off == 0), color="0F172A")
            cell.alignment = Alignment(horizontal="left" if c_off == 0 else "center", vertical="center")
            cell.border = THIN_BORDER

    # Section 3: Absenteeism Distribution Table (Rows 24-28)
    ws.merge_cells("B24:I24")
    ws["B24"] = "3. JOB TRACKER ABSENTEEISM BREAKDOWN"
    ws["B24"].font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    ws["B24"].fill = PatternFill("solid", fgColor=ORANGE)
    ws["B24"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[24].height = 24

    a_headers = ["Absence Tier", "Students", "% of Cohort", "Placed", "Unplaced", "Avg Applied", "Avg Shortlists", "Total Missed Rounds"]
    ws.row_dimensions[25].height = 22
    for offset, h in enumerate(a_headers):
        cell = ws.cell(row=25, column=2 + offset, value=h)
        cell.font = Font(name="Calibri", size=10, bold=True, color=DARK_BLUE)
        cell.fill = PatternFill("solid", fgColor="E2E8F0")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    abs_tiers = [
        ("0 Absences (Clean)", lambda a: a == 0),
        ("1 Absence", lambda a: a == 1),
        ("2+ Absences (Repeated)", lambda a: a >= 2),
    ]
    for r_off, (t_lbl, pred) in enumerate(abs_tiers, 26):
        grp = [s for s in students if pred(s["absent_cnt"])]
        pl = sum(1 for s in grp if s["status"] == "Placed")
        un = len(grp) - pl
        vals = [
            t_lbl, len(grp), round(len(grp) / len(students) * 100, 1),
            pl, un,
            round(statistics.mean(s["app_cnt"] for s in grp), 1) if grp else 0,
            round(statistics.mean(s["shortlisted_cnt"] for s in grp), 1) if grp else 0,
            sum(s["absent_cnt"] for s in grp),
        ]
        ws.row_dimensions[r_off].height = 20
        for c_off, v in enumerate(vals):
            cell = ws.cell(row=r_off, column=2 + c_off, value=v)
            cell.font = Font(name="Calibri", size=10, bold=(c_off == 0), color="0F172A")
            cell.alignment = Alignment(horizontal="left" if c_off == 0 else "center", vertical="center")
            cell.border = THIN_BORDER

    # Native Excel Charts on the Right Side (Columns K-M)
    chart1 = BarChart()
    chart1.type = "col"
    chart1.title = "Placed vs. Unplaced by Branch"
    chart1.y_axis.title = "Students"
    data1 = Reference(ws, min_col=4, max_col=5, min_row=10, max_row=10 + len(branches))
    cats1 = Reference(ws, min_col=2, min_row=11, max_row=10 + len(branches))
    chart1.add_data(data1, titles_from_data=True)
    chart1.set_categories(cats1)
    chart1.width = 14
    chart1.height = 8.5
    ws.add_chart(chart1, "K9")

    chart2 = BarChart()
    chart2.type = "col"
    chart2.title = "Placement Rate (%) by CGPA Band"
    chart2.y_axis.title = "Placed %"
    data2 = Reference(ws, min_col=6, max_col=6, min_row=16, max_row=22)
    cats2 = Reference(ws, min_col=2, min_row=17, max_row=22)
    chart2.add_data(data2, titles_from_data=True)
    chart2.set_categories(cats2)
    chart2.legend = None
    chart2.width = 14
    chart2.height = 8.5
    ws.add_chart(chart2, "K19")

    # Column widths for dashboard
    dash_widths = {1: 3, 2: 24, 3: 11, 4: 11, 5: 11, 6: 12, 7: 13, 8: 13, 9: 16, 10: 3, 11: 14, 12: 14, 13: 14}
    for col_i, w in dash_widths.items():
        ws.column_dimensions[get_column_letter(col_i)].width = w


def build_interactive_html(students, cfg):
    """Build standalone interactive searchable/filterable HTML dashboard."""
    placed = [s for s in students if s["status"] == "Placed"]
    unplaced = [s for s in students if s["status"] == "Unplaced"]
    stud_abs = sum(1 for s in students if s["absent_cnt"] > 0)
    tot_abs = sum(s["absent_cnt"] for s in students)

    short_map = {full_b: short_b for short_b, full_b, _ in cfg["branches"]}
    branch_stats = []
    for short_b, full_b, color in cfg["branches"]:
        grp = [s for s in students if s["branch"] == full_b]
        pl = sum(1 for s in grp if s["status"] == "Placed")
        branch_stats.append({
            "name": short_b, "full": full_b, "color": color,
            "total": len(grp), "placed": pl, "unplaced": len(grp) - pl,
            "pct": round(pl / len(grp) * 100, 1) if grp else 0,
            "app_rate": round(statistics.mean(s["app_rate"] for s in grp), 1) if grp else 0,
            "absences": sum(s["absent_cnt"] for s in grp),
            "stud_abs": sum(1 for s in grp if s["absent_cnt"] > 0),
        })

    # Compact JSON for client-side table filtering
    compact_rows = [
        {
            "roll": s["roll"], "name": s["name"],
            "branch": short_map.get(s["branch"], s["branch"]),
            "cgpa": s["cgpa"] or 0, "status": s["status"],
            "company": s["company"], "ctc": s["ctc"],
            "elig": s["elig_cnt"], "app": s["app_cnt"], "app_rate": s["app_rate"],
            "short": s["shortlisted_cnt"], "rej": s["rejected_cnt"],
            "att": s["attended_rounds"], "abs": s["absent_cnt"], "abs_det": s["absent_details"],
        }
        for s in students
    ]

    branch_options_html = f'<option value="ALL">All Branches ({len(students)})</option>'
    for b in branch_stats:
        branch_options_html += f'<option value="{b["name"]}">{b["name"]} ({b["total"]})</option>'

    branch_cards_html = ""
    for b in branch_stats:
        branch_cards_html += f"""
        <div class="card" style="border-top: 4px solid {b['color']};">
            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
                <strong style="font-size:16px; color:{b['color']};">{b['name']}</strong>
                <span style="font-size:13px; color:#94a3b8;">{b['total']} Eligible</span>
            </div>
            <div style="font-size:24px; font-weight:700; margin-bottom:6px;">{b['pct']}% <span style="font-size:13px; font-weight:500; color:#94a3b8;">({b['placed']} Placed / {b['unplaced']} Unplaced)</span></div>
            <div style="background:#334155; height:8px; border-radius:4px; overflow:hidden; margin-bottom:12px;">
                <div style="width:{b['pct']}%; background:{b['color']}; height:100%;"></div>
            </div>
            <div style="display:flex; justify-content:space-between; font-size:12px; color:#cbd5e1;">
                <span>Avg App Rate: <strong>{b['app_rate']}%</strong></span>
                <span>Absences: <strong style="color:#fda4af;">{b['absences']}</strong> ({b['stud_abs']} students)</span>
            </div>
        </div>
        """

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Student Micro-Performance & Absenteeism Dashboard • 2027</title>
<style>
    * {{ box-sizing: border-box; margin: 0; padding: 0; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; }}
    body {{ background: #0f172a; color: #f8fafc; padding: 24px; }}
    .container {{ max-width: 1440px; margin: 0 auto; }}
    header {{ border-bottom: 1px solid #334155; padding-bottom: 16px; margin-bottom: 20px; display: flex; justify-content: space-between; align-items: flex-end; flex-wrap: wrap; gap: 12px; }}
    h1 {{ font-size: 22px; font-weight: 800; }}
    .sub {{ color: #38bdf8; font-size: 13px; margin-top: 4px; }}
    .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 14px; margin-bottom: 20px; }}
    .kpi {{ background: #1e293b; border: 1px solid #334155; border-radius: 10px; padding: 16px; }}
    .kpi-lbl {{ font-size: 11px; text-transform: uppercase; color: #94a3b8; font-weight: 600; }}
    .kpi-val {{ font-size: 26px; font-weight: 800; margin: 4px 0; }}
    .kpi-sub {{ font-size: 12px; color: #cbd5e1; }}
    .grid-3 {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 16px; margin-bottom: 20px; }}
    .card {{ background: #1e293b; border: 1px solid #334155; border-radius: 10px; padding: 18px; }}
    .controls {{ display: flex; flex-wrap: wrap; gap: 12px; margin-bottom: 14px; align-items: center; }}
    input, select {{ background: #0f172a; color: #f8fafc; border: 1px solid #475569; border-radius: 6px; padding: 8px 12px; font-size: 13px; }}
    input {{ flex: 1; min-width: 240px; }}
    .table-wrap {{ overflow-x: auto; max-height: 620px; overflow-y: auto; border: 1px solid #334155; border-radius: 8px; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; text-align: left; }}
    th {{ position: sticky; top: 0; background: #0d1b2a; color: #38bdf8; padding: 10px 10px; font-weight: 700; cursor: pointer; border-bottom: 2px solid #334155; white-space: nowrap; }}
    td {{ padding: 8px 10px; border-bottom: 1px solid #334155; }}
    tr:hover td {{ background: rgba(56, 189, 248, 0.08); }}
    .pill {{ display: inline-block; padding: 2px 8px; border-radius: 12px; font-size: 11px; font-weight: 700; }}
    .pill-placed {{ background: rgba(52, 211, 153, 0.2); color: #34d399; }}
    .pill-unplaced {{ background: rgba(251, 191, 36, 0.2); color: #fbbf24; }}
    .pill-abs-hi {{ background: rgba(244, 63, 94, 0.25); color: #fda4af; }}
    .pill-abs-1 {{ background: rgba(251, 191, 36, 0.2); color: #fde68a; }}
</style>
</head>
<body>
<div class="container">
    <header>
        <div>
            <h1>STUDENT MICRO-PERFORMANCE &amp; ABSENTEEISM DASHBOARD</h1>
            <div class="sub">Amrita School of Engineering, Bengaluru • B.Tech 2027 ({cfg['dept_label']}) • Enrolled &amp; Eligible Cohort (N = {len(students)})</div>
        </div>
        <div style="font-size:12px; color:#94a3b8;">Snapshot: {datetime.datetime.now().strftime('%d %b %Y %H:%M')} • Source: Haveloc Student Stats + Individual Job Trackers</div>
    </header>

    <div class="kpi-grid">
        <div class="kpi"><div class="kpi-lbl">Enrolled &amp; Eligible</div><div class="kpi-val">{len(students)}</div><div class="kpi-sub">Opted-out excluded</div></div>
        <div class="kpi"><div class="kpi-lbl">Placed Students</div><div class="kpi-val" style="color:#34d399;">{len(placed)}</div><div class="kpi-sub">{len(placed)/len(students)*100:.2f}% placement rate</div></div>
        <div class="kpi"><div class="kpi-lbl">Unplaced Students</div><div class="kpi-val" style="color:#fbbf24;">{len(unplaced)}</div><div class="kpi-sub">{len(unplaced)/len(students)*100:.2f}% remaining</div></div>
        <div class="kpi"><div class="kpi-lbl">Avg Application Rate</div><div class="kpi-val" style="color:#38bdf8;">{statistics.mean(s['app_rate'] for s in students):.1f}%</div><div class="kpi-sub">{statistics.mean(s['app_cnt'] for s in students):.1f} / {statistics.mean(s['elig_cnt'] for s in students):.0f} drives</div></div>
        <div class="kpi"><div class="kpi-lbl">Students w/ Absences</div><div class="kpi-val" style="color:#f43f5e;">{stud_abs}</div><div class="kpi-sub">{tot_abs} missed rounds (Job Tracker)</div></div>
    </div>

    <div class="grid-3">{branch_cards_html}</div>

    <div class="card">
        <div class="controls">
            <input type="text" id="searchBox" placeholder="Search by Roll No, Name, Company, or Absent Company...">
            <select id="branchFilter">
                {branch_options_html}
            </select>
            <select id="statusFilter">
                <option value="ALL">All Statuses</option>
                <option value="Placed">Placed Only</option>
                <option value="Unplaced">Unplaced Only</option>
            </select>
            <select id="alertFilter">
                <option value="ALL">All Engagement Levels</option>
                <option value="ABS_ANY">Has Absences (≥1)</option>
                <option value="ABS_HI">Repeated Absences (≥2)</option>
                <option value="LOW_APP">Low App Rate (&lt;30%)</option>
            </select>
            <span id="countBadge" style="font-size:12px; color:#94a3b8; font-weight:600;"></span>
        </div>
        <div class="table-wrap">
            <table>
                <thead>
                    <tr>
                        <th onclick="sortBy('roll')">Roll Number</th>
                        <th onclick="sortBy('name')">Student Name</th>
                        <th onclick="sortBy('branch')">Branch</th>
                        <th onclick="sortBy('cgpa')">CGPA</th>
                        <th onclick="sortBy('status')">Status</th>
                        <th onclick="sortBy('company')">Company</th>
                        <th onclick="sortBy('elig')">Eligible</th>
                        <th onclick="sortBy('app')">Applied</th>
                        <th onclick="sortBy('app_rate')">App %</th>
                        <th onclick="sortBy('short')">Shortlisted</th>
                        <th onclick="sortBy('att')">Attended</th>
                        <th onclick="sortBy('abs')">Absent (JT)</th>
                        <th>Absent Rounds Details</th>
                    </tr>
                </thead>
                <tbody id="tbody"></tbody>
            </table>
        </div>
    </div>
</div>
<script>
const DATA = {json.dumps(compact_rows)};
let sortKey = 'roll', sortAsc = true;

function sortBy(k) {{
    if (sortKey === k) sortAsc = !sortAsc;
    else {{ sortKey = k; sortAsc = (k === 'roll' || k === 'name' || k === 'branch'); }}
    render();
}}

function render() {{
    const q = document.getElementById('searchBox').value.toLowerCase();
    const br = document.getElementById('branchFilter').value;
    const st = document.getElementById('statusFilter').value;
    const al = document.getElementById('alertFilter').value;

    let filtered = DATA.filter(r => {{
        if (br !== 'ALL' && r.branch !== br) return false;
        if (st !== 'ALL' && r.status !== st) return false;
        if (al === 'ABS_ANY' && r.abs < 1) return false;
        if (al === 'ABS_HI' && r.abs < 2) return false;
        if (al === 'LOW_APP' && r.app_rate >= 30) return false;
        if (q && !(r.roll + ' ' + r.name + ' ' + r.company + ' ' + r.abs_det).toLowerCase().includes(q)) return false;
        return true;
    }});

    filtered.sort((a, b) => {{
        let va = a[sortKey], vb = b[sortKey];
        if (typeof va === 'number') return sortAsc ? va - vb : vb - va;
        return sortAsc ? String(va).localeCompare(String(vb)) : String(vb).localeCompare(String(va));
    }});

    document.getElementById('countBadge').textContent = `Showing ${{filtered.length}} of ${{DATA.length}} students`;
    const tbody = document.getElementById('tbody');
    tbody.innerHTML = filtered.map(r => {{
        const stPill = r.status === 'Placed' ? '<span class="pill pill-placed">Placed</span>' : '<span class="pill pill-unplaced">Unplaced</span>';
        const absPill = r.abs >= 2 ? `<span class="pill pill-abs-hi">${{r.abs}}</span>` : (r.abs === 1 ? `<span class="pill pill-abs-1">1</span>` : '0');
        const appStyle = r.app_rate < 30 ? 'color:#fda4af; font-weight:700;' : '';
        return `<tr>
            <td><strong>${{r.roll}}</strong></td>
            <td>${{r.name}}</td>
            <td>${{r.branch}}</td>
            <td>${{r.cgpa.toFixed(2)}}</td>
            <td>${{stPill}}</td>
            <td>${{r.company}}</td>
            <td>${{r.elig}}</td>
            <td>${{r.app}}</td>
            <td style="${{appStyle}}">${{r.app_rate.toFixed(1)}}%</td>
            <td>${{r.short}}</td>
            <td>${{r.att}}</td>
            <td>${{absPill}}</td>
            <td style="font-size:11.5px; color:#cbd5e1; max-width:260px;">${{r.abs_det}}</td>
        </tr>`;
    }}).join('');
}}

['searchBox', 'branchFilter', 'statusFilter', 'alertFilter'].forEach(id => {{
    document.getElementById(id).addEventListener('input', render);
    document.getElementById(id).addEventListener('change', render);
}});
render();
</script>
</body>
</html>"""
    with open(cfg["output_html"], "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[Micro-Performance] Interactive web dashboard saved: {cfg['output_html']} ({os.path.getsize(cfg['output_html']):,} bytes)")


def build_micro_performance(dept="cse"):
    cfg = DEPT_CONFIGS[dept]
    print(f"[Micro-Performance] Loading {dept.upper()} student stats, academics, and Job Tracker absences...")
    students = load_students(cfg)
    print(f"[Micro-Performance] Processing {len(students)} Enrolled & Eligible students...")

    wb = Workbook()
    build_executive_dashboard(wb, students, cfg)

    detail_headers = [
        "S.No", "Roll Number", "Student Name", "Branch", "Section", "Gender",
        "Email Id", "Contact Number", "CGPA", "Current Arrears", "Arrears History",
        "10th %", "12th %", "Placement Status", "Offer Count", "Company Name",
        "Job Title", "Job Type", "Offered CTC", "Offered Date",
        "Eligible Companies", "Companies Applied", "Application Rate (%)",
        "Eligible Not Applied", "Eligible Not Applied (Seq)", "Not Eligible Companies",
        "Invited Count", "Shortlisted Count", "Shortlist Rate (%)",
        "Rejected Count", "Attended Rounds (JT)", "Absent Count (JT)", "Round Attendance Rate (%)",
        "Absent Companies & Rounds", "Not Interested Count",
        "Technical Skills", "Certifications"
    ]

    def to_row(i, s):
        return [
            i, s["roll"], s["name"], s["branch"], s["section"], s["gender"],
            s["email"], s["phone"],
            s["cgpa"] if s["cgpa"] is not None else "—",
            s["curr_arrears"], s["arrears_hist"],
            s["tenth_pct"] if s["tenth_pct"] is not None else "—",
            s["twelfth_pct"] if s["twelfth_pct"] is not None else "—",
            s["status"], s["offer_cnt"], s["company"], s["job_title"],
            s["job_type"], s["ctc"], s["offered_date"],
            s["elig_cnt"], s["app_cnt"], f"{s['app_rate']:.1f}%",
            s["elig_not_app"], s["elig_not_app_seq"], s["not_elig_cnt"],
            s["invited_cnt"], s["shortlisted_cnt"], f"{s['shortlist_rate']:.1f}%",
            s["rejected_cnt"], s["attended_rounds"], s["absent_cnt"],
            f"{s['round_att_rate']:.1f}%", s["absent_details"],
            s["not_int_cnt"], s["skills"], s["certs"]
        ]

    col_widths = {
        "S.No": 7, "Roll Number": 19, "Student Name": 28, "Branch": 32,
        "Section": 10, "Gender": 10, "Email Id": 34, "Contact Number": 15,
        "CGPA": 9, "Placement Status": 16, "Company Name": 26, "Job Title": 36,
        "Absent Companies & Rounds": 38, "Technical Skills": 42, "Certifications": 32,
    }

    # Sheet 2: All_Eligible_Students
    ws_all = wb.create_sheet(f"All_{len(students)}_Eligible_Students")
    all_rows = [to_row(i, s) for i, s in enumerate(students, 1)]
    style_data_sheet(
        ws_all, detail_headers, all_rows, freeze_cell="D2",
        col_widths=col_widths, status_col=14, absent_col=32, app_rate_col=23
    )

    # Sheet 3: Unplaced_Eligible_205
    unplaced = [s for s in students if s["status"] == "Unplaced"]
    unplaced.sort(key=lambda x: (-(x["cgpa"] or 0), -x["app_cnt"], x["roll"]))
    ws_unp = wb.create_sheet(f"Unplaced_Eligible_{len(unplaced)}")
    unp_rows = [to_row(i, s) for i, s in enumerate(unplaced, 1)]
    style_data_sheet(
        ws_unp, detail_headers, unp_rows, freeze_cell="D2",
        col_widths=col_widths, status_col=14, absent_col=32, app_rate_col=23
    )

    # Sheet 4: Intervention_Alerts
    alert_headers = [
        "S.No", "Roll Number", "Student Name", "Branch", "CGPA", "Current Arrears",
        "Placement Status", "Eligible Companies", "Companies Applied", "Application Rate (%)",
        "Shortlisted", "Attended Rounds (JT)", "Absent Count (JT)", "Absent Companies & Rounds", "Alert Reason"
    ]
    alert_rows = []
    a_idx = 1
    for s in unplaced:
        reasons = []
        if s["app_rate"] < 30.0:
            reasons.append(f"Low Application Rate ({s['app_rate']:.1f}%)")
        if s["absent_cnt"] >= 2:
            reasons.append(f"Repeated Absences ({s['absent_cnt']})")
        elif s["absent_cnt"] == 1:
            reasons.append("1 Absence")
        if s["curr_arrears"] > 0:
            reasons.append(f"Active Arrears ({s['curr_arrears']})")
        if reasons:
            alert_rows.append([
                a_idx, s["roll"], s["name"], s["branch"],
                s["cgpa"] if s["cgpa"] is not None else "—",
                s["curr_arrears"], s["status"],
                s["elig_cnt"], s["app_cnt"], f"{s['app_rate']:.1f}%",
                s["shortlisted_cnt"], s["attended_rounds"], s["absent_cnt"],
                s["absent_details"], " | ".join(reasons)
            ])
            a_idx += 1

    ws_alerts = wb.create_sheet("Intervention_Alerts")
    style_data_sheet(
        ws_alerts, alert_headers, alert_rows, freeze_cell="D2",
        col_widths=col_widths, status_col=7, absent_col=13, app_rate_col=10
    )

    wb.save(cfg["output_xlsx"])
    print(f"[Micro-Performance] Richly formatted Excel saved: {cfg['output_xlsx']} ({os.path.getsize(cfg['output_xlsx']):,} bytes)")
    build_interactive_html(students, cfg)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--dept", choices=["cse", "mech", "me", "rae"], default="cse")
    args = parser.parse_args()
    build_micro_performance(args.dept)
