"""
Generates all test data for the RPA demo from ONE source (the APPLICANTS list below):

  Data/Archive/Applications/*.pdf   fictitious CVs (master copy, never touched by the robot)
  Data/Input/Applications/*.pdf     working copy the robot reads and moves
  Data/Config.xlsx                  robot settings + knock-out criteria
  Data/Templates/*.txt              notification templates
  mock-ats/data.js                  seed data of the mock applicant tracking system

All persons are fictitious. Requires: reportlab, openpyxl
Usage:  python3 scripts/generate_test_data.py         -> CVs as PDF (default)
        python3 scripts/generate_test_data.py --txt   -> CVs as plain .txt (fallback if
                                                         "Read PDF Text" does not work)
"""
import json
import shutil
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "Data"
EXT = ".txt" if "--txt" in sys.argv else ".pdf"

JOB = {
    "title": "Junior Data Analyst (m/f/d)",
    "department": "Controlling",
    "location": "Berlin",
    "employmentType": "Full-time",
    "description": (
        "Muster GmbH is looking for a Junior Data Analyst to support the controlling team "
        "with reporting, dashboards and ad-hoc analyses. Requirements: Bachelor degree or "
        "higher, at least 2 years of professional experience, Python and SQL, German and "
        "English. Start: by 01.03.2027 at the latest."
    ),
}

# Expected robot result is noted per applicant (used in docs and for checking the run).
APPLICANTS = [
    dict(id="APP-1001", name="Anna Becker", email="anna.becker@example.com", applied="2026-11-02",
         source="Direct", available="2027-01-01", salary=52000,
         degree="Master", degree_text="M.Sc. Statistics, Freie Universitaet Berlin (2023)",
         years=3, skills="Python, SQL, Tableau, Excel", languages="German (native), English (C1)",
         expected="Shortlisted"),
    dict(id="APP-1002", name="Lukas Hoffmann", email="lukas.hoffmann@example.com", applied="2026-11-03",
         source="Direct", available="2027-02-01", salary=48000,
         degree="Bachelor", degree_text="B.Sc. Business Informatics, HTW Berlin (2024)",
         years=2, skills="SQL, Python, Excel, Power BI", languages="German (native), English (B2)",
         expected="Shortlisted"),
    dict(id="APP-1003", name="Mira Schulz", email="mira.schulz@example.com", applied="2026-11-03",
         source="Direct", available="2027-01-15", salary=50000,
         degree="Bachelor", degree_text="B.A. Media Studies, Universitaet Potsdam (2021)",
         years=4, skills="Excel, PowerPoint, Social Media Analytics", languages="German (native), English (C1)",
         expected="Rejected: missing skills Python, SQL"),
    dict(id="APP-1004", name="Tobias Wagner", email="tobias.wagner@example.com", applied="2026-11-04",
         source="Agency", available="2027-01-01", salary=47000,
         degree="Vocational", degree_text="Vocational training as Industrial Clerk, IHK Berlin (2018)",
         years=6, skills="SQL, Python, Excel, SAP", languages="German (native), English (B2)",
         expected="Rejected: degree below Bachelor"),
    dict(id="APP-1005", name="Elif Yilmaz", email="elif.yilmaz@example.com", applied="2026-11-05",
         source="Direct", available="2027-01-01", salary=45000,
         degree="Bachelor", degree_text="B.Sc. Mathematics, Technische Universitaet Berlin (2025)",
         years=1, skills="Python, SQL, R", languages="German (native), English (C1), Turkish (native)",
         expected="Rejected: less than 2 years of experience"),
    dict(id="APP-1006", name="Jonas Richter", email="jonas.richter@example.com", applied="2026-11-06",
         source="Agency", available="2027-02-15", salary=60000,
         degree="Master", degree_text="M.Sc. Computer Science, University of Amsterdam (2021)",
         years=5, skills="Python, SQL, Spark, Docker", languages="English (C2), Dutch (B1)",
         expected="Rejected: missing language German"),
    dict(id="APP-1007", name="Sofia Marino", email="sofia.marino@example.com", applied="2026-11-07",
         source="Direct", available="2027-06-01", salary=51000,
         degree="Master", degree_text="M.Sc. Economics, Humboldt-Universitaet zu Berlin (2023)",
         years=2, skills="Python, SQL, Stata, Excel", languages="German (C1), English (C1), Italian (native)",
         expected="Rejected: available only from 2027-06-01"),
    dict(id="APP-1008", name="Paul Neumann", email="paul.neumann@example.com", applied="2026-11-08",
         source="Direct", available="2027-03-01", salary=53000,
         degree="Bachelor", degree_text="B.Sc. Economics, Universitaet Hamburg (2022)",
         years=3, skills="Python, SQL, Excel, Looker", languages="German (native), English (C1)",
         expected="Shortlisted"),
    # Same person again, submitted by the recruitment agency -> duplicate (weakness W8 of Ue1)
    dict(id="APP-1009", name="Paul Neumann", email="paul.neumann@example.com", applied="2026-11-10",
         source="Agency", available="2027-03-01", salary=58000,
         degree="Bachelor", degree_text="B.Sc. Economics, Universitaet Hamburg (2022)",
         years=3, skills="Python, SQL, Excel, Looker", languages="German (native), English (C1)",
         expected="Duplicate of APP-1008"),
]

CONFIG = [
    # (Name, Value, Description)
    ("JobBoardUrl", "http://localhost:8010/index.html", "Mock job board (publish posting)"),
    ("AtsUrl", "http://localhost:8010/ats.html", "Mock applicant tracking system"),
    ("JobTitle", JOB["title"], "Title typed into the posting form"),
    ("Department", JOB["department"], ""),
    ("Location", JOB["location"], ""),
    ("EmploymentType", JOB["employmentType"], "Must match an option of the dropdown"),
    ("JobDescription", JOB["description"], ""),
    ("InputFolder", "Data/Input/Applications", "Relative to BaseFolder"),
    ("OutputFolder", "Output", "Relative to BaseFolder; created by the robot"),
    ("TemplateFolder", "Data/Templates", "Relative to BaseFolder"),
    ("MinDegree", "Bachelor", "Order: Vocational < Bachelor < Master < PhD"),
    ("MinYearsExperience", "2", "Integer"),
    ("RequiredSkills", "Python;SQL", "Separated by ;  (all are required)"),
    ("RequiredLanguages", "German;English", "Separated by ;  (all are required)"),
    ("LatestStartDate", "2027-03-01", "Format yyyy-MM-dd; candidate must be available by then"),
]

TEMPLATES = {
    "shortlist.txt": (
        "To: {Email}\n"
        "Subject: Your application {ApplicationID} - {JobTitle}\n\n"
        "Dear {Name},\n\n"
        "thank you for your application as {JobTitle}. Your profile matches our requirements "
        "and has been forwarded to the hiring department. We will contact you about the next "
        "steps within 5 working days.\n\n"
        "Kind regards\nHR Team, Muster GmbH\n\n"
        "(generated automatically by the screening robot on {Date})\n"
    ),
    "rejection.txt": (
        "To: {Email}\n"
        "Subject: Your application {ApplicationID} - {JobTitle}\n\n"
        "Dear {Name},\n\n"
        "thank you for your interest in the position {JobTitle}. Unfortunately, your application "
        "does not meet the following requirement(s) of this position:\n\n"
        "{Reason}\n\n"
        "We wish you all the best for your future career.\n\n"
        "Kind regards\nHR Team, Muster GmbH\n\n"
        "(generated automatically by the screening robot on {Date}; "
        "checked by HR before sending)\n"
    ),
}


def file_name(a):
    return f"{a['id']}_{a['name'].replace(' ', '_')}{EXT}"


def write_cv_txt(a, path):
    path.write_text(
        "CURRICULUM VITAE\n"
        f"Name: {a['name']}\nEmail: {a['email']}\nApplication ID: {a['id']}\n"
        f"Position: {JOB['title']}\nHighest Degree: {a['degree']}\n"
        f"Years of Professional Experience: {a['years']}\nSkills: {a['skills']}\n"
        f"Languages: {a['languages']}\n\nEducation\n{a['degree_text']}\n\n"
        "Note: this CV is fictitious and was generated for an RPA university exercise.\n",
        encoding="utf-8")


def write_cv(a, path):
    if EXT == ".txt":
        return write_cv_txt(a, path)
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setTitle(f"CV {a['name']}")
    c.setAuthor(a["name"])
    _, h = A4
    y = h - 2.5 * cm

    def line(text, size=11, bold=False, gap=0.65):
        nonlocal y
        c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
        c.drawString(2.5 * cm, y, text)
        y -= gap * cm

    line("CURRICULUM VITAE", 18, True, 1.2)
    # Structured header: one field per line, "Label: value" -> easy to extract with Regex
    line(f"Name: {a['name']}")
    line(f"Email: {a['email']}")
    line(f"Application ID: {a['id']}")
    line(f"Position: {JOB['title']}")
    line(f"Highest Degree: {a['degree']}")
    line(f"Years of Professional Experience: {a['years']}")
    line(f"Skills: {a['skills']}")
    line(f"Languages: {a['languages']}", gap=1.1)

    line("Education", 13, True, 0.8)
    line(a["degree_text"], gap=1.1)

    line("Professional Experience", 13, True, 0.8)
    if a["years"] >= 3:
        line(f"Analyst, Example Services AG, Berlin ({2026 - a['years']} - 2024)")
        line("Monthly reporting, KPI dashboards, data quality checks", 10)
        line("Data Specialist, Sample Trading GmbH, Hamburg (2024 - today)")
        line("Ad-hoc analyses for sales and finance, automation of recurring reports", 10, gap=1.1)
    else:
        line(f"Working Student / Junior Analyst, Example Services AG, Berlin ({2026 - a['years']} - today)")
        line("Support of the reporting team, data preparation and visualisation", 10, gap=1.1)

    line("Note", 13, True, 0.8)
    line("This CV is fictitious and was generated for an RPA university exercise.", 9)
    c.showPage()
    c.save()


def write_config(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Settings"
    ws.append(["Name", "Value", "Description"])
    for row in CONFIG:
        ws.append(list(row))
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E5F")
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 60
    ws.column_dimensions["C"].width = 55
    # Store every value as text so UiPath reads exactly what is shown
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.number_format = "@"
    wb.save(path)


def write_ats_data(path):
    seed = [
        dict(id=a["id"], name=a["name"], email=a["email"], appliedOn=a["applied"], source=a["source"],
             availableFrom=a["available"], salaryExpectation=a["salary"], cvFile=file_name(a),
             status="New", note="")
        for a in APPLICANTS
    ]
    path.write_text(
        "// GENERATED by scripts/generate_test_data.py - do not edit by hand.\n"
        "// All applicants are fictitious.\n"
        f"window.SEED_JOB = {json.dumps(JOB, indent=2)};\n"
        f"window.SEED_APPLICATIONS = {json.dumps(seed, indent=2)};\n",
        encoding="utf-8",
    )


def main():
    archive = DATA / "Archive" / "Applications"
    inbox = DATA / "Input" / "Applications"
    templates = DATA / "Templates"
    for folder in (archive, inbox, templates):
        if folder.exists() and folder != templates:
            shutil.rmtree(folder)
        folder.mkdir(parents=True, exist_ok=True)

    for a in APPLICANTS:
        write_cv(a, archive / file_name(a))
        shutil.copy2(archive / file_name(a), inbox / file_name(a))

    for name, text in TEMPLATES.items():
        (templates / name).write_text(text, encoding="utf-8")

    write_config(DATA / "Config.xlsx")
    write_ats_data(ROOT / "mock-ats" / "data.js")

    print(f"{len(APPLICANTS)} CVs, Config.xlsx, templates and mock-ats/data.js written.")
    print("\nExpected robot result:")
    for a in APPLICANTS:
        print(f"  {a['id']}  {a['name']:<15} -> {a['expected']}")


if __name__ == "__main__":
    main()
