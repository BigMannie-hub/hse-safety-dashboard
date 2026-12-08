"""
Generate a synthetic HSE (Health, Safety & Environment) dataset for the
HSE Safety Dashboard.

All records are invented. Site names, departments, contractors and
companies are fictional. The data follows patterns typical of an office /
facilities HSE programme so the dashboard has realistic trends to show.

Output: data/hse_synthetic_data.xlsx with five sheets
    Admin_metrics  - safety observations (unsafe acts, unsafe conditions, near misses)
    PTW_logs       - permits to work
    Incident_logs  - recorded incidents
    OSP_logs       - contractor permit (OSP) applications
    Tender_logs    - tenders with an HSE review step

Column names match the original prototype workbook, so the Power BI file
can be pointed at this file without rebuilding the visuals.

Run:  python scripts/generate_synthetic_data.py
"""

import random
from datetime import date, time, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

SEED = 2026
random.seed(SEED)

START = date(2026, 1, 5)   # first Monday of 2026
END = date(2026, 6, 26)    # end of H1 (last working Friday)

SITES = ["HQ Tower", "Annex Building", "Field Office", "Liaison Office"]
SITE_WEIGHTS = [0.50, 0.20, 0.18, 0.12]

DEPARTMENTS = ["Operations", "Facilities", "Procurement", "Legal", "Finance"]
DEPT_WEIGHTS = [0.32, 0.30, 0.16, 0.11, 0.11]

OBS_CATEGORIES = {
    # category: (weight, most likely severity)
    "PPE Violation": (0.22, "Unsafe Act"),
    "Housekeeping": (0.14, "Unsafe Condition"),
    "Slip/Trip Hazard": (0.12, "Unsafe Condition"),
    "Electrical": (0.10, "Unsafe Condition"),
    "Fire Safety": (0.09, "Unsafe Condition"),
    "Manual Handling": (0.08, "Unsafe Act"),
    "Working at Height": (0.07, "Unsafe Act"),
    "Vehicle Safety": (0.07, "Unsafe Act"),
    "Ergonomics": (0.06, "Unsafe Condition"),
    "Chemical Handling": (0.05, "Unsafe Act"),
}

PTW_TYPES = ["Hot Work", "Cold Work", "Working at Height", "Electrical Isolation",
             "Lifting", "Confined Space", "Excavation"]
PTW_WEIGHTS = [0.22, 0.26, 0.17, 0.14, 0.10, 0.06, 0.05]

CONTRACTORS = ["TechServe Ltd", "Facil-Fix", "CraneOps Services", "BuildRight Const.",
               "GroundWorks", "PowerGrid Sol.", "SkyHigh Maintenance"]

COMPANIES = ["Aquila Energy Services", "Bellwether Engineering", "Coral Logistics",
             "Deltaline Supplies", "Ember Fire Systems", "Fjord Marine",
             "Granite Civil Works", "Harbor Instruments", "Ivory Catering",
             "Jade Security", "Keystone Electrical", "Lumen IT Solutions"]

TENDER_TITLES = ["Valve Replacement", "Fire Alarm System Upgrade", "Generator Servicing",
                 "HVAC Maintenance", "Office Refurbishment", "Waste Management Services",
                 "First Aid Training", "CCTV Installation", "Lift Maintenance",
                 "Pest Control Services", "Water Treatment Plant Service",
                 "Emergency Lighting Upgrade", "Scaffolding Hire", "PPE Supply",
                 "Fuel Supply Contract", "Fire Extinguisher Servicing",
                 "Roof Repairs", "Electrical Panel Upgrade"]

INCIDENTS = [
    # (description, classification, weight)
    ("Staff member slipped on wet floor near pantry", "First Aid Case", 4),
    ("Minor cut from sharp edge of filing cabinet", "First Aid Case", 4),
    ("Contractor tripped over loose cable", "First Aid Case", 3),
    ("Object dropped from scaffold, no one hurt", "Near Miss", 4),
    ("Vehicle reversed close to pedestrian walkway", "Near Miss", 3),
    ("Burning smell from overloaded extension socket", "Near Miss", 3),
    ("Back strain while lifting boxes of files", "Medical Treatment Case", 2),
    ("Eye irritation after cleaning chemical splash", "Medical Treatment Case", 2),
    ("Minor fender bender in staff car park", "Property Damage", 2),
    ("Generator room door damaged by delivery trolley", "Property Damage", 1),
    ("Worker fell from ladder while changing light fitting", "LTI", 1),
]


def working_days(start, end):
    d = start
    while d <= end:
        if d.weekday() < 5:
            yield d
        d += timedelta(days=1)


DAYS = list(working_days(START, END))
# Observations are more frequent early in the week (inspection rounds) and on
# Friday afternoons (rushed close-out), which gives the heatmap a real pattern.
DAY_WEIGHTS = {0: 1.35, 1: 1.15, 2: 0.95, 3: 0.85, 4: 1.10}
HOURS = list(range(8, 18))
HOUR_WEIGHTS = [0.6, 1.0, 1.5, 1.4, 0.8, 0.7, 1.2, 1.3, 0.9, 0.4]


def pick_day():
    return random.choices(DAYS, weights=[DAY_WEIGHTS[d.weekday()] for d in DAYS])[0]


def pick_time(hours=HOURS, weights=HOUR_WEIGHTS):
    h = random.choices(hours, weights=weights)[0]
    return time(h, random.choice([0, 5, 10, 15, 20, 30, 40, 45, 50]))


def observations(n=420):
    cats = list(OBS_CATEGORIES)
    w = [OBS_CATEGORIES[c][0] for c in cats]
    rows = []
    for i in range(n):
        d = pick_day()
        cat = random.choices(cats, weights=w)[0]
        likely = OBS_CATEGORIES[cat][1]
        r = random.random()
        if r < 0.08:
            sev = "Near Miss"
        elif r < 0.85:
            sev = likely
        else:
            sev = "Unsafe Condition" if likely == "Unsafe Act" else "Unsafe Act"
        # Older observations are more likely to be closed.
        age = (END - d).days
        status = "Closed" if random.random() < min(0.92, 0.25 + age / 200) else "Open"
        rows.append([1001 + i, d, pick_time(), cat, sev,
                     random.choices(DEPARTMENTS, weights=DEPT_WEIGHTS)[0],
                     random.choices(SITES, weights=SITE_WEIGHTS)[0], status])
    rows.sort(key=lambda r: (r[1], r[2]))
    for i, r in enumerate(rows):
        r[0] = 1001 + i
    return rows


def permits(n=160):
    rows = []
    for _ in range(n):
        d = pick_day()
        t = random.choices(PTW_TYPES, weights=PTW_WEIGHTS)[0]
        status = "Closed" if (END - d).days > 7 or random.random() < 0.4 else "Active"
        rows.append([None, d, t, random.choices(SITES, weights=SITE_WEIGHTS)[0],
                     status, random.choice(CONTRACTORS)])
    rows.sort(key=lambda r: r[1])
    for i, r in enumerate(rows):
        r[0] = f"PTW-{2001 + i}"
    return rows


def incidents(n=24):
    rows = []
    w = [x[2] for x in INCIDENTS]
    lti_used = False
    for _ in range(n):
        desc, cls, _ = random.choices(INCIDENTS, weights=w)[0]
        if cls == "LTI":
            if lti_used:  # keep it to one LTI in six months
                desc, cls = "Object dropped from scaffold, no one hurt", "Near Miss"
            lti_used = True
        rows.append([None, pick_day(), desc, cls,
                     random.choices(SITES, weights=SITE_WEIGHTS)[0]])
    rows.sort(key=lambda r: r[1])
    for i, r in enumerate(rows):
        r[0] = f"INC-{i + 1:03d}"
    return rows


def osp_applications(n=90):
    rows = []
    for _ in range(n):
        d = pick_day()
        kind = random.choices(["Registration", "Revalidation"], weights=[0.6, 0.4])[0]
        status = "Completed" if (END - d).days > 14 or random.random() < 0.3 else "In progress"
        rows.append([None, d, random.choice(COMPANIES), kind, status])
    rows.sort(key=lambda r: r[1])
    for i, r in enumerate(rows):
        r[0] = f"OSP-{i + 1:03d}"
    return rows


def tenders(n=18):
    titles = random.sample(TENDER_TITLES, n)
    phases = ["Opportunity", "Technical Evaluation", "HSE Review", "Commercial Evaluation", "Awarded"]
    rows = []
    for i, title in enumerate(titles):
        d = random.choice(DAYS)
        progress = (END - d).days / (END - START).days
        phase = phases[min(4, int(progress * 5 + random.random()))]
        status = "Completed" if phase == "Awarded" else "In progress"
        value = random.choice(range(5_000, 250_001, 2_500))  # USD
        rows.append([None, d, title, random.choice(COMPANIES), phase, status, value])
    rows.sort(key=lambda r: r[1])
    for i, r in enumerate(rows):
        r[0] = f"TEN-{i + 1:03d}"
    return rows


SHEETS = {
    "Admin_metrics": (["Obs_ID", "Date", "Time", "Category", "Severity", "Department",
                       "Location", "Status"], observations),
    "PTW_logs": (["Permit_ID", "Date_Issued", "PTW_type", "Location", "Status",
                  "Contractor"], permits),
    "Incident_logs": (["Incident_ID", "Date", "Description", "Classification",
                       "Location"], incidents),
    # Header names (including the trailing spaces in "Status " and "Phase ")
    # are kept identical to the prototype so existing Power Query steps still work.
    "OSP_logs": (["OSP_ID", "Date Processed", "Applicant Name", "Application Type",
                  "Status "], osp_applications),
    "Tender_logs": (["Tender_ID", "Date", "Tender title", "Company", "Phase ", "Status",
                     "Value"], tenders),
}


def main():
    out = Path(__file__).resolve().parent.parent / "data" / "hse_synthetic_data.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="1F4E79")
    for name, (header, make) in SHEETS.items():
        ws = wb.create_sheet(name)
        ws.append(header)
        for c in ws[1]:
            c.font, c.fill = head_font, head_fill
        rows = make()
        for r in rows:
            ws.append(r)
        for col_idx, h in enumerate(header, start=1):
            letter = get_column_letter(col_idx)
            if h.startswith("Date"):
                for cell in ws[letter][1:]:
                    cell.number_format = "DD/MM/YYYY"
            elif h == "Time":
                for cell in ws[letter][1:]:
                    cell.number_format = "HH:MM"
            elif h == "Value":
                for cell in ws[letter][1:]:
                    cell.number_format = "#,##0"
            width = max(len(str(h)), *(len(str(r[col_idx - 1])) for r in rows)) + 2
            ws.column_dimensions[letter].width = min(width, 55)
        ws.freeze_panes = "A2"
        print(f"{name:14s} {len(rows):4d} rows")
    wb.save(out)
    print(f"Saved {out}")


if __name__ == "__main__":
    main()
