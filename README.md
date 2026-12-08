# HSE Safety Dashboard (Power BI)

A Power BI dashboard that turns routine Health, Safety & Environment (HSE) records into
a one-page view for managers: what is going wrong, where, and when.

I built the first version during my SIWES internship in the HSE unit of an oil and gas
organisation in Lagos, Nigeria. The unit reported safety figures as static weekly
counts, typed up by hand. I proposed and prototyped a dashboard that keeps those
headline figures but adds the trends and breakdowns needed to act before incidents happen.

> **All data in this repository is synthetic.** Sites, departments, contractors and
> companies are fictional. No real records from the organisation were used or published.

![Dashboard overview](dashboard/screenshots/overview.png)

## The problem

The existing weekly report showed totals such as unsafe acts, near misses, permits
issued and outstanding actions. It answered *how many*, but not:

- Which unsafe behaviours keep coming back, and at which site?
- On which days and at what times do observations cluster?
- Where is high-risk work (hot work, lifting, confined space) concentrated?
- Is each department reaching its observation target?

Preparing the report also took staff time every week that could have gone to field
inspections.

## What the dashboard shows

| Section | Visual | Question it answers |
|---|---|---|
| KPI cards | Fatalities, LTIs, outstanding actions, active tenders, OSP applications, total observations | What is the safety status at a glance? |
| Observations by category | Bar chart, by site | What should the next safety briefing focus on? |
| When observations happen | Day × hour heatmap | Do supervision rounds match the busy periods? |
| Observations vs target | Column chart by department | Which departments are under-reporting? |
| Permit to Work overview | Bar chart by permit type and site | Where is high-risk work concentrated? |
| Observation gauge | Gauge against total target | Are we on track overall? |

The original hand-drawn layout is in [`docs/dashboard_sketch.jpeg`](docs/dashboard_sketch.jpeg).

## Key findings (synthetic data, January–June 2026)

- **PPE violations lead by a wide margin:** 93 of 420 observations (22%), followed by housekeeping (64) and slip/trip hazards (50). That makes PPE the obvious topic for the next round of safety briefings.
- **Monday mornings are the hotspot:** 23 observations at 10:00 on Mondays, the highest cell on the heatmap. Activity drops at 13:00 every day (lunch), then rises again from 14:00 to 15:00. Supervision rounds should cover Monday mid-morning and early afternoon.
- **One in three actions is still open:** 141 of 420 observations (34%) have not been closed out.
- **Cold work and hot work make up almost half of all permits:** 75 of 160. HQ Tower issues the most permits, and confined-space work sits mainly at the Liaison Office.
- **Reporting is uneven across departments:** Operations (152) and Facilities (117) are well above the target of 85, while Procurement (70), Finance (44) and Legal (37) fall short. Low numbers in office departments usually mean under-reporting, not fewer hazards.
- **Overall, 420 observations were logged against a plan of 600** for the period (70%).

## Data issues I found and fixed

While rebuilding the dashboard I found problems in the prototype data. They are
common in hand-kept HSE logs, so I documented them:

| Issue | Effect on the dashboard | Fix |
|---|---|---|
| Dates stored as a mix of text (`15/01/2026`) and real dates | Excel read some day-first dates as month-first (6 January became 1 June), which distorted the weekday/hour heatmap | All dates stored as proper date values in day/month/year format |
| Times stored as a mix of time and date-time values | Hour column inconsistent | All times stored as time values |
| Typo in status (`Closere`) | Some closed actions counted as neither open nor closed | Status limited to `Open` / `Closed` |
| Repeated header text (`OSP_ID`) inside the ID column | Duplicate and invalid IDs | Unique sequential IDs |
| Incident and tender logs almost empty | LTI and tender cards could not be tested | Logs filled with realistic synthetic records |
| Dates converted to text, then back to date with a Nigerian locale in Power Query | All 90 OSP rows failed to load | Date column typed directly as a date |
| "Last 7 days" relative date filters on cards and on the page | KPI cards showed blank or 0 for any historical period | Filters removed, so the report covers the full period |
| Heatmap traffic-light thresholds set for a handful of records (0–2 amber, 2–5 red) | With a full dataset every busy hour turned red, so there was no visible pattern | Thresholds reset to the new data: green under 8, amber 8–11, red 12 and over |

## Repository structure

```
hse-safety-dashboard/
├── README.md
├── data/
│   └── hse_synthetic_data.xlsx         # synthetic dataset (5 sheets)
├── scripts/
│   └── generate_synthetic_data.py      # rebuilds the dataset (fixed random seed)
├── dashboard/
│   ├── hse_dashboard.pbix              # Power BI file
│   ├── hse_dashboard.pdf               # PDF export for people without Power BI
│   └── screenshots/
└── docs/
    └── dashboard_sketch.jpeg           # first paper sketch of the layout
```

## Data dictionary

| Sheet | Rows | Columns |
|---|---|---|
| `Admin_metrics` | 420 safety observations | Obs_ID, Date, Time, Category, Severity (Unsafe Act / Unsafe Condition / Near Miss), Department, Location, Status |
| `PTW_logs` | 160 permits to work | Permit_ID, Date_Issued, PTW_type, Location, Status, Contractor |
| `Incident_logs` | 24 incidents | Incident_ID, Date, Description, Classification (LTI, First Aid, Medical Treatment, Near Miss, Property Damage), Location |
| `OSP_logs` | 90 contractor permit applications | OSP_ID, Date Processed, Applicant Name, Application Type, Status |
| `Tender_logs` | 18 tenders | Tender_ID, Date, Tender title, Company, Phase, Status, Value (USD) |

## How to use it

1. Download or clone this repository.
2. Open `dashboard/hse_dashboard.pbix` in Power BI Desktop (free, Windows).
3. If Power BI cannot find the data, go to **Transform data → Data source settings → Change source** and select `data/hse_synthetic_data.xlsx`, then **Refresh**.

No Power BI? Open `dashboard/hse_dashboard.pdf`.

To regenerate the dataset (Python 3 with `openpyxl`):

```bash
pip install openpyxl
python scripts/generate_synthetic_data.py
```

## How this would work in production

The internship proposal set out three phases:

1. **Data connection:** replace manual entry with read-only connections to the permit-to-work portal and the safety-observation app.
2. **Automated transformation:** clean and standardise data in Power Query once, so every refresh needs no manual work.
3. **Validation and deployment:** run the dashboard alongside the manual report for a week, then publish to Power BI Service, with an SOP and a handover session for HSE staff.

## Tools

Power BI Desktop (Power Query, DAX), Excel, Python (openpyxl), Git and GitHub, Claude (debugging and dummy data generation)

## Author

**Emmanuel Udomiaye Obeto**: Environmental health data scientist, BSc Environmental Health Sciences, University of Ibadan.
<!-- TODO: add your LinkedIn URL and ORCID iD -->
