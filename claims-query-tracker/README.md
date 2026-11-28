# Claims Query Tracker & SLA Dashboard

A small support-desk tracker for a **health and motor insurance claims** process. It logs customer calls and emails, checks every ticket against an SLA, tracks follow-up call-backs, and reports on resolution time, SLA compliance and customer satisfaction (CSAT).

> **Note:** all data in this project is **simulated**. No real customer, policy or insurer data is used. The SLA targets are my own assumptions for a typical claims desk.

I built this to practise the day-to-day work of a claims support / data analyst role: record every query properly, diagnose it, solve it step by step, meet the SLA, follow up, and then look at the data to find out why customers keep calling.

![Excel dashboard](images/excel_dashboard.png)

## What's inside

| File | What it is |
|---|---|
| `Claims_Query_Tracker_SLA_Dashboard.xlsx` | The main deliverable. Open this first. |
| `data/case_log.csv` | 450 simulated cases (calls and emails) |
| `data/callbacks.csv` | 146 scheduled follow-up calls with outcome and feedback |
| `data/sla_targets.csv` | SLA hours per query category |
| `data/knowledge_base.csv` | 14 common claim issues with diagnosis questions and fix steps |
| `docs/insights_note.md` | One-page findings and recommendations |
| `docs/knowledge_base.md` | Readable version of the knowledge base |
| `generate_data.py` | Creates the simulated data (fixed random seed, so it is repeatable) |
| `build_workbook.py` | Builds the Excel file with live formulas |
| `analysis.py` | Re-checks the numbers in pandas, writes the insights note and charts |

## The workbook

| Sheet | Purpose |
|---|---|
| **About** | Purpose, sheet guide, assumptions |
| **Dashboard** | KPIs, category / channel / agent tables, daily and weekly trends, 5 charts |
| **Case_Log** | One row per query: ticket ID, date, time, channel, claim type, category, priority, agent, status, resolution time, CSAT, call-back flag, alternative option offered. Four formula columns add SLA target, SLA status (Met / Breached / Open), resolved date and week start |
| **SLA_Targets** | SLA hours by category. Change a number and everything recalculates |
| **Knowledge_Base** | Diagnosis questions, resolution steps, alternative option to offer, and when to escalate |
| **Callbacks** | Due date, status, outcome, customer feedback and an Overdue / Upcoming flag |

### How the SLA check works
Each category has a target (for example claim status = 4 hrs, missing documents = 24 hrs, rejected claim query = 48 hrs). In `Case_Log`:

```
SLA Status = IF resolution time is blank
                 -> Breached if time elapsed since logging > target, otherwise Open
             else
                 -> Met if resolution time <= target, otherwise Breached
```

SLA compliance % = Met / (Met + Breached). Open cases still inside their window are left out.

### Dashboard KPIs
Total cases, resolution rate, SLA compliance, average handling time, average CSAT, pending and overdue call-backs, cases resolved per day, top query categories, channel comparison, agent scorecard (with a simple Pulse score), and weekly SLA and CSAT trends.

The dashboard uses `COUNTIFS` / `AVERAGEIFS` rather than pivot tables, so it updates the moment you change the data, with no "Refresh All".

## Headline results (simulated data)

- 450 cases, 96.7% resolved, **SLA compliance 84.6%**, **CSAT 3.88 / 5**
- Document-related queries make up about **a third** of all volume
- Email SLA is about 7 points lower than calls, and CSAT is lower too
- A breached SLA drops CSAT by roughly **1.5 points**
- 25 call-backs pending, 15 of them overdue

Full write-up with recommendations: [`docs/insights_note.md`](docs/insights_note.md)

![Summary charts](images/dashboard_summary.png)

## Run it yourself

```bash
pip install -r requirements.txt
python generate_data.py      # creates the CSVs in /data
python build_workbook.py     # builds the Excel workbook
python analysis.py           # insights note + charts
```

Excel calculates the formulas when you open the workbook. The file in this repo already has the calculated values saved.

## Assumptions and limits
- Data is simulated. A fixed seed means you get the same data each time.
- SLA is measured in **calendar hours**, not business hours.
- The dashboard's "today" is fixed at 27-Nov-2026 (cell `Dashboard!B4`) so numbers stay put. Type `=TODAY()` there if you want it live.
- Only about 70% of resolved cases have a CSAT rating, like a real survey.
- The **Pulse score** is my own composite (50% SLA, 30% CSAT, 20% resolution rate) and the weights can be edited on the dashboard. It is not an industry standard.
- The 30% reduction in the insights note is a what-if scenario, not a measured result.

## Skills shown
Excel (formulas, `INDEX/MATCH`, `COUNTIFS`, `AVERAGEIFS`, conditional formatting, charts), Python (pandas, openpyxl, matplotlib), SLA and KPI design, claims process knowledge (health and motor), root-cause analysis, written insights.

## Licence
MIT
