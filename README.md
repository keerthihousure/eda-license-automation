# EDA License Renewal Automation System

Automated daily monitoring, alerting, and reporting system for EDA tool software licenses (Cadence, Synopsys, Siemens EDA / Mentor). Built to replace a manual daily process of checking license heatmaps, logging expiry data into Excel, and sending emails by hand.

---

## The Problem It Solves

Previously, the license operations workflow looked like this:

- Manually check license heatmaps every morning
- Identify which Cadence, Synopsys, or Mentor licenses were expiring
- Manually populate an Excel sheet with expiry details
- Send a daily email to the procurement team so they could initiate renewals
- Repeat every single day

This was time-consuming, error-prone, and dependent on one person showing up every morning. A missed day meant delayed renewals, tool outages for engineers, and avoidable disruption.

---

## What This System Does

Runs once daily (via Windows Task Scheduler or cron) and automatically handles the full workflow end to end:

1. Reads the latest license dump from CSV (exported from EDA license servers)
2. Loads and upserts all records into a local SQLite database
3. Queries licenses expiring within 60 days and classifies each by severity
4. Prints a live terminal dashboard showing counts and critical items
5. Generates a color-coded Excel report for procurement records
6. Logs all alerts to the database for audit tracking
7. Sends a formatted HTML email via Outlook with the report attached

---

## Alert Levels

| Level | Threshold | Action |
|-------|-----------|--------|
| 🔴 CRITICAL | ≤ 7 days | Immediate renewal required |
| 🟡 WARNING | ≤ 30 days | Renewal recommended this week |
| 🔵 INFO | ≤ 60 days | Plan renewal next cycle |

---

## Project Structure

```
eda-license-automation/
├── license_automation.py     # Main automation script
├── requirements.txt          # Python dependencies
├── data/
│   └── license_dump.csv      # Daily license export (input)
├── db/
│   ├── schema.sql            # SQLite schema definition
│   └── licenses.db           # Auto-generated database
├── reports/
│   └── License_Expiry_Report_YYYY-MM-DD.xlsx
└── logs/
    └── run_YYYYMMDD.log
```

---

## Setup & Usage

**1. Clone the repo**
```bash
git clone https://github.com/srinivaskeerthi/eda-license-automation.git
cd eda-license-automation
```

**2. Install dependencies**
```bash
pip install -r requirements.txt
```

**3. Update config in `license_automation.py`**
```python
PROCUREMENT_EMAIL = "procurement@yourcompany.com"
MANAGER_EMAIL     = "manager@yourcompany.com"
```

**4. Add your daily license dump**

Place your exported CSV in `data/license_dump.csv`. The file must include these columns:
```
license_id, tool_name, vendor, feature, total_seats, used_seats,
assigned_user, assigned_team, expiry_date, region, status
```

**5. Run manually**
```bash
python license_automation.py
```

**6. Schedule daily runs (Windows)**
```
Task Scheduler → New Task → Action: python license_automation.py
Trigger: Daily at 8:00 AM
```

---

## Database Schema

Three tables track the full lifecycle:

- **licenses** — Master record of all EDA tool licenses with seat counts, expiry dates, and assignment info
- **alert_log** — History of every alert generated, with severity, days to expiry, and email status
- **procurement_actions** — Log of renewal requests, completions, and decommissions for audit readiness

---

## Sample Terminal Output

```
=================================================================
  EDA LICENSE EXPIRY DASHBOARD — 2024-02-01
=================================================================
  🔴 CRITICAL  (≤ 7 days)  :   3 licenses
  🟡 WARNING   (≤30 days)  :   5 licenses
  🔵 INFO      (≤60 days)  :   2 licenses
  ─────────────────────────────────────────────────────────────
  TOTAL EXPIRING            :  10 licenses
=================================================================

  ⚠️  CRITICAL — Immediate Action Required:
     • Cadence Encounter                    | Cadence      | Expires: 2024-02-07 (6 days)
     • Cadence JasperGold                   | Cadence      | Expires: 2024-02-05 (4 days)
     • Synopsys Design Compiler             | Synopsys     | Expires: 2024-02-08 (7 days)
=================================================================
```

---

## Impact

Replacing this manual process with automation delivered:

- Eliminated daily manual effort (~45 mins/day) spent checking heatmaps and composing emails
- Reduced manual processing time per renewal cycle by ~20–25%
- Ensured ~90%+ on-time renewal completion across all cycles
- Created an audit-ready database log of all alerts and procurement actions
- Removed single-person dependency from a business-critical daily workflow

---

## Tech Stack

| Layer | Technology |
|-------|------------|
| Language | Python 3.10+ |
| Database | SQLite (via sqlite3) |
| Data Processing | pandas |
| Excel Reports | openpyxl |
| Email | Outlook via pywin32 (win32com) |
| Scheduling | Windows Task Scheduler |

---

## Author

**Keerthi Housure Srinivas**
Senior Data Analyst | Business Intelligence | SQL & Power BI
[LinkedIn](https://www.linkedin.com/in/srinivaskeerthi) | Chicago, IL
