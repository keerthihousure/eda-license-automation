"""
============================================================
EDA License Renewal Automation System
============================================================
Author      : Keerthi Housure Srinivas
Description : Automates daily EDA license expiry monitoring,
              stores data in SQLite, generates Excel reports,
              and sends Outlook email alerts to procurement team.

Tools Covered: Cadence, Synopsys, Siemens EDA (Mentor)
============================================================
"""

import os
import sqlite3
import pandas as pd
import logging
from datetime import datetime, date, timedelta
from pathlib import Path
import win32com.client as win32  # Outlook email automation

# ── Paths ──────────────────────────────────────────────────
BASE_DIR    = Path(__file__).resolve().parent
DATA_DIR    = BASE_DIR / "data"
DB_PATH     = BASE_DIR / "db" / "licenses.db"
SCHEMA_PATH = BASE_DIR / "db" / "schema.sql"
REPORTS_DIR = BASE_DIR / "reports"
LOGS_DIR    = BASE_DIR / "logs"

REPORTS_DIR.mkdir(exist_ok=True)
LOGS_DIR.mkdir(exist_ok=True)

# ── Logging ────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOGS_DIR / f"run_{datetime.today().strftime('%Y%m%d')}.log"),
        logging.StreamHandler()
    ]
)
log = logging.getLogger(__name__)

# ── Config ─────────────────────────────────────────────────
ALERT_THRESHOLDS = {
    "CRITICAL" : 7,    # expires within 7 days
    "WARNING"  : 30,   # expires within 30 days
    "INFO"     : 60,   # expires within 60 days
}

PROCUREMENT_EMAIL  = "procurement@infineon.com"
MANAGER_EMAIL      = "manager@infineon.com"
SENDER_NAME        = "Keerthi Srinivas - License Operations"


# ══════════════════════════════════════════════════════════
# 1. DATABASE SETUP
# ══════════════════════════════════════════════════════════

def init_db():
    """Initialize SQLite database from schema."""
    conn = sqlite3.connect(DB_PATH)
    with open(SCHEMA_PATH, "r") as f:
        conn.executescript(f.read())
    conn.commit()
    log.info("Database initialized.")
    return conn


# ══════════════════════════════════════════════════════════
# 2. LOAD CSV DUMP INTO DATABASE
# ══════════════════════════════════════════════════════════

def load_csv_to_db(conn, csv_path: Path):
    """Read license dump CSV and upsert into licenses table."""
    df = pd.read_csv(csv_path)
    df["expiry_date"] = pd.to_datetime(df["expiry_date"]).dt.date.astype(str)
    df["last_updated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    cursor = conn.cursor()
    inserted = 0
    updated = 0

    for _, row in df.iterrows():
        existing = cursor.execute(
            "SELECT license_id FROM licenses WHERE license_id = ?",
            (row["license_id"],)
        ).fetchone()

        if existing:
            cursor.execute("""
                UPDATE licenses SET
                    tool_name=?, vendor=?, feature=?, total_seats=?,
                    used_seats=?, assigned_user=?, assigned_team=?,
                    expiry_date=?, region=?, status=?, last_updated=?
                WHERE license_id=?
            """, (
                row["tool_name"], row["vendor"], row["feature"],
                row["total_seats"], row["used_seats"], row["assigned_user"],
                row["assigned_team"], row["expiry_date"], row["region"],
                row["status"], row["last_updated"], row["license_id"]
            ))
            updated += 1
        else:
            cursor.execute("""
                INSERT INTO licenses VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                row["license_id"], row["tool_name"], row["vendor"],
                row["feature"], row["total_seats"], row["used_seats"],
                row["assigned_user"], row["assigned_team"], row["expiry_date"],
                row["region"], row["status"], row["last_updated"]
            ))
            inserted += 1

    conn.commit()
    log.info(f"CSV loaded → {inserted} inserted, {updated} updated.")


# ══════════════════════════════════════════════════════════
# 3. QUERY EXPIRING LICENSES
# ══════════════════════════════════════════════════════════

def get_expiring_licenses(conn) -> pd.DataFrame:
    """Pull licenses expiring within 60 days and classify severity."""
    today = date.today()
    cutoff = today + timedelta(days=ALERT_THRESHOLDS["INFO"])

    df = pd.read_sql_query("""
        SELECT license_id, tool_name, vendor, feature,
               total_seats, used_seats, assigned_user,
               assigned_team, expiry_date, region, status
        FROM licenses
        WHERE expiry_date <= ?
        ORDER BY expiry_date ASC
    """, conn, params=(str(cutoff),))

    df["expiry_date"] = pd.to_datetime(df["expiry_date"]).dt.date
    df["days_to_expiry"] = (df["expiry_date"] - today).apply(lambda x: x.days)

    def classify(days):
        if days <= ALERT_THRESHOLDS["CRITICAL"]:
            return "🔴 CRITICAL"
        elif days <= ALERT_THRESHOLDS["WARNING"]:
            return "🟡 WARNING"
        else:
            return "🔵 INFO"

    df["alert_level"] = df["days_to_expiry"].apply(classify)
    df["utilization_%"] = (df["used_seats"] / df["total_seats"] * 100).round(1)

    log.info(f"Found {len(df)} licenses expiring within 60 days.")
    return df


# ══════════════════════════════════════════════════════════
# 4. GENERATE EXCEL REPORT
# ══════════════════════════════════════════════════════════

def generate_excel_report(df: pd.DataFrame) -> Path:
    """Generate color-coded Excel report for procurement team."""
    today_str = datetime.today().strftime("%Y-%m-%d")
    report_path = REPORTS_DIR / f"License_Expiry_Report_{today_str}.xlsx"

    with pd.ExcelWriter(report_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Expiring Licenses", index=False)

        wb = writer.book
        ws = writer.sheets["Expiring Licenses"]

        from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        # Header styling
        header_fill   = PatternFill("solid", fgColor="1F4E79")
        header_font   = Font(bold=True, color="FFFFFF", size=11)
        center_align  = Alignment(horizontal="center", vertical="center")
        thin_border   = Border(
            left=Side(style="thin"), right=Side(style="thin"),
            top=Side(style="thin"), bottom=Side(style="thin")
        )

        for col_num, col in enumerate(df.columns, 1):
            cell = ws.cell(row=1, column=col_num)
            cell.fill      = header_fill
            cell.font      = header_font
            cell.alignment = center_align
            cell.border    = thin_border

        # Row color by severity
        fill_map = {
            "🔴 CRITICAL" : PatternFill("solid", fgColor="FFCCCC"),
            "🟡 WARNING"  : PatternFill("solid", fgColor="FFF2CC"),
            "🔵 INFO"     : PatternFill("solid", fgColor="DDEEFF"),
        }
        alert_col = df.columns.get_loc("alert_level") + 1

        for row_num in range(2, len(df) + 2):
            alert_val = ws.cell(row=row_num, column=alert_col).value or ""
            fill = next((v for k, v in fill_map.items() if k in alert_val), None)
            if fill:
                for col_num in range(1, len(df.columns) + 1):
                    ws.cell(row=row_num, column=col_num).fill = fill
                    ws.cell(row=row_num, column=col_num).border = thin_border
                    ws.cell(row=row_num, column=col_num).alignment = center_align

        # Auto-fit columns
        for col_num, col in enumerate(df.columns, 1):
            max_len = max(
                len(str(col)),
                df.iloc[:, col_num - 1].astype(str).map(len).max()
            )
            ws.column_dimensions[get_column_letter(col_num)].width = min(max_len + 4, 40)

        # Summary sheet
        summary_data = {
            "Metric": [
                "Total Expiring (60 days)",
                "🔴 CRITICAL (≤7 days)",
                "🟡 WARNING (≤30 days)",
                "🔵 INFO (≤60 days)",
                "Report Generated"
            ],
            "Value": [
                len(df),
                len(df[df["alert_level"].str.contains("CRITICAL")]),
                len(df[df["alert_level"].str.contains("WARNING")]),
                len(df[df["alert_level"].str.contains("INFO")]),
                today_str
            ]
        }
        pd.DataFrame(summary_data).to_excel(
            writer, sheet_name="Summary", index=False
        )

    log.info(f"Excel report saved → {report_path}")
    return report_path


# ══════════════════════════════════════════════════════════
# 5. LOG ALERTS TO DATABASE
# ══════════════════════════════════════════════════════════

def log_alerts_to_db(conn, df: pd.DataFrame):
    """Record each alert in alert_log table."""
    cursor = conn.cursor()
    for _, row in df.iterrows():
        alert_type = row["alert_level"].split(" ")[-1]  # CRITICAL / WARNING / INFO
        cursor.execute("""
            INSERT INTO alert_log (license_id, alert_type, days_to_expiry, email_sent, recipients)
            VALUES (?, ?, ?, 0, ?)
        """, (row["license_id"], alert_type, int(row["days_to_expiry"]),
              f"{PROCUREMENT_EMAIL};{MANAGER_EMAIL}"))
    conn.commit()
    log.info(f"Logged {len(df)} alerts to database.")


# ══════════════════════════════════════════════════════════
# 6. SEND OUTLOOK EMAIL
# ══════════════════════════════════════════════════════════

def build_email_html(df: pd.DataFrame) -> str:
    """Build styled HTML email body."""
    today_str = datetime.today().strftime("%B %d, %Y")

    critical = df[df["alert_level"].str.contains("CRITICAL")]
    warning  = df[df["alert_level"].str.contains("WARNING")]
    info     = df[df["alert_level"].str.contains("INFO")]

    def rows_html(subset, bg):
        rows = ""
        for _, r in subset.iterrows():
            rows += f"""
            <tr style="background:{bg};">
                <td>{r['license_id']}</td>
                <td>{r['tool_name']}</td>
                <td>{r['vendor']}</td>
                <td>{r['assigned_team']}</td>
                <td>{r['region']}</td>
                <td><b>{r['expiry_date']}</b></td>
                <td><b style="color:red;">{r['days_to_expiry']} days</b></td>
                <td>{r['utilization_%']}%</td>
                <td>{r['alert_level']}</td>
            </tr>"""
        return rows

    all_rows = (
        rows_html(critical, "#FFCCCC") +
        rows_html(warning,  "#FFF2CC") +
        rows_html(info,     "#DDEEFF")
    )

    html = f"""
    <html><body style="font-family:Calibri,sans-serif; color:#333;">
    <h2 style="color:#1F4E79;">📋 EDA License Expiry Alert — {today_str}</h2>
    <p>Hi Team,</p>
    <p>This is your automated daily license expiry report for EDA tools
    (Cadence, Synopsys, Siemens EDA). Please review and initiate renewals
    for CRITICAL and WARNING items immediately.</p>

    <table style="border-collapse:collapse; width:100%; font-size:13px;">
        <tr style="background:#1F4E79; color:white;">
            <th style="padding:8px; border:1px solid #ccc;">License ID</th>
            <th style="padding:8px; border:1px solid #ccc;">Tool</th>
            <th style="padding:8px; border:1px solid #ccc;">Vendor</th>
            <th style="padding:8px; border:1px solid #ccc;">Team</th>
            <th style="padding:8px; border:1px solid #ccc;">Region</th>
            <th style="padding:8px; border:1px solid #ccc;">Expiry Date</th>
            <th style="padding:8px; border:1px solid #ccc;">Days Left</th>
            <th style="padding:8px; border:1px solid #ccc;">Utilization</th>
            <th style="padding:8px; border:1px solid #ccc;">Status</th>
        </tr>
        {all_rows}
    </table>

    <br>
    <table style="border-collapse:collapse; font-size:13px;">
        <tr><td style="padding:6px 12px; background:#FFCCCC; border:1px solid #ccc;">
            🔴 CRITICAL</td>
            <td style="padding:6px 12px; border:1px solid #ccc;">Expiring in ≤7 days — <b>Immediate renewal required</b></td></tr>
        <tr><td style="padding:6px 12px; background:#FFF2CC; border:1px solid #ccc;">
            🟡 WARNING</td>
            <td style="padding:6px 12px; border:1px solid #ccc;">Expiring in ≤30 days — <b>Renewal recommended this week</b></td></tr>
        <tr><td style="padding:6px 12px; background:#DDEEFF; border:1px solid #ccc;">
            🔵 INFO</td>
            <td style="padding:6px 12px; border:1px solid #ccc;">Expiring in ≤60 days — <b>Plan renewal next cycle</b></td></tr>
    </table>

    <br><p>Excel report is attached for procurement records.</p>
    <p style="color:#888; font-size:11px;">This is an automated message sent by the
    EDA License Automation System.<br>
    Contact: {SENDER_NAME}</p>
    </body></html>
    """
    return html


def send_outlook_email(df: pd.DataFrame, report_path: Path):
    """Send email via Outlook with HTML body and Excel attachment."""
    try:
        outlook = win32.Dispatch("Outlook.Application")
        mail    = outlook.CreateItem(0)

        critical_count = len(df[df["alert_level"].str.contains("CRITICAL")])
        warning_count  = len(df[df["alert_level"].str.contains("WARNING")])

        mail.To      = PROCUREMENT_EMAIL
        mail.CC      = MANAGER_EMAIL
        mail.Subject = (
            f"[LICENSE ALERT] {critical_count} CRITICAL | {warning_count} WARNING "
            f"— EDA License Expiry Report {datetime.today().strftime('%Y-%m-%d')}"
        )
        mail.HTMLBody    = build_email_html(df)
        mail.Attachments.Add(str(report_path.resolve()))
        mail.Send()

        log.info(f"Email sent to {PROCUREMENT_EMAIL} with {len(df)} license alerts.")

    except Exception as e:
        log.error(f"Failed to send email: {e}")
        raise


# ══════════════════════════════════════════════════════════
# 7. TERMINAL DASHBOARD
# ══════════════════════════════════════════════════════════

def print_dashboard(df: pd.DataFrame):
    """Print a clean summary dashboard to terminal."""
    today_str = datetime.today().strftime("%Y-%m-%d")
    print("\n" + "=" * 65)
    print(f"  EDA LICENSE EXPIRY DASHBOARD — {today_str}")
    print("=" * 65)

    critical = df[df["alert_level"].str.contains("CRITICAL")]
    warning  = df[df["alert_level"].str.contains("WARNING")]
    info     = df[df["alert_level"].str.contains("INFO")]

    print(f"  🔴 CRITICAL  (≤ 7 days)  : {len(critical):>3} licenses")
    print(f"  🟡 WARNING   (≤30 days)  : {len(warning):>3} licenses")
    print(f"  🔵 INFO      (≤60 days)  : {len(info):>3} licenses")
    print(f"  {'─'*55}")
    print(f"  {'TOTAL EXPIRING':<30}: {len(df):>3} licenses")
    print("=" * 65)

    if not critical.empty:
        print("\n  ⚠️  CRITICAL — Immediate Action Required:")
        for _, r in critical.iterrows():
            print(f"     • {r['tool_name']:<35} | {r['vendor']:<12} | "
                  f"Expires: {r['expiry_date']} ({r['days_to_expiry']} days)")

    if not warning.empty:
        print("\n  ⚡ WARNING — Renewal This Week:")
        for _, r in warning.iterrows():
            print(f"     • {r['tool_name']:<35} | {r['vendor']:<12} | "
                  f"Expires: {r['expiry_date']} ({r['days_to_expiry']} days)")

    print("\n" + "=" * 65 + "\n")


# ══════════════════════════════════════════════════════════
# 8. MAIN RUNNER
# ══════════════════════════════════════════════════════════

def main():
    log.info("=" * 50)
    log.info("EDA License Automation — Daily Run Started")
    log.info("=" * 50)

    # Step 1: Init DB
    conn = init_db()

    # Step 2: Load CSV dump into DB
    csv_file = DATA_DIR / "license_dump.csv"
    if csv_file.exists():
        load_csv_to_db(conn, csv_file)
    else:
        log.warning(f"CSV not found at {csv_file}. Using existing DB records.")

    # Step 3: Query expiring licenses
    df = get_expiring_licenses(conn)

    if df.empty:
        log.info("No licenses expiring within 60 days. No action needed.")
        conn.close()
        return

    # Step 4: Terminal dashboard
    print_dashboard(df)

    # Step 5: Generate Excel report
    report_path = generate_excel_report(df)

    # Step 6: Log alerts to DB
    log_alerts_to_db(conn, df)

    # Step 7: Send Outlook email
    send_outlook_email(df, report_path)

    conn.close()
    log.info("Daily run completed successfully.")


if __name__ == "__main__":
    main()
