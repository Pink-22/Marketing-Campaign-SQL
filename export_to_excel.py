"""
Marketing Campaign Data Export Script
Author: Pooja Honnavar
Description: Connects to MySQL marketing_db, runs segmentation queries,
             and exports results to Excel for stakeholder reporting.
"""

import mysql.connector
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import os

# ── Database Configuration ──────────────────────────────────────
DB_CONFIG = {
    'host': 'localhost',
    'user': 'root',
    'password': '',        # update with your password
    'database': 'marketing_db'
}

# ── Connect to DB ────────────────────────────────────────────────
def get_connection():
    return mysql.connector.connect(**DB_CONFIG)

# ── Run query and return DataFrame ──────────────────────────────
def run_query(query, conn):
    return pd.read_sql(query, conn)

# ── Queries ──────────────────────────────────────────────────────

QUERY_CONTACTABLE = """
SELECT c.customer_id, CONCAT(c.first_name,' ',c.last_name) AS full_name,
       c.email, c.segment, c.country, c.city,
       ls.engagement_score, ls.contactability
FROM customers c
JOIN lead_scores ls ON c.customer_id = ls.customer_id
WHERE c.is_subscribed = TRUE AND c.gdpr_consent = TRUE
  AND ls.contactability IN ('High','Medium')
ORDER BY ls.engagement_score DESC
"""

QUERY_CAMPAIGN_PERF = """
SELECT cam.campaign_name, cam.campaign_type, cam.target_segment,
       COUNT(cr.response_id) AS total_sent,
       SUM(cr.opened_at IS NOT NULL) AS opened,
       SUM(cr.clicked_at IS NOT NULL) AS clicked,
       SUM(cr.converted = 1) AS converted,
       ROUND(SUM(cr.opened_at IS NOT NULL)/COUNT(*)*100,2) AS open_rate_pct,
       ROUND(SUM(cr.converted=1)/COUNT(*)*100,2) AS conversion_rate_pct
FROM campaigns cam
JOIN campaign_responses cr ON cam.campaign_id = cr.campaign_id
GROUP BY cam.campaign_id
"""

QUERY_SEGMENT = """
SELECT country, segment,
       COUNT(*) AS total_customers,
       SUM(is_subscribed=1 AND gdpr_consent=1) AS contactable,
       ROUND(AVG(ls.engagement_score),1) AS avg_engagement
FROM customers c
LEFT JOIN lead_scores ls ON c.customer_id = ls.customer_id
GROUP BY country, segment
ORDER BY country
"""

QUERY_GDPR = """
SELECT customer_id, CONCAT(first_name,' ',last_name) AS name,
       email, is_subscribed, gdpr_consent,
       CASE
         WHEN is_subscribed=0 THEN 'Unsubscribed - Do Not Contact'
         WHEN gdpr_consent=0  THEN 'No GDPR Consent - Do Not Contact'
         ELSE 'Contactable'
       END AS contact_status
FROM customers
"""

# ── Excel Styling Helpers ────────────────────────────────────────
HEADER_FILL  = PatternFill("solid", fgColor="1A5276")
HEADER_FONT  = Font(color="FFFFFF", bold=True)
ALT_FILL     = PatternFill("solid", fgColor="EBF5FB")
BORDER_SIDE  = Side(style="thin", color="CCCCCC")
THIN_BORDER  = Border(left=BORDER_SIDE, right=BORDER_SIDE,
                      top=BORDER_SIDE, bottom=BORDER_SIDE)

def style_sheet(ws, df):
    """Apply professional styling to a worksheet."""
    # Header row
    for col_num, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=1, column=col_num, value=col_name.replace("_", " ").title())
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    # Data rows
    for row_num, row_data in enumerate(df.itertuples(index=False), 2):
        fill = ALT_FILL if row_num % 2 == 0 else PatternFill()
        for col_num, value in enumerate(row_data, 1):
            cell = ws.cell(row=row_num, column=col_num, value=value)
            cell.fill = fill
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="left")

    # Auto-fit columns
    for col in ws.columns:
        max_len = max((len(str(cell.value or "")) for cell in col), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 40)

# ── Main Export ──────────────────────────────────────────────────
def export_to_excel():
    conn = get_connection()
    wb = Workbook()
    wb.remove(wb.active)  # remove default sheet

    sheets = [
        ("Contactable Audience",  QUERY_CONTACTABLE),
        ("Campaign Performance",  QUERY_CAMPAIGN_PERF),
        ("Audience Segmentation", QUERY_SEGMENT),
        ("GDPR Compliance Check", QUERY_GDPR),
    ]

    for sheet_name, query in sheets:
        df = run_query(query, conn)
        ws = wb.create_sheet(title=sheet_name)
        style_sheet(ws, df)
        print(f"  ✓ {sheet_name}: {len(df)} rows exported")

    conn.close()

    timestamp = datetime.now().strftime("%Y%m%d_%H%M")
    filename = f"excel_output/campaign_data_export_{timestamp}.xlsx"
    os.makedirs("excel_output", exist_ok=True)
    wb.save(filename)
    print(f"\n✅ Export complete: {filename}")

if __name__ == "__main__":
    print("🚀 Starting Marketing Data Export...")
    export_to_excel()
