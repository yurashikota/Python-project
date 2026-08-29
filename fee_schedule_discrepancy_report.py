"""Generate a single PDF and CSV report, line by line per CPT code, listing
insurance-paid amounts against fee-schedule prices across the entire
database (all providers, all payers, all dates), so discrepancies between
the two can be reviewed. Run with: python fee_schedule_discrepancy_report.py [db_path]
"""
import csv
import os
import sqlite3
import sys

from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet

DB_PATH = sys.argv[1] if len(sys.argv) > 1 else "infinihealth.db"
FEE_SCHEDULE_PATH = "Fee schedule.xlsx"
OUTPUT_DIR = "Provider reports"
ENTITY_NAME = "Infinihealth Medical Group Ltd."
REPORT_TITLE = "Service Charge Reimbursement Statement"
FEE_RATE = 0.18

COLUMNS = [
    "Payer", "Provider", "Patient (Name / DOB / Ins#)", "CPT", "DOS", "Claim ID",
    "Fee Schedule", "Total Allowed", "Paid by Insurance", "Pat Resp",
]

HEADER_BREAKS = {
    "Patient (Name / DOB / Ins#)": "Patient<br/>(Name / DOB / Ins#)",
    "Claim ID": "Claim<br/>ID",
    "Fee Schedule": "Fee<br/>Schedule",
    "Total Allowed": "Total<br/>Allowed",
    "Paid by Insurance": "Paid by<br/>Insurance",
    "Pat Resp": "Pat<br/>Resp",
}


def load_fee_schedule(path=FEE_SCHEDULE_PATH, sheet=0):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    ws = wb.worksheets[sheet] if isinstance(sheet, int) else wb[sheet]
    schedule = {}
    for cpt, fee in ws.iter_rows(min_row=2, values_only=True):
        if cpt is None:
            continue
        code = str(cpt).strip()
        fee = float(fee) if fee else 0.0
        if fee and not schedule.get(code):
            schedule[code] = fee
        elif code not in schedule:
            schedule[code] = fee
    return schedule


def money(value):
    return f"${value:,.2f}"


def fetch_rows(con):
    cur = con.cursor()
    cur.execute(
        "SELECT payer_name, billing_provider, patient_name, patient_dob, "
        "participant_id, procedure_cpt, date_of_service, claim_id, "
        "paid, pat_resp "
        "FROM billing_detail WHERE COALESCE(paid, 0) <> 0 "
        "ORDER BY payer_name, billing_provider, date_of_service"
    )
    return cur.fetchall()


DISCREPANCY_SLACK = 0.01  # ignore gaps within 1% of the total allowed amount


def build_table_data(rows, fee_schedule):
    data = [COLUMNS]
    for (payer_name, provider_name, patient_name, dob, participant_id,
         cpt, dos, claim_id, paid, pat_resp) in rows:
        paid = paid or 0.0
        pat_resp = pat_resp or 0.0
        allowed = paid + pat_resp
        scheduled_fee = fee_schedule.get((cpt or "").strip())

        if scheduled_fee is None:
            continue  # no fee schedule entry for this CPT, nothing to compare
        if abs(allowed - scheduled_fee) <= DISCREPANCY_SLACK * allowed:
            continue  # within 1% tolerance, not a real discrepancy

        patient_cell = f"{patient_name or ''}\n{dob or ''}\n{participant_id or ''}"
        data.append([
            payer_name or "", provider_name or "", patient_cell, cpt or "",
            dos or "", claim_id or "", money(scheduled_fee),
            money(allowed), money(paid), money(pat_resp),
        ])
    return data


def build_pdf(data, period_label, out_path):
    styles = getSampleStyleSheet()

    header_style = styles["Normal"].clone("HeaderCell")
    header_style.fontName = "Helvetica-Bold"
    header_style.fontSize = 8
    header_style.leading = 9
    header_style.textColor = colors.white
    header_style.alignment = 1

    header_row = [
        Paragraph(HEADER_BREAKS.get(col, col), header_style) for col in data[0]
    ]

    doc = SimpleDocTemplate(
        out_path, pagesize=landscape(letter),
        leftMargin=0.3 * inch, rightMargin=0.3 * inch,
        topMargin=0.5 * inch, bottomMargin=0.5 * inch,
    )

    story = [
        Paragraph(ENTITY_NAME, styles["Title"]),
        Paragraph(REPORT_TITLE, styles["Heading2"]),
        Paragraph("Report: Insurance Paid vs. Fee Schedule Discrepancies", styles["Normal"]),
        Paragraph(f"Reporting Period: {period_label}", styles["Normal"]),
        Spacer(1, 0.2 * inch),
    ]

    col_widths = [w * inch for w in (
        1.1, 1.2, 1.6, 0.45, 0.7, 0.75,
        0.7, 0.8, 0.8, 0.9,
    )]
    table = Table([header_row] + data[1:], colWidths=col_widths, repeatRows=1)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2b3a55")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f0f0f0")]),
    ]
    table.setStyle(TableStyle(style))
    story.append(table)

    doc.build(story)


def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    fee_schedule = load_fee_schedule()

    con = sqlite3.connect(DB_PATH)
    rows = fetch_rows(con)
    con.close()

    data = build_table_data(rows, fee_schedule)
    period_label = "Entire database"

    pdf_path = os.path.join(OUTPUT_DIR, "Fee Schedule Discrepancies.pdf")
    build_pdf(data, period_label, pdf_path)
    print(f"Generated: {pdf_path} ({len(data) - 1} line items)")

    csv_path = os.path.join(OUTPUT_DIR, "Fee Schedule Discrepancies.csv")
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerows(data)
    print(f"Generated: {csv_path}")


if __name__ == "__main__":
    main()
