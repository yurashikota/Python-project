"""Generate a single PDF and CSV report listing every billing line across
the entire database (all providers, all dates) where the insurance-paid
amount is zero. Run with: python zero_paid_claims_report.py [db_path]
"""
import csv
import os
import sqlite3
import sys
from datetime import date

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

ZERO_PAID_COLUMNS = [
    "Provider", "Payer", "DOS", "Claim ID", "Fee Schedule",
    "Total Allowed", "Paid by Insurance", "Coinsurance", "Deductible", "Copay", "Pat Resp",
    "Provider Fee", "Provider to Pay", "InfiniHealth Fee",
]

DUNAEV_PROVIDER = "DUNAEV, EUGENE"
CHUSID_PROVIDER = "CHUSID, BORIS G"
CHUSID_FEE_SCHEDULE_SHEET = "Chusid fee schedule"

HEADER_BREAKS = {
    "Provider": "Provider",
    "Claim ID": "Claim<br/>ID",
    "Fee Schedule": "Fee<br/>Schedule",
    "Total Allowed": "Total<br/>Allowed",
    "Paid by Insurance": "Paid by<br/>Insurance",
    "Coinsurance": "Coin-<br/>surance",
    "Deductible": "Deduct-<br/>ible",
    "Pat Resp": "Pat<br/>Resp",
    "Provider Fee": "Provider<br/>Fee",
    "Provider to Pay": "Provider<br/>to Pay",
    "InfiniHealth Fee": "InfiniHealth<br/>Fee",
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


def compute_fees(provider_name, allowed, paid, cpt, chusid_fee_schedule):
    """Returns (infinihealth_fee, provider_fee) for one claim line.

    Default: infinihealth_fee = 18% of total allowed amount.
    Dunaev: infinihealth_fee = 18% of the insurance-paid amount instead.
    Chusid: provider_fee comes from his own fee schedule by CPT; the
    remainder of the allowed amount goes to InfiniHealth. Falls back to
    the default logic for any CPT missing from his schedule.
    """
    if provider_name == DUNAEV_PROVIDER:
        fee = round(paid * FEE_RATE, 2)
        return fee, allowed - fee

    if provider_name == CHUSID_PROVIDER:
        provider_fee = chusid_fee_schedule.get((cpt or "").strip())
        if provider_fee is not None:
            return allowed - provider_fee, provider_fee
        fee = round(allowed * FEE_RATE, 2)
        return fee, allowed - fee

    fee = round(allowed * FEE_RATE, 2)
    return fee, allowed - fee


def money(value):
    return f"${value:,.2f}"


def fetch_zero_paid_rows(con):
    cur = con.cursor()
    cur.execute(
        "SELECT billing_provider, payer_name, procedure_cpt, date_of_service, claim_id, "
        "paid, coinsurance, deductible, copay, pat_resp "
        "FROM billing_detail WHERE COALESCE(paid, 0) = 0"
    )
    return cur.fetchall()


def build_zero_paid_table_data(rows, fee_schedule, chusid_fee_schedule):
    # Group constituent CPT lines together by claim ID, summing their amounts
    # into a single line per claim. Rows without a claim ID stay ungrouped.
    groups = {}
    for i, (provider_name, payer_name, cpt, dos, claim_id,
            paid, coinsurance, deductible, copay, pat_resp) in enumerate(rows):
        paid = paid or 0.0
        coinsurance = coinsurance or 0.0
        deductible = deductible or 0.0
        copay = copay or 0.0
        pat_resp = pat_resp or 0.0
        allowed = paid + pat_resp
        fee, provider_fee = compute_fees(provider_name, allowed, paid, cpt, chusid_fee_schedule)
        provider_to_pay = allowed - pat_resp - fee
        scheduled_fee = fee_schedule.get((cpt or "").strip()) or 0.0

        key = claim_id or f"__row_{i}"
        group = groups.setdefault(key, {
            "provider": provider_name, "payer": payer_name, "dos": dos,
            "claim_id": claim_id or "", "paid": 0.0, "coinsurance": 0.0,
            "deductible": 0.0, "copay": 0.0, "pat_resp": 0.0, "allowed": 0.0,
            "fee": 0.0, "provider_fee": 0.0, "provider_to_pay": 0.0, "scheduled_fee": 0.0,
        })
        group["paid"] += paid
        group["coinsurance"] += coinsurance
        group["deductible"] += deductible
        group["copay"] += copay
        group["pat_resp"] += pat_resp
        group["allowed"] += allowed
        group["fee"] += fee
        group["provider_fee"] += provider_fee
        group["provider_to_pay"] += provider_to_pay
        group["scheduled_fee"] += scheduled_fee

    ordered = sorted(groups.values(), key=lambda g: (g["payer"] or "", g["provider"] or ""))

    data = [ZERO_PAID_COLUMNS]
    totals = dict.fromkeys(
        ["paid", "coinsurance", "deductible", "copay", "pat_resp", "allowed",
         "fee", "provider_fee", "provider_to_pay"], 0.0
    )
    for g in ordered:
        data.append([
            (g["provider"] or "")[:14], (g["payer"] or "")[:14], g["dos"] or "", g["claim_id"],
            money(g["scheduled_fee"]) if g["scheduled_fee"] else "N/A",
            money(g["allowed"]), money(g["paid"]), money(g["coinsurance"]), money(g["deductible"]),
            money(g["copay"]), money(g["pat_resp"]), money(g["provider_fee"]),
            money(g["provider_to_pay"]), money(g["fee"]),
        ])
        for key in totals:
            totals[key] += g[key]

    return data, totals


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
        Paragraph("Report: Zero Insurance Payment Claims", styles["Normal"]),
        Paragraph(f"Reporting Period: {period_label}", styles["Normal"]),
        Spacer(1, 0.2 * inch),
    ]

    col_widths = [w * inch for w in (
        1.2, 1.1, 0.65, 0.75, 0.68,
        0.6233, 0.6933, 0.6733, 0.6733, 0.5533, 0.6433,
        0.6933, 0.7433, 0.7833,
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
    chusid_fee_schedule = load_fee_schedule(sheet=CHUSID_FEE_SCHEDULE_SHEET)

    con = sqlite3.connect(DB_PATH)
    rows = fetch_zero_paid_rows(con)
    con.close()

    data, _totals = build_zero_paid_table_data(rows, fee_schedule, chusid_fee_schedule)
    period_label = f"Entire database (as of {date.today().strftime('%Y-%m-%d')})"

    pdf_path = os.path.join(OUTPUT_DIR, "Zero Paid Claims.pdf")
    build_pdf(data, period_label, pdf_path)
    print(f"Generated: {pdf_path} ({len(rows)} line items)")

    csv_path = os.path.join(OUTPUT_DIR, "Zero Paid Claims.csv")
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerows(data)
    print(f"Generated: {csv_path}")


if __name__ == "__main__":
    main()
