"""Generate one PDF service-charge reimbursement statement per provider,
covering billed procedures whose date of service (or payment date) falls
in a user-specified period. Run with: python provider_reports.py [db_path]
"""
import calendar
import csv
import os
import re
import sqlite3
import sys
from datetime import datetime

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
    "Patient (Name / DOB / Ins#)", "CPT", "DOS", "Claim ID", "Fee Schedule",
    "Total Allowed", "Paid by Insurance", "Coinsurance", "Deductible", "Copay", "Pat Resp",
    "Provider Fee", "Provider to Pay", "InfiniHealth Fee",
]

# Provider Totals.csv columns: same headers as COLUMNS from "Total Allowed"
# onward (CPT through Fee Schedule are dropped, Patient is replaced by Provider).
TOTALS_CSV_COLUMNS = ["Provider"] + COLUMNS[5:]
TOTALS_CSV_KEYS = [
    "allowed", "paid", "coinsurance", "deductible", "copay", "pat_resp",
    "provider_fee", "provider_to_pay", "fee",
]

DUNAEV_PROVIDER = "DUNAEV, EUGENE"
CHUSID_PROVIDER = "CHUSID, BORIS G"
CHUSID_FEE_SCHEDULE_SHEET = "Chusid fee schedule"

HEADER_BREAKS = {
    "Patient (Name / DOB / Ins#)": "Patient<br/>(Name / DOB / Ins#)",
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


def parse_period(text):
    text = text.strip()
    m = re.fullmatch(r"(\d{4})-(\d{2})", text)
    if m:
        year, month = int(m.group(1)), int(m.group(2))
        start = datetime(year, month, 1)
        end = datetime(year, month, calendar.monthrange(year, month)[1])
        return start, end
    parts = re.split(r"\s*(?:,|\bto\b)\s*", text)
    parts = [p for p in parts if p]
    if len(parts) == 2:
        start = datetime.strptime(parts[0].strip(), "%Y-%m-%d")
        end = datetime.strptime(parts[1].strip(), "%Y-%m-%d")
        return start, end
    raise ValueError(
        f"Could not parse period '{text}'. Use a calendar month (YYYY-MM) "
        "or a date range (YYYY-MM-DD to YYYY-MM-DD)."
    )


def parse_dos(value):
    if not value:
        return None
    try:
        return datetime.strptime(value.strip(), "%m/%d/%Y")
    except ValueError:
        return None


def safe_filename(name):
    return re.sub(r'[\\/:*?"<>|]', "_", name).strip()


def money(value):
    return f"${value:,.2f}"


def fetch_providers(con):
    cur = con.cursor()
    cur.execute(
        "SELECT DISTINCT bp.full_name FROM billing b "
        "JOIN ref_provider bp ON bp.provider_id = b.billing_provider_id "
        "ORDER BY bp.full_name"
    )
    return [row[0] for row in cur.fetchall()]


def fetch_rows(con, provider_name, start, end, date_field="date_of_service"):
    cur = con.cursor()
    cur.execute(
        "SELECT patient_name, patient_dob, participant_id, procedure_cpt, "
        "date_of_service, claim_id, payer_name, paid, coinsurance, "
        f"deductible, copay, pat_resp, {date_field} "
        "FROM billing_detail WHERE billing_provider = ?",
        (provider_name,),
    )
    rows = []
    for r in cur.fetchall():
        filter_date = parse_dos(r[-1])
        if filter_date is None or not (start <= filter_date <= end):
            continue
        rows.append(r[:-1])
    rows.sort(key=lambda r: parse_dos(r[4]))
    return rows


def build_table_data(rows, fee_schedule, chusid_fee_schedule, provider_name):
    data = [COLUMNS]
    totals = dict.fromkeys(
        ["paid", "coinsurance", "deductible", "copay", "pat_resp", "allowed",
         "fee", "provider_fee", "provider_to_pay"], 0.0
    )
    for (patient_name, dob, participant_id, cpt, dos, claim_id, _payer,
         paid, coinsurance, deductible, copay, pat_resp) in rows:
        paid = paid or 0.0
        coinsurance = coinsurance or 0.0
        deductible = deductible or 0.0
        copay = copay or 0.0
        pat_resp = pat_resp or 0.0
        allowed = paid + pat_resp
        fee, provider_fee = compute_fees(provider_name, allowed, paid, cpt, chusid_fee_schedule)
        provider_to_pay = allowed - pat_resp - fee
        scheduled_fee = fee_schedule.get((cpt or "").strip())
        scheduled_fee_cell = money(scheduled_fee) if scheduled_fee else "N/A"

        patient_cell = f"{patient_name or ''}\n{dob or ''}\n{participant_id or ''}"
        data.append([
            patient_cell, cpt or "", dos or "", claim_id or "",
            scheduled_fee_cell,
            money(allowed), money(paid), money(coinsurance), money(deductible),
            money(copay), money(pat_resp), money(provider_fee),
            money(provider_to_pay), money(fee),
        ])

        totals["paid"] += paid
        totals["coinsurance"] += coinsurance
        totals["deductible"] += deductible
        totals["copay"] += copay
        totals["pat_resp"] += pat_resp
        totals["allowed"] += allowed
        totals["fee"] += fee
        totals["provider_fee"] += provider_fee
        totals["provider_to_pay"] += provider_to_pay

    data.append([
        "TOTAL", "", "", "", "",
        money(totals["allowed"]), money(totals["paid"]), money(totals["coinsurance"]),
        money(totals["deductible"]), money(totals["copay"]),
        money(totals["pat_resp"]), money(totals["provider_fee"]),
        money(totals["provider_to_pay"]), money(totals["fee"]),
    ])
    return data, totals


def build_pdf(provider_name, period_label, rows, fee_schedule, chusid_fee_schedule, out_path):
    data, totals = build_table_data(rows, fee_schedule, chusid_fee_schedule, provider_name)
    styles = getSampleStyleSheet()

    header_style = styles["Normal"].clone("HeaderCell")
    header_style.fontName = "Helvetica-Bold"
    header_style.fontSize = 8
    header_style.leading = 9
    header_style.textColor = colors.white
    header_style.alignment = 1

    data[0] = [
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
        Paragraph(f"Provider: {provider_name}", styles["Normal"]),
        Paragraph(f"Reporting Period: {period_label}", styles["Normal"]),
        Spacer(1, 0.2 * inch),
    ]

    col_widths = [w * inch for w in (
        1.4, 0.45, 0.65, 0.75, 0.75,
        0.6833, 0.7333, 0.7133, 0.7133, 0.6333, 0.6833,
        0.7333, 0.7833, 0.7833,
    )]
    table = Table(data, colWidths=col_widths, repeatRows=1)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2b3a55")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#f0f0f0")]),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#d9d9d9")),
    ]
    table.setStyle(TableStyle(style))
    story.append(table)

    story.append(Spacer(1, 0.25 * inch))
    payout_to_provider = totals["paid"] - totals["fee"]
    summary_lines = [
        f"Total Allowed Amount: {money(totals['allowed'])}",
        f"Total InfiniHealth Fee: {money(totals['fee'])}",
        f"Total Insurance Reimbursements: {money(totals['paid'])}",
        f"Total Payout to Provider: {money(payout_to_provider)}",
    ]
    for line in summary_lines:
        story.append(Paragraph(line, styles["Normal"]))

    doc.build(story)
    return totals


def main():
    filter_choice = input(
        "Filter by: 1) Date of Service  2) Payment Date (default 1): "
    ).strip()
    if filter_choice == "2":
        date_field, date_field_label = "payment_date", "Payment Date"
    else:
        date_field, date_field_label = "date_of_service", "Date of Service"
    print(f"Filtering by: {date_field_label}")

    period_text = input(
        "Enter reporting period (calendar month as YYYY-MM, "
        "or date range as YYYY-MM-DD to YYYY-MM-DD): "
    )
    start, end = parse_period(period_text)
    period_label = (
        f"{start.strftime('%Y-%m-%d')} to {end.strftime('%Y-%m-%d')} "
        f"({date_field_label})"
    )

    date_tag = (
        f"{start.strftime('%Y-%m-%d')}_to_{end.strftime('%Y-%m-%d')}_"
        f"{'Payment' if date_field == 'payment_date' else 'DOS'}"
    )
    period_dir = os.path.join(OUTPUT_DIR, date_tag)
    os.makedirs(period_dir, exist_ok=True)
    fee_schedule = load_fee_schedule()
    chusid_fee_schedule = load_fee_schedule(sheet=CHUSID_FEE_SCHEDULE_SHEET)

    con = sqlite3.connect(DB_PATH)
    providers = fetch_providers(con)

    generated = 0
    provider_totals = []
    for provider_name in providers:
        rows = fetch_rows(con, provider_name, start, end, date_field)
        if not rows:
            continue
        out_path = os.path.join(period_dir, f"{safe_filename(provider_name)}.pdf")
        totals = build_pdf(
            provider_name, period_label, rows, fee_schedule, chusid_fee_schedule, out_path
        )
        provider_totals.append((provider_name, totals))
        generated += 1
        print(f"Generated: {out_path} ({len(rows)} line items)")

    con.close()

    totals_csv_path = os.path.join(period_dir, "Provider Totals.csv")
    with open(totals_csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(TOTALS_CSV_COLUMNS)
        for provider_name, totals in provider_totals:
            writer.writerow([provider_name] + [
                f"{totals[key]:.2f}" for key in TOTALS_CSV_KEYS
            ])
    print(f"Generated: {totals_csv_path}")

    print(f"Done. {generated} provider report(s) written to '{period_dir}'.")


if __name__ == "__main__":
    main()
