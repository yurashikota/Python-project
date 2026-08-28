import csv
import hashlib
import os
import sqlite3
import sys

DB_PATH  = sys.argv[1] if len(sys.argv) > 1 else "infinihealth.db"
CSV_PATH = sys.argv[2] if len(sys.argv) > 2 else "Raw CSV data.csv"

HEADER_SKIP_LINES = 3  # report title / practice name / date range rows above the real header


def to_float(value):
    value = (value or "").strip()
    if not value:
        return None
    try:
        return float(value)
    except ValueError:
        return None


def clean(value):
    value = (value or "").strip()
    return value or None


def get_or_create_id(cur, table, id_col, unique_col, unique_val):
    unique_val = clean(unique_val)
    if unique_val is None:
        return None
    cur.execute(f"SELECT {id_col} FROM {table} WHERE {unique_col} = ?", (unique_val,))
    row = cur.fetchone()
    if row:
        return row[0]
    cur.execute(f"INSERT INTO {table} ({unique_col}) VALUES (?)", (unique_val,))
    return cur.lastrowid


def get_or_create_patient(cur, name, dob, participant_id):
    name = clean(name)
    dob = clean(dob)
    if name is None:
        return None
    cur.execute(
        "SELECT patient_id FROM ref_patient WHERE patient_name = ? AND dob IS ?",
        (name, dob),
    )
    row = cur.fetchone()
    if row:
        return row[0]
    cur.execute(
        "INSERT INTO ref_patient (patient_name, dob, participant_id) VALUES (?, ?, ?)",
        (name, dob, clean(participant_id)),
    )
    return cur.lastrowid


def load(db_path, csv_path):
    con = sqlite3.connect(db_path)
    con.execute("PRAGMA foreign_keys = ON")
    cur = con.cursor()

    source_file = os.path.basename(csv_path)

    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        for _ in range(HEADER_SKIP_LINES):
            next(f)
        reader = csv.DictReader(f)

        inserted = 0
        for row_num, row in enumerate(reader, start=1):
            patient_id = get_or_create_patient(
                cur, row.get("Patient"), row.get("DoB"), row.get("Insurance ID")
            )
            billing_provider_id = get_or_create_id(
                cur, "ref_provider", "provider_id", "full_name", row.get("Doctor")
            )
            referring_provider = get_or_create_id(
                cur, "ref_provider", "provider_id", "full_name", row.get("Referring")
            )
            payer_id = get_or_create_id(
                cur, "ref_payer", "payer_id", "payer_name", row.get("Insurance")
            )
            location_id = get_or_create_id(
                cur, "ref_location", "location_id", "location_name", row.get("Facility")
            )
            procedure_id = get_or_create_id(
                cur, "ref_procedurecpt", "procedure_id", "procedure_cpt", row.get("Procedure")
            )

            coinsurance = to_float(row.get("Coinsu"))
            deductible = to_float(row.get("Deductible"))
            copay = to_float(row.get("Copay"))
            pat_resp = sum(v or 0 for v in (coinsurance, deductible, copay))

            row_hash = hashlib.sha256(
                (source_file + "|" + str(row_num) + "|" +
                 "|".join((row.get(k) or "").strip() for k in reader.fieldnames)).encode("utf-8")
            ).hexdigest()

            cur.execute(
                """
                INSERT OR IGNORE INTO billing (
                    source_file, claim_id, patient_id, billing_provider_id,
                    referring_provider, payer_id, location_id, procedure_id,
                    diagnosis_id, status, claim_type, date_of_service, claim_date,
                    payment_date, charge, paid, coinsurance, deductible, copay, pat_resp,
                    row_hash
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    source_file,
                    clean(row.get("Claim Id")),
                    patient_id,
                    billing_provider_id,
                    referring_provider,
                    payer_id,
                    location_id,
                    procedure_id,
                    None,
                    clean(row.get("Status")),
                    clean(row.get("Type")),
                    clean(row.get("DOS")),
                    clean(row.get("Sent Date")),
                    clean(row.get("Check Date")),
                    to_float(row.get("Charge")),
                    to_float(row.get("Claim Paid")),
                    coinsurance,
                    deductible,
                    copay,
                    pat_resp,
                    row_hash,
                ),
            )
            inserted += cur.rowcount

    con.commit()
    cur.execute("SELECT COUNT(*) FROM billing")
    total = cur.fetchone()[0]
    con.close()

    print(f"Loaded from: {csv_path}")
    print(f"Rows inserted this run: {inserted}")
    print(f"Total rows in billing table: {total}")


if __name__ == "__main__":
    load(DB_PATH, CSV_PATH)
