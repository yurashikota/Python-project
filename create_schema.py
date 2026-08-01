import sqlite3
import sys

DB_PATH = sys.argv[1] if len(sys.argv) > 1 else "infinihealth.db"

SCHEMA = """
PRAGMA journal_mode = WAL;
PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS ref_provider (
    provider_id      INTEGER PRIMARY KEY AUTOINCREMENT,
    full_name        TEXT    NOT NULL UNIQUE,
    role             TEXT,
    specialty        TEXT
);

CREATE TABLE IF NOT EXISTS ref_payer (
    payer_id         INTEGER PRIMARY KEY AUTOINCREMENT,
    payer_name       TEXT    NOT NULL UNIQUE,
    payer_type       TEXT
);

CREATE TABLE IF NOT EXISTS ref_location (
    location_id      INTEGER PRIMARY KEY AUTOINCREMENT,
    location_name    TEXT    NOT NULL UNIQUE,
    care_center_name TEXT,
    address          TEXT
);

CREATE TABLE IF NOT EXISTS ref_patient (
    patient_id       INTEGER PRIMARY KEY AUTOINCREMENT,
    patient_name     TEXT,
    dob              TEXT,
    participant_id   TEXT,
    UNIQUE (patient_name, dob)
);

CREATE TABLE IF NOT EXISTS ref_procedurecpt (
    procedure_id     INTEGER PRIMARY KEY AUTOINCREMENT,
    procedure_cpt    TEXT    NOT NULL UNIQUE,
    procedure_name   TEXT    UNIQUE,
    procedure_fee    REAL,
    description      TEXT
);

CREATE TABLE IF NOT EXISTS billing (
    billing_id              INTEGER PRIMARY KEY AUTOINCREMENT,
    source_file             TEXT   NOT NULL,
    claim_id                TEXT,
    patient_id              INTEGER REFERENCES ref_patient(patient_id),
    billing_provider_id     INTEGER REFERENCES ref_provider(provider_id),
    referring_provider      INTEGER REFERENCES ref_provider(provider_id),
    payer_id                INTEGER REFERENCES ref_payer(payer_id),
    location_id             INTEGER REFERENCES ref_location(location_id),
    procedure_id            INTEGER REFERENCES ref_procedurecpt(procedure_id),
    diagnosis_id            TEXT,
    status                  TEXT,
    claim_type              TEXT,
    date_of_service         TEXT,
    claim_date              TEXT,
    payment_date            TEXT,
    charge                  REAL,
    paid                    REAL,
    coinsurance             REAL,
    deductible              REAL,
    copay                   REAL,
    pat_resp                REAL,
    row_hash                TEXT   NOT NULL UNIQUE
);

CREATE VIEW IF NOT EXISTS billing_detail AS
SELECT
    b.billing_id,
    b.source_file,
    b.claim_id,
    p.patient_name,
    p.dob                       AS patient_dob,
    p.participant_id,
    bp.full_name                AS billing_provider,
    rp.full_name                AS referring_provider,
    pay.payer_name,
    loc.location_name,
    proc.procedure_cpt,
    proc.procedure_name,
    b.diagnosis_id,
    b.status,
    b.claim_type,
    b.date_of_service,
    b.claim_date,
    b.payment_date,
    b.charge,
    b.paid,
    b.coinsurance,
    b.deductible,
    b.copay,
    b.pat_resp
FROM billing b
LEFT JOIN ref_patient      p    ON p.patient_id    = b.patient_id
LEFT JOIN ref_provider     bp   ON bp.provider_id   = b.billing_provider_id
LEFT JOIN ref_provider     rp   ON rp.provider_id   = b.referring_provider
LEFT JOIN ref_payer        pay  ON pay.payer_id     = b.payer_id
LEFT JOIN ref_location     loc  ON loc.location_id  = b.location_id
LEFT JOIN ref_procedurecpt proc ON proc.procedure_id = b.procedure_id;

"""

def create_schema(db_path):
    con = sqlite3.connect(db_path)
    con.executescript(SCHEMA)
    con.commit()
    cur = con.cursor()
    cur.execute("SELECT type, name FROM sqlite_master WHERE type IN ('table','index') ORDER BY type, name")
    objects = cur.fetchall()
    con.close()
    tables  = [n for t, n in objects if t == 'table']
    indexes = [n for t, n in objects if t == 'index']
    print(f"Database: {db_path}")
    print(f"Tables ({len(tables)}):  {', '.join(tables)}")
    print(f"Indexes ({len(indexes)}): {len(indexes)} created")

if __name__ == "__main__":
    create_schema(DB_PATH)
