"""Delete all rows from the billing table and reset its AUTOINCREMENT
counter back to 0, so the next inserted row gets billing_id = 1.

Reference tables (ref_provider, ref_patient, ref_payer, ref_location,
ref_procedurecpt) are left untouched.

Run with: python reset_billing.py [db_path]
"""
import sqlite3
import sys

DB_PATH = sys.argv[1] if len(sys.argv) > 1 else "infinihealth.db"


def reset_billing(db_path):
    con = sqlite3.connect(db_path)
    cur = con.cursor()
    cur.execute("SELECT COUNT(*) FROM billing")
    count = cur.fetchone()[0]

    confirm = input(
        f"This will permanently delete all {count} row(s) from 'billing' "
        f"in '{db_path}' and reset billing_id back to 1. "
        "Type DELETE to confirm: "
    )
    if confirm != "DELETE":
        print("Aborted. No changes made.")
        con.close()
        return

    cur.execute("DELETE FROM billing")
    cur.execute("DELETE FROM sqlite_sequence WHERE name = 'billing'")
    con.commit()
    con.close()
    print(f"Deleted {count} row(s) from billing. Counter reset — next billing_id will be 1.")


if __name__ == "__main__":
    reset_billing(DB_PATH)
