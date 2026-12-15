import sqlite3
import os
import hashlib
import secrets
from datetime import datetime

DB_PATH = os.environ.get("PQC_DB_PATH", os.path.join(os.path.dirname(__file__), "pqc_monitoring.db"))


def get_conn():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def hash_password(password: str, salt: str = None) -> str:
    if salt is None:
        salt = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120_000)
    return f"{salt}${dk.hex()}"


def verify_password(password: str, stored: str) -> bool:
    try:
        salt, hex_hash = stored.split("$", 1)
        return secrets.compare_digest(hash_password(password, salt), stored)
    except Exception:
        return False


def init_db():
    conn = get_conn()
    cur = conn.cursor()

    cur.execute("""
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        email TEXT UNIQUE NOT NULL,
        full_name TEXT NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT NOT NULL DEFAULT 'operator', -- 'admin' or 'operator'
        is_active INTEGER NOT NULL DEFAULT 1,
        created_at TEXT NOT NULL
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS master_specs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        model TEXT NOT NULL,
        item_group TEXT NOT NULL, -- 'Bond Auto' or 'Push Test'
        item TEXT NOT NULL,       -- 'Bond Weight', 'Grease', 'Push Test'
        process TEXT NOT NULL,
        spec_type TEXT NOT NULL DEFAULT '2-sided', -- '2-sided' or '1-sided'
        spec_text TEXT,
        usl REAL,
        cl REAL,
        lsl REAL NOT NULL,
        unit TEXT NOT NULL,
        measure_machine TEXT NOT NULL,
        lines_csv TEXT NOT NULL DEFAULT 'Line 1,Line 2,Line 3,Line 4,Line 5,Line 6',
        machines_csv TEXT NOT NULL DEFAULT 'MC1,MC2',
        needles_csv TEXT NOT NULL DEFAULT '#1,#2',
        updated_at TEXT NOT NULL,
        UNIQUE(model, item, process)
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS audit_logs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        changed_at TEXT NOT NULL,
        user_email TEXT NOT NULL,
        user_name TEXT NOT NULL,
        action TEXT NOT NULL,       -- 'CREATE', 'UPDATE', 'DELETE'
        target_type TEXT NOT NULL,  -- 'SPEC', 'USER'
        target_name TEXT NOT NULL,
        old_value TEXT,
        new_value TEXT,
        reason TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS measurements (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        measure_date TEXT NOT NULL, -- 'YYYY-MM-DD'
        model TEXT NOT NULL,
        item TEXT NOT NULL,
        process TEXT NOT NULL,
        shift TEXT NOT NULL,        -- 'Day' or 'Night'
        line TEXT NOT NULL,
        time_slot TEXT NOT NULL,    -- 'Time 1' or 'Time 2'
        machine TEXT DEFAULT '',
        needle TEXT DEFAULT '',
        spl_1 REAL,
        spl_2 REAL,
        spl_3 REAL,
        status TEXT NOT NULL DEFAULT 'OK', -- 'OK' or 'NG'
        ng_details TEXT DEFAULT '',
        created_by TEXT NOT NULL,
        created_at TEXT NOT NULL
    )
    """)

    # Seed default users if empty
    if cur.execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0:
        now = datetime.now().isoformat(timespec="seconds")
        cur.execute(
            "INSERT INTO users (email, full_name, password_hash, role, is_active, created_at) VALUES (?, ?, ?, ?, 1, ?)",
            ("admin@pqc.local", "PQC Admin", hash_password("Admin@123"), "admin", now),
        )
        cur.execute(
            "INSERT INTO users (email, full_name, password_hash, role, is_active, created_at) VALUES (?, ?, ?, ?, 1, ?)",
            ("pqc@pqc.local", "PQC Operator", hash_password("Pqc@123"), "operator", now),
        )

    # Seed default Master Specs from the 2 attached December files if empty
    if cur.execute("SELECT COUNT(*) FROM master_specs").fetchone()[0] == 0:
        now = datetime.now().isoformat(timespec="seconds")
        seed_specs = [
            # Bond Auto (9 processes)
            ("SO1C34", "Bond Auto", "Bond Weight", "FPCB", "2-sided", "1.98±0.32mg", 2.3, 2.18, 1.66, "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1,MC2", "#1,#2"),
            ("SO1C34", "Bond Auto", "Bond Weight", "Lens Holder Magnet X,Y", "2-sided", "0.52 ± 0.1mg", 0.62, 0.52, 0.42, "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1", "#1,#2"),
            ("SO1C34", "Bond Auto", "Grease", "Grease OIS (AF Carrier)", "2-sided", "0.105 ± 0.021mg", 0.126, 0.105, 0.084, "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1,MC2", "#1"),
            ("SO1C34", "Bond Auto", "Grease", "Grease OIS (Ball Guider)", "2-sided", "0.105 ± 0.021mg", 0.126, 0.105, 0.084, "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1,MC2", "#1"),
            ("SO1C34", "Bond Auto", "Bond Weight", "Carrier Magnet AF", "2-sided", "0.62± 0.1mg", 0.72, 0.62, 0.52, "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1", "#1"),
            ("SO1C34", "Bond Auto", "Bond Weight", "Hook (X1)", "2-sided", "0.49 ± 0.075mg", 0.565, 0.49, 0.415, "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5", "MC1 (X1)", "#1,#2"),
            ("SO1C34", "Bond Auto", "Bond Weight", "Hook (X2)", "2-sided", "0.49 ± 0.075mg", 0.565, 0.49, 0.415, "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5", "MC1 (X2)", "#1,#2"),
            ("SO1C34", "Bond Auto", "Grease", "Grease AF (Sub1)", "2-sided", "0.5 ± 0.05 mg", 0.55, 0.50, 0.45, "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1,MC2", "#1"),
            ("SO1C34", "Bond Auto", "Bond Weight", "Shield Can", "2-sided", "6± 0.6mg", 6.6, 6.0, 5.4, "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1,MC2,MC3", "#1,#2"),
            # Push Test (6 processes)
            ("SO1C34", "Push Test", "Push Test", "FPCB AF", "1-sided", "≥ 0.5 Kgf", None, None, 0.5, "Kgf = kg/0.5", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
            ("SO1C34", "Push Test", "Push Test", "FPCB X", "1-sided", "≥ 0.5 Kgf", None, None, 0.5, "Kgf = kg/0.5", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
            ("SO1C34", "Push Test", "Push Test", "FPCB Y", "1-sided", "≥ 0.5 Kgf", None, None, 0.5, "Kgf = kg/0.5", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
            ("SO1C34", "Push Test", "Push Test", "LH Magnet X", "1-sided", "≥ 1.5 Kgf", None, None, 1.5, "Kgf = kg/1.5", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
            ("SO1C34", "Push Test", "Push Test", "LH Magnet Y", "1-sided", "≥ 1.5 Kgf", None, None, 1.5, "Kgf = kg/1.5", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
            ("SO1C34", "Push Test", "Push Test", "Shield Can", "1-sided", "≥ 7.0 Kgf", None, None, 7.0, "Kgf = kg/7", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
        ]
        for s in seed_specs:
            cur.execute("""
                INSERT INTO master_specs
                (model, item_group, item, process, spec_type, spec_text, usl, cl, lsl, unit, measure_machine, lines_csv, machines_csv, needles_csv, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (*s, now))


    # Seed real December measurement data from attached Excel files if empty
    if cur.execute("SELECT COUNT(*) FROM measurements").fetchone()[0] == 0:
        seed_path = os.path.join(os.path.dirname(__file__), "seed_dec_data.json")
        if os.path.exists(seed_path):
            import json
            now = datetime.now().isoformat(timespec="seconds")
            with open(seed_path, "r", encoding="utf-8") as sf:
                rows = json.load(sf)
            cur.executemany(
                """
                INSERT INTO measurements
                (measure_date, model, item, process, shift, line, time_slot, machine, needle, spl_1, spl_2, spl_3, status, ng_details, created_by, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'seed@o-pms.local', ?)
                """,
                [
                    (r["measure_date"], r["model"], r["item"], r["process"], r["shift"], r["line"],
                     r["time_slot"], r["machine"], r["needle"], r["spl_1"], r["spl_2"], r["spl_3"],
                     r["status"], r["ng_details"], now)
                    for r in rows
                ],
            )

    conn.commit()
    conn.close()
