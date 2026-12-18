import sqlite3
import os
import json
import hashlib
import secrets
from datetime import datetime
from decimal import Decimal
from typing import List, Optional, Tuple, Any
from spc_engine import evaluate_ok_ng, to_decimal, build_samples_json

ENV = os.environ.get("ENV", "development").strip().lower()
DB_PATH = os.environ.get("PQC_DB_PATH", os.path.join(os.path.dirname(__file__), "pqc_monitoring.db"))
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
IS_POSTGRES = DATABASE_URL.startswith("postgres://") or DATABASE_URL.startswith("postgresql://")

if ENV == "production" and not IS_POSTGRES:
    raise RuntimeError("ENV=production requires PostgreSQL DATABASE_URL (ephemeral SQLite is forbidden in production).")


def get_db_status() -> dict:
    return {
        "is_postgres": IS_POSTGRES,
        "db_type": "PostgreSQL" if IS_POSTGRES else "SQLite",
        "env": ENV,
    }


def extract_samples(row: dict, use_after: bool = False, as_decimal: bool = False) -> List[Any]:
    """Extract sample values from {"samples": [...], "sample_count": N} (or legacy list / spl_1..spl_3)."""
    json_col = "after_samples_json" if use_after else "samples_json"
    legacy_cols = ("after_spl_1", "after_spl_2", "after_spl_3") if use_after else ("spl_1", "spl_2", "spl_3")
    raw = row.get(json_col)
    decs: List[Decimal] = []
    if raw:
        try:
            obj = json.loads(raw) if isinstance(raw, str) else raw
            arr = obj.get("samples", []) if isinstance(obj, dict) else (obj if isinstance(obj, list) else [])
            decs = [d for d in (to_decimal(x) for x in arr) if d is not None]
        except Exception:
            decs = []
    if not decs:
        decs = [d for d in (to_decimal(row.get(k)) for k in legacy_cols) if d is not None]
    return decs if as_decimal else [float(d) for d in decs]


def samples_to_legacy(samples: List[Any]) -> Tuple[Optional[float], Optional[float], Optional[float]]:
    """Return first 3 sample values (padded with None) for backward-compatible spl_1..spl_3 columns."""
    clean = [float(to_decimal(x)) if to_decimal(x) is not None else None for x in (samples or [])]
    s1 = clean[0] if len(clean) > 0 else None
    s2 = clean[1] if len(clean) > 1 else None
    s3 = clean[2] if len(clean) > 2 else None
    return s1, s2, s3


def build_spec_snapshot(sp: dict, source: str = "LIVE_SPEC", ctrl: Optional[dict] = None) -> str:
    """Create immutable Spec Snapshot JSON at measurement time."""
    snap = {
        "model_code": sp.get("model"),
        "item": sp.get("item"),
        "process": sp.get("process"),
        "group_type": sp.get("item_group"),
        "spec_mode": sp.get("spec_type"),
        "spec_text": sp.get("spec_text"),
        "usl": str(sp["usl"]) if sp.get("usl") is not None else None,
        "nominal_value": str(sp.get("nominal_value") if sp.get("nominal_value") is not None else sp.get("cl")) if (sp.get("nominal_value") is not None or sp.get("cl") is not None) else None,
        "lsl": str(sp["lsl"]) if sp.get("lsl") is not None else None,
        "ucl": str(ctrl["ucl"] if ctrl and ctrl.get("ucl") is not None else sp.get("ucl")) if ((ctrl and ctrl.get("ucl") is not None) or sp.get("ucl") is not None) else None,
        "center_line": str(ctrl["center_line"] if ctrl and ctrl.get("center_line") is not None else sp.get("cl")) if ((ctrl and ctrl.get("center_line") is not None) or sp.get("cl") is not None) else None,
        "lcl": str(ctrl["lcl"] if ctrl and ctrl.get("lcl") is not None else sp.get("lcl")) if ((ctrl and ctrl.get("lcl") is not None) or sp.get("lcl") is not None) else None,
        "unit": sp.get("unit"),
        "instrument": sp.get("measure_machine"),
        "control_cycle": sp.get("control_cycle"),
        "spec_version": int(sp.get("version") or 1),
        "snapshot_source": source,
    }
    return json.dumps(snap, ensure_ascii=False)


def build_record_key(
    measure_date: str,
    model: str,
    item: str,
    process: str,
    shift: str,
    line: str,
    time_slot: str,
    machine: str = "",
    needle: str = "",
) -> str:
    parts = [
        (measure_date or "").strip()[:10],
        (model or "").strip(),
        (item or "").strip(),
        (process or "").strip(),
        (shift or "").strip(),
        (line or "").strip(),
        (time_slot or "").strip(),
        (machine or "").strip(),
        (needle or "").strip(),
    ]
    return "|".join(parts)


class DBConnection:
    """Unified DB connection wrapper supporting both SQLite (local) and PostgreSQL (Render/Neon/Supabase)."""

    def __init__(self):
        self.is_pg = IS_POSTGRES
        if self.is_pg:
            import psycopg2
            import psycopg2.extras
            dsn = DATABASE_URL.replace("postgres://", "postgresql://", 1) if DATABASE_URL.startswith("postgres://") else DATABASE_URL
            self._conn = psycopg2.connect(dsn, cursor_factory=psycopg2.extras.RealDictCursor)
            self._conn.autocommit = False
        else:
            self._conn = sqlite3.connect(DB_PATH, check_same_thread=False)
            self._conn.row_factory = sqlite3.Row
            self._conn.execute("PRAGMA foreign_keys = ON")

    def _adapt_sql(self, sql: str) -> str:
        return sql.replace("?", "%s") if self.is_pg else sql

    def execute(self, sql: str, params=()):
        cur = self._conn.cursor()
        cur.execute(self._adapt_sql(sql), params)
        return cur

    def executemany(self, sql: str, seq_of_params):
        cur = self._conn.cursor()
        adapted = self._adapt_sql(sql)
        if IS_POSTGRES:
            import psycopg2.extras
            psycopg2.extras.execute_batch(cur, adapted, seq_of_params, page_size=500)
        else:
            cur.executemany(adapted, seq_of_params)
        return cur

    def cursor(self):
        return self._conn.cursor()

    def commit(self):
        self._conn.commit()

    def close(self):
        self._conn.close()


def get_conn() -> DBConnection:
    return DBConnection()


def _scalar(row):
    if row is None:
        return None
    if isinstance(row, dict):
        return next(iter(row.values()))
    return row[0]


def hash_password(password: str, salt: str = None) -> str:
    if salt is None:
        salt = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120_000)
    return f"{salt}${dk.hex()}"


def verify_password(password: str, stored: str) -> bool:
    try:
        salt, _ = stored.split("$", 1)
        return secrets.compare_digest(hash_password(password, salt), stored)
    except Exception:
        return False


def _ensure_column(conn: DBConnection, table: str, column: str, col_type: str):
    if conn.is_pg:
        conn.execute(f"ALTER TABLE {table} ADD COLUMN IF NOT EXISTS {column} {col_type}")
    else:
        existing = [r["name"] for r in conn.execute(f"PRAGMA table_info({table})").fetchall()]
        if column not in existing:
            conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} {col_type}")


def verify_and_fix_shield_can(conn: DBConnection):
    """Ensure Shield Can Bond Weight rows are never misclassified as Push Test."""
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs").fetchall()]
    spec_map = {(s["model"], s["item"], s["process"]): s for s in specs}

    bad_rows = conn.execute(
        """
        SELECT * FROM measurements
        WHERE process = 'Shield Can' AND item = 'Push Test'
          AND (
            (machine IS NOT NULL AND machine != '')
            OR (needle IS NOT NULL AND needle != '')
            OR (spl_1 IS NOT NULL AND spl_1 < 6.8)
          )
        """
    ).fetchall()

    for r in bad_rows:
        rd = dict(r)
        sp = spec_map.get((rd["model"], "Bond Weight", "Shield Can"))
        if not sp:
            continue
        vals = extract_samples(rd)
        st, det = evaluate_ok_ng(
            vals,
            sp["spec_type"], sp["usl"], sp["lsl"], sp.get("ucl"), sp.get("lcl")
        )
        conn.execute(
            "UPDATE measurements SET item = 'Bond Weight', status = ?, ng_details = ? WHERE id = ?",
            (st, det, rd["id"]),
        )


def init_db():
    conn = get_conn()
    pk = "SERIAL PRIMARY KEY" if conn.is_pg else "INTEGER PRIMARY KEY AUTOINCREMENT"
    num_type = "DOUBLE PRECISION" if conn.is_pg else "REAL"

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS users (
        id {pk},
        email TEXT UNIQUE NOT NULL,
        full_name TEXT NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT NOT NULL DEFAULT 'operator',
        perm_check TEXT NOT NULL DEFAULT 'entry',
        perm_monitoring TEXT NOT NULL DEFAULT 'view',
        is_active INTEGER NOT NULL DEFAULT 1,
        created_at TEXT NOT NULL
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS master_specs (
        id {pk},
        model TEXT NOT NULL,
        item_group TEXT NOT NULL,
        item TEXT NOT NULL,
        process TEXT NOT NULL,
        spec_type TEXT NOT NULL DEFAULT '2-sided',
        spec_text TEXT,
        usl {num_type},
        cl {num_type},
        lsl {num_type} NOT NULL,
        ucl {num_type},
        lcl {num_type},
        control_cycle TEXT NOT NULL DEFAULT '2 lần/ca (Time 1, Time 2)',
        unit TEXT NOT NULL,
        measure_machine TEXT NOT NULL,
        lines_csv TEXT NOT NULL DEFAULT 'Line 1,Line 2,Line 3,Line 4,Line 5,Line 6',
        machines_csv TEXT NOT NULL DEFAULT 'MC1,MC2',
        needles_csv TEXT NOT NULL DEFAULT '#1,#2',
        sample_count INTEGER NOT NULL DEFAULT 3,
        updated_at TEXT NOT NULL,
        UNIQUE(model, item, process)
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS spec_history (
        id {pk},
        model TEXT NOT NULL,
        item TEXT NOT NULL,
        process TEXT NOT NULL,
        spec_type TEXT NOT NULL DEFAULT '2-sided',
        spec_text TEXT,
        usl {num_type},
        cl {num_type},
        lsl {num_type} NOT NULL,
        ucl {num_type},
        lcl {num_type},
        control_cycle TEXT DEFAULT '',
        effective_date TEXT NOT NULL,
        changed_at TEXT NOT NULL,
        changed_by TEXT NOT NULL,
        reason TEXT DEFAULT ''
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS daily_work_status (
        id {pk},
        work_date TEXT NOT NULL,
        scope_key TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'WORK',
        note TEXT DEFAULT '',
        confirmed_by TEXT NOT NULL,
        confirmed_at TEXT NOT NULL,
        UNIQUE(work_date, scope_key)
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS production_plans (
        id {pk},
        plan_date TEXT NOT NULL,
        model TEXT NOT NULL,
        item TEXT DEFAULT '',
        process TEXT NOT NULL,
        line TEXT NOT NULL,
        shift TEXT NOT NULL DEFAULT 'Day',
        machine TEXT NOT NULL DEFAULT 'ALL',
        is_active INTEGER NOT NULL DEFAULT 1,
        note TEXT DEFAULT '',
        updated_by TEXT NOT NULL,
        updated_at TEXT NOT NULL,
        UNIQUE(plan_date, model, process, line, shift, machine)
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS audit_logs (
        id {pk},
        changed_at TEXT NOT NULL,
        user_email TEXT NOT NULL,
        user_name TEXT NOT NULL,
        action TEXT NOT NULL,
        target_type TEXT NOT NULL,
        target_name TEXT NOT NULL,
        old_value TEXT,
        new_value TEXT,
        reason TEXT
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS measurements (
        id {pk},
        measure_date TEXT NOT NULL,
        model TEXT NOT NULL,
        item TEXT NOT NULL,
        process TEXT NOT NULL,
        shift TEXT NOT NULL,
        line TEXT NOT NULL,
        time_slot TEXT NOT NULL,
        machine TEXT DEFAULT '',
        needle TEXT DEFAULT '',
        spl_1 {num_type},
        spl_2 {num_type},
        spl_3 {num_type},
        samples_json TEXT DEFAULT '',
        status TEXT NOT NULL DEFAULT 'OK',
        ng_details TEXT DEFAULT '',
        after_spl_1 {num_type},
        after_spl_2 {num_type},
        after_spl_3 {num_type},
        after_samples_json TEXT DEFAULT '',
        after_status TEXT DEFAULT '',
        after_ng_details TEXT DEFAULT '',
        action_note TEXT DEFAULT '',
        is_improved INTEGER NOT NULL DEFAULT 0,
        system_scope TEXT NOT NULL DEFAULT 'internal',
        source_id INTEGER,
        record_key TEXT DEFAULT '',
        is_manual_edited INTEGER NOT NULL DEFAULT 0,
        created_by TEXT NOT NULL,
        created_at TEXT NOT NULL
    )
    """)

    # Safe migrations for existing DBs
    _ensure_column(conn, "users", "perm_check", "TEXT NOT NULL DEFAULT 'entry'")
    _ensure_column(conn, "users", "perm_monitoring", "TEXT NOT NULL DEFAULT 'view'")
    _ensure_column(conn, "master_specs", "ucl", num_type)
    _ensure_column(conn, "master_specs", "lcl", num_type)
    _ensure_column(conn, "master_specs", "control_cycle", "TEXT NOT NULL DEFAULT '2 lần/ca (Time 1, Time 2)'")
    _ensure_column(conn, "master_specs", "sample_count", "INTEGER NOT NULL DEFAULT 3")
    _ensure_column(conn, "measurements", "after_spl_1", num_type)
    _ensure_column(conn, "measurements", "after_spl_2", num_type)
    _ensure_column(conn, "measurements", "after_spl_3", num_type)
    _ensure_column(conn, "measurements", "after_status", "TEXT DEFAULT ''")
    _ensure_column(conn, "measurements", "after_ng_details", "TEXT DEFAULT ''")
    _ensure_column(conn, "measurements", "action_note", "TEXT DEFAULT ''")
    _ensure_column(conn, "measurements", "is_improved", "INTEGER NOT NULL DEFAULT 0")
    _ensure_column(conn, "measurements", "system_scope", "TEXT NOT NULL DEFAULT 'internal'")
    _ensure_column(conn, "measurements", "source_id", "INTEGER")
    _ensure_column(conn, "measurements", "is_manual_edited", "INTEGER NOT NULL DEFAULT 0")
    _ensure_column(conn, "measurements", "samples_json", "TEXT DEFAULT ''")
    _ensure_column(conn, "measurements", "after_samples_json", "TEXT DEFAULT ''")
    _ensure_column(conn, "measurements", "record_key", "TEXT DEFAULT ''")

    # Safe indexes for fast lookup & Transfer deduplication
    conn.execute("CREATE INDEX IF NOT EXISTS idx_meas_scope_date ON measurements(system_scope, measure_date)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_meas_record_key ON measurements(system_scope, record_key)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_plan_date_model ON production_plans(plan_date, model)")

    # Migrate legacy spl_1..spl_3 -> samples_json & record_key without touching existing customer edits
    legacy_rows = conn.execute(
        "SELECT id, measure_date, model, item, process, shift, line, time_slot, machine, needle, spl_1, spl_2, spl_3 FROM measurements WHERE samples_json IS NULL OR samples_json = '' OR record_key IS NULL OR record_key = ''"
    ).fetchall()
    if legacy_rows:
        updates = []
        for r in legacy_rows:
            rd = dict(r)
            s_arr = [float(rd[k]) for k in ("spl_1", "spl_2", "spl_3") if rd.get(k) is not None]
            rk = build_record_key(
                rd["measure_date"], rd["model"], rd["item"], rd["process"],
                rd["shift"], rd["line"], rd["time_slot"], rd.get("machine") or "", rd.get("needle") or ""
            )
            updates.append((json.dumps(s_arr), rk, rd["id"]))
        conn.executemany("UPDATE measurements SET samples_json = ?, record_key = ? WHERE id = ?", updates)

    legacy_after = conn.execute(
        "SELECT id, after_spl_1, after_spl_2, after_spl_3 FROM measurements WHERE is_improved = 1 AND (after_samples_json IS NULL OR after_samples_json = '')"
    ).fetchall()
    if legacy_after:
        a_updates = []
        for r in legacy_after:
            rd = dict(r)
            a_arr = [float(rd[k]) for k in ("after_spl_1", "after_spl_2", "after_spl_3") if rd.get(k) is not None]
            a_updates.append((json.dumps(a_arr), rd["id"]))
        conn.executemany("UPDATE measurements SET after_samples_json = ? WHERE id = ?", a_updates)

    # Migrate Grease -> Grease Weight across existing tables
    conn.execute("UPDATE master_specs SET item = 'Grease Weight' WHERE item = 'Grease'")
    conn.execute("UPDATE measurements SET item = 'Grease Weight' WHERE item = 'Grease'")
    conn.execute("UPDATE spec_history SET item = 'Grease Weight' WHERE item = 'Grease'")

    # Seed users: in production use INIT_ADMIN_EMAIL/INIT_ADMIN_PASSWORD (never hardcoded!); in dev seed dev users
    if _scalar(conn.execute("SELECT COUNT(*) FROM users").fetchone()) == 0:
        now = datetime.now().isoformat(timespec="seconds")
        if ENV == "production":
            init_email = os.environ.get("INIT_ADMIN_EMAIL", "").strip().lower()
            init_pass = os.environ.get("INIT_ADMIN_PASSWORD", "").strip()
            if init_email and init_pass:
                conn.execute(
                    "INSERT INTO users (email, full_name, password_hash, role, perm_check, perm_monitoring, is_active, created_at) VALUES (?, ?, ?, 'admin', 'edit', 'edit', 1, ?)",
                    (init_email, "O-PMS Admin", hash_password(init_pass), now),
                )
        else:
            conn.execute(
                "INSERT INTO users (email, full_name, password_hash, role, perm_check, perm_monitoring, is_active, created_at) VALUES (?, ?, ?, ?, ?, ?, 1, ?)",
                ("admin@pqc.local", "PQC Admin", hash_password("Admin@123"), "admin", "edit", "edit", now),
            )
            conn.execute(
                "INSERT INTO users (email, full_name, password_hash, role, perm_check, perm_monitoring, is_active, created_at) VALUES (?, ?, ?, ?, ?, ?, 1, ?)",
                ("pqc@pqc.local", "PQC Operator", hash_password("Pqc@123"), "pqc_operator", "entry", "view", now),
            )
    else:
        conn.execute("UPDATE users SET perm_check='edit', perm_monitoring='edit' WHERE role='admin'")

    # Seed default Master Specs if empty
    if _scalar(conn.execute("SELECT COUNT(*) FROM master_specs").fetchone()) == 0:
        now = datetime.now().isoformat(timespec="seconds")
        seed_specs = [
            # Bond Auto (9 processes)
            ("SO1C34", "Bond Auto", "Bond Weight", "FPCB", "2-sided", "1.98±0.32mg", 2.3, 2.18, 1.66, None, None, "2 lần/ca (Time 1, Time 2)", "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1,MC2", "#1,#2"),
            ("SO1C34", "Bond Auto", "Bond Weight", "Lens Holder Magnet X,Y", "2-sided", "0.52 ± 0.1mg", 0.62, 0.52, 0.42, None, None, "2 lần/ca (Time 1, Time 2)", "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1", "#1,#2"),
            ("SO1C34", "Bond Auto", "Grease Weight", "Grease OIS (AF Carrier)", "2-sided", "0.105 ± 0.021mg", 0.126, 0.105, 0.084, None, None, "2 lần/ca (Time 1, Time 2)", "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1,MC2", "#1"),
            ("SO1C34", "Bond Auto", "Grease Weight", "Grease OIS (Ball Guider)", "2-sided", "0.105 ± 0.021mg", 0.126, 0.105, 0.084, None, None, "2 lần/ca (Time 1, Time 2)", "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1,MC2", "#1"),
            ("SO1C34", "Bond Auto", "Bond Weight", "Carrier Magnet AF", "2-sided", "0.62± 0.1mg", 0.72, 0.62, 0.52, None, None, "2 lần/ca (Time 1, Time 2)", "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1", "#1"),
            ("SO1C34", "Bond Auto", "Bond Weight", "Hook (X1)", "2-sided", "0.49 ± 0.075mg", 0.565, 0.49, 0.415, None, None, "2 lần/ca (Time 1, Time 2)", "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5", "MC1 (X1)", "#1,#2"),
            ("SO1C34", "Bond Auto", "Bond Weight", "Hook (X2)", "2-sided", "0.49 ± 0.075mg", 0.565, 0.49, 0.415, None, None, "2 lần/ca (Time 1, Time 2)", "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5", "MC1 (X2)", "#1,#2"),
            ("SO1C34", "Bond Auto", "Grease Weight", "Grease AF (Sub1)", "2-sided", "0.5 ± 0.05 mg", 0.55, 0.50, 0.45, None, None, "2 lần/ca (Time 1, Time 2)", "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1,MC2", "#1"),
            ("SO1C34", "Bond Auto", "Bond Weight", "Shield Can", "2-sided", "6± 0.6mg", 6.6, 6.0, 5.4, None, None, "2 lần/ca (Time 1, Time 2)", "mg", "A&D _BM22", "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6", "MC1,MC2,MC3", "#1,#2"),
            # Push Test (6 processes)
            ("SO1C34", "Push Test", "Push Test", "FPCB AF", "1-sided", "≥ 0.5 Kgf", None, None, 0.5, None, None, "1 lần/ca (Time 1)", "Kgf = kg/0.5", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
            ("SO1C34", "Push Test", "Push Test", "FPCB X", "1-sided", "≥ 0.5 Kgf", None, None, 0.5, None, None, "1 lần/ca (Time 1)", "Kgf = kg/0.5", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
            ("SO1C34", "Push Test", "Push Test", "FPCB Y", "1-sided", "≥ 0.5 Kgf", None, None, 0.5, None, None, "1 lần/ca (Time 1)", "Kgf = kg/0.5", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
            ("SO1C34", "Push Test", "Push Test", "LH Magnet X", "1-sided", "≥ 1.5 Kgf", None, None, 1.5, None, None, "1 lần/ca (Time 1)", "Kgf = kg/1.5", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
            ("SO1C34", "Push Test", "Push Test", "LH Magnet Y", "1-sided", "≥ 1.5 Kgf", None, None, 1.5, None, None, "1 lần/ca (Time 1)", "Kgf = kg/1.5", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
            ("SO1C34", "Push Test", "Push Test", "Shield Can", "1-sided", "≥ 7.0 Kgf", None, None, 7.0, None, None, "1 lần/ca (Time 1)", "Kgf = kg/7", "Push Test", "Line 1,Line 2,Line 3,Line 4,Line 5", "", ""),
        ]
        for s in seed_specs:
            conn.execute("""
                INSERT INTO master_specs
                (model, item_group, item, process, spec_type, spec_text, usl, cl, lsl, ucl, lcl, control_cycle, unit, measure_machine, lines_csv, machines_csv, needles_csv, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (*s, now))

    # Seed baseline spec_history if empty
    if _scalar(conn.execute("SELECT COUNT(*) FROM spec_history").fetchone()) == 0:
        now = datetime.now().isoformat(timespec="seconds")
        for s in conn.execute("SELECT * FROM master_specs").fetchall():
            conn.execute("""
                INSERT INTO spec_history
                (model, item, process, spec_type, spec_text, usl, cl, lsl, ucl, lcl, control_cycle, effective_date, changed_at, changed_by, reason)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '2026-01-01', ?, 'system@o-pms.local', 'Initial baseline spec')
            """, (s["model"], s["item"], s["process"], s["spec_type"], s["spec_text"], s["usl"], s["cl"], s["lsl"], s["ucl"], s["lcl"], s["control_cycle"], now))

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS sphere_specs (
        id {pk},
        product TEXT NOT NULL DEFAULT 'MAIN',
        model TEXT NOT NULL DEFAULT 'SO1C34',
        process TEXT NOT NULL DEFAULT 'MEASUREMENT',
        item TEXT NOT NULL,
        spl TEXT NOT NULL,
        mc TEXT NOT NULL DEFAULT '',
        needle TEXT NOT NULL DEFAULT '',
        line TEXT NOT NULL,
        sort_order INTEGER NOT NULL DEFAULT 1,
        monitoring_process_key TEXT NOT NULL,
        mapping_rule TEXT NOT NULL DEFAULT '',
        lcl {num_type},
        ucl {num_type},
        lsl_sphere {num_type},
        target_sphere {num_type},
        usl_sphere {num_type},
        lsl {num_type},
        target {num_type},
        usl {num_type},
        ooc_spec_pct {num_type} DEFAULT 80,
        cpk_spec {num_type} DEFAULT 1,
        r_spec {num_type},
        target_warn_pct {num_type} DEFAULT 20,
        target_warn_enabled INTEGER NOT NULL DEFAULT 1,
        is_one_sided INTEGER NOT NULL DEFAULT 0,
        updated_by TEXT NOT NULL DEFAULT 'system@o-pms.local',
        updated_at TEXT NOT NULL
    )
    """)

    # 29 rows per Line in exact Sphere.xlsx new standard order:
    # Bond Weight (1..6) -> Grease Weight (7..9) -> Push Test (10..15)
    per_line_template = [
        # (item, process, spl, mc, needle, mon_key, map_rule, lcl, ucl, lsl_s, tgt_s, usl_s, lsl, tgt, usl, r_spec, is_one_sided)
        # Bond Weight
        ("Bond Weight", "Lens Holder Magnet X,Y", "Lens Holder Bond Auto", "MC1", "#1", "Lens Holder Magnet X,Y", "Bond Weight|Lens Holder Magnet X,Y", 0.48, 0.56, 0.43, 0.52, 0.61, 0.42, 0.52, 0.62, 0.1, 0),
        ("Bond Weight", "Lens Holder Magnet X,Y", "Lens Holder Bond Auto", "MC1", "#2", "Lens Holder Magnet X,Y", "Bond Weight|Lens Holder Magnet X,Y", 0.48, 0.56, 0.43, 0.52, 0.61, 0.42, 0.52, 0.62, 0.1, 0),
        ("Bond Weight", "FPCB", "FPCB Bond", "MC1", "#1", "FPCB", "Bond Weight|FPCB", 1.852, 2.108, 1.692, 1.98, 2.268, 1.66, 1.98, 2.3, 0.32, 0),
        ("Bond Weight", "FPCB", "FPCB Bond", "MC1", "#2", "FPCB", "Bond Weight|FPCB", 1.852, 2.108, 1.692, 1.98, 2.268, 1.66, 1.98, 2.3, 0.32, 0),
        ("Bond Weight", "FPCB", "FPCB Bond", "MC2", "#1", "FPCB", "Bond Weight|FPCB", 1.852, 2.108, 1.692, 1.98, 2.268, 1.66, 1.98, 2.3, 0.32, 0),
        ("Bond Weight", "FPCB", "FPCB Bond", "MC2", "#2", "FPCB", "Bond Weight|FPCB", 1.852, 2.108, 1.692, 1.98, 2.268, 1.66, 1.98, 2.3, 0.32, 0),
        ("Bond Weight", "Carrier Magnet AF", "Magnet AF Bonding", "MC1", "#1", "Carrier Magnet AF", "Bond Weight|Carrier Magnet AF", 0.58, 0.66, 0.53, 0.62, 0.71, 0.52, 0.62, 0.72, 0.1, 0),
        ("Bond Weight", "Hook (X1)", "Hook X1", "MC1 (X1)", "#1", "Hook (X1)", "Bond Weight|Hook (X1)|Hook Cover", 0.46, 0.52, 0.4225, 0.49, 0.5575, 0.415, 0.49, 0.565, 0.075, 0),
        ("Bond Weight", "Hook (X1)", "Hook X1", "MC1 (X1)", "#2", "Hook (X1)", "Bond Weight|Hook (X1)|Hook Cover", 0.46, 0.52, 0.4225, 0.49, 0.5575, 0.415, 0.49, 0.565, 0.075, 0),
        ("Bond Weight", "Hook (X2)", "Hook X2", "MC1 (X2)", "#1", "Hook (X2)", "Bond Weight|Hook (X2)|Hook Cover", 0.46, 0.52, 0.4225, 0.49, 0.5575, 0.415, 0.49, 0.565, 0.075, 0),
        ("Bond Weight", "Hook (X2)", "Hook X2", "MC1 (X2)", "#2", "Hook (X2)", "Bond Weight|Hook (X2)|Hook Cover", 0.46, 0.52, 0.4225, 0.49, 0.5575, 0.415, 0.49, 0.565, 0.075, 0),
        ("Bond Weight", "Shield Can", "Shield Can Sealing", "MC1", "#1", "Shield Can", "Bond Weight|Shield Can", 5.76, 6.24, 5.46, 6.0, 6.54, 5.4, 6.0, 6.6, 0.6, 0),
        ("Bond Weight", "Shield Can", "Shield Can Sealing", "MC1", "#2", "Shield Can", "Bond Weight|Shield Can", 5.76, 6.24, 5.46, 6.0, 6.54, 5.4, 6.0, 6.6, 0.6, 0),
        ("Bond Weight", "Shield Can", "Shield Can Sealing", "MC2", "#1", "Shield Can", "Bond Weight|Shield Can", 5.76, 6.24, 5.46, 6.0, 6.54, 5.4, 6.0, 6.6, 0.6, 0),
        ("Bond Weight", "Shield Can", "Shield Can Sealing", "MC2", "#2", "Shield Can", "Bond Weight|Shield Can", 5.76, 6.24, 5.46, 6.0, 6.54, 5.4, 6.0, 6.6, 0.6, 0),
        ("Bond Weight", "Shield Can", "Shield Can Sealing", "MC3", "#1", "Shield Can", "Bond Weight|Shield Can", 5.76, 6.24, 5.46, 6.0, 6.54, 5.4, 6.0, 6.6, 0.6, 0),
        ("Bond Weight", "Shield Can", "Shield Can Sealing", "MC3", "#2", "Shield Can", "Bond Weight|Shield Can", 5.76, 6.24, 5.46, 6.0, 6.54, 5.4, 6.0, 6.6, 0.6, 0),
        # Grease Weight
        ("Grease Weight", "Grease OIS (AF Carrier)", "AF Carrier Grease", "MC1", "#1", "Grease OIS (AF Carrier)", "Grease Weight|Grease OIS (AF Carrier)", 0.0966, 0.1134, 0.0861, 0.105, 0.1239, 0.084, 0.105, 0.126, 0.021, 0),
        ("Grease Weight", "Grease OIS (AF Carrier)", "AF Carrier Grease", "MC2", "#1", "Grease OIS (AF Carrier)", "Grease Weight|Grease OIS (AF Carrier)", 0.0966, 0.1134, 0.0861, 0.105, 0.1239, 0.084, 0.105, 0.126, 0.021, 0),
        ("Grease Weight", "Grease OIS (Ball Guider)", "Ball Guide Grease", "MC1", "#1", "Grease OIS (Ball Guider)", "Grease Weight|Grease OIS (Ball Guider)", 0.0966, 0.1134, 0.0861, 0.105, 0.1239, 0.084, 0.105, 0.126, 0.021, 0),
        ("Grease Weight", "Grease OIS (Ball Guider)", "Ball Guide Grease", "MC2", "#1", "Grease OIS (Ball Guider)", "Grease Weight|Grease OIS (Ball Guider)", 0.0966, 0.1134, 0.0861, 0.105, 0.1239, 0.084, 0.105, 0.126, 0.021, 0),
        ("Grease Weight", "Grease AF (Sub1)", "Housing Grease", "MC1", "#1", "Grease AF (Sub1)", "Grease Weight|Grease AF (Sub1)", 0.48, 0.52, 0.455, 0.5, 0.545, 0.45, 0.5, 0.55, 0.05, 0),
        ("Grease Weight", "Grease AF (Sub1)", "Housing Grease", "MC2", "#1", "Grease AF (Sub1)", "Grease Weight|Grease AF (Sub1)", 0.48, 0.52, 0.455, 0.5, 0.545, 0.45, 0.5, 0.55, 0.05, 0),
        # Push Test (1-sided, Needle='')
        ("Push Test", "Magnet X", "Magnet Push X", "MC1", "", "LH Magnet X", "Push Test|LH Magnet X", 1.95, None, 1.5, None, None, 1.5, None, None, None, 1),
        ("Push Test", "Magnet Y", "Magnet Push Y", "MC1", "", "LH Magnet Y", "Push Test|LH Magnet Y", 1.95, None, 1.5, None, None, 1.5, None, None, None, 1),
        ("Push Test", "FPCB AF", "FPCB Push Test(AF)", "MC1", "", "FPCB AF", "Push Test|FPCB AF", 0.65, None, 0.5, None, None, 0.5, None, None, None, 1),
        ("Push Test", "FPCB X", "FPCB X Push Test", "MC1", "", "FPCB X", "Push Test|FPCB X", 0.65, None, 0.5, None, None, 0.5, None, None, None, 1),
        ("Push Test", "FPCB Y", "FPCB Y Push Test", "MC1", "", "FPCB Y", "Push Test|FPCB Y", 0.65, None, 0.5, None, None, 0.5, None, None, None, 1),
        ("Push Test", "Shield Can", "Shield Can Push Test", "MC1", "", "Shield Can", "Push Test|Shield Can", 9.1, None, 7.0, None, None, 7.0, None, None, None, 1),
    ]

    if _scalar(conn.execute("SELECT COUNT(*) FROM sphere_specs").fetchone()) == 0:
        now = datetime.now().isoformat(timespec="seconds")
        sphere_seed_rows = []
        sort_idx = 1
        for ln_num in range(1, 6):
            ln_name = f"Line {ln_num}"
            for tpl in per_line_template:
                it, pr, spl, mc, nd, mkey, mrule, lcl, ucl, lsl_s, tgt_s, usl_s, lsl, tgt, usl, rsp, one_s = tpl
                sphere_seed_rows.append((
                    "MAIN", "SO1C34", pr, it, spl, mc, nd, ln_name, sort_idx,
                    mkey, mrule, lcl, ucl, lsl_s, tgt_s, usl_s, lsl, tgt, usl, 80, 1, rsp, 20, 1, one_s, "system@o-pms.local", now
                ))
                sort_idx += 1
        conn.executemany(
            """
            INSERT INTO sphere_specs
            (product, model, process, item, spl, mc, needle, line, sort_order,
             monitoring_process_key, mapping_rule, lcl, ucl, lsl_sphere, target_sphere, usl_sphere,
             lsl, target, usl, ooc_spec_pct, cpk_spec, r_spec, target_warn_pct, target_warn_enabled,
             is_one_sided, updated_by, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            sphere_seed_rows,
        )
    elif _scalar(conn.execute("SELECT COUNT(*) FROM sphere_specs WHERE process='MEASUREMENT'").fetchone()) > 0:
        # Auto-upgrade v1 sphere_specs rows in-place to Sphere.xlsx standard (D=ITEM, E=Process)
        upd_rows = []
        sort_idx = 1
        for ln_num in range(1, 6):
            ln_name = f"Line {ln_num}"
            for tpl in per_line_template:
                it, pr, spl, mc, nd, mkey, mrule, *_ = tpl
                upd_rows.append((it, pr, sort_idx, mkey, mrule, "SO1C34", ln_name, spl, mc, nd))
                sort_idx += 1
        conn.executemany(
            """
            UPDATE sphere_specs
            SET item=?, process=?, sort_order=?, monitoring_process_key=?, mapping_rule=?
            WHERE model=? AND line=? AND spl=? AND mc=? AND needle=?
            """,
            upd_rows,
        )

    conn.execute("""
    CREATE TABLE IF NOT EXISTS system_flags (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL,
        updated_at TEXT NOT NULL
    )
    """)

    # Seed real December measurement data ONLY ONCE when DB is brand new (tracked by system_flags)
    seed_flag = conn.execute("SELECT value FROM system_flags WHERE key = 'initial_dec_seed_done'").fetchone()
    meas_cnt = _scalar(conn.execute("SELECT COUNT(*) FROM measurements").fetchone())
    if not seed_flag and meas_cnt == 0:
        seed_path = os.path.join(os.path.dirname(__file__), "seed_dec_data.json")
        if os.path.exists(seed_path):
            now = datetime.now().isoformat(timespec="seconds")
            with open(seed_path, "r", encoding="utf-8") as sf:
                rows = json.load(sf)
            conn.executemany(
                """
                INSERT INTO measurements
                (measure_date, model, item, process, shift, line, time_slot, machine, needle, spl_1, spl_2, spl_3, samples_json, status, ng_details, system_scope, record_key, created_by, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'internal', ?, 'seed@o-pms.local', ?)
                """,
                [
                    (r["measure_date"], r["model"], r["item"], r["process"], r["shift"], r["line"],
                     r["time_slot"], r["machine"], r["needle"], r["spl_1"], r["spl_2"], r["spl_3"],
                     build_samples_json([str(to_decimal(r[k])) for k in ("spl_1", "spl_2", "spl_3") if r.get(k) is not None]),
                     r["status"], r["ng_details"],
                     build_record_key(r["measure_date"], r["model"], r["item"], r["process"], r["shift"], r["line"], r["time_slot"], r.get("machine") or "", r.get("needle") or ""),
                     now)
                    for r in rows
                ],
            )
            conn.execute("INSERT INTO system_flags (key, value, updated_at) VALUES ('initial_dec_seed_done', '1', ?)", (now,))
    elif not seed_flag and meas_cnt > 0:
        now = datetime.now().isoformat(timespec="seconds")
        conn.execute("INSERT INTO system_flags (key, value, updated_at) VALUES ('initial_dec_seed_done', '1', ?)", (now,))

    from migrations import run_migrations
    run_migrations(conn)
    verify_and_fix_shield_can(conn)
    conn.commit()
    conn.close()
