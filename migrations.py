import json
from datetime import datetime
from typing import Dict, Any, List
from spc_engine import to_decimal, build_samples_json


def _col_exists(conn, table: str, column: str) -> bool:
    if conn.is_pg:
        row = conn.execute(
            "SELECT 1 FROM information_schema.columns WHERE table_name = ? AND column_name = ?",
            (table, column),
        ).fetchone()
        return row is not None
    cols = [r["name"] for r in conn.execute(f"PRAGMA table_info({table})").fetchall()]
    return column in cols


def _ensure_col(conn, table: str, column: str, col_def: str):
    if not _col_exists(conn, table, column):
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} {col_def}")


def _build_snapshot_dict(sp: dict, source: str = "BACKFILLED_CURRENT_SPEC") -> dict:
    return {
        "model_code": sp.get("model"),
        "item": sp.get("item"),
        "process": sp.get("process"),
        "group_type": sp.get("item_group"),
        "spec_mode": sp.get("spec_type"),
        "spec_text": sp.get("spec_text"),
        "usl": str(sp["usl"]) if sp.get("usl") is not None else None,
        "nominal_value": str(sp["cl"]) if sp.get("cl") is not None else None,
        "lsl": str(sp["lsl"]) if sp.get("lsl") is not None else None,
        "ucl": str(sp["ucl"]) if sp.get("ucl") is not None else None,
        "lcl": str(sp["lcl"]) if sp.get("lcl") is not None else None,
        "unit": sp.get("unit"),
        "instrument": sp.get("measure_machine"),
        "control_cycle": sp.get("control_cycle"),
        "spec_version": int(sp.get("version") or 1),
        "snapshot_source": source,
    }


def _m001_up(conn):
    num_type = "DOUBLE PRECISION" if conn.is_pg else "REAL"
    _ensure_col(conn, "master_specs", "is_active", "INTEGER NOT NULL DEFAULT 1")
    _ensure_col(conn, "master_specs", "sample_count", "INTEGER NOT NULL DEFAULT 3")
    _ensure_col(conn, "master_specs", "version", "INTEGER NOT NULL DEFAULT 1")

    _ensure_col(conn, "measurements", "samples_json", "TEXT DEFAULT ''")
    _ensure_col(conn, "measurements", "sample_count", "INTEGER NOT NULL DEFAULT 3")
    _ensure_col(conn, "measurements", "after_samples_json", "TEXT DEFAULT ''")
    _ensure_col(conn, "measurements", "record_key", "TEXT DEFAULT ''")
    _ensure_col(conn, "measurements", "spec_snapshot_json", "TEXT DEFAULT ''")
    _ensure_col(conn, "measurements", "snapshot_source", "TEXT DEFAULT 'LIVE_SPEC'")
    _ensure_col(conn, "measurements", "is_deleted", "INTEGER NOT NULL DEFAULT 0")

    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs").fetchall()]
    spec_map = {(s["model"], s["item"], s["process"]): s for s in specs}

    rows = conn.execute(
        """
        SELECT id, measure_date, model, item, process, shift, line, time_slot, machine, needle,
               spl_1, spl_2, spl_3, samples_json, sample_count,
               after_spl_1, after_spl_2, after_spl_3, after_samples_json, is_improved,
               record_key, spec_snapshot_json
        FROM measurements
        """
    ).fetchall()

    updates = []
    for r in rows:
        rd = dict(r)
        # Convert samples_json to {"samples": ["1.95", ...], "sample_count": N}
        raw_sj = rd.get("samples_json") or ""
        need_sj = True
        str_list: List[str] = []
        if raw_sj:
            try:
                parsed = json.loads(raw_sj)
                if isinstance(parsed, dict) and "samples" in parsed and "sample_count" in parsed:
                    need_sj = False
                    str_list = [str(x) for x in parsed["samples"]]
                elif isinstance(parsed, list):
                    str_list = [str(to_decimal(x)) for x in parsed if to_decimal(x) is not None]
            except Exception:
                pass
        if not str_list:
            for k in ("spl_1", "spl_2", "spl_3"):
                d = to_decimal(rd.get(k))
                if d is not None:
                    str_list.append(str(d))

        new_sj = build_samples_json(str_list) if need_sj else raw_sj
        new_sc = len(str_list) if str_list else int(rd.get("sample_count") or 3)

        # After samples_json
        raw_aj = rd.get("after_samples_json") or ""
        new_aj = raw_aj
        if rd.get("is_improved") == 1:
            a_strs: List[str] = []
            need_aj = True
            if raw_aj:
                try:
                    ap = json.loads(raw_aj)
                    if isinstance(ap, dict) and "samples" in ap:
                        need_aj = False
                    elif isinstance(ap, list):
                        a_strs = [str(to_decimal(x)) for x in ap if to_decimal(x) is not None]
                except Exception:
                    pass
            if not a_strs and need_aj:
                for k in ("after_spl_1", "after_spl_2", "after_spl_3"):
                    d = to_decimal(rd.get(k))
                    if d is not None:
                        a_strs.append(str(d))
            if need_aj and a_strs:
                new_aj = build_samples_json(a_strs)

        # Record key
        rk = rd.get("record_key") or ""
        if not rk:
            rk = "|".join([
                (rd["measure_date"] or "").strip()[:10],
                (rd["model"] or "").strip(),
                (rd["item"] or "").strip(),
                (rd["process"] or "").strip(),
                (rd["shift"] or "").strip(),
                (rd["line"] or "").strip(),
                (rd["time_slot"] or "").strip(),
                (rd.get("machine") or "").strip(),
                (rd.get("needle") or "").strip(),
            ])

        # Backfill Spec Snapshot
        snap_raw = rd.get("spec_snapshot_json") or ""
        snap_src = "LIVE_SPEC"
        if not snap_raw:
            sp = spec_map.get((rd["model"], rd["item"], rd["process"]))
            if sp:
                snap_raw = json.dumps(_build_snapshot_dict(sp, "BACKFILLED_CURRENT_SPEC"), ensure_ascii=False)
                snap_src = "BACKFILLED_CURRENT_SPEC"

        if need_sj or (new_aj != raw_aj) or (rk != (rd.get("record_key") or "")) or (snap_raw != (rd.get("spec_snapshot_json") or "")):
            updates.append((new_sj, new_sc, new_aj, rk, snap_raw, snap_src, rd["id"]))

    if updates:
        conn.executemany(
            """
            UPDATE measurements
            SET samples_json=?, sample_count=?, after_samples_json=?, record_key=?, spec_snapshot_json=?, snapshot_source=?
            WHERE id=?
            """,
            updates,
        )


def _m002_up(conn):
    pk = "SERIAL PRIMARY KEY" if conn.is_pg else "INTEGER PRIMARY KEY AUTOINCREMENT"
    num_type = "DOUBLE PRECISION" if conn.is_pg else "REAL"

    _ensure_col(conn, "spec_history", "model_id", "TEXT DEFAULT ''")
    _ensure_col(conn, "spec_history", "item_id", "TEXT DEFAULT ''")
    _ensure_col(conn, "spec_history", "process_id", "TEXT DEFAULT ''")
    _ensure_col(conn, "spec_history", "nominal_value", num_type)
    _ensure_col(conn, "spec_history", "unit", "TEXT DEFAULT ''")
    _ensure_col(conn, "spec_history", "version", "INTEGER NOT NULL DEFAULT 1")
    _ensure_col(conn, "spec_history", "created_at", "TEXT DEFAULT ''")

    conn.execute(
        """
        UPDATE spec_history
        SET model_id = CASE WHEN model_id IS NULL OR model_id = '' THEN model ELSE model_id END,
            item_id = CASE WHEN item_id IS NULL OR item_id = '' THEN item ELSE item_id END,
            process_id = CASE WHEN process_id IS NULL OR process_id = '' THEN process ELSE process_id END,
            nominal_value = CASE WHEN nominal_value IS NULL THEN cl ELSE nominal_value END,
            created_at = CASE WHEN created_at IS NULL OR created_at = '' THEN changed_at ELSE created_at END
        """
    )

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS control_limit_history (
        id {pk},
        model_id TEXT NOT NULL,
        item_id TEXT NOT NULL,
        process_id TEXT NOT NULL,
        line TEXT NOT NULL DEFAULT 'ALL',
        machine TEXT NOT NULL DEFAULT 'ALL',
        shift TEXT NOT NULL DEFAULT 'ALL',
        chart_type TEXT NOT NULL DEFAULT 'I-MR',
        ucl {num_type},
        center_line {num_type},
        lcl {num_type},
        calculation_method TEXT NOT NULL DEFAULT 'I-MR',
        baseline_start_date TEXT DEFAULT '',
        baseline_end_date TEXT DEFAULT '',
        effective_date TEXT NOT NULL,
        version INTEGER NOT NULL DEFAULT 1,
        approval_status TEXT NOT NULL DEFAULT 'APPROVED',
        source_type TEXT NOT NULL DEFAULT 'MANUAL_APPROVED',
        created_by TEXT NOT NULL,
        created_at TEXT NOT NULL
    )
    """)

    cnt = conn.execute("SELECT COUNT(*) AS c FROM control_limit_history").fetchone()
    c_val = cnt["c"] if isinstance(cnt, dict) else cnt[0]
    if c_val == 0:
        now = datetime.now().isoformat(timespec="seconds")
        specs = conn.execute("SELECT * FROM master_specs").fetchall()
        for s in specs:
            sd = dict(s)
            if sd.get("ucl") is not None or sd.get("lcl") is not None or sd.get("cl") is not None:
                conn.execute(
                    """
                    INSERT INTO control_limit_history
                    (model_id, item_id, process_id, line, machine, shift, chart_type, ucl, center_line, lcl,
                     calculation_method, effective_date, version, approval_status, source_type, created_by, created_at)
                    VALUES (?, ?, ?, 'ALL', 'ALL', 'ALL', 'I-MR', ?, ?, ?, 'I-MR', '2026-01-01', 1, 'APPROVED', 'MANUAL_APPROVED', 'system@o-pms.local', ?)
                    """,
                    (sd["model"], sd["item"], sd["process"], sd.get("ucl"), sd.get("cl"), sd.get("lcl"), now),
                )


def _m003_up(conn):
    pk = "SERIAL PRIMARY KEY" if conn.is_pg else "INTEGER PRIMARY KEY AUTOINCREMENT"
    num_type = "DOUBLE PRECISION" if conn.is_pg else "REAL"

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS monitoring_projects (
        id {pk},
        project_code TEXT UNIQUE NOT NULL,
        name TEXT NOT NULL,
        model TEXT NOT NULL,
        customer_name TEXT NOT NULL DEFAULT 'Customer',
        is_active INTEGER NOT NULL DEFAULT 1,
        created_at TEXT NOT NULL
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS monitoring_batches (
        id {pk},
        project_id INTEGER NOT NULL,
        idempotency_key TEXT UNIQUE NOT NULL,
        policy TEXT NOT NULL,
        scope_json TEXT DEFAULT '',
        status TEXT NOT NULL DEFAULT 'COMPLETED',
        inserted_count INTEGER NOT NULL DEFAULT 0,
        updated_count INTEGER NOT NULL DEFAULT 0,
        skipped_count INTEGER NOT NULL DEFAULT 0,
        created_by TEXT NOT NULL,
        created_at TEXT NOT NULL
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS monitoring_dataset_versions (
        id {pk},
        project_id INTEGER NOT NULL,
        stage TEXT NOT NULL DEFAULT 'BEFORE',
        version_number INTEGER NOT NULL DEFAULT 1,
        source_batch_id INTEGER,
        status TEXT NOT NULL DEFAULT 'DRAFT',
        note TEXT DEFAULT '',
        created_by TEXT NOT NULL,
        created_at TEXT NOT NULL,
        UNIQUE(project_id, stage, version_number)
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS monitoring_records (
        id {pk},
        dataset_version_id INTEGER NOT NULL,
        data_stage TEXT NOT NULL DEFAULT 'BEFORE',
        source_system TEXT NOT NULL DEFAULT 'O-PMS-CHECK',
        source_record_id INTEGER,
        business_key TEXT NOT NULL,
        measure_date TEXT NOT NULL,
        model TEXT NOT NULL,
        item TEXT NOT NULL,
        process TEXT NOT NULL,
        shift TEXT NOT NULL,
        line TEXT NOT NULL,
        time_slot TEXT NOT NULL,
        machine TEXT NOT NULL DEFAULT '',
        needle TEXT NOT NULL DEFAULT '',
        samples_json TEXT NOT NULL,
        sample_count INTEGER NOT NULL DEFAULT 3,
        spl_1 {num_type},
        spl_2 {num_type},
        spl_3 {num_type},
        status TEXT NOT NULL DEFAULT 'OK',
        ng_details TEXT DEFAULT '',
        is_manual_edited INTEGER NOT NULL DEFAULT 0,
        measurement_sequence INTEGER NOT NULL DEFAULT 1,
        is_released INTEGER NOT NULL DEFAULT 0,
        created_by TEXT NOT NULL,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL,
        UNIQUE(dataset_version_id, business_key)
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS monitoring_spec_snapshots (
        id {pk},
        monitoring_record_id INTEGER NOT NULL,
        snapshot_json TEXT NOT NULL,
        snapshot_source TEXT NOT NULL DEFAULT 'LIVE_SPEC',
        created_at TEXT NOT NULL
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS monitoring_record_versions (
        id {pk},
        monitoring_record_id INTEGER NOT NULL,
        version_number INTEGER NOT NULL,
        samples_json TEXT NOT NULL,
        sample_count INTEGER NOT NULL DEFAULT 3,
        status TEXT NOT NULL,
        changed_by TEXT NOT NULL,
        change_reason TEXT DEFAULT '',
        changed_at TEXT NOT NULL
    )
    """)

    conn.execute("CREATE INDEX IF NOT EXISTS idx_mon_rec_date ON monitoring_records(dataset_version_id, measure_date)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_mon_rec_bkey ON monitoring_records(business_key)")

    # Ensure default project & dataset version v1 exist, and backfill existing customer rows if monitoring_records is empty
    now = datetime.now().isoformat(timespec="seconds")
    proj = conn.execute("SELECT id FROM monitoring_projects WHERE project_code = 'SO1C34_DEFAULT'").fetchone()
    if not proj:
        conn.execute(
            "INSERT INTO monitoring_projects (project_code, name, model, customer_name, is_active, created_at) VALUES ('SO1C34_DEFAULT', 'SO1C34 Customer Monitoring', 'SO1C34', 'Customer', 1, ?)",
            (now,),
        )
        proj = conn.execute("SELECT id FROM monitoring_projects WHERE project_code = 'SO1C34_DEFAULT'").fetchone()
    proj_id = proj["id"] if isinstance(proj, dict) else proj[0]

    dv = conn.execute(
        "SELECT id FROM monitoring_dataset_versions WHERE project_id=? AND stage='BEFORE' AND version_number=1",
        (proj_id,),
    ).fetchone()
    if not dv:
        conn.execute(
            "INSERT INTO monitoring_dataset_versions (project_id, stage, version_number, status, note, created_by, created_at) VALUES (?, 'BEFORE', 1, 'DRAFT', 'Initial migrated baseline', 'system@o-pms.local', ?)",
            (proj_id, now),
        )
        dv = conn.execute(
            "SELECT id FROM monitoring_dataset_versions WHERE project_id=? AND stage='BEFORE' AND version_number=1",
            (proj_id,),
        ).fetchone()
    dv_id = dv["id"] if isinstance(dv, dict) else dv[0]

    mcnt = conn.execute("SELECT COUNT(*) AS c FROM monitoring_records").fetchone()
    m_val = mcnt["c"] if isinstance(mcnt, dict) else mcnt[0]
    if m_val == 0:
        cust_rows = conn.execute("SELECT * FROM measurements WHERE system_scope = 'customer' ORDER BY id").fetchall()
        for r in cust_rows:
            rd = dict(r)
            bkey = rd.get("record_key") or "|".join([
                rd["measure_date"], rd["model"], rd["item"], rd["process"],
                rd["shift"], rd["line"], rd["time_slot"], rd.get("machine") or "", rd.get("needle") or ""
            ])
            # Ensure unique bkey within dataset_version_id even if legacy customer data had duplicates
            exists = conn.execute(
                "SELECT id FROM monitoring_records WHERE dataset_version_id=? AND business_key=?",
                (dv_id, bkey),
            ).fetchone()
            seq = 1
            if exists:
                seq = 2
                bkey = f"{bkey}#dup{rd['id']}"
            conn.execute(
                """
                INSERT INTO monitoring_records
                (dataset_version_id, data_stage, source_system, source_record_id, business_key,
                 measure_date, model, item, process, shift, line, time_slot, machine, needle,
                 samples_json, sample_count, spl_1, spl_2, spl_3, status, ng_details,
                 is_manual_edited, measurement_sequence, is_released, created_by, created_at, updated_at)
                VALUES (?, 'BEFORE', 'O-PMS-CHECK', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?, ?)
                """,
                (dv_id, rd.get("source_id") or rd["id"], bkey,
                 rd["measure_date"], rd["model"], rd["item"], rd["process"],
                 rd["shift"], rd["line"], rd["time_slot"], rd.get("machine") or "", rd.get("needle") or "",
                 rd.get("samples_json") or '{"samples":[],"sample_count":0}', int(rd.get("sample_count") or 3),
                 rd.get("spl_1"), rd.get("spl_2"), rd.get("spl_3"), rd["status"], rd.get("ng_details") or "",
                 int(rd.get("is_manual_edited") or 0), seq, rd.get("created_by") or "system", rd.get("created_at") or now, now),
            )


def _m004_up(conn):
    pk = "SERIAL PRIMARY KEY" if conn.is_pg else "INTEGER PRIMARY KEY AUTOINCREMENT"

    # production_plans: add plan_type, normalize machine='ALL' and item='' (no NULLs in UNIQUE key)
    _ensure_col(conn, "production_plans", "plan_type", "TEXT NOT NULL DEFAULT 'PLANNED_WORK'")
    conn.execute("UPDATE production_plans SET machine = 'ALL' WHERE machine IS NULL OR machine = ''")
    conn.execute("UPDATE production_plans SET item = '' WHERE item IS NULL")
    conn.execute("UPDATE production_plans SET plan_type = CASE WHEN is_active = 1 THEN 'PLANNED_WORK' ELSE 'PLANNED_OFF' END WHERE plan_type IS NULL OR plan_type = ''")

    # user_customer_access for Customer Viewer scoping
    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS user_customer_access (
        id {pk},
        user_id INTEGER NOT NULL,
        project_id INTEGER NOT NULL,
        customer_name TEXT NOT NULL DEFAULT 'Customer',
        can_view INTEGER NOT NULL DEFAULT 1,
        created_at TEXT NOT NULL,
        UNIQUE(user_id, project_id)
    )
    """)

    # audit_logs enhancements
    _ensure_col(conn, "audit_logs", "user_id", "INTEGER")
    _ensure_col(conn, "audit_logs", "entity_type", "TEXT DEFAULT ''")
    _ensure_col(conn, "audit_logs", "entity_id", "TEXT DEFAULT ''")
    _ensure_col(conn, "audit_logs", "request_id", "TEXT DEFAULT ''")
    _ensure_col(conn, "audit_logs", "ip_address", "TEXT DEFAULT ''")


def _m005_up(conn):
    pk = "SERIAL PRIMARY KEY" if conn.is_pg else "INTEGER PRIMARY KEY AUTOINCREMENT"
    blob_type = "BYTEA" if conn.is_pg else "BLOB"

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS monitoring_import_batches (
        id {pk},
        project_id INTEGER NOT NULL,
        dataset_version_id INTEGER NOT NULL,
        data_stage TEXT NOT NULL DEFAULT 'BEFORE',
        file_name TEXT NOT NULL,
        total_rows INTEGER NOT NULL DEFAULT 0,
        valid_rows INTEGER NOT NULL DEFAULT 0,
        ng_rows INTEGER NOT NULL DEFAULT 0,
        error_rows INTEGER NOT NULL DEFAULT 0,
        status TEXT NOT NULL DEFAULT 'COMMITTED',
        imported_by TEXT NOT NULL,
        imported_at TEXT NOT NULL
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS improvement_projects (
        id {pk},
        improvement_code TEXT UNIQUE NOT NULL,
        project_name TEXT NOT NULL,
        model TEXT NOT NULL,
        item TEXT NOT NULL,
        process TEXT NOT NULL,
        before_dataset_version_id INTEGER,
        after_dataset_version_id INTEGER,
        problem_description TEXT DEFAULT '',
        occurrence_reason TEXT DEFAULT '',
        root_cause TEXT DEFAULT '',
        corrective_action TEXT DEFAULT '',
        preventive_action TEXT DEFAULT '',
        owner TEXT DEFAULT '',
        start_date TEXT DEFAULT '',
        implementation_date TEXT DEFAULT '',
        verification_date TEXT DEFAULT '',
        verification_method TEXT DEFAULT '',
        verification_result TEXT DEFAULT '',
        status TEXT NOT NULL DEFAULT 'Open',
        created_by TEXT NOT NULL,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS improvement_evidences (
        id {pk},
        improvement_project_id INTEGER NOT NULL,
        file_name TEXT NOT NULL,
        storage_type TEXT NOT NULL DEFAULT 'DB_BLOB',
        storage_key TEXT NOT NULL,
        mime_type TEXT NOT NULL,
        file_size INTEGER NOT NULL,
        checksum_sha256 TEXT NOT NULL,
        content_blob {blob_type},
        uploaded_by TEXT NOT NULL,
        uploaded_at TEXT NOT NULL,
        is_active INTEGER NOT NULL DEFAULT 1
    )
    """)


def _m006_up(conn):
    pk = "SERIAL PRIMARY KEY" if conn.is_pg else "INTEGER PRIMARY KEY AUTOINCREMENT"
    blob_type = "BYTEA" if conn.is_pg else "BLOB"

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS customer_reports (
        id {pk},
        report_code TEXT NOT NULL,
        version_number INTEGER NOT NULL DEFAULT 1,
        project_id INTEGER NOT NULL,
        title TEXT NOT NULL,
        model TEXT NOT NULL,
        month TEXT NOT NULL,
        period_start TEXT DEFAULT '',
        period_end TEXT DEFAULT '',
        data_stage TEXT NOT NULL DEFAULT 'BEFORE',
        status TEXT NOT NULL DEFAULT 'Draft',
        created_by TEXT NOT NULL,
        reviewed_by TEXT DEFAULT '',
        approved_by TEXT DEFAULT '',
        released_by TEXT DEFAULT '',
        released_at TEXT DEFAULT '',
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL,
        UNIQUE(report_code, version_number)
    )
    """)

    conn.execute(f"""
    CREATE TABLE IF NOT EXISTS report_data_snapshots (
        id {pk},
        report_id INTEGER UNIQUE NOT NULL,
        snapshot_json TEXT NOT NULL,
        content_hash_sha256 TEXT NOT NULL,
        excel_blob {blob_type},
        pdf_blob {blob_type},
        created_at TEXT NOT NULL
    )
    """)

    conn.execute("""
    CREATE TABLE IF NOT EXISTS system_settings (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL,
        updated_by TEXT DEFAULT '',
        updated_at TEXT DEFAULT ''
    )
    """)
    now = datetime.now().isoformat(timespec="seconds")
    for k, v in [("evidence_max_bytes", "5242880"), ("spc_method_version", "O-PMS-SPC-v2.0")]:
        if not conn.execute("SELECT key FROM system_settings WHERE key=?", (k,)).fetchone():
            conn.execute("INSERT INTO system_settings (key, value, updated_by, updated_at) VALUES (?, ?, 'system', ?)", (k, v, now))


MIGRATIONS = [
    ("001", "decimal_samples_and_snapshots", _m001_up),
    ("002", "spec_and_control_limit_history", _m002_up),
    ("003", "monitoring_db_and_transfer", _m003_up),
    ("004", "production_plans_rbac_audit", _m004_up),
    ("005", "phase3_4_import_improvement", _m005_up),
    ("006", "customer_reports_and_settings", _m006_up),
]


def run_migrations(conn) -> List[str]:
    conn.execute("""
    CREATE TABLE IF NOT EXISTS schema_migrations (
        version TEXT PRIMARY KEY,
        name TEXT NOT NULL,
        applied_at TEXT NOT NULL
    )
    """)
    applied = {
        (r["version"] if isinstance(r, dict) else r[0])
        for r in conn.execute("SELECT version FROM schema_migrations").fetchall()
    }
    newly_applied = []
    now = datetime.now().isoformat(timespec="seconds")
    for ver, name, fn in MIGRATIONS:
        if ver not in applied:
            fn(conn)
            conn.execute(
                "INSERT INTO schema_migrations (version, name, applied_at) VALUES (?, ?, ?)",
                (ver, name, now),
            )
            newly_applied.append(f"{ver}_{name}")
    return newly_applied


def rollback_migration(conn, version: str):
    """Rollback helper for versioned migrations (006 -> 005 -> 004 -> 003 -> 002)."""
    if version == "006":
        conn.execute("DROP TABLE IF EXISTS system_settings")
        conn.execute("DROP TABLE IF EXISTS report_data_snapshots")
        conn.execute("DROP TABLE IF EXISTS customer_reports")
    elif version == "005":
        conn.execute("DROP TABLE IF EXISTS improvement_evidences")
        conn.execute("DROP TABLE IF EXISTS improvement_projects")
        conn.execute("DROP TABLE IF EXISTS monitoring_import_batches")
    elif version == "004":
        conn.execute("DROP TABLE IF EXISTS user_customer_access")
    elif version == "003":
        conn.execute("DROP TABLE IF EXISTS monitoring_record_versions")
        conn.execute("DROP TABLE IF EXISTS monitoring_spec_snapshots")
        conn.execute("DROP TABLE IF EXISTS monitoring_records")
        conn.execute("DROP TABLE IF EXISTS monitoring_dataset_versions")
        conn.execute("DROP TABLE IF EXISTS monitoring_batches")
        conn.execute("DROP TABLE IF EXISTS monitoring_projects")
    elif version == "002":
        conn.execute("DROP TABLE IF EXISTS control_limit_history")
    conn.execute("DELETE FROM schema_migrations WHERE version = ?", (version,))
