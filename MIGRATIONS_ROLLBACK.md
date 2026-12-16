# O-PMS Database Migrations & Rollback Guide

## Versioned Migrations (`migrations.py`)
Migrations are tracked in the `schema_migrations` table and executed idempotently in order:
- `001_decimal_samples_and_snapshots`: Adds `Decimal`-safe `samples_json` (`{"samples": [...], "sample_count": N}`), `sample_count`, `spec_snapshot_json` (`BACKFILLED_CURRENT_SPEC`), `is_active`, `is_deleted`, and `record_key`.
- `002_spec_and_control_limit_history`: Separates `spec_history` (`USL`, `nominal_value`, `LSL`) from `control_limit_history` (`UCL`, `center_line`, `LCL`, `source_type`, `approval_status`).
- `003_monitoring_db_and_transfer`: Creates independent Monitoring DB tables (`monitoring_projects`, `monitoring_batches`, `monitoring_dataset_versions`, `monitoring_records`, `monitoring_spec_snapshots`, `monitoring_record_versions`) and backfills `customer` records without foreign keys to `measurements`.
- `004_production_plans_rbac_audit`: Adds `plan_type` (`PLANNED_WORK` | `PLANNED_OFF`) with non-NULL normalized `machine='ALL'`, `user_customer_access`, and extended `audit_logs`.

## Production Environment Setup
1. Set `ENV=production` and `DATABASE_URL=postgresql://...` (Neon/Supabase/Render PostgreSQL).
2. Set `INIT_ADMIN_EMAIL` and `INIT_ADMIN_PASSWORD` (or run `python create_admin.py --email ... --password ...`).
3. Start the app (`uvicorn main:app --host 0.0.0.0 --port $PORT`).

## Rollback Procedure
Always take a DB backup/snapshot before rolling back (`pg_dump $DATABASE_URL > backup.sql`).
To roll back a specific migration version (in reverse order `004` -> `003` -> `002`):
```python
from database import get_conn
from migrations import rollback_migration
conn = get_conn()
rollback_migration(conn, "004")
conn.commit()
conn.close()
```
