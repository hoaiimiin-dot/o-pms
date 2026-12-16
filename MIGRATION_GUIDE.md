# O-PMS Migration Guide

## Versioned Migrations (`migrations.py`)
Migrations execute automatically and idempotently during `init_db()` and are recorded in `schema_migrations`:
- `001_decimal_samples_and_snapshots`: Backfills `samples_json` (`{"samples": [...], "sample_count": N}`), `record_key`, and `spec_snapshot_json` (`BACKFILLED_CURRENT_SPEC`).
- `002_spec_and_control_limit_history`: Separates `spec_history` (`nominal_value`) and creates `control_limit_history`.
- `003_monitoring_db_and_transfer`: Creates independent Monitoring DB tables and backfills `customer` rows into `monitoring_records` without foreign keys to `measurements`.
- `004_production_plans_rbac_audit`: Normalizes `production_plans` (`machine='ALL'`, `plan_type`), creates `user_customer_access`, and extends `audit_logs`.
- `005_phase3_4_import_improvement`: Creates `monitoring_import_batches`, `improvement_projects`, `improvement_evidences`.
- `006_customer_reports_and_settings`: Creates `customer_reports`, `report_data_snapshots`, `system_settings`.

## Rollback
See [MIGRATIONS_ROLLBACK.md](file:///c:/Users/OPTRONTEC/Downloads/PQC-Monitoring/MIGRATIONS_ROLLBACK.md) for backup & `rollback_migration(conn, version)` instructions.
