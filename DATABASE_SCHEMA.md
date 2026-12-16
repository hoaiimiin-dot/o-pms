# O-PMS Database Schema

## 1. Master & History Tables
- `master_specs`: Dynamic `model`, `item_group`, `item`, `process`, `sample_count` (1..20), `is_active` (Soft Delete), `version`.
- `spec_history`: Engineering specification limits (`usl`, `nominal_value`, `lsl`, `effective_date`, `version`).
- `control_limit_history`: Statistical control limits (`ucl`, `center_line`, `lcl`, `line`, `machine`, `shift`, `source_type`, `approval_status`, `effective_date`).

## 2. Check & Plan Tables
- `measurements`: `samples_json` (`{"samples": ["..."], "sample_count": N}`), `after_samples_json`, `spec_snapshot_json`, `snapshot_source`, `record_key`, `is_deleted` (Soft Delete).
- `production_plans`: `plan_date`, `model`, `item`, `process`, `line`, `shift`, `machine` (normalized `'ALL'`), `plan_type` (`PLANNED_WORK` | `PLANNED_OFF`), `UNIQUE(plan_date, model, process, line, shift, machine)`.
- `daily_work_status`: Working/Off/Maintenance day overrides.

## 3. Independent Monitoring DB
- `monitoring_projects`, `monitoring_batches` (`idempotency_key UNIQUE`), `monitoring_dataset_versions` (`stage`, `version_number`, `status`), `monitoring_records` (`UNIQUE(dataset_version_id, business_key)`), `monitoring_spec_snapshots`, `monitoring_record_versions`, `monitoring_import_batches`.

## 4. Improvement, Reports & Governance
- `improvement_projects`, `improvement_evidences` (`sha256`, MIME/signature checked).
- `customer_reports`, `report_data_snapshots` (`content_hash_sha256`, frozen Excel/PDF blobs).
- `users`, `user_customer_access`, `audit_logs` (`request_id`, `ip_address`, `entity_type`, `entity_id`), `system_settings`, `schema_migrations`.
