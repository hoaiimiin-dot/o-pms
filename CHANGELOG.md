# Changelog

## [v2.0.0] - 2026-12-16
### Phase 1 & 2
- Versioned migrations (`001`–`004`), `ENV=production` PostgreSQL guard, `create_admin.py`, and rollback guide.
- `Decimal`-safe `samples_json` (`1..20` samples), immutable Spec Snapshots, Soft Delete (`is_active`, `is_deleted`).
- Separated `spec_history` and `control_limit_history`.
- Independent Monitoring DB (`monitoring_projects`, `monitoring_batches`, `monitoring_dataset_versions`, `monitoring_records`, `monitoring_record_versions`) and concurrent/idempotent Transfer Engine.
- Normalized `production_plans` (`machine='ALL'`, `PLANNED_WORK`/`PLANNED_OFF`, `CHECK_ON_PLANNED_OFF`), 4-Role RBAC, and extended `audit_logs`.

### Phase 3 & 4
- 3 Excel templates (`check`, `monitoring_before`, `monitoring_after`) and Independent Monitoring Import with `IMPORT QUALITY VALIDATION`.
- `improvement_projects` (7-status lifecycle with Verification gate) and `improvement_evidences` (magic-byte + MIME validation, authenticated download).
- SPC Engine v2.0: stream-separated I-MR, `Cp/Cpk/Pp/Ppk`, Nelson Rules 1–3, Tukey Hinges Box Plot, Before/After comparison.

### Phase 5 & 6
- `openpyxl` perpendicular Step-Line transitions in `LineChart`.
- Unicode PDF report export (`fpdf2`) with Vietnamese & Korean support.
- Customer Report workflow (`Draft -> Review -> Approved -> Released`) with immutable `report_data_snapshots`, `Customer Viewer` scoping, and System Settings UI.
- Full 9-document architecture, schema, SPC, transfer, permission, test, and deployment documentation.
