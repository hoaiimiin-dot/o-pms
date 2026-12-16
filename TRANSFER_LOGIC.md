# O-PMS Transfer Logic (`Check` → `Monitoring DB`)

## Business Key & Idempotency
- **Business Key:** `measure_date | model | item | process | shift | line | time_slot | machine | needle` (never uses measurement values).
- **Idempotency:** Every `POST /api/transfer` carries an `idempotency_key` stored in `monitoring_batches` (`UNIQUE`). Replaying the same key returns the cached batch result without duplicate writes.
- **Concurrency Control:** Uses `pg_advisory_xact_lock(9021042)` on PostgreSQL and `BEGIN IMMEDIATE` on SQLite, backed by `UNIQUE(dataset_version_id, business_key)`.

## 3 Transfer Policies
1. **`KEEP_EXISTING`**: Inserts only new `business_key` records; leaves all existing records untouched.
2. **`REPLACE_EXISTING`** (Default): Updates unlocked records after archiving the prior state to `monitoring_record_versions`. **Strictly forbids overwriting** records with `is_manual_edited = 1`, `is_released = 1`, or inside a `RELEASED` dataset version.
3. **`CREATE_NEW_VERSION`**: Creates a new `monitoring_dataset_versions` (`version_number + 1`) for the target `stage` (`BEFORE` or `AFTER`).

## Preview
`POST /api/transfer/preview` queries the live database and returns exact `to_insert`, `to_update`, `protected_count`, `skipped_existing`, and `skipped_ng` counts before execution.
