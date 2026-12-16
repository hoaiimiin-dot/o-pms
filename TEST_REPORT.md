# O-PMS Test Report (Phases 1–6)

All automated tests were executed on isolated copies of `pqc_monitoring.db` (6,158 internal + 6,158 customer December 2026 rows):

1. **Migration Reconciliation (Phase 1–2):** Verified `001`–`004` applied cleanly; `internal=6158`, `customer=6158`, `monitoring_records=6158`, `backfilled_snapshots=12316`.
2. **Concurrent Transfer & Idempotency:** Verified 2 concurrent Admin `POST /api/transfer` threads produce `0` duplicate `(dataset_version_id, business_key)` rows; `idempotency_key` replay returns cached batch; `is_manual_edited=1` and `RELEASED` datasets are protected (`403`/skipped).
3. **Decimal Precision & Spec/Control Limit History:** Verified `0.1260` OK vs `0.1260000001` NG, rejection of 21-sample payloads, `effective_date` overlap blocking, and Soft Delete (`is_active=0`, `is_deleted=1`) without cascade data loss.
4. **SPC Mathematical Reference (Phase 3–4):** Verified `Mean=2.0`, `StdDev=0.0748`, `Sigma_Within=0.0355`, `Cp=3.01`, `Cpk=2.82`, `Pp=1.43`, `Ppk=1.34`, Nelson-3 `UNSTABLE -> Provisional`, within-stream I-MR separation, Tukey Hinges BoxPlot, 1-sided LSL, Zero Variation, and Empty Data (`ok_rate=None`).
5. **Import Quality Validation & Improvements:** Verified 3 templates, NG rows accepted while format errors blocked, Verification gate for `Verified`/`Closed`, and magic-byte + authenticated Evidence download.
6. **Final Production Acceptance (Phase 5–6):** Verified `openpyxl` perpendicular Step-Line `LineChart`, Unicode PDF generation (`VI` + `KO`), Customer Report `Draft -> Review -> Approved -> Released` immutability (`403` on tamper), `Customer Viewer` isolation via `user_customer_access`, and System Settings.
