# O-PMS User Permission Matrix (RBAC)

| Feature / Endpoint | `admin` | `qa_manager` | `pqc_operator` | `customer_viewer` |
|---|---|---|---|---|
| View Check & Dashboard | Full | Per `perm_check` | Per `perm_check` | Forbidden (`403`) |
| Entry / Edit Check Data | Full | Per `perm_check` | Per `perm_check` | Forbidden (`403`) |
| View Data Monitoring | Full | Per `perm_monitoring` | Per `perm_monitoring` | Released Only (via `user_customer_access`) |
| Edit Data Monitoring / Import | Full | Per `perm_monitoring` | Per `perm_monitoring` | Forbidden (`403`) |
| Manage Specs & Control Limits | Full | Full | Read-Only | Read-Only |
| Improvement & Evidences | Full | Full | Read-Only | Read-Only |
| Customer Report Workflow | Full | Full | Read-Only | Download `Released` (Scoped) |
| **Transfer (`Check -> Monitoring`)** | **Allowed** | Forbidden (`403`) | Forbidden (`403`) | Forbidden (`403`) |
| **User Management & Audit Log** | **Allowed** | Forbidden (`403`) | Forbidden (`403`) | Forbidden (`403`) |
| **System Settings** | **Allowed** | Forbidden (`403`) | Forbidden (`403`) | Forbidden (`403`) |
