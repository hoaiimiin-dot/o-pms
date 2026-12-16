# O-PMS System Architecture

## Overview
**O-PMS (Optrontec Vina PQC Monitoring System)** is a full-stack Quality Control & Statistical Process Control (SPC) web application built on **FastAPI (Python 3.11)**, **PostgreSQL** (Production) / **SQLite** (Local Dev/Test), **openpyxl**, **fpdf2**, and a single-page **Tailwind CSS + Chart.js 4.4.3** frontend (`static/index.html`).

## Core Modules
- **`database.py`**: Unified PostgreSQL/SQLite connection wrapper, `ENV=production` guard, `Decimal`-safe sample extraction, immutable Spec Snapshot builder.
- **`migrations.py`**: Versioned schema migrations (`001`–`006`) tracked in `schema_migrations` with rollback support.
- **`spc_engine.py`**: `Python Decimal` SPC engine (`evaluate_ok_ng`, `calc_cpk_imr`, `compute_spc_capability_and_stability` with Nelson Rules 1–3, `compute_boxplot` Tukey Hinges, `compare_before_after`).
- **`excel_io.py`**: Dynamic `SPL_1..SPL_N` templates (Check, Monitoring Before, Monitoring After), Import Quality Validation parser, and native `openpyxl` `LineChart` with perpendicular Step-Line transitions.
- **`pdf_io.py`**: Unicode PDF report generator (`fpdf2`) with Vietnamese & Korean TTF font embedding and fallback.
- **`main.py`**: FastAPI REST APIs, 4-Role RBAC, Idempotent/Concurrent Transfer Engine, Improvement & Evidences vault, Customer Report Workflow (`Draft -> Review -> Approved -> Released`), and Audit Logging.
