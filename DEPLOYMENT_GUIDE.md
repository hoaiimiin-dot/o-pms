# O-PMS Production Deployment Guide (Render / PostgreSQL)

## 1. Required Environment Variables
- `ENV=production` (Enforces PostgreSQL `DATABASE_URL` and strong `PQC_SECRET_KEY`).
- `DATABASE_URL=postgresql://user:pass@host:5432/dbname?sslmode=require` (Neon / Supabase / Render PostgreSQL).
- `PQC_SECRET_KEY=<random-64-char-hex>` (Required in production; default dev key is rejected).
- `INIT_ADMIN_EMAIL` & `INIT_ADMIN_PASSWORD` (Used on first boot if `users` table is empty, or run `python create_admin.py --email ... --password ...`).
- `ALLOWED_ORIGINS=https://your-domain.onrender.com` (Optional CORS whitelist).
- `EVIDENCE_MAX_BYTES=5242880` (Optional max upload size in bytes, default 5MB).

## 2. Linux / Render Font Note for Unicode PDF
Ensure `fonts-noto-core` and `fonts-noto-cjk` are installed on the Linux container (or place `NotoSans-Regular.ttf`, `NotoSans-Bold.ttf`, `NotoSansKR-Regular.ttf`, `NotoSansKR-Bold.ttf` in `static/fonts/`).

## 3. Start Command
```bash
uvicorn main:app --host 0.0.0.0 --port $PORT
```
