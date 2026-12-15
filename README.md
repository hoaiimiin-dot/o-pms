# PQC Monitoring System (Bond Auto & Push Test)

Hệ thống quản lý dữ liệu PQC theo tháng, hỗ trợ nhập liệu qua Excel đơn giản, phán định OK/NG tự động, tính Cpk (I-MR), quản lý Spec có Audit Log, quản lý người dùng và xuất file Excel chuẩn kèm biểu đồ `LineChart`.

## Tài khoản mặc định
- **Admin:** `admin@pqc.local` / `Admin@123`
- **Operator (PQC):** `pqc@pqc.local` / `Pqc@123`

## 1. Chạy trên máy (Local)
```bash
pip install -r requirements.txt
uvicorn main:app --reload --port 8000
```
Mở trình duyệt tại `http://localhost:8000`.

## 2. Deploy miễn phí ra link web (Render.com hoặc Replit)
- **Cách A (Render Free):** Upload thư mục này lên GitHub -> vào [Render.com](https://render.com) -> **New +** -> **Blueprint** (hoặc **Web Service**) -> chọn repo -> Render tự đọc `render.yaml` và cấp link `https://pqc-monitoring-app.onrender.com`.
- **Cách B (Replit Free):** Tạo Python Repl -> Upload các file vào -> Bấm **Run** / **Deploy** để nhận link `.replit.app`.

> **Lưu ý:** Khi deploy miễn phí trên Render Free, SQLite local có thể reset khi server ngủ. Để lưu dữ liệu vĩnh viễn trên Render, bạn có thể gắn thêm 1 Persistent Disk hoặc đổi chuỗi kết nối sang PostgreSQL miễn phí (Supabase/Neon).
