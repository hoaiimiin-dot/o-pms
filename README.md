# O-PMS — PQC Monitoring System (Bond Auto & Push Test)

Hệ thống quản lý dữ liệu PQC theo ngày/tuần/tháng, hỗ trợ import/export Excel chuẩn kèm biểu đồ `LineChart`, phán định 3 mức **OK / Warning (UCL-LCL) / NG (USL-LSL)**, quản lý Spec có Audit Log, và luồng **Before / After** xử lý NG.

## 1. Chạy trên máy (Local)
```bash
pip install -r requirements.txt
uvicorn main:app --host 0.0.0.0 --port 8000
```
Mở trình duyệt tại `http://localhost:8000`. Khi không có biến môi trường `DATABASE_URL`, hệ thống tự động dùng SQLite cục bộ (`pqc_monitoring.db`).

## 2. Lưu trữ dữ liệu vĩnh viễn trên Render Free (PostgreSQL miễn phí)
Mặc định trên gói Render Free, ổ đĩa cục bộ (`pqc_monitoring.db`) sẽ bị reset khi server ngủ hoặc re-deploy. Để **lưu dữ liệu vĩnh viễn**:
1. Tạo 1 database PostgreSQL miễn phí trên **[Neon.tech](https://neon.tech)** hoặc **[Supabase.com](https://supabase.com)** và copy chuỗi kết nối **`DATABASE_URL`** (dạng `postgresql://user:password@host/dbname?sslmode=require`).
2. Vào **Render Dashboard → chọn service `o-pms` → Environment → Add Environment Variable**:
   - **Key:** `DATABASE_URL` | **Value:** chuỗi `postgresql://...` từ Neon/Supabase (bắt buộc để lưu dữ liệu vĩnh viễn, không bị reset về SQLite tạm thời).
   - **Key:** `ENV` | **Value:** `production`
   - **Key:** `PQC_SECRET_KEY` | **Value:** chuỗi bí mật ngẫu nhiên (64 ký tự).
   - **Key:** `INIT_ADMIN_EMAIL` & `INIT_ADMIN_PASSWORD` (hoặc chạy `python create_admin.py --email ... --password ...`).
3. Bấm **Save Changes** — Render sẽ tự khởi động lại, chạy Migration có phiên bản (`001`–`006`), và đánh dấu cờ `system_flags.initial_dec_seed_done = 1` để không bao giờ ghi đè dữ liệu vận hành.
