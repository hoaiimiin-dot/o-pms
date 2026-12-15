import os
import calendar
from datetime import datetime, timedelta
from typing import Optional, List
from fastapi import FastAPI, Request, Response, Depends, HTTPException, UploadFile, File, Query
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from itsdangerous import URLSafeTimedSerializer, BadSignature, SignatureExpired

from database import get_conn, init_db, hash_password, verify_password
from spc_engine import evaluate_ok_ng, compute_daily_and_monthly_stats, calc_cpk_imr
from excel_io import generate_import_template_bytes, parse_import_excel, export_monitoring_excel

SECRET_KEY = os.environ.get("PQC_SECRET_KEY", "pqc-monitoring-dev-secret-change-in-prod")
SERIALIZER = URLSafeTimedSerializer(SECRET_KEY)
COOKIE_NAME = "pqc_session"

app = FastAPI(title="O-PMS — PQC Monitoring System")
init_db()


# ---------- Auth Helpers ----------
def get_current_user(request: Request):
    token = request.cookies.get(COOKIE_NAME)
    if not token:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập.")
    try:
        data = SERIALIZER.loads(token, max_age=86400 * 7)
    except (BadSignature, SignatureExpired):
        raise HTTPException(status_code=401, detail="Phiên đăng nhập hết hạn.")

    conn = get_conn()
    user = conn.execute("SELECT id, email, full_name, role, is_active FROM users WHERE id = ?", (data["uid"],)).fetchone()
    conn.close()
    if not user or not user["is_active"]:
        raise HTTPException(status_code=401, detail="Tài khoản không tồn tại hoặc đã bị khóa.")
    return dict(user)


def require_admin(user=Depends(get_current_user)):
    if user["role"] != "admin":
        raise HTTPException(status_code=403, detail="Chỉ Admin mới có quyền thực hiện thao tác này.")
    return user


def log_audit(conn, user, action: str, target_type: str, target_name: str, old_val: str, new_val: str, reason: str = ""):
    conn.execute(
        """
        INSERT INTO audit_logs (changed_at, user_email, user_name, action, target_type, target_name, old_value, new_value, reason)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (datetime.now().isoformat(timespec="seconds"), user["email"], user["full_name"], action, target_type, target_name, old_val, new_val, reason),
    )


# ---------- Pydantic Schemas ----------
class RegisterReq(BaseModel):
    email: str
    full_name: str
    password: str


class LoginReq(BaseModel):
    email: str
    password: str


class UserCreateReq(BaseModel):
    email: str
    full_name: str
    password: str
    role: str = "operator"


class UserUpdateReq(BaseModel):
    full_name: str
    role: str
    is_active: int
    password: Optional[str] = None


class SpecReq(BaseModel):
    model: str
    item_group: str
    item: str
    process: str
    spec_type: str = "2-sided"
    spec_text: Optional[str] = ""
    usl: Optional[float] = None
    cl: Optional[float] = None
    lsl: float
    ucl: Optional[float] = None
    lcl: Optional[float] = None
    unit: str
    measure_machine: str
    lines_csv: str = "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6"
    machines_csv: str = "MC1,MC2"
    needles_csv: str = "#1,#2"
    reason: str = ""


class MeasurementReq(BaseModel):
    measure_date: str
    model: str
    item: str
    process: str
    shift: str
    line: str
    time_slot: str
    machine: str = ""
    needle: str = ""
    spl_1: Optional[float] = None
    spl_2: Optional[float] = None
    spl_3: Optional[float] = None


class AfterMeasurementReq(BaseModel):
    after_spl_1: Optional[float] = None
    after_spl_2: Optional[float] = None
    after_spl_3: Optional[float] = None
    action_note: str = ""


class ImportConfirmReq(BaseModel):
    rows: List[MeasurementReq]


# ---------- UI Route ----------
@app.get("/", response_class=HTMLResponse)
def serve_home():
    html_path = os.path.join(os.path.dirname(__file__), "static", "index.html")
    with open(html_path, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read())


# ---------- Auth Endpoints ----------
@app.post("/api/auth/register")
def register(req: RegisterReq, response: Response):
    conn = get_conn()
    if conn.execute("SELECT id FROM users WHERE email = ?", (req.email.strip().lower(),)).fetchone():
        conn.close()
        raise HTTPException(status_code=400, detail="Email đã tồn tại.")
    now = datetime.now().isoformat(timespec="seconds")
    email_clean = req.email.strip().lower()
    conn.execute(
        "INSERT INTO users (email, full_name, password_hash, role, is_active, created_at) VALUES (?, ?, ?, 'operator', 1, ?)",
        (email_clean, req.full_name.strip(), hash_password(req.password), now),
    )
    conn.commit()
    row_u = conn.execute("SELECT id FROM users WHERE email = ?", (email_clean,)).fetchone()
    uid = row_u["id"]
    conn.close()
    token = SERIALIZER.dumps({"uid": uid})
    response.set_cookie(COOKIE_NAME, token, httponly=True, samesite="lax", max_age=86400 * 7)
    return {"ok": True, "user": {"id": uid, "email": email_clean, "full_name": req.full_name.strip(), "role": "operator"}}


@app.post("/api/auth/login")
def login(req: LoginReq, response: Response):
    conn = get_conn()
    user = conn.execute("SELECT * FROM users WHERE email = ?", (req.email.strip().lower(),)).fetchone()
    conn.close()
    if not user or not verify_password(req.password, user["password_hash"]):
        raise HTTPException(status_code=401, detail="Sai email hoặc mật khẩu.")
    if not user["is_active"]:
        raise HTTPException(status_code=403, detail="Tài khoản đã bị khóa.")
    token = SERIALIZER.dumps({"uid": user["id"]})
    response.set_cookie(COOKIE_NAME, token, httponly=True, samesite="lax", max_age=86400 * 7)
    return {"ok": True, "user": {"id": user["id"], "email": user["email"], "full_name": user["full_name"], "role": user["role"]}}


@app.post("/api/auth/logout")
def logout(response: Response):
    response.delete_cookie(COOKIE_NAME)
    return {"ok": True}


@app.get("/api/auth/me")
def me(user=Depends(get_current_user)):
    return {"user": user}


# ---------- User Management (Admin) ----------
@app.get("/api/users")
def list_users(admin=Depends(require_admin)):
    conn = get_conn()
    rows = conn.execute("SELECT id, email, full_name, role, is_active, created_at FROM users ORDER BY id").fetchall()
    conn.close()
    return {"users": [dict(r) for r in rows]}


@app.post("/api/users")
def create_user(req: UserCreateReq, admin=Depends(require_admin)):
    conn = get_conn()
    email = req.email.strip().lower()
    if conn.execute("SELECT id FROM users WHERE email = ?", (email,)).fetchone():
        conn.close()
        raise HTTPException(status_code=400, detail="Email đã tồn tại.")
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        "INSERT INTO users (email, full_name, password_hash, role, is_active, created_at) VALUES (?, ?, ?, ?, 1, ?)",
        (email, req.full_name.strip(), hash_password(req.password), req.role, now),
    )
    log_audit(conn, admin, "CREATE", "USER", email, "", f"name={req.full_name}, role={req.role}", "Admin tạo tài khoản")
    conn.commit()
    conn.close()
    return {"ok": True}


@app.put("/api/users/{uid}")
def update_user(uid: int, req: UserUpdateReq, admin=Depends(require_admin)):
    conn = get_conn()
    old = conn.execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy người dùng.")
    if req.password:
        conn.execute(
            "UPDATE users SET full_name=?, role=?, is_active=?, password_hash=? WHERE id=?",
            (req.full_name.strip(), req.role, req.is_active, hash_password(req.password), uid),
        )
    else:
        conn.execute(
            "UPDATE users SET full_name=?, role=?, is_active=? WHERE id=?",
            (req.full_name.strip(), req.role, req.is_active, uid),
        )
    log_audit(
        conn, admin, "UPDATE", "USER", old["email"],
        f"name={old['full_name']}, role={old['role']}, active={old['is_active']}",
        f"name={req.full_name}, role={req.role}, active={req.is_active}",
        "Cập nhật tài khoản"
    )
    conn.commit()
    conn.close()
    return {"ok": True}


@app.delete("/api/users/{uid}")
def delete_user(uid: int, admin=Depends(require_admin)):
    if uid == admin["id"]:
        raise HTTPException(status_code=400, detail="Không thể tự xóa tài khoản đang đăng nhập.")
    conn = get_conn()
    old = conn.execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy người dùng.")
    conn.execute("DELETE FROM users WHERE id = ?", (uid,))
    log_audit(conn, admin, "DELETE", "USER", old["email"], f"role={old['role']}", "", "Xóa người dùng")
    conn.commit()
    conn.close()
    return {"ok": True}


# ---------- Master Specs & Audit Log ----------
@app.get("/api/specs")
def list_specs(user=Depends(get_current_user)):
    conn = get_conn()
    rows = conn.execute("SELECT * FROM master_specs ORDER BY item_group, model, process").fetchall()
    conn.close()
    return {"specs": [dict(r) for r in rows]}


@app.post("/api/specs")
def create_spec(req: SpecReq, admin=Depends(require_admin)):
    conn = get_conn()
    if conn.execute("SELECT id FROM master_specs WHERE model=? AND item=? AND process=?", (req.model, req.item, req.process)).fetchone():
        conn.close()
        raise HTTPException(status_code=400, detail="Cấu hình Model / Item / Công đoạn này đã tồn tại.")
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        INSERT INTO master_specs
        (model, item_group, item, process, spec_type, spec_text, usl, cl, lsl, ucl, lcl, unit, measure_machine, lines_csv, machines_csv, needles_csv, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (req.model.strip(), req.item_group, req.item.strip(), req.process.strip(), req.spec_type, req.spec_text,
         req.usl, req.cl, req.lsl, req.ucl, req.lcl, req.unit.strip(), req.measure_machine.strip(),
         req.lines_csv, req.machines_csv, req.needles_csv, now),
    )
    new_val = f"Spec={req.spec_text} (USL={req.usl}, CL={req.cl}, LSL={req.lsl}, UCL={req.ucl}, LCL={req.lcl}, {req.unit})"
    log_audit(conn, admin, "CREATE", "SPEC", f"{req.model} | {req.item} | {req.process}", "", new_val, req.reason or "Thêm mới cấu hình")
    conn.commit()
    conn.close()
    return {"ok": True}


@app.put("/api/specs/{sid}")
def update_spec(sid: int, req: SpecReq, admin=Depends(require_admin)):
    conn = get_conn()
    old = conn.execute("SELECT * FROM master_specs WHERE id = ?", (sid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy cấu hình.")
    if not req.reason.strip():
        conn.close()
        raise HTTPException(status_code=400, detail="Vui lòng nhập Lý do thay đổi Spec.")
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        UPDATE master_specs
        SET model=?, item_group=?, item=?, process=?, spec_type=?, spec_text=?, usl=?, cl=?, lsl=?, ucl=?, lcl=?, unit=?, measure_machine=?, lines_csv=?, machines_csv=?, needles_csv=?, updated_at=?
        WHERE id=?
        """,
        (req.model.strip(), req.item_group, req.item.strip(), req.process.strip(), req.spec_type, req.spec_text,
         req.usl, req.cl, req.lsl, req.ucl, req.lcl, req.unit.strip(), req.measure_machine.strip(),
         req.lines_csv, req.machines_csv, req.needles_csv, now, sid),
    )
    old_val = f"Spec={old['spec_text']} (USL={old['usl']}, CL={old['cl']}, LSL={old['lsl']}, UCL={old.get('ucl')}, LCL={old.get('lcl')}, {old['unit']})"
    new_val = f"Spec={req.spec_text} (USL={req.usl}, CL={req.cl}, LSL={req.lsl}, UCL={req.ucl}, LCL={req.lcl}, {req.unit})"
    log_audit(conn, admin, "UPDATE", "SPEC", f"{req.model} | {req.item} | {req.process}", old_val, new_val, req.reason.strip())
    conn.commit()
    conn.close()
    return {"ok": True}


@app.delete("/api/specs/{sid}")
def delete_spec(sid: int, reason: str = Query(""), admin=Depends(require_admin)):
    conn = get_conn()
    old = conn.execute("SELECT * FROM master_specs WHERE id = ?", (sid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy cấu hình.")
    conn.execute("DELETE FROM master_specs WHERE id = ?", (sid,))
    old_val = f"Spec={old['spec_text']} (USL={old['usl']}, LSL={old['lsl']})"
    log_audit(conn, admin, "DELETE", "SPEC", f"{old['model']} | {old['item']} | {old['process']}", old_val, "", reason or "Xóa cấu hình")
    conn.commit()
    conn.close()
    return {"ok": True}


@app.get("/api/audit-logs")
def list_audit_logs(user=Depends(get_current_user)):
    conn = get_conn()
    rows = conn.execute("SELECT * FROM audit_logs ORDER BY id DESC LIMIT 300").fetchall()
    conn.close()
    return {"logs": [dict(r) for r in rows]}


# ---------- Measurements, Import & OK/NG ----------
@app.get("/api/import-template")
def download_import_template(user=Depends(get_current_user)):
    conn = get_conn()
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs ORDER BY item_group, process").fetchall()]
    conn.close()
    xlsx_bytes = generate_import_template_bytes(specs)
    return StreamingResponse(
        iter([xlsx_bytes]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="PQC_Simple_Import_Template.xlsx"'},
    )


@app.post("/api/import/preview")
async def preview_import(file: UploadFile = File(...), user=Depends(get_current_user)):
    content = await file.read()
    conn = get_conn()
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs").fetchall()]
    conn.close()
    spec_map = {(s["model"], s["item"], s["process"]): s for s in specs}
    result = parse_import_excel(content, spec_map)
    return result


@app.post("/api/import/confirm")
def confirm_import(req: ImportConfirmReq, user=Depends(get_current_user)):
    conn = get_conn()
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs").fetchall()]
    spec_map = {(s["model"], s["item"], s["process"]): s for s in specs}
    now = datetime.now().isoformat(timespec="seconds")
    inserted = 0
    ng_count = 0

    for row in req.rows:
        sp = spec_map.get((row.model, row.item, row.process))
        if not sp:
            continue
        status, ng_details = evaluate_ok_ng(
            [row.spl_1, row.spl_2, row.spl_3],
            sp["spec_type"], sp["usl"], sp["lsl"], sp.get("ucl"), sp.get("lcl")
        )
        if status == "NG":
            ng_count += 1
        conn.execute(
            """
            INSERT INTO measurements
            (measure_date, model, item, process, shift, line, time_slot, machine, needle, spl_1, spl_2, spl_3, status, ng_details, created_by, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (row.measure_date, row.model, row.item, row.process, row.shift, row.line, row.time_slot,
             row.machine, row.needle, row.spl_1, row.spl_2, row.spl_3, status, ng_details, user["email"], now),
        )
        inserted += 1

    conn.commit()
    conn.close()
    return {"ok": True, "inserted": inserted, "ng_count": ng_count}


@app.post("/api/measurements")
def add_single_measurement(req: MeasurementReq, user=Depends(get_current_user)):
    conn = get_conn()
    sp = conn.execute(
        "SELECT * FROM master_specs WHERE model=? AND item=? AND process=?",
        (req.model, req.item, req.process),
    ).fetchone()
    if not sp:
        conn.close()
        raise HTTPException(status_code=400, detail="Không tìm thấy Spec cho Model/Item/Công đoạn đã chọn.")
    status, ng_details = evaluate_ok_ng(
        [req.spl_1, req.spl_2, req.spl_3],
        sp["spec_type"], sp["usl"], sp["lsl"], sp["ucl"], sp["lcl"]
    )
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        INSERT INTO measurements
        (measure_date, model, item, process, shift, line, time_slot, machine, needle, spl_1, spl_2, spl_3, status, ng_details, created_by, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot,
         req.machine, req.needle, req.spl_1, req.spl_2, req.spl_3, status, ng_details, user["email"], now),
    )
    conn.commit()
    conn.close()
    return {"ok": True, "status": status, "ng_details": ng_details}


@app.get("/api/measurements")
def list_measurements(
    month: Optional[str] = Query(None),
    model: Optional[str] = Query(None),
    item: Optional[str] = Query(None),
    process: Optional[str] = Query(None),
    status: Optional[str] = Query(None),
    line: Optional[str] = Query(None),
    shift: Optional[str] = Query(None),
    machine: Optional[str] = Query(None),
    needle: Optional[str] = Query(None),
    user=Depends(get_current_user),
):
    conn = get_conn()
    q = "SELECT * FROM measurements WHERE 1=1"
    params = []
    if month:
        q += " AND substr(measure_date, 1, 7) = ?"
        params.append(month)
    if model:
        q += " AND model = ?"
        params.append(model)
    if item:
        q += " AND item = ?"
        params.append(item)
    if process:
        q += " AND process = ?"
        params.append(process)
    if status:
        q += " AND status = ?"
        params.append(status)
    if line:
        q += " AND line = ?"
        params.append(line)
    if shift:
        q += " AND shift = ?"
        params.append(shift)
    if machine:
        q += " AND machine = ?"
        params.append(machine)
    if needle:
        q += " AND needle = ?"
        params.append(needle)
    q += " ORDER BY measure_date DESC, id DESC LIMIT 500"
    rows = conn.execute(q, params).fetchall()
    conn.close()
    return {"measurements": [dict(r) for r in rows]}


@app.put("/api/measurements/{mid}")
def update_measurement(mid: int, req: MeasurementReq, user=Depends(get_current_user)):
    conn = get_conn()
    old = conn.execute("SELECT * FROM measurements WHERE id = ?", (mid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy dữ liệu đo.")
    sp = conn.execute(
        "SELECT * FROM master_specs WHERE model=? AND item=? AND process=?",
        (req.model, req.item, req.process),
    ).fetchone()
    if not sp:
        conn.close()
        raise HTTPException(status_code=400, detail="Không tìm thấy Spec cho Model/Item/Công đoạn đã chọn.")
    status, ng_details = evaluate_ok_ng(
        [req.spl_1, req.spl_2, req.spl_3],
        sp["spec_type"], sp["usl"], sp["lsl"], sp["ucl"], sp["lcl"]
    )
    conn.execute(
        """
        UPDATE measurements
        SET measure_date=?, model=?, item=?, process=?, shift=?, line=?, time_slot=?,
            machine=?, needle=?, spl_1=?, spl_2=?, spl_3=?, status=?, ng_details=?
        WHERE id=?
        """,
        (req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot,
         req.machine, req.needle, req.spl_1, req.spl_2, req.spl_3, status, ng_details, mid),
    )
    old_val = f"{old['measure_date']} | {old['item']} | {old['process']} | SPL=[{old['spl_1']},{old['spl_2']},{old['spl_3']}] -> {old['status']}"
    new_val = f"{req.measure_date} | {req.item} | {req.process} | SPL=[{req.spl_1},{req.spl_2},{req.spl_3}] -> {status}"
    log_audit(conn, user, "UPDATE", "MEASUREMENT", f"ID#{mid} {req.process}", old_val, new_val, "Chỉnh sửa dữ liệu đo")
    conn.commit()
    conn.close()
    return {"ok": True, "status": status, "ng_details": ng_details}


@app.put("/api/measurements/{mid}/after")
def update_measurement_after(mid: int, req: AfterMeasurementReq, user=Depends(get_current_user)):
    conn = get_conn()
    old = conn.execute("SELECT * FROM measurements WHERE id = ?", (mid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy dữ liệu đo.")
    sp = conn.execute(
        "SELECT * FROM master_specs WHERE model=? AND item=? AND process=?",
        (old["model"], old["item"], old["process"]),
    ).fetchone()
    if not sp:
        conn.close()
        raise HTTPException(status_code=400, detail="Không tìm thấy Spec cho công đoạn này.")
    after_status, after_ng = evaluate_ok_ng(
        [req.after_spl_1, req.after_spl_2, req.after_spl_3],
        sp["spec_type"], sp["usl"], sp["lsl"], sp["ucl"], sp["lcl"]
    )
    conn.execute(
        """
        UPDATE measurements
        SET after_spl_1=?, after_spl_2=?, after_spl_3=?, after_status=?, after_ng_details=?, action_note=?, is_improved=1
        WHERE id=?
        """,
        (req.after_spl_1, req.after_spl_2, req.after_spl_3, after_status, after_ng, req.action_note.strip(), mid),
    )
    log_audit(
        conn, user, "UPDATE", "AFTER_NG", f"ID#{mid} {old['process']}",
        f"Before={old['status']} [{old['spl_1']},{old['spl_2']},{old['spl_3']}]",
        f"After={after_status} [{req.after_spl_1},{req.after_spl_2},{req.after_spl_3}]",
        req.action_note.strip() or "Nhập kết quả đo lại sau xử lý NG",
    )
    conn.commit()
    conn.close()
    return {"ok": True, "after_status": after_status, "after_ng_details": after_ng}


@app.delete("/api/measurements/{mid}")
def delete_measurement(mid: int, user=Depends(get_current_user)):
    conn = get_conn()
    conn.execute("DELETE FROM measurements WHERE id = ?", (mid,))
    conn.commit()
    conn.close()
    return {"ok": True}


# ---------- Tab 1: Overview Dashboard ----------
@app.get("/api/overview")
def overview_dashboard(
    item_group: str = Query("ALL"),
    model: str = Query("SO1C34"),
    period: str = Query("month"),  # 'day' | 'week' | 'month'
    ref_date: str = Query(...),    # 'YYYY-MM-DD' or 'YYYY-MM'
    user=Depends(get_current_user),
):
    conn = get_conn()
    if item_group and item_group != "ALL":
        specs = [dict(r) for r in conn.execute(
            "SELECT * FROM master_specs WHERE model=? AND item_group=? ORDER BY id",
            (model, item_group),
        ).fetchall()]
    else:
        specs = [dict(r) for r in conn.execute(
            "SELECT * FROM master_specs WHERE model=? ORDER BY item_group, id",
            (model,),
        ).fetchall()]

    # Determine date window [start_date, end_date]
    if period == "day":
        d_str = ref_date[:10]
        start_date, end_date = d_str, d_str
    elif period == "week":
        d_obj = datetime.strptime(ref_date[:10], "%Y-%m-%d").date()
        start_obj = d_obj - timedelta(days=d_obj.weekday())
        end_obj = start_obj + timedelta(days=6)
        start_date, end_date = start_obj.strftime("%Y-%m-%d"), end_obj.strftime("%Y-%m-%d")
    else:
        ym = ref_date[:7]
        y, m = map(int, ym.split("-"))
        last_day = calendar.monthrange(y, m)[1]
        start_date, end_date = f"{ym}-01", f"{ym}-{last_day:02d}"

    rows = [dict(r) for r in conn.execute(
        "SELECT * FROM measurements WHERE model=? AND measure_date >= ? AND measure_date <= ?",
        (model, start_date, end_date),
    ).fetchall()]
    conn.close()

    spec_map = {(s["item"], s["process"]): s for s in specs}
    filtered_rows = [r for r in rows if (r["item"], r["process"]) in spec_map]

    total_records = len(filtered_rows)
    ok_count = sum(1 for r in filtered_rows if r["status"] == "OK")
    warn_count = sum(1 for r in filtered_rows if r["status"] == "WARNING")
    ng_count = sum(1 for r in filtered_rows if r["status"] == "NG")
    improved_count = sum(1 for r in filtered_rows if r["status"] == "NG" and r.get("is_improved") == 1)
    ok_rate = round((ok_count / total_records) * 100, 2) if total_records else 100.0

    # Group by (item, process)
    by_proc = {(s["item"], s["process"]): [] for s in specs}
    for r in filtered_rows:
        by_proc[(r["item"], r["process"])].append(r)

    process_comparison = []
    alerts = []
    for s in specs:
        key = (s["item"], s["process"])
        p_rows = by_proc.get(key, [])
        p_total = len(p_rows)
        p_ng = sum(1 for r in p_rows if r["status"] == "NG")
        p_warn = sum(1 for r in p_rows if r["status"] == "WARNING")
        p_ok = sum(1 for r in p_rows if r["status"] == "OK")
        p_vals = [float(r[k]) for r in p_rows for k in ("spl_1", "spl_2", "spl_3") if r[k] is not None]
        p_cpk = calc_cpk_imr(p_vals, s["spec_type"], s["usl"], s["lsl"]) if len(p_vals) >= 2 else None
        p_ok_rate = round((p_ok / p_total) * 100, 2) if p_total else None
        p_ng_rate = round((p_ng / p_total) * 100, 2) if p_total else 0.0

        process_comparison.append({
            "item_group": s["item_group"],
            "item": s["item"],
            "process": s["process"],
            "total": p_total,
            "ng_count": p_ng,
            "warning_count": p_warn,
            "ok_rate": p_ok_rate,
            "ng_rate": p_ng_rate,
            "cpk": p_cpk,
        })

        if p_ng > 0 or p_warn > 0:
            sample_bad = [r for r in p_rows if r["status"] in ("NG", "WARNING")][:5]
            alerts.append({
                "item_group": s["item_group"],
                "item": s["item"],
                "process": s["process"],
                "ng_count": p_ng,
                "warning_count": p_warn,
                "improved_count": sum(1 for r in p_rows if r["status"] == "NG" and r.get("is_improved") == 1),
                "cpk": p_cpk,
                "latest_details": sample_bad[0]["ng_details"] if sample_bad else "",
                "latest_date": sample_bad[0]["measure_date"] if sample_bad else "",
            })

    return {
        "window": {"start_date": start_date, "end_date": end_date},
        "kpi": {
            "total_records": total_records,
            "ok_count": ok_count,
            "warning_count": warn_count,
            "ng_count": ng_count,
            "improved_count": improved_count,
            "ok_rate": ok_rate,
        },
        "alerts": alerts,
        "process_comparison": process_comparison,
    }


# ---------- Tab 2: Monitoring Daily / SPC Stats ----------
@app.get("/api/dashboard/stats")
def dashboard_stats(
    month: str = Query(...),
    model: str = Query("SO1C34"),
    item: str = Query(...),
    process: str = Query(...),
    line: Optional[str] = Query(None),
    shift: Optional[str] = Query(None),
    machine: Optional[str] = Query(None),
    needle: Optional[str] = Query(None),
    mode: str = Query("before"),  # 'before' | 'after'
    user=Depends(get_current_user),
):
    conn = get_conn()
    sp = conn.execute(
        "SELECT * FROM master_specs WHERE model=? AND item=? AND process=?",
        (model, item, process),
    ).fetchone()
    if not sp:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy công đoạn cho (Model, Item, Process) này.")
    sp = dict(sp)

    all_proc_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM measurements WHERE substr(measure_date, 1, 7)=? AND model=? AND item=? AND process=?",
        (month, model, sp["item"], process),
    ).fetchall()]
    ng_total = conn.execute(
        "SELECT COUNT(*) AS cnt FROM measurements WHERE substr(measure_date, 1, 7)=? AND status='NG'",
        (month,),
    ).fetchone()["cnt"]
    warn_total = conn.execute(
        "SELECT COUNT(*) AS cnt FROM measurements WHERE substr(measure_date, 1, 7)=? AND status='WARNING'",
        (month,),
    ).fetchone()["cnt"]
    conn.close()

    # Available filter options for this process
    filter_options = {
        "lines": sorted({r["line"] for r in all_proc_rows if r["line"]}),
        "machines": sorted({r["machine"] for r in all_proc_rows if r["machine"]}),
        "needles": sorted({r["needle"] for r in all_proc_rows if r["needle"]}),
    }

    rows = all_proc_rows
    if line:
        rows = [r for r in rows if r["line"] == line]
    if shift:
        rows = [r for r in rows if r["shift"] == shift]
    if machine:
        rows = [r for r in rows if r["machine"] == machine]
    if needle:
        rows = [r for r in rows if r["needle"] == needle]

    y, m = map(int, month.split("-"))
    days_in_month = calendar.monthrange(y, m)[1]
    day_vals = {d: [] for d in range(1, days_in_month + 1)}
    proc_ng = 0
    proc_warn = 0
    for r in rows:
        use_after = (
            mode == "after"
            and r.get("is_improved") == 1
            and any(r.get(k) is not None for k in ("after_spl_1", "after_spl_2", "after_spl_3"))
        )
        eff_status = r["after_status"] if (use_after and r.get("after_status")) else r["status"]
        if eff_status == "NG":
            proc_ng += 1
        elif eff_status == "WARNING":
            proc_warn += 1

        d_int = int(r["measure_date"].split("-")[2])
        keys = ("after_spl_1", "after_spl_2", "after_spl_3") if use_after else ("spl_1", "spl_2", "spl_3")
        for k in keys:
            if r.get(k) is not None:
                day_vals[d_int].append(float(r[k]))

    stats = compute_daily_and_monthly_stats(day_vals, days_in_month, sp["spec_type"], sp["usl"], sp["lsl"])
    return {
        "spec": sp,
        "stats": stats,
        "days_in_month": days_in_month,
        "proc_ng_count": proc_ng,
        "proc_warn_count": proc_warn,
        "month_ng_total": ng_total,
        "month_warn_total": warn_total,
        "filter_options": filter_options,
        "mode": mode,
    }


# ---------- Export Monitoring Excel with Native Chart ----------
@app.get("/api/export")
def export_excel(
    month: str = Query(...),
    item_group: str = Query(...),
    model: str = Query("SO1C34"),
    mode: str = Query("before"),
    user=Depends(get_current_user),
):
    conn = get_conn()
    specs = [dict(r) for r in conn.execute(
        "SELECT * FROM master_specs WHERE model=? AND item_group=? ORDER BY id",
        (model, item_group),
    ).fetchall()]
    if not specs:
        conn.close()
        raise HTTPException(status_code=404, detail="Không có công đoạn nào cho nhóm này.")
    spec_keys = {(s["item"], s["process"]) for s in specs}
    all_meas = [dict(r) for r in conn.execute(
        "SELECT * FROM measurements WHERE substr(measure_date, 1, 7)=? AND model=?",
        (month, model),
    ).fetchall()]
    conn.close()

    meas = []
    for r in all_meas:
        if (r["item"], r["process"]) not in spec_keys:
            continue
        if mode == "after" and r.get("is_improved") == 1 and any(r.get(k) is not None for k in ("after_spl_1", "after_spl_2", "after_spl_3")):
            r = dict(r)
            r["spl_1"], r["spl_2"], r["spl_3"] = r["after_spl_1"], r["after_spl_2"], r["after_spl_3"]
            r["status"] = r.get("after_status") or r["status"]
        meas.append(r)

    xlsx_bytes = export_monitoring_excel(month, item_group, specs, meas)
    safe_group = item_group.replace(" ", "_")
    filename = f"PQC_{model}_Monitoring_{safe_group}_{month}_{mode}.xlsx"
    return StreamingResponse(
        iter([xlsx_bytes]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )
