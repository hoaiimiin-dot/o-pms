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
from spc_engine import evaluate_ok_ng, compute_daily_and_monthly_stats, calc_cpk_imr, compute_histogram, generate_spc_insights
from excel_io import generate_import_template_bytes, parse_import_excel, export_monitoring_excel

SECRET_KEY = os.environ.get("PQC_SECRET_KEY", "pqc-monitoring-dev-secret-change-in-prod")
SERIALIZER = URLSafeTimedSerializer(SECRET_KEY)
COOKIE_NAME = "pqc_session"

app = FastAPI(title="O-PMS — Optrontec Vina PQC Monitoring System")
app.mount("/static", StaticFiles(directory=os.path.join(os.path.dirname(__file__), "static")), name="static")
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


class TransferReq(BaseModel):
    month: str
    model: str = "SO1C34"
    item: Optional[str] = None
    process: Optional[str] = None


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
def confirm_import(req: ImportConfirmReq, scope: str = Query("internal"), user=Depends(get_current_user)):
    scope = "customer" if scope == "customer" else "internal"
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
            (measure_date, model, item, process, shift, line, time_slot, machine, needle, spl_1, spl_2, spl_3, status, ng_details, system_scope, is_manual_edited, created_by, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (row.measure_date, row.model, row.item, row.process, row.shift, row.line, row.time_slot,
             row.machine, row.needle, row.spl_1, row.spl_2, row.spl_3, status, ng_details, scope, 1 if scope == "customer" else 0, user["email"], now),
        )
        inserted += 1

    conn.commit()
    conn.close()
    return {"ok": True, "inserted": inserted, "ng_count": ng_count}


@app.post("/api/measurements")
def add_single_measurement(req: MeasurementReq, scope: str = Query("internal"), user=Depends(get_current_user)):
    scope = "customer" if scope == "customer" else "internal"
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
        (measure_date, model, item, process, shift, line, time_slot, machine, needle, spl_1, spl_2, spl_3, status, ng_details, system_scope, is_manual_edited, created_by, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot,
         req.machine, req.needle, req.spl_1, req.spl_2, req.spl_3, status, ng_details, scope, 1 if scope == "customer" else 0, user["email"], now),
    )
    conn.commit()
    conn.close()
    return {"ok": True, "status": status, "ng_details": ng_details}


@app.get("/api/measurements")
def list_measurements(
    scope: str = Query("internal"),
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
    scope = "customer" if scope == "customer" else "internal"
    conn = get_conn()
    q = "SELECT * FROM measurements WHERE system_scope = ?"
    params = [scope]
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
    is_cust = old["system_scope"] == "customer"
    conn.execute(
        """
        UPDATE measurements
        SET measure_date=?, model=?, item=?, process=?, shift=?, line=?, time_slot=?,
            machine=?, needle=?, spl_1=?, spl_2=?, spl_3=?, status=?, ng_details=?, is_manual_edited=?
        WHERE id=?
        """,
        (req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot,
         req.machine, req.needle, req.spl_1, req.spl_2, req.spl_3, status, ng_details,
         1 if is_cust else old.get("is_manual_edited", 0), mid),
    )
    old_val = f"{old['measure_date']} | {old['item']} | {old['process']} | SPL=[{old['spl_1']},{old['spl_2']},{old['spl_3']}] -> {old['status']}"
    new_val = f"{req.measure_date} | {req.item} | {req.process} | SPL=[{req.spl_1},{req.spl_2},{req.spl_3}] -> {status}"
    act_type = "CUSTOMER_EDIT" if is_cust else "MEASUREMENT"
    reason_txt = "Sửa tay bên Customer (Đã khóa bảo vệ Transfer)" if is_cust else "Chỉnh sửa dữ liệu đo"
    log_audit(conn, user, "UPDATE", act_type, f"ID#{mid} {req.process}", old_val, new_val, reason_txt)
    conn.commit()
    conn.close()
    return {"ok": True, "status": status, "ng_details": ng_details, "is_manual_edited": 1 if is_cust else 0}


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


# ---------- Transfer Internal (After OK) -> Customer ----------
@app.post("/api/transfer")
def transfer_to_customer(req: TransferReq, user=Depends(get_current_user)):
    """
    Transfer only OK records (using After values for improved NG rows) from Internal -> Customer.
    Never overwrites Customer records that have is_manual_edited = 1.
    """
    conn = get_conn()
    q = "SELECT * FROM measurements WHERE system_scope = 'internal' AND substr(measure_date, 1, 7) = ? AND model = ?"
    params: List[Any] = [req.month, req.model]
    if req.item:
        q += " AND item = ?"
        params.append(req.item)
    if req.process:
        q += " AND process = ?"
        params.append(req.process)
    internal_rows = [dict(r) for r in conn.execute(q, params).fetchall()]

    existing_cust = {
        r["source_id"]: dict(r)
        for r in conn.execute(
            "SELECT id, source_id, is_manual_edited FROM measurements WHERE system_scope = 'customer' AND source_id IS NOT NULL"
        ).fetchall()
    }

    now = datetime.now().isoformat(timespec="seconds")
    inserted = 0
    updated = 0
    skipped_protected = 0
    skipped_ng = 0

    for r in internal_rows:
        # Determine effective values (After if improved, else Before)
        if r["status"] == "OK":
            s1, s2, s3 = r["spl_1"], r["spl_2"], r["spl_3"]
        elif r["status"] == "NG" and r.get("is_improved") == 1 and r.get("after_status") == "OK":
            s1, s2, s3 = r["after_spl_1"], r["after_spl_2"], r["after_spl_3"]
        else:
            skipped_ng += 1
            continue

        cust = existing_cust.get(r["id"])
        if cust:
            if cust.get("is_manual_edited") == 1:
                skipped_protected += 1
                continue
            conn.execute(
                """
                UPDATE measurements
                SET measure_date=?, model=?, item=?, process=?, shift=?, line=?, time_slot=?,
                    machine=?, needle=?, spl_1=?, spl_2=?, spl_3=?, status='OK', ng_details=''
                WHERE id=?
                """,
                (r["measure_date"], r["model"], r["item"], r["process"], r["shift"], r["line"], r["time_slot"],
                 r["machine"], r["needle"], s1, s2, s3, cust["id"]),
            )
            updated += 1
        else:
            conn.execute(
                """
                INSERT INTO measurements
                (measure_date, model, item, process, shift, line, time_slot, machine, needle,
                 spl_1, spl_2, spl_3, status, ng_details, system_scope, source_id, is_manual_edited, created_by, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'OK', '', 'customer', ?, 0, ?, ?)
                """,
                (r["measure_date"], r["model"], r["item"], r["process"], r["shift"], r["line"], r["time_slot"],
                 r["machine"], r["needle"], s1, s2, s3, r["id"], user["email"], now),
            )
            inserted += 1

    log_audit(
        conn, user, "TRANSFER", "CUSTOMER_SYNC",
        f"{req.model} | {req.month}" + (f" | {req.process}" if req.process else ""),
        "",
        f"inserted={inserted}, updated={updated}, protected={skipped_protected}, skipped_ng={skipped_ng}",
        "Đồng bộ dữ liệu OK (After) từ Internal sang Customer",
    )
    conn.commit()
    conn.close()
    return {
        "ok": True,
        "inserted": inserted,
        "updated": updated,
        "skipped_protected": skipped_protected,
        "skipped_ng": skipped_ng,
    }


# ---------- Tab 1: Overview Dashboard ----------
@app.get("/api/overview")
def overview_dashboard(
    scope: str = Query("internal"),
    item_group: str = Query("ALL"),
    model: str = Query("SO1C34"),
    period: str = Query("month"),  # 'day' | 'week' | 'month'
    ref_date: str = Query(...),    # 'YYYY-MM-DD' or 'YYYY-MM'
    focus_item: Optional[str] = Query(None),
    focus_process: Optional[str] = Query(None),
    lang: str = Query("vi"),
    user=Depends(get_current_user),
):
    scope = "customer" if scope == "customer" else "internal"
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
        "SELECT * FROM measurements WHERE system_scope=? AND model=? AND measure_date >= ? AND measure_date <= ?",
        (scope, model, start_date, end_date),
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
    cpk_list = []
    for s in specs:
        key = (s["item"], s["process"])
        p_rows = by_proc.get(key, [])
        p_total = len(p_rows)
        p_ng = sum(1 for r in p_rows if r["status"] == "NG")
        p_warn = sum(1 for r in p_rows if r["status"] == "WARNING")
        p_ok = sum(1 for r in p_rows if r["status"] == "OK")
        p_vals = [float(r[k]) for r in p_rows for k in ("spl_1", "spl_2", "spl_3") if r[k] is not None]
        p_cpk = calc_cpk_imr(p_vals, s["spec_type"], s["usl"], s["lsl"]) if len(p_vals) >= 2 else None
        if p_cpk is not None:
            cpk_list.append(p_cpk)
        p_ok_rate = round((p_ok / p_total) * 100, 2) if p_total else None
        p_ng_rate = round((p_ng / p_total) * 100, 2) if p_total else 0.0

        process_comparison.append({
            "item_group": s["item_group"],
            "item": s["item"],
            "process": s["process"],
            "total": p_total,
            "ng_count": p_ng,
            "warning_count": p_warn,
            "bad_count": p_ng + p_warn,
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

    avg_cpk = round(sum(cpk_list) / len(cpk_list), 2) if cpk_list else None

    # Pareto Chart data (processes with NG + Warning > 0, sorted descending)
    bad_procs = sorted([p for p in process_comparison if p["bad_count"] > 0], key=lambda x: x["bad_count"], reverse=True)
    total_bad = sum(p["bad_count"] for p in bad_procs)
    pareto = []
    cum = 0
    for p in bad_procs:
        cum += p["bad_count"]
        pareto.append({
            "label": f"{p['process']} ({'Bond' if p['item']=='Bond Weight' else p['item']})",
            "count": p["bad_count"],
            "ng_count": p["ng_count"],
            "warning_count": p["warning_count"],
            "cum_pct": round((cum / total_bad) * 100, 1) if total_bad else 0.0,
        })

    # Selected process for Histogram + Line x Shift + Insights
    sel_spec = spec_map.get((focus_item, focus_process)) if (focus_item and focus_process) else (specs[0] if specs else None)
    sel_rows = by_proc.get((sel_spec["item"], sel_spec["process"]), []) if sel_spec else []
    sel_vals = [float(r[k]) for r in sel_rows for k in ("spl_1", "spl_2", "spl_3") if r.get(k) is not None]
    histogram = compute_histogram(sel_vals, bins=12)
    if sel_spec:
        histogram["spec"] = {
            "process": sel_spec["process"],
            "item": sel_spec["item"],
            "unit": sel_spec["unit"],
            "usl": sel_spec["usl"],
            "ucl": sel_spec.get("ucl"),
            "cl": sel_spec.get("cl"),
            "lcl": sel_spec.get("lcl"),
            "lsl": sel_spec["lsl"],
        }

    # Line x Shift Performance for selected process
    lines_order = sorted({r["line"] for r in sel_rows if r.get("line")})
    day_means, night_means, line_ok_rates = [], [], []
    for ln in lines_order:
        ln_rows = [r for r in sel_rows if r["line"] == ln]
        d_vals = [float(r[k]) for r in ln_rows if r["shift"] == "Day" for k in ("spl_1", "spl_2", "spl_3") if r.get(k) is not None]
        n_vals = [float(r[k]) for r in ln_rows if r["shift"] == "Night" for k in ("spl_1", "spl_2", "spl_3") if r.get(k) is not None]
        day_means.append(round(sum(d_vals) / len(d_vals), 4) if d_vals else None)
        night_means.append(round(sum(n_vals) / len(n_vals), 4) if n_vals else None)
        ln_ok = sum(1 for r in ln_rows if r["status"] == "OK")
        line_ok_rates.append(round((ln_ok / len(ln_rows)) * 100, 1) if ln_rows else None)

    line_shift = {
        "labels": lines_order,
        "day_means": day_means,
        "night_means": night_means,
        "ok_rates": line_ok_rates,
    }

    insights = generate_spc_insights(process_comparison, sel_rows, sel_spec, lang=lang)

    return {
        "window": {"start_date": start_date, "end_date": end_date},
        "kpi": {
            "total_records": total_records,
            "ok_count": ok_count,
            "warning_count": warn_count,
            "ng_count": ng_count,
            "improved_count": improved_count,
            "ok_rate": ok_rate,
            "avg_cpk": avg_cpk,
        },
        "alerts": alerts,
        "process_comparison": process_comparison,
        "pareto": pareto,
        "histogram": histogram,
        "line_shift": line_shift,
        "insights": insights,
    }


# ---------- Tab 2: Monitoring Daily / SPC Stats ----------
@app.get("/api/dashboard/stats")
def dashboard_stats(
    scope: str = Query("internal"),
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
    scope = "customer" if scope == "customer" else "internal"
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
        "SELECT * FROM measurements WHERE system_scope=? AND substr(measure_date, 1, 7)=? AND model=? AND item=? AND process=?",
        (scope, month, model, sp["item"], process),
    ).fetchall()]
    ng_total = conn.execute(
        "SELECT COUNT(*) AS cnt FROM measurements WHERE system_scope=? AND substr(measure_date, 1, 7)=? AND status='NG'",
        (scope, month),
    ).fetchone()["cnt"]
    warn_total = conn.execute(
        "SELECT COUNT(*) AS cnt FROM measurements WHERE system_scope=? AND substr(measure_date, 1, 7)=? AND status='WARNING'",
        (scope, month),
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
    scope: str = Query("internal"),
    month: str = Query(...),
    item_group: str = Query(...),
    model: str = Query("SO1C34"),
    mode: str = Query("before"),
    user=Depends(get_current_user),
):
    scope = "customer" if scope == "customer" else "internal"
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
        "SELECT * FROM measurements WHERE system_scope=? AND substr(measure_date, 1, 7)=? AND model=?",
        (scope, month, model),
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
    filename = f"PQC_{scope.upper()}_{model}_Monitoring_{safe_group}_{month}_{mode}.xlsx"
    return StreamingResponse(
        iter([xlsx_bytes]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )
