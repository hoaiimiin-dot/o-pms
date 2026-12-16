import os
import json
import calendar
from datetime import datetime, timedelta
from typing import Optional, List, Any
from fastapi import FastAPI, Request, Response, Depends, HTTPException, UploadFile, File, Query
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from itsdangerous import URLSafeTimedSerializer, BadSignature, SignatureExpired

from database import (
    get_conn, init_db, hash_password, verify_password,
    get_db_status, extract_samples, samples_to_legacy, build_record_key,
)
from spc_engine import evaluate_ok_ng, compute_daily_and_monthly_stats, calc_cpk_imr, compute_histogram, generate_spc_insights
from excel_io import (
    generate_import_template_bytes, parse_import_excel, export_monitoring_excel, export_all_data_flat_excel,
    generate_plan_template_bytes, export_plans_excel, parse_plan_excel,
)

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
    user = conn.execute(
        "SELECT id, email, full_name, role, perm_check, perm_monitoring, is_active FROM users WHERE id = ?",
        (data["uid"],),
    ).fetchone()
    conn.close()
    if not user or not user["is_active"]:
        raise HTTPException(status_code=401, detail="Tài khoản không tồn tại hoặc đã bị khóa.")
    u = dict(user)
    if u["role"] == "admin":
        u["perm_check"] = "edit"
        u["perm_monitoring"] = "edit"
    return u


def normalize_scope(scope: str) -> str:
    s = (scope or "").strip().lower()
    if s in ("customer", "data_monitoring", "monitoring"):
        return "customer"
    return "internal"


def require_scope_perm(user: dict, scope: str, min_level: str):
    """
    Granular RBAC check:
    - Check (internal): none < view < entry < edit
    - Data Monitoring (customer): none < view < edit
    """
    if user.get("role") == "admin":
        return
    sc = normalize_scope(scope)
    if sc == "internal":
        rank = {"none": 0, "view": 1, "entry": 2, "edit": 3}
        user_lvl = user.get("perm_check", "entry")
    else:
        rank = {"none": 0, "view": 1, "entry": 1, "edit": 2}
        user_lvl = user.get("perm_monitoring", "view")
    if rank.get(user_lvl, 0) < rank.get(min_level, 1):
        raise HTTPException(status_code=403, detail="Bạn không có quyền thực hiện thao tác này.")


def get_effective_spec(hist_rows: list, base_spec: dict, target_date: str) -> dict:
    """Return latest spec version where effective_date <= target_date, or fallback to base_spec."""
    matched = [
        h for h in hist_rows
        if h["model"] == base_spec["model"]
        and h["item"] == base_spec["item"]
        and h["process"] == base_spec["process"]
        and h["effective_date"] <= target_date
    ]
    if not matched:
        return base_spec
    matched.sort(key=lambda x: (x["effective_date"], x["id"]), reverse=True)
    top = dict(matched[0])
    merged = dict(base_spec)
    for k in ("spec_type", "spec_text", "usl", "cl", "lsl", "ucl", "lcl", "control_cycle"):
        merged[k] = top.get(k)
    return merged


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
    perm_check: str = "entry"
    perm_monitoring: str = "view"


class UserUpdateReq(BaseModel):
    full_name: str
    role: str
    is_active: int
    perm_check: str = "entry"
    perm_monitoring: str = "view"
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
    control_cycle: str = "2 lần/ca (Time 1, Time 2)"
    effective_date: Optional[str] = None
    unit: str
    measure_machine: str
    lines_csv: str = "Line 1,Line 2,Line 3,Line 4,Line 5,Line 6"
    machines_csv: str = "MC1,MC2"
    needles_csv: str = "#1,#2"
    sample_count: int = 3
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
    samples: Optional[List[Optional[float]]] = None


class AfterMeasurementReq(BaseModel):
    after_spl_1: Optional[float] = None
    after_spl_2: Optional[float] = None
    after_spl_3: Optional[float] = None
    after_samples: Optional[List[Optional[float]]] = None
    action_note: str = ""


class ImportConfirmReq(BaseModel):
    rows: List[MeasurementReq]


class TransferReq(BaseModel):
    scope_mode: str = "month"  # 'date' | 'range' | 'month'
    month: Optional[str] = None
    target_date: Optional[str] = None
    start_date: Optional[str] = None
    end_date: Optional[str] = None
    model: str = "SO1C34"
    item_group: Optional[str] = None
    item: Optional[str] = None
    process: Optional[str] = None
    conflict_mode: str = "smart_sync"  # 'append_only' | 'smart_sync' | 'overwrite_unlocked'


class WorkStatusReq(BaseModel):
    work_date: str
    scope_key: str = "ALL"
    status: str = "WORK"  # 'WORK' | 'OFF' | 'MAINTENANCE'
    note: str = ""


class PlanCellReq(BaseModel):
    process: str
    line: str
    item: str = ""
    machine: str = "ALL"
    is_active: int = 1
    note: str = ""


class PlanBulkReq(BaseModel):
    start_date: str
    end_date: str
    model: str = "SO1C34"
    shifts: List[str] = ["Day"]
    items: List[PlanCellReq]


class PlanCopyReq(BaseModel):
    source_start: str
    source_end: str
    target_start: str
    model: str = "SO1C34"
    shift: Optional[str] = None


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
    return {"ok": True, "user": {"id": uid, "email": email_clean, "full_name": req.full_name.strip(), "role": "operator", "perm_check": "entry", "perm_monitoring": "view"}}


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
    p_chk = "edit" if user["role"] == "admin" else user["perm_check"]
    p_mon = "edit" if user["role"] == "admin" else user["perm_monitoring"]
    u_out = {"id": user["id"], "email": user["email"], "full_name": user["full_name"], "role": user["role"], "perm_check": p_chk, "perm_monitoring": p_mon}
    if user["role"] == "admin":
        u_out["db_status"] = get_db_status()
    return {"ok": True, "user": u_out}


@app.post("/api/auth/logout")
def logout(response: Response):
    response.delete_cookie(COOKIE_NAME)
    return {"ok": True}


@app.get("/api/auth/me")
def me(user=Depends(get_current_user)):
    u_out = dict(user)
    if u_out.get("role") == "admin":
        u_out["db_status"] = get_db_status()
    return {"user": u_out}


@app.get("/api/system/db-status")
def system_db_status(admin=Depends(require_admin)):
    return get_db_status()


# ---------- User Management (Admin) ----------
@app.get("/api/users")
def list_users(admin=Depends(require_admin)):
    conn = get_conn()
    rows = conn.execute("SELECT id, email, full_name, role, perm_check, perm_monitoring, is_active, created_at FROM users ORDER BY id").fetchall()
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
    p_chk = "edit" if req.role == "admin" else req.perm_check
    p_mon = "edit" if req.role == "admin" else req.perm_monitoring
    conn.execute(
        "INSERT INTO users (email, full_name, password_hash, role, perm_check, perm_monitoring, is_active, created_at) VALUES (?, ?, ?, ?, ?, ?, 1, ?)",
        (email, req.full_name.strip(), hash_password(req.password), req.role, p_chk, p_mon, now),
    )
    log_audit(conn, admin, "CREATE", "USER", email, "", f"name={req.full_name}, role={req.role}, check={p_chk}, mon={p_mon}", "Admin tạo tài khoản")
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
    p_chk = "edit" if req.role == "admin" else req.perm_check
    p_mon = "edit" if req.role == "admin" else req.perm_monitoring
    if req.password:
        conn.execute(
            "UPDATE users SET full_name=?, role=?, perm_check=?, perm_monitoring=?, is_active=?, password_hash=? WHERE id=?",
            (req.full_name.strip(), req.role, p_chk, p_mon, req.is_active, hash_password(req.password), uid),
        )
    else:
        conn.execute(
            "UPDATE users SET full_name=?, role=?, perm_check=?, perm_monitoring=?, is_active=? WHERE id=?",
            (req.full_name.strip(), req.role, p_chk, p_mon, req.is_active, uid),
        )
    log_audit(
        conn, admin, "UPDATE", "USER", old["email"],
        f"role={old['role']}, check={old.get('perm_check')}, mon={old.get('perm_monitoring')}",
        f"role={req.role}, check={p_chk}, mon={p_mon}, active={req.is_active}",
        "Cập nhật phân quyền tài khoản"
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
    if req.sample_count < 1 or req.sample_count > 20:
        raise HTTPException(status_code=400, detail="Số lượng sample (sample_count) phải từ 1 đến 20.")
    conn = get_conn()
    if conn.execute("SELECT id FROM master_specs WHERE model=? AND item=? AND process=?", (req.model, req.item, req.process)).fetchone():
        conn.close()
        raise HTTPException(status_code=400, detail="Cấu hình Model / Item / Công đoạn này đã tồn tại.")
    now = datetime.now().isoformat(timespec="seconds")
    eff_date = (req.effective_date or now[:10]).strip()[:10]
    conn.execute(
        """
        INSERT INTO master_specs
        (model, item_group, item, process, spec_type, spec_text, usl, cl, lsl, ucl, lcl, control_cycle, unit, measure_machine, lines_csv, machines_csv, needles_csv, sample_count, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (req.model.strip(), req.item_group.strip(), req.item.strip(), req.process.strip(), req.spec_type, req.spec_text,
         req.usl, req.cl, req.lsl, req.ucl, req.lcl, req.control_cycle.strip(), req.unit.strip(), req.measure_machine.strip(),
         req.lines_csv, req.machines_csv, req.needles_csv, int(req.sample_count), now),
    )
    conn.execute(
        """
        INSERT INTO spec_history
        (model, item, process, spec_type, spec_text, usl, cl, lsl, ucl, lcl, control_cycle, effective_date, changed_at, changed_by, reason)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (req.model.strip(), req.item.strip(), req.process.strip(), req.spec_type, req.spec_text,
         req.usl, req.cl, req.lsl, req.ucl, req.lcl, req.control_cycle.strip(), eff_date, now, admin["email"], req.reason or "Thêm mới cấu hình"),
    )
    new_val = f"Spec={req.spec_text} (USL={req.usl}, CL={req.cl}, LSL={req.lsl}, UCL={req.ucl}, LCL={req.lcl}, Cycle={req.control_cycle}, Eff={eff_date})"
    log_audit(conn, admin, "CREATE", "SPEC", f"{req.model} | {req.item} | {req.process}", "", new_val, req.reason or "Thêm mới cấu hình")
    conn.commit()
    conn.close()
    return {"ok": True}



@app.put("/api/specs/{sid}")
def update_spec(sid: int, req: SpecReq, admin=Depends(require_admin)):
    if req.sample_count < 1 or req.sample_count > 20:
        raise HTTPException(status_code=400, detail="Số lượng sample (sample_count) phải từ 1 đến 20.")
    conn = get_conn()
    old = conn.execute("SELECT * FROM master_specs WHERE id = ?", (sid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy cấu hình.")
    if not req.reason.strip():
        conn.close()
        raise HTTPException(status_code=400, detail="Vui lòng nhập Lý do thay đổi Spec.")
    old = dict(old)
    now = datetime.now().isoformat(timespec="seconds")
    eff_date = (req.effective_date or now[:10]).strip()[:10]
    conn.execute(
        """
        UPDATE master_specs
        SET model=?, item_group=?, item=?, process=?, spec_type=?, spec_text=?, usl=?, cl=?, lsl=?, ucl=?, lcl=?, control_cycle=?, unit=?, measure_machine=?, lines_csv=?, machines_csv=?, needles_csv=?, sample_count=?, updated_at=?
        WHERE id=?
        """,
        (req.model.strip(), req.item_group.strip(), req.item.strip(), req.process.strip(), req.spec_type, req.spec_text,
         req.usl, req.cl, req.lsl, req.ucl, req.lcl, req.control_cycle.strip(), req.unit.strip(), req.measure_machine.strip(),
         req.lines_csv, req.machines_csv, req.needles_csv, int(req.sample_count), now, sid),
    )
    conn.execute(
        """
        INSERT INTO spec_history
        (model, item, process, spec_type, spec_text, usl, cl, lsl, ucl, lcl, control_cycle, effective_date, changed_at, changed_by, reason)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (req.model.strip(), req.item.strip(), req.process.strip(), req.spec_type, req.spec_text,
         req.usl, req.cl, req.lsl, req.ucl, req.lcl, req.control_cycle.strip(), eff_date, now, admin["email"], req.reason.strip()),
    )
    old_val = f"Spec={old['spec_text']} (USL={old['usl']}, CL={old['cl']}, LSL={old['lsl']}, UCL={old.get('ucl')}, LCL={old.get('lcl')}, Cycle={old.get('control_cycle','')})"
    new_val = f"Spec={req.spec_text} (USL={req.usl}, CL={req.cl}, LSL={req.lsl}, UCL={req.ucl}, LCL={req.lcl}, Cycle={req.control_cycle}, Eff={eff_date})"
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
def list_audit_logs(admin=Depends(require_admin)):
    conn = get_conn()
    rows = conn.execute("SELECT * FROM audit_logs ORDER BY id DESC LIMIT 300").fetchall()
    conn.close()
    return {"logs": [dict(r) for r in rows]}


@app.get("/api/spec-history")
def list_spec_history(user=Depends(get_current_user)):
    conn = get_conn()
    rows = conn.execute("SELECT * FROM spec_history ORDER BY effective_date DESC, id DESC LIMIT 300").fetchall()
    conn.close()
    return {"history": [dict(r) for r in rows]}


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


def _resolve_req_samples(req_samples: Optional[List[Optional[float]]], s1: Optional[float], s2: Optional[float], s3: Optional[float]) -> List[float]:
    if req_samples is not None:
        return [float(x) for x in req_samples if x is not None]
    return [float(x) for x in (s1, s2, s3) if x is not None]


@app.post("/api/import/confirm")
def confirm_import(req: ImportConfirmReq, scope: str = Query("internal"), user=Depends(get_current_user)):
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "entry")
    conn = get_conn()
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs").fetchall()]
    hist_rows = [dict(r) for r in conn.execute("SELECT * FROM spec_history").fetchall()]
    spec_map = {(s["model"], s["item"], s["process"]): s for s in specs}
    now = datetime.now().isoformat(timespec="seconds")
    inserted = 0
    ng_count = 0

    for row in req.rows:
        base_sp = spec_map.get((row.model, row.item, row.process))
        if not base_sp:
            continue
        sp = get_effective_spec(hist_rows, base_sp, row.measure_date)
        samples = _resolve_req_samples(row.samples, row.spl_1, row.spl_2, row.spl_3)
        if not samples:
            continue
        s1, s2, s3 = samples_to_legacy(samples)
        rk = build_record_key(row.measure_date, row.model, row.item, row.process, row.shift, row.line, row.time_slot, row.machine, row.needle)
        status, ng_details = evaluate_ok_ng(
            samples,
            sp["spec_type"], sp["usl"], sp["lsl"], sp.get("ucl"), sp.get("lcl")
        )
        if status == "NG":
            ng_count += 1
        conn.execute(
            """
            INSERT INTO measurements
            (measure_date, model, item, process, shift, line, time_slot, machine, needle, spl_1, spl_2, spl_3, samples_json, status, ng_details, system_scope, record_key, is_manual_edited, created_by, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (row.measure_date, row.model, row.item, row.process, row.shift, row.line, row.time_slot,
             row.machine, row.needle, s1, s2, s3, json.dumps(samples), status, ng_details, scope, rk, 1 if scope == "customer" else 0, user["email"], now),
        )
        inserted += 1

    conn.commit()
    conn.close()
    return {"ok": True, "inserted": inserted, "ng_count": ng_count}


@app.post("/api/measurements")
def add_single_measurement(req: MeasurementReq, scope: str = Query("internal"), user=Depends(get_current_user)):
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "entry" if scope == "internal" else "edit")
    conn = get_conn()
    base_sp = conn.execute(
        "SELECT * FROM master_specs WHERE model=? AND item=? AND process=?",
        (req.model, req.item, req.process),
    ).fetchone()
    if not base_sp:
        conn.close()
        raise HTTPException(status_code=400, detail="Không tìm thấy Spec cho Model/Item/Công đoạn đã chọn.")
    samples = _resolve_req_samples(req.samples, req.spl_1, req.spl_2, req.spl_3)
    if not samples:
        conn.close()
        raise HTTPException(status_code=400, detail="Vui lòng nhập ít nhất 1 giá trị sample.")
    hist_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM spec_history WHERE model=? AND item=? AND process=?",
        (req.model, req.item, req.process),
    ).fetchall()]
    sp = get_effective_spec(hist_rows, dict(base_sp), req.measure_date)
    status, ng_details = evaluate_ok_ng(
        samples,
        sp["spec_type"], sp["usl"], sp["lsl"], sp.get("ucl"), sp.get("lcl")
    )
    s1, s2, s3 = samples_to_legacy(samples)
    rk = build_record_key(req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot, req.machine, req.needle)
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        INSERT INTO measurements
        (measure_date, model, item, process, shift, line, time_slot, machine, needle, spl_1, spl_2, spl_3, samples_json, status, ng_details, system_scope, record_key, is_manual_edited, created_by, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot,
         req.machine, req.needle, s1, s2, s3, json.dumps(samples), status, ng_details, scope, rk, 1 if scope == "customer" else 0, user["email"], now),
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
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "view")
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
    out = []
    for r in rows:
        rd = dict(r)
        rd["samples"] = extract_samples(rd, use_after=False)
        rd["after_samples"] = extract_samples(rd, use_after=True)
        out.append(rd)
    return {"measurements": out}


@app.put("/api/measurements/{mid}")
def update_measurement(mid: int, req: MeasurementReq, user=Depends(get_current_user)):
    conn = get_conn()
    old = conn.execute("SELECT * FROM measurements WHERE id = ?", (mid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy dữ liệu đo.")
    old = dict(old)
    require_scope_perm(user, old["system_scope"], "edit")
    base_sp = conn.execute(
        "SELECT * FROM master_specs WHERE model=? AND item=? AND process=?",
        (req.model, req.item, req.process),
    ).fetchone()
    if not base_sp:
        conn.close()
        raise HTTPException(status_code=400, detail="Không tìm thấy Spec cho Model/Item/Công đoạn đã chọn.")
    hist_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM spec_history WHERE model=? AND item=? AND process=?",
        (req.model, req.item, req.process),
    ).fetchall()]
    sp = get_effective_spec(hist_rows, dict(base_sp), req.measure_date)
    samples = _resolve_req_samples(req.samples, req.spl_1, req.spl_2, req.spl_3)
    if not samples:
        conn.close()
        raise HTTPException(status_code=400, detail="Vui lòng nhập ít nhất 1 giá trị sample.")
    status, ng_details = evaluate_ok_ng(
        samples,
        sp["spec_type"], sp["usl"], sp["lsl"], sp.get("ucl"), sp.get("lcl")
    )
    s1, s2, s3 = samples_to_legacy(samples)
    rk = build_record_key(req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot, req.machine, req.needle)
    is_cust = old["system_scope"] == "customer"
    conn.execute(
        """
        UPDATE measurements
        SET measure_date=?, model=?, item=?, process=?, shift=?, line=?, time_slot=?,
            machine=?, needle=?, spl_1=?, spl_2=?, spl_3=?, samples_json=?, record_key=?, status=?, ng_details=?, is_manual_edited=?
        WHERE id=?
        """,
        (req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot,
         req.machine, req.needle, s1, s2, s3, json.dumps(samples), rk, status, ng_details,
         1 if is_cust else old.get("is_manual_edited", 0), mid),
    )
    old_val = f"{old['measure_date']} | {old['item']} | {old['process']} | SPL={extract_samples(old)} -> {old['status']}"
    new_val = f"{req.measure_date} | {req.item} | {req.process} | SPL={samples} -> {status}"
    act_type = "CUSTOMER_EDIT" if is_cust else "MEASUREMENT"
    reason_txt = "Sửa tay bên Customer (Đã khóa bảo vệ Transfer)" if is_cust else "Chỉnh sửa dữ liệu đo"
    log_audit(conn, user, "UPDATE", act_type, f"ID#{mid} {req.process}", old_val, new_val, reason_txt)
    conn.commit()
    conn.close()
    return {"ok": True, "status": status, "ng_details": ng_details, "is_manual_edited": 1 if is_cust else 0}


@app.put("/api/measurements/{mid}/after")
def update_measurement_after(mid: int, req: AfterMeasurementReq, user=Depends(get_current_user)):
    require_scope_perm(user, "internal", "edit")
    conn = get_conn()
    old = conn.execute("SELECT * FROM measurements WHERE id = ?", (mid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy dữ liệu đo.")
    old = dict(old)
    base_sp = conn.execute(
        "SELECT * FROM master_specs WHERE model=? AND item=? AND process=?",
        (old["model"], old["item"], old["process"]),
    ).fetchone()
    if not base_sp:
        conn.close()
        raise HTTPException(status_code=400, detail="Không tìm thấy Spec cho công đoạn này.")
    hist_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM spec_history WHERE model=? AND item=? AND process=?",
        (old["model"], old["item"], old["process"]),
    ).fetchall()]
    sp = get_effective_spec(hist_rows, dict(base_sp), old["measure_date"])
    a_samples = _resolve_req_samples(req.after_samples, req.after_spl_1, req.after_spl_2, req.after_spl_3)
    if not a_samples:
        conn.close()
        raise HTTPException(status_code=400, detail="Vui lòng nhập ít nhất 1 giá trị After.")
    after_status, after_ng = evaluate_ok_ng(
        a_samples,
        sp["spec_type"], sp["usl"], sp["lsl"], sp.get("ucl"), sp.get("lcl")
    )
    a1, a2, a3 = samples_to_legacy(a_samples)
    conn.execute(
        """
        UPDATE measurements
        SET after_spl_1=?, after_spl_2=?, after_spl_3=?, after_samples_json=?, after_status=?, after_ng_details=?, action_note=?, is_improved=1
        WHERE id=?
        """,
        (a1, a2, a3, json.dumps(a_samples), after_status, after_ng, req.action_note.strip(), mid),
    )
    log_audit(
        conn, user, "UPDATE", "AFTER_NG", f"ID#{mid} {old['process']}",
        f"Before={old['status']} {extract_samples(old)}",
        f"After={after_status} {a_samples}",
        req.action_note.strip() or "Nhập kết quả đo lại sau xử lý NG",
    )
    conn.commit()
    conn.close()
    return {"ok": True, "after_status": after_status, "after_ng_details": after_ng}


@app.delete("/api/measurements/{mid}")
def delete_measurement(mid: int, user=Depends(get_current_user)):
    conn = get_conn()
    old = conn.execute("SELECT system_scope FROM measurements WHERE id = ?", (mid,)).fetchone()
    if old:
        require_scope_perm(user, old["system_scope"], "edit")
        conn.execute("DELETE FROM measurements WHERE id = ?", (mid,))
        conn.commit()
    conn.close()
    return {"ok": True}



# ---------- Transfer Internal (After OK) -> Customer (Admin Only) ----------
@app.post("/api/transfer")
def transfer_to_customer(req: TransferReq, admin=Depends(require_admin)):
    """
    Transfer only OK records (using After values for improved NG rows) from Internal -> Customer.
    Supports:
    - scope_mode: 'date' | 'range' | 'month'
    - item_group / item / process filtering
    - conflict_mode: 'append_only' | 'smart_sync' | 'overwrite_unlocked'
    Never overwrites Customer records that have is_manual_edited = 1.
    """
    conn = get_conn()
    where_clauses = ["model = ?"]
    base_params: List[Any] = [req.model]

    scope_mode = (req.scope_mode or "month").lower()
    if scope_mode == "date":
        if not req.target_date:
            conn.close()
            raise HTTPException(status_code=400, detail="Vui lòng chọn Ngày cần Transfer.")
        where_clauses.append("measure_date = ?")
        base_params.append(req.target_date[:10])
        scope_desc = req.target_date[:10]
    elif scope_mode == "range":
        if not req.start_date or not req.end_date:
            conn.close()
            raise HTTPException(status_code=400, detail="Vui lòng chọn Từ ngày và Đến ngày.")
        where_clauses.append("measure_date >= ? AND measure_date <= ?")
        base_params.extend([req.start_date[:10], req.end_date[:10]])
        scope_desc = f"{req.start_date[:10]}..{req.end_date[:10]}"
    else:
        if not req.month:
            conn.close()
            raise HTTPException(status_code=400, detail="Vui lòng chọn Tháng cần Transfer.")
        where_clauses.append("substr(measure_date, 1, 7) = ?")
        base_params.append(req.month[:7])
        scope_desc = req.month[:7]

    allowed_pairs = None
    if req.item_group and req.item_group != "ALL":
        grp_specs = conn.execute(
            "SELECT item, process FROM master_specs WHERE model = ? AND item_group = ?",
            (req.model, req.item_group),
        ).fetchall()
        allowed_pairs = {(r["item"], r["process"]) for r in grp_specs}

    if req.item:
        where_clauses.append("item = ?")
        base_params.append(req.item)
    if req.process:
        where_clauses.append("process = ?")
        base_params.append(req.process)

    where_sql = " AND ".join(where_clauses)
    internal_rows = [
        dict(r) for r in conn.execute(
            f"SELECT * FROM measurements WHERE system_scope = 'internal' AND {where_sql}",
            base_params,
        ).fetchall()
    ]
    if allowed_pairs is not None:
        internal_rows = [r for r in internal_rows if (r["item"], r["process"]) in allowed_pairs]

    conflict_mode = (req.conflict_mode or "smart_sync").lower()
    if conflict_mode == "overwrite_unlocked":
        if allowed_pairs is not None:
            cust_in_scope = conn.execute(
                f"SELECT id, item, process FROM measurements WHERE system_scope = 'customer' AND is_manual_edited = 0 AND {where_sql}",
                base_params,
            ).fetchall()
            del_ids = [r["id"] for r in cust_in_scope if (r["item"], r["process"]) in allowed_pairs]
            for did in del_ids:
                conn.execute("DELETE FROM measurements WHERE id = ?", (did,))
        else:
            conn.execute(
                f"DELETE FROM measurements WHERE system_scope = 'customer' AND is_manual_edited = 0 AND {where_sql}",
                base_params,
            )

    existing_cust_rows = [
        dict(r) for r in conn.execute(
            "SELECT id, source_id, record_key, is_manual_edited FROM measurements WHERE system_scope = 'customer' AND model = ?",
            (req.model,),
        ).fetchall()
    ]
    existing_by_source = {r["source_id"]: r for r in existing_cust_rows if r.get("source_id") is not None}
    existing_by_rk = {r["record_key"]: r for r in existing_cust_rows if r.get("record_key")}

    now = datetime.now().isoformat(timespec="seconds")
    inserted = 0
    updated = 0
    skipped_protected = 0
    skipped_existing = 0
    skipped_ng = 0

    for r in internal_rows:
        if r["status"] == "OK":
            eff_samples = extract_samples(r, use_after=False)
        elif r["status"] == "NG" and r.get("is_improved") == 1 and r.get("after_status") == "OK":
            eff_samples = extract_samples(r, use_after=True)
        else:
            skipped_ng += 1
            continue

        if not eff_samples:
            skipped_ng += 1
            continue

        s1, s2, s3 = samples_to_legacy(eff_samples)
        s_json = json.dumps(eff_samples)
        rk = r.get("record_key") or build_record_key(
            r["measure_date"], r["model"], r["item"], r["process"],
            r["shift"], r["line"], r["time_slot"], r.get("machine") or "", r.get("needle") or ""
        )

        cust = existing_by_source.get(r["id"]) or existing_by_rk.get(rk)
        if cust:
            if conflict_mode == "append_only":
                skipped_existing += 1
                continue
            if cust.get("is_manual_edited") == 1:
                skipped_protected += 1
                continue
            conn.execute(
                """
                UPDATE measurements
                SET measure_date=?, model=?, item=?, process=?, shift=?, line=?, time_slot=?,
                    machine=?, needle=?, spl_1=?, spl_2=?, spl_3=?, samples_json=?, source_id=?, record_key=?, status='OK', ng_details=''
                WHERE id=?
                """,
                (r["measure_date"], r["model"], r["item"], r["process"], r["shift"], r["line"], r["time_slot"],
                 r["machine"], r["needle"], s1, s2, s3, s_json, r["id"], rk, cust["id"]),
            )
            updated += 1
        else:
            conn.execute(
                """
                INSERT INTO measurements
                (measure_date, model, item, process, shift, line, time_slot, machine, needle,
                 spl_1, spl_2, spl_3, samples_json, status, ng_details, system_scope, source_id, record_key, is_manual_edited, created_by, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'OK', '', 'customer', ?, ?, 0, ?, ?)
                """,
                (r["measure_date"], r["model"], r["item"], r["process"], r["shift"], r["line"], r["time_slot"],
                 r["machine"], r["needle"], s1, s2, s3, s_json, r["id"], rk, admin["email"], now),
            )
            inserted += 1

    log_audit(
        conn, admin, "TRANSFER", "CUSTOMER_SYNC",
        f"{req.model} | {scope_desc} | {conflict_mode}" + (f" | {req.process}" if req.process else ""),
        "",
        f"inserted={inserted}, updated={updated}, protected={skipped_protected}, existing={skipped_existing}, skipped_ng={skipped_ng}",
        f"Transfer Check -> Data Monitoring ({conflict_mode})",
    )
    conn.commit()
    conn.close()
    return {
        "ok": True,
        "inserted": inserted,
        "updated": updated,
        "skipped_protected": skipped_protected,
        "skipped_existing": skipped_existing,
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
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "view")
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
    plan_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM production_plans WHERE model=? AND plan_date >= ? AND plan_date <= ?",
        (model, start_date, end_date),
    ).fetchall()]
    internal_check_rows = rows if scope == "internal" else [dict(r) for r in conn.execute(
        "SELECT * FROM measurements WHERE system_scope='internal' AND model=? AND measure_date >= ? AND measure_date <= ?",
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
    cpk_list = []
    for s in specs:
        key = (s["item"], s["process"])
        p_rows = by_proc.get(key, [])
        p_total = len(p_rows)
        p_ng = sum(1 for r in p_rows if r["status"] == "NG")
        p_warn = sum(1 for r in p_rows if r["status"] == "WARNING")
        p_ok = sum(1 for r in p_rows if r["status"] == "OK")
        p_vals = [v for r in p_rows for v in extract_samples(r)]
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
    sel_vals = [v for r in sel_rows for v in extract_samples(r)]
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
        d_vals = [v for r in ln_rows if r["shift"] == "Day" for v in extract_samples(r)]
        n_vals = [v for r in ln_rows if r["shift"] == "Night" for v in extract_samples(r)]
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

    # Plan vs Actual Check alerts in [start_date, end_date]
    allowed_procs = {s["process"] for s in specs}
    proc_sample_req = {}
    for s in specs:
        sc = int(s.get("sample_count") or 3)
        proc_sample_req[s["process"]] = max(proc_sample_req.get(s["process"], 0), sc)

    plan_active_map = {}
    for p in plan_rows:
        if p["process"] not in allowed_procs:
            continue
        k = (p["plan_date"], p["process"], p["line"], p["shift"])
        if k not in plan_active_map or p.get("is_active") == 1:
            plan_active_map[k] = p

    actual_by_slot = {}
    for r in internal_check_rows:
        if r["process"] not in allowed_procs:
            continue
        k = (r["measure_date"], r["process"], r["line"], r["shift"])
        actual_by_slot.setdefault(k, []).append(r)

    plan_alerts = []
    plan_total_active = 0
    plan_match_count = 0
    for k, p in sorted(plan_active_map.items()):
        if p.get("is_active") != 1:
            continue
        plan_total_active += 1
        d_str, proc, ln, sh = k
        act = actual_by_slot.get(k, [])
        req_n = proc_sample_req.get(proc, 3)
        if not act:
            plan_alerts.append({
                "plan_date": d_str, "process": proc, "line": ln, "shift": sh,
                "status": "MISSING_DATA", "note": p.get("note") or "",
                "detail": "Theo Plan có chạy nhưng chưa nhập dữ liệu PQC",
            })
        else:
            min_n = min(len(extract_samples(r)) for r in act)
            if min_n < req_n:
                plan_alerts.append({
                    "plan_date": d_str, "process": proc, "line": ln, "shift": sh,
                    "status": "MISSING_DATA", "note": p.get("note") or "",
                    "detail": f"Thiếu số mẫu theo quy định ({min_n}/{req_n} SPL)",
                })
            else:
                plan_match_count += 1

    plan_compliance_pct = round((plan_match_count / plan_total_active) * 100, 1) if plan_total_active else None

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
        "plan_alerts": plan_alerts,
        "plan_compliance_pct": plan_compliance_pct,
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
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "view")
    conn = get_conn()
    sp = conn.execute(
        "SELECT * FROM master_specs WHERE model=? AND item=? AND process=?",
        (model, item, process),
    ).fetchone()
    if not sp:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy công đoạn cho (Model, Item, Process) này.")
    sp = dict(sp)

    hist_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM spec_history WHERE model=? AND item=? AND process=?",
        (model, sp["item"], process),
    ).fetchall()]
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
        a_vals = extract_samples(r, use_after=True)
        use_after = (mode == "after" and r.get("is_improved") == 1 and len(a_vals) > 0)
        eff_status = r["after_status"] if (use_after and r.get("after_status")) else r["status"]
        if eff_status == "NG":
            proc_ng += 1
        elif eff_status == "WARNING":
            proc_warn += 1

        d_int = int(r["measure_date"].split("-")[2])
        s_vals = a_vals if use_after else extract_samples(r, use_after=False)
        day_vals[d_int].extend(s_vals)

    stats = compute_daily_and_monthly_stats(day_vals, days_in_month, sp["spec_type"], sp["usl"], sp["lsl"])
    daily_limits = {}
    for d in range(1, days_in_month + 1):
        d_str = f"{month}-{d:02d}"
        eff = get_effective_spec(hist_rows, sp, d_str)
        daily_limits[d] = {
            "usl": eff.get("usl"),
            "ucl": eff.get("ucl"),
            "cl": eff.get("cl"),
            "lcl": eff.get("lcl"),
            "lsl": eff.get("lsl"),
        }

    return {
        "spec": sp,
        "stats": stats,
        "daily_limits": daily_limits,
        "days_in_month": days_in_month,
        "proc_ng_count": proc_ng,
        "proc_warn_count": proc_warn,
        "month_ng_total": ng_total,
        "month_warn_total": warn_total,
        "filter_options": filter_options,
        "mode": mode,
    }


# ---------- Checklist Ngày (Working / Non-working Day Matrix + Plan Comparison) ----------
@app.get("/api/checklist")
def get_checklist(
    scope: str = Query("internal"),
    month: str = Query(...),
    model: str = Query("SO1C34"),
    item: Optional[str] = Query(None),
    process: Optional[str] = Query(None),
    view_mode: str = Query("process"),  # 'process' | 'line' | 'machine'
    compare_plan: bool = Query(False),
    user=Depends(get_current_user),
):
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "view")
    conn = get_conn()
    q_sp = "SELECT * FROM master_specs WHERE model=?"
    p_sp: List[Any] = [model]
    if item:
        q_sp += " AND item=?"
        p_sp.append(item)
    if process:
        q_sp += " AND process=?"
        p_sp.append(process)
    q_sp += " ORDER BY item_group, id"
    specs = [dict(r) for r in conn.execute(q_sp, p_sp).fetchall()]

    meas = [dict(r) for r in conn.execute(
        "SELECT measure_date, item, process, line, shift, machine, spl_1, spl_2, spl_3, samples_json FROM measurements WHERE system_scope=? AND substr(measure_date, 1, 7)=? AND model=?",
        (scope, month, model),
    ).fetchall()]
    work_statuses = [dict(r) for r in conn.execute(
        "SELECT work_date, scope_key, status, note FROM daily_work_status WHERE substr(work_date, 1, 7)=?",
        (month,),
    ).fetchall()]
    plan_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM production_plans WHERE substr(plan_date, 1, 7)=? AND model=?",
        (month, model),
    ).fetchall()] if compare_plan else []
    conn.close()

    ws_map = {(w["work_date"], w["scope_key"]): w for w in work_statuses}
    y, m = map(int, month.split("-"))
    days_in_month = calendar.monthrange(y, m)[1]

    # Index plans by (date, process, line, shift)
    plan_map = {}
    for p in plan_rows:
        k = (p["plan_date"], p["process"], p["line"], p["shift"])
        if k not in plan_map or p.get("is_active") == 1:
            plan_map[k] = p

    rows_out = []
    total_work_cells = 0
    total_full_cells = 0
    total_plan_active_slots = 0
    total_plan_match_slots = 0

    def split_csv(val, fallback):
        arr = [x.strip() for x in (val or "").split(",") if x.strip()]
        return arr if arr else fallback

    for sp in specs:
        lines = split_csv(sp.get("lines_csv"), ["Line 1"])
        mcs = split_csv(sp.get("machines_csv"), [""])
        nds = split_csv(sp.get("needles_csv"), [""])
        req_spl = int(sp.get("sample_count") or 3)
        cc_lower = (sp.get("control_cycle") or "").lower()
        times_cnt = 2 if ("2 lần" in cc_lower or "2 time" in cc_lower or "2x" in cc_lower) else 1
        sp_meas = [r for r in meas if r["item"] == sp["item"] and r["process"] == sp["process"]]

        if view_mode == "line":
            sub_items = [
                (f"{sp['model']}|{sp['item']}|{sp['process']}|{ln}", f"{sp['process']} — {ln}", sp["item"], times_cnt * len(mcs) * len(nds),
                 lambda r, _ln=ln: r["line"] == _ln, [ln])
                for ln in lines
            ]
        elif view_mode == "machine":
            mc_list = [x for x in mcs if x] or ["-"]
            sub_items = [
                (f"{sp['model']}|{sp['item']}|{sp['process']}|{mc}", f"{sp['process']} — {mc}", sp["item"],
                 times_cnt * len(lines) * len(nds),
                 lambda r, _mc=mc: (r["machine"] or "-") == _mc, lines)
                for mc in mc_list
            ]
        else:
            sub_items = [
                (f"{sp['model']}|{sp['item']}|{sp['process']}", sp["process"], sp["item"], times_cnt * len(lines) * len(mcs) * len(nds),
                 lambda r: True, lines)
            ]

        for skey, lbl, sublbl, expected, pred, scope_lines in sub_items:
            cells = {}
            row_work = 0
            row_full = 0
            row_plan_active = 0
            row_plan_match = 0
            for d in range(1, days_in_month + 1):
                d_str = f"{month}-{d:02d}"
                day_meas = [r for r in sp_meas if r["measure_date"] == d_str and pred(r)]
                actual = len(day_meas)
                ws_obj = ws_map.get((d_str, skey)) or ws_map.get((d_str, f"{sp['model']}|{sp['item']}|{sp['process']}")) or ws_map.get((d_str, "ALL"))
                w_status = ws_obj["status"] if ws_obj else "WORK"
                w_note = ws_obj["note"] if ws_obj else ""

                plan_details = []
                if compare_plan:
                    extra_lines = sorted({r["line"] for r in day_meas} | {p["line"] for (pd, pp, pl, _), p in plan_map.items() if pd == d_str and pp == sp["process"] and view_mode != "line"})
                    eval_lines = sorted(set(scope_lines) | (set(extra_lines) if view_mode != "line" else set()))
                    has_missing = False
                    has_unplanned = False
                    has_match = False
                    for ln in eval_lines:
                        for sh in ("Day", "Night"):
                            pl = plan_map.get((d_str, sp["process"], ln, sh))
                            slot_meas = [r for r in day_meas if r["line"] == ln and r["shift"] == sh]
                            is_act = bool(pl and pl.get("is_active") == 1)
                            if is_act:
                                row_plan_active += 1
                                total_plan_active_slots += 1
                                if not slot_meas:
                                    has_missing = True
                                    plan_details.append({"line": ln, "shift": sh, "status": "MISSING_DATA", "actual": 0, "note": pl.get("note") or "Chưa nhập dữ liệu PQC"})
                                else:
                                    min_n = min(len(extract_samples(r)) for r in slot_meas)
                                    if min_n < req_spl:
                                        has_missing = True
                                        plan_details.append({"line": ln, "shift": sh, "status": "MISSING_DATA", "actual": len(slot_meas), "note": f"Thiếu mẫu ({min_n}/{req_spl} SPL)"})
                                    else:
                                        has_match = True
                                        row_plan_match += 1
                                        total_plan_match_slots += 1
                                        plan_details.append({"line": ln, "shift": sh, "status": "MATCH", "actual": len(slot_meas), "note": pl.get("note") or ""})
                            elif slot_meas:
                                has_unplanned = True
                                plan_details.append({"line": ln, "shift": sh, "status": "UNPLANNED_CHECK", "actual": len(slot_meas), "note": "Check ngoài kế hoạch (Plan nghỉ/chưa lập)"})

                    if has_missing:
                        c_state = "MISSING_DATA"
                    elif has_unplanned:
                        c_state = "UNPLANNED_CHECK"
                    elif has_match:
                        c_state = "MATCH"
                    else:
                        c_state = "PLANNED_OFF"
                else:
                    if w_status in ("OFF", "MAINTENANCE"):
                        c_state = w_status
                    else:
                        row_work += 1
                        total_work_cells += 1
                        if actual >= expected and actual > 0:
                            c_state = "FULL"
                            row_full += 1
                            total_full_cells += 1
                        elif actual > 0:
                            c_state = "PARTIAL"
                        else:
                            c_state = "MISSING"

                cells[d] = {
                    "date": d_str,
                    "actual": actual,
                    "expected": expected,
                    "state": c_state,
                    "work_status": w_status,
                    "note": w_note,
                    "plan_details": plan_details,
                }
            if compare_plan:
                comp_pct = round((row_plan_match / row_plan_active) * 100, 1) if row_plan_active else 100.0
            else:
                comp_pct = round((row_full / row_work) * 100, 1) if row_work else 100.0
            rows_out.append({
                "scope_key": skey,
                "label": lbl,
                "sublabel": sublbl,
                "process": sp["process"],
                "control_cycle": sp.get("control_cycle", ""),
                "expected": expected,
                "completeness_pct": comp_pct,
                "cells": cells,
            })

    overall_pct = round((total_full_cells / total_work_cells) * 100, 1) if total_work_cells else 100.0
    plan_compliance_pct = round((total_plan_match_slots / total_plan_active_slots) * 100, 1) if total_plan_active_slots else None
    return {
        "days_in_month": days_in_month,
        "overall_completeness": overall_pct,
        "plan_compliance_pct": plan_compliance_pct,
        "compare_plan": compare_plan,
        "rows": rows_out,
    }


@app.post("/api/checklist/status")
def set_checklist_status(req: WorkStatusReq, scope: str = Query("internal"), user=Depends(get_current_user)):
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "entry" if scope == "internal" else "edit")
    conn = get_conn()
    now = datetime.now().isoformat(timespec="seconds")
    existing = conn.execute(
        "SELECT id FROM daily_work_status WHERE work_date=? AND scope_key=?",
        (req.work_date, req.scope_key),
    ).fetchone()
    if existing:
        conn.execute(
            "UPDATE daily_work_status SET status=?, note=?, confirmed_by=?, confirmed_at=? WHERE id=?",
            (req.status, req.note.strip(), user["email"], now, existing["id"]),
        )
    else:
        conn.execute(
            "INSERT INTO daily_work_status (work_date, scope_key, status, note, confirmed_by, confirmed_at) VALUES (?, ?, ?, ?, ?, ?)",
            (req.work_date, req.scope_key, req.status, req.note.strip(), user["email"], now),
        )
    conn.commit()
    conn.close()
    return {"ok": True}


# ---------- Daily Production Plan (CRUD, Copy, Excel Import/Export) ----------
def _upsert_plan_rows(conn, rows: List[dict], user_email: str) -> int:
    now = datetime.now().isoformat(timespec="seconds")
    saved = 0
    for r in rows:
        p_date = r["plan_date"][:10]
        model = r["model"].strip()
        item = (r.get("item") or "").strip()
        proc = r["process"].strip()
        line = r["line"].strip()
        shift = r["shift"].strip()
        mc = (r.get("machine") or "ALL").strip() or "ALL"
        is_act = 1 if int(r.get("is_active", 1)) != 0 else 0
        note = (r.get("note") or "").strip()

        existing = conn.execute(
            "SELECT id FROM production_plans WHERE plan_date=? AND model=? AND process=? AND line=? AND shift=? AND machine=?",
            (p_date, model, proc, line, shift, mc),
        ).fetchone()
        if existing:
            conn.execute(
                "UPDATE production_plans SET item=?, is_active=?, note=?, updated_by=?, updated_at=? WHERE id=?",
                (item, is_act, note, user_email, now, existing["id"]),
            )
        else:
            conn.execute(
                """
                INSERT INTO production_plans (plan_date, model, item, process, line, shift, machine, is_active, note, updated_by, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (p_date, model, item, proc, line, shift, mc, is_act, note, user_email, now),
            )
        saved += 1
    return saved


@app.get("/api/plans")
def list_plans(
    start_date: Optional[str] = Query(None),
    end_date: Optional[str] = Query(None),
    month: Optional[str] = Query(None),
    model: str = Query("SO1C34"),
    shift: Optional[str] = Query(None),
    process: Optional[str] = Query(None),
    user=Depends(get_current_user),
):
    conn = get_conn()
    q = "SELECT * FROM production_plans WHERE model=?"
    params: List[Any] = [model]
    if start_date and end_date:
        q += " AND plan_date >= ? AND plan_date <= ?"
        params.extend([start_date[:10], end_date[:10]])
    elif month:
        q += " AND substr(plan_date, 1, 7) = ?"
        params.append(month[:7])
    if shift:
        q += " AND shift = ?"
        params.append(shift)
    if process:
        q += " AND process = ?"
        params.append(process)
    q += " ORDER BY plan_date, process, line, shift"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    conn.close()
    return {"plans": rows}


@app.post("/api/plans/bulk")
def save_plans_bulk(req: PlanBulkReq, user=Depends(get_current_user)):
    require_scope_perm(user, "internal", "entry")
    try:
        d_start = datetime.strptime(req.start_date[:10], "%Y-%m-%d").date()
        d_end = datetime.strptime(req.end_date[:10], "%Y-%m-%d").date()
    except ValueError:
        raise HTTPException(status_code=400, detail="Định dạng ngày không hợp lệ (YYYY-MM-DD).")
    if d_end < d_start:
        raise HTTPException(status_code=400, detail="Đến ngày phải >= Từ ngày.")
    if (d_end - d_start).days > 62:
        raise HTTPException(status_code=400, detail="Chỉ cho phép lưu tối đa 62 ngày mỗi lần.")

    shifts = [s for s in (req.shifts or ["Day"]) if s in ("Day", "Night")] or ["Day"]
    rows_to_save = []
    cur = d_start
    while cur <= d_end:
        d_str = cur.strftime("%Y-%m-%d")
        for sh in shifts:
            for it in req.items:
                rows_to_save.append({
                    "plan_date": d_str,
                    "model": req.model,
                    "item": it.item,
                    "process": it.process,
                    "line": it.line,
                    "shift": sh,
                    "machine": it.machine or "ALL",
                    "is_active": it.is_active,
                    "note": it.note,
                })
        cur += timedelta(days=1)

    conn = get_conn()
    saved = _upsert_plan_rows(conn, rows_to_save, user["email"])
    log_audit(
        conn, user, "UPSERT", "PRODUCTION_PLAN",
        f"{req.model} | {req.start_date}..{req.end_date} | {','.join(shifts)}",
        "", f"saved={saved} cells", "Cập nhật kế hoạch hoạt động (Daily Plan)"
    )
    conn.commit()
    conn.close()
    return {"ok": True, "saved": saved}


@app.post("/api/plans/copy")
def copy_plans(req: PlanCopyReq, user=Depends(get_current_user)):
    require_scope_perm(user, "internal", "entry")
    try:
        s_start = datetime.strptime(req.source_start[:10], "%Y-%m-%d").date()
        s_end = datetime.strptime(req.source_end[:10], "%Y-%m-%d").date()
        t_start = datetime.strptime(req.target_start[:10], "%Y-%m-%d").date()
    except ValueError:
        raise HTTPException(status_code=400, detail="Định dạng ngày không hợp lệ (YYYY-MM-DD).")
    if s_end < s_start:
        raise HTTPException(status_code=400, detail="Ngày kết thúc nguồn phải >= Ngày bắt đầu nguồn.")

    conn = get_conn()
    q = "SELECT * FROM production_plans WHERE model=? AND plan_date >= ? AND plan_date <= ?"
    params: List[Any] = [req.model, s_start.strftime("%Y-%m-%d"), s_end.strftime("%Y-%m-%d")]
    if req.shift:
        q += " AND shift = ?"
        params.append(req.shift)
    src_rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    if not src_rows:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy dữ liệu Plan trong khoảng thời gian nguồn.")

    rows_to_save = []
    for r in src_rows:
        orig_d = datetime.strptime(r["plan_date"][:10], "%Y-%m-%d").date()
        offset = (orig_d - s_start).days
        new_d = (t_start + timedelta(days=offset)).strftime("%Y-%m-%d")
        rows_to_save.append({
            "plan_date": new_d,
            "model": r["model"],
            "item": r.get("item") or "",
            "process": r["process"],
            "line": r["line"],
            "shift": r["shift"],
            "machine": r.get("machine") or "ALL",
            "is_active": r["is_active"],
            "note": r.get("note") or "",
        })

    saved = _upsert_plan_rows(conn, rows_to_save, user["email"])
    log_audit(
        conn, user, "COPY", "PRODUCTION_PLAN",
        f"{req.model} | {req.source_start}..{req.source_end} -> {req.target_start}",
        "", f"copied={saved} rows", "Copy kế hoạch hoạt động"
    )
    conn.commit()
    conn.close()
    return {"ok": True, "copied": saved}


@app.get("/api/plans/template")
def download_plan_template(user=Depends(get_current_user)):
    conn = get_conn()
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs ORDER BY item_group, process").fetchall()]
    conn.close()
    xlsx_bytes = generate_plan_template_bytes(specs)
    return StreamingResponse(
        iter([xlsx_bytes]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="PQC_Production_Plan_Template.xlsx"'},
    )


@app.get("/api/plans/export")
def export_plans(
    month: Optional[str] = Query(None),
    start_date: Optional[str] = Query(None),
    end_date: Optional[str] = Query(None),
    model: str = Query("SO1C34"),
    user=Depends(get_current_user),
):
    conn = get_conn()
    q = "SELECT * FROM production_plans WHERE model=?"
    params: List[Any] = [model]
    if start_date and end_date:
        q += " AND plan_date >= ? AND plan_date <= ?"
        params.extend([start_date[:10], end_date[:10]])
    elif month:
        q += " AND substr(plan_date, 1, 7) = ?"
        params.append(month[:7])
    q += " ORDER BY plan_date, process, line, shift"
    plans = [dict(r) for r in conn.execute(q, params).fetchall()]
    conn.close()
    xlsx_bytes = export_plans_excel(plans)
    lbl = month or (f"{start_date}_{end_date}" if start_date else "ALL")
    return StreamingResponse(
        iter([xlsx_bytes]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="PQC_Plan_{model}_{lbl}.xlsx"'},
    )


@app.post("/api/plans/import")
async def import_plans(file: UploadFile = File(...), user=Depends(get_current_user)):
    require_scope_perm(user, "internal", "entry")
    content = await file.read()
    parsed = parse_plan_excel(content)
    if parsed["errors"] and not parsed["rows"]:
        raise HTTPException(status_code=400, detail="; ".join(parsed["errors"]))
    conn = get_conn()
    saved = _upsert_plan_rows(conn, parsed["rows"], user["email"])
    log_audit(conn, user, "IMPORT", "PRODUCTION_PLAN", file.filename or "plan.xlsx", "", f"saved={saved}", "Import Plan từ Excel")
    conn.commit()
    conn.close()
    return {"ok": True, "saved": saved, "errors": parsed["errors"]}


# ---------- Export Monitoring Excel with Native Chart ----------
@app.get("/api/export")
def export_excel(
    scope: str = Query("internal"),
    month: str = Query("2026-12"),
    model: str = Query("SO1C34"),
    export_scope: Optional[str] = Query(None),  # 'current' | 'item' | 'group' | 'all'
    item_group: Optional[str] = Query(None),
    item: Optional[str] = Query(None),
    process: Optional[str] = Query(None),
    line: Optional[str] = Query(None),
    shift: Optional[str] = Query(None),
    machine: Optional[str] = Query(None),
    needle: Optional[str] = Query(None),
    mode: str = Query("before"),
    user=Depends(get_current_user),
):
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "view")
    if not export_scope:
        export_scope = "group" if item_group else "all"

    conn = get_conn()
    q_sp = "SELECT * FROM master_specs WHERE model=?"
    p_sp: List[Any] = [model]
    if export_scope == "current" and item and process:
        q_sp += " AND item=? AND process=?"
        p_sp.extend([item, process])
    elif export_scope == "item" and item:
        q_sp += " AND item=?"
        p_sp.append(item)
    elif export_scope == "group" and item_group:
        q_sp += " AND item_group=?"
        p_sp.append(item_group)
    q_sp += " ORDER BY item_group, id"
    specs = [dict(r) for r in conn.execute(q_sp, p_sp).fetchall()]
    if not specs:
        conn.close()
        raise HTTPException(status_code=404, detail="Không có công đoạn nào phù hợp để xuất Excel.")

    hist_rows = [dict(r) for r in conn.execute("SELECT * FROM spec_history WHERE model=?", (model,)).fetchall()]
    q_m = "SELECT * FROM measurements WHERE system_scope=? AND model=?"
    p_m: List[Any] = [scope, model]
    if month and month.upper() != "ALL":
        q_m += " AND substr(measure_date, 1, 7)=?"
        p_m.append(month)
    q_m += " ORDER BY measure_date, id"
    all_meas = [dict(r) for r in conn.execute(q_m, p_m).fetchall()]
    conn.close()

    spec_keys = {(s["item"], s["process"]) for s in specs}
    meas = []
    for r in all_meas:
        if (r["item"], r["process"]) not in spec_keys:
            continue
        if line and r["line"] != line:
            continue
        if shift and r["shift"] != shift:
            continue
        if machine and (r.get("machine") or "") != machine:
            continue
        if needle and (r.get("needle") or "") != needle:
            continue
        if mode == "after" and r.get("is_improved") == 1 and len(extract_samples(r, use_after=True)) > 0:
            r = dict(r)
            r["spl_1"], r["spl_2"], r["spl_3"] = r["after_spl_1"], r["after_spl_2"], r["after_spl_3"]
            r["samples_json"] = r.get("after_samples_json", "")
            r["status"] = r.get("after_status") or r["status"]
        meas.append(r)

    if month.upper() == "ALL":
        xlsx_bytes = export_all_data_flat_excel(specs, meas)
        filename = f"PQC_{scope.upper()}_{model}_ALL_MONTHS_{export_scope}_{mode}.xlsx"
    else:
        y, m = map(int, month.split("-"))
        days_in_month = calendar.monthrange(y, m)[1]
        daily_limits_by_spec = {}
        for sp in specs:
            dmap = {}
            for d in range(1, days_in_month + 1):
                dmap[d] = get_effective_spec(hist_rows, sp, f"{month}-{d:02d}")
            daily_limits_by_spec[(sp["item"], sp["process"])] = dmap

        active_flt = {k: v for k, v in [("line", line), ("shift", shift), ("machine", machine), ("needle", needle)] if v}
        label_part = (process or item or item_group or "ALL").replace(" ", "_")
        xlsx_bytes = export_monitoring_excel(
            month, label_part, specs, meas,
            daily_limits_by_spec=daily_limits_by_spec,
            active_filters=active_flt if export_scope == "current" else None,
        )
        filename = f"PQC_{scope.upper()}_{model}_{label_part}_{month}_{mode}.xlsx"

    return StreamingResponse(
        iter([xlsx_bytes]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )
