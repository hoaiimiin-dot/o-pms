import os
import json
import uuid
import hashlib
import calendar
from datetime import datetime, timedelta
from typing import Optional, List, Any, Dict
from fastapi import FastAPI, Request, Response, Depends, HTTPException, UploadFile, File, Query, Form
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from itsdangerous import URLSafeTimedSerializer, BadSignature, SignatureExpired

from database import (
    get_conn, init_db, hash_password, verify_password,
    get_db_status, extract_samples, samples_to_legacy, build_record_key, build_spec_snapshot,
)
from spc_engine import (
    evaluate_ok_ng, compute_daily_and_monthly_stats, calc_cpk_imr,
    compute_histogram, generate_spc_insights, parse_decimal_samples, build_samples_json, to_decimal,
    compute_spc_capability_and_stability, compute_boxplot, compare_before_after, SPC_METHOD_VERSION,
)
from excel_io import (
    generate_import_template_bytes, parse_import_excel, parse_import_excel_with_mapping,
    parse_checksheet_excel,
    export_monitoring_excel, export_all_data_flat_excel,
    generate_plan_template_bytes, export_plans_excel, parse_plan_excel,
)

from pdf_io import generate_customer_report_pdf

ENV = os.environ.get("ENV", "development").strip().lower()
SECRET_KEY = os.environ.get("PQC_SECRET_KEY", "pqc-monitoring-dev-secret-change-in-prod")
if ENV == "production" and SECRET_KEY == "pqc-monitoring-dev-secret-change-in-prod":
    raise RuntimeError("ENV=production requires a strong PQC_SECRET_KEY environment variable.")
SERIALIZER = URLSafeTimedSerializer(SECRET_KEY)
COOKIE_NAME = "pqc_session"

app = FastAPI(title="O-PMS — Optrontec Vina PQC Monitoring System")
allowed_origins = [o.strip() for o in os.environ.get("ALLOWED_ORIGINS", "").split(",") if o.strip()]
if allowed_origins:
    app.add_middleware(
        CORSMiddleware,
        allow_origins=allowed_origins,
        allow_credentials=True,
        allow_methods=["*"],
        allow_headers=["*"],
    )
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
    if u["role"] == "operator":
        u["role"] = "pqc_operator"
    if u["role"] == "admin":
        u["perm_check"] = "edit"
        u["perm_monitoring"] = "edit"
    elif u["role"] == "customer_viewer":
        u["perm_check"] = "none"
        u["perm_monitoring"] = "view"
    return u


def normalize_scope(scope: str) -> str:
    s = (scope or "").strip().lower()
    if s in ("customer", "data_monitoring", "monitoring"):
        return "customer"
    return "internal"


def require_scope_perm(user: dict, scope: str, min_level: str):
    """
    Granular RBAC check across 4 roles:
    - admin: full access
    - qa_manager: Check + Monitoring per perm_check/perm_monitoring, plus Spec/Control Limit management
    - pqc_operator: Check entry/view, Monitoring per perm_monitoring
    - customer_viewer: strictly Monitoring view only (no Check access)
    """
    role = user.get("role", "pqc_operator")
    if role == "admin":
        return
    sc = normalize_scope(scope)
    if role == "customer_viewer":
        if sc != "customer" or min_level != "view":
            raise HTTPException(status_code=403, detail="Customer Viewer chỉ được xem Data Monitoring.")
        return
    if sc == "internal":
        rank = {"none": 0, "view": 1, "entry": 2, "edit": 3}
        user_lvl = user.get("perm_check", "entry")
    else:
        rank = {"none": 0, "view": 1, "entry": 1, "edit": 2}
        user_lvl = user.get("perm_monitoring", "view")
    if rank.get(user_lvl, 0) < rank.get(min_level, 1):
        raise HTTPException(status_code=403, detail="Bạn không có quyền thực hiện thao tác này.")


def require_spec_editor(user=Depends(get_current_user)):
    if user.get("role") not in ("admin", "qa_manager"):
        raise HTTPException(status_code=403, detail="Chỉ Admin hoặc QA Manager mới được chỉnh sửa Spec / Control Limit.")
    return user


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
    matched.sort(key=lambda x: (x["effective_date"], int(x.get("version") or 1), x["id"]), reverse=True)
    top = dict(matched[0])
    merged = dict(base_spec)
    for k in ("spec_type", "spec_text", "usl", "cl", "lsl", "ucl", "lcl", "control_cycle"):
        merged[k] = top.get(k)
    merged["nominal_value"] = top.get("nominal_value") if top.get("nominal_value") is not None else top.get("cl")
    merged["version"] = int(top.get("version") or 1)
    return merged


def get_effective_control_limit(ctrl_rows: list, model: str, item: str, process: str, line: str, machine: str, shift: str, target_date: str) -> Optional[dict]:
    """Resolve APPROVED control limit by process stream & effective_date <= target_date."""
    matched = [
        c for c in ctrl_rows
        if c["model_id"] == model
        and c["item_id"] == item
        and c["process_id"] == process
        and c.get("approval_status", "APPROVED") == "APPROVED"
        and c["effective_date"] <= target_date
        and c["line"] in (line, "ALL")
        and c["machine"] in (machine or "ALL", "ALL")
        and c["shift"] in (shift, "ALL")
    ]
    if not matched:
        return None
    def specificity(c):
        return (
            1 if c["line"] == line else 0,
            1 if c["machine"] == (machine or "ALL") else 0,
            1 if c["shift"] == shift else 0,
            c["effective_date"],
            int(c.get("version") or 1),
            c["id"],
        )
    matched.sort(key=specificity, reverse=True)
    return dict(matched[0])


def require_admin(user=Depends(get_current_user)):
    if user["role"] != "admin":
        raise HTTPException(status_code=403, detail="Chỉ Admin mới có quyền thực hiện thao tác này.")
    return user


def log_audit(conn, user, action: str, target_type: str, target_name: str, old_val: str, new_val: str, reason: str = "", request: Optional[Request] = None):
    req_id = str(uuid.uuid4())[:12]
    ip_addr = request.client.host if (request and request.client) else ""
    conn.execute(
        """
        INSERT INTO audit_logs
        (changed_at, user_id, user_email, user_name, action, target_type, target_name, entity_type, entity_id, old_value, new_value, reason, request_id, ip_address)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (datetime.now().isoformat(timespec="seconds"), user.get("id"), user["email"], user["full_name"],
         action, target_type, target_name, target_type, target_name, old_val, new_val, reason, req_id, ip_addr),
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
    action_note: str = ""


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
    conflict_mode: str = "smart_sync"  # legacy alias
    policy: Optional[str] = None  # 'KEEP_EXISTING' | 'REPLACE_EXISTING' | 'CREATE_NEW_VERSION'
    data_stage: str = "BEFORE"  # 'BEFORE' | 'AFTER'
    project_id: Optional[int] = None
    idempotency_key: Optional[str] = None


class ControlLimitReq(BaseModel):
    model_id: str
    item_id: str
    process_id: str
    line: str = "ALL"
    machine: str = "ALL"
    shift: str = "ALL"
    chart_type: str = "I-MR"
    ucl: Optional[float] = None
    center_line: Optional[float] = None
    lcl: Optional[float] = None
    calculation_method: str = "I-MR"
    baseline_start_date: str = ""
    baseline_end_date: str = ""
    effective_date: str
    approval_status: str = "APPROVED"
    source_type: str = "MANUAL_APPROVED"


class CustomerAccessReq(BaseModel):
    project_id: int
    customer_name: str = "Customer"
    can_view: int = 1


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
    return {"ok": True, "user": {"id": uid, "email": email_clean, "full_name": req.full_name.strip(), "role": "pqc_operator", "perm_check": "entry", "perm_monitoring": "view"}}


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
    role = "pqc_operator" if user["role"] == "operator" else user["role"]
    p_chk = "edit" if role == "admin" else ("none" if role == "customer_viewer" else user["perm_check"])
    p_mon = "edit" if role == "admin" else ("view" if role == "customer_viewer" else user["perm_monitoring"])
    u_out = {"id": user["id"], "email": user["email"], "full_name": user["full_name"], "role": role, "perm_check": p_chk, "perm_monitoring": p_mon}
    if role == "admin":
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
    role = "pqc_operator" if req.role == "operator" else req.role
    if role not in ("admin", "qa_manager", "pqc_operator", "customer_viewer"):
        conn.close()
        raise HTTPException(status_code=400, detail="Role không hợp lệ (admin, qa_manager, pqc_operator, customer_viewer).")
    now = datetime.now().isoformat(timespec="seconds")
    p_chk = "edit" if role == "admin" else ("none" if role == "customer_viewer" else req.perm_check)
    p_mon = "edit" if role == "admin" else ("view" if role == "customer_viewer" else req.perm_monitoring)
    conn.execute(
        "INSERT INTO users (email, full_name, password_hash, role, perm_check, perm_monitoring, is_active, created_at) VALUES (?, ?, ?, ?, ?, ?, 1, ?)",
        (email, req.full_name.strip(), hash_password(req.password), role, p_chk, p_mon, now),
    )
    log_audit(conn, admin, "CREATE", "USER", email, "", f"name={req.full_name}, role={role}, check={p_chk}, mon={p_mon}", "Admin tạo tài khoản")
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
    role = "pqc_operator" if req.role == "operator" else req.role
    if role not in ("admin", "qa_manager", "pqc_operator", "customer_viewer"):
        conn.close()
        raise HTTPException(status_code=400, detail="Role không hợp lệ.")
    p_chk = "edit" if role == "admin" else ("none" if role == "customer_viewer" else req.perm_check)
    p_mon = "edit" if role == "admin" else ("view" if role == "customer_viewer" else req.perm_monitoring)
    if req.password:
        conn.execute(
            "UPDATE users SET full_name=?, role=?, perm_check=?, perm_monitoring=?, is_active=?, password_hash=? WHERE id=?",
            (req.full_name.strip(), role, p_chk, p_mon, req.is_active, hash_password(req.password), uid),
        )
    else:
        conn.execute(
            "UPDATE users SET full_name=?, role=?, perm_check=?, perm_monitoring=?, is_active=? WHERE id=?",
            (req.full_name.strip(), role, p_chk, p_mon, req.is_active, uid),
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


@app.get("/api/users/{uid}/customer-access")
def get_user_customer_access(uid: int, admin=Depends(require_admin)):
    conn = get_conn()
    rows = [dict(r) for r in conn.execute("SELECT * FROM user_customer_access WHERE user_id = ?", (uid,)).fetchall()]
    conn.close()
    return {"access": rows}


@app.post("/api/users/{uid}/customer-access")
def set_user_customer_access(uid: int, req: CustomerAccessReq, admin=Depends(require_admin)):
    conn = get_conn()
    now = datetime.now().isoformat(timespec="seconds")
    ex = conn.execute("SELECT id FROM user_customer_access WHERE user_id=? AND project_id=?", (uid, req.project_id)).fetchone()
    if ex:
        conn.execute("UPDATE user_customer_access SET customer_name=?, can_view=? WHERE id=?", (req.customer_name, req.can_view, ex["id"]))
    else:
        conn.execute(
            "INSERT INTO user_customer_access (user_id, project_id, customer_name, can_view, created_at) VALUES (?, ?, ?, ?, ?)",
            (uid, req.project_id, req.customer_name, req.can_view, now),
        )
    log_audit(conn, admin, "UPSERT", "CUSTOMER_ACCESS", f"user={uid}|proj={req.project_id}", "", f"can_view={req.can_view}", "Phân quyền Customer Viewer")
    conn.commit()
    conn.close()
    return {"ok": True}


# ---------- Master Specs, Spec History, Control Limit History & Audit Log ----------
@app.get("/api/specs")
def list_specs(include_inactive: bool = Query(False), user=Depends(get_current_user)):
    conn = get_conn()
    q = "SELECT * FROM master_specs" + ("" if include_inactive else " WHERE is_active = 1") + " ORDER BY item_group, model, process"
    rows = conn.execute(q).fetchall()
    conn.close()
    return {"specs": [dict(r) for r in rows]}


@app.post("/api/specs")
def create_spec(req: SpecReq, editor=Depends(require_spec_editor), request: Request = None):
    if req.sample_count < 1 or req.sample_count > 20:
        raise HTTPException(status_code=400, detail="Số lượng sample (sample_count) phải từ 1 đến 20.")
    conn = get_conn()
    existing = conn.execute("SELECT id, is_active FROM master_specs WHERE model=? AND item=? AND process=?", (req.model.strip(), req.item.strip(), req.process.strip())).fetchone()
    if existing:
        conn.close()
        raise HTTPException(status_code=400, detail="Cấu hình Model / Item / Công đoạn này đã tồn tại (hoặc đang ở trạng thái Soft Delete).")
    now = datetime.now().isoformat(timespec="seconds")
    eff_date = (req.effective_date or now[:10]).strip()[:10]
    if conn.execute(
        "SELECT id FROM spec_history WHERE model=? AND item=? AND process=? AND effective_date=?",
        (req.model.strip(), req.item.strip(), req.process.strip(), eff_date),
    ).fetchone():
        conn.close()
        raise HTTPException(status_code=400, detail=f"Đã tồn tại Spec cho ngày hiệu lực {eff_date} (chồng lấn effective_date).")

    conn.execute(
        """
        INSERT INTO master_specs
        (model, item_group, item, process, spec_type, spec_text, usl, cl, lsl, ucl, lcl, control_cycle, unit, measure_machine, lines_csv, machines_csv, needles_csv, sample_count, is_active, version, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, 1, ?)
        """,
        (req.model.strip(), req.item_group.strip(), req.item.strip(), req.process.strip(), req.spec_type, req.spec_text,
         req.usl, req.cl, req.lsl, req.ucl, req.lcl, req.control_cycle.strip(), req.unit.strip(), req.measure_machine.strip(),
         req.lines_csv, req.machines_csv, req.needles_csv, int(req.sample_count), now),
    )
    conn.execute(
        """
        INSERT INTO spec_history
        (model, item, process, model_id, item_id, process_id, spec_type, spec_text, usl, cl, nominal_value, lsl, ucl, lcl, unit, control_cycle, effective_date, version, changed_at, created_at, changed_by, reason)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?, ?, ?)
        """,
        (req.model.strip(), req.item.strip(), req.process.strip(), req.model.strip(), req.item.strip(), req.process.strip(),
         req.spec_type, req.spec_text, req.usl, req.cl, req.cl, req.lsl, req.ucl, req.lcl, req.unit.strip(), req.control_cycle.strip(),
         eff_date, now, now, editor["email"], req.reason or "Thêm mới cấu hình"),
    )
    if req.ucl is not None or req.lcl is not None or req.cl is not None:
        conn.execute(
            """
            INSERT INTO control_limit_history
            (model_id, item_id, process_id, line, machine, shift, chart_type, ucl, center_line, lcl, calculation_method, effective_date, version, approval_status, source_type, created_by, created_at)
            VALUES (?, ?, ?, 'ALL', 'ALL', 'ALL', 'I-MR', ?, ?, ?, 'I-MR', ?, 1, 'APPROVED', 'MANUAL_APPROVED', ?, ?)
            """,
            (req.model.strip(), req.item.strip(), req.process.strip(), req.ucl, req.cl, req.lcl, eff_date, editor["email"], now),
        )
    new_val = f"Spec={req.spec_text} (USL={req.usl}, Nominal={req.cl}, LSL={req.lsl}, SampleCount={req.sample_count}, Eff={eff_date})"
    log_audit(conn, editor, "CREATE", "SPEC", f"{req.model} | {req.item} | {req.process}", "", new_val, req.reason or "Thêm mới cấu hình", request)
    conn.commit()
    conn.close()
    return {"ok": True}


@app.put("/api/specs/{sid}")
def update_spec(sid: int, req: SpecReq, editor=Depends(require_spec_editor), request: Request = None):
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
    new_ver = int(old.get("version") or 1) + 1

    # Prevent overlapping effective_date with an existing spec_history version if Spec limits changed
    dup_eff = conn.execute(
        "SELECT id FROM spec_history WHERE model=? AND item=? AND process=? AND effective_date=?",
        (req.model.strip(), req.item.strip(), req.process.strip(), eff_date),
    ).fetchone()
    if dup_eff and (old["usl"] != req.usl or old["lsl"] != req.lsl or old["cl"] != req.cl):
        conn.close()
        raise HTTPException(status_code=400, detail=f"Ngày hiệu lực {eff_date} đã có phiên bản Spec. Vui lòng chọn ngày hiệu lực khác để không chồng lấn lịch sử.")

    conn.execute(
        """
        UPDATE master_specs
        SET model=?, item_group=?, item=?, process=?, spec_type=?, spec_text=?, usl=?, cl=?, lsl=?, ucl=?, lcl=?, control_cycle=?, unit=?, measure_machine=?, lines_csv=?, machines_csv=?, needles_csv=?, sample_count=?, version=?, updated_at=?
        WHERE id=?
        """,
        (req.model.strip(), req.item_group.strip(), req.item.strip(), req.process.strip(), req.spec_type, req.spec_text,
         req.usl, req.cl, req.lsl, req.ucl, req.lcl, req.control_cycle.strip(), req.unit.strip(), req.measure_machine.strip(),
         req.lines_csv, req.machines_csv, req.needles_csv, int(req.sample_count), new_ver, now, sid),
    )
    if not dup_eff:
        conn.execute(
            """
            INSERT INTO spec_history
            (model, item, process, model_id, item_id, process_id, spec_type, spec_text, usl, cl, nominal_value, lsl, ucl, lcl, unit, control_cycle, effective_date, version, changed_at, created_at, changed_by, reason)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (req.model.strip(), req.item.strip(), req.process.strip(), req.model.strip(), req.item.strip(), req.process.strip(),
             req.spec_type, req.spec_text, req.usl, req.cl, req.cl, req.lsl, req.ucl, req.lcl, req.unit.strip(), req.control_cycle.strip(),
             eff_date, new_ver, now, now, editor["email"], req.reason.strip()),
        )
    old_val = f"Spec={old['spec_text']} (USL={old['usl']}, CL={old['cl']}, LSL={old['lsl']}, v={old.get('version',1)})"
    new_val = f"Spec={req.spec_text} (USL={req.usl}, CL={req.cl}, LSL={req.lsl}, v={new_ver}, Eff={eff_date})"
    log_audit(conn, editor, "UPDATE", "SPEC", f"{req.model} | {req.item} | {req.process}", old_val, new_val, req.reason.strip(), request)
    conn.commit()
    conn.close()
    return {"ok": True}


@app.delete("/api/specs/{sid}")
def delete_spec(sid: int, reason: str = Query(""), editor=Depends(require_spec_editor), request: Request = None):
    """Soft Delete (is_active = 0): never cascades delete to measurements or monitoring_records."""
    conn = get_conn()
    old = conn.execute("SELECT * FROM master_specs WHERE id = ?", (sid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy cấu hình.")
    old = dict(old)
    conn.execute("UPDATE master_specs SET is_active = 0, updated_at = ? WHERE id = ?", (datetime.now().isoformat(timespec="seconds"), sid))
    old_val = f"Spec={old['spec_text']} (is_active=1)"
    log_audit(conn, editor, "SOFT_DELETE", "SPEC", f"{old['model']} | {old['item']} | {old['process']}", old_val, "is_active=0", reason or "Ngừng sử dụng cấu hình (Soft Delete)", request)
    conn.commit()
    conn.close()
    return {"ok": True, "soft_deleted": True}


@app.get("/api/control-limits")
def list_control_limits(
    model: Optional[str] = Query(None),
    item: Optional[str] = Query(None),
    process: Optional[str] = Query(None),
    user=Depends(get_current_user),
):
    conn = get_conn()
    q = "SELECT * FROM control_limit_history WHERE 1=1"
    params: List[Any] = []
    if model:
        q += " AND model_id = ?"
        params.append(model)
    if item:
        q += " AND item_id = ?"
        params.append(item)
    if process:
        q += " AND process_id = ?"
        params.append(process)
    q += " ORDER BY effective_date DESC, version DESC, id DESC LIMIT 300"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    conn.close()
    return {"control_limits": rows}


@app.post("/api/control-limits")
def create_control_limit(req: ControlLimitReq, editor=Depends(require_spec_editor), request: Request = None):
    if req.source_type not in ("AUTO_CALC", "MANUAL_APPROVED"):
        raise HTTPException(status_code=400, detail="source_type phải là AUTO_CALC hoặc MANUAL_APPROVED.")
    conn = get_conn()
    now = datetime.now().isoformat(timespec="seconds")
    prev = conn.execute(
        "SELECT MAX(version) AS mv FROM control_limit_history WHERE model_id=? AND item_id=? AND process_id=? AND line=? AND machine=? AND shift=?",
        (req.model_id, req.item_id, req.process_id, req.line, req.machine, req.shift),
    ).fetchone()
    mv = prev["mv"] if isinstance(prev, dict) else prev[0]
    ver = int(mv or 0) + 1
    conn.execute(
        """
        INSERT INTO control_limit_history
        (model_id, item_id, process_id, line, machine, shift, chart_type, ucl, center_line, lcl,
         calculation_method, baseline_start_date, baseline_end_date, effective_date, version, approval_status, source_type, created_by, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (req.model_id, req.item_id, req.process_id, req.line, req.machine, req.shift, req.chart_type,
         req.ucl, req.center_line, req.lcl, req.calculation_method, req.baseline_start_date, req.baseline_end_date,
         req.effective_date[:10], ver, req.approval_status, req.source_type, editor["email"], now),
    )
    log_audit(conn, editor, "CREATE", "CONTROL_LIMIT", f"{req.model_id}|{req.process_id}|{req.line}|{req.shift}", "",
              f"UCL={req.ucl}, CL={req.center_line}, LCL={req.lcl}, v={ver}", f"Control limit ({req.source_type})", request)
    conn.commit()
    conn.close()
    return {"ok": True, "version": ver}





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
def download_import_template(template_type: str = Query("check"), user=Depends(get_current_user)):
    conn = get_conn()
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs WHERE is_active = 1 ORDER BY item_group, process").fetchall()]
    conn.close()
    xlsx_bytes = generate_import_template_bytes(specs, template_type=template_type)
    fname_map = {
        "check": "PQC_Check_Data_Template.xlsx",
        "monitoring_before": "PQC_Monitoring_Before_Template.xlsx",
        "monitoring_after": "PQC_Monitoring_After_Template.xlsx",
    }
    fname = fname_map.get(template_type.lower(), "PQC_Simple_Import_Template.xlsx")
    return StreamingResponse(
        iter([xlsx_bytes]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )


@app.post("/api/import/preview")
async def preview_import(file: UploadFile = File(...), user=Depends(get_current_user)):
    content = await file.read()
    conn = get_conn()
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs WHERE is_active = 1").fetchall()]
    conn.close()
    spec_map = {(s["model"], s["item"], s["process"]): s for s in specs}
    result = parse_import_excel(content, spec_map)
    return result


# ---------- Independent Monitoring Import (Project -> BEFORE/AFTER -> Mapping -> Preview -> Commit) ----------
class MonitoringImportCommitReq(BaseModel):
    project_id: Optional[int] = None
    model: str = "SO1C34"
    data_stage: str = "BEFORE"  # 'BEFORE' | 'AFTER'
    file_name: str = "import.xlsx"
    rows: List[MeasurementReq]


@app.post("/api/monitoring/import/preview")
async def preview_monitoring_import(
    file: UploadFile = File(...),
    col_mapping: Optional[str] = Form(None),
    user=Depends(get_current_user),
):
    require_scope_perm(user, "customer", "edit")
    content = await file.read()
    mapping_dict = json.loads(col_mapping) if col_mapping else None
    conn = get_conn()
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs WHERE is_active = 1").fetchall()]
    conn.close()
    spec_map = {(s["model"], s["item"], s["process"]): s for s in specs}
    return parse_import_excel_with_mapping(content, spec_map, mapping_dict)


@app.post("/api/monitoring/import/commit")
def commit_monitoring_import(req: MonitoringImportCommitReq, user=Depends(get_current_user), request: Request = None):
    require_scope_perm(user, "customer", "edit")
    stage = "AFTER" if (req.data_stage or "BEFORE").upper() == "AFTER" else "BEFORE"
    conn = get_conn()
    proj_id = _get_or_create_project(conn, req.model, req.project_id)
    now = datetime.now().isoformat(timespec="seconds")

    dv = conn.execute(
        "SELECT * FROM monitoring_dataset_versions WHERE project_id=? AND stage=? ORDER BY version_number DESC LIMIT 1",
        (proj_id, stage),
    ).fetchone()
    if not dv or dict(dv).get("status") == "RELEASED":
        next_ver = (int(dict(dv)["version_number"]) + 1) if dv else 1
        conn.execute(
            "INSERT INTO monitoring_dataset_versions (project_id, stage, version_number, status, note, created_by, created_at) VALUES (?, ?, ?, 'DRAFT', ?, ?, ?)",
            (proj_id, stage, next_ver, f"Imported from {req.file_name}", user["email"], now),
        )
        dv = conn.execute(
            "SELECT * FROM monitoring_dataset_versions WHERE project_id=? AND stage=? AND version_number=?",
            (proj_id, stage, next_ver),
        ).fetchone()
    dv_id = dict(dv)["id"]

    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs WHERE is_active = 1").fetchall()]
    hist_rows = [dict(r) for r in conn.execute("SELECT * FROM spec_history").fetchall()]
    ctrl_rows = [dict(r) for r in conn.execute("SELECT * FROM control_limit_history WHERE approval_status='APPROVED'").fetchall()]
    spec_map = {(s["model"], s["item"], s["process"]): s for s in specs}

    valid_rows = 0
    ng_rows = 0
    for row in req.rows:
        base_sp = spec_map.get((row.model, row.item, row.process))
        if not base_sp:
            continue
        sp = get_effective_spec(hist_rows, base_sp, row.measure_date)
        ctrl = get_effective_control_limit(ctrl_rows, row.model, row.item, row.process, row.line, row.machine, row.shift, row.measure_date)
        try:
            dec_samples, str_samples = _resolve_req_samples_decimal(row.samples, row.spl_1, row.spl_2, row.spl_3)
        except ValueError as ve:
            conn.close()
            raise HTTPException(status_code=400, detail=str(ve))
        eff_ucl = ctrl["ucl"] if ctrl else sp.get("ucl")
        eff_lcl = ctrl["lcl"] if ctrl else sp.get("lcl")
        status, ng_details = evaluate_ok_ng(
            dec_samples, sp["spec_type"], sp["usl"], sp["lsl"], eff_ucl, eff_lcl,
            expected_sample_count=int(base_sp.get("sample_count") or 3),
        )
        if status == "NG":
            ng_rows += 1
        s1, s2, s3 = samples_to_legacy(dec_samples)
        sj = build_samples_json(str_samples)
        snap = build_spec_snapshot(sp, "LIVE_SPEC", ctrl)
        bkey = build_record_key(row.measure_date, row.model, row.item, row.process, row.shift, row.line, row.time_slot, row.machine, row.needle)

        ex = conn.execute("SELECT id, is_manual_edited FROM monitoring_records WHERE dataset_version_id=? AND business_key=?", (dv_id, bkey)).fetchone()
        if ex:
            if dict(ex).get("is_manual_edited") == 1:
                continue
            conn.execute(
                "UPDATE monitoring_records SET samples_json=?, sample_count=?, spl_1=?, spl_2=?, spl_3=?, status=?, ng_details=?, updated_at=? WHERE id=?",
                (sj, len(dec_samples), s1, s2, s3, status, ng_details, now, dict(ex)["id"]),
            )
        else:
            conn.execute(
                """
                INSERT INTO monitoring_records
                (dataset_version_id, data_stage, source_system, source_record_id, business_key,
                 measure_date, model, item, process, shift, line, time_slot, machine, needle,
                 samples_json, sample_count, spl_1, spl_2, spl_3, status, ng_details,
                 is_manual_edited, measurement_sequence, is_released, created_by, created_at, updated_at)
                VALUES (?, ?, 'EXCEL_MONITORING_IMPORT', NULL, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 1, 0, ?, ?, ?)
                """,
                (dv_id, stage, bkey, row.measure_date, row.model, row.item, row.process, row.shift, row.line, row.time_slot,
                 row.machine, row.needle, sj, len(dec_samples), s1, s2, s3, status, ng_details, user["email"], now, now),
            )
            rec_id = conn.execute("SELECT id FROM monitoring_records WHERE dataset_version_id=? AND business_key=?", (dv_id, bkey)).fetchone()["id"]
            conn.execute(
                "INSERT INTO monitoring_spec_snapshots (monitoring_record_id, snapshot_json, snapshot_source, created_at) VALUES (?, ?, 'LIVE_SPEC', ?)",
                (rec_id, snap, now),
            )
        valid_rows += 1

    conn.execute(
        """
        INSERT INTO monitoring_import_batches
        (project_id, dataset_version_id, data_stage, file_name, total_rows, valid_rows, ng_rows, error_rows, status, imported_by, imported_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, 0, 'COMMITTED', ?, ?)
        """,
        (proj_id, dv_id, stage, req.file_name, len(req.rows), valid_rows, ng_rows, user["email"], now),
    )
    batch_id = conn.execute("SELECT MAX(id) AS mid FROM monitoring_import_batches").fetchone()["mid"]
    log_audit(conn, user, "IMPORT", "MONITORING_IMPORT", f"Batch#{batch_id} ({req.file_name})", "", f"stage={stage}, valid={valid_rows}, ng={ng_rows}", "Import Data Monitoring độc lập", request)
    conn.commit()
    conn.close()
    return {"ok": True, "batch_id": batch_id, "dataset_version_id": dv_id, "inserted_or_updated": valid_rows, "ng_count": ng_rows}


def _resolve_req_samples_decimal(req_samples: Optional[List[Any]], s1: Any, s2: Any, s3: Any):
    raw = [x for x in req_samples if x is not None and str(x).strip() != ""] if req_samples is not None else [x for x in (s1, s2, s3) if x is not None and str(x).strip() != ""]
    return parse_decimal_samples(raw)


@app.post("/api/import/confirm")
def confirm_import(req: ImportConfirmReq, scope: str = Query("internal"), user=Depends(get_current_user), request: Request = None):
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "entry")
    conn = get_conn()
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs WHERE is_active = 1").fetchall()]
    hist_rows = [dict(r) for r in conn.execute("SELECT * FROM spec_history").fetchall()]
    ctrl_rows = [dict(r) for r in conn.execute("SELECT * FROM control_limit_history WHERE approval_status='APPROVED'").fetchall()]
    spec_map = {(s["model"], s["item"], s["process"]): s for s in specs}
    now = datetime.now().isoformat(timespec="seconds")
    inserted = 0
    ng_count = 0

    for row in req.rows:
        base_sp = spec_map.get((row.model, row.item, row.process))
        if not base_sp:
            continue
        sp = get_effective_spec(hist_rows, base_sp, row.measure_date)
        ctrl = get_effective_control_limit(ctrl_rows, row.model, row.item, row.process, row.line, row.machine, row.shift, row.measure_date)
        try:
            dec_samples, str_samples = _resolve_req_samples_decimal(row.samples, row.spl_1, row.spl_2, row.spl_3)
        except ValueError as ve:
            conn.close()
            raise HTTPException(status_code=400, detail=str(ve))
        s1, s2, s3 = samples_to_legacy(dec_samples)
        sj = build_samples_json(str_samples)
        snap = build_spec_snapshot(sp, "LIVE_SPEC", ctrl)
        rk = build_record_key(row.measure_date, row.model, row.item, row.process, row.shift, row.line, row.time_slot, row.machine, row.needle)
        eff_ucl = ctrl["ucl"] if ctrl else sp.get("ucl")
        eff_lcl = ctrl["lcl"] if ctrl else sp.get("lcl")
        status, ng_details = evaluate_ok_ng(
            dec_samples, sp["spec_type"], sp["usl"], sp["lsl"], eff_ucl, eff_lcl,
            expected_sample_count=int(base_sp.get("sample_count") or 3),
        )
        if status == "NG":
            ng_count += 1
        conn.execute(
            """
            INSERT INTO measurements
            (measure_date, model, item, process, shift, line, time_slot, machine, needle, spl_1, spl_2, spl_3,
             samples_json, sample_count, spec_snapshot_json, snapshot_source, status, ng_details, system_scope, record_key, is_manual_edited, created_by, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'LIVE_SPEC', ?, ?, ?, ?, ?, ?, ?)
            """,
            (row.measure_date, row.model, row.item, row.process, row.shift, row.line, row.time_slot,
             row.machine, row.needle, s1, s2, s3, sj, len(dec_samples), snap, status, ng_details, scope, rk, 1 if scope == "customer" else 0, user["email"], now),
        )
        inserted += 1

    conn.commit()
    conn.close()
    return {"ok": True, "inserted": inserted, "ng_count": ng_count}


@app.post("/api/import/checksheet/preview")
async def preview_checksheet_import(
    file: UploadFile = File(...),
    custom_proc_map: Optional[str] = Form(None),
    default_date: Optional[str] = Form(None),
    user=Depends(get_current_user),
):
    content = await file.read()
    cmap = json.loads(custom_proc_map) if custom_proc_map else None
    conn = get_conn()
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs WHERE is_active = 1").fetchall()]
    conn.close()
    spec_map = {(s["model"], s["item"], s["process"]): s for s in specs}
    return parse_checksheet_excel(content, spec_map, cmap, file_name=file.filename or "", default_date=default_date or "")


class ChecksheetRowReq(BaseModel):
    measure_date: str
    model: str
    item: str
    process: str
    shift: str
    line: str
    time_slot: str
    machine: str = "MC1"
    needle: str = "#1"
    data_stage: str = "BEFORE"
    samples: List[Any]
    after_samples: Optional[List[Any]] = None


class ChecksheetCommitReq(BaseModel):
    rows: List[ChecksheetRowReq]


@app.post("/api/import/checksheet/commit")
def commit_checksheet_import(req: ChecksheetCommitReq, scope: str = Query("internal"), user=Depends(get_current_user), request: Request = None):
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "entry")
    conn = get_conn()
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs WHERE is_active = 1").fetchall()]
    hist_rows = [dict(r) for r in conn.execute("SELECT * FROM spec_history").fetchall()]
    ctrl_rows = [dict(r) for r in conn.execute("SELECT * FROM control_limit_history WHERE approval_status='APPROVED'").fetchall()]
    spec_map = {(s["model"], s["item"], s["process"]): s for s in specs}
    spec_fallback = {(s["item"], s["process"]): s for s in specs}
    now = datetime.now().isoformat(timespec="seconds")
    inserted = 0
    updated_after = 0
    ng_count = 0

    # Group BEFORE & AFTER rows by business key so they merge cleanly into one measurement record
    grouped = {}
    for row in req.rows:
        rk = build_record_key(row.measure_date, row.model, row.item, row.process, row.shift, row.line, row.time_slot, row.machine, row.needle)
        if rk not in grouped:
            grouped[rk] = {"meta": row, "before": None, "after": None}
        stg = (row.data_stage or "BEFORE").upper()
        if stg == "AFTER":
            grouped[rk]["after"] = row.samples
        else:
            grouped[rk]["before"] = row.samples
            if row.after_samples:
                grouped[rk]["after"] = row.after_samples

    for rk, grp in grouped.items():
        row = grp["meta"]
        base_sp = spec_map.get((row.model, row.item, row.process)) or spec_fallback.get((row.item, row.process))
        if not base_sp:
            continue
        sp = get_effective_spec(hist_rows, base_sp, row.measure_date)
        ctrl = get_effective_control_limit(ctrl_rows, row.model, row.item, row.process, row.line, row.machine, row.shift, row.measure_date)
        eff_ucl = ctrl["ucl"] if ctrl else sp.get("ucl")
        eff_lcl = ctrl["lcl"] if ctrl else sp.get("lcl")
        exp_cnt = int(base_sp.get("sample_count") or 3)

        b_samples_raw = grp["before"]
        a_samples_raw = grp["after"]

        # If only AFTER is present, check if an existing BEFORE record exists in DB
        if not b_samples_raw and a_samples_raw:
            existing = conn.execute(
                "SELECT id FROM measurements WHERE system_scope=? AND record_key=? ORDER BY id DESC LIMIT 1",
                (scope, rk),
            ).fetchone()
            dec_a, str_a = parse_decimal_samples(a_samples_raw)
            a_st, a_det = evaluate_ok_ng(dec_a, sp["spec_type"], sp["usl"], sp["lsl"], eff_ucl, eff_lcl, expected_sample_count=exp_cnt)
            a_s1, a_s2, a_s3 = samples_to_legacy(dec_a)
            aj = build_samples_json(str_a)
            if existing:
                conn.execute(
                    """
                    UPDATE measurements SET
                        after_spl_1=?, after_spl_2=?, after_spl_3=?, after_samples_json=?,
                        after_status=?, after_ng_details=?, is_improved=1, updated_at=?
                    WHERE id=?
                    """,
                    (a_s1, a_s2, a_s3, aj, a_st, a_det, now, _scalar(existing)),
                )
                updated_after += 1
                continue
            b_samples_raw = a_samples_raw

        dec_samples, str_samples = parse_decimal_samples(b_samples_raw)
        status, ng_details = evaluate_ok_ng(dec_samples, sp["spec_type"], sp["usl"], sp["lsl"], eff_ucl, eff_lcl, expected_sample_count=exp_cnt)
        if status == "NG":
            ng_count += 1
        s1, s2, s3 = samples_to_legacy(dec_samples)
        sj = build_samples_json(str_samples)
        snap = build_spec_snapshot(sp, "LIVE_SPEC", ctrl)

        a_s1 = a_s2 = a_s3 = None
        aj = ""
        a_st = ""
        a_det = ""
        is_imp = 0
        if a_samples_raw:
            dec_a, str_a = parse_decimal_samples(a_samples_raw)
            a_st, a_det = evaluate_ok_ng(dec_a, sp["spec_type"], sp["usl"], sp["lsl"], eff_ucl, eff_lcl, expected_sample_count=exp_cnt)
            a_s1, a_s2, a_s3 = samples_to_legacy(dec_a)
            aj = build_samples_json(str_a)
            is_imp = 1
            updated_after += 1

        conn.execute(
            """
            INSERT INTO measurements
            (measure_date, model, item, process, shift, line, time_slot, machine, needle,
             spl_1, spl_2, spl_3, samples_json, sample_count, spec_snapshot_json, snapshot_source,
             status, ng_details, after_spl_1, after_spl_2, after_spl_3, after_samples_json, after_status, after_ng_details,
             is_improved, system_scope, record_key, is_manual_edited, created_by, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'LIVE_SPEC', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (row.measure_date, row.model, row.item, row.process, row.shift, row.line, row.time_slot,
             row.machine, row.needle, s1, s2, s3, sj, len(dec_samples), snap,
             status, ng_details, a_s1, a_s2, a_s3, aj, a_st, a_det, is_imp, scope, rk, 1 if scope == "customer" else 0, user["email"], now),
        )
        inserted += 1

    log_audit(conn, user, "IMPORT", "CHECKSHEET_IMPORT", f"scope={scope}", "", f"inserted={inserted}, after={updated_after}, ng={ng_count}", "Import Checksheet Multi-Sheet", request)
    conn.commit()
    conn.close()
    return {"ok": True, "inserted": inserted, "updated_after": updated_after, "ng_count": ng_count}


@app.post("/api/measurements")
def add_single_measurement(req: MeasurementReq, scope: str = Query("internal"), user=Depends(get_current_user), request: Request = None):
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "entry" if scope == "internal" else "edit")
    conn = get_conn()
    base_sp = conn.execute(
        "SELECT * FROM master_specs WHERE model=? AND item=? AND process=? AND is_active=1",
        (req.model, req.item, req.process),
    ).fetchone()
    if not base_sp:
        conn.close()
        raise HTTPException(status_code=400, detail="Không tìm thấy Spec đang hoạt động cho Model/Item/Công đoạn đã chọn.")
    try:
        dec_samples, str_samples = _resolve_req_samples_decimal(req.samples, req.spl_1, req.spl_2, req.spl_3)
    except ValueError as ve:
        conn.close()
        raise HTTPException(status_code=400, detail=str(ve))
    hist_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM spec_history WHERE model=? AND item=? AND process=?",
        (req.model, req.item, req.process),
    ).fetchall()]
    ctrl_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM control_limit_history WHERE model_id=? AND item_id=? AND process_id=? AND approval_status='APPROVED'",
        (req.model, req.item, req.process),
    ).fetchall()]
    sp = get_effective_spec(hist_rows, dict(base_sp), req.measure_date)
    ctrl = get_effective_control_limit(ctrl_rows, req.model, req.item, req.process, req.line, req.machine, req.shift, req.measure_date)
    eff_ucl = ctrl["ucl"] if ctrl else sp.get("ucl")
    eff_lcl = ctrl["lcl"] if ctrl else sp.get("lcl")
    status, ng_details = evaluate_ok_ng(
        dec_samples, sp["spec_type"], sp["usl"], sp["lsl"], eff_ucl, eff_lcl,
        expected_sample_count=int(dict(base_sp).get("sample_count") or 3),
    )
    s1, s2, s3 = samples_to_legacy(dec_samples)
    sj = build_samples_json(str_samples)
    snap = build_spec_snapshot(sp, "LIVE_SPEC", ctrl)
    rk = build_record_key(req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot, req.machine, req.needle)
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        INSERT INTO measurements
        (measure_date, model, item, process, shift, line, time_slot, machine, needle, spl_1, spl_2, spl_3,
         samples_json, sample_count, spec_snapshot_json, snapshot_source, status, ng_details, action_note, system_scope, record_key, is_manual_edited, created_by, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'LIVE_SPEC', ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot,
         req.machine, req.needle, s1, s2, s3, sj, len(dec_samples), snap, status, ng_details, req.action_note.strip(), scope, rk, 1 if scope == "customer" else 0, user["email"], now),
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
    q = "SELECT * FROM measurements WHERE system_scope = ? AND COALESCE(is_deleted, 0) = 0"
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
def update_measurement(mid: int, req: MeasurementReq, user=Depends(get_current_user), request: Request = None):
    conn = get_conn()
    old = conn.execute("SELECT * FROM measurements WHERE id = ? AND COALESCE(is_deleted, 0) = 0", (mid,)).fetchone()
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
    try:
        dec_samples, str_samples = _resolve_req_samples_decimal(req.samples, req.spl_1, req.spl_2, req.spl_3)
    except ValueError as ve:
        conn.close()
        raise HTTPException(status_code=400, detail=str(ve))
    hist_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM spec_history WHERE model=? AND item=? AND process=?",
        (req.model, req.item, req.process),
    ).fetchall()]
    ctrl_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM control_limit_history WHERE model_id=? AND item_id=? AND process_id=? AND approval_status='APPROVED'",
        (req.model, req.item, req.process),
    ).fetchall()]
    sp = get_effective_spec(hist_rows, dict(base_sp), req.measure_date)
    ctrl = get_effective_control_limit(ctrl_rows, req.model, req.item, req.process, req.line, req.machine, req.shift, req.measure_date)
    eff_ucl = ctrl["ucl"] if ctrl else sp.get("ucl")
    eff_lcl = ctrl["lcl"] if ctrl else sp.get("lcl")
    status, ng_details = evaluate_ok_ng(
        dec_samples, sp["spec_type"], sp["usl"], sp["lsl"], eff_ucl, eff_lcl,
        expected_sample_count=int(dict(base_sp).get("sample_count") or 3),
    )
    s1, s2, s3 = samples_to_legacy(dec_samples)
    sj = build_samples_json(str_samples)
    snap = build_spec_snapshot(sp, "LIVE_SPEC", ctrl)
    rk = build_record_key(req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot, req.machine, req.needle)
    is_cust = old["system_scope"] == "customer"
    conn.execute(
        """
        UPDATE measurements
        SET measure_date=?, model=?, item=?, process=?, shift=?, line=?, time_slot=?,
            machine=?, needle=?, spl_1=?, spl_2=?, spl_3=?, samples_json=?, sample_count=?, spec_snapshot_json=?, snapshot_source='LIVE_SPEC', record_key=?, status=?, ng_details=?, action_note=?, is_manual_edited=?
        WHERE id=?
        """,
        (req.measure_date, req.model, req.item, req.process, req.shift, req.line, req.time_slot,
         req.machine, req.needle, s1, s2, s3, sj, len(dec_samples), snap, rk, status, ng_details, req.action_note.strip(),
         1 if is_cust else old.get("is_manual_edited", 0), mid),
    )
    if is_cust:
        # Also mark monitoring_records as manual_edited
        conn.execute(
            "UPDATE monitoring_records SET samples_json=?, sample_count=?, spl_1=?, spl_2=?, spl_3=?, status=?, ng_details=?, is_manual_edited=1, updated_at=? WHERE business_key=?",
            (sj, len(dec_samples), s1, s2, s3, status, ng_details, datetime.now().isoformat(timespec="seconds"), rk),
        )
    old_val = f"{old['measure_date']} | {old['item']} | {old['process']} | SPL={extract_samples(old)} -> {old['status']}"
    new_val = f"{req.measure_date} | {req.item} | {req.process} | SPL={str_samples} -> {status}"
    act_type = "CUSTOMER_EDIT" if is_cust else "MEASUREMENT"
    reason_txt = "Sửa tay bên Customer (Đã khóa bảo vệ Transfer)" if is_cust else "Chỉnh sửa dữ liệu đo"
    log_audit(conn, user, "UPDATE", act_type, f"ID#{mid} {req.process}", old_val, new_val, reason_txt, request)
    conn.commit()
    conn.close()
    return {"ok": True, "status": status, "ng_details": ng_details, "is_manual_edited": 1 if is_cust else 0}


@app.put("/api/measurements/{mid}/after")
def update_measurement_after(mid: int, req: AfterMeasurementReq, user=Depends(get_current_user), request: Request = None):
    require_scope_perm(user, "internal", "edit")
    conn = get_conn()
    old = conn.execute("SELECT * FROM measurements WHERE id = ? AND COALESCE(is_deleted, 0) = 0", (mid,)).fetchone()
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
    try:
        dec_after, str_after = _resolve_req_samples_decimal(req.after_samples, req.after_spl_1, req.after_spl_2, req.after_spl_3)
    except ValueError as ve:
        conn.close()
        raise HTTPException(status_code=400, detail=str(ve))
    hist_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM spec_history WHERE model=? AND item=? AND process=?",
        (old["model"], old["item"], old["process"]),
    ).fetchall()]
    sp = get_effective_spec(hist_rows, dict(base_sp), old["measure_date"])
    after_status, after_ng = evaluate_ok_ng(dec_after, sp["spec_type"], sp["usl"], sp["lsl"], sp.get("ucl"), sp.get("lcl"))
    a1, a2, a3 = samples_to_legacy(dec_after)
    aj = build_samples_json(str_after)
    conn.execute(
        """
        UPDATE measurements
        SET after_spl_1=?, after_spl_2=?, after_spl_3=?, after_samples_json=?, after_status=?, after_ng_details=?, action_note=?, is_improved=1
        WHERE id=?
        """,
        (a1, a2, a3, aj, after_status, after_ng, req.action_note.strip(), mid),
    )
    log_audit(
        conn, user, "UPDATE", "AFTER_NG", f"ID#{mid} {old['process']}",
        f"Before={old['status']} {extract_samples(old)}",
        f"After={after_status} {str_after}",
        req.action_note.strip() or "Nhập kết quả đo lại sau xử lý NG",
        request,
    )
    conn.commit()
    conn.close()
    return {"ok": True, "after_status": after_status, "after_ng_details": after_ng}


@app.delete("/api/measurements/{mid}")
def delete_measurement(mid: int, user=Depends(get_current_user), request: Request = None):
    """Soft Delete measurement (is_deleted = 1) to preserve auditability."""
    conn = get_conn()
    old = conn.execute("SELECT system_scope, process, measure_date FROM measurements WHERE id = ?", (mid,)).fetchone()
    if old:
        require_scope_perm(user, old["system_scope"], "edit")
        conn.execute("UPDATE measurements SET is_deleted = 1 WHERE id = ?", (mid,))
        log_audit(conn, user, "SOFT_DELETE", "MEASUREMENT", f"ID#{mid} {old['process']}", old["measure_date"], "is_deleted=1", "Xóa mềm dòng đo", request)
        conn.commit()
    conn.close()
    return {"ok": True, "soft_deleted": True}





# ---------- Monitoring DB, Dataset Versioning & Transfer Engine (Admin Only) ----------
def _resolve_transfer_policy(req: TransferReq) -> str:
    if req.policy:
        p = req.policy.strip().upper()
        if p in ("KEEP_EXISTING", "REPLACE_EXISTING", "CREATE_NEW_VERSION"):
            return p
    cm = (req.conflict_mode or "smart_sync").lower()
    if cm == "append_only":
        return "KEEP_EXISTING"
    return "REPLACE_EXISTING"


def _query_transfer_candidates(conn, req: TransferReq):
    where_clauses = ["model = ?", "COALESCE(is_deleted, 0) = 0"]
    base_params: List[Any] = [req.model]
    scope_mode = (req.scope_mode or "month").lower()
    if scope_mode == "date":
        if not req.target_date:
            raise HTTPException(status_code=400, detail="Vui lòng chọn Ngày cần Transfer.")
        where_clauses.append("measure_date = ?")
        base_params.append(req.target_date[:10])
        scope_desc = req.target_date[:10]
    elif scope_mode == "range":
        if not req.start_date or not req.end_date:
            raise HTTPException(status_code=400, detail="Vui lòng chọn Từ ngày và Đến ngày.")
        where_clauses.append("measure_date >= ? AND measure_date <= ?")
        base_params.extend([req.start_date[:10], req.end_date[:10]])
        scope_desc = f"{req.start_date[:10]}..{req.end_date[:10]}"
    else:
        if not req.month:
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
    return internal_rows, where_sql, base_params, allowed_pairs, scope_desc


def _get_or_create_project(conn, model: str, project_id: Optional[int] = None) -> int:
    if project_id:
        row = conn.execute("SELECT id FROM monitoring_projects WHERE id = ?", (project_id,)).fetchone()
        if row:
            return row["id"] if isinstance(row, dict) else row[0]
    code = f"{model}_DEFAULT"
    row = conn.execute("SELECT id FROM monitoring_projects WHERE project_code = ?", (code,)).fetchone()
    if row:
        return row["id"] if isinstance(row, dict) else row[0]
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        "INSERT INTO monitoring_projects (project_code, name, model, customer_name, is_active, created_at) VALUES (?, ?, ?, 'Customer', 1, ?)",
        (code, f"{model} Customer Monitoring", model, now),
    )
    row = conn.execute("SELECT id FROM monitoring_projects WHERE project_code = ?", (code,)).fetchone()
    return row["id"] if isinstance(row, dict) else row[0]


@app.get("/api/monitoring/datasets")
def list_monitoring_datasets(model: str = Query("SO1C34"), user=Depends(get_current_user)):
    require_scope_perm(user, "customer", "view")
    conn = get_conn()
    proj_id = _get_or_create_project(conn, model)
    rows = [dict(r) for r in conn.execute(
        "SELECT * FROM monitoring_dataset_versions WHERE project_id = ? ORDER BY stage, version_number DESC",
        (proj_id,),
    ).fetchall()]
    conn.close()
    return {"project_id": proj_id, "datasets": rows}


@app.post("/api/monitoring/datasets/{vid}/release")
def release_monitoring_dataset(vid: int, admin=Depends(require_admin), request: Request = None):
    conn = get_conn()
    dv = conn.execute("SELECT * FROM monitoring_dataset_versions WHERE id = ?", (vid,)).fetchone()
    if not dv:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy Dataset Version.")
    conn.execute("UPDATE monitoring_dataset_versions SET status = 'RELEASED' WHERE id = ?", (vid,))
    conn.execute("UPDATE monitoring_records SET is_released = 1 WHERE dataset_version_id = ?", (vid,))
    log_audit(conn, admin, "RELEASE", "DATASET_VERSION", f"DV#{vid}", "DRAFT", "RELEASED", "Release Customer Report Dataset", request)
    conn.commit()
    conn.close()
    return {"ok": True, "status": "RELEASED"}


@app.post("/api/transfer/preview")
def preview_transfer(req: TransferReq, admin=Depends(require_admin)):
    conn = get_conn()
    try:
        internal_rows, _, _, _, scope_desc = _query_transfer_candidates(conn, req)
    except HTTPException:
        conn.close()
        raise
    policy = _resolve_transfer_policy(req)
    stage = "AFTER" if (req.data_stage or "BEFORE").upper() == "AFTER" else "BEFORE"
    proj_id = _get_or_create_project(conn, req.model, req.project_id)

    dv = conn.execute(
        "SELECT * FROM monitoring_dataset_versions WHERE project_id=? AND stage=? ORDER BY version_number DESC LIMIT 1",
        (proj_id, stage),
    ).fetchone()
    existing_map = {}
    dv_released = False
    if dv:
        dv = dict(dv)
        dv_released = dv.get("status") == "RELEASED"
        for mr in conn.execute("SELECT id, business_key, is_manual_edited, is_released FROM monitoring_records WHERE dataset_version_id=?", (dv["id"],)).fetchall():
            existing_map[mr["business_key"]] = dict(mr)

    to_insert, to_update, protected, skipped_existing, skipped_ng = 0, 0, 0, 0, 0
    sample_preview = []
    for r in internal_rows:
        if stage == "AFTER":
            if r.get("is_improved") == 1 and r.get("after_status") == "OK":
                eff_samples = extract_samples(r, use_after=True, as_decimal=True)
            else:
                skipped_ng += 1
                continue
        else:
            if r["status"] == "OK":
                eff_samples = extract_samples(r, use_after=False, as_decimal=True)
            elif r["status"] == "NG" and r.get("is_improved") == 1 and r.get("after_status") == "OK":
                eff_samples = extract_samples(r, use_after=True, as_decimal=True)
            else:
                skipped_ng += 1
                continue
        if not eff_samples:
            skipped_ng += 1
            continue

        bkey = r.get("record_key") or build_record_key(
            r["measure_date"], r["model"], r["item"], r["process"],
            r["shift"], r["line"], r["time_slot"], r.get("machine") or "", r.get("needle") or ""
        )
        ex = existing_map.get(bkey)
        action = "INSERT"
        if policy == "CREATE_NEW_VERSION":
            to_insert += 1
        elif ex:
            if policy == "KEEP_EXISTING":
                skipped_existing += 1
                action = "SKIP_EXISTING"
            elif ex.get("is_manual_edited") == 1 or ex.get("is_released") == 1 or dv_released:
                protected += 1
                action = "PROTECTED"
            else:
                to_update += 1
                action = "UPDATE"
        else:
            to_insert += 1
        if len(sample_preview) < 15:
            sample_preview.append({
                "measure_date": r["measure_date"], "process": r["process"], "line": r["line"],
                "shift": r["shift"], "samples": [str(x) for x in eff_samples], "action": action,
            })

    conn.close()
    return {
        "ok": True,
        "scope_desc": scope_desc,
        "policy": policy,
        "data_stage": stage,
        "to_insert": to_insert,
        "to_update": to_update,
        "protected_count": protected,
        "skipped_existing": skipped_existing,
        "skipped_ng": skipped_ng,
        "sample_preview": sample_preview,
    }


@app.post("/api/transfer")
def transfer_to_customer(req: TransferReq, admin=Depends(require_admin), request: Request = None):
    """
    Concurrency-safe, idempotent Transfer Engine from Check -> Independent Monitoring DB.
    Policies: KEEP_EXISTING | REPLACE_EXISTING | CREATE_NEW_VERSION.
    Stages: BEFORE | AFTER (independent datasets).
    """
    conn = get_conn()
    policy = _resolve_transfer_policy(req)
    stage = "AFTER" if (req.data_stage or "BEFORE").upper() == "AFTER" else "BEFORE"
    idem_key = (req.idempotency_key or "").strip() or f"auto_{uuid.uuid4().hex}"

    # Acquire concurrency lock (PostgreSQL advisory lock or SQLite IMMEDIATE transaction)
    if conn.is_pg:
        conn.execute("SELECT pg_advisory_xact_lock(9021042)")
    else:
        conn.execute("BEGIN IMMEDIATE")

    # Idempotency check
    prev_batch = conn.execute("SELECT * FROM monitoring_batches WHERE idempotency_key = ?", (idem_key,)).fetchone()
    if prev_batch:
        pb = dict(prev_batch)
        conn.commit()
        conn.close()
        return {
            "ok": True,
            "idempotent_replay": True,
            "batch_id": pb["id"],
            "inserted": pb["inserted_count"],
            "updated": pb["updated_count"],
            "skipped_protected": pb["skipped_count"],
            "skipped_existing": 0,
            "skipped_ng": 0,
        }

    try:
        internal_rows, where_sql, base_params, allowed_pairs, scope_desc = _query_transfer_candidates(conn, req)
    except HTTPException:
        conn.close()
        raise

    proj_id = _get_or_create_project(conn, req.model, req.project_id)
    now = datetime.now().isoformat(timespec="seconds")

    # Create batch record first
    conn.execute(
        """
        INSERT INTO monitoring_batches (project_id, idempotency_key, policy, scope_json, status, created_by, created_at)
        VALUES (?, ?, ?, ?, 'PROCESSING', ?, ?)
        """,
        (proj_id, idem_key, policy, json.dumps({"scope": scope_desc, "stage": stage, "model": req.model}), admin["email"], now),
    )
    batch_row = conn.execute("SELECT id FROM monitoring_batches WHERE idempotency_key = ?", (idem_key,)).fetchone()
    batch_id = batch_row["id"] if isinstance(batch_row, dict) else batch_row[0]

    # Resolve target dataset version
    dv = conn.execute(
        "SELECT * FROM monitoring_dataset_versions WHERE project_id=? AND stage=? ORDER BY version_number DESC LIMIT 1",
        (proj_id, stage),
    ).fetchone()

    if policy == "CREATE_NEW_VERSION" or not dv:
        next_ver = (int(dict(dv)["version_number"]) + 1) if dv else 1
        conn.execute(
            """
            INSERT INTO monitoring_dataset_versions (project_id, stage, version_number, source_batch_id, status, note, created_by, created_at)
            VALUES (?, ?, ?, ?, 'DRAFT', ?, ?, ?)
            """,
            (proj_id, stage, next_ver, batch_id, f"Transfer ({scope_desc})", admin["email"], now),
        )
        dv = conn.execute(
            "SELECT * FROM monitoring_dataset_versions WHERE project_id=? AND stage=? AND version_number=?",
            (proj_id, stage, next_ver),
        ).fetchone()
    dv = dict(dv)
    dv_id = dv["id"]
    dv_released = dv.get("status") == "RELEASED"

    existing_mon = {
        r["business_key"]: dict(r)
        for r in conn.execute("SELECT * FROM monitoring_records WHERE dataset_version_id = ?", (dv_id,)).fetchall()
    }

    # Compatibility sync with legacy customer scope in measurements for BEFORE stage
    existing_cust_rows = [
        dict(r) for r in conn.execute(
            "SELECT id, source_id, record_key, is_manual_edited FROM measurements WHERE system_scope = 'customer' AND model = ? AND COALESCE(is_deleted,0)=0",
            (req.model,),
        ).fetchall()
    ]
    existing_by_source = {r["source_id"]: r for r in existing_cust_rows if r.get("source_id") is not None}
    existing_by_rk = {r["record_key"]: r for r in existing_cust_rows if r.get("record_key")}

    inserted = 0
    updated = 0
    skipped_protected = 0
    skipped_existing = 0
    skipped_ng = 0

    for r in internal_rows:
        if stage == "AFTER":
            if r.get("is_improved") == 1 and r.get("after_status") == "OK":
                eff_samples = extract_samples(r, use_after=True, as_decimal=True)
            else:
                skipped_ng += 1
                continue
        else:
            if r["status"] == "OK":
                eff_samples = extract_samples(r, use_after=False, as_decimal=True)
            elif r["status"] == "NG" and r.get("is_improved") == 1 and r.get("after_status") == "OK":
                eff_samples = extract_samples(r, use_after=True, as_decimal=True)
            else:
                skipped_ng += 1
                continue

        if not eff_samples:
            skipped_ng += 1
            continue

        s1, s2, s3 = samples_to_legacy(eff_samples)
        sj = build_samples_json([str(x) for x in eff_samples])
        bkey = r.get("record_key") or build_record_key(
            r["measure_date"], r["model"], r["item"], r["process"],
            r["shift"], r["line"], r["time_slot"], r.get("machine") or "", r.get("needle") or ""
        )

        mon_ex = existing_mon.get(bkey)
        if mon_ex:
            if policy == "KEEP_EXISTING":
                skipped_existing += 1
                continue
            if mon_ex.get("is_manual_edited") == 1 or mon_ex.get("is_released") == 1 or dv_released:
                skipped_protected += 1
                continue
            # Save old version into monitoring_record_versions before replacing
            v_row = conn.execute("SELECT MAX(version_number) AS mv FROM monitoring_record_versions WHERE monitoring_record_id=?", (mon_ex["id"],)).fetchone()
            next_rv = int((v_row["mv"] if isinstance(v_row, dict) else v_row[0]) or 0) + 1
            conn.execute(
                """
                INSERT INTO monitoring_record_versions
                (monitoring_record_id, version_number, samples_json, sample_count, status, changed_by, change_reason, changed_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (mon_ex["id"], next_rv, mon_ex["samples_json"], mon_ex["sample_count"], mon_ex["status"], admin["email"], f"Replaced by batch #{batch_id}", now),
            )
            conn.execute(
                """
                UPDATE monitoring_records
                SET source_record_id=?, samples_json=?, sample_count=?, spl_1=?, spl_2=?, spl_3=?, status='OK', ng_details='', updated_at=?
                WHERE id=?
                """,
                (r["id"], sj, len(eff_samples), s1, s2, s3, now, mon_ex["id"]),
            )
            updated += 1
        else:
            conn.execute(
                """
                INSERT INTO monitoring_records
                (dataset_version_id, data_stage, source_system, source_record_id, business_key,
                 measure_date, model, item, process, shift, line, time_slot, machine, needle,
                 samples_json, sample_count, spl_1, spl_2, spl_3, status, ng_details,
                 is_manual_edited, measurement_sequence, is_released, created_by, created_at, updated_at)
                VALUES (?, ?, 'O-PMS-CHECK', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'OK', '', 0, 1, 0, ?, ?, ?)
                """,
                (dv_id, stage, r["id"], bkey, r["measure_date"], r["model"], r["item"], r["process"],
                 r["shift"], r["line"], r["time_slot"], r.get("machine") or "", r.get("needle") or "",
                 sj, len(eff_samples), s1, s2, s3, admin["email"], now, now),
            )
            inserted += 1

        # Sync legacy customer scope in measurements for BEFORE stage compatibility
        if stage == "BEFORE":
            cust = existing_by_source.get(r["id"]) or existing_by_rk.get(bkey)
            if cust:
                if policy != "KEEP_EXISTING" and cust.get("is_manual_edited") != 1:
                    conn.execute(
                        """
                        UPDATE measurements
                        SET measure_date=?, model=?, item=?, process=?, shift=?, line=?, time_slot=?,
                            machine=?, needle=?, spl_1=?, spl_2=?, spl_3=?, samples_json=?, sample_count=?, source_id=?, record_key=?, status='OK', ng_details=''
                        WHERE id=?
                        """,
                        (r["measure_date"], r["model"], r["item"], r["process"], r["shift"], r["line"], r["time_slot"],
                         r["machine"], r["needle"], s1, s2, s3, sj, len(eff_samples), r["id"], bkey, cust["id"]),
                    )
            else:
                conn.execute(
                    """
                    INSERT INTO measurements
                    (measure_date, model, item, process, shift, line, time_slot, machine, needle,
                     spl_1, spl_2, spl_3, samples_json, sample_count, spec_snapshot_json, snapshot_source, status, ng_details, system_scope, source_id, record_key, is_manual_edited, created_by, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'OK', '', 'customer', ?, ?, 0, ?, ?)
                    """,
                    (r["measure_date"], r["model"], r["item"], r["process"], r["shift"], r["line"], r["time_slot"],
                     r["machine"], r["needle"], s1, s2, s3, sj, len(eff_samples), r.get("spec_snapshot_json") or "", r.get("snapshot_source") or "LIVE_SPEC", r["id"], bkey, admin["email"], now),
                )

    conn.execute(
        "UPDATE monitoring_batches SET status='COMPLETED', inserted_count=?, updated_count=?, skipped_count=? WHERE id=?",
        (inserted, updated, skipped_protected + skipped_existing, batch_id),
    )
    log_audit(
        conn, admin, "TRANSFER", "MONITORING_BATCH",
        f"Batch#{batch_id} | {req.model} | {scope_desc} | {policy} | {stage}",
        "", f"inserted={inserted}, updated={updated}, protected={skipped_protected}, existing={skipped_existing}, skipped_ng={skipped_ng}",
        f"Transfer Check -> Monitoring DB ({policy})", request,
    )
    conn.commit()
    conn.close()
    return {
        "ok": True,
        "batch_id": batch_id,
        "dataset_version_id": dv_id,
        "dataset_version_number": dv["version_number"],
        "policy": policy,
        "data_stage": stage,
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
            "SELECT * FROM master_specs WHERE model=? AND item_group=? AND is_active=1 ORDER BY id",
            (model, item_group),
        ).fetchall()]
    else:
        specs = [dict(r) for r in conn.execute(
            "SELECT * FROM master_specs WHERE model=? AND is_active=1 ORDER BY item_group, id",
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
        "SELECT * FROM measurements WHERE system_scope=? AND model=? AND measure_date >= ? AND measure_date <= ? AND COALESCE(is_deleted,0)=0",
        (scope, model, start_date, end_date),
    ).fetchall()]
    plan_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM production_plans WHERE model=? AND plan_date >= ? AND plan_date <= ?",
        (model, start_date, end_date),
    ).fetchall()]
    internal_check_rows = rows if scope == "internal" else [dict(r) for r in conn.execute(
        "SELECT * FROM measurements WHERE system_scope='internal' AND model=? AND measure_date >= ? AND measure_date <= ? AND COALESCE(is_deleted,0)=0",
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
    ok_rate = round((ok_count / total_records) * 100, 2) if total_records else None
    warning_rate = round((warn_count / total_records) * 100, 2) if total_records else None
    ng_rate = round((ng_count / total_records) * 100, 2) if total_records else None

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
        spc_res = compute_spc_capability_and_stability(p_rows, s, s.get("unit", ""), s.get("measure_machine", ""))
        p_cpk = spc_res["cpk"]
        p_ok_rate = round((p_ok / p_total) * 100, 2) if p_total else None
        p_ng_rate = round((p_ng / p_total) * 100, 2) if p_total else None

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
            "ppk": spc_res["ppk"],
            "stability_status": spc_res["stability_status"],
            "capability_status": spc_res["capability_status"],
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

    # Lowest Cpk & Pass Count (>= 1.33) across filtered processes
    cpk_vals = [p["cpk"] for p in process_comparison if p["cpk"] is not None]
    lowest_cpk = min(cpk_vals) if cpk_vals else None
    cpk_pass_count = sum(1 for c in cpk_vals if c >= 1.33)
    cpk_total_count = len(cpk_vals)
    avg_cpk = lowest_cpk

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
    boxplot = compute_boxplot(sel_vals)
    if sel_spec:
        spec_meta = {
            "process": sel_spec["process"],
            "item": sel_spec["item"],
            "unit": sel_spec["unit"],
            "usl": sel_spec["usl"],
            "ucl": sel_spec.get("ucl"),
            "cl": sel_spec.get("cl"),
            "lcl": sel_spec.get("lcl"),
            "lsl": sel_spec["lsl"],
        }
        histogram["spec"] = spec_meta
        boxplot["spec"] = spec_meta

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
            "warning_rate": warning_rate,
            "ng_rate": ng_rate,
            "avg_cpk": avg_cpk,
            "lowest_cpk": lowest_cpk,
            "cpk_pass_count": cpk_pass_count,
            "cpk_total_count": cpk_total_count,
        },
        "alerts": alerts,
        "plan_alerts": plan_alerts,
        "plan_compliance_pct": plan_compliance_pct,
        "process_comparison": process_comparison,
        "pareto": pareto,
        "histogram": histogram,
        "boxplot": boxplot,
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
        "SELECT * FROM measurements WHERE system_scope=? AND substr(measure_date, 1, 7)=? AND model=? AND item=? AND process=? AND COALESCE(is_deleted,0)=0",
        (scope, month, model, sp["item"], process),
    ).fetchall()]
    ng_total = conn.execute(
        "SELECT COUNT(*) AS cnt FROM measurements WHERE system_scope=? AND substr(measure_date, 1, 7)=? AND status='NG' AND COALESCE(is_deleted,0)=0",
        (scope, month),
    ).fetchone()["cnt"]
    warn_total = conn.execute(
        "SELECT COUNT(*) AS cnt FROM measurements WHERE system_scope=? AND substr(measure_date, 1, 7)=? AND status='WARNING' AND COALESCE(is_deleted,0)=0",
        (scope, month),
    ).fetchone()["cnt"]
    if scope == "customer" and mode == "after":
        after_mon = [dict(r) for r in conn.execute(
            "SELECT * FROM monitoring_records WHERE data_stage='AFTER' AND substr(measure_date,1,7)=? AND model=? AND item=? AND process=?",
            (month, model, sp["item"], process),
        ).fetchall()]
        if after_mon:
            by_bkey = {r["business_key"]: r for r in after_mon}
            for r in all_proc_rows:
                bk = r.get("record_key") or ""
                if bk in by_bkey:
                    r["after_samples_json"] = by_bkey[bk]["samples_json"]
                    r["after_status"] = by_bkey[bk]["status"]
                    r["is_improved"] = 1
                elif r.get("status") == "OK":
                    r["after_samples_json"] = r.get("samples_json")
                    r["after_status"] = "OK"
                    r["is_improved"] = 1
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
                                is_explicit_off = bool(pl and (pl.get("plan_type") == "PLANNED_OFF" or pl.get("is_active") == 0))
                                plan_details.append({
                                    "line": ln, "shift": sh, "status": "UNPLANNED_CHECK",
                                    "alert_code": "CHECK_ON_PLANNED_OFF" if is_explicit_off else "UNPLANNED_CHECK",
                                    "actual": len(slot_meas),
                                    "note": "CHECK_ON_PLANNED_OFF: Có dữ liệu đo vào ngày Plan ghi nghỉ!" if is_explicit_off else "Check ngoài kế hoạch (chưa lập Plan)",
                                })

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
        plan_type = r.get("plan_type") or ("PLANNED_WORK" if is_act == 1 else "PLANNED_OFF")
        if plan_type == "PLANNED_OFF":
            is_act = 0
        note = (r.get("note") or "").strip()

        existing = conn.execute(
            "SELECT id FROM production_plans WHERE plan_date=? AND model=? AND process=? AND line=? AND shift=? AND machine=?",
            (p_date, model, proc, line, shift, mc),
        ).fetchone()
        if existing:
            conn.execute(
                "UPDATE production_plans SET item=?, is_active=?, plan_type=?, note=?, updated_by=?, updated_at=? WHERE id=?",
                (item, is_act, plan_type, note, user_email, now, existing["id"]),
            )
        else:
            conn.execute(
                """
                INSERT INTO production_plans (plan_date, model, item, process, line, shift, machine, is_active, plan_type, note, updated_by, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (p_date, model, item, proc, line, shift, mc, is_act, plan_type, note, user_email, now),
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


# ---------- Improvement Management & Evidences ----------
ALLOWED_IMP_STATUSES = {
    "Open", "In Progress", "Waiting Verification", "Verified", "Closed", "Rejected", "Reopened"
}
EVIDENCE_MAX_BYTES = int(os.environ.get("EVIDENCE_MAX_BYTES", str(5 * 1024 * 1024)))
ALLOWED_EVIDENCE_MIMES = {
    ".png": ("image/png", b"\x89PNG\r\n\x1a\n"),
    ".jpg": ("image/jpeg", b"\xff\xd8\xff"),
    ".jpeg": ("image/jpeg", b"\xff\xd8\xff"),
    ".pdf": ("application/pdf", b"%PDF"),
    ".xlsx": ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", b"PK\x03\x04"),
}


class ImprovementReq(BaseModel):
    improvement_code: Optional[str] = None
    project_name: str
    model: str
    item: str
    process: str
    before_dataset_version_id: Optional[int] = None
    after_dataset_version_id: Optional[int] = None
    problem_description: str = ""
    occurrence_reason: str = ""
    root_cause: str = ""
    corrective_action: str = ""
    preventive_action: str = ""
    owner: str = ""
    start_date: str = ""
    implementation_date: str = ""
    verification_date: str = ""
    verification_method: str = ""
    verification_result: str = ""
    status: str = "Open"


@app.get("/api/improvements")
def list_improvements(model: Optional[str] = Query(None), status: Optional[str] = Query(None), user=Depends(get_current_user)):
    conn = get_conn()
    q = "SELECT * FROM improvement_projects WHERE 1=1"
    params: List[Any] = []
    if model:
        q += " AND model = ?"
        params.append(model)
    if status:
        q += " AND status = ?"
        params.append(status)
    q += " ORDER BY id DESC"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    conn.close()
    return {"improvements": rows}


@app.post("/api/improvements")
def create_improvement(req: ImprovementReq, editor=Depends(require_spec_editor), request: Request = None):
    if req.status not in ALLOWED_IMP_STATUSES:
        raise HTTPException(status_code=400, detail="Trạng thái Improvement không hợp lệ.")
    if req.status in ("Verified", "Closed") and not req.verification_result.strip():
        raise HTTPException(status_code=400, detail="Bắt buộc có kết quả Verification mới được chuyển sang Verified/Closed.")
    conn = get_conn()
    now = datetime.now().isoformat(timespec="seconds")
    code = (req.improvement_code or "").strip() or f"IMP-{now[:10].replace('-','')}-{uuid.uuid4().hex[:4].upper()}"
    conn.execute(
        """
        INSERT INTO improvement_projects
        (improvement_code, project_name, model, item, process, before_dataset_version_id, after_dataset_version_id,
         problem_description, occurrence_reason, root_cause, corrective_action, preventive_action, owner,
         start_date, implementation_date, verification_date, verification_method, verification_result, status, created_by, created_at, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (code, req.project_name.strip(), req.model.strip(), req.item.strip(), req.process.strip(),
         req.before_dataset_version_id, req.after_dataset_version_id,
         req.problem_description, req.occurrence_reason, req.root_cause, req.corrective_action, req.preventive_action, req.owner,
         req.start_date, req.implementation_date, req.verification_date, req.verification_method, req.verification_result,
         req.status, editor["email"], now, now),
    )
    log_audit(conn, editor, "CREATE", "IMPROVEMENT", code, "", f"status={req.status}, name={req.project_name}", "Tạo dự án cải tiến", request)
    conn.commit()
    conn.close()
    return {"ok": True, "improvement_code": code}


@app.put("/api/improvements/{iid}")
def update_improvement(iid: int, req: ImprovementReq, editor=Depends(require_spec_editor), request: Request = None):
    if req.status not in ALLOWED_IMP_STATUSES:
        raise HTTPException(status_code=400, detail="Trạng thái Improvement không hợp lệ.")
    if req.status in ("Verified", "Closed") and not req.verification_result.strip():
        raise HTTPException(status_code=400, detail="Bắt buộc có kết quả Verification mới được chuyển sang Verified/Closed.")
    conn = get_conn()
    old = conn.execute("SELECT * FROM improvement_projects WHERE id = ?", (iid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy dự án cải tiến.")
    old = dict(old)
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        UPDATE improvement_projects
        SET project_name=?, model=?, item=?, process=?, before_dataset_version_id=?, after_dataset_version_id=?,
            problem_description=?, occurrence_reason=?, root_cause=?, corrective_action=?, preventive_action=?, owner=?,
            start_date=?, implementation_date=?, verification_date=?, verification_method=?, verification_result=?, status=?, updated_at=?
        WHERE id=?
        """,
        (req.project_name.strip(), req.model.strip(), req.item.strip(), req.process.strip(),
         req.before_dataset_version_id, req.after_dataset_version_id,
         req.problem_description, req.occurrence_reason, req.root_cause, req.corrective_action, req.preventive_action, req.owner,
         req.start_date, req.implementation_date, req.verification_date, req.verification_method, req.verification_result,
         req.status, now, iid),
    )
    log_audit(conn, editor, "UPDATE", "IMPROVEMENT", old["improvement_code"], f"status={old['status']}", f"status={req.status}", "Cập nhật dự án cải tiến", request)
    conn.commit()
    conn.close()
    return {"ok": True}


@app.get("/api/improvements/{iid}/evidences")
def list_improvement_evidences(iid: int, user=Depends(get_current_user)):
    conn = get_conn()
    rows = [dict(r) for r in conn.execute(
        "SELECT id, improvement_project_id, file_name, storage_type, storage_key, mime_type, file_size, checksum_sha256, uploaded_by, uploaded_at FROM improvement_evidences WHERE improvement_project_id=? AND is_active=1 ORDER BY id DESC",
        (iid,),
    ).fetchall()]
    conn.close()
    return {"evidences": rows}


@app.post("/api/improvements/{iid}/evidences")
async def upload_improvement_evidence(iid: int, file: UploadFile = File(...), editor=Depends(require_spec_editor), request: Request = None):
    content = await file.read()
    if len(content) == 0:
        raise HTTPException(status_code=400, detail="File rỗng.")
    if len(content) > EVIDENCE_MAX_BYTES:
        raise HTTPException(status_code=400, detail=f"File vượt quá dung lượng tối đa ({EVIDENCE_MAX_BYTES} bytes).")

    fname = os.path.basename(file.filename or "evidence")
    ext = os.path.splitext(fname)[1].lower()
    if ext not in ALLOWED_EVIDENCE_MIMES:
        raise HTTPException(status_code=400, detail="Định dạng file không được phép (chỉ PNG, JPG, PDF, XLSX).")
    expected_mime, magic = ALLOWED_EVIDENCE_MIMES[ext]
    if not content.startswith(magic):
        raise HTTPException(status_code=400, detail="Chữ ký file (file signature) không khớp với phần mở rộng.")

    sha256 = hashlib.sha256(content).hexdigest()
    now = datetime.now().isoformat(timespec="seconds")
    storage_key = f"evidences/{iid}/{uuid.uuid4().hex}_{fname}"

    conn = get_conn()
    if not conn.execute("SELECT id FROM improvement_projects WHERE id=?", (iid,)).fetchone():
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy dự án cải tiến.")

    import sqlite3 as _sq
    blob_param = content if conn.is_pg else _sq.Binary(content)
    conn.execute(
        """
        INSERT INTO improvement_evidences
        (improvement_project_id, file_name, storage_type, storage_key, mime_type, file_size, checksum_sha256, content_blob, uploaded_by, uploaded_at, is_active)
        VALUES (?, ?, 'DB_BLOB', ?, ?, ?, ?, ?, ?, ?, 1)
        """,
        (iid, fname, storage_key, expected_mime, len(content), sha256, blob_param, editor["email"], now),
    )
    eid = conn.execute("SELECT MAX(id) AS mid FROM improvement_evidences").fetchone()["mid"]
    log_audit(conn, editor, "UPLOAD", "EVIDENCE", f"IMP#{iid}/{fname}", "", f"sha256={sha256[:12]}, size={len(content)}", "Upload minh chứng cải tiến", request)
    conn.commit()
    conn.close()
    return {"ok": True, "evidence_id": eid, "checksum_sha256": sha256}


@app.get("/api/improvements/evidences/{eid}/download")
def download_improvement_evidence(eid: int, user=Depends(get_current_user)):
    """Authenticated evidence download (never exposed via public URL)."""
    conn = get_conn()
    ev = conn.execute("SELECT * FROM improvement_evidences WHERE id=? AND is_active=1", (eid,)).fetchone()
    conn.close()
    if not ev:
        raise HTTPException(status_code=404, detail="Không tìm thấy file minh chứng.")
    ev = dict(ev)
    blob = bytes(ev["content_blob"]) if ev.get("content_blob") is not None else b""
    return StreamingResponse(
        iter([blob]),
        media_type=ev["mime_type"],
        headers={"Content-Disposition": f'attachment; filename="{ev["file_name"]}"'},
    )


# ---------- Statistical Analysis & Before/After Comparison APIs ----------
@app.get("/api/spc/analysis")
def spc_analysis(
    scope: str = Query("internal"),
    model: str = Query("SO1C34"),
    item: str = Query(...),
    process: str = Query(...),
    month: Optional[str] = Query(None),
    line: Optional[str] = Query(None),
    machine: Optional[str] = Query(None),
    shift: Optional[str] = Query(None),
    user=Depends(get_current_user),
):
    scope = normalize_scope(scope)
    require_scope_perm(user, scope, "view")
    conn = get_conn()
    sp = conn.execute("SELECT * FROM master_specs WHERE model=? AND item=? AND process=?", (model, item, process)).fetchone()
    if not sp:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy Spec.")
    sp = dict(sp)
    q = "SELECT * FROM measurements WHERE system_scope=? AND model=? AND item=? AND process=? AND COALESCE(is_deleted,0)=0"
    params: List[Any] = [scope, model, item, process]
    if month:
        q += " AND substr(measure_date,1,7)=?"
        params.append(month)
    if line:
        q += " AND line=?"
        params.append(line)
    if machine:
        q += " AND machine=?"
        params.append(machine)
    if shift:
        q += " AND shift=?"
        params.append(shift)
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    conn.close()
    return compute_spc_capability_and_stability(rows, sp, sp.get("unit", ""), sp.get("measure_machine", ""))


@app.get("/api/spc/compare")
def spc_compare(
    model: str = Query("SO1C34"),
    item: str = Query(...),
    process: str = Query(...),
    before_version_id: Optional[int] = Query(None),
    after_version_id: Optional[int] = Query(None),
    month: Optional[str] = Query(None),
    user=Depends(get_current_user),
):
    require_scope_perm(user, "customer", "view")
    conn = get_conn()
    sp = conn.execute("SELECT * FROM master_specs WHERE model=? AND item=? AND process=?", (model, item, process)).fetchone()
    if not sp:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy Spec.")
    sp = dict(sp)

    if before_version_id and after_version_id:
        b_rows = [dict(r) for r in conn.execute("SELECT * FROM monitoring_records WHERE dataset_version_id=? AND model=? AND item=? AND process=?", (before_version_id, model, item, process)).fetchall()]
        a_rows = [dict(r) for r in conn.execute("SELECT * FROM monitoring_records WHERE dataset_version_id=? AND model=? AND item=? AND process=?", (after_version_id, model, item, process)).fetchall()]
    else:
        q = "SELECT * FROM measurements WHERE system_scope='internal' AND model=? AND item=? AND process=? AND COALESCE(is_deleted,0)=0"
        params: List[Any] = [model, item, process]
        if month:
            q += " AND substr(measure_date,1,7)=?"
            params.append(month)
        all_rows = [dict(r) for r in conn.execute(q, params).fetchall()]
        b_rows = all_rows
        a_rows = []
        for r in all_rows:
            if r.get("is_improved") == 1 and r.get("after_samples_json"):
                ar = dict(r)
                ar["samples_json"] = r["after_samples_json"]
                ar["status"] = r.get("after_status") or r["status"]
                a_rows.append(ar)
            elif r.get("status") == "OK":
                a_rows.append(r)
    conn.close()

    b_dates = sorted({r["measure_date"] for r in b_rows})
    a_dates = sorted({r["measure_date"] for r in a_rows})
    b_period = f"{b_dates[0]}..{b_dates[-1]}" if b_dates else "No Data"
    a_period = f"{a_dates[0]}..{a_dates[-1]}" if a_dates else "No Data"
    b_stats = compute_spc_capability_and_stability(b_rows, sp)
    a_stats = compute_spc_capability_and_stability(a_rows, sp)
    return compare_before_after(b_stats, a_stats, b_period, a_period)


# ---------- Customer Report Management & Immutability ----------
class CustomerReportReq(BaseModel):
    report_code: Optional[str] = None
    project_id: Optional[int] = None
    title: str
    model: str = "SO1C34"
    month: str = "2026-12"
    period_start: str = ""
    period_end: str = ""
    data_stage: str = "BEFORE"


class ReportTransitionReq(BaseModel):
    target_status: str  # 'Review' | 'Approved' | 'Released'


class SystemSettingReq(BaseModel):
    evidence_max_bytes: Optional[int] = None
    spc_method_version: Optional[str] = None


def _build_report_snapshot_and_blobs(conn, rep: dict) -> dict:
    model, month = rep["model"], rep["month"]
    specs = [dict(r) for r in conn.execute("SELECT * FROM master_specs WHERE model=? AND is_active=1 ORDER BY item_group, id", (model,)).fetchall()]
    hist_rows = [dict(r) for r in conn.execute("SELECT * FROM spec_history WHERE model=?", (model,)).fetchall()]
    meas = [dict(r) for r in conn.execute(
        "SELECT * FROM measurements WHERE system_scope='customer' AND model=? AND substr(measure_date,1,7)=? AND COALESCE(is_deleted,0)=0 ORDER BY measure_date, id",
        (model, month),
    ).fetchall()]
    dvs = [dict(r) for r in conn.execute("SELECT id, stage, version_number, status FROM monitoring_dataset_versions WHERE project_id=?", (rep["project_id"],)).fetchall()]

    total = len(meas)
    ok_c = sum(1 for r in meas if r["status"] == "OK")
    warn_c = sum(1 for r in meas if r["status"] == "WARNING")
    ng_c = sum(1 for r in meas if r["status"] == "NG")
    ok_rate = round((ok_c / total) * 100, 2) if total else None

    proc_summaries = []
    for sp in specs:
        p_rows = [r for r in meas if r["item"] == sp["item"] and r["process"] == sp["process"]]
        spc_res = compute_spc_capability_and_stability(p_rows, sp, sp.get("unit", ""), sp.get("measure_machine", ""))
        proc_summaries.append({
            "item": sp["item"],
            "process": sp["process"],
            "total_records": spc_res["total_records"],
            "ok_rate": spc_res["ok_rate"],
            "ng_count": sum(1 for r in p_rows if r["status"] == "NG"),
            "warning_count": sum(1 for r in p_rows if r["status"] == "WARNING"),
            "cp": spc_res["cp"],
            "cpk": spc_res["cpk"],
            "pp": spc_res["pp"],
            "ppk": spc_res["ppk"],
            "stability_status": spc_res["stability_status"],
            "capability_status": spc_res["capability_status"],
        })

    snapshot_obj = {
        "spc_method_version": SPC_METHOD_VERSION,
        "report_code": rep["report_code"],
        "version_number": rep["version_number"],
        "model": model,
        "month": month,
        "data_stage": rep["data_stage"],
        "dataset_versions": dvs,
        "kpi": {"total_records": total, "ok_count": ok_c, "warning_count": warn_c, "ng_count": ng_c, "ok_rate": ok_rate},
        "processes": proc_summaries,
    }
    snap_json = json.dumps(snapshot_obj, sort_keys=True, ensure_ascii=False)
    c_hash = hashlib.sha256(snap_json.encode("utf-8")).hexdigest()
    snapshot_obj["content_hash_sha256"] = c_hash

    y, m = map(int, month.split("-"))
    days_in_month = calendar.monthrange(y, m)[1]
    daily_limits_by_spec = {
        (sp["item"], sp["process"]): {d: get_effective_spec(hist_rows, sp, f"{month}-{d:02d}") for d in range(1, days_in_month + 1)}
        for sp in specs
    }
    excel_bytes = export_monitoring_excel(month, "ALL", specs, meas, daily_limits_by_spec=daily_limits_by_spec) if specs else b""
    pdf_bytes = generate_customer_report_pdf(rep, snapshot_obj)
    return {"snapshot_json": snap_json, "hash": c_hash, "excel_bytes": excel_bytes, "pdf_bytes": pdf_bytes, "snapshot_obj": snapshot_obj}


@app.get("/api/reports")
def list_customer_reports(model: Optional[str] = Query(None), user=Depends(get_current_user)):
    conn = get_conn()
    q = "SELECT * FROM customer_reports WHERE 1=1"
    params: List[Any] = []
    if model:
        q += " AND model = ?"
        params.append(model)
    if user.get("role") == "customer_viewer":
        acc = conn.execute("SELECT project_id FROM user_customer_access WHERE user_id=? AND can_view=1", (user["id"],)).fetchall()
        proj_ids = [r["project_id"] if isinstance(r, dict) else r[0] for r in acc]
        if not proj_ids:
            conn.close()
            return {"reports": []}
        placeholders = ",".join("?" for _ in proj_ids)
        q += f" AND status = 'Released' AND project_id IN ({placeholders})"
        params.extend(proj_ids)
    q += " ORDER BY id DESC"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    conn.close()
    return {"reports": rows}


@app.post("/api/reports")
def create_customer_report(req: CustomerReportReq, editor=Depends(require_spec_editor), request: Request = None):
    conn = get_conn()
    proj_id = _get_or_create_project(conn, req.model, req.project_id)
    now = datetime.now().isoformat(timespec="seconds")
    code = (req.report_code or "").strip() or f"RPT-{req.model}-{req.month.replace('-','')}-{uuid.uuid4().hex[:4].upper()}"
    conn.execute(
        """
        INSERT INTO customer_reports
        (report_code, version_number, project_id, title, model, month, period_start, period_end, data_stage, status, created_by, created_at, updated_at)
        VALUES (?, 1, ?, ?, ?, ?, ?, ?, ?, 'Draft', ?, ?, ?)
        """,
        (code, proj_id, req.title.strip(), req.model.strip(), req.month[:7], req.period_start, req.period_end, req.data_stage, editor["email"], now, now),
    )
    rid = conn.execute("SELECT MAX(id) AS mid FROM customer_reports").fetchone()["mid"]
    log_audit(conn, editor, "CREATE", "CUSTOMER_REPORT", f"{code} v1", "", f"status=Draft, title={req.title}", "Tạo báo cáo khách hàng", request)
    conn.commit()
    conn.close()
    return {"ok": True, "id": rid, "report_code": code, "status": "Draft"}


@app.put("/api/reports/{rid}")
def update_customer_report(rid: int, req: CustomerReportReq, editor=Depends(require_spec_editor), request: Request = None):
    conn = get_conn()
    old = conn.execute("SELECT * FROM customer_reports WHERE id=?", (rid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy báo cáo.")
    old = dict(old)
    if old["status"] == "Released":
        conn.close()
        raise HTTPException(status_code=403, detail="Báo cáo đã Released là bất biến, không thể chỉnh sửa. Vui lòng tạo phiên bản mới.")
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        "UPDATE customer_reports SET title=?, model=?, month=?, period_start=?, period_end=?, data_stage=?, updated_at=? WHERE id=?",
        (req.title.strip(), req.model.strip(), req.month[:7], req.period_start, req.period_end, req.data_stage, now, rid),
    )
    log_audit(conn, editor, "UPDATE", "CUSTOMER_REPORT", f"{old['report_code']} v{old['version_number']}", old["title"], req.title, "Cập nhật báo cáo", request)
    conn.commit()
    conn.close()
    return {"ok": True}


@app.delete("/api/reports/{rid}")
def delete_customer_report(rid: int, editor=Depends(require_spec_editor), request: Request = None):
    conn = get_conn()
    old = conn.execute("SELECT * FROM customer_reports WHERE id=?", (rid,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy báo cáo.")
    old = dict(old)
    if old["status"] == "Released":
        conn.close()
        raise HTTPException(status_code=403, detail="Báo cáo đã Released là bất biến, không thể xóa.")
    conn.execute("DELETE FROM customer_reports WHERE id=?", (rid,))
    log_audit(conn, editor, "DELETE", "CUSTOMER_REPORT", f"{old['report_code']} v{old['version_number']}", old["status"], "DELETED", "Xóa báo cáo Draft/Review", request)
    conn.commit()
    conn.close()
    return {"ok": True}


@app.post("/api/reports/{rid}/transition")
def transition_customer_report(rid: int, req: ReportTransitionReq, editor=Depends(require_spec_editor), request: Request = None):
    valid_transitions = {"Draft": "Review", "Review": "Approved", "Approved": "Released"}
    conn = get_conn()
    rep = conn.execute("SELECT * FROM customer_reports WHERE id=?", (rid,)).fetchone()
    if not rep:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy báo cáo.")
    rep = dict(rep)
    if rep["status"] == "Released":
        conn.close()
        raise HTTPException(status_code=403, detail="Báo cáo đã Released không thể chuyển trạng thái.")
    if valid_transitions.get(rep["status"]) != req.target_status:
        conn.close()
        raise HTTPException(status_code=400, detail=f"Không thể chuyển từ {rep['status']} sang {req.target_status} (luồng chuẩn: Draft -> Review -> Approved -> Released).")

    now = datetime.now().isoformat(timespec="seconds")
    if req.target_status == "Review":
        conn.execute("UPDATE customer_reports SET status='Review', reviewed_by=?, updated_at=? WHERE id=?", (editor["email"], now, rid))
    elif req.target_status == "Approved":
        conn.execute("UPDATE customer_reports SET status='Approved', approved_by=?, updated_at=? WHERE id=?", (editor["email"], now, rid))
    elif req.target_status == "Released":
        rep["status"] = "Released"
        rep["released_at"] = now
        rep["released_by"] = editor["email"]
        built = _build_report_snapshot_and_blobs(conn, rep)
        import sqlite3 as _sq
        ex_blob = built["excel_bytes"] if conn.is_pg else _sq.Binary(built["excel_bytes"])
        pd_blob = built["pdf_bytes"] if conn.is_pg else _sq.Binary(built["pdf_bytes"])
        conn.execute(
            "INSERT INTO report_data_snapshots (report_id, snapshot_json, content_hash_sha256, excel_blob, pdf_blob, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            (rid, built["snapshot_json"], built["hash"], ex_blob, pd_blob, now),
        )
        conn.execute(
            "UPDATE customer_reports SET status='Released', released_by=?, released_at=?, updated_at=? WHERE id=?",
            (editor["email"], now, now, rid),
        )
    log_audit(conn, editor, "TRANSITION", "CUSTOMER_REPORT", f"{rep['report_code']} v{rep['version_number']}", rep["status"], req.target_status, f"Chuyển trạng thái sang {req.target_status}", request)
    conn.commit()
    conn.close()
    return {"ok": True, "status": req.target_status}


@app.post("/api/reports/{rid}/new-version")
def create_report_new_version(rid: int, editor=Depends(require_spec_editor), request: Request = None):
    conn = get_conn()
    rep = conn.execute("SELECT * FROM customer_reports WHERE id=?", (rid,)).fetchone()
    if not rep:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy báo cáo.")
    rep = dict(rep)
    mv = conn.execute("SELECT MAX(version_number) AS mv FROM customer_reports WHERE report_code=?", (rep["report_code"],)).fetchone()["mv"]
    next_v = int(mv or 1) + 1
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        INSERT INTO customer_reports
        (report_code, version_number, project_id, title, model, month, period_start, period_end, data_stage, status, created_by, created_at, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'Draft', ?, ?, ?)
        """,
        (rep["report_code"], next_v, rep["project_id"], rep["title"], rep["model"], rep["month"], rep["period_start"], rep["period_end"], rep["data_stage"], editor["email"], now, now),
    )
    new_id = conn.execute("SELECT MAX(id) AS mid FROM customer_reports").fetchone()["mid"]
    log_audit(conn, editor, "NEW_VERSION", "CUSTOMER_REPORT", f"{rep['report_code']} v{next_v}", f"v{rep['version_number']}", f"v{next_v} (Draft)", "Tạo phiên bản báo cáo mới", request)
    conn.commit()
    conn.close()
    return {"ok": True, "id": new_id, "version_number": next_v}


@app.get("/api/reports/{rid}/download")
def download_customer_report(rid: int, fmt: str = Query("pdf"), user=Depends(get_current_user)):
    conn = get_conn()
    rep = conn.execute("SELECT * FROM customer_reports WHERE id=?", (rid,)).fetchone()
    if not rep:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy báo cáo.")
    rep = dict(rep)
    if user.get("role") == "customer_viewer":
        if rep["status"] != "Released":
            conn.close()
            raise HTTPException(status_code=403, detail="Customer Viewer chỉ được tải báo cáo đã Released.")
        acc = conn.execute("SELECT 1 FROM user_customer_access WHERE user_id=? AND project_id=? AND can_view=1", (user["id"], rep["project_id"])).fetchone()
        if not acc:
            conn.close()
            raise HTTPException(status_code=403, detail="Bạn không có quyền truy cập dự án khách hàng này.")

    snap = conn.execute("SELECT * FROM report_data_snapshots WHERE report_id=?", (rid,)).fetchone()
    if snap:
        snap = dict(snap)
        conn.close()
        if fmt.lower() == "xlsx":
            blob = bytes(snap["excel_blob"] or b"")
            return StreamingResponse(iter([blob]), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                     headers={"Content-Disposition": f'attachment; filename="{rep["report_code"]}_v{rep["version_number"]}.xlsx"'})
        blob = bytes(snap["pdf_blob"] or b"")
        return StreamingResponse(iter([blob]), media_type="application/pdf",
                                 headers={"Content-Disposition": f'attachment; filename="{rep["report_code"]}_v{rep["version_number"]}.pdf"'})

    built = _build_report_snapshot_and_blobs(conn, rep)
    conn.close()
    if fmt.lower() == "xlsx":
        return StreamingResponse(iter([built["excel_bytes"]]), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                 headers={"Content-Disposition": f'attachment; filename="{rep["report_code"]}_v{rep["version_number"]}_DRAFT.xlsx"'})
    return StreamingResponse(iter([built["pdf_bytes"]]), media_type="application/pdf",
                             headers={"Content-Disposition": f'attachment; filename="{rep["report_code"]}_v{rep["version_number"]}_DRAFT.pdf"'})


@app.get("/api/system/settings")
def get_system_settings(admin=Depends(require_admin)):
    conn = get_conn()
    rows = {r["key"]: r["value"] for r in conn.execute("SELECT key, value FROM system_settings").fetchall()}
    conn.close()
    return {"settings": rows, "db_status": get_db_status()}


@app.put("/api/system/settings")
def update_system_settings(req: SystemSettingReq, admin=Depends(require_admin), request: Request = None):
    global EVIDENCE_MAX_BYTES
    conn = get_conn()
    now = datetime.now().isoformat(timespec="seconds")
    if req.evidence_max_bytes is not None:
        if req.evidence_max_bytes < 102400 or req.evidence_max_bytes > 52428800:
            conn.close()
            raise HTTPException(status_code=400, detail="evidence_max_bytes phải từ 100KB đến 50MB.")
        EVIDENCE_MAX_BYTES = int(req.evidence_max_bytes)
        conn.execute("UPDATE system_settings SET value=?, updated_by=?, updated_at=? WHERE key='evidence_max_bytes'", (str(EVIDENCE_MAX_BYTES), admin["email"], now))
    if req.spc_method_version is not None:
        conn.execute("UPDATE system_settings SET value=?, updated_by=?, updated_at=? WHERE key='spc_method_version'", (req.spc_method_version.strip(), admin["email"], now))
    log_audit(conn, admin, "UPDATE", "SYSTEM_SETTINGS", "settings", "", f"max_bytes={req.evidence_max_bytes}", "Cập nhật cấu hình hệ thống", request)
    conn.commit()
    conn.close()
    return {"ok": True}


# ==================== SPHERE MODULE ====================
from sphere_engine import compute_sphere_matrix, export_sphere_excel, match_record_to_sphere_spec


class SphereSpecUpdateReq(BaseModel):
    lcl: Optional[float] = None
    ucl: Optional[float] = None
    lsl_sphere: Optional[float] = None
    target_sphere: Optional[float] = None
    usl_sphere: Optional[float] = None
    lsl: Optional[float] = None
    target: Optional[float] = None
    usl: Optional[float] = None
    ooc_spec_pct: Optional[float] = 80.0
    cpk_spec: Optional[float] = 1.0
    r_spec: Optional[float] = None
    target_warn_pct: Optional[float] = 20.0
    target_warn_enabled: Optional[int] = 1
    monitoring_process_key: Optional[str] = None
    mapping_rule: Optional[str] = None


class SphereBulkItemReq(SphereSpecUpdateReq):
    model: str = "SO1C34"
    item: str
    mc: Optional[str] = None


class SphereAutoCalcReq(BaseModel):
    model: str = "SO1C34"
    push_factor: float = 0.3


class SphereRecordEditReq(BaseModel):
    samples: Optional[List[Any]] = None
    acknowledge_only: bool = False
    reason: str = ""


@app.get("/api/sphere/data")
def get_sphere_data(
    model: str = Query("SO1C34"),
    from_date: str = Query("2026-12-01"),
    to_date: str = Query("2026-12-31"),
    line: str = Query("ALL"),
    data_stage: str = Query("AFTER"),
    user=Depends(get_current_user),
):
    require_scope_perm(user, "customer", "view")
    conn = get_conn()
    res = compute_sphere_matrix(conn, model, from_date, to_date, line, data_stage)
    conn.close()
    return res


@app.get("/api/sphere/specs")
def get_sphere_specs(model: str = Query("SO1C34"), user=Depends(get_current_user)):
    require_scope_perm(user, "customer", "view")
    conn = get_conn()
    rows = [dict(r) for r in conn.execute("SELECT * FROM sphere_specs WHERE model = ? ORDER BY sort_order ASC, id ASC", (model,)).fetchall()]
    conn.close()
    return {"specs": rows}


@app.put("/api/sphere/specs/{spec_id}")
def update_sphere_spec(spec_id: int, req: SphereSpecUpdateReq, user=Depends(require_spec_editor), request: Request = None):
    conn = get_conn()
    old = conn.execute("SELECT * FROM sphere_specs WHERE id = ?", (spec_id,)).fetchone()
    if not old:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy Sphere Spec.")
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        UPDATE sphere_specs SET
            lcl=?, ucl=?, lsl_sphere=?, target_sphere=?, usl_sphere=?,
            lsl=?, target=?, usl=?, ooc_spec_pct=?, cpk_spec=?, r_spec=?,
            target_warn_pct=?, target_warn_enabled=?,
            monitoring_process_key=COALESCE(?, monitoring_process_key),
            mapping_rule=COALESCE(?, mapping_rule),
            updated_by=?, updated_at=?
        WHERE id=?
        """,
        (
            req.lcl, req.ucl, req.lsl_sphere, req.target_sphere, req.usl_sphere,
            req.lsl, req.target, req.usl, req.ooc_spec_pct, req.cpk_spec, req.r_spec,
            req.target_warn_pct, req.target_warn_enabled,
            req.monitoring_process_key, req.mapping_rule,
            user["email"], now, spec_id,
        ),
    )
    log_audit(conn, user, "UPDATE", "SPHERE_SPEC", f"#{spec_id} {old['item']} {old['line']}", f"LSL_S={old['lsl_sphere']}, USL_S={old['usl_sphere']}", f"LSL_S={req.lsl_sphere}, USL_S={req.usl_sphere}", "Cập nhật Sphere Spec", request)
    conn.commit()
    conn.close()
    return {"ok": True}


@app.post("/api/sphere/specs/bulk-item")
def bulk_update_sphere_spec_by_item(req: SphereBulkItemReq, user=Depends(require_spec_editor), request: Request = None):
    conn = get_conn()
    now = datetime.now().isoformat(timespec="seconds")
    sql = """
        UPDATE sphere_specs SET
            lcl=?, ucl=?, lsl_sphere=?, target_sphere=?, usl_sphere=?,
            lsl=?, target=?, usl=?, ooc_spec_pct=?, cpk_spec=?, r_spec=?,
            target_warn_pct=?, target_warn_enabled=?, updated_by=?, updated_at=?
        WHERE model=? AND item=?
    """
    params = [
        req.lcl, req.ucl, req.lsl_sphere, req.target_sphere, req.usl_sphere,
        req.lsl, req.target, req.usl, req.ooc_spec_pct, req.cpk_spec, req.r_spec,
        req.target_warn_pct, req.target_warn_enabled, user["email"], now,
        req.model, req.item,
    ]
    if req.mc:
        sql += " AND mc=?"
        params.append(req.mc)
    cur = conn.execute(sql, params)
    log_audit(conn, user, "UPDATE", "SPHERE_SPEC_BULK", f"{req.model} | {req.item}", "", f"LCL={req.lcl}, UCL={req.ucl}, LSL_S={req.lsl_sphere}, USL_S={req.usl_sphere}", "Áp dụng hàng loạt 5 Line", request)
    conn.commit()
    conn.close()
    return {"ok": True, "updated": cur.rowcount}


@app.post("/api/sphere/specs/auto-calc")
def auto_calc_sphere_specs(req: SphereAutoCalcReq, user=Depends(require_spec_editor), request: Request = None):
    conn = get_conn()
    now = datetime.now().isoformat(timespec="seconds")
    rows = [dict(r) for r in conn.execute("SELECT * FROM sphere_specs WHERE model = ?", (req.model,)).fetchall()]
    updated = 0
    for sp in rows:
        if sp["is_one_sided"]:
            lsl = sp.get("lsl")
            if lsl is not None:
                lsl_s = round(float(lsl), 4)
                lcl = round(float(lsl) * (1.0 + float(req.push_factor)), 4)
                conn.execute(
                    "UPDATE sphere_specs SET lsl_sphere=?, lcl=?, updated_by=?, updated_at=? WHERE id=?",
                    (lsl_s, lcl, user["email"], now, sp["id"]),
                )
                updated += 1
        else:
            lsl, tgt, usl = sp.get("lsl"), sp.get("target"), sp.get("usl")
            if lsl is not None and tgt is not None and usl is not None:
                half_tol = (float(usl) - float(lsl)) / 2.0
                lsl_s = round(float(tgt) - 0.9 * half_tol, 4)
                usl_s = round(float(tgt) + 0.9 * half_tol, 4)
                lcl = round(float(tgt) - 0.4 * half_tol, 4)
                ucl = round(float(tgt) + 0.4 * half_tol, 4)
                r_sp = round(half_tol, 4)
                conn.execute(
                    "UPDATE sphere_specs SET lcl=?, ucl=?, lsl_sphere=?, target_sphere=?, usl_sphere=?, r_spec=?, updated_by=?, updated_at=? WHERE id=?",
                    (lcl, ucl, lsl_s, float(tgt), usl_s, r_sp, user["email"], now, sp["id"]),
                )
                updated += 1
    log_audit(conn, user, "UPDATE", "SPHERE_SPEC_AUTOCALC", req.model, "", f"push_factor={req.push_factor}, rows={updated}", "Tự động tính Spec Sphere từ Spec gốc", request)
    conn.commit()
    conn.close()
    return {"ok": True, "updated": updated}


@app.get("/api/sphere/cell-records")
def get_sphere_cell_records(
    spec_id: int = Query(...),
    measure_date: str = Query(...),
    shift: str = Query("Day"),
    data_stage: str = Query("AFTER"),
    user=Depends(get_current_user),
):
    require_scope_perm(user, "customer", "view")
    conn = get_conn()
    sp_row = conn.execute("SELECT * FROM sphere_specs WHERE id = ?", (spec_id,)).fetchone()
    if not sp_row:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy Sphere Spec.")
    sp = dict(sp_row)

    sql = "SELECT * FROM monitoring_records WHERE model = ? AND measure_date = ? AND shift = ? AND line = ?"
    params: List[Any] = [sp["model"], measure_date, shift, sp["line"]]
    stg = (data_stage or "AFTER").upper()
    if stg in ("BEFORE", "AFTER"):
        sql += " AND data_stage = ?"
        params.append(stg)
    sql += " ORDER BY time_slot ASC, id ASC"
    all_recs = [dict(r) for r in conn.execute(sql, params).fetchall()]
    conn.close()

    matched = []
    for rec in all_recs:
        if match_record_to_sphere_spec(rec, sp):
            rec["samples"] = [str(x) for x in extract_samples(rec, use_after=False, as_decimal=True)]
            matched.append(rec)
    return {"spec": sp, "measure_date": measure_date, "shift": shift, "records": matched}


@app.put("/api/sphere/records/{record_id}")
def update_sphere_monitoring_record(record_id: int, req: SphereRecordEditReq, user=Depends(get_current_user), request: Request = None):
    require_scope_perm(user, "customer", "edit")
    if not (req.reason or "").strip():
        raise HTTPException(status_code=400, detail="Vui lòng nhập lý do điều chỉnh / xác nhận.")
    conn = get_conn()
    rec_row = conn.execute("SELECT * FROM monitoring_records WHERE id = ?", (record_id,)).fetchone()
    if not rec_row:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy bản ghi Data Monitoring.")
    rec = dict(rec_row)
    if rec.get("is_released") == 1:
        conn.close()
        raise HTTPException(status_code=400, detail="Bản ghi thuộc Customer Report đã Released, không thể sửa trực tiếp.")

    now = datetime.now().isoformat(timespec="seconds")
    old_sj = rec.get("samples_json") or ""

    if req.acknowledge_only or not req.samples:
        conn.execute(
            "UPDATE monitoring_records SET is_manual_edited=1, ng_details=?, updated_at=? WHERE id=?",
            (f"[Confirmed: {req.reason.strip()}]", now, record_id),
        )
        log_audit(conn, user, "CONFIRM", "MONITORING_RECORD", f"MR#{record_id} ({rec['process']} {rec['line']})", old_sj, old_sj, req.reason.strip(), request)
        conn.commit()
        conn.close()
        return {"ok": True, "is_manual_edited": True}

    dec_s, str_s = parse_decimal_samples(req.samples)
    if not dec_s:
        conn.close()
        raise HTTPException(status_code=400, detail="Danh sách mẫu đo không hợp lệ.")

    # Save version history before updating
    v_row = conn.execute("SELECT MAX(version_number) AS mv FROM monitoring_record_versions WHERE monitoring_record_id=?", (record_id,)).fetchone()
    next_rv = int((v_row["mv"] if isinstance(v_row, dict) else v_row[0]) or 0) + 1
    conn.execute(
        """
        INSERT INTO monitoring_record_versions
        (monitoring_record_id, version_number, samples_json, sample_count, status, changed_by, change_reason, changed_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (record_id, next_rv, old_sj, rec.get("sample_count") or len(dec_s), rec.get("status") or "OK", user["email"], req.reason.strip(), now),
    )

    s1, s2, s3 = samples_to_legacy(dec_s)
    sj = build_samples_json(str_s)
    # Re-evaluate against master_specs if available
    sp_base = conn.execute(
        "SELECT * FROM master_specs WHERE model=? AND item=? AND process=? AND is_active=1",
        (rec["model"], rec["item"], rec["process"]),
    ).fetchone()
    new_status, new_det = "OK", ""
    if sp_base:
        spb = dict(sp_base)
        new_status, new_det = evaluate_ok_ng(dec_s, spb["spec_type"], spb["usl"], spb["lsl"], spb.get("ucl"), spb.get("lcl"), expected_sample_count=int(spb.get("sample_count") or 3))

    conn.execute(
        """
        UPDATE monitoring_records
        SET samples_json=?, sample_count=?, spl_1=?, spl_2=?, spl_3=?, status=?, ng_details=?, is_manual_edited=1, updated_at=?
        WHERE id=?
        """,
        (sj, len(dec_s), s1, s2, s3, new_status, new_det, now, record_id),
    )
    log_audit(conn, user, "UPDATE", "MONITORING_RECORD", f"MR#{record_id} ({rec['process']} {rec['line']} {rec['measure_date']})", old_sj, sj, req.reason.strip(), request)
    conn.commit()
    conn.close()
    return {"ok": True, "is_manual_edited": True, "samples": str_s, "status": new_status}


@app.get("/api/sphere/export")
def export_sphere_xlsx(
    model: str = Query("SO1C34"),
    from_date: str = Query("2026-12-01"),
    to_date: str = Query("2026-12-31"),
    line: str = Query("ALL"),
    data_stage: str = Query("AFTER"),
    include_alerts: bool = Query(False),
    user=Depends(get_current_user),
):
    require_scope_perm(user, "customer", "view")
    conn = get_conn()
    res = compute_sphere_matrix(conn, model, from_date, to_date, line, data_stage)
    conn.close()
    xlsx_bytes = export_sphere_excel(
        res["specs"], res["dates"], res["matrix"], res["alerts_list"], model, include_alerts=include_alerts
    )
    ym = from_date[:7] if len(from_date) >= 7 else "export"
    fname = f"Sphere_{model}_{ym}.xlsx"
    return StreamingResponse(
        iter([xlsx_bytes]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )
