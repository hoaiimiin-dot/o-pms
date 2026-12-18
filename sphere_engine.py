import io
from datetime import datetime, date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from database import extract_samples
from spc_engine import to_decimal


def _q3(d: Decimal) -> Decimal:
    return d.quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)


def _norm_mc(mc: str) -> str:
    import re
    s = (mc or "").strip()
    if not s:
        return ""
    if "(x1)" in s.lower():
        return "MC1 (X1)"
    if "(x2)" in s.lower():
        return "MC1 (X2)"
    m = re.match(r"^(?:mc\s*#?\s*)?(\d+)$", s, re.IGNORECASE)
    if m:
        return f"MC{int(m.group(1))}"
    return s


def _norm_line(ln: str) -> str:
    import re
    s = (ln or "").strip()
    m = re.match(r"^(?:line\s*)?(\d+)$", s, re.IGNORECASE)
    if m:
        return f"Line {int(m.group(1))}"
    return s


def _norm_needle(nd: str) -> str:
    import re
    s = (nd or "").strip()
    if not s:
        return ""
    m = re.match(r"^(?:kim\s*|#)?(\d+)$", s, re.IGNORECASE)
    if m:
        return f"#{int(m.group(1))}"
    return s


def _norm_shift(sh: str) -> str:
    s = (sh or "").strip().lower()
    if "night" in s:
        return "Night"
    return "Day"


def match_record_to_sphere_spec(rec: Dict[str, Any], sp: Dict[str, Any]) -> bool:
    """
    Strict 6-key match: (line, item, process, machine, needle) after .strip() & case-insensitive normalization.
    Prevents mixing Bond Weight Shield Can vs Push Test Shield Can, and Hook (X1) vs Hook (X2).
    """
    if _norm_line(rec.get("line") or "") != _norm_line(sp.get("line") or ""):
        return False

    rec_item = (rec.get("item") or "").strip()
    rec_proc = (rec.get("process") or "").strip()
    rec_mc = _norm_mc(rec.get("machine") or "")
    rec_nd = _norm_needle(rec.get("needle") or "")

    sp_item = (sp.get("item") or "").strip()
    sp_proc = (sp.get("process") or "").strip()
    mon_key = (sp.get("monitoring_process_key") or sp_proc).strip()
    sp_mc = _norm_mc(sp.get("mc") or "")
    sp_nd = _norm_needle(sp.get("needle") or "")

    # 1. Strict ITEM match (Bond Weight vs Grease Weight vs Push Test)
    if rec_item.lower() != sp_item.lower():
        return False

    # Strip trailing "(Bond Weight)" / "(Grease Weight)" / "(Push Test)" if present
    rec_proc_clean = rec_proc.split("(")[0].strip() if rec_proc.lower().endswith(("(bond weight)", "(grease weight)", "(push test)")) else rec_proc

    if sp.get("is_one_sided") or sp_item.lower() == "push test":
        # Push Test: Needle must be empty (''), process matches mon_key or sp_proc
        if rec_nd != "":
            return False
        return rec_proc.lower() in (mon_key.lower(), sp_proc.lower()) or rec_proc_clean.lower() in (mon_key.lower(), sp_proc.lower())

    # Bond / Grease (2-sided): strict process + machine + needle
    proc_matched = rec_proc.lower() in (mon_key.lower(), sp_proc.lower()) or rec_proc_clean.lower() in (mon_key.lower(), sp_proc.lower())
    if not proc_matched and mon_key in ("Hook (X1)", "Hook (X2)") and rec_proc.lower() == "hook cover":
        # Hook Cover alias: disambiguate strictly by MC1 (X1) vs MC1 (X2)
        proc_matched = (mon_key == "Hook (X1)" and rec_mc.lower() == "mc1 (x1)") or (mon_key == "Hook (X2)" and rec_mc.lower() == "mc1 (x2)")
    if not proc_matched:
        return False

    if sp_mc and rec_mc.lower() != sp_mc.lower():
        return False
    if rec_nd != sp_nd:
        return False
    return True


def evaluate_sphere_cell(
    avg_dec: Decimal,
    sp: Dict[str, Any],
    measure_date: str,
    shift: str,
    rec_count: int,
    ts_count: int,
    min_dec: Decimal,
    max_dec: Decimal,
) -> Dict[str, Any]:
    """Evaluate 4-tier Sphere alert level: CRITICAL > WARNING > TARGET_DRIFT > OK."""
    avg_q = _q3(avg_dec)
    avg_f = float(avg_q)
    is_one = bool(sp.get("is_one_sided"))
    lcl = to_decimal(sp.get("lcl"))
    ucl = to_decimal(sp.get("ucl"))
    lsl_s = to_decimal(sp.get("lsl_sphere"))
    tgt_s = to_decimal(sp.get("target_sphere"))
    usl_s = to_decimal(sp.get("usl_sphere"))
    warn_pct = to_decimal(sp.get("target_warn_pct")) or Decimal("20")
    warn_enabled = bool(sp.get("target_warn_enabled", 1))

    try:
        dt_lbl = datetime.strptime(measure_date, "%Y-%m-%d").strftime("%d-%b")
    except ValueError:
        dt_lbl = measure_date

    prefix = f"{sp['item']} | {sp['line']} | {sp['mc']} | {sp['needle'] or '-'} | {dt_lbl} {shift}"
    status = "OK"
    threshold_lbl = ""
    deviation = Decimal("0")
    message = f"{prefix}: {avg_q} (OK)"

    if is_one:
        if lsl_s is not None and avg_q < lsl_s:
            status = "CRITICAL"
            deviation = avg_q - lsl_s
            threshold_lbl = f"LSL_Sphere ({lsl_s})"
            message = f"{prefix}: {avg_q} < {threshold_lbl}, lệch {deviation:+}"
        elif lcl is not None and avg_q < lcl:
            status = "WARNING"
            deviation = avg_q - lcl
            threshold_lbl = f"LCL ({lcl})"
            message = f"{prefix}: {avg_q} < {threshold_lbl}, lệch {deviation:+} — cần kiểm tra xu hướng và xác nhận lại dữ liệu"
    else:
        if lsl_s is not None and avg_q < lsl_s:
            status = "CRITICAL"
            deviation = avg_q - lsl_s
            threshold_lbl = f"LSL_Sphere ({lsl_s})"
            message = f"{prefix}: {avg_q} < {threshold_lbl}, lệch {deviation:+}"
        elif usl_s is not None and avg_q > usl_s:
            status = "CRITICAL"
            deviation = avg_q - usl_s
            threshold_lbl = f"USL_Sphere ({usl_s})"
            message = f"{prefix}: {avg_q} > {threshold_lbl}, lệch {deviation:+}"
        elif lcl is not None and avg_q < lcl:
            status = "WARNING"
            deviation = avg_q - lcl
            threshold_lbl = f"LCL ({lcl})"
            message = f"{prefix}: {avg_q} < {threshold_lbl}, lệch {deviation:+} — cần kiểm tra xu hướng và xác nhận lại dữ liệu"
        elif ucl is not None and avg_q > ucl:
            status = "WARNING"
            deviation = avg_q - ucl
            threshold_lbl = f"UCL ({ucl})"
            message = f"{prefix}: {avg_q} > {threshold_lbl}, lệch {deviation:+} — cần kiểm tra xu hướng và xác nhận lại dữ liệu"
        elif warn_enabled and tgt_s is not None and lsl_s is not None and usl_s is not None:
            half_tol = (usl_s - lsl_s) / Decimal("2")
            if half_tol > 0:
                diff = avg_q - tgt_s
                if abs(diff) / half_tol > (warn_pct / Decimal("100")):
                    status = "TARGET_DRIFT"
                    deviation = diff
                    threshold_lbl = f"TARGET_Sphere ({tgt_s})"
                    dir_txt = "cao" if diff > 0 else "thấp"
                    message = f"Lệch {dir_txt} so với TARGET {tgt_s}: {diff:+}"

    return {
        "avg": avg_f,
        "avg_str": f"{avg_q:.3f}",
        "status": status,
        "threshold": threshold_lbl,
        "deviation": float(_q3(deviation)),
        "message": message,
        "record_count": rec_count,
        "time_slot_count": ts_count,
        "min": float(_q3(min_dec)),
        "max": float(_q3(max_dec)),
    }


def _date_range_list(from_date: str, to_date: str) -> List[str]:
    d1 = datetime.strptime(from_date, "%Y-%m-%d").date()
    d2 = datetime.strptime(to_date, "%Y-%m-%d").date()
    if d2 < d1:
        d1, d2 = d2, d1
    out = []
    cur = d1
    while cur <= d2 and len(out) < 62:
        out.append(cur.strftime("%Y-%m-%d"))
        cur += timedelta(days=1)
    return out


def compute_sphere_matrix(
    conn,
    model: str,
    from_date: str,
    to_date: str,
    line_filter: str = "ALL",
    stage_filter: str = "ALL",
) -> Dict[str, Any]:
    """
    Aggregate AVG by (measure_date, model, line, item/process, machine, needle, shift)
    directly from monitoring_records (independent of measurements table).
    When stage_filter == 'ALL', prefers AFTER if present for a cell and falls back to BEFORE.
    """
    dates = _date_range_list(from_date, to_date)
    spec_sql = "SELECT * FROM sphere_specs WHERE model = ?"
    spec_params: List[Any] = [model]
    if line_filter and line_filter != "ALL":
        spec_sql += " AND line = ?"
        spec_params.append(_norm_line(line_filter))
    spec_sql += " ORDER BY sort_order ASC, id ASC"
    specs = [dict(r) for r in conn.execute(spec_sql, spec_params).fetchall()]

    # Query monitoring_records directly (NEVER from measurements)
    rec_sql = """
        SELECT mr.*
        FROM monitoring_records mr
        WHERE mr.model = ? AND mr.measure_date >= ? AND mr.measure_date <= ?
    """
    rec_params: List[Any] = [model, dates[0], dates[-1]]
    if line_filter and line_filter != "ALL":
        rec_sql += " AND mr.line = ?"
        rec_params.append(_norm_line(line_filter))
    stg = (stage_filter or "ALL").upper()
    if stg in ("BEFORE", "AFTER"):
        rec_sql += " AND UPPER(COALESCE(mr.data_stage, 'BEFORE')) = ?"
        rec_params.append(stg)
    rec_sql += " ORDER BY mr.measure_date ASC, mr.id ASC"
    mon_rows = [dict(r) for r in conn.execute(rec_sql, rec_params).fetchall()]

    # Group samples per (spec_id, measure_date, shift) ignoring time_slot; track BEFORE vs AFTER separately
    buckets_by_stage: Dict[Tuple[int, str, str, str], Dict[str, Any]] = {}
    matched_records = 0
    unmapped_counts: Dict[Tuple[str, str, str, str, str], int] = {}
    unmapped_total = 0

    for rec in mon_rows:
        samples = extract_samples(rec, use_after=False, as_decimal=True)
        if not samples:
            continue
        m_date = rec["measure_date"]
        shift = _norm_shift(rec.get("shift") or "Day")
        ts = (rec.get("time_slot") or "").strip() or "Time 1"
        rec_stg = (rec.get("data_stage") or "BEFORE").strip().upper()
        rec_matched_any = False
        for sp in specs:
            if match_record_to_sphere_spec(rec, sp):
                rec_matched_any = True
                matched_records += 1
                key = (sp["id"], m_date, shift, rec_stg)
                if key not in buckets_by_stage:
                    buckets_by_stage[key] = {"vals": [], "rec_ids": set(), "time_slots": set(), "ts_details": [], "manual_edited": False}
                buckets_by_stage[key]["vals"].extend(samples)
                buckets_by_stage[key]["rec_ids"].add(rec["id"])
                buckets_by_stage[key]["time_slots"].add(ts)
                buckets_by_stage[key]["ts_details"].append({
                    "id": rec["id"],
                    "time_slot": ts,
                    "samples": [str(x) for x in samples],
                    "data_stage": rec_stg,
                })
                if rec.get("is_manual_edited") == 1:
                    buckets_by_stage[key]["manual_edited"] = True
        if not rec_matched_any:
            unmapped_total += 1
            ukey = (
                (rec.get("item") or "").strip(),
                (rec.get("process") or "").strip(),
                _norm_line(rec.get("line") or ""),
                _norm_mc(rec.get("machine") or ""),
                _norm_needle(rec.get("needle") or ""),
            )
            unmapped_counts[ukey] = unmapped_counts.get(ukey, 0) + 1

    # Resolve effective bucket per (spec_id, measure_date, shift): prefer AFTER when stage_filter == 'ALL'
    buckets: Dict[Tuple[int, str, str], Dict[str, Any]] = {}
    cell_keys = set((sp_id, md, sh) for (sp_id, md, sh, _) in buckets_by_stage.keys())
    for sp_id, md, sh in cell_keys:
        if stg == "ALL":
            bkt = buckets_by_stage.get((sp_id, md, sh, "AFTER")) or buckets_by_stage.get((sp_id, md, sh, "BEFORE"))
        else:
            bkt = buckets_by_stage.get((sp_id, md, sh, stg))
        if bkt:
            buckets[(sp_id, md, sh)] = bkt

    matrix: Dict[str, Dict[str, Dict[str, Any]]] = {}
    alerts_summary = {"critical": 0, "warning": 0, "target_drift": 0}
    alerts_list: List[Dict[str, Any]] = []

    spec_by_id = {sp["id"]: sp for sp in specs}
    for (sp_id, m_date, shift), bkt in buckets.items():
        sp = spec_by_id[sp_id]
        vals: List[Decimal] = bkt["vals"]
        avg_dec = sum(vals) / Decimal(len(vals))
        cell = evaluate_sphere_cell(
            avg_dec, sp, m_date, shift,
            len(bkt["rec_ids"]), len(bkt["time_slots"]),
            min(vals), max(vals),
        )
        cell["is_manual_edited"] = bkt["manual_edited"]
        cell["sample_count"] = len(vals)
        cell["time_slot_details"] = bkt["ts_details"]
        sp_key = str(sp_id)
        matrix.setdefault(sp_key, {}).setdefault(m_date, {})[shift] = cell

        if cell["status"] != "OK":
            if cell["status"] == "CRITICAL":
                alerts_summary["critical"] += 1
            elif cell["status"] == "WARNING":
                alerts_summary["warning"] += 1
            elif cell["status"] == "TARGET_DRIFT":
                alerts_summary["target_drift"] += 1
            alerts_list.append({
                "spec_id": sp_id,
                "measure_date": m_date,
                "shift": shift,
                "line": sp["line"],
                "item": sp["item"],
                "spl": sp["spl"],
                "mc": sp["mc"],
                "needle": sp["needle"],
                "avg": cell["avg"],
                "avg_str": cell["avg_str"],
                "status": cell["status"],
                "threshold": cell["threshold"],
                "deviation": cell["deviation"],
                "message": cell["message"],
                "record_count": cell["record_count"],
                "is_manual_edited": cell["is_manual_edited"],
            })

    alerts_list.sort(key=lambda x: ({"CRITICAL": 0, "WARNING": 1, "TARGET_DRIFT": 2}.get(x["status"], 9), x["measure_date"], x["line"]))
    unmapped_items = [
        {"item": k[0], "process": k[1], "line": k[2], "machine": k[3], "needle": k[4], "count": cnt}
        for k, cnt in sorted(unmapped_counts.items(), key=lambda x: -x[1])
    ]

    return {
        "model": model,
        "from_date": dates[0],
        "to_date": dates[-1],
        "dates": dates,
        "specs": specs,
        "matrix": matrix,
        "alerts_summary": alerts_summary,
        "alerts_list": alerts_list,
        "unmapped_count": unmapped_total,
        "unmapped_items": unmapped_items[:30],
        "debug_counts": {
            "monitoring_rows_in_range": len(mon_rows),
            "matched_records": matched_records,
            "cells_populated": len(buckets),
            "stage_filter": stg,
        },
    }


def export_sphere_excel(
    specs: List[Dict[str, Any]],
    dates: List[str],
    matrix: Dict[str, Dict[str, Dict[str, Any]]],
    alerts_list: List[Dict[str, Any]],
    model: str,
    include_alerts: bool = False,
) -> bytes:
    """Export Sphere matrix matching exact Sphere.xlsx formatting, 18 merges, 0.000 floats, comments, and optional Sphere_Alerts."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sphere"

    # Row 1 constants
    ws["J1"] = 0.3
    ws["K1"] = 0.3

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    yellow_fill = PatternFill("solid", fgColor="FFFF00")
    gray_fill = PatternFill("solid", fgColor="F2F2F2")
    font_hdr = Font(name="Malgun Gothic", size=9, bold=True)
    font_meta = Font(name="Malgun Gothic", size=9)
    font_val = Font(name="Aptos Narrow", size=11)
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)

    fill_crit = PatternFill("solid", fgColor="FEE2E2")
    font_crit = Font(name="Aptos Narrow", size=11, bold=True, color="991B1B")
    fill_warn = PatternFill("solid", fgColor="FFEDD5")
    font_warn = Font(name="Aptos Narrow", size=11, bold=True, color="9A3412")
    fill_drift = PatternFill("solid", fgColor="FEF9C3")
    font_drift = Font(name="Aptos Narrow", size=11, color="854D0E")

    # 18 header merges B2:T3 (D=ITEM, E=Process)
    v_headers = [
        ("B", "PRODUCT"), ("C", "MODEL"), ("D", "ITEM"), ("E", "Process"),
        ("F", "SPL"), ("G", "MC"), ("H", "Needle"), ("I", "Line"),
        ("L", "LSL_Sphere"), ("M", "TARGET_Sphere"), ("N", "USL_Sphere"),
        ("O", "LSL"), ("P", "TARGET"), ("Q", "USL"),
        ("R", "OOC SPEC(%)"), ("S", "CPK SPEC"), ("T", "R SPEC"),
    ]
    for col_l, title in v_headers:
        ws[f"{col_l}2"] = title
        ws.merge_cells(f"{col_l}2:{col_l}3")
    ws["J2"] = "Tiêu chuẩn"
    ws.merge_cells("J2:K2")
    ws["J3"] = "LCL"
    ws["K3"] = "UCL"

    # Style B2:T3
    for r in (2, 3):
        for c in range(2, 21):
            cell = ws.cell(r, c)
            cell.font = font_hdr
            cell.alignment = align_c
            cell.border = border_all
            if c <= 11 or c >= 15:
                cell.fill = yellow_fill
            else:
                cell.fill = gray_fill

    # Continuous dates starting at Col U (21), 2 columns per date (Day / Night)
    col_ptr = 21
    for d_str in dates:
        d_obj = datetime.strptime(d_str, "%Y-%m-%d").date()
        c_day = col_ptr
        c_night = col_ptr + 1
        ws.cell(2, c_day, d_obj).number_format = "d-mmm"
        ws.merge_cells(start_row=2, start_column=c_day, end_row=2, end_column=c_night)
        ws.cell(3, c_day, "Day")
        ws.cell(3, c_night, "Night")
        for rr in (2, 3):
            for cc in (c_day, c_night):
                cl = ws.cell(rr, cc)
                cl.fill = yellow_fill
                cl.font = font_hdr
                cl.alignment = align_c
                cl.border = border_all
        col_ptr += 2

    # Data rows starting Row 4
    cur_r = 4
    for sp in specs:
        sp_id = str(sp["id"])
        meta_vals = [
            sp.get("product", "MAIN"), sp.get("model", model), sp.get("item", ""),
            sp.get("process", ""), sp.get("spl", ""), sp.get("mc", ""), sp.get("needle", ""), sp.get("line", ""),
            sp.get("lcl"), sp.get("ucl"),
            sp.get("lsl_sphere"), sp.get("target_sphere"), sp.get("usl_sphere"),
            sp.get("lsl"), sp.get("target"), sp.get("usl"),
            sp.get("ooc_spec_pct"), sp.get("cpk_spec"), sp.get("r_spec"),
        ]
        for idx, mv in enumerate(meta_vals):
            c = 2 + idx
            cl = ws.cell(cur_r, c, float(mv) if isinstance(mv, (int, float)) and mv is not None else mv)
            cl.font = font_meta
            cl.border = border_all
            cl.alignment = Alignment(horizontal="center" if c in (2, 3, 4, 7, 8, 9) or c >= 11 else "left", vertical="center")

        c_ptr = 21
        sp_mat = matrix.get(sp_id, {})
        for d_str in dates:
            for sh in ("Day", "Night"):
                cl = ws.cell(cur_r, c_ptr)
                cl.border = border_all
                cl.font = font_val
                cl.alignment = Alignment(horizontal="right", vertical="center")
                cell_info = sp_mat.get(d_str, {}).get(sh)
                if cell_info:
                    cl.value = float(cell_info["avg"])
                    cl.number_format = "0.000"
                    st = cell_info["status"]
                    if st == "CRITICAL":
                        cl.fill = fill_crit
                        cl.font = font_crit
                        cl.comment = Comment(f"{cell_info['message']}\nNhắc: Kiểm tra lại dữ liệu gốc.", "O-PMS Sphere")
                    elif st == "WARNING":
                        cl.fill = fill_warn
                        cl.font = font_warn
                        cl.comment = Comment(f"{cell_info['message']}\nNhắc: Kiểm tra xu hướng & xác nhận lại.", "O-PMS Sphere")
                    elif st == "TARGET_DRIFT":
                        cl.fill = fill_drift
                        cl.font = font_drift
                c_ptr += 1
        cur_r += 1

    # Bottom blocks after 1 blank row: 3. OQC LRR & 4. PCHART
    b_row = cur_r + 1
    ws.cell(b_row, 2, "3. OQC LRR").font = font_hdr
    oqc_hdr = ["PRODUCT", "MODEL", "ITEM", "DIVISION"]
    for idx, h in enumerate(oqc_hdr):
        c = ws.cell(b_row + 1, 2 + idx, h)
        c.fill = yellow_fill; c.font = font_hdr; c.border = border_all; c.alignment = align_c
    for r_off, div_val in enumerate(["INPUT LOT", "NG LOT"]):
        for idx, val in enumerate(["MAIN", model, "외관", div_val]):
            c = ws.cell(b_row + 2 + r_off, 2 + idx, val)
            c.font = font_meta; c.border = border_all; c.alignment = align_c

    p_row = b_row + 5
    ws.cell(p_row, 2, "4. PCHART").font = font_hdr
    for idx, h in enumerate(["PRODUCT", "MODEL", "SPEC"]):
        c = ws.cell(p_row + 1, 2 + idx, h)
        c.fill = yellow_fill; c.font = font_hdr; c.border = border_all; c.alignment = align_c
    for idx, val in enumerate(["MAIN", model, 0.03]):
        c = ws.cell(p_row + 2, 2 + idx, val)
        c.font = font_meta; c.border = border_all; c.alignment = align_c

    # Column widths
    widths = {2: 10, 3: 10, 4: 14, 5: 14, 6: 22, 7: 10, 8: 8, 9: 9}
    for c_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(c_idx)].width = w
    for c_idx in range(10, 21):
        ws.column_dimensions[get_column_letter(c_idx)].width = 11
    for c_idx in range(21, col_ptr):
        ws.column_dimensions[get_column_letter(c_idx)].width = 8.5

    ws.freeze_panes = "U4"

    if include_alerts:
        wa = wb.create_sheet("Sphere_Alerts")
        a_hdrs = ["Ngày", "Ca", "Line", "ITEM", "MC", "Needle", "AVG", "Mức cảnh báo", "Ngưỡng", "Độ lệch", "Số bản ghi gộp", "Trạng thái xử lý", "Ghi chú điều chỉnh"]
        wa.append(a_hdrs)
        for c in range(1, len(a_hdrs) + 1):
            cl = wa.cell(1, c)
            cl.fill = yellow_fill; cl.font = font_hdr; cl.border = border_all; cl.alignment = align_c
        for al in alerts_list:
            wa.append([
                al["measure_date"], al["shift"], al["line"], al["item"], al["mc"], al["needle"] or "-",
                float(al["avg"]), al["status"], al["threshold"], float(al["deviation"]),
                al["record_count"], "Đã chỉnh sửa tay" if al.get("is_manual_edited") else "Chờ kiểm tra", al["message"],
            ])
        for c_idx in range(1, len(a_hdrs) + 1):
            wa.column_dimensions[get_column_letter(c_idx)].width = 16

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
