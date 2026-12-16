import io
import json
import calendar
from datetime import datetime, date
from typing import List, Dict, Any, Tuple
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Reference

from spc_engine import evaluate_ok_ng, calc_cpk_imr


def _extract_samples(m: Dict[str, Any], use_after: bool = False) -> List[Any]:
    json_col = "after_samples_json" if use_after else "samples_json"
    legacy_cols = ("after_spl_1", "after_spl_2", "after_spl_3") if use_after else ("spl_1", "spl_2", "spl_3")
    raw = m.get(json_col)
    if raw:
        try:
            arr = json.loads(raw) if isinstance(raw, str) else raw
            if isinstance(arr, list):
                return [float(x) if x is not None else None for x in arr]
        except Exception:
            pass
    vals = [m.get(k) for k in legacy_cols]
    while vals and vals[-1] is None:
        vals.pop()
    return vals

THIN_BORDER = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
META_LABEL_FILL = PatternFill("solid", fgColor="EDEDED")
STAT_LABEL_FILL = PatternFill("solid", fgColor="F2F2F2")
NG_FILL = PatternFill("solid", fgColor="FFC7CE")
NG_FONT = Font(color="9C0006", bold=True, size=10)
WARN_FILL = PatternFill("solid", fgColor="FFEB9C")
WARN_FONT = Font(color="9C6500", bold=True, size=10)
HEADER_FONT = Font(color="FFFFFF", bold=True, size=10)
BOLD_FONT = Font(bold=True, size=10)
NORMAL_FONT = Font(size=10)


def generate_import_template_bytes(sample_specs: List[Dict[str, Any]], template_type: str = "check") -> bytes:
    """
    Generate a clean flat Excel template for:
    - 'check': Check Data
    - 'monitoring_before': Monitoring Before
    - 'monitoring_after': Monitoring After
    Supports dynamic SPL_1..SPL_N up to max sample_count across Master Specs.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    tt = (template_type or "check").lower()
    if tt == "monitoring_before":
        ws.title = "Monitoring_Before"
    elif tt == "monitoring_after":
        ws.title = "Monitoring_After"
    else:
        ws.title = "Check_Data"

    max_spl = max([int(s.get("sample_count") or 3) for s in sample_specs] + [3])
    max_spl = max(3, min(20, max_spl))

    headers = [
        "Date", "Model", "Item", "Process", "Shift", "Line",
        "Time", "Machine", "Needle"
    ] + [f"SPL_{i}" for i in range(1, max_spl + 1)]
    if tt == "monitoring_after":
        headers.append("Action_Note")
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(1, col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = 14
    ws.column_dimensions["D"].width = 24

    today_str = date.today().strftime("%Y-%m-%d")
    pad = [None] * (max_spl - 3)
    row1 = [today_str, "SO1C34", "Bond Weight", "FPCB", "Day", "Line 1", "Time 1", "MC1", "#1", 1.95, 1.98, 2.01, *pad]
    row2 = [today_str, "SO1C34", "Push Test", "FPCB AF", "Day", "Line 1", "Time 1", "", "", 1.75, 1.82, 1.69, *pad]
    if tt == "monitoring_after":
        row1.append("Adjusted dispenser pressure")
        row2.append("Re-checked after fixture alignment")
    ws.append(row1)
    ws.append(row2)

    ws_ref = wb.create_sheet("Master_Specs_Ref")
    ref_headers = ["Model", "Item_Group", "Item", "Process", "Sample_Count", "Spec_Type", "USL", "CL", "LSL", "UCL", "LCL", "Unit", "Lines", "Machines", "Needles"]
    ws_ref.append(ref_headers)
    for col_idx in range(1, len(ref_headers) + 1):
        c = ws_ref.cell(1, col_idx)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        ws_ref.column_dimensions[get_column_letter(col_idx)].width = 16

    for sp in sample_specs:
        ws_ref.append([
            sp["model"], sp["item_group"], sp["item"], sp["process"], int(sp.get("sample_count") or 3), sp["spec_type"],
            sp["usl"] if sp["usl"] is not None else "-",
            sp["cl"] if sp["cl"] is not None else "",
            sp["lsl"],
            sp.get("ucl") if sp.get("ucl") is not None else "-",
            sp.get("lcl") if sp.get("lcl") is not None else "-",
            sp["unit"], sp["lines_csv"], sp["machines_csv"], sp["needles_csv"]
        ])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def parse_import_excel_with_mapping(
    file_bytes: bytes,
    spec_map: Dict[Tuple[str, str, str], Dict[str, Any]],
    col_mapping: Dict[str, str] = None,
) -> Dict[str, Any]:
    """
    Parse uploaded Excel with optional column mapping.
    Separates DATA VALIDATION ERRORS (format/missing/non-numeric -> blocks commit)
    from QUALITY NG RESULTS (valid numbers outside USL/LSL -> allowed to commit as NG!).
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active

    raw_headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]
    header_lower = [h.lower() for h in raw_headers]
    col_idx = {h: i + 1 for i, h in enumerate(header_lower) if h}

    # Apply user column mapping if provided: {logical_field: excel_header_name}
    mapped_idx = dict(col_idx)
    if col_mapping:
        raw_map = {h.lower(): i + 1 for i, h in enumerate(raw_headers) if h}
        for logical, src_col in col_mapping.items():
            if src_col and src_col.strip().lower() in raw_map:
                mapped_idx[logical.strip().lower()] = raw_map[src_col.strip().lower()]

    required = ["date", "model", "item", "process", "shift", "line", "time", "spl_1"]
    missing_cols = [r for r in required if r not in mapped_idx]
    if missing_cols:
        return {
            "detected_columns": [h for h in raw_headers if h],
            "rows": [],
            "errors": [f"Thiếu cột bắt buộc trong file Excel: {', '.join(missing_cols)}"],
            "data_validation_errors": [f"Thiếu cột bắt buộc trong file Excel: {', '.join(missing_cols)}"],
            "ng_count": 0,
            "warning_count": 0,
            "can_commit": False,
        }

    spl_cols = [(i, f"spl_{i}") for i in range(1, 21) if f"spl_{i}" in mapped_idx]
    rows_out = []
    errors = []
    ng_count = 0
    warning_count = 0

    for r in range(2, ws.max_row + 1):
        raw_date = ws.cell(r, mapped_idx["date"]).value
        model = str(ws.cell(r, mapped_idx["model"]).value or "").strip()
        item = str(ws.cell(r, mapped_idx["item"]).value or "").strip()
        process = str(ws.cell(r, mapped_idx["process"]).value or "").strip()
        if not any([raw_date, model, item, process]):
            continue

        if isinstance(raw_date, datetime):
            date_str = raw_date.strftime("%Y-%m-%d")
        elif isinstance(raw_date, date):
            date_str = raw_date.strftime("%Y-%m-%d")
        else:
            date_str = str(raw_date or "").strip()[:10]
            try:
                datetime.strptime(date_str, "%Y-%m-%d")
            except ValueError:
                errors.append(f"Dòng {r}: Ngày '{raw_date}' không đúng định dạng YYYY-MM-DD.")
                continue

        spec = spec_map.get((model, item, process))
        if not spec:
            errors.append(f"Dòng {r}: Không tìm thấy cấu hình Spec cho ({model} / {item} / {process}).")
            continue

        shift = str(ws.cell(r, mapped_idx["shift"]).value or "").strip()
        line = str(ws.cell(r, mapped_idx["line"]).value or "").strip()
        time_slot = str(ws.cell(r, mapped_idx["time"]).value or "").strip()
        if not shift or not line or not time_slot:
            errors.append(f"Dòng {r}: Thiếu trường bắt buộc (Shift / Line / Time).")
            continue
        machine = str(ws.cell(r, mapped_idx["machine"]).value or "").strip() if "machine" in mapped_idx else ""
        needle = str(ws.cell(r, mapped_idx["needle"]).value or "").strip() if "needle" in mapped_idx else ""

        spl_vals = []
        spl_strs = []
        valid_num = True
        for _, k in spl_cols:
            v = ws.cell(r, mapped_idx[k]).value
            if v is None or str(v).strip() == "":
                spl_vals.append(None)
                spl_strs.append(None)
            else:
                try:
                    fv = float(v)
                    spl_vals.append(fv)
                    spl_strs.append(str(v).strip())
                except (ValueError, TypeError):
                    errors.append(f"Dòng {r}: Giá trị {k.upper()}='{v}' không phải số hợp lệ.")
                    valid_num = False
                    break
        if not valid_num:
            continue
        while spl_vals and spl_vals[-1] is None:
            spl_vals.pop()
            spl_strs.pop()
        if not spl_vals or any(v is None for v in spl_vals):
            errors.append(f"Dòng {r}: Mẫu SPL bị trống hoặc khuyết giữa chừng.")
            continue

        # Valid numeric row — even if outside USL/LSL, DO NOT reject! Classify as NG / WARNING.
        status, ng_details = evaluate_ok_ng(
            spl_vals, spec["spec_type"], spec["usl"], spec["lsl"], spec.get("ucl"), spec.get("lcl")
        )
        if status == "NG":
            ng_count += 1
        elif status == "WARNING":
            warning_count += 1

        rows_out.append({
            "row_num": r,
            "measure_date": date_str,
            "model": model,
            "item": item,
            "process": process,
            "shift": shift,
            "line": line,
            "time_slot": time_slot,
            "machine": machine,
            "needle": needle,
            "spl_1": spl_vals[0] if len(spl_vals) > 0 else None,
            "spl_2": spl_vals[1] if len(spl_vals) > 1 else None,
            "spl_3": spl_vals[2] if len(spl_vals) > 2 else None,
            "samples": [s for s in spl_strs if s is not None],
            "status": status,
            "ng_details": ng_details,
        })

    return {
        "detected_columns": [h for h in raw_headers if h],
        "rows": rows_out,
        "errors": errors,
        "data_validation_errors": errors,
        "ng_count": ng_count,
        "warning_count": warning_count,
        "can_commit": len(rows_out) > 0 and len(errors) == 0,
    }


def parse_import_excel(file_bytes: bytes, spec_map: Dict[Tuple[str, str, str], Dict[str, Any]]) -> Dict[str, Any]:
    return parse_import_excel_with_mapping(file_bytes, spec_map, None)


def export_monitoring_excel(
    month_ym: str,
    item_group: str,
    specs: List[Dict[str, Any]],
    measurements: List[Dict[str, Any]],
    daily_limits_by_spec: Dict[Tuple[str, str], Dict[int, Dict[str, Any]]] = None,
    active_filters: Dict[str, str] = None,
) -> bytes:
    """
    Export full PQC Monitoring workbook (.xlsx) for a given YYYY-MM and item_group ('Bond Auto' or 'Push Test'),
    creating 1 sheet per process with Metadata/Spec block, Monthly/Daily stats, I-MR Cpk,
    daily matrix (1..days_in_month), NG red highlights, bottom summary table, and embedded LineChart!
    """
    year, month = map(int, month_ym.split("-"))
    days_in_month = calendar.monthrange(year, month)[1]
    month_abbr = calendar.month_abbr[month]

    wb = openpyxl.Workbook()
    # Remove default sheet after creating process sheets
    default_ws = wb.active

    # Index measurements by (item, process) to prevent cross-item collisions (e.g., Shield Can Bond vs Push)
    by_proc: Dict[Tuple[str, str], List[Dict[str, Any]]] = {}
    for m in measurements:
        by_proc.setdefault((m["item"], m["process"]), []).append(m)

    for sp in specs:
        proc_name = sp["process"]
        # Excel sheet title max 31 chars, no invalid chars
        safe_title = proc_name.replace("/", "-").replace("\\", "-").replace("*", "").replace("?", "").replace("[", "").replace("]", "")[:31]
        ws = wb.create_sheet(title=safe_title)
        ws.views.sheetView[0].showGridLines = True

        # Start day columns at H (col 8) for uniform clean layout across both Bond Auto & Push Test
        day_start_col = 8  # H
        day_end_col = day_start_col + days_in_month - 1
        end_col_let = get_column_letter(day_end_col)

        # 1. Metadata & Spec Block (Rows 2..10, Cols B..E)
        meta_rows = [
            ("Model", sp["model"]),
            ("Process", sp["process"]),
            ("Item", sp["item"]),
            ("Spec", sp["spec_text"] or (f">= {sp['lsl']}" if sp["spec_type"] == "1-sided" else f"{sp['lsl']} ~ {sp['usl']}")),
            ("USL", sp["usl"] if (sp["spec_type"] == "2-sided" and sp["usl"] is not None) else "-"),
            ("UCL", sp.get("ucl") if (sp["spec_type"] == "2-sided" and sp.get("ucl") is not None) else "-"),
            ("CL", sp["cl"] if (sp["spec_type"] == "2-sided" and sp["cl"] is not None) else "-"),
            ("LCL", sp.get("lcl") if sp.get("lcl") is not None else "-"),
            ("LSL", sp["lsl"]),
            ("Đơn vị / TB", f"{sp['unit']} ({sp['measure_machine']})"),
        ]
        for idx, (lbl, val) in enumerate(meta_rows, start=2):
            c_lbl = ws.cell(idx, 2, lbl)
            c_lbl.fill = META_LABEL_FILL
            c_lbl.font = BOLD_FONT
            c_lbl.border = THIN_BORDER
            ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=3)
            ws.cell(idx, 3).border = THIN_BORDER

            c_val = ws.cell(idx, 4, val)
            c_val.font = BOLD_FONT if lbl in ("Model", "Process", "USL", "LSL") else NORMAL_FONT
            c_val.alignment = Alignment(horizontal="center")
            c_val.border = THIN_BORDER
            ws.merge_cells(start_row=idx, start_column=4, end_row=idx, end_column=6)
            ws.cell(idx, 5).border = THIN_BORDER
            ws.cell(idx, 6).border = THIN_BORDER

        # Title bar row 12
        ws.merge_cells(start_row=12, start_column=2, end_row=12, end_column=day_end_col)
        t_cell = ws.cell(12, 2, f"PQC MONITORING - {sp['model']} | {sp['process']} ({month_abbr}-{year})")
        t_cell.fill = HEADER_FILL
        t_cell.font = HEADER_FONT
        t_cell.alignment = Alignment(horizontal="left", vertical="center")

        # 2. Build Matrix Rows (starting at row 19)
        # Determine combinations from Master Spec OR actual measurements
        proc_meas = by_proc.get((sp["item"], proc_name), [])
        flt = active_filters or {}
        shifts = [flt["shift"]] if flt.get("shift") else ["Day", "Night"]
        all_lines = [x.strip() for x in sp["lines_csv"].split(",") if x.strip()] or ["Line 1"]
        lines = [flt["line"]] if flt.get("line") else all_lines
        cc_lower = (sp.get("control_cycle") or "").lower()
        times = ["Time 1", "Time 2"] if ("2 lần" in cc_lower or "2 time" in cc_lower or "2x" in cc_lower) else ["Time 1"]
        all_mcs = [x.strip() for x in sp["machines_csv"].split(",") if x.strip()] or [""]
        machines = [flt["machine"]] if flt.get("machine") else all_mcs
        all_nds = [x.strip() for x in sp["needles_csv"].split(",") if x.strip()] or [""]
        needles = [flt["needle"]] if flt.get("needle") else all_nds

        # Also include any extra combos present in measurements
        combo_set = []
        seen_combos = set()
        for sh in shifts:
            for ln in lines:
                for tm in times:
                    for mc in machines:
                        for nd in needles:
                            key = (sh, ln, tm, mc, nd)
                            if key not in seen_combos:
                                seen_combos.add(key)
                                combo_set.append(key)

        for m in proc_meas:
            key = (m["shift"], m["line"], m["time_slot"], m["machine"] or "", m["needle"] or "")
            if key not in seen_combos:
                seen_combos.add(key)
                combo_set.append(key)

        # Map (combo_key, day_int) -> [spl1..splN]
        meas_lookup: Dict[Tuple[Tuple[str, str, str, str, str], int], List[Any]] = {}
        day_values_for_cpk: Dict[int, List[float]] = {d: [] for d in range(1, days_in_month + 1)}
        n_samples = max(1, min(20, int(sp.get("sample_count") or 3)))
        for m in proc_meas:
            d_int = int(m["measure_date"].split("-")[2])
            key = (m["shift"], m["line"], m["time_slot"], m["machine"] or "", m["needle"] or "")
            vals = _extract_samples(m)
            if len(vals) > n_samples:
                n_samples = min(20, len(vals))
            meas_lookup[(key, d_int)] = vals
            for v in vals:
                if v is not None:
                    day_values_for_cpk[d_int].append(float(v))

        # Header Row 18
        col_headers = ["Shift", "Line", "Time", "Machine", "Needle", "SPL"]
        for c_i, h_text in enumerate(col_headers, start=2):
            c = ws.cell(18, c_i, h_text)
            c.fill = HEADER_FILL
            c.font = HEADER_FONT
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = THIN_BORDER

        for d in range(1, days_in_month + 1):
            c = ws.cell(18, day_start_col + d - 1, f"{d}-{month_abbr}")
            c.fill = HEADER_FILL
            c.font = HEADER_FONT
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = THIN_BORDER

        data_start_row = 19
        curr_row = data_start_row
        combo_row_ranges = []  # (key, start_r, end_r)

        is_fine_unit = (sp.get("unit") or "").strip().lower() == "mg" or (sp.get("lsl") is not None and sp["lsl"] < 1.0)
        num_fmt = "0.000" if is_fine_unit else "0.00"

        for key in combo_set:
            sh, ln, tm, mc, nd = key
            start_r = curr_row
            for spl_idx in range(1, n_samples + 1):
                ws.cell(curr_row, 2, sh).border = THIN_BORDER
                ws.cell(curr_row, 3, ln).border = THIN_BORDER
                ws.cell(curr_row, 4, tm).border = THIN_BORDER
                ws.cell(curr_row, 5, mc if mc else "-").border = THIN_BORDER
                ws.cell(curr_row, 6, nd if nd else "-").border = THIN_BORDER
                c_spl = ws.cell(curr_row, 7, f"#{spl_idx}")
                c_spl.alignment = Alignment(horizontal="center")
                c_spl.border = THIN_BORDER

                for d in range(1, days_in_month + 1):
                    col_i = day_start_col + d - 1
                    cell = ws.cell(curr_row, col_i)
                    cell.border = THIN_BORDER
                    cell.alignment = Alignment(horizontal="center")
                    vals = meas_lookup.get((key, d))
                    if vals and spl_idx - 1 < len(vals) and vals[spl_idx - 1] is not None:
                        val = vals[spl_idx - 1]
                        cell.value = val
                        cell.number_format = num_fmt
                        d_lim = (daily_limits_by_spec or {}).get((sp["item"], proc_name), {}).get(d, sp)
                        d_lsl = d_lim.get("lsl", sp["lsl"])
                        d_usl = d_lim.get("usl", sp["usl"])
                        d_lcl = d_lim.get("lcl", sp.get("lcl"))
                        d_ucl = d_lim.get("ucl", sp.get("ucl"))
                        is_ng = (val < d_lsl) or (sp["spec_type"] == "2-sided" and d_usl is not None and val > d_usl)
                        is_warn = (not is_ng) and (
                            (d_lcl is not None and val < d_lcl) or
                            (sp["spec_type"] == "2-sided" and d_ucl is not None and val > d_ucl)
                        )
                        if is_ng:
                            cell.fill = NG_FILL
                            cell.font = NG_FONT
                        elif is_warn:
                            cell.fill = WARN_FILL
                            cell.font = WARN_FONT
                curr_row += 1
            combo_row_ranges.append((key, start_r, curr_row - 1))

        data_end_row = curr_row - 1

        # 3. Monthly (M) & Daily (D) Statistics Block (Rows 13..17)
        stat_defs = [
            (13, "Min (M)", "Min (D)", "MIN", 5),
            (14, "Max (M)", "Max (D)", "MAX", 4),
            (15, "X (M)", "X (D)", "AVERAGE", 1),
            (16, "σ (M)", "σ (D)", "STDEV.S", 7),
        ]
        for r_idx, m_lbl, d_lbl, func_name, sub_code in stat_defs:
            c_ml = ws.cell(r_idx, 2, m_lbl)
            c_ml.fill = STAT_LABEL_FILL
            c_ml.font = BOLD_FONT
            c_ml.border = THIN_BORDER
            ws.merge_cells(start_row=r_idx, start_column=2, end_row=r_idx, end_column=3)
            ws.cell(r_idx, 3).border = THIN_BORDER

            c_mv = ws.cell(r_idx, 4, f'=IFERROR({func_name}(H${data_start_row}:{end_col_let}${data_end_row}),"-")')
            c_mv.font = BOLD_FONT
            c_mv.alignment = Alignment(horizontal="center")
            c_mv.number_format = "0.000"
            c_mv.border = THIN_BORDER
            ws.merge_cells(start_row=r_idx, start_column=4, end_row=r_idx, end_column=6)
            ws.cell(r_idx, 5).border = THIN_BORDER
            ws.cell(r_idx, 6).border = THIN_BORDER

            c_dl = ws.cell(r_idx, 7, d_lbl)
            c_dl.fill = STAT_LABEL_FILL
            c_dl.font = BOLD_FONT
            c_dl.alignment = Alignment(horizontal="center")
            c_dl.border = THIN_BORDER

            for d in range(1, days_in_month + 1):
                col_i = day_start_col + d - 1
                col_let = get_column_letter(col_i)
                c_dv = ws.cell(r_idx, col_i, f'=IFERROR(SUBTOTAL({sub_code},{col_let}${data_start_row}:{col_let}${data_end_row}),"-")')
                c_dv.alignment = Alignment(horizontal="center")
                c_dv.number_format = "0.000"
                c_dv.border = THIN_BORDER

        # Row 17: Cpk (M) and Cpk (D) (computed accurately via I-MR in Python so all Excel versions display cleanly)
        ws.cell(17, 2, "Cpk (M)").fill = STAT_LABEL_FILL
        ws.cell(17, 2).font = BOLD_FONT
        ws.cell(17, 2).border = THIN_BORDER
        ws.merge_cells(start_row=17, start_column=2, end_row=17, end_column=3)
        ws.cell(17, 3).border = THIN_BORDER

        c_cpk_m = ws.cell(17, 4, f'=IFERROR(AVERAGE(H17:{end_col_let}17),"-")')
        c_cpk_m.font = BOLD_FONT
        c_cpk_m.alignment = Alignment(horizontal="center")
        c_cpk_m.number_format = "0.00"
        c_cpk_m.border = THIN_BORDER
        ws.merge_cells(start_row=17, start_column=4, end_row=17, end_column=6)
        ws.cell(17, 5).border = THIN_BORDER
        ws.cell(17, 6).border = THIN_BORDER

        c_cpk_dl = ws.cell(17, 7, "Cpk (D)")
        c_cpk_dl.fill = STAT_LABEL_FILL
        c_cpk_dl.font = BOLD_FONT
        c_cpk_dl.alignment = Alignment(horizontal="center")
        c_cpk_dl.border = THIN_BORDER

        for d in range(1, days_in_month + 1):
            col_i = day_start_col + d - 1
            cpk_val = calc_cpk_imr(day_values_for_cpk[d], sp["spec_type"], sp["usl"], sp["lsl"])
            c_cpk_d = ws.cell(17, col_i, cpk_val if cpk_val is not None else "-")
            c_cpk_d.alignment = Alignment(horizontal="center")
            c_cpk_d.border = THIN_BORDER
            if cpk_val is not None:
                c_cpk_d.number_format = "0.00"
                if cpk_val < 1.33:
                    c_cpk_d.fill = NG_FILL
                    c_cpk_d.font = NG_FONT

        # 4. Bottom Summary Table (Group Averages)
        sum_row = data_end_row + 2
        ws.cell(sum_row, 2, "Summary (Group Average)").font = BOLD_FONT
        sum_row += 1
        for key, sr, er in combo_row_ranges:
            sh, ln, tm, mc, nd = key
            ws.cell(sum_row, 2, sh).border = THIN_BORDER
            ws.cell(sum_row, 3, ln).border = THIN_BORDER
            ws.cell(sum_row, 4, tm).border = THIN_BORDER
            ws.cell(sum_row, 5, mc if mc else "-").border = THIN_BORDER
            ws.cell(sum_row, 6, nd if nd else "-").border = THIN_BORDER
            ws.cell(sum_row, 7, "AVG").border = THIN_BORDER
            for d in range(1, days_in_month + 1):
                col_i = day_start_col + d - 1
                col_let = get_column_letter(col_i)
                c_avg = ws.cell(sum_row, col_i, f'=IFERROR(ROUND(AVERAGE({col_let}{sr}:{col_let}{er}),3),"")')
                c_avg.border = THIN_BORDER
                c_avg.alignment = Alignment(horizontal="center")
            sum_row += 1

        # 5. Limit reference rows (per-day values so Chart step-lines match Spec effective_date)
        proc_dlims = (daily_limits_by_spec or {}).get((sp["item"], proc_name), {})
        has_usl = (sp["spec_type"] == "2-sided") and (sp["usl"] is not None or any(proc_dlims.get(d, {}).get("usl") is not None for d in range(1, days_in_month + 1)))
        has_lsl = sp["lsl"] is not None
        has_ucl = (sp["spec_type"] == "2-sided") and (sp.get("ucl") is not None or any(proc_dlims.get(d, {}).get("ucl") is not None for d in range(1, days_in_month + 1)))
        has_lcl = sp.get("lcl") is not None or any(proc_dlims.get(d, {}).get("lcl") is not None for d in range(1, days_in_month + 1))

        limit_rows = []
        limit_defs = []
        if has_usl:
            limit_defs.append(("USL", "usl", "DC2626", "solid"))
        if has_lsl:
            limit_defs.append(("LSL", "lsl", "DC2626", "solid"))
        if has_ucl:
            limit_defs.append(("UCL", "ucl", "EAB308", "dash"))
        if has_lcl:
            limit_defs.append(("LCL", "lcl", "EAB308", "dash"))

        limit_start_row = sum_row + 1
        for idx_l, (l_name, l_key, l_color, l_dash) in enumerate(limit_defs):
            lr = limit_start_row + idx_l
            c_ln = ws.cell(lr, 7, l_name)
            c_ln.font = BOLD_FONT
            c_ln.border = THIN_BORDER
            for d in range(1, days_in_month + 1):
                d_val = proc_dlims.get(d, {}).get(l_key, sp.get(l_key))
                c_lv = ws.cell(lr, day_start_col + d - 1, d_val)
                c_lv.border = THIN_BORDER
                c_lv.alignment = Alignment(horizontal="center")
                c_lv.number_format = "0.000"
            limit_rows.append((lr, l_color, l_dash))

        # 6. Embedded Native Excel LineChart (Header area H2:AL10) with true Step-Line support
        chart = LineChart()
        chart.title = f"{sp['item'].upper()} - {sp['process']}"
        chart.style = 10
        chart.y_axis.title = sp["unit"]
        chart.x_axis.title = "Date"
        chart.height = 5.0
        chart.width = 24.0

        # Check if any limit changes mid-month; if so, generate perpendicular step-line transition points
        step_points = []  # list of (label, col_i_or_None, d_val)
        prev_lims = None
        has_step = False
        for d in range(1, days_in_month + 1):
            cur_lims = tuple(proc_dlims.get(d, {}).get(lk, sp.get(lk)) for _, lk, _, _ in limit_defs)
            if prev_lims is not None and cur_lims != prev_lims:
                has_step = True
                step_points.append((f"{d}-step", None, prev_lims))
            step_points.append((f"{d}-{month_abbr}", day_start_col + d - 1, cur_lims))
            prev_lims = cur_lims

        if has_step and limit_defs:
            # Build Step-Line helper block below limit_rows (hidden rows)
            helper_cat_r = limit_start_row + len(limit_defs) + 2
            helper_min_r = helper_cat_r + 1
            helper_max_r = helper_cat_r + 2
            helper_avg_r = helper_cat_r + 3
            ws.cell(helper_min_r, 7, "Min (D)")
            ws.cell(helper_max_r, 7, "Max (D)")
            ws.cell(helper_avg_r, 7, "X (D)")
            for l_i, (l_name, _, _, _) in enumerate(limit_defs):
                ws.cell(helper_avg_r + 1 + l_i, 7, l_name)

            for p_idx, (lbl, orig_col, lim_tuple) in enumerate(step_points):
                hc = day_start_col + p_idx
                ws.cell(helper_cat_r, hc, "" if orig_col is None else lbl)
                if orig_col is not None:
                    ol = get_column_letter(orig_col)
                    ws.cell(helper_min_r, hc, f"={ol}13")
                    ws.cell(helper_max_r, hc, f"={ol}14")
                    ws.cell(helper_avg_r, hc, f"={ol}15")
                for l_i, lv in enumerate(lim_tuple):
                    ws.cell(helper_avg_r + 1 + l_i, hc, lv)

            for hr in range(helper_cat_r, helper_avg_r + 1 + len(limit_defs)):
                ws.row_dimensions[hr].hidden = True

            h_end_col = day_start_col + len(step_points) - 1
            cats = Reference(ws, min_col=day_start_col, max_col=h_end_col, min_row=helper_cat_r)
            for sr in (helper_min_r, helper_max_r, helper_avg_r):
                chart.add_data(Reference(ws, min_col=day_start_col - 1, max_col=h_end_col, min_row=sr), from_rows=True, titles_from_data=True)
            for l_i in range(len(limit_defs)):
                chart.add_data(Reference(ws, min_col=day_start_col - 1, max_col=h_end_col, min_row=helper_avg_r + 1 + l_i), from_rows=True, titles_from_data=True)
            chart.set_categories(cats)
        else:
            cats = Reference(ws, min_col=day_start_col, max_col=day_end_col, min_row=18)
            for stat_r in (13, 14, 15):  # Min (D), Max (D), X (D)
                data_ref = Reference(ws, min_col=day_start_col - 1, max_col=day_end_col, min_row=stat_r)
                chart.add_data(data_ref, from_rows=True, titles_from_data=True)
            for lr, _, _ in limit_rows:
                l_ref = Reference(ws, min_col=day_start_col - 1, max_col=day_end_col, min_row=lr)
                chart.add_data(l_ref, from_rows=True, titles_from_data=True)
            chart.set_categories(cats)

        # Style Min, Max, Avg: big clear markers (size 7-8) + thin connecting line
        meas_colors = ["2563EB", "EA580C", "059669"]
        for s_idx in range(3):
            s = chart.series[s_idx]
            col_hex = meas_colors[s_idx]
            s.graphicalProperties.line.solidFill = col_hex
            s.graphicalProperties.line.width = 10000  # Thin line (~0.8pt)
            s.marker.symbol = "circle"
            s.marker.size = 8
            s.marker.graphicalProperties.solidFill = col_hex
            s.marker.graphicalProperties.line.solidFill = col_hex

        # Style USL/LSL (Red solid) and UCL/LCL (Yellow dashed)
        for l_idx, (_, l_color, l_dash) in enumerate(limit_rows):
            s = chart.series[3 + l_idx]
            s.graphicalProperties.line.solidFill = l_color
            s.graphicalProperties.line.width = 18000
            s.graphicalProperties.line.prstDash = l_dash
            s.marker.symbol = "none"

        ws.add_chart(chart, "H2")

        # Column widths
        ws.column_dimensions["A"].width = 2
        for col_i, w in [(2, 9), (3, 10), (4, 9), (5, 11), (6, 9), (7, 9)]:
            ws.column_dimensions[get_column_letter(col_i)].width = w
        for d in range(1, days_in_month + 1):
            ws.column_dimensions[get_column_letter(day_start_col + d - 1)].width = 8.5

    if len(wb.sheetnames) > 1:
        wb.remove(default_ws)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def export_all_data_flat_excel(
    specs: List[Dict[str, Any]],
    measurements: List[Dict[str, Any]],
    title_label: str = "ALL DATA",
) -> bytes:
    """Export flat multi-month / full-dataset Excel workbook with Master Specs reference."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "All_Measurements"

    max_spl = max([int(s.get("sample_count") or 3) for s in specs] + [len(_extract_samples(m)) for m in measurements] + [3])
    max_spl = max(3, min(20, max_spl))

    headers = (
        ["Date", "Month", "Model", "Item", "Process", "Shift", "Line", "Time", "Machine", "Needle"]
        + [f"SPL_{i}" for i in range(1, max_spl + 1)]
        + ["Status", "NG_Details"]
        + [f"After_SPL_{i}" for i in range(1, max_spl + 1)]
        + ["After_Status", "Action_Note"]
    )
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(1, col_idx)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = 14
    ws.column_dimensions["E"].width = 24

    for m in measurements:
        s_vals = _extract_samples(m, use_after=False)
        a_vals = _extract_samples(m, use_after=True)
        s_pad = [s_vals[i] if i < len(s_vals) else None for i in range(max_spl)]
        a_pad = [a_vals[i] if i < len(a_vals) else None for i in range(max_spl)]
        ws.append([
            m["measure_date"], m["measure_date"][:7], m["model"], m["item"], m["process"],
            m["shift"], m["line"], m["time_slot"], m.get("machine") or "", m.get("needle") or "",
            *s_pad, m.get("status"), m.get("ng_details") or "",
            *a_pad, m.get("after_status") or "", m.get("action_note") or "",
        ])

    ws_sp = wb.create_sheet("Master_Specs")
    sp_headers = ["Model", "Item_Group", "Item", "Process", "Sample_Count", "Control_Cycle", "Spec_Type", "USL", "UCL", "CL", "LCL", "LSL", "Unit"]
    ws_sp.append(sp_headers)
    for col_idx in range(1, len(sp_headers) + 1):
        c = ws_sp.cell(1, col_idx)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        ws_sp.column_dimensions[get_column_letter(col_idx)].width = 16
    for sp in specs:
        ws_sp.append([
            sp["model"], sp["item_group"], sp["item"], sp["process"], int(sp.get("sample_count") or 3), sp.get("control_cycle", ""),
            sp["spec_type"], sp["usl"], sp.get("ucl"), sp["cl"], sp.get("lcl"), sp["lsl"], sp["unit"]
        ])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def generate_plan_template_bytes(specs: List[Dict[str, Any]]) -> bytes:
    """Generate simple Excel template for Daily Production Plan import."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Production_Plan"

    headers = ["Date", "Model", "Process", "Line", "Shift", "Machine", "Is_Active", "Note"]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(1, col_idx)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = 16
    ws.column_dimensions["C"].width = 24
    ws.column_dimensions["H"].width = 28

    today_str = date.today().strftime("%Y-%m-%d")
    ws.append([today_str, "SO1C34", "FPCB", "Line 1", "Day", "ALL", 1, "Chạy bình thường"])
    ws.append([today_str, "SO1C34", "FPCB", "Line 2", "Night", "ALL", 1, ""])
    ws.append([today_str, "SO1C34", "Shield Can", "Line 3", "Day", "ALL", 0, "Bảo trì"])

    ws_ref = wb.create_sheet("Processes_Ref")
    ws_ref.append(["Model", "Item_Group", "Item", "Process", "Lines"])
    for col_idx in range(1, 6):
        c = ws_ref.cell(1, col_idx)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        ws_ref.column_dimensions[get_column_letter(col_idx)].width = 20
    for sp in specs:
        ws_ref.append([sp["model"], sp["item_group"], sp["item"], sp["process"], sp.get("lines_csv", "")])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def export_plans_excel(plans: List[Dict[str, Any]]) -> bytes:
    """Export production plans to Excel."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Production_Plan"
    headers = ["Date", "Model", "Process", "Line", "Shift", "Machine", "Is_Active", "Note", "Updated_By", "Updated_At"]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(1, col_idx)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = 15
    ws.column_dimensions["C"].width = 24
    ws.column_dimensions["H"].width = 28

    for p in plans:
        ws.append([
            p["plan_date"], p["model"], p["process"], p["line"], p["shift"],
            p.get("machine") or "ALL", int(p.get("is_active", 1)), p.get("note") or "",
            p.get("updated_by") or "", p.get("updated_at") or "",
        ])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def parse_plan_excel(file_bytes: bytes) -> Dict[str, Any]:
    """Parse uploaded Production Plan Excel file."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    header_row = [str(ws.cell(1, c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]
    col_idx = {h: i + 1 for i, h in enumerate(header_row)}
    required = ["date", "model", "process", "line", "shift"]
    missing = [r for r in required if r not in col_idx]
    if missing:
        return {"rows": [], "errors": [f"Thiếu cột bắt buộc: {', '.join(missing)}"]}

    rows_out = []
    errors = []
    for r in range(2, ws.max_row + 1):
        raw_date = ws.cell(r, col_idx["date"]).value
        model = str(ws.cell(r, col_idx["model"]).value or "").strip()
        process = str(ws.cell(r, col_idx["process"]).value or "").strip()
        line = str(ws.cell(r, col_idx["line"]).value or "").strip()
        shift = str(ws.cell(r, col_idx["shift"]).value or "Day").strip()
        if not any([raw_date, model, process, line]):
            continue
        if isinstance(raw_date, datetime):
            date_str = raw_date.strftime("%Y-%m-%d")
        elif isinstance(raw_date, date):
            date_str = raw_date.strftime("%Y-%m-%d")
        else:
            date_str = str(raw_date or "").strip()[:10]
            try:
                datetime.strptime(date_str, "%Y-%m-%d")
            except ValueError:
                errors.append(f"Dòng {r}: Ngày '{raw_date}' không đúng định dạng YYYY-MM-DD.")
                continue

        machine = str(ws.cell(r, col_idx["machine"]).value or "ALL").strip() if "machine" in col_idx else "ALL"
        if not machine:
            machine = "ALL"
        raw_act = ws.cell(r, col_idx["is_active"]).value if "is_active" in col_idx else 1
        try:
            is_active = 1 if int(float(raw_act)) != 0 else 0
        except (ValueError, TypeError):
            s_act = str(raw_act or "").strip().lower()
            is_active = 0 if s_act in ("0", "off", "no", "false", "nghi", "nghỉ") else 1
        note = str(ws.cell(r, col_idx["note"]).value or "").strip() if "note" in col_idx else ""

        rows_out.append({
            "plan_date": date_str,
            "model": model,
            "process": process,
            "line": line,
            "shift": "Night" if shift.lower().startswith("n") else "Day",
            "machine": machine,
            "is_active": is_active,
            "note": note,
        })

    return {"rows": rows_out, "errors": errors}


DEFAULT_VI_PROCESS_MAP = {
    "tra keo fpcb": ("Bond Weight", "FPCB"),
    "fpcb": ("Bond Weight", "FPCB"),
    "tra keo lens holder": ("Bond Weight", "Lens Holder Magnet X,Y"),
    "lens holder magnet x,y": ("Bond Weight", "Lens Holder Magnet X,Y"),
    "lens holder": ("Bond Weight", "Lens Holder Magnet X,Y"),
    "tra grease af carrier": ("Grease Weight", "Grease OIS (AF Carrier)"),
    "grease ois (af carrier)": ("Grease Weight", "Grease OIS (AF Carrier)"),
    "grease af carrier": ("Grease Weight", "Grease OIS (AF Carrier)"),
    "tra grease ball guide": ("Grease Weight", "Grease OIS (Ball Guider)"),
    "tra grease ball guider": ("Grease Weight", "Grease OIS (Ball Guider)"),
    "grease ois (ball guider)": ("Grease Weight", "Grease OIS (Ball Guider)"),
    "grease ball guider": ("Grease Weight", "Grease OIS (Ball Guider)"),
    "tra keo af magnet": ("Bond Weight", "Carrier Magnet AF"),
    "tra keo carrier magnet": ("Bond Weight", "Carrier Magnet AF"),
    "carrier magnet af": ("Bond Weight", "Carrier Magnet AF"),
    "carrier magnet": ("Bond Weight", "Carrier Magnet AF"),
    "hook bonding mặt x1": ("Bond Weight", "Hook (X1)"),
    "hook bonding mat x1": ("Bond Weight", "Hook (X1)"),
    "tra keo hook (x1)": ("Bond Weight", "Hook (X1)"),
    "hook (x1)": ("Bond Weight", "Hook (X1)"),
    "hook bonding mặt x2": ("Bond Weight", "Hook (X2)"),
    "hook bonding mat x2": ("Bond Weight", "Hook (X2)"),
    "tra keo hook (x2)": ("Bond Weight", "Hook (X2)"),
    "hook (x2)": ("Bond Weight", "Hook (X2)"),
    "tra grease af housing": ("Grease Weight", "Grease AF (Sub1)"),
    "grease af housing": ("Grease Weight", "Grease AF (Sub1)"),
    "grease af (sub1)": ("Grease Weight", "Grease AF (Sub1)"),
    "tra grease af": ("Grease Weight", "Grease AF (Sub1)"),
    "bonding s/c & lắp ráp s/c": ("Bond Weight", "Shield Can"),
    "bonding s/c & lăp ráp s/c": ("Bond Weight", "Shield Can"),
    "bonding s/c": ("Bond Weight", "Shield Can"),
    "lắp ráp s/c": ("Bond Weight", "Shield Can"),
    "shield can": ("Bond Weight", "Shield Can"),
}


def _parse_sheet_model_line(sheet_name: str, default_model: str = "SO1C34"):
    import re
    s = sheet_name.strip()
    m_match = re.search(r"(SO[0-9A-Z]+)", s, re.IGNORECASE)
    model = m_match.group(1).upper() if m_match else default_model
    line = "Line 1"
    l_match = re.search(r"(?:Line\s*|L|\()(\d+)\)?", s, re.IGNORECASE)
    if l_match:
        line = f"Line {int(l_match.group(1))}"
    return model, line


def _parse_any_date(val) -> str:
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    s = str(val or "").strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%Y%m%d"):
        try:
            return datetime.strptime(s[:10] if fmt != "%Y%m%d" else s[:8], fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return ""


def _extract_date_from_filename(file_name: str) -> str:
    import re
    if not file_name:
        return ""
    m = re.search(r"(20\d{2})[-_]?(\d{2})[-_]?(\d{2})", file_name)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    return ""


def _norm_needle(val: str) -> str:
    import re
    s = str(val or "").strip()
    if not s:
        return ""
    m = re.search(r"(?:kim|needle|#)\s*(\d+)", s, re.IGNORECASE)
    if m:
        return f"#{int(m.group(1))}"
    if s.isdigit():
        return f"#{int(s)}"
    return ""


def _norm_machine(val: str) -> str:
    import re
    s = str(val or "").strip()
    m = re.search(r"mc\s*#?\s*(\d+)", s, re.IGNORECASE)
    if m:
        return f"MC{int(m.group(1))}"
    return ""


def parse_checksheet_excel(
    file_bytes: bytes,
    spec_map: Dict[Tuple[str, str, str], Dict[str, Any]],
    custom_proc_map: Dict[str, str] = None,
    file_name: str = "",
    default_date: str = "",
) -> Dict[str, Any]:
    """
    Parse Multi-Model / Multi-Sheet PQC Checksheet Excel (e.g. PQC_ Data Bond All Model (time).xlsx).
    Finds `header_item_row` dynamically (Col B='Item', Col I='SPL'), resolves 4-tier merged headers
    (shift_row, time_row, stage_row, mc_row) from Col J+, and reads SPL samples VERTICALLY per Needle.
    """
    import re
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    proc_lookup = dict(DEFAULT_VI_PROCESS_MAP)
    if custom_proc_map:
        for k, v in custom_proc_map.items():
            if k and v:
                if "|||" in v:
                    it, pr = v.split("|||", 1)
                    proc_lookup[k.strip().lower()] = (it.strip(), pr.strip())
                else:
                    proc_lookup[k.strip().lower()] = ("", v.strip())

    spec_by_proc = {}
    for (m, it, pr), sp in spec_map.items():
        spec_by_proc[(m, pr.lower())] = sp
        spec_by_proc[("", pr.lower())] = sp

    fallback_date = _extract_date_from_filename(file_name) or _parse_any_date(default_date) or date.today().strftime("%Y-%m-%d")
    rows_out = []
    errors = []
    unmapped = set()
    ng_count = 0
    before_count = 0
    after_count = 0
    sheets_scanned = []

    for sname in wb.sheetnames:
        if sname.lower() in ("master", "summary", "ref", "master_specs_ref"):
            continue
        ws = wb[sname]

        # Build merged-cell lookup so horizontally & vertically merged cells resolve cleanly
        merged_map = {}
        for rng in ws.merged_cells.ranges:
            top_val = ws.cell(rng.min_row, rng.min_col).value
            for rr in range(rng.min_row, rng.max_row + 1):
                for cc in range(rng.min_col, rng.max_col + 1):
                    merged_map[(rr, cc)] = top_val

        def cell_val(r: int, c: int):
            if (r, c) in merged_map:
                return merged_map[(r, c)]
            return ws.cell(r, c).value

        # 1. Dynamically find header_item_row: Col B (2) has 'Item' and Col I (9) has 'SPL'
        header_item_row = None
        for r in range(1, min(35, ws.max_row + 1)):
            b_str = str(cell_val(r, 2) or "").strip().lower()
            i_str = str(cell_val(r, 9) or "").strip().lower()
            if b_str == "item" and "spl" in i_str:
                header_item_row = r
                break
        if not header_item_row:
            continue

        sheets_scanned.append(sname)
        model, line = _parse_sheet_model_line(sname)
        cur_date = fallback_date

        # Detect Model, Line, Date from rows above header_item_row
        for r in range(1, header_item_row):
            for c in range(1, min(20, ws.max_column + 1)):
                raw = cell_val(r, c)
                s_val = str(raw or "").strip()
                if not s_val:
                    continue
                sl = s_val.lower()
                if "model" in sl:
                    mm = re.search(r"model\s*[:\-]?\s*(SO[0-9A-Z]+)", s_val, re.IGNORECASE)
                    if mm:
                        model = mm.group(1).upper()
                if sl == "line" or sl == "line:":
                    lv = str(cell_val(r, c + 1) or "").strip()
                    if lv.isdigit():
                        line = f"Line {int(lv)}"
                    elif lv:
                        lm = re.search(r"(\d+)", lv)
                        if lm:
                            line = f"Line {int(lm.group(1))}"
                if sl.startswith("date"):
                    cand = cell_val(r, c + 1) if ":" in sl or sl == "date" else s_val.split(":", 1)[-1]
                    pd = _parse_any_date(cand) or _parse_any_date(s_val.split(":", 1)[-1])
                    if pd:
                        cur_date = pd

        # 2. Resolve 4-tier headers for columns >= 10 (Col J+)
        shift_row = max(1, header_item_row - 1)
        time_row = header_item_row
        stage_row = header_item_row + 1
        mc_row = header_item_row + 2

        col_combos = []
        last_shift = "Day"
        last_time = "Time 1"
        last_stage = "BEFORE"
        max_col = min(60, ws.max_column)

        for c in range(10, max_col + 1):
            sh_raw = str(cell_val(shift_row, c) or "").strip()
            tm_raw = str(cell_val(time_row, c) or "").strip()
            st_raw = str(cell_val(stage_row, c) or "").strip()
            mc_raw = str(cell_val(mc_row, c) or "").strip()

            if sh_raw:
                sh_low = sh_raw.lower()
                if "night" in sh_low:
                    last_shift = "Night"
                elif "day" in sh_low:
                    last_shift = "Day"
            if tm_raw:
                tm_low = tm_raw.lower()
                if "time 2" in tm_low or tm_low == "t2":
                    last_time = "Time 2"
                elif "time 1" in tm_low or tm_low == "t1":
                    last_time = "Time 1"
            if st_raw:
                st_low = st_raw.lower()
                if "sau" in st_low or "after" in st_low:
                    last_stage = "AFTER"
                elif "ban đầu" in st_low or "ban dau" in st_low or "before" in st_low:
                    last_stage = "BEFORE"

            mc_norm = _norm_machine(mc_raw)
            if mc_norm:
                col_combos.append({
                    "col": c,
                    "shift": last_shift,
                    "time_slot": last_time,
                    "data_stage": last_stage,
                    "machine": mc_norm,
                })

        if not col_combos:
            continue

        # 3. Scan data rows vertically from header_item_row + 3 downwards
        data_start_row = header_item_row + 3
        blocks = []  # list of {"proc_raw": str, "matched_sp": dict, "needles": {needle: [row_indices]}}
        cur_block = None
        cur_needle = ""

        for r in range(data_start_row, ws.max_row + 1):
            b_raw = str(cell_val(r, 2) or "").strip()
            h_raw = str(cell_val(r, 8) or "").strip()
            i_raw = str(cell_val(r, 9) or "").strip()
            b_low = b_raw.lower()
            i_low = i_raw.lower()

            # Stop/skip summary rows (Min, Max, Đánh giá)
            if any(sk in b_low for sk in ("min", "max", "avg", "đánh giá", "danh gia", "total")) or any(
                sk in i_low for sk in ("min", "max", "avg", "đánh giá", "danh gia")
            ):
                cur_needle = ""
                continue

            if not b_raw:
                continue

            # Start a new process block if Col B changed
            if not cur_block or cur_block["proc_raw"] != b_raw:
                matched_sp = None
                mapped = proc_lookup.get(b_low)
                if not mapped:
                    for k_map, v_map in proc_lookup.items():
                        if k_map in b_low:
                            mapped = v_map
                            break
                if mapped:
                    it_m, pr_m = mapped
                    matched_sp = spec_map.get((model, it_m, pr_m)) if it_m else spec_by_proc.get((model, pr_m.lower()))
                    if not matched_sp:
                        matched_sp = spec_by_proc.get(("", pr_m.lower()))
                else:
                    matched_sp = spec_by_proc.get((model, b_low)) or spec_by_proc.get(("", b_low))

                if not matched_sp:
                    unmapped.add(b_raw)
                    cur_block = {"proc_raw": b_raw, "matched_sp": None, "needles": {}}
                    cur_needle = ""
                    continue

                cur_block = {"proc_raw": b_raw, "matched_sp": matched_sp, "needles": {}}
                blocks.append(cur_block)
                cur_needle = ""

            if not cur_block or not cur_block["matched_sp"]:
                continue

            nd = _norm_needle(h_raw)
            if nd:
                cur_needle = nd
            if not cur_needle:
                # Fallback if SPL label is #1..#3 or #4..#6
                if i_raw in ("#1", "#2", "#3", "1", "2", "3"):
                    cur_needle = "#1"
                elif i_raw in ("#4", "#5", "#6", "4", "5", "6"):
                    cur_needle = "#2"
                else:
                    cur_needle = "#1"

            cur_block["needles"].setdefault(cur_needle, []).append(r)

        # 4. Extract vertical SPL samples for each (process, needle, col_combo)
        for blk in blocks:
            sp = blk["matched_sp"]
            if not sp:
                continue
            exp_cnt = int(sp.get("sample_count") or 3)
            for needle, r_list in blk["needles"].items():
                for combo in col_combos:
                    c = combo["col"]
                    nums = []
                    for rr in r_list:
                        v = ws.cell(rr, c).value
                        if v is None or str(v).strip() in ("", "-", "0"):
                            continue
                        try:
                            fv = float(v)
                            if fv != 0.0:
                                nums.append(fv)
                        except (ValueError, TypeError):
                            pass

                    if not nums:
                        continue

                    mc_eff = combo["machine"]
                    if sp["process"] == "Hook (X1)":
                        mc_eff = "MC1 (X1)"
                    elif sp["process"] == "Hook (X2)":
                        mc_eff = "MC1 (X2)"

                    st, det = evaluate_ok_ng(
                        nums,
                        sp["spec_type"],
                        sp["usl"],
                        sp["lsl"],
                        sp.get("ucl"),
                        sp.get("lcl"),
                        expected_sample_count=exp_cnt,
                    )
                    if st == "NG":
                        ng_count += 1
                    if combo["data_stage"] == "BEFORE":
                        before_count += 1
                    else:
                        after_count += 1

                    rows_out.append({
                        "sheet": sname,
                        "row_num": r_list[0],
                        "source_process": blk["proc_raw"],
                        "measure_date": cur_date,
                        "model": model,
                        "item": sp["item"],
                        "process": sp["process"],
                        "shift": combo["shift"],
                        "line": line,
                        "time_slot": combo["time_slot"],
                        "machine": mc_eff,
                        "needle": needle,
                        "data_stage": combo["data_stage"],
                        "samples": [str(x) for x in nums],
                        "spl_1": nums[0] if len(nums) > 0 else None,
                        "spl_2": nums[1] if len(nums) > 1 else None,
                        "spl_3": nums[2] if len(nums) > 2 else None,
                        "status": st,
                        "ng_details": det,
                    })

    return {
        "sheets_scanned": sheets_scanned,
        "rows": rows_out,
        "unmapped_processes": sorted(unmapped),
        "errors": errors,
        "ng_count": ng_count,
        "before_count": before_count,
        "after_count": after_count,
    }
