import json
import math
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import List, Optional, Dict, Any, Tuple, Union


def to_decimal(val: Any) -> Optional[Decimal]:
    if val is None or val == "":
        return None
    try:
        d = Decimal(str(val).strip())
        if not d.is_finite():
            return None
        return d
    except (InvalidOperation, ValueError):
        return None


def parse_decimal_samples(raw_samples: List[Any]) -> Tuple[List[Decimal], List[str]]:
    """
    Validate and convert 1..20 sample values to Python Decimal and exact string representations.
    Raises ValueError on invalid/non-finite values or out-of-range count.
    """
    if not raw_samples or not isinstance(raw_samples, list):
        raise ValueError("Danh sách mẫu đo không được trống.")
    dec_list: List[Decimal] = []
    str_list: List[str] = []
    for idx, v in enumerate(raw_samples, start=1):
        if v is None or str(v).strip() == "":
            raise ValueError(f"Mẫu SPL #{idx} bị trống.")
        d = to_decimal(v)
        if d is None:
            raise ValueError(f"Mẫu SPL #{idx} ('{v}') không phải số thập phân hợp lệ.")
        dec_list.append(d)
        str_list.append(str(v).strip() if isinstance(v, str) else format(d, "f"))
    if len(dec_list) < 1 or len(dec_list) > 20:
        raise ValueError(f"Số lượng mẫu ({len(dec_list)}) phải nằm trong khoảng 1..20.")
    return dec_list, str_list


def build_samples_json(str_list: List[str]) -> str:
    return json.dumps({"samples": str_list, "sample_count": len(str_list)}, ensure_ascii=False)


def _row_samples(r: Dict[str, Any], use_after: bool = False) -> List[Decimal]:
    json_col = "after_samples_json" if use_after else "samples_json"
    legacy_cols = ("after_spl_1", "after_spl_2", "after_spl_3") if use_after else ("spl_1", "spl_2", "spl_3")
    raw = r.get(json_col)
    if raw:
        try:
            obj = json.loads(raw) if isinstance(raw, str) else raw
            arr = obj.get("samples", []) if isinstance(obj, dict) else (obj if isinstance(obj, list) else [])
            out = [d for d in (to_decimal(x) for x in arr) if d is not None]
            if out:
                return out
        except Exception:
            pass
    return [d for d in (to_decimal(r.get(k)) for k in legacy_cols) if d is not None]


def evaluate_ok_ng(
    values: List[Any],
    spec_type: str,
    usl: Optional[Union[float, Decimal, str]],
    lsl: Union[float, Decimal, str],
    ucl: Optional[Union[float, Decimal, str]] = None,
    lcl: Optional[Union[float, Decimal, str]] = None,
    expected_sample_count: Optional[int] = None,
) -> Tuple[str, str]:
    """
    Evaluate sample values against Spec (USL/LSL), Control Limits (UCL/LCL), and expected sample_count.
    Returns (status: 'OK'|'WARNING'|'NG'|'INCOMPLETE', details: str)
    """
    d_usl = to_decimal(usl)
    d_lsl = to_decimal(lsl)
    d_ucl = to_decimal(ucl)
    d_lcl = to_decimal(lcl)

    ng_items = []
    warn_items = []
    valid_cnt = 0
    for idx, raw_v in enumerate(values, start=1):
        val = to_decimal(raw_v)
        if val is None:
            continue
        valid_cnt += 1
        if d_lsl is not None and val < d_lsl:
            ng_items.append(f"SPL#{idx}={val} < LSL({d_lsl})")
        elif spec_type == "2-sided" and d_usl is not None and val > d_usl:
            ng_items.append(f"SPL#{idx}={val} > USL({d_usl})")
        elif d_lcl is not None and val < d_lcl:
            warn_items.append(f"SPL#{idx}={val} < LCL({d_lcl})")
        elif spec_type == "2-sided" and d_ucl is not None and val > d_ucl:
            warn_items.append(f"SPL#{idx}={val} > UCL({d_ucl})")

    inc_msg = []
    if expected_sample_count is not None and valid_cnt < int(expected_sample_count):
        inc_msg.append(f"THIẾU MẪU (INCOMPLETE): {valid_cnt}/{int(expected_sample_count)} SPL")

    if ng_items:
        return "NG", "; ".join(ng_items + warn_items + inc_msg)
    if inc_msg:
        return "INCOMPLETE", "; ".join(inc_msg + warn_items)
    if warn_items:
        return "WARNING", "; ".join(warn_items)
    return "OK", ""


def calc_sample_stdev(vals: List[Union[float, Decimal]]) -> Optional[Decimal]:
    d_vals = [v if isinstance(v, Decimal) else to_decimal(v) for v in vals]
    d_vals = [v for v in d_vals if v is not None]
    n = len(d_vals)
    if n < 2:
        return None
    mean = sum(d_vals) / Decimal(n)
    var = sum((x - mean) ** 2 for x in d_vals) / Decimal(n - 1)
    return var.sqrt()


def calc_cpk_imr(
    vals: List[Union[float, Decimal]],
    spec_type: str,
    usl: Optional[Union[float, Decimal, str]],
    lsl: Union[float, Decimal, str],
) -> Optional[float]:
    """
    Calculate Cpk using Individual-Moving Range (I-MR) method with d2 = 1.128 using Decimal precision.
    """
    d_vals = [v if isinstance(v, Decimal) else to_decimal(v) for v in vals]
    d_vals = [v for v in d_vals if v is not None]
    n = len(d_vals)
    if spec_type == "2-sided" and n <= 5:
        return None
    if n < 2:
        return None

    d_usl = to_decimal(usl)
    d_lsl = to_decimal(lsl)
    if d_lsl is None:
        return None

    mean = sum(d_vals) / Decimal(n)
    mrs = [abs(d_vals[i] - d_vals[i - 1]) for i in range(1, n)]
    if not mrs:
        return None
    mr_bar = sum(mrs) / Decimal(len(mrs))
    sigma_mr = mr_bar / Decimal("1.128")
    if sigma_mr <= Decimal("1e-12"):
        return None

    cpl = (mean - d_lsl) / (Decimal("3.0") * sigma_mr)
    if spec_type == "2-sided" and d_usl is not None:
        cpu = (d_usl - mean) / (Decimal("3.0") * sigma_mr)
        res = min(cpu, cpl)
    else:
        res = cpl
    return float(res.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def _q4(d: Optional[Decimal]) -> Optional[float]:
    if d is None:
        return None
    return float(d.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


def compute_daily_and_monthly_stats(
    day_values: Dict[int, List[Union[float, Decimal]]],
    days_in_month: int,
    spec_type: str,
    usl: Optional[Union[float, Decimal]],
    lsl: Union[float, Decimal],
) -> Dict[str, Any]:
    """
    Given {day_int: [Decimal/float, ...]}, return daily stats & monthly summary using Decimal arithmetic.
    """
    daily = {}
    all_vals: List[Decimal] = []
    daily_cpks = []

    for d in range(1, days_in_month + 1):
        raw_vals = day_values.get(d, [])
        vals = [v if isinstance(v, Decimal) else to_decimal(v) for v in raw_vals]
        vals = [v for v in vals if v is not None]
        if vals:
            all_vals.extend(vals)
            d_min = _q4(min(vals))
            d_max = _q4(max(vals))
            d_mean = _q4(sum(vals) / Decimal(len(vals)))
            d_sd = calc_sample_stdev(vals)
            d_sd_r = _q4(d_sd)
            d_cpk = calc_cpk_imr(vals, spec_type, usl, lsl)
            if d_cpk is not None:
                daily_cpks.append(d_cpk)
            daily[d] = {
                "min": d_min,
                "max": d_max,
                "mean": d_mean,
                "stdev": d_sd_r,
                "cpk": d_cpk,
                "count": len(vals),
            }
        else:
            daily[d] = {"min": None, "max": None, "mean": None, "stdev": None, "cpk": None, "count": 0}

    m_min = _q4(min(all_vals)) if all_vals else None
    m_max = _q4(max(all_vals)) if all_vals else None
    m_mean = _q4(sum(all_vals) / Decimal(len(all_vals))) if all_vals else None
    m_sd = calc_sample_stdev(all_vals)
    m_sd_r = _q4(m_sd)
    # Monthly Cpk computed from all monthly values (NEVER average daily Cpks!)
    m_cpk = calc_cpk_imr(all_vals, spec_type, usl, lsl) if all_vals else None

    return {
        "monthly": {
            "min": m_min,
            "max": m_max,
            "mean": m_mean,
            "stdev": m_sd_r,
            "cpk": m_cpk,
            "count": len(all_vals),
        },
        "daily": daily,
    }


SPC_METHOD_VERSION = "O-PMS-SPC-v2.0 (I-MR d2=1.128, Tukey-Hinges BoxPlot, Nelson-1-2-3)"


def _median_dec(sorted_vals: List[Decimal]) -> Decimal:
    n = len(sorted_vals)
    mid = n // 2
    if n % 2 == 1:
        return sorted_vals[mid]
    return (sorted_vals[mid - 1] + sorted_vals[mid]) / Decimal("2")


def compute_boxplot(vals: List[Union[float, Decimal]]) -> Dict[str, Any]:
    """
    Compute Box Plot statistics using Tukey Hinges method (explicitly labeled on reports).
    - IQR = Q3 - Q1
    - Fences: [Q1 - 1.5*IQR, Q3 + 1.5*IQR]
    - Whiskers: min and max values inside the fences
    """
    d_vals = sorted([v if isinstance(v, Decimal) else to_decimal(v) for v in vals if to_decimal(v) is not None])
    n = len(d_vals)
    if n == 0:
        return {"method": "Tukey Hinges", "data_status": "No Data", "count": 0}
    if n == 1:
        v = _q4(d_vals[0])
        return {
            "method": "Tukey Hinges", "data_status": "OK", "count": 1,
            "q1": v, "median": v, "q3": v, "iqr": 0.0,
            "whisker_low": v, "whisker_high": v, "outliers": [],
        }

    median = _median_dec(d_vals)
    mid = n // 2
    if n % 2 == 1:
        lower = d_vals[: mid + 1]
        upper = d_vals[mid:]
    else:
        lower = d_vals[:mid]
        upper = d_vals[mid:]

    q1 = _median_dec(lower)
    q3 = _median_dec(upper)
    iqr = q3 - q1
    fence_low = q1 - Decimal("1.5") * iqr
    fence_high = q3 + Decimal("1.5") * iqr

    inliers = [v for v in d_vals if fence_low <= v <= fence_high]
    outliers = [_q4(v) for v in d_vals if v < fence_low or v > fence_high]
    w_low = _q4(min(inliers)) if inliers else _q4(q1)
    w_high = _q4(max(inliers)) if inliers else _q4(q3)

    return {
        "method": "Tukey Hinges",
        "data_status": "OK",
        "count": n,
        "q1": _q4(q1),
        "median": _q4(median),
        "q3": _q4(q3),
        "iqr": _q4(iqr),
        "fence_low": _q4(fence_low),
        "fence_high": _q4(fence_high),
        "whisker_low": w_low,
        "whisker_high": w_high,
        "outliers": outliers,
    }


def _q2(d: Optional[Decimal]) -> Optional[float]:
    if d is None:
        return None
    return float(d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def compute_spc_capability_and_stability(
    rows: List[Dict[str, Any]],
    spec: Dict[str, Any],
    unit: str = "",
    method: str = "",
) -> Dict[str, Any]:
    """
    Compute Process Stability (Nelson 1-2-3) & Process Capability (Cp, Cpk, Pp, Ppk)
    strictly separating streams: (model, item, process, line, machine, shift, unit, method).
    """
    if not rows:
        return {
            "method_version": SPC_METHOD_VERSION,
            "data_status": "No Data",
            "stability_status": "INSUFFICIENT_DATA",
            "capability_status": "Unavailable",
            "stability_violations": [],
            "total_records": 0,
            "total_samples": 0,
            "ok_rate": None,
            "warning_rate": None,
            "ng_rate": None,
            "mean": None, "stdev_overall": None, "sigma_within": None,
            "cp": None, "cpk": None, "pp": None, "ppk": None,
            "boxplot": compute_boxplot([]),
        }

    spec_type = spec.get("spec_type", "2-sided")
    d_usl = to_decimal(spec.get("usl"))
    d_lsl = to_decimal(spec.get("lsl"))
    d_ucl = to_decimal(spec.get("ucl"))
    d_lcl = to_decimal(spec.get("lcl"))
    d_cl = to_decimal(spec.get("cl") if spec.get("cl") is not None else spec.get("nominal_value"))

    # Group by independent stream & sort deterministically (equal timestamps ordered by sequence, id)
    streams: Dict[Tuple, List[Dict[str, Any]]] = {}
    for r in rows:
        sk = (
            r.get("model", ""), r.get("item", ""), r.get("process", ""),
            r.get("line", ""), r.get("machine", "") or "", r.get("shift", ""),
            unit or spec.get("unit", ""), method or spec.get("measure_machine", ""),
        )
        streams.setdefault(sk, []).append(r)

    all_vals: List[Decimal] = []
    pooled_mrs: List[Decimal] = []
    violations: List[str] = []

    ok_cnt, warn_cnt, ng_cnt = 0, 0, 0
    for r in rows:
        st = r.get("status", "OK")
        if st == "NG":
            ng_cnt += 1
        elif st == "WARNING":
            warn_cnt += 1
        else:
            ok_cnt += 1

    for sk, s_rows in streams.items():
        s_rows.sort(key=lambda x: (x.get("measure_date", ""), x.get("time_slot", ""), int(x.get("measurement_sequence") or 1), int(x.get("id") or 0)))
        s_vals: List[Decimal] = []
        row_means: List[Decimal] = []
        for r in s_rows:
            r_decs = _row_samples(r, use_after=False)
            if r_decs:
                s_vals.extend(r_decs)
                row_means.append(sum(r_decs) / Decimal(len(r_decs)))
        all_vals.extend(s_vals)
        if len(s_vals) >= 2:
            for i in range(1, len(s_vals)):
                pooled_mrs.append(abs(s_vals[i] - s_vals[i - 1]))

        # Nelson Rules on stream row_means
        stream_lbl = f"{sk[3]}/{sk[4] or '-'}/{sk[5]}"
        for m_val in row_means:
            if (d_lcl is not None and m_val < d_lcl) or (spec_type == "2-sided" and d_ucl is not None and m_val > d_ucl):
                violations.append(f"Nelson Rule 1 ({stream_lbl}): Mean {float(m_val):.4f} outside UCL/LCL")
                break
        if d_cl is not None and len(row_means) >= 9:
            above, below = 0, 0
            for m_val in row_means:
                if m_val > d_cl:
                    above += 1; below = 0
                elif m_val < d_cl:
                    below += 1; above = 0
                else:
                    above = below = 0
                if above >= 9 or below >= 9:
                    violations.append(f"Nelson Rule 2 ({stream_lbl}): >=9 consecutive points on one side of CL")
                    break
        if len(row_means) >= 6:
            inc, dec = 1, 1
            for i in range(1, len(row_means)):
                if row_means[i] > row_means[i - 1]:
                    inc += 1; dec = 1
                elif row_means[i] < row_means[i - 1]:
                    dec += 1; inc = 1
                else:
                    inc = dec = 1
                if inc >= 6 or dec >= 6:
                    violations.append(f"Nelson Rule 3 ({stream_lbl}): >=6 consecutive increasing/decreasing points")
                    break

    total_rec = len(rows)
    ok_rate = round((ok_cnt / total_rec) * 100, 2)
    warn_rate = round((warn_cnt / total_rec) * 100, 2)
    ng_rate = round(100.0 - ok_rate - warn_rate, 2) if total_rec > 0 else None

    n = len(all_vals)
    mean = sum(all_vals) / Decimal(n) if n > 0 else None
    sd_overall = calc_sample_stdev(all_vals) if n >= 2 else None
    sigma_within = (sum(pooled_mrs) / Decimal(len(pooled_mrs))) / Decimal("1.128") if pooled_mrs else None

    min_req = 6 if spec_type == "2-sided" else 2
    data_status = "OK"
    cp = cpk = pp = ppk = None

    if n < min_req:
        data_status = "Insufficient Data"
    elif (sd_overall is None or sd_overall <= Decimal("1e-12")) and (sigma_within is None or sigma_within <= Decimal("1e-12")):
        data_status = "Zero Variation"
    else:
        if sigma_within is not None and sigma_within > Decimal("1e-12") and d_lsl is not None:
            cpl = (mean - d_lsl) / (Decimal("3") * sigma_within)
            if spec_type == "2-sided" and d_usl is not None:
                cpu = (d_usl - mean) / (Decimal("3") * sigma_within)
                cp = _q2((d_usl - d_lsl) / (Decimal("6") * sigma_within))
                cpk = _q2(min(cpu, cpl))
            else:
                cpk = _q2(cpl)  # 1-sided LSL-only -> CPL
        if sd_overall is not None and sd_overall > Decimal("1e-12") and d_lsl is not None:
            ppl = (mean - d_lsl) / (Decimal("3") * sd_overall)
            if spec_type == "2-sided" and d_usl is not None:
                ppu = (d_usl - mean) / (Decimal("3") * sd_overall)
                pp = _q2((d_usl - d_lsl) / (Decimal("6") * sd_overall))
                ppk = _q2(min(ppu, ppl))
            else:
                ppk = _q2(ppl)  # 1-sided LSL-only -> PPL

    if n < min_req:
        stability_status = "INSUFFICIENT_DATA"
        cap_status = "Unavailable"
    elif violations:
        stability_status = "UNSTABLE"
        cap_status = "Provisional"
    else:
        stability_status = "STABLE"
        cap_status = "Established"

    return {
        "method_version": SPC_METHOD_VERSION,
        "data_status": data_status,
        "stability_status": stability_status,
        "capability_status": cap_status,
        "stability_violations": violations,
        "total_records": total_rec,
        "total_samples": n,
        "ok_rate": ok_rate,
        "warning_rate": warn_rate,
        "ng_rate": ng_rate,
        "mean": _q4(mean),
        "stdev_overall": _q4(sd_overall),
        "sigma_within": _q4(sigma_within),
        "cp": cp,
        "cpk": cpk,
        "pp": pp,
        "ppk": ppk,
        "boxplot": compute_boxplot(all_vals),
    }


def compare_before_after(
    before_stats: Dict[str, Any],
    after_stats: Dict[str, Any],
    before_period: str = "",
    after_period: str = "",
) -> Dict[str, Any]:
    """Compare Before vs After with Percentage Points vs Relative Reduction explicitly separated."""
    b_ng = before_stats.get("ng_rate")
    a_ng = after_stats.get("ng_rate")
    pp_diff = round(b_ng - a_ng, 2) if (b_ng is not None and a_ng is not None) else None
    rel_red = round(((b_ng - a_ng) / b_ng) * 100, 2) if (b_ng is not None and a_ng is not None and b_ng > 0) else None

    b_cpk = before_stats.get("cpk")
    a_cpk = after_stats.get("cpk")
    cpk_abs = round(a_cpk - b_cpk, 2) if (b_cpk is not None and a_cpk is not None) else None
    cpk_rel = round(((a_cpk - b_cpk) / b_cpk) * 100, 2) if (b_cpk is not None and a_cpk is not None and b_cpk > 0) else None

    return {
        "before_period": before_period,
        "after_period": after_period,
        "before": before_stats,
        "after": after_stats,
        "ng_rate_percentage_points_change": pp_diff,
        "ng_rate_relative_reduction_pct": rel_red,
        "cpk_absolute_improvement": cpk_abs,
        "cpk_relative_improvement_pct": cpk_rel,
    }


def compute_histogram(
    vals: List[Union[float, Decimal]],
    bins: int = 12,
) -> Dict[str, Any]:
    """Compute frequency histogram bins for a list of sample measurements using Decimal."""
    d_vals = [v if isinstance(v, Decimal) else to_decimal(v) for v in vals]
    d_vals = [v for v in d_vals if v is not None]
    if not d_vals:
        return {"labels": [], "counts": [], "edges": [], "mean": None, "stdev": None}
    vmin, vmax = min(d_vals), max(d_vals)
    mean = _q4(sum(d_vals) / Decimal(len(d_vals)))
    sd = calc_sample_stdev(d_vals)
    if vmax - vmin < Decimal("1e-9"):
        return {"labels": [f"{float(vmin):.3f}"], "counts": [len(d_vals)], "edges": [float(vmin), float(vmax)], "mean": mean, "stdev": _q4(sd) if sd else 0.0}
    step = (vmax - vmin) / Decimal(bins)
    counts = [0] * bins
    for v in d_vals:
        idx = int((v - vmin) / step)
        if idx >= bins:
            idx = bins - 1
        counts[idx] += 1
    edges = [_q4(vmin + Decimal(i) * step) for i in range(bins + 1)]
    labels = [f"{(edges[i] + edges[i + 1]) / 2:.3f}" for i in range(bins)]
    return {"labels": labels, "counts": counts, "edges": edges, "mean": mean, "stdev": _q4(sd)}


def _detect_trend_run(daily_means: List[float], cl: Optional[float]) -> Tuple[bool, bool]:
    """Return (has_trend_6, has_shift_7_same_side_cl)."""
    has_trend = False
    if len(daily_means) >= 6:
        inc, dec = 1, 1
        for i in range(1, len(daily_means)):
            if daily_means[i] > daily_means[i - 1]:
                inc += 1
                dec = 1
            elif daily_means[i] < daily_means[i - 1]:
                dec += 1
                inc = 1
            else:
                inc = dec = 1
            if inc >= 6 or dec >= 6:
                has_trend = True
                break
    has_shift = False
    if cl is not None and len(daily_means) >= 7:
        above, below = 0, 0
        for m in daily_means:
            if m > cl:
                above += 1
                below = 0
            elif m < cl:
                below += 1
                above = 0
            else:
                above = below = 0
            if above >= 7 or below >= 7:
                has_shift = True
                break
    return has_trend, has_shift


def generate_spc_insights(
    process_comparison: List[Dict[str, Any]],
    selected_rows: List[Dict[str, Any]],
    selected_spec: Optional[Dict[str, Any]],
    lang: str = "vi",
) -> List[Dict[str, str]]:
    """Generate automated SPC / PQC expert insights in VI, EN, or KO."""
    insights: List[Dict[str, str]] = []
    lang = lang if lang in ("vi", "en", "ko") else "vi"

    def msg(vi_t: str, en_t: str, ko_t: str) -> str:
        return vi_t if lang == "vi" else (en_t if lang == "en" else ko_t)

    # 1. Cpk capability checks across processes
    weak_procs = [p for p in process_comparison if p["cpk"] is not None and p["cpk"] < 1.33]
    watch_procs = [p for p in process_comparison if p["cpk"] is not None and 1.33 <= p["cpk"] < 1.67]
    for p in weak_procs[:3]:
        insights.append({
            "level": "danger",
            "text": msg(
                f"Công đoạn {p['process']} ({p['item']}) có Cpk = {p['cpk']} (< 1.33): Năng lực quy trình chưa đạt chuẩn, cần kiểm tra thiết bị và thông số ngay.",
                f"Process {p['process']} ({p['item']}) has Cpk = {p['cpk']} (< 1.33): Process capability is below target; immediate equipment/parameter review required.",
                f"공정 {p['process']} ({p['item']}) Cpk = {p['cpk']} (< 1.33): 공정능력이 기준 미달입니다. 설비 및 공정 조건 점검이 필요합니다.",
            ),
        })
    if not weak_procs and watch_procs:
        names = ", ".join(f"{p['process']} ({p['cpk']})" for p in watch_procs[:3])
        insights.append({
            "level": "warning",
            "text": msg(
                f"Các công đoạn có Cpk ở mức theo dõi (1.33–1.67): {names}. Nên duy trì kiểm soát chặt theo UCL/LCL.",
                f"Processes on watch (Cpk 1.33–1.67): {names}. Maintain tight UCL/LCL monitoring.",
                f"관찰 필요 공정 (Cpk 1.33–1.67): {names}. UCL/LCL 기준의 집중 관리가 필요합니다.",
            ),
        })

    # 2. Detailed analysis on selected process (off-center, trend/run rule, worst Line/MC)
    if selected_spec and selected_rows:
        vals = [v for r in selected_rows for v in _row_samples(r)]
        if vals:
            mean = sum(vals) / Decimal(len(vals))
            usl, lsl = to_decimal(selected_spec.get("usl")), to_decimal(selected_spec.get("lsl"))
            cl = to_decimal(selected_spec.get("cl") or selected_spec.get("nominal_value"))
            if selected_spec["spec_type"] == "2-sided" and usl is not None and lsl is not None:
                center = cl if cl is not None else (usl + lsl) / Decimal("2.0")
                half_tol = (usl - lsl) / Decimal("2.0")
                if half_tol > 0:
                    offset_pct = float(((mean - center) / half_tol) * Decimal("100.0"))
                    if abs(offset_pct) >= 25.0:
                        side = "USL" if offset_pct > 0 else "LSL"
                        insights.append({
                            "level": "warning",
                            "text": msg(
                                f"{selected_spec['process']} ({selected_spec['item']}): Giá trị trung bình X̄ = {mean:.4f} đang lệch {abs(offset_pct):.1f}% về phía {side}. Cần hiệu chỉnh tâm quy trình.",
                                f"{selected_spec['process']} ({selected_spec['item']}): Process mean X̄ = {mean:.4f} is shifted {abs(offset_pct):.1f}% toward {side}. Centering adjustment recommended.",
                                f"{selected_spec['process']} ({selected_spec['item']}): 평균값 X̄ = {mean:.4f}가 {side} 방향으로 {abs(offset_pct):.1f}% 치우쳐 있습니다. 중심 조정이 필요합니다.",
                            ),
                        })

        # Daily trend / shift rule
        by_day: Dict[str, List[float]] = {}
        for r in selected_rows:
            r_vals = _row_samples(r)
            if r_vals:
                by_day.setdefault(r["measure_date"], []).extend(r_vals)
        daily_means = [float(sum(by_day[d]) / Decimal(len(by_day[d]))) for d in sorted(by_day.keys())]
        has_trend, has_shift = _detect_trend_run(daily_means, selected_spec.get("cl"))
        if has_trend:
            insights.append({
                "level": "warning",
                "text": msg(
                    f"Quy tắc SPC Run/Trend: {selected_spec['process']} xuất hiện chuỗi ≥ 6 ngày tăng/giảm liên tục — dấu hiệu trôi thông số hoặc mài mòn kim/đầu bơm.",
                    f"SPC Trend Rule: {selected_spec['process']} shows ≥ 6 consecutive increasing/decreasing days — possible parameter drift or nozzle wear.",
                    f"SPC 추세 규칙: {selected_spec['process']}에서 6일 이상 연속 상승/하강 추세가 감지되었습니다. 조건 변동 또는 노즐 마모를 점검하세요.",
                ),
            })
        if has_shift:
            insights.append({
                "level": "warning",
                "text": msg(
                    f"Quy tắc SPC Shift: {selected_spec['process']} có ≥ 7 ngày liên tiếp nằm cùng một phía so với đường tâm CL.",
                    f"SPC Shift Rule: {selected_spec['process']} has ≥ 7 consecutive days on one side of CL.",
                    f"SPC 시프트 규칙: {selected_spec['process']}에서 7일 이상 연속으로 중심선(CL) 한쪽에만 분포하고 있습니다.",
                ),
            })

        # Worst Line / Machine variation
        by_lm: Dict[str, List[float]] = {}
        bad_lm: Dict[str, int] = {}
        for r in selected_rows:
            lm = f"{r['line']}" + (f" / {r['machine']}" if r.get("machine") else "")
            if r["status"] in ("NG", "WARNING"):
                bad_lm[lm] = bad_lm.get(lm, 0) + 1
            r_vals = _row_samples(r)
            if r_vals:
                by_lm.setdefault(lm, []).extend(r_vals)

        if bad_lm:
            worst_lm, cnt = max(bad_lm.items(), key=lambda x: x[1])
            insights.append({
                "level": "danger",
                "text": msg(
                    f"Điểm nóng thiết bị: {worst_lm} có nhiều điểm NG/Cảnh báo nhất ({cnt} lần) tại {selected_spec['process']}.",
                    f"Equipment Hotspot: {worst_lm} recorded the highest NG/Warning count ({cnt}) in {selected_spec['process']}.",
                    f"설비 집중 관리: {selected_spec['process']}에서 {worst_lm}의 NG/경고 발생이 가장 많습니다 ({cnt}건).",
                ),
            })
        elif by_lm:
            stdevs = []
            for lm, lvals in by_lm.items():
                sd = calc_sample_stdev(lvals)
                if sd is not None:
                    stdevs.append((lm, sd))
            if stdevs:
                worst_lm, max_sd = max(stdevs, key=lambda x: x[1])
                insights.append({
                    "level": "info",
                    "text": msg(
                        f"Biến động cao nhất trong {selected_spec['process']}: {worst_lm} (σ = {max_sd:.4f}), nhưng vẫn nằm trong giới hạn kiểm soát.",
                        f"Highest variation in {selected_spec['process']}: {worst_lm} (σ = {max_sd:.4f}), still within control limits.",
                        f"{selected_spec['process']} 내 최대 산포: {worst_lm} (σ = {max_sd:.4f})이나 관리 한계 내에 있습니다.",
                    ),
                })

    if not insights:
        insights.append({
            "level": "ok",
            "text": msg(
                "Quy trình ổn định: Tất cả công đoạn đều đạt Cpk tốt, không phát hiện dấu hiệu lệch tâm hay xu hướng bất thường theo quy tắc SPC.",
                "Process stable: All processes show healthy Cpk with no off-center shift or SPC trend rule violations.",
                "공정 안정: 모든 공정의 Cpk가 양호하며 SPC 이상 추세나 치우침이 감지되지 않았습니다.",
            ),
        })

    return insights
