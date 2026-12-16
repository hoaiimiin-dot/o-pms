import json
import math
from typing import List, Optional, Dict, Any, Tuple


def _row_samples(r: Dict[str, Any]) -> List[float]:
    raw = r.get("samples_json")
    if raw:
        try:
            arr = json.loads(raw) if isinstance(raw, str) else raw
            if isinstance(arr, list):
                return [float(x) for x in arr if x is not None]
        except Exception:
            pass
    return [float(r[k]) for k in ("spl_1", "spl_2", "spl_3") if r.get(k) is not None]


def evaluate_ok_ng(
    values: List[Optional[float]],
    spec_type: str,
    usl: Optional[float],
    lsl: float,
    ucl: Optional[float] = None,
    lcl: Optional[float] = None,
) -> Tuple[str, str]:
    """
    Evaluate sample values against Spec (USL/LSL) and Control Limits (UCL/LCL).
    Returns (status: 'OK'|'WARNING'|'NG', details: str)
    """
    ng_items = []
    warn_items = []
    for idx, val in enumerate(values, start=1):
        if val is None:
            continue
        if val < lsl:
            ng_items.append(f"SPL#{idx}={val} < LSL({lsl})")
        elif spec_type == "2-sided" and usl is not None and val > usl:
            ng_items.append(f"SPL#{idx}={val} > USL({usl})")
        elif lcl is not None and val < lcl:
            warn_items.append(f"SPL#{idx}={val} < LCL({lcl})")
        elif spec_type == "2-sided" and ucl is not None and val > ucl:
            warn_items.append(f"SPL#{idx}={val} > UCL({ucl})")

    if ng_items:
        all_msg = ng_items + warn_items
        return "NG", "; ".join(all_msg)
    if warn_items:
        return "WARNING", "; ".join(warn_items)
    return "OK", ""


def calc_sample_stdev(vals: List[float]) -> Optional[float]:
    n = len(vals)
    if n < 2:
        return None
    mean = sum(vals) / n
    var = sum((x - mean) ** 2 for x in vals) / (n - 1)
    return math.sqrt(var)


def calc_cpk_imr(
    vals: List[float],
    spec_type: str,
    usl: Optional[float],
    lsl: float,
) -> Optional[float]:
    """
    Calculate Cpk using Individual-Moving Range (I-MR) method with d2 = 1.128,
    matching the PQC Excel monitoring sheets.
    - 2-sided: requires n > 5 (as in Bond Auto formula), min((USL-mean)/(3*sigma_mr), (mean-LSL)/(3*sigma_mr))
    - 1-sided: requires n >= 2 (or n > 5; using n >= 2 with sigma_mr > 0), (mean-LSL)/(3*sigma_mr)
    """
    n = len(vals)
    if spec_type == "2-sided" and n <= 5:
        return None
    if n < 2:
        return None

    mean = sum(vals) / n
    mrs = [abs(vals[i] - vals[i - 1]) for i in range(1, n)]
    if not mrs:
        return None
    mr_bar = sum(mrs) / len(mrs)
    sigma_mr = mr_bar / 1.128
    if sigma_mr <= 1e-12:
        return None

    cpl = (mean - lsl) / (3.0 * sigma_mr)
    if spec_type == "2-sided" and usl is not None:
        cpu = (usl - mean) / (3.0 * sigma_mr)
        return round(min(cpu, cpl), 2)
    return round(cpl, 2)


def compute_daily_and_monthly_stats(
    day_values: Dict[int, List[float]],
    days_in_month: int,
    spec_type: str,
    usl: Optional[float],
    lsl: float,
) -> Dict[str, Any]:
    """
    Given {day_int: [float, ...]}, return daily stats & monthly summary.
    """
    daily = {}
    all_vals = []
    daily_cpks = []

    for d in range(1, days_in_month + 1):
        vals = day_values.get(d, [])
        if vals:
            all_vals.extend(vals)
            d_min = round(min(vals), 4)
            d_max = round(max(vals), 4)
            d_mean = round(sum(vals) / len(vals), 4)
            d_sd = calc_sample_stdev(vals)
            d_sd_r = round(d_sd, 4) if d_sd is not None else None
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

    m_min = round(min(all_vals), 4) if all_vals else None
    m_max = round(max(all_vals), 4) if all_vals else None
    m_mean = round(sum(all_vals) / len(all_vals), 4) if all_vals else None
    m_sd = calc_sample_stdev(all_vals)
    m_sd_r = round(m_sd, 4) if m_sd is not None else None
    m_cpk = round(sum(daily_cpks) / len(daily_cpks), 2) if daily_cpks else None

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


def compute_histogram(
    vals: List[float],
    bins: int = 12,
) -> Dict[str, Any]:
    """Compute frequency histogram bins for a list of sample measurements."""
    if not vals:
        return {"labels": [], "counts": [], "edges": [], "mean": None, "stdev": None}
    vmin, vmax = min(vals), max(vals)
    mean = round(sum(vals) / len(vals), 4)
    sd = calc_sample_stdev(vals)
    if vmax - vmin < 1e-9:
        return {"labels": [f"{vmin:.3f}"], "counts": [len(vals)], "edges": [vmin, vmax], "mean": mean, "stdev": round(sd, 4) if sd else 0.0}
    step = (vmax - vmin) / bins
    counts = [0] * bins
    for v in vals:
        idx = int((v - vmin) / step)
        if idx >= bins:
            idx = bins - 1
        counts[idx] += 1
    edges = [round(vmin + i * step, 4) for i in range(bins + 1)]
    labels = [f"{(edges[i] + edges[i + 1]) / 2:.3f}" for i in range(bins)]
    return {"labels": labels, "counts": counts, "edges": edges, "mean": mean, "stdev": round(sd, 4) if sd else None}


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
            mean = sum(vals) / len(vals)
            usl, lsl = selected_spec.get("usl"), selected_spec.get("lsl")
            cl = selected_spec.get("cl")
            if selected_spec["spec_type"] == "2-sided" and usl is not None and lsl is not None:
                center = cl if cl is not None else (usl + lsl) / 2.0
                half_tol = (usl - lsl) / 2.0
                if half_tol > 0:
                    offset_pct = ((mean - center) / half_tol) * 100.0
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
        daily_means = [sum(by_day[d]) / len(by_day[d]) for d in sorted(by_day.keys())]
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
