import math
from typing import List, Optional, Dict, Any, Tuple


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
