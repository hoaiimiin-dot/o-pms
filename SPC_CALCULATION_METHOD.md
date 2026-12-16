# O-PMS SPC Calculation Method (`O-PMS-SPC-v2.0`)

## Decimal Precision
All sample evaluations (`evaluate_ok_ng`), standard deviations, moving ranges, and capability indices use Python `decimal.Decimal`.

## Stream Separation & Sigma
- Streams are partitioned by `(model, item, process, line, machine, shift, unit, measure_method)` and ordered by `(measure_date, time_slot, measurement_sequence, id)`.
- **Within Sigma ($\sigma_{Within}$):** Pooled within-stream Individual-Moving Range $\overline{MR} / d_2$ ($d_2 = 1.128$). Points are **never** connected across different streams.
- **Overall StdDev ($s_{Overall}$):** Sample standard deviation across all samples in the scope.

## Capability & Stability
- **2-Sided (`USL` & `LSL`):** `Cp`, `Cpk = min(CPU, CPL)`, `Pp`, `Ppk = min(PPU, PPL)`.
- **1-Sided (`LSL-only`):** `CPL` and `PPL` only (`Cp = Pp = None`).
- **Stability (Nelson Rules 1–3):** Checks out-of-control points (`UCL/LCL`), 9 consecutive points on one side of `CL`, and 6 consecutive increasing/decreasing points. Unstable processes mark Capability as **`Provisional`** (never `Established`).
- **Edge Cases:** Empty data returns `No Data` (`ok_rate = None`), insufficient samples return `Insufficient Data`, and zero std dev returns `Zero Variation` (`cpk = None`).

## Box Plot (Tukey Hinges)
Uses **Tukey Hinges** for $Q_1, Q_2, Q_3$, $\text{IQR} = Q_3 - Q_1$, fences $[Q_1 - 1.5 \cdot \text{IQR}, Q_3 + 1.5 \cdot \text{IQR}]$, outliers outside fences, and whiskers at the furthest inliers.
