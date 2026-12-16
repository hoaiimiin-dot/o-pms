import io
import os
from typing import Dict, Any, List
from fpdf import FPDF


def _find_font_paths():
    """Find best Unicode TTF fonts for Vietnamese & Korean on Windows or Linux/Render."""
    base_dir = os.path.dirname(__file__)
    candidates_main = [
        os.path.join(base_dir, "static", "fonts", "NotoSans-Regular.ttf"),
        "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        r"C:\Windows\Fonts\arial.ttf",
    ]
    candidates_bold = [
        os.path.join(base_dir, "static", "fonts", "NotoSans-Bold.ttf"),
        "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        r"C:\Windows\Fonts\arialbd.ttf",
    ]
    candidates_kr = [
        os.path.join(base_dir, "static", "fonts", "NotoSansKR-Regular.ttf"),
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        r"C:\Windows\Fonts\malgun.ttf",
        r"C:\Windows\Fonts\NotoSansKR-VF.ttf",
    ]
    candidates_kr_bold = [
        os.path.join(base_dir, "static", "fonts", "NotoSansKR-Bold.ttf"),
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
        r"C:\Windows\Fonts\malgunbd.ttf",
    ]
    main_f = next((p for p in candidates_main if os.path.exists(p)), None)
    bold_f = next((p for p in candidates_bold if os.path.exists(p)), main_f)
    kr_f = next((p for p in candidates_kr if os.path.exists(p)), None)
    kr_bold_f = next((p for p in candidates_kr_bold if os.path.exists(p)), kr_f)
    return main_f, bold_f, kr_f, kr_bold_f


def generate_customer_report_pdf(
    report_meta: Dict[str, Any],
    snapshot: Dict[str, Any],
    lang: str = "vi",
) -> bytes:
    """
    Generate professional Customer PQC/SPC Report PDF with full Vietnamese & Korean Unicode support.
    """
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=14)
    pdf.add_page()

    main_f, bold_f, kr_f, kr_bold_f = _find_font_paths()
    font_family = "helvetica"
    if main_f:
        pdf.add_font("UniMain", "", main_f)
        if bold_f:
            pdf.add_font("UniMain", "B", bold_f)
        font_family = "UniMain"
    if kr_f:
        try:
            pdf.add_font("UniKR", "", kr_f)
            if kr_bold_f:
                pdf.add_font("UniKR", "B", kr_bold_f)
            pdf.set_fallback_fonts(["UniKR"])
        except Exception:
            pass

    # Header with Optrontec Logo
    logo_path = os.path.join(os.path.dirname(__file__), "static", "logo_optrontec.png")
    if os.path.exists(logo_path):
        pdf.image(logo_path, x=12, y=10, h=12)

    pdf.set_xy(55, 10)
    pdf.set_font(font_family, "B" if bold_f else "", 14)
    pdf.set_text_color(30, 41, 59)
    pdf.cell(0, 7, f"O-PMS — {report_meta.get('title', 'Customer PQC & SPC Report')}", new_x="LMARGIN", new_y="NEXT")

    pdf.set_x(55)
    pdf.set_font(font_family, "", 9)
    pdf.set_text_color(100, 116, 139)
    sub_line = (
        f"Code: {report_meta.get('report_code')} (v{report_meta.get('version_number', 1)})  |  "
        f"Model: {report_meta.get('model')}  |  Month: {report_meta.get('month')}  |  "
        f"Stage: {report_meta.get('data_stage')}  |  Status: {report_meta.get('status')}"
    )
    pdf.cell(0, 5, sub_line, new_x="LMARGIN", new_y="NEXT")
    pdf.ln(5)

    # Bilingual / Trilingual Audit Metadata Box
    pdf.set_fill_color(248, 250, 252)
    pdf.set_draw_color(226, 232, 240)
    pdf.set_font(font_family, "", 8.5)
    pdf.set_text_color(51, 65, 85)
    method_ver = snapshot.get("spc_method_version", "O-PMS-SPC-v2.0")
    rel_at = report_meta.get("released_at") or "DRAFT (Preview)"
    c_hash = (snapshot.get("content_hash_sha256") or "")[:16]
    pdf.cell(
        0, 7,
        f"Phương pháp / 방법: {method_ver}   |   Phát hành / 발행일: {rel_at}   |   Integrity Hash: {c_hash or '-'}",
        border=1, fill=True, new_x="LMARGIN", new_y="NEXT",
    )
    pdf.ln(4)

    # Summary KPIs
    kpi = snapshot.get("kpi", {})
    pdf.set_font(font_family, "B" if bold_f else "", 10)
    pdf.set_text_color(15, 23, 42)
    pdf.cell(0, 6, "1. Tổng quan Chất lượng / Quality Summary / 품질 요약", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font(font_family, "", 9)
    kpi_items = [
        ("Tổng lượt đo / 총 측정", str(kpi.get("total_records", 0))),
        ("Đạt OK % / 양품률", f"{kpi.get('ok_rate')}%" if kpi.get("ok_rate") is not None else "No Data"),
        ("NG (USL/LSL)", str(kpi.get("ng_count", 0))),
        ("Warning (UCL/LCL)", str(kpi.get("warning_count", 0))),
    ]
    col_w = 68
    for lbl, val in kpi_items:
        pdf.set_fill_color(255, 255, 255)
        pdf.cell(col_w, 8, f"{lbl}: {val}", border=1, fill=True)
    pdf.ln(11)

    # Process Capability & Stability Table
    pdf.set_font(font_family, "B" if bold_f else "", 10)
    pdf.cell(0, 6, "2. Năng lực Quy trình & Độ ổn định / Process Capability (I-MR) / 공정능력 분석", new_x="LMARGIN", new_y="NEXT")

    headers = ["Item", "Công đoạn / Process", "Total", "OK %", "NG", "Warn", "Cp", "Cpk", "Pp", "Ppk", "Stability / 안정성", "Capability"]
    widths = [26, 46, 15, 18, 13, 14, 15, 15, 15, 15, 36, 26]
    pdf.set_fill_color(31, 78, 120)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font(font_family, "B" if bold_f else "", 8)
    for h, w in zip(headers, widths):
        pdf.cell(w, 7, h, border=1, fill=True, align="C")
    pdf.ln()

    pdf.set_text_color(30, 41, 59)
    pdf.set_font(font_family, "", 8)
    for idx, p in enumerate(snapshot.get("processes", [])):
        if idx % 2 == 1:
            pdf.set_fill_color(248, 250, 252)
        else:
            pdf.set_fill_color(255, 255, 255)
        vals = [
            str(p.get("item", ""))[:14],
            str(p.get("process", ""))[:26],
            str(p.get("total_records", 0)),
            f"{p.get('ok_rate')}%" if p.get("ok_rate") is not None else "-",
            str(p.get("ng_count", 0)),
            str(p.get("warning_count", 0)),
            str(p.get("cp") if p.get("cp") is not None else "-"),
            str(p.get("cpk") if p.get("cpk") is not None else "-"),
            str(p.get("pp") if p.get("pp") is not None else "-"),
            str(p.get("ppk") if p.get("ppk") is not None else "-"),
            str(p.get("stability_status", "-")),
            str(p.get("capability_status", "-")),
        ]
        for v, w in zip(vals, widths):
            pdf.cell(w, 6.5, v, border=1, fill=True, align="C")
        pdf.ln()

    out = pdf.output()
    return bytes(out) if not isinstance(out, bytes) else out
