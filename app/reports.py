import io
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import docx
from docx.shared import Pt
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from app.calculations import compute_remaining_value, get_dashboard_summary
from app.config import (
    ACCOUNTANT_NAME,
    DEPUTY_DIRECTOR_TITLE,
    GOVERNING_BODY,
    ORGANIZATION_NAME,
    PERSON_IN_CHARGE,
    QUOC_HIEU,
    TIEU_NGU,
)

REPORT_TITLES = {
    "toan_tram": "DANH SÁCH TRANG THIẾT BỊ Y TẾ VÀ TÀI SẢN TOÀN TRẠM",
    "theo_diem_tram": "DANH SÁCH TRANG THIẾT BỊ THEO ĐIỂM TRẠM",
    "tang_giam": "BÁO CÁO TĂNG GIẢM TÀI SẢN",
    "kiem_ke": "BÁO CÁO KIỂM KÊ TRANG THIẾT BỊ VÀ TÀI SẢN",
    "tinh_trang": "BÁO CÁO TÌNH TRẠNG TRANG THIẾT BỊ",
    "sua_chua_bao_duong": "BÁO CÁO SỬA CHỮA, BẢO DƯỠNG THIẾT BỊ",
    "cho_thanh_ly": "DANH SÁCH THIẾT BỊ CHỜ THANH LÝ",
    "da_thanh_ly": "DANH SÁCH THIẾT BỊ ĐÃ THANH LÝ",
    "tong_hop_nguyen_gia": "BÁO CÁO TỔNG HỢP NGUYÊN GIÁ TÀI SẢN",
}

_FONT_REGISTERED = False


def _ensure_pdf_fonts() -> tuple[str, str]:
    global _FONT_REGISTERED
    regular_name = "Helvetica"
    bold_name = "Helvetica-Bold"
    arial_reg = Path(r"C:\Windows\Fonts\arial.ttf")
    arial_bold = Path(r"C:\Windows\Fonts\arialbd.ttf")
    if arial_reg.exists() and arial_bold.exists():
        if not _FONT_REGISTERED:
            pdfmetrics.registerFont(TTFont("VN_Arial", str(arial_reg)))
            pdfmetrics.registerFont(TTFont("VN_Arial_Bold", str(arial_bold)))
            _FONT_REGISTERED = True
        return "VN_Arial", "VN_Arial_Bold"
    return regular_name, bold_name


def _fmt_money(val: Any) -> str:
    if val is None:
        return "Chưa có dữ liệu"
    try:
        return f"{float(val):,.0f}".replace(",", ".")
    except Exception:
        return str(val)


def _format_place_date(doc_date: str = "", fiscal_year: int = 2026) -> str:
    s = (doc_date or "").strip()
    if s:
        for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
            try:
                dt = datetime.strptime(s, fmt)
                return f"Lang Biang – Đà Lạt, ngày {dt.day:02d} tháng {dt.month:02d} năm {dt.year}"
            except ValueError:
                pass
    now = datetime.now()
    return f"Lang Biang – Đà Lạt, ngày {now.day:02d} tháng {now.month:02d} năm {fiscal_year}"


def build_report_data(
    conn: sqlite3.Connection,
    report_type: str,
    diem_tram_id: Optional[int] = None,
    tinh_trang: Optional[str] = None,
    fiscal_year: int = 2026,
    doc_date: str = "",
) -> dict[str, Any]:
    title = REPORT_TITLES.get(report_type, "BÁO CÁO TÀI SẢN")
    subtitle = f"{GOVERNING_BODY} | {ORGANIZATION_NAME} | Năm {fiscal_year} | Phụ trách: {PERSON_IN_CHARGE}"
    if diem_tram_id is not None:
        st = conn.execute("SELECT ten_diem_tram FROM diem_tram WHERE id = ?", (diem_tram_id,)).fetchone()
        if st:
            subtitle = f"{GOVERNING_BODY} | {ORGANIZATION_NAME} — {st['ten_diem_tram']} | Năm {fiscal_year} | Phụ trách: {PERSON_IN_CHARGE}"

    columns: list[str] = []
    rows: list[list[str]] = []
    summary_lines: list[str] = []

    if report_type in ("toan_tram", "theo_diem_tram", "kiem_ke", "tinh_trang"):
        where = ["tb.fiscal_year = ?"]
        params: list[Any] = [fiscal_year]
        if diem_tram_id is not None:
            where.append("tb.diem_tram_id = ?")
            params.append(diem_tram_id)
        if tinh_trang:
            where.append("tb.tinh_trang = ?")
            params.append(tinh_trang)
        where_sql = ("WHERE " + " AND ".join(where)) if where else ""
        data = conn.execute(
            f"""
            SELECT tb.*, dt.ten_diem_tram
            FROM thiet_bi tb
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            {where_sql}
            ORDER BY dt.id ASC, tb.ma_tai_san ASC
            """,
            params,
        ).fetchall()

        columns = [
            "STT", "Mã TS", "Tên thiết bị", "Nhóm", "Model / Serial",
            "Điểm trạm", "ĐVT", "SL", "Đơn giá (đ)", "Nguyên giá (đ)",
            "Giá trị còn lại", "Tình trạng",
        ]
        total_qty = 0.0
        total_val = 0.0
        for idx, r in enumerate(data, start=1):
            item = dict(r)
            dep = compute_remaining_value(item)
            rem_str = _fmt_money(dep["gia_tri_con_lai"]) if dep["co_du_lieu_khau_hao"] else "Chưa có căn cứ"
            qty = float(item["so_luong"] or 0)
            val = float(item["thanh_tien"] or 0)
            total_qty += qty
            total_val += val
            ms = " / ".join(x for x in [item["model"], item["so_serial"]] if x)
            rows.append([
                str(idx),
                item["ma_tai_san"],
                item["ten_thiet_bi"],
                item["nhom_thiet_bi"],
                ms or "-",
                item["ten_diem_tram"],
                item["don_vi_tinh"],
                f"{qty:g}",
                _fmt_money(item["don_gia"]),
                _fmt_money(val),
                rem_str,
                item["tinh_trang"],
            ])
        summary_lines = [
            f"Tổng số đầu mục: {len(data)}",
            f"Tổng số lượng: {total_qty:g}",
            f"Tổng nguyên giá: {_fmt_money(total_val)} VNĐ",
        ]

    elif report_type == "tang_giam":
        where_parts = ["tb.fiscal_year = ?"]
        params = [fiscal_year]
        if diem_tram_id is not None:
            where_parts.append("tb.diem_tram_id = ?")
            params.append(diem_tram_id)
        where_sql = "WHERE " + " AND ".join(where_parts)
        data = conn.execute(
            f"""
            SELECT tb.*, dt.ten_diem_tram
            FROM thiet_bi tb
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            {where_sql}
            ORDER BY tb.ngay_tiep_nhan DESC, tb.id DESC
            """,
            params,
        ).fetchall()
        columns = [
            "STT", "Mã TS", "Tên thiết bị", "Điểm trạm", "Ngày tiếp nhận",
            "Biến động", "SL", "Nguyên giá (đ)", "Số chứng từ", "Tình trạng",
        ]
        tang_val = 0.0
        giam_val = 0.0
        for idx, r in enumerate(data, start=1):
            val = float(r["thanh_tien"] or 0)
            is_disposed = r["tinh_trang"] == "Đã thanh lý"
            if is_disposed:
                giam_val += val
                bien_dong = "Giảm (Đã thanh lý)"
            else:
                tang_val += val
                bien_dong = "Tăng / Hiện có"
            rows.append([
                str(idx),
                r["ma_tai_san"],
                r["ten_thiet_bi"],
                r["ten_diem_tram"],
                r["ngay_tiep_nhan"] or (str(r["nam_su_dung"] or "-")),
                bien_dong,
                f"{float(r['so_luong'] or 0):g}",
                _fmt_money(val),
                r["so_chung_tu"] or "-",
                r["tinh_trang"],
            ])
        summary_lines = [
            f"Tổng giá trị tăng/hiện có: {_fmt_money(tang_val)} VNĐ",
            f"Tổng giá trị giảm (đã thanh lý): {_fmt_money(giam_val)} VNĐ",
        ]

    elif report_type == "sua_chua_bao_duong":
        where_parts = ["tb.fiscal_year = ?"]
        params = [fiscal_year]
        if diem_tram_id is not None:
            where_parts.append("tb.diem_tram_id = ?")
            params.append(diem_tram_id)
        where_sql = "WHERE " + " AND ".join(where_parts)
        data = conn.execute(
            f"""
            SELECT bt.*, tb.ma_tai_san, tb.ten_thiet_bi, dt.ten_diem_tram
            FROM bao_tri bt
            JOIN thiet_bi tb ON tb.id = bt.thiet_bi_id
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            {where_sql}
            ORDER BY bt.ngay_bao_tri DESC, bt.id DESC
            """,
            params,
        ).fetchall()
        columns = [
            "STT", "Mã TS", "Tên thiết bị", "Điểm trạm", "Ngày bảo trì",
            "Nội dung sửa chữa", "Đơn vị sửa chữa", "Người thực hiện",
            "Chi phí (đ)", "Lịch bảo dưỡng tiếp theo",
        ]
        total_cost = 0.0
        for idx, r in enumerate(data, start=1):
            cost = float(r["chi_phi"] or 0)
            total_cost += cost
            rows.append([
                str(idx),
                r["ma_tai_san"],
                r["ten_thiet_bi"],
                r["ten_diem_tram"],
                r["ngay_bao_tri"],
                r["noi_dung_sua_chua"],
                r["don_vi_sua_chua"] or "-",
                r["nguoi_thuc_hien"] or "-",
                _fmt_money(cost),
                r["lich_bao_duong_tiep_theo"] or "-",
            ])
        summary_lines = [
            f"Tổng số lượt bảo trì/sửa chữa: {len(data)}",
            f"Tổng chi phí sửa chữa: {_fmt_money(total_cost)} VNĐ",
        ]

    elif report_type in ("cho_thanh_ly", "da_thanh_ly"):
        target_status = "Chờ thanh lý" if report_type == "cho_thanh_ly" else "Đã thanh lý"
        where = ["tb.fiscal_year = ?", "(tl.trang_thai_ho_so = ? OR tb.tinh_trang = ?)"]
        params = [fiscal_year, target_status, target_status]
        if diem_tram_id is not None:
            where.append("tb.diem_tram_id = ?")
            params.append(diem_tram_id)
        data = conn.execute(
            f"""
            SELECT tb.ma_tai_san, tb.ten_thiet_bi, tb.nam_su_dung, tb.thanh_tien, tb.tinh_trang,
                   dt.ten_diem_tram,
                   tl.ly_do_thanh_ly, tl.tinh_trang_thuc_te, tl.de_xuat_thanh_ly,
                   tl.ngay_lap_de_xuat, tl.ngay_phe_duyet, tl.so_quyet_dinh, tl.ngay_thanh_ly
            FROM thiet_bi tb
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            LEFT JOIN thanh_ly tl ON tl.thiet_bi_id = tb.id
            WHERE {' AND '.join(where)}
            ORDER BY tb.ma_tai_san ASC
            """,
            params,
        ).fetchall()
        columns = [
            "STT", "Mã TS", "Tên thiết bị", "Điểm trạm", "Năm SD",
            "Nguyên giá (đ)", "Lý do thanh lý", "Đề xuất",
            "Ngày đề xuất", "Số QĐ thanh lý", "Ngày thanh lý",
        ]
        total_ng = 0.0
        for idx, r in enumerate(data, start=1):
            ng = float(r["thanh_tien"] or 0)
            total_ng += ng
            rows.append([
                str(idx),
                r["ma_tai_san"],
                r["ten_thiet_bi"],
                r["ten_diem_tram"],
                str(r["nam_su_dung"] or "-"),
                _fmt_money(ng),
                r["ly_do_thanh_ly"] or "-",
                r["de_xuat_thanh_ly"] or "-",
                r["ngay_lap_de_xuat"] or "-",
                r["so_quyet_dinh"] or "-",
                r["ngay_thanh_ly"] or "-",
            ])
        summary_lines = [
            f"Tổng số thiết bị ({target_status}): {len(data)}",
            f"Tổng nguyên giá: {_fmt_money(total_ng)} VNĐ",
        ]

    elif report_type == "tong_hop_nguyen_gia":
        summary = get_dashboard_summary(conn, diem_tram_id=diem_tram_id, fiscal_year=fiscal_year)
        columns = [
            "STT", "Phân loại / Điểm trạm", "Số đầu mục", "Tổng số lượng",
            "Tổng nguyên giá (đ)", "Đang sử dụng (SL)", "Hư hỏng (SL)",
            "Chờ thanh lý (SL)", "Đã thanh lý (SL)",
        ]
        for idx, st in enumerate(summary["theo_diem_tram"], start=1):
            rows.append([
                str(idx),
                f"[Điểm trạm] {st['ten_diem_tram']}",
                str(st["so_dau_muc"]),
                f"{st['tong_so_luong']:g}",
                _fmt_money(st["tong_nguyen_gia"]),
                f"{st['con_su_dung']:g}",
                f"{st['hu_hong']:g}",
                f"{st['cho_thanh_ly']:g}",
                f"{st['da_thanh_ly']:g}",
            ])
        offset = len(rows)
        for idx, grp in enumerate(summary["theo_nhom_tai_san"], start=offset + 1):
            rows.append([
                str(idx),
                f"[Nhóm] {grp['nhom_thiet_bi']}",
                str(grp["so_dau_muc"]),
                f"{grp['tong_so_luong']:g}",
                _fmt_money(grp["tong_nguyen_gia"]),
                "-", "-", "-", "-",
            ])
        tq = summary["tong_quan"]
        rem_text = (
            f"{_fmt_money(tq['tong_gia_tri_con_lai'])} VNĐ ({tq['so_thiet_bi_co_khau_hao']} thiết bị có dữ liệu)"
            if tq["tong_gia_tri_con_lai"] is not None
            else "Chưa có dữ liệu hao mòn/khấu hao"
        )
        summary_lines = [
            f"Tổng số đầu mục toàn phạm vi: {tq['so_dau_muc']}",
            f"Tổng số lượng: {tq['tong_so_luong']:g}",
            f"Tổng nguyên giá: {_fmt_money(tq['tong_nguyen_gia'])} VNĐ",
            f"Tổng giá trị còn lại: {rem_text}",
        ]

    place_date = _format_place_date(doc_date, fiscal_year)
    return {
        "report_type": report_type,
        "fiscal_year": fiscal_year,
        "place_date": place_date,
        "governing_body": GOVERNING_BODY,
        "org_name": ORGANIZATION_NAME,
        "quoc_hieu": QUOC_HIEU,
        "tieu_ngu": TIEU_NGU,
        "signatures": [
            {"role": "Quản lý tài sản", "name": PERSON_IN_CHARGE},
            {"role": "Kế toán", "name": ACCOUNTANT_NAME},
            {"role": DEPUTY_DIRECTOR_TITLE, "name": ""},
        ],
        "title": title,
        "subtitle": subtitle,
        "generated_at": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "columns": columns,
        "rows": rows,
        "summary_lines": summary_lines,
    }


def export_report_excel(report_data: dict[str, Any]) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bao_cao"

    ws.append([report_data["subtitle"]])
    ws.append([report_data["title"]])
    ws.append([f"{report_data.get('place_date', '')}  |  Ngày xuất báo cáo: {report_data['generated_at']}"])
    ws.append([])

    ws["A1"].font = Font(name="Arial", size=11, bold=True)
    ws["A2"].font = Font(name="Arial", size=13, bold=True, color="0F4C81")
    ws["A3"].font = Font(name="Arial", size=10, italic=True)

    headers = report_data["columns"]
    ws.append(headers)
    header_row = ws.max_row
    header_fill = PatternFill(start_color="0F4C81", end_color="0F4C81", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=header_row, column=col_idx)
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border

    for r in report_data["rows"]:
        ws.append(r)
        cur_row = ws.max_row
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=cur_row, column=col_idx)
            cell.font = Font(name="Arial", size=10)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    ws.append([])
    for line in report_data["summary_lines"]:
        ws.append([line])
        ws.cell(row=ws.max_row, column=1).font = Font(name="Arial", size=10, bold=True)

    for col in ws.columns:
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        max_len = 10
        for cell in col[4:]:
            val = str(cell.value or "")
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = min(max_len + 4, 38)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def export_report_pdf(report_data: dict[str, Any]) -> bytes:
    reg_font, bold_font = _ensure_pdf_fonts()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(A4),
        leftMargin=24,
        rightMargin=24,
        topMargin=24,
        bottomMargin=24,
    )
    styles = getSampleStyleSheet()
    style_org = ParagraphStyle("Org", parent=styles["Normal"], fontName=bold_font, fontSize=9.5, textColor=colors.HexColor("#1e293b"))
    style_center = ParagraphStyle("CenterVN", parent=styles["Normal"], fontName=bold_font, fontSize=9.5, alignment=1, textColor=colors.HexColor("#1e293b"))
    style_title = ParagraphStyle("TitleVN", parent=styles["Normal"], fontName=bold_font, fontSize=13, alignment=1, spaceAfter=4, textColor=colors.HexColor("#0f4c81"))
    style_sub = ParagraphStyle("SubVN", parent=styles["Normal"], fontName=reg_font, fontSize=9, alignment=1, spaceAfter=10, textColor=colors.HexColor("#475569"))
    style_cell = ParagraphStyle("CellVN", parent=styles["Normal"], fontName=reg_font, fontSize=8, leading=10)
    style_head = ParagraphStyle("HeadVN", parent=styles["Normal"], fontName=bold_font, fontSize=8, leading=10, textColor=colors.white)

    avail_width = landscape(A4)[0] - 48
    hdr_t = Table(
        [[
            Paragraph(f"<b>{report_data.get('governing_body', GOVERNING_BODY)}</b><br/><b>{report_data.get('org_name', ORGANIZATION_NAME)}</b>", style_center),
            Paragraph(f"<b>{report_data.get('quoc_hieu', QUOC_HIEU)}</b><br/><b>{report_data.get('tieu_ngu', TIEU_NGU)}</b><br/>--------------------", style_center),
        ]],
        colWidths=[avail_width * 0.5, avail_width * 0.5],
    )
    elements = [
        hdr_t,
        Spacer(1, 6),
        Paragraph(report_data["title"], style_title),
        Paragraph(f"{report_data.get('place_date', '')}  |  Ngày xuất báo cáo: {report_data['generated_at']}", style_sub),
    ]

    headers = report_data["columns"]
    table_data = [[Paragraph(str(h), style_head) for h in headers]]
    for row in report_data["rows"]:
        table_data.append([Paragraph(str(c), style_cell) for c in row])

    if len(table_data) == 1:
        table_data.append([Paragraph("Không có dữ liệu", style_cell)] + [Paragraph("", style_cell)] * (len(headers) - 1))

    avail_width = landscape(A4)[0] - 48
    col_widths = [avail_width / max(1, len(headers))] * len(headers)
    if len(headers) >= 3:
        col_widths[0] = 28
        remaining = avail_width - 28
        for i in range(1, len(headers)):
            col_widths[i] = remaining / (len(headers) - 1)

    t = Table(table_data, colWidths=col_widths, repeatRows=1)
    t.setStyle(
        TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0f4c81")),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e1")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f8fafc")]),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ])
    )
    elements.append(t)
    elements.append(Spacer(1, 10))

    for line in report_data["summary_lines"]:
        elements.append(Paragraph(line, style_org))

    sigs = report_data.get("signatures") or []
    if sigs:
        elements.append(Spacer(1, 14))
        sig_cells = [[
            Paragraph(f"<b>{s['role']}</b><br/><i>(Ký, ghi rõ họ tên)</i><br/><br/><br/><b>{s['name']}</b>", style_sub)
            for s in sigs
        ]]
        elements.append(Table(sig_cells, colWidths=[avail_width / len(sigs)] * len(sigs)))

    doc.build(elements)
    return buf.getvalue()


def export_report_word(report_data: dict[str, Any]) -> bytes:
    doc = docx.Document()
    section = doc.sections[0]
    section.orientation = docx.enum.section.WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width

    hdr_t = doc.add_table(rows=1, cols=2)
    c_l = hdr_t.rows[0].cells[0]
    c_l.text = f"{report_data.get('governing_body', GOVERNING_BODY)}\n{report_data.get('org_name', ORGANIZATION_NAME)}"
    c_l.paragraphs[0].alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
    c_r = hdr_t.rows[0].cells[1]
    c_r.text = f"{report_data.get('quoc_hieu', QUOC_HIEU)}\n{report_data.get('tieu_ngu', TIEU_NGU)}\n--------------------"
    c_r.paragraphs[0].alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
    for c in (c_l, c_r):
        for run in c.paragraphs[0].runs:
            run.bold = True
            run.font.size = Pt(10)

    p_title = doc.add_paragraph()
    p_title.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
    r_title = p_title.add_run(report_data["title"])
    r_title.bold = True
    r_title.font.size = Pt(14)

    p_date = doc.add_paragraph(f"{report_data.get('place_date', '')}")
    p_date.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
    p_date.runs[0].italic = True
    p_date.runs[0].font.size = Pt(9)

    headers = report_data["columns"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = str(h)
        for run in cell.paragraphs[0].runs:
            run.bold = True
            run.font.size = Pt(8.5)

    for r in report_data["rows"]:
        row_cells = table.add_row().cells
        for i, val in enumerate(r):
            row_cells[i].text = str(val)
            for run in row_cells[i].paragraphs[0].runs:
                run.font.size = Pt(8.5)

    doc.add_paragraph()
    for line in report_data["summary_lines"]:
        p = doc.add_paragraph()
        run = p.add_run(line)
        run.bold = True
        run.font.size = Pt(10)

    sigs = report_data.get("signatures") or []
    if sigs:
        doc.add_paragraph()
        sig_t = doc.add_table(rows=1, cols=len(sigs))
        for i, s in enumerate(sigs):
            sig_t.rows[0].cells[i].text = f"{s['role']}\n(Ký, ghi rõ họ tên)\n\n\n{s['name']}"
            sig_t.rows[0].cells[i].paragraphs[0].alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
