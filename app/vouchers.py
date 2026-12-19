import io
import sqlite3
from datetime import datetime
from typing import Any, Optional

import docx
from docx.shared import Pt
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from app.config import (
    ACCOUNTANT_NAME,
    DEPUTY_DIRECTOR_TITLE,
    GOVERNING_BODY,
    ORGANIZATION_NAME,
    PERSON_IN_CHARGE,
    QUOC_HIEU,
    TIEU_NGU,
)
from app.reports import _ensure_pdf_fonts, _fmt_money

VOUCHER_TEMPLATES = {
    "bien_ban_kiem_nhap": {
        "title": "BIÊN BẢN KIỂM NHẬP TRANG THIẾT BỊ Y TẾ & TÀI SẢN",
        "mau_so": "BM-KN/TTBYT",
        "signatures": [
            ("Đại diện Bên giao", ""),
            ("Quản lý tài sản", PERSON_IN_CHARGE),
            ("Kế toán", ACCOUNTANT_NAME),
            (DEPUTY_DIRECTOR_TITLE, ""),
        ],
    },
    "phieu_nhap_kho": {
        "title": "PHIẾU NHẬP KHO TRANG THIẾT BỊ / CÔNG CỤ DỤNG CỤ",
        "mau_so": "Mẫu số: C30-HD (TT 107/2017/TT-BTC)",
        "signatures": [
            ("Người lập phiếu", ""),
            ("Quản lý tài sản", PERSON_IN_CHARGE),
            ("Kế toán", ACCOUNTANT_NAME),
            (DEPUTY_DIRECTOR_TITLE, ""),
        ],
    },
    "phieu_xuat_kho": {
        "title": "PHIẾU XUẤT KHO / CẤP PHÁT TRANG THIẾT BỊ",
        "mau_so": "Mẫu số: C31-HD (TT 107/2017/TT-BTC)",
        "signatures": [
            ("Người nhận thiết bị", ""),
            ("Quản lý tài sản", PERSON_IN_CHARGE),
            ("Kế toán", ACCOUNTANT_NAME),
            (DEPUTY_DIRECTOR_TITLE, ""),
        ],
    },
    "bien_ban_kiem_ke": {
        "title": "BIÊN BẢN KIỂM KÊ TRANG THIẾT BỊ Y TẾ & TÀI SẢN CÔNG",
        "mau_so": "Mẫu số: C53-HD (TT 107/2017/TT-BTC)",
        "signatures": [
            ("Tổ trưởng Ban kiểm kê", ""),
            ("Quản lý tài sản", PERSON_IN_CHARGE),
            ("Kế toán", ACCOUNTANT_NAME),
            (DEPUTY_DIRECTOR_TITLE, ""),
        ],
    },
    "phieu_dieu_chuyen": {
        "title": "BIÊN BẢN ĐIỀU CHUYỂN TRANG THIẾT BỊ GIỮA CÁC ĐIỂM TRẠM",
        "mau_so": "BM-DC/TTBYT",
        "signatures": [
            ("Đại diện Bên giao", ""),
            ("Đại diện Bên nhận", ""),
            ("Quản lý tài sản", PERSON_IN_CHARGE),
            (DEPUTY_DIRECTOR_TITLE, ""),
        ],
    },
    "bien_ban_ban_giao": {
        "title": "BIÊN BẢN BÀN GIAO TRANG THIẾT BỊ Y TẾ ĐƯA VÀO SỬ DỤNG",
        "mau_so": "BM-BG/TTBYT",
        "signatures": [
            ("Bên giao", ""),
            ("Bên nhận", ""),
            ("Quản lý tài sản", PERSON_IN_CHARGE),
            (DEPUTY_DIRECTOR_TITLE, ""),
        ],
    },
    "de_xuat_thanh_ly": {
        "title": "BIÊN BẢN KIỂM TRA TÌNH TRẠNG & ĐỀ XUẤT THANH LÝ TÀI SẢN",
        "mau_so": "BM-TL/TTBYT",
        "signatures": [
            ("Quản lý tài sản", PERSON_IN_CHARGE),
            ("Kế toán", ACCOUNTANT_NAME),
            ("Hội đồng thanh lý", ""),
            (DEPUTY_DIRECTOR_TITLE, ""),
        ],
    },
}


def _format_voucher_place_date(ngay_lap: str = "", fiscal_year: int = 2026) -> str:
    s = (ngay_lap or "").strip()
    if s:
        for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
            try:
                dt = datetime.strptime(s, fmt)
                return f"Lang Biang – Đà Lạt, ngày {dt.day:02d} tháng {dt.month:02d} năm {dt.year}"
            except ValueError:
                pass
    now = datetime.now()
    return f"Lang Biang – Đà Lạt, ngày {now.day:02d} tháng {now.month:02d} năm {fiscal_year}"


def build_voucher_data(
    conn: sqlite3.Connection,
    voucher_type: str,
    diem_tram_id: Optional[int] = None,
    so_phieu: str = "",
    ngay_lap: str = "",
    nguoi_lap: str = "",
    ben_giao: str = "",
    ben_nhan: str = "",
    ly_do: str = "",
    equip_ids: Optional[list[int]] = None,
    fiscal_year: int = 2026,
) -> dict[str, Any]:
    tpl = VOUCHER_TEMPLATES.get(voucher_type, VOUCHER_TEMPLATES["bien_ban_kiem_nhap"])
    today_vn = datetime.now().strftime("%d/%m/%Y")
    raw_ngay = ngay_lap.strip()
    if raw_ngay:
        try:
            dt_parsed = datetime.strptime(raw_ngay, "%Y-%m-%d")
            ngay_str = dt_parsed.strftime("%d/%m/%Y")
        except ValueError:
            ngay_str = raw_ngay
    else:
        ngay_str = today_vn
    place_date = _format_voucher_place_date(raw_ngay or ngay_str, fiscal_year)
    so_str = so_phieu.strip() or f"{voucher_type.upper()[:4]}-{datetime.now().strftime('%Y%m%d')}"

    station_label = "Tất cả 3 Điểm trạm"
    if diem_tram_id is not None:
        st = conn.execute("SELECT ten_diem_tram FROM diem_tram WHERE id = ?", (diem_tram_id,)).fetchone()
        if st:
            station_label = st["ten_diem_tram"]

    columns: list[str] = []
    rows: list[list[str]] = []
    total_qty = 0.0
    total_val = 0.0

    if voucher_type == "phieu_dieu_chuyen" and not equip_ids:
        where_parts = ["fiscal_year = ?"]
        params: list[Any] = [fiscal_year]
        if diem_tram_id is not None:
            where_parts.append("(tu_diem_tram_id = ? OR den_diem_tram_id = ?)")
            params.extend([diem_tram_id, diem_tram_id])
        where_sql = "WHERE " + " AND ".join(where_parts)
        tr_rows = conn.execute(
            f"SELECT * FROM lich_su_chuyen_tram {where_sql} ORDER BY id DESC LIMIT 100",
            params,
        ).fetchall()
        columns = ["STT", "Thời gian", "Mã TS", "Tên thiết bị", "Từ điểm trạm", "Đến điểm trạm", "Vị trí / Phụ trách mới", "Lý do"]
        for idx, r in enumerate(tr_rows, start=1):
            rows.append([
                str(idx), r["thoi_gian"], r["ma_tai_san"], r["ten_thiet_bi"],
                r["tu_diem_tram_ten"], r["den_diem_tram_ten"],
                f"{r['vi_tri_moi'] or '-'} / {r['nguoi_phu_trach_moi'] or '-'}",
                r["ly_do"] or "-",
            ])
    else:
        where = ["tb.fiscal_year = ?"]
        params = [fiscal_year]
        if equip_ids:
            placeholders = ",".join("?" for _ in equip_ids)
            where.append(f"tb.id IN ({placeholders})")
            params.extend(equip_ids)
        if diem_tram_id is not None:
            where.append("tb.diem_tram_id = ?")
            params.append(diem_tram_id)
        if voucher_type == "de_xuat_thanh_ly" and not equip_ids:
            where.append("tb.tinh_trang IN ('Hư hỏng', 'Không còn nhu cầu sử dụng', 'Chờ thanh lý')")

        where_sql = ("WHERE " + " AND ".join(where)) if where else ""
        eq_rows = conn.execute(
            f"""
            SELECT tb.*, dt.ten_diem_tram
            FROM thiet_bi tb
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            {where_sql}
            ORDER BY dt.id ASC, tb.ma_tai_san ASC
            LIMIT 300
            """,
            params,
        ).fetchall()

        columns = [
            "STT", "Mã tài sản", "Tên trang thiết bị", "Model / Serial",
            "Điểm trạm", "ĐVT", "SL", "Đơn giá (đ)", "Thành tiền (đ)", "Tình trạng",
        ]
        for idx, r in enumerate(eq_rows, start=1):
            qty = float(r["so_luong"] or 0)
            val = float(r["thanh_tien"] or 0)
            total_qty += qty
            total_val += val
            ms = " / ".join(x for x in [r["model"], r["so_serial"]] if x) or "-"
            rows.append([
                str(idx),
                r["ma_tai_san"],
                r["ten_thiet_bi"],
                ms,
                r["ten_diem_tram"],
                r["don_vi_tinh"],
                f"{qty:g}",
                _fmt_money(r["don_gia"]),
                _fmt_money(val),
                r["tinh_trang"],
            ])

    return {
        "voucher_type": voucher_type,
        "governing_body": GOVERNING_BODY,
        "org_name": ORGANIZATION_NAME,
        "quoc_hieu": QUOC_HIEU,
        "tieu_ngu": TIEU_NGU,
        "person_in_charge": PERSON_IN_CHARGE,
        "accountant_name": ACCOUNTANT_NAME,
        "title": tpl["title"],
        "mau_so": tpl["mau_so"],
        "so_phieu": so_str,
        "ngay_lap": ngay_str,
        "place_date": place_date,
        "fiscal_year": fiscal_year,
        "station_label": station_label,
        "nguoi_lap": nguoi_lap.strip() or PERSON_IN_CHARGE,
        "ben_giao": ben_giao.strip() or "-",
        "ben_nhan": ben_nhan.strip() or "-",
        "ly_do": ly_do.strip() or "-",
        "columns": columns,
        "rows": rows,
        "total_items": len(rows),
        "total_qty": round(total_qty, 2),
        "total_val": round(total_val, 2),
        "signatures": [{"role": s[0], "name": s[1]} for s in tpl["signatures"]],
    }


def export_voucher_pdf(data: dict[str, Any]) -> bytes:
    reg_font, bold_font = _ensure_pdf_fonts()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(A4),
        leftMargin=24,
        rightMargin=24,
        topMargin=22,
        bottomMargin=22,
    )
    styles = getSampleStyleSheet()
    s_bold = ParagraphStyle("VBold", parent=styles["Normal"], fontName=bold_font, fontSize=9.5)
    s_reg = ParagraphStyle("VReg", parent=styles["Normal"], fontName=reg_font, fontSize=9)
    s_center_bold = ParagraphStyle("VCenterBold", parent=styles["Normal"], fontName=bold_font, fontSize=9.5, alignment=1)
    s_center_reg = ParagraphStyle("VCenterReg", parent=styles["Normal"], fontName=reg_font, fontSize=9, alignment=1)
    s_title = ParagraphStyle("VTitle", parent=styles["Normal"], fontName=bold_font, fontSize=13, alignment=1, textColor=colors.HexColor("#0f4c81"), spaceAfter=4)
    s_sub = ParagraphStyle("VSub", parent=styles["Normal"], fontName=reg_font, fontSize=9, alignment=1, spaceAfter=8)
    s_head = ParagraphStyle("VHead", parent=styles["Normal"], fontName=bold_font, fontSize=8, textColor=colors.white)
    s_cell = ParagraphStyle("VCell", parent=styles["Normal"], fontName=reg_font, fontSize=8, leading=10)

    avail_w = landscape(A4)[0] - 48
    hdr_table = Table(
        [[
            Paragraph(f"<b>{data['governing_body']}</b><br/><b>{data['org_name']}</b><br/><i>{data['mau_so']}</i>", s_center_reg),
            Paragraph(f"<b>{data['quoc_hieu']}</b><br/><b>{data['tieu_ngu']}</b><br/>--------------------<br/><i>{data.get('place_date', '')}</i>", s_center_bold),
        ]],
        colWidths=[avail_w * 0.5, avail_w * 0.5],
    )
    hdr_table.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))

    elements = [
        hdr_table,
        Spacer(1, 8),
        Paragraph(data["title"], s_title),
        Paragraph(f"Số chứng từ: {data['so_phieu']}  |  Ngày lập: {data['ngay_lap']}  |  Phạm vi: {data['station_label']}", s_sub),
        Paragraph(f"Người lập: {data['nguoi_lap']}  |  Bên giao: {data['ben_giao']}  |  Bên nhận: {data['ben_nhan']}  |  Nội dung/Lý do: {data['ly_do']}", s_reg),
        Spacer(1, 8),
    ]

    headers = data["columns"]
    table_data = [[Paragraph(str(h), s_head) for h in headers]]
    for row in data["rows"]:
        table_data.append([Paragraph(str(c), s_cell) for c in row])
    if len(table_data) == 1:
        table_data.append([Paragraph("Không có dữ liệu", s_cell)] + [Paragraph("", s_cell)] * (len(headers) - 1))

    col_widths = [avail_w / max(1, len(headers))] * len(headers)
    if len(headers) >= 3:
        col_widths[0] = 28
        rem = avail_w - 28
        for i in range(1, len(headers)):
            col_widths[i] = rem / (len(headers) - 1)

    t = Table(table_data, colWidths=col_widths, repeatRows=1)
    t.setStyle(
        TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0f4c81")),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e1")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ])
    )
    elements.append(t)
    elements.append(Spacer(1, 8))
    if data["total_val"] > 0:
        elements.append(Paragraph(f"Tổng số mục: {data['total_items']}  |  Tổng số lượng: {data['total_qty']:g}  |  Tổng giá trị: {_fmt_money(data['total_val'])} VNĐ", s_bold))
        elements.append(Spacer(1, 14))

    sig_cells = [[
        Paragraph(
            f"<b>{sig['role']}</b><br/><i>(Ký, ghi rõ họ tên)</i><br/><br/><br/><b>{sig['name']}</b>",
            s_sub,
        )
        for sig in data["signatures"]
    ]]
    sig_table = Table(sig_cells, colWidths=[avail_w / len(data["signatures"])] * len(data["signatures"]))
    elements.append(sig_table)

    doc.build(elements)
    return buf.getvalue()


def export_voucher_word(data: dict[str, Any]) -> bytes:
    doc = docx.Document()
    section = doc.sections[0]
    section.orientation = docx.enum.section.WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width

    hdr_t = doc.add_table(rows=1, cols=2)
    c_left = hdr_t.rows[0].cells[0]
    c_left.text = f"{data['governing_body']}\n{data['org_name']}\n({data['mau_so']})"
    c_left.paragraphs[0].alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
    c_right = hdr_t.rows[0].cells[1]
    c_right.text = f"{data['quoc_hieu']}\n{data['tieu_ngu']}\n--------------------"
    c_right.paragraphs[0].alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
    for c in (c_left, c_right):
        for run in c.paragraphs[0].runs:
            run.bold = True
            run.font.size = Pt(10)

    p2 = doc.add_paragraph()
    p2.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run(data["title"])
    r2.bold = True
    r2.font.size = Pt(14)

    p3 = doc.add_paragraph(f"{data.get('place_date', '')}  |  Số chứng từ: {data['so_phieu']}  |  Ngày lập: {data['ngay_lap']}  |  Phạm vi: {data['station_label']}")
    p3.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(f"Người lập: {data['nguoi_lap']}  |  Bên giao: {data['ben_giao']}  |  Bên nhận: {data['ben_nhan']}  |  Lý do: {data['ly_do']}")

    headers = data["columns"]
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    for i, h in enumerate(headers):
        t.rows[0].cells[i].text = str(h)
        for run in t.rows[0].cells[i].paragraphs[0].runs:
            run.bold = True
            run.font.size = Pt(8.5)

    for r in data["rows"]:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            cells[i].text = str(v)
            for run in cells[i].paragraphs[0].runs:
                run.font.size = Pt(8.5)

    if data["total_val"] > 0:
        p_tot = doc.add_paragraph()
        rt = p_tot.add_run(f"Tổng số mục: {data['total_items']}  |  Tổng SL: {data['total_qty']:g}  |  Tổng thành tiền: {_fmt_money(data['total_val'])} VNĐ")
        rt.bold = True

    doc.add_paragraph()
    sig_t = doc.add_table(rows=1, cols=len(data["signatures"]))
    for i, sig in enumerate(data["signatures"]):
        sig_t.rows[0].cells[i].text = f"{sig['role']}\n(Ký, ghi rõ họ tên)\n\n\n{sig['name']}"
        sig_t.rows[0].cells[i].paragraphs[0].alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def export_voucher_excel(data: dict[str, Any]) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Chung_tu"
    ws.append([f"{data['governing_body']} - {data['org_name']}"])
    ws.append([data["title"]])
    ws.append([f"{data.get('place_date', '')} | Số: {data['so_phieu']} | Ngày: {data['ngay_lap']} | Phạm vi: {data['station_label']}"])
    ws.append([f"Người lập: {data['nguoi_lap']} | Bên giao: {data['ben_giao']} | Bên nhận: {data['ben_nhan']} | Lý do: {data['ly_do']}"])
    ws.append([])
    ws.append(data["columns"])

    header_row = ws.max_row
    fill = PatternFill(start_color="0F4C81", end_color="0F4C81", fill_type="solid")
    border = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )
    for c in range(1, len(data["columns"]) + 1):
        cell = ws.cell(row=header_row, column=c)
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.fill = fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r in data["rows"]:
        ws.append(r)
        for c in range(1, len(data["columns"]) + 1):
            ws.cell(row=ws.max_row, column=c).border = border

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
