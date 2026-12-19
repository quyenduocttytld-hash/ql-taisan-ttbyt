import io
import docx
import openpyxl
from PIL import Image, ImageDraw
from reportlab.pdfgen import canvas


def _make_sample_excel() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Mã tài sản", "Tên trang thiết bị", "Nhóm thiết bị", "Đơn vị tính", "Số lượng", "Đơn giá", "Số chứng từ"])
    ws.append(["TS-EX-01", "Máy xét nghiệm sinh hóa", "Thiết bị xét nghiệm", "Máy", 1, 85000000, "HD-EX-2026"])
    ws.append(["TS-EX-02", "Nồi hấp tiệt trùng", "Thiết bị khám chữa bệnh thông thường", "Cái", 2, 12000000, "HD-EX-2026"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _make_sample_docx() -> bytes:
    doc = docx.Document()
    doc.add_paragraph("BIÊN BẢN BÀN GIAO THIẾT BỊ Y TẾ")
    doc.add_paragraph("Số chứng từ: BB-2026-01")
    table = doc.add_table(rows=2, cols=4)
    headers = ["Mã tài sản", "Tên thiết bị", "Số lượng", "Đơn giá"]
    vals = ["TS-DOC-01", "Máy tạo oxy 5 lít", "1", "14000000"]
    for i, h in enumerate(headers):
        table.rows[0].cells[i].text = h
        table.rows[1].cells[i].text = vals[i]
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _make_sample_pdf() -> bytes:
    buf = io.BytesIO()
    c = canvas.Canvas(buf)
    c.drawString(50, 780, "HOA DON MUA THIET BI Y TE")
    c.drawString(50, 760, "So hoa don: HD-PDF-88")
    c.drawString(50, 730, "TS-PDF-01 May do SPO2 2500000")
    c.save()
    return buf.getvalue()


def _make_sample_image() -> bytes:
    img = Image.new("RGB", (700, 200), color="white")
    draw = ImageDraw.Draw(img)
    draw.text((20, 40), "HOA DON VAT SO: HD-IMG-09", fill="black")
    draw.text((20, 90), "TS-IMG-01 Thermometer 500000", fill="black")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def test_multifile_ocr_duplicate_and_pii_detection(admin_client):
    excel_bytes = _make_sample_excel()
    docx_bytes = _make_sample_docx()
    pdf_bytes = _make_sample_pdf()
    img_bytes = _make_sample_image()

    files = [
        ("files", ("danh_sach.xlsx", excel_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
        ("files", ("ban_giao.docx", docx_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")),
        ("files", ("hoa_don.pdf", pdf_bytes, "application/pdf")),
        ("files", ("anh_hoa_don.png", img_bytes, "image/png")),
    ]
    res = admin_client.post("/api/ocr/analyze", data={"loai_tai_lieu": "Tự động phân loại"}, files=files)
    assert res.status_code == 200
    analyzed = res.json()["files"]
    assert len(analyzed) == 4
    assert analyzed[1]["loai_tai_lieu"] == "Biên bản bàn giao"

    # Xác nhận lưu từ kết quả preview
    docs = [
        {
            "filename": f["filename"],
            "file_hash": f["file_hash"],
            "loai_tai_lieu": f["loai_tai_lieu"],
            "so_chung_tu": f["metadata"].get("so_chung_tu", ""),
            "co_du_lieu_benh_nhan": f["canh_bao_benh_nhan"]["has_pii"],
            "raw_text_preview": f["raw_text_preview"],
        }
        for f in analyzed
    ]
    all_items = []
    for f in analyzed:
        all_items.extend(f["items"])
    assert len(all_items) >= 3

    confirm = admin_client.post(
        "/api/ocr/confirm",
        json={"diem_tram_id": 1, "documents": docs, "items": all_items, "bo_qua_trung_ma": True},
    )
    assert confirm.status_code == 200
    assert confirm.json()["saved_items"] >= 3
    assert confirm.json()["saved_docs"] == 4

    # Tải lại đúng file Excel đó -> phải phát hiện trùng file (SHA-256) và trùng mã tài sản
    res_dup = admin_client.post(
        "/api/ocr/analyze",
        data={"loai_tai_lieu": "Tự động phân loại"},
        files=[("files", ("danh_sach.xlsx", excel_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
    )
    assert res_dup.status_code == 200
    f_dup = res_dup.json()["files"][0]
    assert f_dup["trung_file"] is True
    assert all(it["trung_ma_tai_san"] is True for it in f_dup["items"])


def test_all_9_reports_and_backup_restore(admin_client):
    # Tạo 1 thiết bị để có dữ liệu xuất báo cáo
    admin_client.post(
        "/api/equipment",
        json={"ma_tai_san": "TS-RPT-01", "ten_thiet_bi": "Máy đo đường huyết", "so_luong": 3, "don_gia": 1_000_000, "diem_tram_id": 1},
    )

    report_types = [
        "toan_tram", "theo_diem_tram", "tang_giam", "kiem_ke",
        "tinh_trang", "sua_chua_bao_duong", "cho_thanh_ly",
        "da_thanh_ly", "tong_hop_nguyen_gia",
    ]
    for rt in report_types:
        prev = admin_client.get(f"/api/reports/preview?report_type={rt}")
        assert prev.status_code == 200
        assert prev.json()["title"]

    for fmt in ("xlsx", "pdf", "docx"):
        exp = admin_client.get(f"/api/reports/export?report_type=toan_tram&fmt={fmt}")
        assert exp.status_code == 200
        assert len(exp.content) > 500

    # Kiểm tra 7 biểu mẫu chứng từ (kiểm nhập, nhập kho, xuất kho, kiểm kê, điều chuyển, bàn giao, thanh lý)
    voucher_types = [
        "bien_ban_kiem_nhap", "phieu_nhap_kho", "phieu_xuat_kho",
        "bien_ban_kiem_ke", "phieu_dieu_chuyen", "bien_ban_ban_giao", "de_xuat_thanh_ly",
    ]
    for vt in voucher_types:
        vp = admin_client.get(f"/api/vouchers/preview?voucher_type={vt}")
        assert vp.status_code == 200
        assert vp.json()["title"]
    for fmt in ("pdf", "docx", "xlsx"):
        ve = admin_client.get(f"/api/vouchers/export?voucher_type=bien_ban_kiem_nhap&fmt={fmt}")
        assert ve.status_code == 200
        assert len(ve.content) > 500

    # Backup & Restore
    bkp = admin_client.get("/api/backup/download")
    assert bkp.status_code == 200
    zip_bytes = bkp.content
    assert len(zip_bytes) > 1000

    rst = admin_client.post(
        "/api/backup/restore",
        files={"file": ("backup.zip", zip_bytes, "application/zip")},
    )
    assert rst.status_code == 200
    assert rst.json()["ok"] is True
