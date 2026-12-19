import io
import json
import re
import sqlite3
import unicodedata
from pathlib import Path
from typing import Any, Optional

import docx
import openpyxl
import pandas as pd
import pdfplumber

from app.calculations import compute_thanh_tien
from app.config import VALID_STATUSES
from app.security import compute_file_sha256, detect_patient_pii

_rapid_ocr_instance = None


def _get_rapid_ocr():
    global _rapid_ocr_instance
    if _rapid_ocr_instance is None:
        from rapidocr_onnxruntime import RapidOCR
        _rapid_ocr_instance = RapidOCR()
    return _rapid_ocr_instance


def _normalize_col(name: Any) -> str:
    s = str(name or "").strip().lower()
    s = unicodedata.normalize("NFC", s)
    s = re.sub(r"\s+", " ", s)
    return s


# Ánh xạ linh hoạt tiêu đề cột từ Excel cũ hoặc phần mềm quản lý tài sản khác
_COLUMN_ALIASES: dict[str, list[str]] = {
    "ma_tai_san": ["mã tài sản", "ma tai san", "mã ts", "ma_ts", "mã số", "mã thiết bị"],
    "ten_thiet_bi": ["tên trang thiết bị", "tên thiết bị", "ten thiet bi", "tên tài sản", "ten tai san", "tên hàng hóa"],
    "nhom_thiet_bi": ["nhóm thiết bị", "nhom thiet bi", "nhóm tài sản", "loại tài sản"],
    "chung_loai": ["chủng loại", "chung loai"],
    "hang_san_xuat": ["hãng sản xuất", "hang san xuat", "hãng sx", "nhà sản xuất"],
    "model": ["model", "ký hiệu", "kiểu dáng", "mã hiệu"],
    "so_serial": ["số serial", "so serial", "serial", "số sê-ri", "số máy"],
    "nuoc_san_xuat": ["nước sản xuất", "nuoc san xuat", "nước sx", "xuất xứ"],
    "don_vi_tinh": ["đơn vị tính", "don vi tinh", "đvt", "dvt"],
    "so_luong": ["số lượng", "so luong", "sl"],
    "don_gia": ["đơn giá", "don gia", "giá đơn vị"],
    "thanh_tien": ["thành tiền", "thanh tien", "nguyên giá", "nguyen gia", "giá trị"],
    "nguon_kinh_phi": ["nguồn kinh phí", "nguon kinh phi", "nguồn vốn"],
    "so_chung_tu": ["số chứng từ", "so chung tu", "số hóa đơn", "chứng từ mua sắm"],
    "ngay_tiep_nhan": ["ngày tiếp nhận", "ngay tiep nhan", "ngày nhập", "ngày mua"],
    "nam_su_dung": ["năm đưa vào sử dụng", "năm sử dụng", "nam su dung", "năm sd"],
    "diem_tram_ten": ["điểm trạm", "diem tram", "điểm trạm đang quản lý", "nơi quản lý", "đơn vị sử dụng"],
    "vi_tri_su_dung": ["vị trí sử dụng", "vi tri su dung", "vị trí", "phòng"],
    "nguoi_phu_trach": ["người phụ trách", "nguoi phu trach", "cán bộ phụ trách"],
    "thoi_gian_bao_hanh": ["thời gian bảo hành", "thoi gian bao hanh", "bảo hành"],
    "tinh_trang": ["tình trạng", "tinh trang", "tình trạng sử dụng", "trạng thái"],
}


def _map_headers(columns: list[Any]) -> dict[int, str]:
    mapping: dict[int, str] = {}
    for idx, col in enumerate(columns):
        norm = _normalize_col(col)
        if not norm:
            continue
        for field, aliases in _COLUMN_ALIASES.items():
            if norm in aliases or any(alias in norm for alias in aliases):
                if field not in mapping.values():
                    mapping[idx] = field
                    break
    return mapping


def _parse_number(val: Any, default: float = 0.0) -> float:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return default
    # Xử lý định dạng số Việt Nam (1.500.000 hoặc 1,500,000)
    s = re.sub(r"[^\d,.\-]", "", s)
    if s.count(".") > 1 and "," not in s:
        s = s.replace(".", "")
    elif s.count(",") > 1 and "." not in s:
        s = s.replace(",", "")
    elif "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts[-1]) == 3:
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts[-1]) == 3:
            s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return default


def _parse_int(val: Any) -> Optional[int]:
    num = _parse_number(val, default=-1)
    if num <= 0:
        return None
    return int(round(num))


def classify_document_type(text: str, user_hint: str = "Tự động phân loại") -> str:
    if user_hint and user_hint != "Tự động phân loại":
        return user_hint
    low = (text or "").lower()
    if any(k in low for k in ["quyết định thanh lý", "thanh lý tài sản", "hội đồng thanh lý"]):
        return "Quyết định thanh lý"
    if any(k in low for k in ["hóa đơn", "gtgt", "vat", "mẫu số", "ký hiệu hóa đơn", "tiền hàng"]):
        return "Hóa đơn mua thiết bị"
    if any(k in low for k in ["biên bản bàn giao", "bàn giao thiết bị", "bên giao", "bên nhận"]):
        return "Biên bản bàn giao"
    if any(k in low for k in ["biên bản kiểm kê", "kiểm kê tài sản", "kiểm kê định kỳ"]):
        return "Biên bản kiểm kê"
    return "Danh sách thiết bị"


def extract_document_metadata(text: str) -> dict[str, str]:
    meta = {"so_chung_tu": "", "ngay_chung_tu": "", "so_quyet_dinh": ""}
    if not text:
        return meta
    m_ct = re.search(r"(?i)(?:(?:số|so)\s*(?:hóa\s*đơn|hoa\s*don|chứng\s*từ|chung\s*tu|ct|hđ)\s*[:#]?\s*)([A-Z0-9\-/]{3,30})", text)
    if m_ct:
        meta["so_chung_tu"] = m_ct.group(1).strip()
    m_qd = re.search(r"(?i)(?:(?:quyết\s*định\s*số|quyet\s*dinh\s*so|số\s*qđ|so\s*qd)\s*[:#]?\s*)([A-Z0-9\-/]{3,30})", text)
    if m_qd:
        meta["so_quyet_dinh"] = m_qd.group(1).strip()
    m_date = re.search(r"(\d{1,2}[/\-]\d{1,2}[/\-]\d{4})", text)
    if m_date:
        meta["ngay_chung_tu"] = m_date.group(1).strip()
    return meta


def _normalize_row_dict(raw: dict[str, Any], default_chung_tu: str = "") -> dict[str, Any]:
    qty = _parse_number(raw.get("so_luong"), default=1.0)
    if qty <= 0:
        qty = 1.0
    price = _parse_number(raw.get("don_gia"), default=0.0)
    total = _parse_number(raw.get("thanh_tien"), default=0.0)
    if price == 0.0 and total > 0 and qty > 0:
        price = round(total / qty, 2)
    thanh_tien = compute_thanh_tien(qty, price)

    tinh_trang = str(raw.get("tinh_trang") or "Đang sử dụng tốt").strip()
    if tinh_trang not in VALID_STATUSES:
        tinh_trang = "Đang sử dụng tốt"

    return {
        "ma_tai_san": str(raw.get("ma_tai_san") or "").strip(),
        "ten_thiet_bi": str(raw.get("ten_thiet_bi") or "").strip(),
        "nhom_thiet_bi": str(raw.get("nhom_thiet_bi") or "Khác").strip() or "Khác",
        "chung_loai": str(raw.get("chung_loai") or "").strip(),
        "hang_san_xuat": str(raw.get("hang_san_xuat") or "").strip(),
        "model": str(raw.get("model") or "").strip(),
        "so_serial": str(raw.get("so_serial") or "").strip(),
        "nuoc_san_xuat": str(raw.get("nuoc_san_xuat") or "").strip(),
        "don_vi_tinh": str(raw.get("don_vi_tinh") or "Cái").strip() or "Cái",
        "so_luong": qty,
        "don_gia": price,
        "thanh_tien": thanh_tien,
        "nguon_kinh_phi": str(raw.get("nguon_kinh_phi") or "").strip(),
        "so_chung_tu": str(raw.get("so_chung_tu") or default_chung_tu).strip(),
        "ngay_tiep_nhan": str(raw.get("ngay_tiep_nhan") or "").strip(),
        "nam_su_dung": _parse_int(raw.get("nam_su_dung")),
        "diem_tram_ten": str(raw.get("diem_tram_ten") or "").strip(),
        "vi_tri_su_dung": str(raw.get("vi_tri_su_dung") or "").strip(),
        "nguoi_phu_trach": str(raw.get("nguoi_phu_trach") or "").strip(),
        "thoi_gian_bao_hanh": str(raw.get("thoi_gian_bao_hanh") or "").strip(),
        "tinh_trang": tinh_trang,
    }


def _extract_from_excel(data: bytes, filename: str) -> tuple[str, list[dict[str, Any]]]:
    ext = Path(filename).suffix.lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    df_raw = pd.read_excel(io.BytesIO(data), header=None, engine=engine)
    if df_raw.empty:
        return "", []

    # Tìm dòng tiêu đề (dòng có nhiều cột khớp alias nhất)
    best_row_idx = 0
    best_map: dict[int, str] = {}
    for idx in range(min(15, len(df_raw))):
        row_vals = df_raw.iloc[idx].tolist()
        cand_map = _map_headers(row_vals)
        if len(cand_map) > len(best_map):
            best_map = cand_map
            best_row_idx = idx

    text_lines = []
    for idx in range(min(best_row_idx + 1, len(df_raw))):
        line = " ".join(str(x) for x in df_raw.iloc[idx].tolist() if pd.notna(x))
        if line.strip():
            text_lines.append(line)

    items: list[dict[str, Any]] = []
    if best_map:
        for idx in range(best_row_idx + 1, len(df_raw)):
            row_vals = df_raw.iloc[idx].tolist()
            raw_dict: dict[str, Any] = {}
            for col_idx, field in best_map.items():
                if col_idx < len(row_vals):
                    val = row_vals[col_idx]
                    if pd.notna(val):
                        raw_dict[field] = val
            if raw_dict.get("ten_thiet_bi") or raw_dict.get("ma_tai_san"):
                items.append(_normalize_row_dict(raw_dict))
                text_lines.append(" ".join(str(v) for v in raw_dict.values()))

    return "\n".join(text_lines), items


def _extract_from_docx(data: bytes) -> tuple[str, list[dict[str, Any]]]:
    doc = docx.Document(io.BytesIO(data))
    text_parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    items: list[dict[str, Any]] = []

    for table in doc.tables:
        if len(table.rows) < 2:
            continue
        headers = [cell.text.strip() for cell in table.rows[0].cells]
        col_map = _map_headers(headers)
        if not col_map:
            continue
        for row in table.rows[1:]:
            cells = [cell.text.strip() for cell in row.cells]
            raw_dict: dict[str, Any] = {}
            for col_idx, field in col_map.items():
                if col_idx < len(cells) and cells[col_idx]:
                    raw_dict[field] = cells[col_idx]
            if raw_dict.get("ten_thiet_bi") or raw_dict.get("ma_tai_san"):
                items.append(_normalize_row_dict(raw_dict))
            text_parts.append(" | ".join(cells))

    full_text = "\n".join(text_parts)
    if not items and full_text:
        items.extend(_extract_items_from_free_text(full_text))
    return full_text, items


def _extract_from_image(data: bytes) -> tuple[str, list[dict[str, Any]]]:
    ocr = _get_rapid_ocr()
    result, _ = ocr(data)
    lines = []
    if result:
        for line in result:
            if len(line) >= 2 and line[1]:
                lines.append(str(line[1]).strip())
    full_text = "\n".join(lines)
    items = _extract_items_from_free_text(full_text)
    return full_text, items


def _extract_from_pdf(data: bytes) -> tuple[str, list[dict[str, Any]]]:
    text_parts: list[str] = []
    items: list[dict[str, Any]] = []

    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for page in pdf.pages:
            txt = page.extract_text() or ""
            if txt.strip():
                text_parts.append(txt.strip())
            tables = page.extract_tables() or []
            for table in tables:
                if not table or len(table) < 2:
                    continue
                col_map = _map_headers(table[0])
                if not col_map:
                    continue
                for row in table[1:]:
                    raw_dict: dict[str, Any] = {}
                    for col_idx, field in col_map.items():
                        if col_idx < len(row) and row[col_idx]:
                            raw_dict[field] = str(row[col_idx]).strip()
                    if raw_dict.get("ten_thiet_bi") or raw_dict.get("ma_tai_san"):
                        items.append(_normalize_row_dict(raw_dict))

    full_text = "\n".join(text_parts)

    # Nếu PDF dạng scan không có text selectable -> render từng trang bằng PyMuPDF và chạy RapidOCR
    if len(full_text.strip()) < 20:
        import fitz
        ocr_lines: list[str] = []
        pdf_doc = fitz.open(stream=data, filetype="pdf")
        ocr = _get_rapid_ocr()
        for page in pdf_doc:
            pix = page.get_pixmap(dpi=200)
            img_bytes = pix.tobytes("png")
            res, _ = ocr(img_bytes)
            if res:
                for line in res:
                    if len(line) >= 2 and line[1]:
                        ocr_lines.append(str(line[1]).strip())
        full_text = "\n".join(ocr_lines)

    if not items and full_text:
        items.extend(_extract_items_from_free_text(full_text))

    return full_text, items


def _extract_items_from_free_text(text: str) -> list[dict[str, Any]]:
    """
    Trích xuất dòng thiết bị từ văn bản OCR tự do (biên bản/hóa đơn chụp).
    """
    items: list[dict[str, Any]] = []
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    meta = extract_document_metadata(text)

    # Thử tìm các dòng có cấu trúc: Mã TS | Tên thiết bị | SL | Đơn giá hoặc STT. Tên thiết bị ...
    for ln in lines:
        # Bỏ qua dòng tiêu đề/hành chính phổ biến
        if re.match(r"(?i)^(cộng hòa|độc lập|trạm y tế|hóa đơn|biên bản|tổng cộng|người lập|trưởng trạm)", ln):
            continue
        m_code = re.search(r"\b(TS[-_A-Z0-9]{2,15}|TTBYT[-_A-Z0-9]{2,15})\b", ln, re.IGNORECASE)
        nums = re.findall(r"\b\d[\d.,]{2,}\b", ln)
        if m_code:
            code = m_code.group(1)
            name_part = ln.replace(code, "").strip(" :-|")
            price = _parse_number(nums[-1], 0.0) if nums else 0.0
            items.append(
                _normalize_row_dict(
                    {
                        "ma_tai_san": code,
                        "ten_thiet_bi": name_part[:120] or f"Thiết bị ({code})",
                        "don_gia": price,
                        "so_luong": 1,
                        "so_chung_tu": meta["so_chung_tu"],
                    },
                    default_chung_tu=meta["so_chung_tu"],
                )
            )
    return items


def analyze_uploaded_file(
    conn: sqlite3.Connection,
    filename: str,
    data: bytes,
    user_doc_type: str = "Tự động phân loại",
) -> dict[str, Any]:
    ext = Path(filename).suffix.lower()
    file_hash = compute_file_sha256(data)

    # Kiểm tra trùng lặp file theo SHA-256
    dup_file_row = conn.execute(
        "SELECT id, ten_file_goc, thoi_gian_tai FROM tai_lieu_chung_tu WHERE file_hash = ?",
        (file_hash,),
    ).fetchone()

    raw_text = ""
    items: list[dict[str, Any]] = []
    parse_error = ""

    try:
        if ext in (".xlsx", ".xls"):
            raw_text, items = _extract_from_excel(data, filename)
        elif ext == ".docx":
            raw_text, items = _extract_from_docx(data)
        elif ext == ".pdf":
            raw_text, items = _extract_from_pdf(data)
        elif ext in (".jpg", ".jpeg", ".png", ".bmp", ".webp"):
            raw_text, items = _extract_from_image(data)
        else:
            parse_error = f"Định dạng file '{ext}' không được hỗ trợ."
    except Exception as exc:
        parse_error = f"Lỗi đọc/OCR file '{filename}': {exc}"

    detected_type = classify_document_type(raw_text, user_doc_type)
    meta = extract_document_metadata(raw_text)
    pii_check = detect_patient_pii(raw_text)

    # Kiểm tra trùng số chứng từ
    dup_voucher = False
    if meta["so_chung_tu"]:
        v1 = conn.execute(
            "SELECT id FROM tai_lieu_chung_tu WHERE so_chung_tu = ?",
            (meta["so_chung_tu"],),
        ).fetchone()
        v2 = conn.execute(
            "SELECT id FROM thiet_bi WHERE so_chung_tu = ?",
            (meta["so_chung_tu"],),
        ).fetchone()
        dup_voucher = bool(v1 or v2)

    # Kiểm tra từng mã tài sản đã tồn tại trong CSDL chưa
    for item in items:
        if not item.get("so_chung_tu") and meta["so_chung_tu"]:
            item["so_chung_tu"] = meta["so_chung_tu"]
        code = item.get("ma_tai_san", "").strip()
        if code:
            ex = conn.execute("SELECT id, ten_thiet_bi FROM thiet_bi WHERE ma_tai_san = ?", (code,)).fetchone()
            item["trung_ma_tai_san"] = bool(ex)
            item["thiet_bi_trung_ten"] = ex["ten_thiet_bi"] if ex else ""
        else:
            item["trung_ma_tai_san"] = False
            item["thiet_bi_trung_ten"] = ""

    return {
        "filename": filename,
        "ext": ext,
        "file_hash": file_hash,
        "trung_file": bool(dup_file_row),
        "thong_tin_file_trung": dict(dup_file_row) if dup_file_row else None,
        "loai_tai_lieu": detected_type,
        "metadata": meta,
        "trung_so_chung_tu": dup_voucher,
        "canh_bao_benh_nhan": pii_check,
        "raw_text_preview": raw_text[:2000],
        "items": items,
        "parse_error": parse_error,
    }
