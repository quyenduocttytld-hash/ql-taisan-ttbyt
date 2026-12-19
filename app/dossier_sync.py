from __future__ import annotations

import html
import json
import re
import sqlite3
import unicodedata
from typing import Any, Optional

from app.database import now_iso
from app.security import decrypt_sensitive
from app.tieuchi_forms import discover_forms, get_form_meta, parse_form_file

PER_DEVICE_TC14_GROUPS = {
    "Ly_Lich_Rieng_Tung_Thiet_Bi": ("Chỉ tiêu 14 • Lý lịch máy (LL-TTBYT)", "ly_lich"),
    "SOP_Rieng_Tung_Thiet_Bi 2027": ("Chỉ tiêu 14 • Quy trình vận hành (SOP)", "sop"),
    "So_Theo_Doi_BM_TC14_10  2027": ("Chỉ tiêu 14 • Sổ theo dõi sử dụng (BM-TC14-10)", "so_theo_doi"),
    "HỒ SƠ TTB LANGBIANG-ĐÀ LẠT": ("Chỉ tiêu 14 • Hồ sơ TTB (PDF)", "ho_so_pdf"),
}

TC14_GENERAL_CATEGORY_BY_CODE = {
    "BM-TC14-07": ("Chỉ tiêu 14 • Phân công vận hành (BM-TC14-07)", "phan_cong"),
    "BM-TC14-08": ("Chỉ tiêu 14 • Hướng dẫn sử dụng (BM-TC14-08)", "huong_dan"),
    "BM-TC14-09": ("Chỉ tiêu 14 • Tập huấn vận hành (BM-TC14-09)", "tap_huan"),
}

TC16_CATEGORY_BY_CODE = {
    "BM-TC16-01": ("Chỉ tiêu 16 • Danh mục bảo trì (BM-TC16-01)", "tc16_bao_tri"),
    "BM-TC16-02": ("Chỉ tiêu 16 • Kế hoạch bảo trì năm (BM-TC16-02)", "tc16_bao_tri"),
    "BM-TC16-03": ("Chỉ tiêu 16 • Lịch bảo trì từng máy (BM-TC16-03)", "tc16_lich_bt"),
    "BM-TC16-05": ("Chỉ tiêu 16 • Sổ theo dõi bảo trì (BM-TC16-05)", "tc16_bao_tri"),
    "BM-TC16-06": ("Chỉ tiêu 16 • Nhật ký sửa chữa (BM-TC16-06)", "tc16_sua_chua"),
    "BM-TC16-07": ("Chỉ tiêu 16 • Kiểm tra tình trạng (BM-TC16-07)", "tc16_bao_tri"),
    "BM-TC16-08": ("Chỉ tiêu 16 • Đề xuất sửa chữa (BM-TC16-08)", "tc16_sua_chua"),
    "BM-TC16-09": ("Chỉ tiêu 16 • Nghiệm thu sửa chữa (BM-TC16-09)", "tc16_sua_chua"),
    "BM-TC16-10": ("Chỉ tiêu 16 • Kiểm định / Hiệu chuẩn (BM-TC16-10)", "tc16_kiem_dinh"),
    "BM-TC16-11": ("Chỉ tiêu 16 • Thiết bị hư hỏng (BM-TC16-11)", "tc16_hu_hong"),
    "BM-TC16-12": ("Chỉ tiêu 16 • Báo cáo tình trạng (BM-TC16-12)", "tc16_bao_tri"),
    "BM-TC16-13": ("Chỉ tiêu 16 • Phương án xử lý sự cố (BM-TC16-13)", "tc16_su_co"),
}

# Canonical medical equipment families (Phân hệ & Họ thiết bị chuẩn TC14 + TC16)
DEVICE_FAMILIES: list[dict[str, Any]] = [
    {
        "family_id": "01",
        "tc14_num": "01",
        "label": "Máy siêu âm tổng quát",
        "subsystem": "Chẩn đoán hình ảnh & Thăm dò chức năng",
        "include": [r"\bsieu am\b"],
        "exclude": [],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-02", "BM-TC16-03", "BM-TC16-10", "BM-TC16-13"],
        "row_keywords": ["sieu am"],
    },
    {
        "family_id": "02",
        "tc14_num": "02",
        "label": "Máy điện tim (ECG)",
        "subsystem": "Chẩn đoán hình ảnh & Thăm dò chức năng",
        "include": [r"\bdien tim\b", r"\becg\b", r"\bcardico\b"],
        "exclude": [],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-02", "BM-TC16-03", "BM-TC16-10", "BM-TC16-13"],
        "row_keywords": ["dien tim", "ecg"],
    },
    {
        "family_id": "03",
        "tc14_num": "03",
        "label": "Tủ lạnh bảo quản vắc xin / thuốc",
        "subsystem": "Dây chuyền lạnh & Kho Dược",
        "include": [r"\btu lanh\b"],
        "exclude": [r"\bnhiet ke\b"],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-02", "BM-TC16-03", "BM-TC16-13"],
        "row_keywords": ["tu lanh", "day chuyen lanh"],
    },
    {
        "family_id": "04",
        "tc14_num": "04",
        "label": "Nồi hấp tiệt trùng",
        "subsystem": "Tiệt khuẩn & Vô trùng",
        "include": [r"\bnoi hap\b", r"\bautoclave\b"],
        "exclude": [r"\bhop hap\b", r"\bkep\b"],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-02", "BM-TC16-03", "BM-TC16-10", "BM-TC16-13"],
        "row_keywords": ["noi hap"],
    },
    {
        "family_id": "05",
        "tc14_num": "05",
        "label": "Máy tạo oxy",
        "subsystem": "Hồi sức & Cấp cứu",
        "include": [r"\bmay tao oxy\b", r"\btao oxy\b"],
        "exclude": [r"\bbinh oxy\b", r"\bdong ho oxy\b", r"\bvaly binh oxy\b"],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-02", "BM-TC16-03", "BM-TC16-13"],
        "row_keywords": ["tao oxy", "cap cuu"],
    },
    {
        "family_id": "06",
        "tc14_num": "06",
        "label": "Máy hút dịch cấp cứu",
        "subsystem": "Hồi sức & Cấp cứu",
        "include": [r"\bmay hut dich\b", r"\bmay hut dien\b", r"\bmay hut nhot\b", r"\bmay hut dam\b"],
        "exclude": [r"\bong hut\b", r"\bbong hut\b", r"\bbom hut sua\b"],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-02", "BM-TC16-03", "BM-TC16-13"],
        "row_keywords": ["hut dich", "cap cuu"],
    },
    {
        "family_id": "07",
        "tc14_num": "07",
        "label": "Tủ sấy khô tiệt khuẩn",
        "subsystem": "Tiệt khuẩn & Vô trùng",
        "include": [r"\btu say\b"],
        "exclude": [r"\bkep\b"],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-02"],
        "row_keywords": ["tu say", "tiet khuan"],
    },
    {
        "family_id": "08",
        "tc14_num": "08",
        "label": "Thiết bị theo dõi nhiệt độ, độ ẩm kho dược / dây chuyền lạnh",
        "subsystem": "Dây chuyền lạnh & Kho Dược",
        "include": [
            r"\bam ke\b",
            r"\bnhiet am ke\b",
            r"\btheo doi nhiet do\b",
            r"\bnhiet ke tu lanh\b",
            r"\bnhiet ke chuyen dung\b",
            r"\bberlinger\b",
        ],
        "exclude": [r"\bhau mon\b", r"\bthan nhiet\b"],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-02", "BM-TC16-03", "BM-TC16-10"],
        "row_keywords": ["nhiet am ke", "nhiet ke", "day chuyen lanh"],
    },
    {
        "family_id": "09",
        "tc14_num": "09",
        "label": "Máy đo SpO2 / Theo dõi bệnh nhân",
        "subsystem": "Hồi sức & Cấp cứu",
        "include": [r"\bspo2\b", r"\btheo doi benh nhan\b", r"\bnong do o xy\b", r"\bnong do oxy\b"],
        "exclude": [],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-03"],
        "row_keywords": ["spo2", "theo doi benh nhan"],
    },
    {
        "family_id": "10",
        "tc14_num": "10",
        "label": "Máy khí dung",
        "subsystem": "Khám chữa bệnh & YHCT",
        "include": [r"\bkhi dung\b", r"\bnebulizer\b"],
        "exclude": [],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-03"],
        "row_keywords": ["khi dung"],
    },
    {
        "family_id": "11",
        "tc14_num": "11",
        "label": "Máy đo đường huyết cá nhân",
        "subsystem": "Khám chữa bệnh & YHCT",
        "include": [r"\bduong huyet\b", r"\bcodefree\b"],
        "exclude": [],
        "tc14_general": [],
        "tc16_codes": [],
        "row_keywords": ["duong huyet"],
    },
    {
        "family_id": "12",
        "tc14_num": "12",
        "label": "Máy điện châm (Châm cứu)",
        "subsystem": "Khám chữa bệnh & YHCT",
        "include": [r"\bdien cham\b", r"\bmay cham cuu\b"],
        "exclude": [r"\bgiuong cham cuu\b"],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": [],
        "row_keywords": ["dien cham", "cham cuu"],
    },
    {
        "family_id": "13",
        "tc14_num": "13",
        "label": "Đèn hồng ngoại điều trị",
        "subsystem": "Khám chữa bệnh & YHCT",
        "include": [r"\bden hong ngoai\b", r"\bden kham benh hong ngoai\b"],
        "exclude": [r"\bthan nhiet\b"],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-03"],
        "row_keywords": ["den hong ngoai", "den kham"],
    },
    {
        "family_id": "14",
        "tc14_num": "14",
        "label": "Kính hiển vi",
        "subsystem": "Xét nghiệm",
        "include": [r"\bkinh hien vi\b", r"\bkinh hiem vi\b"],
        "exclude": [],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": [],
        "row_keywords": ["kinh hien vi"],
    },
    {
        "family_id": "15",
        "tc14_num": "15",
        "label": "Máy ly tâm",
        "subsystem": "Xét nghiệm",
        "include": [r"\bly tam\b"],
        "exclude": [],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": [],
        "row_keywords": ["ly tam"],
    },
    {
        "family_id": "16",
        "tc14_num": "16",
        "label": "Máy xét nghiệm nước tiểu",
        "subsystem": "Xét nghiệm",
        "include": [r"\bnuoc tieu\b"],
        "exclude": [r"\bbo tieu\b", r"\bvit dai\b"],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": [],
        "row_keywords": ["nuoc tieu", "xet nghiem"],
    },
    {
        "family_id": "17",
        "tc14_num": "17",
        "label": "Máy Doppler tim thai",
        "subsystem": "Chẩn đoán hình ảnh & Thăm dò chức năng",
        "include": [r"\bdoppler\b"],
        "exclude": [],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": [],
        "row_keywords": ["doppler"],
    },
    {
        "family_id": "18",
        "tc14_num": "18",
        "label": "Bóng bóp cấp cứu Ambu",
        "subsystem": "Hồi sức & Cấp cứu",
        "include": [r"\bbop bong\b", r"\bbong bop\b", r"\bambu\b"],
        "exclude": [],
        "tc14_general": ["BM-TC14-07"],
        "tc16_codes": ["BM-TC16-02"],
        "row_keywords": ["bong bop", "bop bong", "ambu", "cap cuu"],
    },
    {
        "family_id": "19",
        "tc14_num": None,
        "label": "Huyết áp kế các loại",
        "subsystem": "Đo lường y tế (Kiểm định)",
        "include": [r"\bhuyet ap\b"],
        "exclude": [],
        "tc14_general": [],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-02", "BM-TC16-03", "BM-TC16-10"],
        "row_keywords": ["huyet ap"],
    },
    {
        "family_id": "20",
        "tc14_num": None,
        "label": "Cân sức khỏe / Cân trẻ em / Cân sơ sinh",
        "subsystem": "Đo lường y tế (Kiểm định)",
        "include": [
            r"^can\b",
            r"\bcan dong ho\b",
            r"\bcan kham suc khoe\b",
            r"\bcan nhon hoa\b",
            r"\bcan so sinh\b",
            r"\bcan tre\b",
            r"\bcan treo\b",
            r"\bcan trong luong\b",
        ],
        "exclude": [r"\bcan dao\b", r"\bcang tay\b"],
        "tc14_general": [],
        "tc16_codes": ["BM-TC16-01", "BM-TC16-02", "BM-TC16-03", "BM-TC16-10"],
        "row_keywords": ["can suc khoe", "can tre em", "do luong"],
    },
]

_STOPWORDS = {
    "may", "thiet", "bi", "bo", "cai", "chiec", "he", "thong", "dung", "cu",
    "ly", "lich", "rieng", "tung", "sop", "quy", "trinh", "van", "hanh", "chuan",
    "so", "theo", "doi", "su", "ho", "bm", "tc14", "tc16", "ttbyt", "ttb",
    "2025", "2026", "2027", "langbiang", "lang", "biang", "da", "lat", "tram",
    "y", "te", "phuong", "docx", "pdf", "xlsx", "va", "cua", "cho", "cac", "loai",
    "co", "khong", "tu", "dong", "cam", "tay", "mini", "chuyen", "nghiep",
    "10", "01", "02", "03", "04", "05", "06", "07", "08", "09",
}


def normalize_vn(text: str) -> str:
    s = str(text or "").strip().replace("đ", "d").replace("Đ", "D")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.lower()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def classify_equipment_family(eq: dict[str, Any]) -> Optional[dict[str, Any]]:
    """Classify an equipment item into its canonical medical device family & subsystem."""
    raw = f"{eq.get('ten_thiet_bi', '')} {eq.get('chung_loai', '')} {eq.get('model', '')}"
    norm = normalize_vn(raw)
    if not norm:
        return None
    for fam in DEVICE_FAMILIES:
        if any(re.search(pat, norm) for pat in fam["exclude"]):
            continue
        if any(re.search(pat, norm) for pat in fam["include"]):
            return fam
    return None


def _extract_form_prefix_num(filename: str) -> Optional[str]:
    m = re.match(r"^(\d{2})_", str(filename or "").strip())
    return m.group(1) if m else None


def _meaningful_tokens(text: str) -> set[str]:
    norm = normalize_vn(text)
    tokens: set[str] = set()
    for t in norm.split():
        if t in _STOPWORDS:
            continue
        if len(t) <= 1:
            continue
        if t.isdigit() and len(t) <= 3:
            continue
        tokens.add(t)
    return tokens


def _extract_core_phrase(text: str) -> str:
    norm = normalize_vn(text)
    words = [w for w in norm.split() if w not in _STOPWORDS and not (w.isdigit() and len(w) <= 3)]
    return " ".join(words).strip()


def _resolve_form_category(f: dict[str, Any]) -> tuple[str, str]:
    """Return (display_category, slot) for a Tiêu chí 14 or 16 form."""
    gkey = f.get("group_key", "")
    code = (f.get("code") or "").upper()
    if gkey in PER_DEVICE_TC14_GROUPS:
        return PER_DEVICE_TC14_GROUPS[gkey]
    if code in TC14_GENERAL_CATEGORY_BY_CODE:
        return TC14_GENERAL_CATEGORY_BY_CODE[code]
    if code in TC16_CATEGORY_BY_CODE:
        return TC16_CATEGORY_BY_CODE[code]
    crit = (f.get("criterion") or "").lower()
    if crit == "tc16":
        return f"Chỉ tiêu 16 • {f.get('title') or code}", "tc16_bao_tri"
    return f.get("group_label") or "Biểu mẫu Tiêu chí", "other"


def _score_form_to_equipment(
    eq: dict[str, Any],
    form_title: str,
    form_filename: str,
    form_group_key: str,
    form_code: str = "",
    form_criterion: str = "",
    eq_family: Optional[dict[str, Any]] = None,
) -> tuple[float, str]:
    """Return (score 0..1, reason) indicating how well a TC14/TC16 form matches an equipment item."""
    is_per_device_group = form_group_key in PER_DEVICE_TC14_GROUPS
    doc_norm = normalize_vn(f"{form_title} {form_filename}")

    ma_ts = normalize_vn(eq.get("ma_tai_san", ""))
    serial = normalize_vn(eq.get("so_serial", ""))
    model = normalize_vn(eq.get("model", ""))

    # 1. Exact identifier match (asset code or serial)
    if ma_ts and len(ma_ts) >= 4 and ma_ts in doc_norm:
        return 1.0, f"Khớp chính xác mã tài sản ({eq.get('ma_tai_san')})"
    if serial and len(serial) >= 4 and serial in doc_norm:
        return 0.98, f"Khớp chính xác số Serial ({eq.get('so_serial')})"
    if model and len(model) >= 4 and model in doc_norm and is_per_device_group:
        return 0.94, f"Khớp Model ({eq.get('model')})"

    # 2. Canonical family classification (Phân hệ & Họ thiết bị chuẩn TC14 + TC16)
    fam = eq_family if eq_family is not None else classify_equipment_family(eq)
    code_up = (form_code or "").upper()

    if fam:
        # 2a. TC14 per-device Lý lịch / SOP / Sổ theo dõi (numbered 01..18)
        if form_group_key in (
            "Ly_Lich_Rieng_Tung_Thiet_Bi",
            "SOP_Rieng_Tung_Thiet_Bi 2027",
            "So_Theo_Doi_BM_TC14_10  2027",
        ):
            fnum = _extract_form_prefix_num(form_filename)
            if fam.get("tc14_num") and fnum == fam["tc14_num"]:
                return 0.96, f"Phân hệ {fam['subsystem']} • Chuẩn {fam['label']}"
            # Do not cross-match a classified device to a different numbered per-device form
            if fnum:
                return 0.0, ""

        # 2b. TC14 general per-device allocation form (e.g. BM-TC14-07)
        if code_up and code_up in fam.get("tc14_general", []):
            return 0.90, f"Trích lục TC14 ({code_up}) • Phân hệ {fam['subsystem']}"

        # 2c. TC16 maintenance / calibration / incident forms
        if code_up and code_up in fam.get("tc16_codes", []):
            return 0.92, f"Trích lục TC16 ({code_up}) • Phân hệ {fam['subsystem']}"

        # 2d. TC16-11 (Danh sách thiết bị hư hỏng): match damaged devices or old B&W ultrasound
        if code_up == "BM-TC16-11":
            st_norm = normalize_vn(eq.get("tinh_trang", ""))
            eq_norm = normalize_vn(eq.get("ten_thiet_bi", ""))
            if "hu hong" in st_norm or "can sua chua" in st_norm:
                return 0.90, f"Thiết bị đang {eq.get('tinh_trang')} (TC16-11)"
            if fam["family_id"] == "01" and ("trang den" in eq_norm or "den trang" in eq_norm):
                return 0.90, "Khớp danh mục thiết bị hư hỏng / đề xuất thanh lý (BM-TC16-11)"

    if not is_per_device_group:
        return 0.0, ""

    # Prevent fuzzy fallback from cross-matching non-matching items to canonical numbered TC14 forms (01..18)
    known_nums = {d["tc14_num"] for d in DEVICE_FAMILIES if d.get("tc14_num")}
    if form_group_key in (
        "Ly_Lich_Rieng_Tung_Thiet_Bi",
        "SOP_Rieng_Tung_Thiet_Bi 2027",
        "So_Theo_Doi_BM_TC14_10  2027",
    ):
        fnum = _extract_form_prefix_num(form_filename)
        if fnum in known_nums:
            return 0.0, ""

    # 3. Fallback phrase & token matching for newly added per-device forms not yet in DEVICE_FAMILIES
    eq_name = eq.get("ten_thiet_bi", "")
    eq_core = _extract_core_phrase(eq_name)
    doc_core = _extract_core_phrase(f"{form_title} {form_filename}")

    if eq_core and doc_core:
        if eq_core == doc_core:
            return 0.95, "Khớp chính xác tên thiết bị"
        if len(eq_core) >= 5 and (eq_core in doc_core or doc_core in eq_core):
            return 0.88, "Khớp cụm tên thiết bị"

    eq_tokens = _meaningful_tokens(f"{eq_name} {eq.get('chung_loai', '')} {eq.get('model', '')}")
    doc_tokens = _meaningful_tokens(f"{form_title} {form_filename}")
    if not eq_tokens or not doc_tokens:
        return 0.0, ""

    common = eq_tokens & doc_tokens
    if not common:
        return 0.0, ""

    dice = (2.0 * len(common)) / (len(eq_tokens) + len(doc_tokens))
    coverage_doc = len(common) / len(doc_tokens)
    coverage_eq = len(common) / len(eq_tokens)

    if len(common) >= 2 and (dice >= 0.52 or coverage_doc >= 0.75 or coverage_eq >= 0.75):
        score = min(0.86, max(dice, coverage_doc * 0.85))
        return round(score, 2), f"Khớp từ khóa thiết bị ({', '.join(sorted(common)[:4])})"

    if len(common) == 1:
        only = next(iter(common))
        if len(only) >= 5 and (coverage_doc >= 0.5 or coverage_eq >= 0.5):
            return 0.65, f"Khớp từ khóa đặc trưng ({only})"

    return 0.0, ""


def _score_voucher_to_equipment(eq: dict[str, Any], doc: dict[str, Any]) -> tuple[float, str]:
    eq_ct = normalize_vn(eq.get("so_chung_tu", ""))
    doc_ct = normalize_vn(doc.get("so_chung_tu", ""))
    if eq_ct and doc_ct and len(eq_ct) >= 3 and (eq_ct == doc_ct or eq_ct in doc_ct or doc_ct in eq_ct):
        return 1.0, f"Khớp số chứng từ ({eq.get('so_chung_tu')})"

    ocr_text = normalize_vn(doc.get("ket_qua_ocr_json", ""))
    if not ocr_text:
        return 0.0, ""

    ma_ts = normalize_vn(eq.get("ma_tai_san", ""))
    serial = normalize_vn(eq.get("so_serial", ""))
    if ma_ts and len(ma_ts) >= 4 and ma_ts in ocr_text:
        return 0.95, f"Tìm thấy mã TS ({eq.get('ma_tai_san')}) trong chứng từ"
    if serial and len(serial) >= 5 and serial in ocr_text:
        return 0.92, f"Tìm thấy số Serial ({eq.get('so_serial')}) trong chứng từ"
    return 0.0, ""


def list_all_syncable_dossiers(conn: sqlite3.Connection, fiscal_year: Optional[int] = None) -> list[dict[str, Any]]:
    """Return the full catalog of dossiers (Tiêu chí 14/16 forms + uploaded voucher documents)."""
    catalog: list[dict[str, Any]] = []

    for f in discover_forms():
        cat_label, slot = _resolve_form_category(f)
        catalog.append({
            "source_type": "tieuchi_form",
            "source_key": f["form_id"],
            "criterion": f.get("criterion", ""),
            "doc_category": cat_label,
            "slot": slot,
            "doc_code": f.get("code", ""),
            "doc_title": f.get("title", f.get("filename", "")),
            "filename": f.get("filename", ""),
            "file_type": f.get("file_type", ""),
            "group_key": f.get("group_key", ""),
            "file_url": f"/api/public/tieuchi-forms/{f['form_id']}/download",
            "preview_url": f"/api/public/tieuchi-forms/{f['form_id']}/preview",
        })

    where = "WHERE fiscal_year = ?" if fiscal_year else ""
    params = (fiscal_year,) if fiscal_year else ()
    voucher_rows = conn.execute(
        f"SELECT * FROM tai_lieu_chung_tu {where} ORDER BY id DESC",
        params,
    ).fetchall()
    for r in voucher_rows:
        d = dict(r)
        catalog.append({
            "source_type": "chung_tu",
            "source_key": str(d["id"]),
            "criterion": "chung_tu",
            "doc_category": d.get("loai_tai_lieu") or "Chứng từ / Hóa đơn",
            "slot": "chung_tu",
            "doc_code": d.get("so_chung_tu") or f"CT-{d['id']}",
            "doc_title": d.get("ten_file_goc") or f"Chứng từ #{d['id']}",
            "filename": d.get("ten_file_goc") or "",
            "file_type": (d.get("ten_file_goc") or "").rsplit(".", 1)[-1].lower() if "." in (d.get("ten_file_goc") or "") else "",
            "group_key": "tai_lieu_chung_tu",
            "file_url": d.get("duong_dan") or "",
            "preview_url": d.get("duong_dan") or "",
            "so_chung_tu": d.get("so_chung_tu") or "",
            "ket_qua_ocr_json": d.get("ket_qua_ocr_json") or "",
        })

    return catalog


def sync_dossiers_to_equipment(
    conn: sqlite3.Connection,
    fiscal_year: int = 2026,
    diem_tram_id: Optional[int] = None,
    equipment_ids: Optional[list[int]] = None,
    actor: str = "system",
) -> dict[str, Any]:
    """Automatically classify by subsystem and sync all TC14 + TC16 dossiers to exact equipment records."""
    where: list[str] = []
    params: list[Any] = []
    if equipment_ids:
        placeholders = ",".join("?" for _ in equipment_ids)
        where.append(f"id IN ({placeholders})")
        params.extend(equipment_ids)
    else:
        where.append("fiscal_year = ?")
        params.append(fiscal_year)
        if diem_tram_id is not None:
            where.append("diem_tram_id = ?")
            params.append(diem_tram_id)

    where_sql = ("WHERE " + " AND ".join(where)) if where else ""
    eq_rows = conn.execute(f"SELECT * FROM thiet_bi {where_sql} ORDER BY id ASC", params).fetchall()
    if not eq_rows:
        return {
            "equipment_count": 0,
            "matched_equipment": 0,
            "total_links": 0,
            "new_links": 0,
            "tc14_links": 0,
            "tc16_links": 0,
            "by_subsystem": {},
        }

    forms = discover_forms()
    voucher_rows = conn.execute(
        "SELECT * FROM tai_lieu_chung_tu WHERE fiscal_year = ? OR fiscal_year IS NULL",
        (fiscal_year,),
    ).fetchall()
    vouchers = [dict(v) for v in voucher_rows]

    ts = now_iso()
    matched_equipment = 0
    total_links = 0
    new_links = 0
    tc14_links = 0
    tc16_links = 0
    by_subsystem: dict[str, int] = {}

    for row in eq_rows:
        eq = dict(row)
        if eq.get("so_chung_tu_enc"):
            eq["so_chung_tu"] = decrypt_sensitive(eq["so_chung_tu_enc"]) or eq.get("so_chung_tu", "")
        eq_id = int(eq["id"])
        fam = classify_equipment_family(eq)

        # Preserve manual links and manual exclusions
        existing_rows = conn.execute(
            "SELECT source_type, source_key, is_manual, is_excluded FROM thiet_bi_ho_so_dong_bo WHERE thiet_bi_id = ?",
            (eq_id,),
        ).fetchall()
        excluded_keys = {(r["source_type"], r["source_key"]) for r in existing_rows if r["is_excluded"]}
        manual_keys = {(r["source_type"], r["source_key"]) for r in existing_rows if r["is_manual"] and not r["is_excluded"]}

        # Remove stale auto-synced rows before re-inserting fresh matches
        conn.execute(
            "DELETE FROM thiet_bi_ho_so_dong_bo WHERE thiet_bi_id = ? AND is_manual = 0 AND is_excluded = 0",
            (eq_id,),
        )

        eq_link_count = len(manual_keys)

        # 1. Match Tiêu chí 14 & Tiêu chí 16 forms
        for f in forms:
            key = ("tieuchi_form", f["form_id"])
            if key in excluded_keys or key in manual_keys:
                continue
            score, reason = _score_form_to_equipment(
                eq,
                f["title"],
                f["filename"],
                f["group_key"],
                form_code=f.get("code", ""),
                form_criterion=f.get("criterion", ""),
                eq_family=fam,
            )
            if score >= 0.55:
                cat_label, _ = _resolve_form_category(f)
                conn.execute(
                    """
                    INSERT OR REPLACE INTO thiet_bi_ho_so_dong_bo (
                        thiet_bi_id, source_type, source_key, doc_category, doc_code,
                        doc_title, filename, file_url, match_score, match_reason,
                        is_manual, is_excluded, synced_by, synced_at
                    ) VALUES (?, 'tieuchi_form', ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, ?, ?)
                    """,
                    (
                        eq_id,
                        f["form_id"],
                        cat_label,
                        f.get("code", ""),
                        f.get("title", f.get("filename", "")),
                        f.get("filename", ""),
                        f"/api/public/tieuchi-forms/{f['form_id']}/download",
                        score,
                        reason,
                        actor,
                        ts,
                    ),
                )
                eq_link_count += 1
                new_links += 1
                if f.get("criterion") == "tc16":
                    tc16_links += 1
                else:
                    tc14_links += 1

        # 2. Match uploaded OCR / voucher documents
        for v in vouchers:
            key = ("chung_tu", str(v["id"]))
            if key in excluded_keys or key in manual_keys:
                continue
            score, reason = _score_voucher_to_equipment(eq, v)
            if score >= 0.8:
                conn.execute(
                    """
                    INSERT OR REPLACE INTO thiet_bi_ho_so_dong_bo (
                        thiet_bi_id, source_type, source_key, doc_category, doc_code,
                        doc_title, filename, file_url, match_score, match_reason,
                        is_manual, is_excluded, synced_by, synced_at
                    ) VALUES (?, 'chung_tu', ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, ?, ?)
                    """,
                    (
                        eq_id,
                        str(v["id"]),
                        v.get("loai_tai_lieu") or "Chứng từ / Hóa đơn",
                        v.get("so_chung_tu") or f"CT-{v['id']}",
                        v.get("ten_file_goc") or f"Chứng từ #{v['id']}",
                        v.get("ten_file_goc") or "",
                        v.get("duong_dan") or "",
                        score,
                        reason,
                        actor,
                        ts,
                    ),
                )
                eq_link_count += 1
                new_links += 1

        if eq_link_count > 0:
            matched_equipment += 1
            total_links += eq_link_count
            sub_name = fam["subsystem"] if fam else "Khác"
            by_subsystem[sub_name] = by_subsystem.get(sub_name, 0) + 1

        # Stamp QR sync timestamp
        conn.execute(
            "UPDATE thiet_bi SET qr_generated_at = ? WHERE id = ?",
            (ts, eq_id),
        )

    return {
        "equipment_count": len(eq_rows),
        "matched_equipment": matched_equipment,
        "total_links": total_links,
        "new_links": new_links,
        "tc14_links": tc14_links,
        "tc16_links": tc16_links,
        "by_subsystem": by_subsystem,
        "synced_at": ts,
    }


def get_synced_dossiers_for_equipment(conn: sqlite3.Connection, equip_id: int) -> list[dict[str, Any]]:
    rows = conn.execute(
        """
        SELECT * FROM thiet_bi_ho_so_dong_bo
        WHERE thiet_bi_id = ? AND is_excluded = 0
        ORDER BY is_manual DESC, doc_category ASC, match_score DESC, id ASC
        """,
        (equip_id,),
    ).fetchall()
    items: list[dict[str, Any]] = []
    for r in rows:
        d = dict(r)
        if d["source_type"] == "tieuchi_form":
            d["preview_url"] = f"/api/public/tieuchi-forms/{d['source_key']}/preview?equip_id={equip_id}"
            d["download_url"] = f"/api/public/tieuchi-forms/{d['source_key']}/download"
        else:
            d["preview_url"] = d.get("file_url") or ""
            d["download_url"] = d.get("file_url") or ""
        items.append(d)
    return items


def build_reconciliation_info(
    equip_id: int,
    fiscal_year: int,
    direct_docs: list[dict[str, Any]],
    synced_docs: list[dict[str, Any]],
    maint_count: int = 0,
    subsystem: str = "",
    family_label: str = "",
) -> dict[str, Any]:
    """Compute dossier reconciliation checklist & verification code for an equipment item."""
    has_ly_lich = False
    has_sop = False
    has_so_theo_doi = False
    has_tc16 = maint_count > 0
    has_chung_tu = False

    for d in synced_docs:
        cat = (d.get("doc_category") or "").lower()
        code = (d.get("doc_code") or "").lower()
        if "lý lịch" in cat or code.startswith("ll-"):
            has_ly_lich = True
        elif "sop" in cat or "vận hành" in cat or code.startswith("sop-"):
            has_sop = True
        elif "sổ theo dõi" in cat or "tc14-10" in code:
            has_so_theo_doi = True
        elif "chỉ tiêu 16" in cat or "tc16" in code or "bảo trì" in cat or "kiểm định" in cat:
            has_tc16 = True
        else:
            has_chung_tu = True

    for d in direct_docs:
        cat = (d.get("loai_tai_lieu") or "").lower()
        if "lý lịch" in cat:
            has_ly_lich = True
        elif "hướng dẫn" in cat or "sop" in cat:
            has_sop = True
        elif "kiểm định" in cat or "hiệu chuẩn" in cat or "bảo dưỡng" in cat or "bảo trì" in cat:
            has_tc16 = True
        else:
            has_chung_tu = True

    checks = [
        ("LL", "Lý lịch máy (TC14)", has_ly_lich),
        ("SOP", "Quy trình vận hành (SOP)", has_sop),
        ("Sổ", "Sổ theo dõi sử dụng (TC14-10)", has_so_theo_doi),
        ("TC16", "Bảo trì / Kiểm định (TC16)", has_tc16),
        ("CT/TL", "Chứng từ & Phân công", has_chung_tu),
    ]
    done_count = sum(1 for _, _, ok in checks if ok)
    total_docs = len(direct_docs) + len(synced_docs)
    reconcile_code = f"DS-{fiscal_year}-{equip_id:04d}-{total_docs}HS"

    flags = [f"{short}{'✓' if ok else '✗'}" for short, _, ok in checks[:4]]
    compact_flags = " ".join(flags)
    label_summary = f"ĐS: {total_docs}HS [{compact_flags}]"

    return {
        "reconcile_code": reconcile_code,
        "subsystem": subsystem,
        "family_label": family_label,
        "total_docs": total_docs,
        "synced_count": len(synced_docs),
        "direct_count": len(direct_docs),
        "maint_count": maint_count,
        "done_count": done_count,
        "total_checks": len(checks),
        "is_complete": done_count >= 3,
        "has_ly_lich": has_ly_lich,
        "has_sop": has_sop,
        "has_so_theo_doi": has_so_theo_doi,
        "has_bao_duong": has_tc16,
        "has_tc16": has_tc16,
        "has_chung_tu": has_chung_tu,
        "checks": [{"short": s, "label": l, "ok": ok} for s, l, ok in checks],
        "label_summary": label_summary,
    }


def get_equipment_reconciliation_map(
    conn: sqlite3.Connection, equip_ids: list[int]
) -> dict[int, dict[str, Any]]:
    """Batch-compute reconciliation info for a list of equipment IDs."""
    if not equip_ids:
        return {}
    placeholders = ",".join("?" for _ in equip_ids)

    eq_rows = conn.execute(
        f"SELECT id, fiscal_year, ten_thiet_bi, chung_loai, model, ho_so_dinh_kem_json FROM thiet_bi WHERE id IN ({placeholders})",
        equip_ids,
    ).fetchall()
    sync_rows = conn.execute(
        f"SELECT * FROM thiet_bi_ho_so_dong_bo WHERE thiet_bi_id IN ({placeholders}) AND is_excluded = 0",
        equip_ids,
    ).fetchall()
    maint_rows = conn.execute(
        f"SELECT thiet_bi_id, COUNT(*) AS cnt FROM bao_tri WHERE thiet_bi_id IN ({placeholders}) GROUP BY thiet_bi_id",
        equip_ids,
    ).fetchall()

    sync_by_eq: dict[int, list[dict[str, Any]]] = {eid: [] for eid in equip_ids}
    for r in sync_rows:
        sync_by_eq.setdefault(int(r["thiet_bi_id"]), []).append(dict(r))

    maint_by_eq = {int(r["thiet_bi_id"]): int(r["cnt"]) for r in maint_rows}

    result: dict[int, dict[str, Any]] = {}
    for r in eq_rows:
        rd = dict(r)
        eid = int(rd["id"])
        fam = classify_equipment_family(rd)
        try:
            direct_docs = json.loads(rd["ho_so_dinh_kem_json"] or "[]")
        except Exception:
            direct_docs = []
        result[eid] = build_reconciliation_info(
            equip_id=eid,
            fiscal_year=int(rd["fiscal_year"] or 2026),
            direct_docs=direct_docs,
            synced_docs=sync_by_eq.get(eid, []),
            maint_count=maint_by_eq.get(eid, 0),
            subsystem=fam["subsystem"] if fam else "",
            family_label=fam["label"] if fam else "",
        )
    return result


def _extract_matching_rows_for_equipment(
    blocks: list[dict[str, Any]],
    eq: dict[str, Any],
    fam: Optional[dict[str, Any]],
) -> list[dict[str, Any]]:
    """For multi-device TC14/TC16 table forms, extract the exact row(s) matching this equipment."""
    keywords: list[str] = []
    if fam:
        keywords.extend(fam.get("row_keywords", []))
    eq_core = _extract_core_phrase(eq.get("ten_thiet_bi", ""))
    if eq_core and len(eq_core) >= 4:
        keywords.append(eq_core)
    ma_ts = normalize_vn(eq.get("ma_tai_san", ""))
    if ma_ts and len(ma_ts) >= 4:
        keywords.append(ma_ts)

    if not keywords:
        return []

    extracted_tables: list[dict[str, Any]] = []
    for blk in blocks:
        if blk.get("type") != "table" or blk.get("role") in ("header", "signature") or blk.get("is_key_value"):
            continue
        rows = blk.get("rows") or []
        if len(rows) < 2:
            continue
        header_rows = int(blk.get("header_rows") or 1)
        headers = rows[:header_rows]
        matched_rows: list[list[str]] = []
        for r in rows[header_rows:]:
            row_norm = normalize_vn(" ".join(str(c or "") for c in r))
            if any(kw in row_norm for kw in keywords):
                matched_rows.append(r)
        if matched_rows and len(matched_rows) < len(rows) - header_rows:
            extracted_tables.append({
                "headers": headers,
                "rows": matched_rows,
            })
    return extracted_tables


def render_tieuchi_form_preview_html(
    form_id: str,
    conn: sqlite3.Connection,
    fiscal_year: int = 2026,
    equip_id: Optional[int] = None,
) -> Optional[str]:
    """Render a Tiêu chí DOCX/XLSX dossier as clean mobile-friendly HTML for QR viewing.
    When equip_id is provided, displays the equipment's exact identity banner and extracts
    the machine-specific rows from multi-device TC14/TC16 tables.
    """
    meta = get_form_meta(form_id)
    if not meta:
        return None
    ft = meta.get("file_type", "docx")
    if ft == "pdf":
        return None

    skey = form_id if fiscal_year == 2026 else f"{fiscal_year}::{form_id}"
    row = conn.execute(
        "SELECT data_json FROM tieuchi_forms WHERE form_id = ? AND fiscal_year = ?",
        (skey, fiscal_year),
    ).fetchone()
    if not row:
        row = conn.execute(
            "SELECT data_json FROM tieuchi_forms WHERE form_id = ? ORDER BY fiscal_year DESC LIMIT 1",
            (form_id,),
        ).fetchone()

    struct = json.loads(row["data_json"]) if row else parse_form_file(meta)

    eq_banner_html = ""
    excerpt_html = ""
    if equip_id is not None:
        eq_row = conn.execute(
            """
            SELECT tb.*, dt.ten_diem_tram
            FROM thiet_bi tb
            LEFT JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            WHERE tb.id = ?
            """,
            (equip_id,),
        ).fetchone()
        if eq_row:
            eq = dict(eq_row)
            fam = classify_equipment_family(eq)
            cat_label, _ = _resolve_form_category(meta)
            sub_txt = fam["subsystem"] if fam else "Thiết bị y tế"
            eq_banner_html = f"""
            <div class="eq-banner">
              <div class="eq-banner-head">
                <span>🎯 HỒ SƠ CHUẨN ĐỒNG BỘ RIÊNG CHO THIẾT BỊ</span>
                <span class="eq-pill">{html.escape(cat_label)}</span>
              </div>
              <div class="eq-banner-grid">
                <div><strong>Tên máy:</strong> {html.escape(eq.get("ten_thiet_bi") or "")}</div>
                <div><strong>Mã tài sản:</strong> <code>{html.escape(eq.get("ma_tai_san") or "—")}</code></div>
                <div><strong>Model / Serial:</strong> {html.escape(eq.get("model") or "—")} / {html.escape(eq.get("so_serial") or "—")}</div>
                <div><strong>Điểm trạm / Vị trí:</strong> {html.escape(eq.get("ten_diem_tram") or "")}{(" — " + html.escape(eq.get("vi_tri_su_dung"))) if eq.get("vi_tri_su_dung") else ""}</div>
                <div><strong>Phân hệ chuẩn:</strong> <span class="eq-sub">{html.escape(sub_txt)}</span></div>
                <div><strong>Tình trạng:</strong> {html.escape(eq.get("tinh_trang") or "—")}</div>
              </div>
            </div>
            """

            if ft == "docx":
                excerpts = _extract_matching_rows_for_equipment(struct.get("blocks", []), eq, fam)
                if excerpts:
                    ex_parts: list[str] = []
                    for ex in excerpts:
                        r_html = []
                        for h_row in ex["headers"]:
                            ths = "".join(f"<th>{html.escape(str(c or '')).replace(chr(10), '<br/>')}</th>" for c in h_row)
                            r_html.append(f"<tr>{ths}</tr>")
                        for d_row in ex["rows"]:
                            tds = "".join(f"<td>{html.escape(str(c or '')).replace(chr(10), '<br/>')}</td>" for c in d_row)
                            r_html.append(f'<tr class="hl-row">{tds}</tr>')
                        ex_parts.append(f'<div class="tbl-scroll"><table class="doc-tbl">{"".join(r_html)}</table></div>')
                    excerpt_html = f"""
                    <div class="excerpt-box">
                      <div class="excerpt-title">📌 Trích lục chuẩn tách riêng cho thiết bị này ({html.escape(meta.get("code") or "")})</div>
                      {"".join(ex_parts)}
                    </div>
                    <div class="full-doc-label">📑 Toàn văn biểu mẫu gốc tham chiếu:</div>
                    """

    parts: list[str] = []
    if ft == "docx":
        for blk in struct.get("blocks", []):
            btype = blk.get("type")
            if btype == "paragraph":
                txt = html.escape(blk.get("text", "")).replace("\n", "<br/>")
                if not txt.strip():
                    continue
                align = blk.get("align", "left")
                weight = "700" if blk.get("bold") else "400"
                style = f"text-align:{align}; font-weight:{weight}; margin:4px 0;"
                parts.append(f'<p style="{style}">{txt}</p>')
            elif btype == "table":
                rows_html = []
                is_header_tbl = blk.get("role") in ("header", "signature")
                for r_idx, r_cells in enumerate(blk.get("rows", [])):
                    tag = "th" if (r_idx == 0 and not is_header_tbl) else "td"
                    tds = "".join(
                        f"<{tag}>{html.escape(str(c or '')).replace(chr(10), '<br/>')}</{tag}>"
                        for c in r_cells
                    )
                    rows_html.append(f"<tr>{tds}</tr>")
                cls = "doc-tbl plain" if is_header_tbl else "doc-tbl"
                parts.append(f'<div class="tbl-scroll"><table class="{cls}">{"".join(rows_html)}</table></div>')
    elif ft == "xlsx":
        for sh in struct.get("sheets", []):
            parts.append(f"<h3>{html.escape(sh.get('name', 'Sheet'))}</h3>")
            rows_html = []
            for r_idx, r_cells in enumerate(sh.get("rows", [])):
                tag = "th" if r_idx == 0 else "td"
                tds = "".join(f"<{tag}>{html.escape(str(c or ''))}</{tag}>" for c in r_cells)
                rows_html.append(f"<tr>{tds}</tr>")
            parts.append(f'<div class="tbl-scroll"><table class="doc-tbl">{"".join(rows_html)}</table></div>')

    title = html.escape(meta.get("title") or meta.get("filename") or "Hồ sơ thiết bị")
    body = "\n".join(parts) or "<p>Không có nội dung hiển thị.</p>"
    return f"""<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{title}</title>
  <style>
    body {{ font-family: "Times New Roman", Times, Georgia, serif; margin: 0; padding: 14px; background: #fff; color: #0f172a; font-size: 15px; line-height: 1.5; }}
    .doc-bar {{ font-family: "Segoe UI", Arial, sans-serif; display: flex; justify-content: space-between; align-items: center; gap: 8px; padding: 8px 12px; background: #f1f5f9; border: 1px solid #cbd5e1; border-radius: 8px; margin-bottom: 12px; font-size: 12.5px; }}
    .doc-bar a {{ color: #0f4c81; font-weight: 700; text-decoration: none; }}
    .eq-banner {{ font-family: "Segoe UI", Arial, sans-serif; background: #f0f9ff; border: 1.5px solid #0284c7; border-radius: 10px; padding: 10px 14px; margin-bottom: 14px; font-size: 13px; }}
    .eq-banner-head {{ display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 6px; font-weight: 700; color: #0f4c81; margin-bottom: 8px; }}
    .eq-pill {{ background: #0f4c81; color: #fff; padding: 2px 9px; border-radius: 999px; font-size: 11.5px; font-weight: 600; }}
    .eq-banner-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 4px 14px; color: #1e293b; }}
    .eq-sub {{ color: #0d9488; font-weight: 700; }}
    .excerpt-box {{ font-family: "Segoe UI", Arial, sans-serif; background: #f0fdf4; border: 1.5px solid #16a34a; border-radius: 10px; padding: 10px 12px; margin-bottom: 14px; }}
    .excerpt-title {{ font-weight: 700; color: #15803d; font-size: 13.5px; margin-bottom: 6px; }}
    .hl-row td {{ background: #dcfce7; font-weight: 600; }}
    .full-doc-label {{ font-family: "Segoe UI", Arial, sans-serif; font-size: 12.5px; font-weight: 700; color: #475569; margin: 10px 0 6px; border-bottom: 1px dashed #cbd5e1; padding-bottom: 4px; }}
    .tbl-scroll {{ overflow-x: auto; margin: 8px 0 12px; }}
    .doc-tbl {{ width: 100%; border-collapse: collapse; font-size: 13.5px; }}
    .doc-tbl th, .doc-tbl td {{ border: 1px solid #94a3b8; padding: 5px 7px; vertical-align: top; }}
    .doc-tbl th {{ background: #f1f5f9; font-weight: 700; }}
    .doc-tbl.plain th, .doc-tbl.plain td {{ border: none; text-align: center; background: transparent; }}
  </style>
</head>
<body>
  <div class="doc-bar">
    <span>📄 <strong>{title}</strong></span>
    <a href="/api/public/tieuchi-forms/{html.escape(form_id)}/download">⬇️ Tải file gốc</a>
  </div>
  {eq_banner_html}
  {excerpt_html}
  {body}
</body>
</html>"""
