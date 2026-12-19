import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = Path(os.environ.get("TTBYT_DATA_DIR", BASE_DIR / "data"))
UPLOAD_DIR = Path(os.environ.get("TTBYT_UPLOAD_DIR", BASE_DIR / "uploads"))
DB_PATH = Path(os.environ.get("TTBYT_DB_PATH", DATA_DIR / "ttbyt_langbiang.db"))
SECRET_KEY_PATH = DATA_DIR / ".secret_key"
FERNET_KEY_PATH = DATA_DIR / ".fernet_key"

TEMPLATES_DIR = BASE_DIR / "app" / "templates"
STATIC_DIR = BASE_DIR / "static"

GOVERNING_BODY = "ỦY BAN NHÂN DÂN PHƯỜNG LANGBIANG – ĐÀ LẠT"
ORGANIZATION_NAME = "TRẠM Y TẾ PHƯỜNG LANGBIANG – ĐÀ LẠT"
QUOC_HIEU = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"
TIEU_NGU = "Độc lập - Tự do - Hạnh phúc"
PERSON_IN_CHARGE = "Đặng Thị Quyên"
ACCOUNTANT_NAME = "Nguyễn Thụy Anh Thư"
DEPUTY_DIRECTOR_TITLE = "Phó Giám đốc"
APP_TITLE = "Hệ thống Quản lý Trang thiết bị Y tế & Tài sản"

VALID_STATUSES = [
    "Đang sử dụng tốt",
    "Đang sử dụng nhưng cần sửa chữa",
    "Hư hỏng",
    "Không còn nhu cầu sử dụng",
    "Chờ thanh lý",
    "Đã thanh lý",
    "Đang bảo dưỡng",
]

IN_USE_STATUSES = {
    "Đang sử dụng tốt",
    "Đang sử dụng nhưng cần sửa chữa",
    "Đang bảo dưỡng",
}

EQUIPMENT_GROUPS = [
    "Thiết bị chẩn đoán hình ảnh",
    "Thiết bị xét nghiệm",
    "Thiết bị hồi sức - cấp cứu",
    "Thiết bị khám chữa bệnh thông thường",
    "Thiết bị tiêm chủng - dây chuyền lạnh",
    "Thiết bị sản - nhi",
    "Tài sản văn phòng - CNTT",
    "Phương tiện - Hạ tầng kỹ thuật",
    "Khác",
]

FUNDING_SOURCES = [
    "Ngân sách nhà nước",
    "Chương trình mục tiêu y tế",
    "Quỹ phát triển hoạt động sự nghiệp",
    "Viện trợ / Tài trợ",
    "Nguồn thu dịch vụ",
    "Khác",
]

ROLES = {
    "admin": "Quản trị viên (Trưởng trạm)",
    "manager": "Cán bộ quản lý tài sản / Kế toán",
    "viewer": "Nhân viên điểm trạm (Chỉ xem)",
}

ALLOWED_UPLOAD_EXTENSIONS = {
    ".jpg", ".jpeg", ".png", ".bmp", ".webp",
    ".pdf", ".xlsx", ".xls", ".csv", ".docx", ".doc",
}

DOSSIER_STATUSES = [
    "Còn thiếu",
    "Đang thực hiện",
    "Chờ ký",
    "Đã hoàn thiện",
    "Đã phê duyệt",
]

DEFAULT_DOSSIER_CATEGORIES = [
    ("HS-TTBYT", "Hồ sơ quản lý trang thiết bị y tế", "Trang thiết bị", "Quản lý danh mục, lý lịch, tình trạng trang thiết bị y tế toàn trạm", ["BM-TC14-01", "BM-TC14-05", "BM-TC14-10"]),
    ("HS-MUASAM", "Hồ sơ mua sắm, tiếp nhận trang thiết bị", "Trang thiết bị", "Hồ sơ đề xuất, hóa đơn, biên bản kiểm nhập, phiếu nhập kho C30-HD", ["BM-KN/TTBYT", "C30-HD"]),
    ("HS-KIEMKE-TB", "Hồ sơ kiểm kê trang thiết bị", "Trang thiết bị", "Biên bản kiểm kê tài sản cố định, công cụ dụng cụ C53-HD", ["BM-TC14-04", "C53-HD"]),
    ("HS-BANGIAO", "Hồ sơ bàn giao, điều chuyển thiết bị", "Trang thiết bị", "Biên bản bàn giao, phiếu xuất kho C31-HD, điều chuyển giữa 3 điểm trạm", ["BM-BG/TTBYT", "BM-DC/TTBYT", "C31-HD"]),
    ("HS-BAOTRI", "Hồ sơ bảo trì, bảo dưỡng, sửa chữa", "Bảo trì & Kỹ thuật", "Kế hoạch bảo trì, lịch bảo dưỡng, nhật ký sửa chữa, nghiệm thu", ["BM-TC16-01", "BM-TC16-02", "BM-TC16-05", "BM-TC16-06"]),
    ("HS-KIEMDINH", "Hồ sơ kiểm định, hiệu chuẩn", "Bảo trì & Kỹ thuật", "Giấy chứng nhận kiểm định, hiệu chuẩn thiết bị y tế định kỳ", ["BM-TC16-10"]),
    ("HS-THANHLY", "Hồ sơ thanh lý, xử lý thiết bị", "Trang thiết bị", "Biên bản đề xuất thanh lý, quyết định thanh lý, phương án xử lý", ["BM-TL/TTBYT", "BM-TC16-11", "BM-TC16-13"]),
    ("HS-BAOCAO", "Hồ sơ báo cáo chuyên môn", "Báo cáo & Minh chứng", "Báo cáo chuyên môn định kỳ tháng, quý, năm gửi Trung tâm Y tế / Sở Y tế", ["BC-CM"]),
    ("HS-TC4-2026", "Hồ sơ minh chứng Tiêu chí 4 năm 2026", "Báo cáo & Minh chứng", "Bộ hồ sơ minh chứng Tiêu chí 4 (Chỉ tiêu 14, Chỉ tiêu 16) năm 2026", ["BM-TC14-01", "BM-TC14-04", "BM-TC16-01", "BM-TC16-02"]),
    ("HS-HANHCHINH", "Hồ sơ hành chính khác", "Hành chính", "Quyết định phân công, quy trình SOP, tập huấn, văn bản hành chính khác", ["BM-TC14-06", "BM-TC14-09"]),
]

def ensure_directories() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    (UPLOAD_DIR / "images").mkdir(parents=True, exist_ok=True)
    (UPLOAD_DIR / "documents").mkdir(parents=True, exist_ok=True)
    (UPLOAD_DIR / "maintenance").mkdir(parents=True, exist_ok=True)
    (UPLOAD_DIR / "disposal").mkdir(parents=True, exist_ok=True)
    (UPLOAD_DIR / "ocr_imports").mkdir(parents=True, exist_ok=True)
    (UPLOAD_DIR / "dossiers").mkdir(parents=True, exist_ok=True)
    (UPLOAD_DIR / "templates").mkdir(parents=True, exist_ok=True)
    (UPLOAD_DIR / "generated_forms").mkdir(parents=True, exist_ok=True)
