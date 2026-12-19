import json
import re
import sqlite3
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Generator, Optional

from app.config import (
    BASE_DIR,
    DB_PATH,
    DEFAULT_DOSSIER_CATEGORIES,
    PERSON_IN_CHARGE,
    ensure_directories,
)
from app.security import hash_password


def now_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def get_db_path() -> Path:
    return Path(DB_PATH)


def get_connection(db_path: Optional[Path] = None) -> sqlite3.Connection:
    ensure_directories()
    target = Path(db_path) if db_path else get_db_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(target), check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.execute("PRAGMA journal_mode = WAL;")
    return conn


@contextmanager
def db_session(db_path: Optional[Path] = None) -> Generator[sqlite3.Connection, None, None]:
    conn = get_connection(db_path)
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db(db_path: Optional[Path] = None) -> None:
    with db_session(db_path) as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS diem_tram (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ma_diem_tram TEXT NOT NULL UNIQUE,
                ten_diem_tram TEXT NOT NULL,
                dia_chi TEXT DEFAULT '',
                ghi_chu TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL UNIQUE,
                password_hash TEXT NOT NULL,
                full_name TEXT NOT NULL,
                role TEXT NOT NULL CHECK (role IN ('admin', 'manager', 'viewer')),
                diem_tram_id INTEGER NULL REFERENCES diem_tram(id) ON DELETE SET NULL,
                is_active INTEGER NOT NULL DEFAULT 1,
                must_change_password INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS thiet_bi (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ma_tai_san TEXT NOT NULL,
                fiscal_year INTEGER NOT NULL DEFAULT 2026,
                ten_thiet_bi TEXT NOT NULL,
                nhom_thiet_bi TEXT NOT NULL DEFAULT 'Khác',
                chung_loai TEXT DEFAULT '',
                hang_san_xuat TEXT DEFAULT '',
                model TEXT DEFAULT '',
                so_serial TEXT DEFAULT '',
                nuoc_san_xuat TEXT DEFAULT '',
                don_vi_tinh TEXT NOT NULL DEFAULT 'Cái',
                so_luong REAL NOT NULL DEFAULT 1 CHECK (so_luong >= 0),
                don_gia REAL NOT NULL DEFAULT 0 CHECK (don_gia >= 0),
                thanh_tien REAL NOT NULL DEFAULT 0 CHECK (thanh_tien >= 0),
                nguon_kinh_phi TEXT DEFAULT '',
                so_chung_tu TEXT DEFAULT '',
                so_chung_tu_enc TEXT DEFAULT '',
                ngay_tiep_nhan TEXT DEFAULT '',
                nam_su_dung INTEGER NULL,
                diem_tram_id INTEGER NOT NULL REFERENCES diem_tram(id),
                vi_tri_su_dung TEXT DEFAULT '',
                nguoi_phu_trach TEXT DEFAULT '',
                nguoi_phu_trach_enc TEXT DEFAULT '',
                thoi_gian_bao_hanh TEXT DEFAULT '',
                tinh_trang TEXT NOT NULL DEFAULT 'Đang sử dụng tốt',
                hinh_anh_path TEXT DEFAULT '',
                ho_so_dinh_kem_json TEXT DEFAULT '[]',
                co_du_lieu_khau_hao INTEGER NOT NULL DEFAULT 0,
                ty_le_hao_mon REAL NULL,
                gia_tri_con_lai_nhap REAL NULL,
                ghi_chu TEXT DEFAULT '',
                da_xac_nhan INTEGER NOT NULL DEFAULT 1,
                created_by TEXT NOT NULL DEFAULT 'system',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                UNIQUE(ma_tai_san, fiscal_year)
            );

            CREATE TABLE IF NOT EXISTS fiscal_years (
                year INTEGER PRIMARY KEY,
                status TEXT NOT NULL DEFAULT 'open' CHECK (status IN ('open', 'locked')),
                closed_at TEXT DEFAULT '',
                closed_by TEXT DEFAULT '',
                note TEXT DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS system_settings (
                setting_key TEXT PRIMARY KEY,
                setting_value TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS thiet_bi_ho_so_dong_bo (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                thiet_bi_id INTEGER NOT NULL REFERENCES thiet_bi(id) ON DELETE CASCADE,
                source_type TEXT NOT NULL,
                source_key TEXT NOT NULL,
                doc_category TEXT NOT NULL DEFAULT 'Hồ sơ thiết bị',
                doc_code TEXT DEFAULT '',
                doc_title TEXT NOT NULL,
                filename TEXT DEFAULT '',
                file_url TEXT DEFAULT '',
                match_score REAL NOT NULL DEFAULT 0,
                match_reason TEXT DEFAULT '',
                is_manual INTEGER NOT NULL DEFAULT 0,
                is_excluded INTEGER NOT NULL DEFAULT 0,
                synced_by TEXT NOT NULL DEFAULT 'system',
                synced_at TEXT NOT NULL,
                UNIQUE(thiet_bi_id, source_type, source_key)
            );
            CREATE INDEX IF NOT EXISTS idx_tb_hs_sync_tb ON thiet_bi_ho_so_dong_bo(thiet_bi_id);
            CREATE INDEX IF NOT EXISTS idx_tb_hs_sync_src ON thiet_bi_ho_so_dong_bo(source_type, source_key);

            CREATE INDEX IF NOT EXISTS idx_thiet_bi_tram ON thiet_bi(diem_tram_id);
            CREATE INDEX IF NOT EXISTS idx_thiet_bi_tinh_trang ON thiet_bi(tinh_trang);
            CREATE INDEX IF NOT EXISTS idx_thiet_bi_chung_tu ON thiet_bi(so_chung_tu);

            CREATE TABLE IF NOT EXISTS lich_su_chuyen_tram (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                thiet_bi_id INTEGER NOT NULL REFERENCES thiet_bi(id) ON DELETE CASCADE,
                ma_tai_san TEXT NOT NULL,
                ten_thiet_bi TEXT NOT NULL,
                tu_diem_tram_id INTEGER NOT NULL,
                tu_diem_tram_ten TEXT NOT NULL,
                den_diem_tram_id INTEGER NOT NULL,
                den_diem_tram_ten TEXT NOT NULL,
                vi_tri_moi TEXT DEFAULT '',
                nguoi_phu_trach_moi TEXT DEFAULT '',
                ly_do TEXT DEFAULT '',
                nguoi_thuc_hien TEXT NOT NULL,
                thoi_gian TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS bao_tri (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                thiet_bi_id INTEGER NOT NULL REFERENCES thiet_bi(id) ON DELETE CASCADE,
                ngay_bao_tri TEXT NOT NULL,
                noi_dung_sua_chua TEXT NOT NULL,
                chi_phi REAL NOT NULL DEFAULT 0 CHECK (chi_phi >= 0),
                don_vi_sua_chua TEXT DEFAULT '',
                nguoi_thuc_hien TEXT DEFAULT '',
                lich_bao_duong_tiep_theo TEXT DEFAULT '',
                trang_thai_sau_bao_tri TEXT DEFAULT '',
                ho_so_dinh_kem_json TEXT DEFAULT '[]',
                created_by TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS thanh_ly (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                thiet_bi_id INTEGER NOT NULL REFERENCES thiet_bi(id) ON DELETE CASCADE,
                ma_tai_san TEXT NOT NULL,
                ten_thiet_bi TEXT NOT NULL,
                nam_su_dung INTEGER NULL,
                nguyen_gia REAL NOT NULL DEFAULT 0,
                ly_do_thanh_ly TEXT NOT NULL,
                tinh_trang_thuc_te TEXT DEFAULT '',
                de_xuat_thanh_ly TEXT DEFAULT '',
                ngay_lap_de_xuat TEXT DEFAULT '',
                ngay_phe_duyet TEXT DEFAULT '',
                so_quyet_dinh TEXT DEFAULT '',
                ngay_thanh_ly TEXT DEFAULT '',
                trang_thai_ho_so TEXT NOT NULL DEFAULT 'Chờ thanh lý' CHECK (trang_thai_ho_so IN ('Chờ thanh lý', 'Đã thanh lý')),
                ho_so_dinh_kem_json TEXT DEFAULT '[]',
                created_by TEXT NOT NULL,
                approved_by TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS tai_lieu_chung_tu (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                loai_tai_lieu TEXT NOT NULL,
                ten_file_goc TEXT NOT NULL,
                duong_dan TEXT NOT NULL,
                file_hash TEXT NOT NULL UNIQUE,
                so_chung_tu TEXT DEFAULT '',
                ket_qua_ocr_json TEXT DEFAULT '{}',
                co_du_lieu_benh_nhan INTEGER NOT NULL DEFAULT 0,
                trang_thai TEXT NOT NULL DEFAULT 'Chờ kiểm tra',
                nguoi_tai TEXT NOT NULL,
                thoi_gian_tai TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS lich_su_he_thong (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                hanh_dong TEXT NOT NULL,
                doi_tuong TEXT NOT NULL,
                doi_tuong_id TEXT DEFAULT '',
                chi_tiet TEXT NOT NULL,
                du_lieu_cu TEXT DEFAULT '',
                du_lieu_moi TEXT DEFAULT '',
                nguoi_thuc_hien TEXT NOT NULL,
                thoi_gian TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS danh_muc_ho_so (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ma_danh_muc TEXT NOT NULL UNIQUE,
                ten_danh_muc TEXT NOT NULL,
                nhom_ho_so TEXT NOT NULL DEFAULT 'Khác',
                mo_ta TEXT DEFAULT '',
                bieu_mau_bat_buoc_json TEXT DEFAULT '[]',
                is_system INTEGER NOT NULL DEFAULT 0,
                thu_tu INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS bo_ho_so (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ma_ho_so TEXT NOT NULL UNIQUE,
                ten_ho_so TEXT NOT NULL,
                danh_muc_id INTEGER NOT NULL REFERENCES danh_muc_ho_so(id) ON DELETE RESTRICT,
                nhom_ho_so TEXT NOT NULL DEFAULT '',
                nam_thuc_hien INTEGER NOT NULL DEFAULT 2026,
                thang_thuc_hien INTEGER NULL,
                quy_bao_cao INTEGER NULL,
                tinh_trang TEXT NOT NULL DEFAULT 'Còn thiếu',
                nguoi_phu_trach TEXT DEFAULT '',
                so_van_ban TEXT DEFAULT '',
                diem_tram_id INTEGER NULL REFERENCES diem_tram(id) ON DELETE SET NULL,
                tieu_chi_lien_ket TEXT DEFAULT '',
                mo_ta TEXT DEFAULT '',
                ty_le_hoan_thien REAL NOT NULL DEFAULT 0,
                so_tai_lieu_thieu INTEGER NOT NULL DEFAULT 0,
                ghi_chu TEXT DEFAULT '',
                created_by TEXT NOT NULL DEFAULT 'system',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_bo_ho_so_danh_muc ON bo_ho_so(danh_muc_id);
            CREATE INDEX IF NOT EXISTS idx_bo_ho_so_tinh_trang ON bo_ho_so(tinh_trang);
            CREATE INDEX IF NOT EXISTS idx_bo_ho_so_nam ON bo_ho_so(nam_thuc_hien);

            CREATE TABLE IF NOT EXISTS tai_lieu_ho_so (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ma_dinh_danh TEXT NOT NULL UNIQUE,
                bo_ho_so_id INTEGER NOT NULL REFERENCES bo_ho_so(id) ON DELETE CASCADE,
                ten_tai_lieu TEXT NOT NULL,
                ma_bieu_mau TEXT DEFAULT '',
                loai_tai_lieu TEXT DEFAULT '',
                so_van_ban TEXT DEFAULT '',
                ngay_ban_hanh TEXT DEFAULT '',
                ten_file_goc TEXT DEFAULT '',
                duong_dan TEXT DEFAULT '',
                file_hash TEXT DEFAULT '',
                dinh_dang TEXT DEFAULT '',
                noi_dung_trich_xuat TEXT DEFAULT '',
                du_lieu_json TEXT DEFAULT '{}',
                truong_thieu_json TEXT DEFAULT '[]',
                trang_thai TEXT NOT NULL DEFAULT 'Đã hoàn thiện',
                nguoi_phu_trach TEXT DEFAULT '',
                thiet_bi_lien_ket_json TEXT DEFAULT '[]',
                created_by TEXT NOT NULL DEFAULT 'system',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_tai_lieu_ho_so_bo ON tai_lieu_ho_so(bo_ho_so_id);
            CREATE INDEX IF NOT EXISTS idx_tai_lieu_ho_so_hash ON tai_lieu_ho_so(file_hash);

            CREATE TABLE IF NOT EXISTS thuoc_vat_tu (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ma_hang TEXT NOT NULL UNIQUE,
                ten_hang TEXT NOT NULL,
                loai_hang TEXT NOT NULL DEFAULT 'Thuốc',
                so_lo TEXT DEFAULT '',
                han_dung TEXT DEFAULT '',
                don_vi_tinh TEXT NOT NULL DEFAULT 'Hộp',
                ton_dau REAL NOT NULL DEFAULT 0,
                nhap_trong_ky REAL NOT NULL DEFAULT 0,
                xuat_trong_ky REAL NOT NULL DEFAULT 0,
                ton_cuoi REAL NOT NULL DEFAULT 0,
                don_gia REAL NOT NULL DEFAULT 0,
                thanh_tien_ton REAL NOT NULL DEFAULT 0,
                bo_ho_so_id INTEGER NULL REFERENCES bo_ho_so(id) ON DELETE SET NULL,
                diem_tram_id INTEGER NULL REFERENCES diem_tram(id) ON DELETE SET NULL,
                nguoi_phu_trach TEXT DEFAULT '',
                ghi_chu TEXT DEFAULT '',
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS lich_su_cap_nhat_ho_so (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                bo_ho_so_id INTEGER NULL REFERENCES bo_ho_so(id) ON DELETE SET NULL,
                tai_lieu_id INTEGER NULL,
                loai_cap_nhat TEXT NOT NULL,
                mo_ta TEXT NOT NULL,
                snapshot_truoc_json TEXT DEFAULT '{}',
                snapshot_sau_json TEXT DEFAULT '{}',
                da_khoi_phuc INTEGER NOT NULL DEFAULT 0,
                nguoi_thuc_hien TEXT NOT NULL,
                thoi_gian TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS kho_bieu_mau (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ma_bieu_mau TEXT NOT NULL,
                ten_bieu_mau TEXT NOT NULL,
                danh_muc_id INTEGER NOT NULL REFERENCES danh_muc_ho_so(id) ON DELETE CASCADE,
                phien_ban TEXT NOT NULL DEFAULT '1.0',
                ngay_ap_dung TEXT DEFAULT '',
                file_mau_goc TEXT DEFAULT '',
                dinh_dang_goc TEXT DEFAULT '.docx',
                truong_du_lieu_json TEXT DEFAULT '[]',
                bang_anh_xa_json TEXT DEFAULT '[]',
                co_bang_du_lieu INTEGER NOT NULL DEFAULT 1,
                cot_bang_json TEXT DEFAULT '[]',
                trang_thai TEXT NOT NULL DEFAULT 'Đang áp dụng',
                bat_buoc INTEGER NOT NULL DEFAULT 0,
                ghi_chu TEXT DEFAULT '',
                created_by TEXT DEFAULT 'system',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_kho_bieu_mau_dm ON kho_bieu_mau(danh_muc_id);
            CREATE INDEX IF NOT EXISTS idx_kho_bieu_mau_ma ON kho_bieu_mau(ma_bieu_mau);

            CREATE TABLE IF NOT EXISTS tieuchi_forms (
                form_id TEXT PRIMARY KEY,
                criterion TEXT NOT NULL,
                code TEXT NOT NULL,
                title TEXT NOT NULL,
                group_key TEXT NOT NULL,
                group_label TEXT NOT NULL,
                rel_path TEXT NOT NULL,
                data_json TEXT NOT NULL,
                updated_by TEXT NOT NULL DEFAULT 'system',
                updated_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_tieuchi_forms_criterion ON tieuchi_forms(criterion);

            CREATE TABLE IF NOT EXISTS lich_su_phien_ban_bieu_mau (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                bieu_mau_id INTEGER NOT NULL REFERENCES kho_bieu_mau(id) ON DELETE CASCADE,
                phien_ban TEXT NOT NULL,
                file_mau_goc TEXT DEFAULT '',
                truong_du_lieu_json TEXT DEFAULT '[]',
                bang_anh_xa_json TEXT DEFAULT '[]',
                ghi_chu TEXT DEFAULT '',
                nguoi_thay_doi TEXT NOT NULL,
                thoi_gian TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS phien_ban_ho_so_da_lap (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ma_phieu TEXT NOT NULL UNIQUE,
                bieu_mau_id INTEGER NOT NULL REFERENCES kho_bieu_mau(id) ON DELETE RESTRICT,
                bo_ho_so_id INTEGER NULL REFERENCES bo_ho_so(id) ON DELETE SET NULL,
                phien_ban_du_lieu INTEGER NOT NULL DEFAULT 1,
                nam_thuc_hien INTEGER NOT NULL DEFAULT 2026,
                nguoi_phu_trach TEXT DEFAULT '',
                trang_thai TEXT NOT NULL DEFAULT 'Bản nháp',
                du_lieu_truong_json TEXT DEFAULT '{}',
                du_lieu_bang_json TEXT DEFAULT '[]',
                truong_thieu_json TEXT DEFAULT '[]',
                canh_bao_khong_thong_nhat_json TEXT DEFAULT '[]',
                nguon_du_lieu TEXT DEFAULT '',
                file_word_path TEXT DEFAULT '',
                file_pdf_path TEXT DEFAULT '',
                created_by TEXT NOT NULL,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS thong_tu_22_doi_chieu (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tt_stt INTEGER NOT NULL UNIQUE,
                trang_thai_danh_gia TEXT NOT NULL DEFAULT 'auto',
                thiet_bi_ids_json TEXT NOT NULL DEFAULT '[]',
                so_luong_ngoai REAL NOT NULL DEFAULT 0,
                ghi_chu TEXT DEFAULT '',
                updated_by TEXT DEFAULT 'system',
                updated_at TEXT NOT NULL
            );
            """
        )

        # Khởi tạo 3 điểm trạm mặc định (cho phép tùy chỉnh tên, không tạo dữ liệu thiết bị giả)
        ts = now_iso()
        existing_stations = conn.execute("SELECT COUNT(*) FROM diem_tram").fetchone()[0]
        if existing_stations == 0:
            stations = [
                ("DT1", "Điểm trạm 1", "Phường Langbiang – Đà Lạt", "Điểm trạm chính"),
                ("DT2", "Điểm trạm 2", "Phường Langbiang – Đà Lạt", "Điểm trạm trực thuộc 2"),
                ("DT3", "Điểm trạm 3", "Phường Langbiang – Đà Lạt", "Điểm trạm trực thuộc 3"),
            ]
            for ma, ten, dc, gc in stations:
                conn.execute(
                    """
                    INSERT INTO diem_tram (ma_diem_tram, ten_diem_tram, dia_chi, ghi_chu, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (ma, ten, dc, gc, ts, ts),
                )

        # Khởi tạo tài khoản quản trị mặc định (nếu chưa có)
        existing_users = conn.execute("SELECT COUNT(*) FROM users").fetchone()[0]
        if existing_users == 0:
            conn.execute(
                """
                INSERT INTO users (username, password_hash, full_name, role, is_active, must_change_password, created_at)
                VALUES (?, ?, ?, 'admin', 1, 1, ?)
                """,
                ("admin", hash_password("Langbiang@2026"), "Quản trị viên Trạm Y tế", ts),
            )

        _ensure_fiscal_year_migrations(conn)
        _ensure_qr_and_calibration_migrations(conn)


def _table_has_column(conn: sqlite3.Connection, table: str, column: str) -> bool:
    cols = [r["name"] for r in conn.execute(f"PRAGMA table_info({table})").fetchall()]
    return column in cols


def _ensure_qr_and_calibration_migrations(conn: sqlite3.Connection) -> None:
    """Ensure columns for calibration/inspection logs and QR tracking exist on existing DBs."""
    if not _table_has_column(conn, "bao_tri", "loai_cong_viec"):
        conn.execute(
            "ALTER TABLE bao_tri ADD COLUMN loai_cong_viec TEXT NOT NULL DEFAULT 'Bảo dưỡng / Sửa chữa'"
        )
    if not _table_has_column(conn, "bao_tri", "so_giay_chung_nhan"):
        conn.execute("ALTER TABLE bao_tri ADD COLUMN so_giay_chung_nhan TEXT DEFAULT ''")
    if not _table_has_column(conn, "bao_tri", "ket_qua"):
        conn.execute("ALTER TABLE bao_tri ADD COLUMN ket_qua TEXT DEFAULT ''")
    if not _table_has_column(conn, "thiet_bi", "qr_generated_at"):
        conn.execute("ALTER TABLE thiet_bi ADD COLUMN qr_generated_at TEXT DEFAULT ''")


def _ensure_fiscal_year_migrations(conn: sqlite3.Connection) -> None:
    """Ensure fiscal_year columns and fiscal_years seed rows exist on both fresh and existing DBs."""
    for yr, note in ((2026, "Kỳ làm việc năm 2026"), (2027, "Kỳ làm việc năm 2027")):
        conn.execute(
            "INSERT OR IGNORE INTO fiscal_years (year, status, note) VALUES (?, 'open', ?)",
            (yr, note),
        )

    for tbl in (
        "thiet_bi",
        "lich_su_chuyen_tram",
        "bao_tri",
        "thanh_ly",
        "tai_lieu_chung_tu",
        "tieuchi_forms",
    ):
        if not _table_has_column(conn, tbl, "fiscal_year"):
            conn.execute(f"ALTER TABLE {tbl} ADD COLUMN fiscal_year INTEGER NOT NULL DEFAULT 2026")

    # If existing thiet_bi still has single-column UNIQUE on ma_tai_san, migrate it to UNIQUE(ma_tai_san, fiscal_year)
    tbl_sql_row = conn.execute(
        "SELECT sql FROM sqlite_master WHERE type='table' AND name='thiet_bi'"
    ).fetchone()
    if tbl_sql_row and "ma_tai_san TEXT NOT NULL UNIQUE" in (tbl_sql_row["sql"] or ""):
        conn.execute("PRAGMA foreign_keys = OFF;")
        try:
            conn.executescript(
                """
                CREATE TABLE thiet_bi_new (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    ma_tai_san TEXT NOT NULL,
                    fiscal_year INTEGER NOT NULL DEFAULT 2026,
                    ten_thiet_bi TEXT NOT NULL,
                    nhom_thiet_bi TEXT NOT NULL DEFAULT 'Khác',
                    chung_loai TEXT DEFAULT '',
                    hang_san_xuat TEXT DEFAULT '',
                    model TEXT DEFAULT '',
                    so_serial TEXT DEFAULT '',
                    nuoc_san_xuat TEXT DEFAULT '',
                    don_vi_tinh TEXT NOT NULL DEFAULT 'Cái',
                    so_luong REAL NOT NULL DEFAULT 1 CHECK (so_luong >= 0),
                    don_gia REAL NOT NULL DEFAULT 0 CHECK (don_gia >= 0),
                    thanh_tien REAL NOT NULL DEFAULT 0 CHECK (thanh_tien >= 0),
                    nguon_kinh_phi TEXT DEFAULT '',
                    so_chung_tu TEXT DEFAULT '',
                    so_chung_tu_enc TEXT DEFAULT '',
                    ngay_tiep_nhan TEXT DEFAULT '',
                    nam_su_dung INTEGER NULL,
                    diem_tram_id INTEGER NOT NULL REFERENCES diem_tram(id),
                    vi_tri_su_dung TEXT DEFAULT '',
                    nguoi_phu_trach TEXT DEFAULT '',
                    nguoi_phu_trach_enc TEXT DEFAULT '',
                    thoi_gian_bao_hanh TEXT DEFAULT '',
                    tinh_trang TEXT NOT NULL DEFAULT 'Đang sử dụng tốt',
                    hinh_anh_path TEXT DEFAULT '',
                    ho_so_dinh_kem_json TEXT DEFAULT '[]',
                    co_du_lieu_khau_hao INTEGER NOT NULL DEFAULT 0,
                    ty_le_hao_mon REAL NULL,
                    gia_tri_con_lai_nhap REAL NULL,
                    ghi_chu TEXT DEFAULT '',
                    da_xac_nhan INTEGER NOT NULL DEFAULT 1,
                    created_by TEXT NOT NULL DEFAULT 'system',
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL,
                    UNIQUE(ma_tai_san, fiscal_year)
                );
                INSERT INTO thiet_bi_new (
                    id, ma_tai_san, fiscal_year, ten_thiet_bi, nhom_thiet_bi, chung_loai, hang_san_xuat,
                    model, so_serial, nuoc_san_xuat, don_vi_tinh, so_luong, don_gia, thanh_tien,
                    nguon_kinh_phi, so_chung_tu, so_chung_tu_enc, ngay_tiep_nhan, nam_su_dung,
                    diem_tram_id, vi_tri_su_dung, nguoi_phu_trach, nguoi_phu_trach_enc,
                    thoi_gian_bao_hanh, tinh_trang, hinh_anh_path, ho_so_dinh_kem_json,
                    co_du_lieu_khau_hao, ty_le_hao_mon, gia_tri_con_lai_nhap, ghi_chu,
                    da_xac_nhan, created_by, created_at, updated_at
                )
                SELECT
                    id, ma_tai_san, COALESCE(fiscal_year, 2026), ten_thiet_bi, nhom_thiet_bi, chung_loai, hang_san_xuat,
                    model, so_serial, nuoc_san_xuat, don_vi_tinh, so_luong, don_gia, thanh_tien,
                    nguon_kinh_phi, so_chung_tu, so_chung_tu_enc, ngay_tiep_nhan, nam_su_dung,
                    diem_tram_id, vi_tri_su_dung, nguoi_phu_trach, nguoi_phu_trach_enc,
                    thoi_gian_bao_hanh, tinh_trang, hinh_anh_path, ho_so_dinh_kem_json,
                    co_du_lieu_khau_hao, ty_le_hao_mon, gia_tri_con_lai_nhap, ghi_chu,
                    da_xac_nhan, created_by, created_at, updated_at
                FROM thiet_bi;
                DROP TABLE thiet_bi;
                ALTER TABLE thiet_bi_new RENAME TO thiet_bi;
                CREATE INDEX IF NOT EXISTS idx_thiet_bi_tram ON thiet_bi(diem_tram_id);
                CREATE INDEX IF NOT EXISTS idx_thiet_bi_tinh_trang ON thiet_bi(tinh_trang);
                CREATE INDEX IF NOT EXISTS idx_thiet_bi_chung_tu ON thiet_bi(so_chung_tu);
                CREATE INDEX IF NOT EXISTS idx_thiet_bi_year ON thiet_bi(fiscal_year);
                """
            )
        finally:
            conn.execute("PRAGMA foreign_keys = ON;")
    else:
        conn.execute("CREATE INDEX IF NOT EXISTS idx_thiet_bi_year ON thiet_bi(fiscal_year)")


def _extract_form_code_from_filename(name: str) -> str:
    m = re.search(r"(BM-TC\d+-\d+|SOP-[A-Z0-9_\-]+|C\d+-HD)", name, re.IGNORECASE)
    return m.group(1).upper() if m else ""


def _seed_initial_dossiers(conn: sqlite3.Connection, ts: str) -> None:
    cats = {r["ma_danh_muc"]: dict(r) for r in conn.execute("SELECT * FROM danh_muc_ho_so").fetchall()}
    cur_year = datetime.now().year
    cur_month = datetime.now().month
    cur_quarter = (cur_month - 1) // 3 + 1

    initial_dossiers = [
        ("HS-2026-0001", "Hồ sơ quản lý trang thiết bị y tế toàn trạm 2026", "HS-TTBYT", "Tiêu chí 4 - Chỉ tiêu 14", "Đặng Thị Quyên"),
        ("HS-2026-0002", "Hồ sơ minh chứng Tiêu chí 4 - Chỉ tiêu 14 (Trang thiết bị)", "HS-TC4-2026", "Tiêu chí 4 - Chỉ tiêu 14", "Đặng Thị Quyên"),
        ("HS-2026-0003", "Hồ sơ minh chứng Tiêu chí 4 - Chỉ tiêu 16 (Bảo trì, bảo dưỡng)", "HS-TC4-2026", "Tiêu chí 4 - Chỉ tiêu 16", "Đặng Thị Quyên"),
        ("HS-2026-0004", "Hồ sơ kiểm kê trang thiết bị định kỳ năm 2026", "HS-KIEMKE-TB", "Tiêu chí 4 - Chỉ tiêu 14", "Nguyễn Thụy Anh Thư"),
        ("HS-2026-0005", "Hồ sơ bảo trì, bảo dưỡng, sửa chữa thiết bị 2026", "HS-BAOTRI", "Tiêu chí 4 - Chỉ tiêu 16", "Đặng Thị Quyên"),
    ]

    dossier_ids: dict[str, int] = {}
    for ma_hs, ten_hs, ma_dm, tieu_chi, pic in initial_dossiers:
        cat = cats.get(ma_dm)
        if not cat:
            continue
        cur = conn.execute(
            """
            INSERT INTO bo_ho_so (
                ma_ho_so, ten_ho_so, danh_muc_id, nhom_ho_so,
                nam_thuc_hien, thang_thuc_hien, quy_bao_cao,
                tinh_trang, nguoi_phu_trach, tieu_chi_lien_ket,
                mo_ta, created_by, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, 'Còn thiếu', ?, ?, ?, 'system', ?, ?)
            """,
            (
                ma_hs,
                ten_hs,
                cat["id"],
                cat["nhom_ho_so"],
                cur_year,
                cur_month,
                cur_quarter,
                pic or PERSON_IN_CHARGE,
                tieu_chi,
                cat["mo_ta"],
                ts,
                ts,
            ),
        )
        dossier_ids[ma_hs] = cur.lastrowid

    # Tự động lập chỉ mục các file hồ sơ minh chứng có sẵn trong thư mục Tiêu chí 14 & 16
    folder_map = [
        ("01_HO_SO_TIEU_CHI_14_TRANG_THIET_BI", dossier_ids.get("HS-2026-0002"), "Hồ sơ minh chứng Chỉ tiêu 14"),
        ("03_HO_SO_TIEU_CHI_16_BAO_TRI_BAO_DUONG", dossier_ids.get("HS-2026-0003"), "Hồ sơ minh chứng Chỉ tiêu 16"),
    ]
    doc_seq = 1
    for folder_name, bo_id, loai_tl in folder_map:
        if not bo_id:
            continue
        folder_path = BASE_DIR / folder_name
        if not folder_path.exists():
            continue
        for fpath in sorted(folder_path.iterdir()):
            if not fpath.is_file() or fpath.name.startswith("~$"):
                continue
            ma_bm = _extract_form_code_from_filename(fpath.name)
            ma_dd = f"TL-{cur_year}-{doc_seq:04d}"
            doc_seq += 1
            ten_hien_thi = fpath.stem.replace("_", " ")
            conn.execute(
                """
                INSERT INTO tai_lieu_ho_so (
                    ma_dinh_danh, bo_ho_so_id, ten_tai_lieu, ma_bieu_mau, loai_tai_lieu,
                    ten_file_goc, duong_dan, dinh_dang, trang_thai, nguoi_phu_trach,
                    created_by, created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'Đã hoàn thiện', ?, 'system', ?, ?)
                """,
                (
                    ma_dd,
                    bo_id,
                    ten_hien_thi,
                    ma_bm,
                    loai_tl,
                    fpath.name,
                    f"workspace://{folder_name}/{fpath.name}",
                    fpath.suffix.lower(),
                    PERSON_IN_CHARGE,
                    ts,
                    ts,
                ),
            )
        # Cập nhật trạng thái hoàn thiện của bộ hồ sơ vừa lập chỉ mục
        cnt = conn.execute("SELECT COUNT(*) FROM tai_lieu_ho_so WHERE bo_ho_so_id = ?", (bo_id,)).fetchone()[0]
        if cnt > 0:
            conn.execute(
                "UPDATE bo_ho_so SET tinh_trang = 'Đã hoàn thiện', ty_le_hoan_thien = 100, so_tai_lieu_thieu = 0 WHERE id = ?",
                (bo_id,),
            )


def log_audit(
    conn: sqlite3.Connection,
    hanh_dong: str,
    doi_tuong: str,
    doi_tuong_id: str,
    chi_tiet: str,
    nguoi_thuc_hien: str,
    du_lieu_cu: str = "",
    du_lieu_moi: str = "",
) -> None:
    conn.execute(
        """
        INSERT INTO lich_su_he_thong (
            hanh_dong, doi_tuong, doi_tuong_id, chi_tiet,
            du_lieu_cu, du_lieu_moi, nguoi_thuc_hien, thoi_gian
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (hanh_dong, doi_tuong, str(doi_tuong_id), chi_tiet, du_lieu_cu, du_lieu_moi, nguoi_thuc_hien, now_iso()),
    )
