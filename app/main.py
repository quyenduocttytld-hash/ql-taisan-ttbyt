import io
import json
import os
import uuid
from pathlib import Path
from typing import Any, Optional

import openpyxl
from fastapi import Depends, FastAPI, File, Form, HTTPException, Query, Request, UploadFile, status
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel, Field

from app.backup import create_backup_zip, restore_backup_zip
from app.calculations import compute_remaining_value, compute_thanh_tien, get_dashboard_summary
from app.circular22 import build_circular22_summary, export_circular22_excel
from app.config import (
    ALLOWED_UPLOAD_EXTENSIONS,
    APP_TITLE,
    EQUIPMENT_GROUPS,
    FUNDING_SOURCES,
    GOVERNING_BODY,
    ORGANIZATION_NAME,
    PERSON_IN_CHARGE,
    ROLES,
    STATIC_DIR,
    TEMPLATES_DIR,
    UPLOAD_DIR,
    VALID_STATUSES,
    ensure_directories,
)
from app.database import db_session, init_db, log_audit, now_iso
from app.dossier_sync import (
    build_reconciliation_info,
    get_equipment_reconciliation_map,
    get_synced_dossiers_for_equipment,
    list_all_syncable_dossiers,
    render_tieuchi_form_preview_html,
    sync_dossiers_to_equipment,
)
from app.ocr_importer import analyze_uploaded_file
from app.qr_service import (
    LABEL_PRESETS,
    build_equipment_profile_url,
    generate_qr_labels_pdf,
    generate_qr_svg,
    get_network_config,
    save_network_config,
)
from app.reports import REPORT_TITLES, build_report_data, export_report_excel, export_report_pdf, export_report_word
from app.vouchers import VOUCHER_TEMPLATES, build_voucher_data, export_voucher_excel, export_voucher_pdf, export_voucher_word
from app.tieuchi_forms import (
    apply_doc_date_to_structure,
    discover_forms,
    export_structure_to_docx,
    export_structure_to_xlsx,
    get_form_meta,
    normalize_decree30_structure,
    parse_form_file,
    seed_all_tieuchi_forms,
)
from app.security import (
    compute_file_sha256,
    create_session_token,
    decrypt_sensitive,
    encrypt_sensitive,
    get_current_user,
    hash_password,
    require_roles,
    verify_password,
    verify_session_token,
)

ensure_directories()
init_db()
with db_session() as _seed_conn:
    seed_all_tieuchi_forms(_seed_conn, now_iso())
    _sync_cnt = _seed_conn.execute("SELECT COUNT(*) FROM thiet_bi_ho_so_dong_bo").fetchone()[0]
    if _sync_cnt == 0:
        sync_dossiers_to_equipment(_seed_conn, fiscal_year=2026, actor="system")

app = FastAPI(title=APP_TITLE, version="1.0.0")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")
app.mount("/uploads", StaticFiles(directory=str(UPLOAD_DIR)), name="uploads")
templates = Jinja2Templates(directory=str(TEMPLATES_DIR))


# ---------------------- Pydantic Schemas ----------------------
class LoginRequest(BaseModel):
    username: str
    password: str


class ChangePasswordRequest(BaseModel):
    old_password: str
    new_password: str = Field(min_length=6)


class UserCreateRequest(BaseModel):
    username: str = Field(min_length=3)
    password: str = Field(min_length=6)
    full_name: str
    role: str
    diem_tram_id: Optional[int] = None


class UserUpdateRequest(BaseModel):
    full_name: Optional[str] = None
    role: Optional[str] = None
    diem_tram_id: Optional[int] = None
    is_active: Optional[bool] = None
    new_password: Optional[str] = None


class StationRequest(BaseModel):
    ma_diem_tram: str
    ten_diem_tram: str
    dia_chi: str = ""
    ghi_chu: str = ""


class StationUpdateRequest(BaseModel):
    ten_diem_tram: str
    dia_chi: str = ""
    ghi_chu: str = ""


class EquipmentPayload(BaseModel):
    ma_tai_san: str
    ten_thiet_bi: str
    nhom_thiet_bi: str = "Khác"
    chung_loai: str = ""
    hang_san_xuat: str = ""
    model: str = ""
    so_serial: str = ""
    nuoc_san_xuat: str = ""
    don_vi_tinh: str = "Cái"
    so_luong: float = Field(default=1, ge=0)
    don_gia: float = Field(default=0, ge=0)
    nguon_kinh_phi: str = ""
    so_chung_tu: str = ""
    ngay_tiep_nhan: str = ""
    nam_su_dung: Optional[int] = None
    diem_tram_id: int
    vi_tri_su_dung: str = ""
    nguoi_phu_trach: str = ""
    thoi_gian_bao_hanh: str = ""
    tinh_trang: str = "Đang sử dụng tốt"
    co_du_lieu_khau_hao: bool = False
    ty_le_hao_mon: Optional[float] = None
    gia_tri_con_lai_nhap: Optional[float] = None
    ghi_chu: str = ""
    da_xac_nhan: bool = True
    fiscal_year: int = 2026


class TransferRequest(BaseModel):
    den_diem_tram_id: int
    vi_tri_moi: str = ""
    nguoi_phu_trach_moi: str = ""
    ly_do: str = ""
    ngay_thuc_hien: str = ""


class CloseFiscalYearRequest(BaseModel):
    from_year: int = 2026
    to_year: int = 2027
    note: str = ""


class DisposalApproveRequest(BaseModel):
    so_quyet_dinh: str
    ngay_phe_duyet: str
    ngay_thanh_ly: str


class OcrConfirmDocument(BaseModel):
    filename: str
    file_hash: str
    loai_tai_lieu: str
    so_chung_tu: str = ""
    co_du_lieu_benh_nhan: bool = False
    raw_text_preview: str = ""


class OcrConfirmRequest(BaseModel):
    diem_tram_id: int
    documents: list[OcrConfirmDocument] = []
    items: list[dict[str, Any]] = []
    bo_qua_trung_ma: bool = True
    fiscal_year: int = 2026
    ngay_thuc_hien: str = ""


class Circular22MappingRequest(BaseModel):
    trang_thai_danh_gia: str = "auto"
    thiet_bi_ids: list[int] = []
    so_luong_ngoai: float = Field(default=0, ge=0)
    ghi_chu: str = ""


class NetworkConfigRequest(BaseModel):
    lan_ip: str
    lan_port: str = "8000"
    lan_scheme: str = "http"


class BatchQrRequest(BaseModel):
    equipment_ids: Optional[list[int]] = None
    fiscal_year: int = 2026
    diem_tram_id: Optional[int] = None
    tinh_trang: Optional[str] = None
    nhom_thiet_bi: Optional[str] = None
    q: Optional[str] = None


class QrLabelsPdfRequest(BaseModel):
    equipment_ids: list[int] = []
    preset: str = "a4_3x7"
    custom_width_mm: Optional[float] = None
    custom_height_mm: Optional[float] = None
    custom_cols: Optional[int] = None


class SyncDossiersRequest(BaseModel):
    fiscal_year: int = 2026
    diem_tram_id: Optional[int] = None
    equipment_ids: Optional[list[int]] = None


class ManualDossierLinkItem(BaseModel):
    source_type: str
    source_key: str


class UpdateEquipmentSyncedDossiersRequest(BaseModel):
    links: list[ManualDossierLinkItem] = []


def _get_fiscal_year_row(conn, year: int) -> dict[str, Any]:
    row = conn.execute("SELECT * FROM fiscal_years WHERE year = ?", (year,)).fetchone()
    if row:
        return dict(row)
    return {"year": year, "status": "open", "closed_at": "", "closed_by": "", "note": ""}


def _assert_fiscal_year_open(conn, year: int) -> None:
    fy = _get_fiscal_year_row(conn, year)
    if fy.get("status") == "locked":
        raise HTTPException(
            status_code=423,
            detail=f"Kỳ làm việc năm {year} đã chốt sổ (Chỉ xem). Vui lòng liên hệ Quản trị viên để mở khóa nếu cần chỉnh sửa.",
        )


def _tieuchi_storage_key(form_id: str, fiscal_year: int) -> str:
    return form_id if fiscal_year == 2026 else f"{fiscal_year}::{form_id}"


# ---------------------- Helpers ----------------------
def _save_upload_file(file: UploadFile, subdir: str) -> tuple[str, str]:
    ext = Path(file.filename or "").suffix.lower()
    if ext not in ALLOWED_UPLOAD_EXTENSIONS:
        raise HTTPException(status_code=400, detail=f"Định dạng tệp '{ext}' không được hỗ trợ.")
    raw = file.file.read()
    safe_name = f"{uuid.uuid4().hex}{ext}"
    dest = UPLOAD_DIR / subdir / safe_name
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_bytes(raw)
    rel_url = f"/uploads/{subdir}/{safe_name}"
    return rel_url, compute_file_sha256(raw)


def _enrich_equipment_row(row: Any, include_sensitive: bool = True) -> dict[str, Any]:
    item = dict(row)
    if include_sensitive:
        if item.get("so_chung_tu_enc"):
            item["so_chung_tu"] = decrypt_sensitive(item["so_chung_tu_enc"]) or item.get("so_chung_tu", "")
        if item.get("nguoi_phu_trach_enc"):
            item["nguoi_phu_trach"] = decrypt_sensitive(item["nguoi_phu_trach_enc"]) or item.get("nguoi_phu_trach", "")
    item.pop("so_chung_tu_enc", None)
    item.pop("nguoi_phu_trach_enc", None)

    try:
        item["ho_so_dinh_kem"] = json.loads(item.get("ho_so_dinh_kem_json") or "[]")
    except Exception:
        item["ho_so_dinh_kem"] = []
    dep = compute_remaining_value(item)
    item.update(dep)
    return item


# ---------------------- Page Routes ----------------------
@app.get("/login", response_class=HTMLResponse)
async def login_page(request: Request):
    return templates.TemplateResponse(
        request,
        "login.html",
        {
            "governing_body": GOVERNING_BODY,
            "org_name": ORGANIZATION_NAME,
            "person_in_charge": PERSON_IN_CHARGE,
            "app_title": APP_TITLE,
        },
    )


@app.get("/", response_class=HTMLResponse)
async def index_page(request: Request):
    token = request.cookies.get("ttbyt_session")
    user = verify_session_token(token)
    if not user:
        return RedirectResponse(url="/login", status_code=302)
    return templates.TemplateResponse(
        request,
        "index.html",
        {
            "governing_body": GOVERNING_BODY,
            "org_name": ORGANIZATION_NAME,
            "person_in_charge": PERSON_IN_CHARGE,
            "app_title": APP_TITLE,
            "user": user,
            "valid_statuses": VALID_STATUSES,
            "equipment_groups": EQUIPMENT_GROUPS,
            "funding_sources": FUNDING_SOURCES,
            "report_titles": REPORT_TITLES,
            "voucher_templates": VOUCHER_TEMPLATES,
            "roles": ROLES,
        },
    )


# ---------------------- Auth APIs ----------------------
@app.post("/api/auth/login")
async def api_login(payload: LoginRequest):
    with db_session() as conn:
        user = conn.execute(
            "SELECT * FROM users WHERE username = ?", (payload.username.strip(),)
        ).fetchone()
        if not user or not verify_password(payload.password, user["password_hash"]):
            raise HTTPException(status_code=401, detail="Tên đăng nhập hoặc mật khẩu không đúng.")
        if not user["is_active"]:
            raise HTTPException(status_code=403, detail="Tài khoản đã bị khóa.")
        token = create_session_token(user["id"], user["username"], user["role"], user["full_name"])
        log_audit(conn, "ĐĂNG NHẬP", "users", str(user["id"]), f"Đăng nhập hệ thống ({user['role']})", user["username"])

    resp = JSONResponse({
        "ok": True,
        "user": {
            "id": user["id"],
            "username": user["username"],
            "full_name": user["full_name"],
            "role": user["role"],
            "diem_tram_id": user["diem_tram_id"],
            "must_change_password": bool(user["must_change_password"]),
        },
    })
    resp.set_cookie(
        key="ttbyt_session",
        value=token,
        httponly=True,
        samesite="lax",
        max_age=86400,
    )
    return resp


@app.post("/api/auth/logout")
async def api_logout():
    resp = JSONResponse({"ok": True})
    resp.delete_cookie("ttbyt_session")
    return resp


@app.get("/api/auth/me")
async def api_me(user: dict = Depends(get_current_user)):
    return {"user": user}


@app.post("/api/auth/change-password")
async def api_change_password(payload: ChangePasswordRequest, user: dict = Depends(get_current_user)):
    with db_session() as conn:
        row = conn.execute("SELECT * FROM users WHERE id = ?", (user["uid"],)).fetchone()
        if not row or not verify_password(payload.old_password, row["password_hash"]):
            raise HTTPException(status_code=400, detail="Mật khẩu hiện tại không chính xác.")
        conn.execute(
            "UPDATE users SET password_hash = ?, must_change_password = 0 WHERE id = ?",
            (hash_password(payload.new_password), user["uid"]),
        )
        log_audit(conn, "ĐỔI MẬT KHẨU", "users", str(user["uid"]), "Người dùng tự đổi mật khẩu", user["usr"])
    return {"ok": True, "message": "Đổi mật khẩu thành công."}


# ---------------------- User Management (Admin) ----------------------
@app.get("/api/users")
async def list_users(user: dict = Depends(require_roles("admin"))):
    with db_session() as conn:
        rows = conn.execute(
            """
            SELECT u.id, u.username, u.full_name, u.role, u.diem_tram_id, u.is_active,
                   u.must_change_password, u.created_at, dt.ten_diem_tram
            FROM users u
            LEFT JOIN diem_tram dt ON dt.id = u.diem_tram_id
            ORDER BY u.id ASC
            """
        ).fetchall()
    return {"items": [dict(r) for r in rows]}


@app.post("/api/users")
async def create_user(payload: UserCreateRequest, user: dict = Depends(require_roles("admin"))):
    if payload.role not in ROLES:
        raise HTTPException(status_code=400, detail="Vai trò phân quyền không hợp lệ.")
    with db_session() as conn:
        exists = conn.execute("SELECT id FROM users WHERE username = ?", (payload.username.strip(),)).fetchone()
        if exists:
            raise HTTPException(status_code=400, detail="Tên đăng nhập đã tồn tại.")
        cur = conn.execute(
            """
            INSERT INTO users (username, password_hash, full_name, role, diem_tram_id, is_active, must_change_password, created_at)
            VALUES (?, ?, ?, ?, ?, 1, 0, ?)
            """,
            (
                payload.username.strip(),
                hash_password(payload.password),
                payload.full_name.strip(),
                payload.role,
                payload.diem_tram_id,
                now_iso(),
            ),
        )
        log_audit(conn, "TẠO TÀI KHOẢN", "users", str(cur.lastrowid), f"Tạo tài khoản {payload.username} ({payload.role})", user["usr"])
    return {"ok": True, "id": cur.lastrowid}


@app.put("/api/users/{user_id}")
async def update_user(user_id: int, payload: UserUpdateRequest, user: dict = Depends(require_roles("admin"))):
    with db_session() as conn:
        row = conn.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="Không tìm thấy tài khoản.")
        if payload.role and payload.role not in ROLES:
            raise HTTPException(status_code=400, detail="Vai trò không hợp lệ.")
        new_full = payload.full_name.strip() if payload.full_name is not None else row["full_name"]
        new_role = payload.role if payload.role is not None else row["role"]
        new_tram = payload.diem_tram_id if payload.diem_tram_id is not None else row["diem_tram_id"]
        new_active = int(payload.is_active) if payload.is_active is not None else row["is_active"]
        new_hash = hash_password(payload.new_password) if payload.new_password else row["password_hash"]

        conn.execute(
            """
            UPDATE users SET full_name = ?, role = ?, diem_tram_id = ?, is_active = ?, password_hash = ?
            WHERE id = ?
            """,
            (new_full, new_role, new_tram, new_active, new_hash, user_id),
        )
        log_audit(conn, "CẬP NHẬT TÀI KHOẢN", "users", str(user_id), f"Cập nhật tài khoản {row['username']}", user["usr"])
    return {"ok": True}


# ---------------------- Stations (Điểm trạm) ----------------------
@app.get("/api/stations")
async def list_stations(user: dict = Depends(get_current_user)):
    with db_session() as conn:
        rows = conn.execute("SELECT * FROM diem_tram ORDER BY id ASC").fetchall()
    return {"items": [dict(r) for r in rows]}


@app.post("/api/stations")
async def create_station(payload: StationRequest, user: dict = Depends(require_roles("admin", "manager"))):
    with db_session() as conn:
        exists = conn.execute(
            "SELECT id FROM diem_tram WHERE ma_diem_tram = ?", (payload.ma_diem_tram.strip(),)
        ).fetchone()
        if exists:
            raise HTTPException(status_code=400, detail="Mã điểm trạm đã tồn tại.")
        ts = now_iso()
        cur = conn.execute(
            """
            INSERT INTO diem_tram (ma_diem_tram, ten_diem_tram, dia_chi, ghi_chu, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (payload.ma_diem_tram.strip(), payload.ten_diem_tram.strip(), payload.dia_chi.strip(), payload.ghi_chu.strip(), ts, ts),
        )
        log_audit(conn, "THÊM ĐIỂM TRẠM", "diem_tram", str(cur.lastrowid), f"Thêm {payload.ten_diem_tram}", user["usr"])
    return {"ok": True, "id": cur.lastrowid}


@app.put("/api/stations/{station_id}")
async def update_station(station_id: int, payload: StationUpdateRequest, user: dict = Depends(require_roles("admin", "manager"))):
    with db_session() as conn:
        old = conn.execute("SELECT * FROM diem_tram WHERE id = ?", (station_id,)).fetchone()
        if not old:
            raise HTTPException(status_code=404, detail="Không tìm thấy điểm trạm.")
        conn.execute(
            """
            UPDATE diem_tram SET ten_diem_tram = ?, dia_chi = ?, ghi_chu = ?, updated_at = ?
            WHERE id = ?
            """,
            (payload.ten_diem_tram.strip(), payload.dia_chi.strip(), payload.ghi_chu.strip(), now_iso(), station_id),
        )
        log_audit(
            conn, "SỬA ĐIỂM TRẠM", "diem_tram", str(station_id),
            f"Đổi tên '{old['ten_diem_tram']}' -> '{payload.ten_diem_tram.strip()}'",
            user["usr"], old["ten_diem_tram"], payload.ten_diem_tram.strip(),
        )
    return {"ok": True}


@app.get("/api/transfers")
async def list_transfers(
    thiet_bi_id: Optional[int] = None,
    fiscal_year: int = 2026,
    user: dict = Depends(get_current_user),
):
    with db_session() as conn:
        if thiet_bi_id is not None:
            rows = conn.execute(
                "SELECT * FROM lich_su_chuyen_tram WHERE thiet_bi_id = ? ORDER BY id DESC",
                (thiet_bi_id,),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM lich_su_chuyen_tram WHERE fiscal_year = ? ORDER BY id DESC LIMIT 200",
                (fiscal_year,),
            ).fetchall()
    return {"items": [dict(r) for r in rows]}


# ---------------------- Fiscal Years (Chốt sổ & Chuyển kỳ) ----------------------
@app.get("/api/fiscal-years")
async def list_fiscal_years(user: dict = Depends(get_current_user)):
    with db_session() as conn:
        rows = conn.execute("SELECT * FROM fiscal_years ORDER BY year ASC").fetchall()
        items = []
        for r in rows:
            d = dict(r)
            cnt = conn.execute(
                "SELECT COUNT(*) FROM thiet_bi WHERE fiscal_year = ?", (d["year"],)
            ).fetchone()[0]
            d["equipment_count"] = cnt
            items.append(d)
    return {"items": items}


@app.post("/api/fiscal-years/close-and-rollover")
async def close_and_rollover_fiscal_year(
    payload: CloseFiscalYearRequest,
    user: dict = Depends(require_roles("admin")),
):
    from_year = payload.from_year
    to_year = payload.to_year
    if to_year <= from_year:
        raise HTTPException(status_code=400, detail="Năm kỳ mới phải lớn hơn năm chốt sổ.")

    ts = now_iso()
    carried = 0
    skipped = 0
    with db_session() as conn:
        conn.execute(
            "INSERT OR IGNORE INTO fiscal_years (year, status, note) VALUES (?, 'open', ?)",
            (from_year, f"Kỳ làm việc năm {from_year}"),
        )
        conn.execute(
            "INSERT OR IGNORE INTO fiscal_years (year, status, note) VALUES (?, 'open', ?)",
            (to_year, f"Kỳ làm việc năm {to_year}"),
        )
        # Lock source year
        conn.execute(
            """
            UPDATE fiscal_years
            SET status = 'locked', closed_at = ?, closed_by = ?, note = ?
            WHERE year = ?
            """,
            (ts, user["usr"], payload.note.strip() or f"Đã chốt sổ năm {from_year} và kết chuyển sang {to_year}", from_year),
        )

        # Carry over active (non-disposed) equipment to to_year as opening balance
        src_rows = conn.execute(
            "SELECT * FROM thiet_bi WHERE fiscal_year = ? AND tinh_trang != 'Đã thanh lý' ORDER BY id ASC",
            (from_year,),
        ).fetchall()

        for r in src_rows:
            item = dict(r)
            exists = conn.execute(
                "SELECT id FROM thiet_bi WHERE ma_tai_san = ? AND fiscal_year = ?",
                (item["ma_tai_san"], to_year),
            ).fetchone()
            if exists:
                skipped += 1
                continue

            dep = compute_remaining_value(item, reference_year=from_year)
            rem_val = dep["gia_tri_con_lai"] if dep.get("co_du_lieu_khau_hao") and dep.get("gia_tri_con_lai") is not None else item["gia_tri_con_lai_nhap"]
            has_dep = 1 if (dep.get("co_du_lieu_khau_hao") or item["co_du_lieu_khau_hao"]) else 0
            carry_note = item["ghi_chu"] or ""
            tag = f"[Số dư đầu kỳ {to_year} - Kết chuyển từ {from_year}]"
            if tag not in carry_note:
                carry_note = f"{carry_note} {tag}".strip()

            conn.execute(
                """
                INSERT INTO thiet_bi (
                    ma_tai_san, fiscal_year, ten_thiet_bi, nhom_thiet_bi, chung_loai, hang_san_xuat,
                    model, so_serial, nuoc_san_xuat, don_vi_tinh, so_luong, don_gia, thanh_tien,
                    nguon_kinh_phi, so_chung_tu, so_chung_tu_enc, ngay_tiep_nhan, nam_su_dung,
                    diem_tram_id, vi_tri_su_dung, nguoi_phu_trach, nguoi_phu_trach_enc,
                    thoi_gian_bao_hanh, tinh_trang, hinh_anh_path, ho_so_dinh_kem_json,
                    co_du_lieu_khau_hao, ty_le_hao_mon, gia_tri_con_lai_nhap, ghi_chu,
                    da_xac_nhan, created_by, created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    item["ma_tai_san"],
                    to_year,
                    item["ten_thiet_bi"],
                    item["nhom_thiet_bi"],
                    item["chung_loai"],
                    item["hang_san_xuat"],
                    item["model"],
                    item["so_serial"],
                    item["nuoc_san_xuat"],
                    item["don_vi_tinh"],
                    item["so_luong"],
                    item["don_gia"],
                    item["thanh_tien"],
                    item["nguon_kinh_phi"],
                    item["so_chung_tu"],
                    item["so_chung_tu_enc"],
                    item["ngay_tiep_nhan"],
                    item["nam_su_dung"],
                    item["diem_tram_id"],
                    item["vi_tri_su_dung"],
                    item["nguoi_phu_trach"],
                    item["nguoi_phu_trach_enc"],
                    item["thoi_gian_bao_hanh"],
                    item["tinh_trang"],
                    item["hinh_anh_path"],
                    item["ho_so_dinh_kem_json"],
                    has_dep,
                    item["ty_le_hao_mon"],
                    rem_val,
                    carry_note,
                    item["da_xac_nhan"],
                    user["usr"],
                    ts,
                    ts,
                ),
            )
            carried += 1

        log_audit(
            conn,
            "CHỐT SỔ & CHUYỂN KỲ",
            "fiscal_years",
            str(from_year),
            f"Chốt sổ năm {from_year} (khóa chỉ xem) và kết chuyển {carried} thiết bị sang năm {to_year} (bỏ qua {skipped} đã tồn tại).",
            user["usr"],
        )

    return {
        "ok": True,
        "from_year": from_year,
        "to_year": to_year,
        "carried_count": carried,
        "skipped_count": skipped,
        "closed_at": ts,
    }


@app.post("/api/fiscal-years/{year}/unlock")
async def unlock_fiscal_year(
    year: int,
    user: dict = Depends(require_roles("admin")),
):
    with db_session() as conn:
        conn.execute(
            "UPDATE fiscal_years SET status = 'open' WHERE year = ?",
            (year,),
        )
        log_audit(
            conn,
            "MỞ KHÓA KỲ LÀM VIỆC",
            "fiscal_years",
            str(year),
            f"Quản trị viên mở khóa kỳ làm việc năm {year}.",
            user["usr"],
        )
    return {"ok": True, "year": year, "status": "open"}


# ---------------------- Dashboard ----------------------
@app.get("/api/dashboard")
async def api_dashboard(
    diem_tram_id: Optional[int] = None,
    fiscal_year: int = 2026,
    user: dict = Depends(get_current_user),
):
    with db_session() as conn:
        summary = get_dashboard_summary(conn, diem_tram_id=diem_tram_id, fiscal_year=fiscal_year)
        summary["fiscal_year"] = _get_fiscal_year_row(conn, fiscal_year)
        return summary


# ---------------------- Equipment CRUD ----------------------
@app.get("/api/equipment")
async def list_equipment(
    diem_tram_id: Optional[int] = None,
    tinh_trang: Optional[str] = None,
    nhom_thiet_bi: Optional[str] = None,
    q: Optional[str] = None,
    fiscal_year: int = 2026,
    user: dict = Depends(get_current_user),
):
    where = ["tb.fiscal_year = ?"]
    params: list[Any] = [fiscal_year]
    if diem_tram_id is not None:
        where.append("tb.diem_tram_id = ?")
        params.append(diem_tram_id)
    if tinh_trang:
        where.append("tb.tinh_trang = ?")
        params.append(tinh_trang)
    if nhom_thiet_bi:
        where.append("tb.nhom_thiet_bi = ?")
        params.append(nhom_thiet_bi)
    if q and q.strip():
        like = f"%{q.strip()}%"
        where.append(
            "(tb.ma_tai_san LIKE ? OR tb.ten_thiet_bi LIKE ? OR tb.model LIKE ? "
            "OR tb.so_serial LIKE ? OR tb.hang_san_xuat LIKE ? OR tb.so_chung_tu LIKE ? OR tb.nguoi_phu_trach LIKE ?)"
        )
        params.extend([like] * 7)

    where_sql = ("WHERE " + " AND ".join(where)) if where else ""
    with db_session() as conn:
        rows = conn.execute(
            f"""
            SELECT tb.*, dt.ten_diem_tram
            FROM thiet_bi tb
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            {where_sql}
            ORDER BY tb.id DESC
            """,
            params,
        ).fetchall()
        rec_map = get_equipment_reconciliation_map(conn, [int(r["id"]) for r in rows])
    items = []
    for r in rows:
        item = _enrich_equipment_row(r)
        item["reconcile_info"] = rec_map.get(int(item["id"]), {})
        items.append(item)
    return {"items": items}


@app.get("/api/equipment/{equip_id}")
async def get_equipment(equip_id: int, user: dict = Depends(get_current_user)):
    with db_session() as conn:
        row = conn.execute(
            """
            SELECT tb.*, dt.ten_diem_tram
            FROM thiet_bi tb
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            WHERE tb.id = ?
            """,
            (equip_id,),
        ).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị.")
        transfers = conn.execute(
            "SELECT * FROM lich_su_chuyen_tram WHERE thiet_bi_id = ? ORDER BY id DESC", (equip_id,)
        ).fetchall()
        maint = conn.execute(
            "SELECT * FROM bao_tri WHERE thiet_bi_id = ? ORDER BY ngay_bao_tri DESC, id DESC", (equip_id,)
        ).fetchall()
    item = _enrich_equipment_row(row)
    item["lich_su_chuyen_tram"] = [dict(t) for t in transfers]
    item["lich_su_bao_tri"] = [dict(m) for m in maint]
    return item


@app.post("/api/equipment")
async def create_equipment(
    payload: EquipmentPayload,
    user: dict = Depends(require_roles("admin", "manager")),
):
    if payload.tinh_trang not in VALID_STATUSES:
        raise HTTPException(status_code=400, detail="Tình trạng sử dụng không hợp lệ.")
    ma_ts = payload.ma_tai_san.strip()
    if not ma_ts or not payload.ten_thiet_bi.strip():
        raise HTTPException(status_code=400, detail="Mã tài sản và Tên trang thiết bị không được để trống.")

    thanh_tien = compute_thanh_tien(payload.so_luong, payload.don_gia)
    ts = now_iso()

    with db_session() as conn:
        _assert_fiscal_year_open(conn, payload.fiscal_year)
        dup = conn.execute(
            "SELECT id FROM thiet_bi WHERE ma_tai_san = ? AND fiscal_year = ?",
            (ma_ts, payload.fiscal_year),
        ).fetchone()
        if dup:
            raise HTTPException(status_code=400, detail=f"Mã tài sản '{ma_ts}' đã tồn tại trong năm {payload.fiscal_year}. Không được ghi trùng.")
        station = conn.execute("SELECT id FROM diem_tram WHERE id = ?", (payload.diem_tram_id,)).fetchone()
        if not station:
            raise HTTPException(status_code=400, detail="Điểm trạm quản lý không tồn tại.")

        cur = conn.execute(
            """
            INSERT INTO thiet_bi (
                ma_tai_san, fiscal_year, ten_thiet_bi, nhom_thiet_bi, chung_loai, hang_san_xuat,
                model, so_serial, nuoc_san_xuat, don_vi_tinh, so_luong, don_gia, thanh_tien,
                nguon_kinh_phi, so_chung_tu, so_chung_tu_enc, ngay_tiep_nhan, nam_su_dung,
                diem_tram_id, vi_tri_su_dung, nguoi_phu_trach, nguoi_phu_trach_enc,
                thoi_gian_bao_hanh, tinh_trang, co_du_lieu_khau_hao, ty_le_hao_mon,
                gia_tri_con_lai_nhap, ghi_chu, da_xac_nhan, created_by, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                ma_ts,
                payload.fiscal_year,
                payload.ten_thiet_bi.strip(),
                payload.nhom_thiet_bi.strip() or "Khác",
                payload.chung_loai.strip(),
                payload.hang_san_xuat.strip(),
                payload.model.strip(),
                payload.so_serial.strip(),
                payload.nuoc_san_xuat.strip(),
                payload.don_vi_tinh.strip() or "Cái",
                payload.so_luong,
                payload.don_gia,
                thanh_tien,
                payload.nguon_kinh_phi.strip(),
                payload.so_chung_tu.strip(),
                encrypt_sensitive(payload.so_chung_tu.strip()),
                payload.ngay_tiep_nhan.strip(),
                payload.nam_su_dung,
                payload.diem_tram_id,
                payload.vi_tri_su_dung.strip(),
                payload.nguoi_phu_trach.strip(),
                encrypt_sensitive(payload.nguoi_phu_trach.strip()),
                payload.thoi_gian_bao_hanh.strip(),
                payload.tinh_trang,
                int(payload.co_du_lieu_khau_hao),
                payload.ty_le_hao_mon,
                payload.gia_tri_con_lai_nhap,
                payload.ghi_chu.strip(),
                int(payload.da_xac_nhan),
                user["usr"],
                ts,
                ts,
            ),
        )
        new_id = cur.lastrowid
        log_audit(
            conn, "THÊM THIẾT BỊ", "thiet_bi", str(new_id),
            f"Thêm thiết bị {ma_ts} - {payload.ten_thiet_bi.strip()} (Nguyên giá: {thanh_tien:,.0f} đ)",
            user["usr"],
        )
    return {"ok": True, "id": new_id, "thanh_tien": thanh_tien}


@app.put("/api/equipment/{equip_id}")
async def update_equipment(
    equip_id: int,
    payload: EquipmentPayload,
    user: dict = Depends(require_roles("admin", "manager")),
):
    if payload.tinh_trang not in VALID_STATUSES:
        raise HTTPException(status_code=400, detail="Tình trạng sử dụng không hợp lệ.")
    ma_ts = payload.ma_tai_san.strip()
    thanh_tien = compute_thanh_tien(payload.so_luong, payload.don_gia)

    with db_session() as conn:
        old = conn.execute("SELECT * FROM thiet_bi WHERE id = ?", (equip_id,)).fetchone()
        if not old:
            raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị.")
        _assert_fiscal_year_open(conn, int(old["fiscal_year"] or 2026))
        dup = conn.execute(
            "SELECT id FROM thiet_bi WHERE ma_tai_san = ? AND fiscal_year = ? AND id != ?",
            (ma_ts, int(old["fiscal_year"] or 2026), equip_id),
        ).fetchone()
        if dup:
            raise HTTPException(status_code=400, detail=f"Mã tài sản '{ma_ts}' đã thuộc về thiết bị khác.")

        conn.execute(
            """
            UPDATE thiet_bi SET
                ma_tai_san = ?, ten_thiet_bi = ?, nhom_thiet_bi = ?, chung_loai = ?,
                hang_san_xuat = ?, model = ?, so_serial = ?, nuoc_san_xuat = ?,
                don_vi_tinh = ?, so_luong = ?, don_gia = ?, thanh_tien = ?,
                nguon_kinh_phi = ?, so_chung_tu = ?, so_chung_tu_enc = ?, ngay_tiep_nhan = ?,
                nam_su_dung = ?, diem_tram_id = ?, vi_tri_su_dung = ?,
                nguoi_phu_trach = ?, nguoi_phu_trach_enc = ?, thoi_gian_bao_hanh = ?,
                tinh_trang = ?, co_du_lieu_khau_hao = ?, ty_le_hao_mon = ?,
                gia_tri_con_lai_nhap = ?, ghi_chu = ?, da_xac_nhan = ?, updated_at = ?
            WHERE id = ?
            """,
            (
                ma_ts,
                payload.ten_thiet_bi.strip(),
                payload.nhom_thiet_bi.strip() or "Khác",
                payload.chung_loai.strip(),
                payload.hang_san_xuat.strip(),
                payload.model.strip(),
                payload.so_serial.strip(),
                payload.nuoc_san_xuat.strip(),
                payload.don_vi_tinh.strip() or "Cái",
                payload.so_luong,
                payload.don_gia,
                thanh_tien,
                payload.nguon_kinh_phi.strip(),
                payload.so_chung_tu.strip(),
                encrypt_sensitive(payload.so_chung_tu.strip()),
                payload.ngay_tiep_nhan.strip(),
                payload.nam_su_dung,
                payload.diem_tram_id,
                payload.vi_tri_su_dung.strip(),
                payload.nguoi_phu_trach.strip(),
                encrypt_sensitive(payload.nguoi_phu_trach.strip()),
                payload.thoi_gian_bao_hanh.strip(),
                payload.tinh_trang,
                int(payload.co_du_lieu_khau_hao),
                payload.ty_le_hao_mon,
                payload.gia_tri_con_lai_nhap,
                payload.ghi_chu.strip(),
                int(payload.da_xac_nhan),
                now_iso(),
                equip_id,
            ),
        )
        log_audit(
            conn, "CẬP NHẬT THIẾT BỊ", "thiet_bi", str(equip_id),
            f"Cập nhật {ma_ts} - {payload.ten_thiet_bi.strip()}",
            user["usr"],
            du_lieu_cu=f"Tình trạng: {old['tinh_trang']}, SL: {old['so_luong']}, ĐG: {old['don_gia']}",
            du_lieu_moi=f"Tình trạng: {payload.tinh_trang}, SL: {payload.so_luong}, ĐG: {payload.don_gia}",
        )
    return {"ok": True, "thanh_tien": thanh_tien}


@app.post("/api/equipment/{equip_id}/transfer")
async def transfer_equipment(
    equip_id: int,
    payload: TransferRequest,
    user: dict = Depends(require_roles("admin", "manager")),
):
    with db_session() as conn:
        eq = conn.execute(
            """
            SELECT tb.*, dt.ten_diem_tram
            FROM thiet_bi tb JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            WHERE tb.id = ?
            """,
            (equip_id,),
        ).fetchone()
        if not eq:
            raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị.")
        eq_fy = int(eq["fiscal_year"] or 2026)
        _assert_fiscal_year_open(conn, eq_fy)
        dest = conn.execute("SELECT * FROM diem_tram WHERE id = ?", (payload.den_diem_tram_id,)).fetchone()
        if not dest:
            raise HTTPException(status_code=404, detail="Điểm trạm đích không tồn tại.")
        if eq["diem_tram_id"] == payload.den_diem_tram_id:
            raise HTTPException(status_code=400, detail="Thiết bị đang ở điểm trạm này rồi.")

        new_loc = payload.vi_tri_moi.strip() or eq["vi_tri_su_dung"]
        new_pic = payload.nguoi_phu_trach_moi.strip() or eq["nguoi_phu_trach"]
        ts = payload.ngay_thuc_hien.strip() or now_iso()

        conn.execute(
            """
            UPDATE thiet_bi
            SET diem_tram_id = ?, vi_tri_su_dung = ?, nguoi_phu_trach = ?, nguoi_phu_trach_enc = ?, updated_at = ?
            WHERE id = ?
            """,
            (dest["id"], new_loc, new_pic, encrypt_sensitive(new_pic), now_iso(), equip_id),
        )
        conn.execute(
            """
            INSERT INTO lich_su_chuyen_tram (
                thiet_bi_id, ma_tai_san, ten_thiet_bi,
                tu_diem_tram_id, tu_diem_tram_ten, den_diem_tram_id, den_diem_tram_ten,
                vi_tri_moi, nguoi_phu_trach_moi, ly_do, nguoi_thuc_hien, thoi_gian, fiscal_year
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                equip_id, eq["ma_tai_san"], eq["ten_thiet_bi"],
                eq["diem_tram_id"], eq["ten_diem_tram"], dest["id"], dest["ten_diem_tram"],
                new_loc, new_pic, payload.ly_do.strip(), user["usr"], ts, eq_fy,
            ),
        )
        log_audit(
            conn, "CHUYỂN ĐIỂM TRẠM", "thiet_bi", str(equip_id),
            f"Chuyển {eq['ma_tai_san']} từ '{eq['ten_diem_tram']}' sang '{dest['ten_diem_tram']}'",
            user["usr"],
        )
    return {"ok": True}


@app.post("/api/equipment/{equip_id}/upload-files")
async def upload_equipment_files(
    equip_id: int,
    hinh_anh: Optional[UploadFile] = File(default=None),
    ho_so: list[UploadFile] = File(default=[]),
    loai_tai_lieu: str = Form("Tài liệu khác"),
    mo_ta: str = Form(""),
    user: dict = Depends(require_roles("admin", "manager")),
):
    with db_session() as conn:
        eq = conn.execute("SELECT * FROM thiet_bi WHERE id = ?", (equip_id,)).fetchone()
        if not eq:
            raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị.")

        img_path = eq["hinh_anh_path"]
        if hinh_anh and hinh_anh.filename:
            img_path, _ = _save_upload_file(hinh_anh, "images")

        try:
            docs = json.loads(eq["ho_so_dinh_kem_json"] or "[]")
        except Exception:
            docs = []

        doc_type = (loai_tai_lieu or "Tài liệu khác").strip() or "Tài liệu khác"
        doc_note = (mo_ta or "").strip()
        for f in ho_so:
            if f.filename:
                rel_url, f_hash = _save_upload_file(f, "documents")
                docs.append({
                    "id": uuid.uuid4().hex[:12],
                    "ten_file": f.filename,
                    "url": rel_url,
                    "sha256": f_hash,
                    "loai_tai_lieu": doc_type,
                    "mo_ta": doc_note,
                    "nguoi_tai": user["usr"],
                    "ngay_tai": now_iso(),
                })

        conn.execute(
            "UPDATE thiet_bi SET hinh_anh_path = ?, ho_so_dinh_kem_json = ?, updated_at = ? WHERE id = ?",
            (img_path, json.dumps(docs, ensure_ascii=False), now_iso(), equip_id),
        )
        log_audit(conn, "ĐÍNH KÈM HỒ SƠ", "thiet_bi", str(equip_id), f"Cập nhật ảnh/hồ sơ ({doc_type}) cho {eq['ma_tai_san']}", user["usr"])
    return {"ok": True, "hinh_anh_path": img_path, "ho_so_dinh_kem": docs}


@app.delete("/api/equipment/{equip_id}/documents/{doc_index}")
async def delete_equipment_document(
    equip_id: int,
    doc_index: int,
    user: dict = Depends(require_roles("admin", "manager")),
):
    with db_session() as conn:
        eq = conn.execute("SELECT * FROM thiet_bi WHERE id = ?", (equip_id,)).fetchone()
        if not eq:
            raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị.")
        try:
            docs = json.loads(eq["ho_so_dinh_kem_json"] or "[]")
        except Exception:
            docs = []
        if doc_index < 0 or doc_index >= len(docs):
            raise HTTPException(status_code=404, detail="Không tìm thấy tài liệu cần xóa.")
        removed = docs.pop(doc_index)
        conn.execute(
            "UPDATE thiet_bi SET ho_so_dinh_kem_json = ?, updated_at = ? WHERE id = ?",
            (json.dumps(docs, ensure_ascii=False), now_iso(), equip_id),
        )
        log_audit(
            conn,
            "XÓA TÀI LIỆU ĐÍNH KÈM",
            "thiet_bi",
            str(equip_id),
            f"Xóa tài liệu '{removed.get('ten_file', '')}' khỏi thiết bị {eq['ma_tai_san']}",
            user["usr"],
        )
    return {"ok": True, "ho_so_dinh_kem": docs}


@app.delete("/api/equipment/{equip_id}")
async def delete_equipment(
    equip_id: int,
    ly_do: str = Query(default=""),
    user: dict = Depends(require_roles("admin")),
):
    with db_session() as conn:
        eq = conn.execute("SELECT * FROM thiet_bi WHERE id = ?", (equip_id,)).fetchone()
        if not eq:
            raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị.")
        _assert_fiscal_year_open(conn, int(eq["fiscal_year"] or 2026))
        # Yêu cầu 9: Không tự ý xóa dữ liệu đã xác nhận
        if eq["da_xac_nhan"]:
            raise HTTPException(
                status_code=400,
                detail="Không được phép tự ý xóa thiết bị đã xác nhận! Vui lòng lập hồ sơ Thanh lý hoặc chuyển trạng thái.",
            )
        conn.execute("DELETE FROM thiet_bi WHERE id = ?", (equip_id,))
        log_audit(conn, "XÓA THIẾT BỊ", "thiet_bi", str(equip_id), f"Xóa nháp {eq['ma_tai_san']} ({ly_do})", user["usr"])
    return {"ok": True}


# ---------------------- Maintenance (Bảo trì) ----------------------
@app.get("/api/maintenance")
async def list_maintenance(
    thiet_bi_id: Optional[int] = None,
    diem_tram_id: Optional[int] = None,
    fiscal_year: int = 2026,
    user: dict = Depends(get_current_user),
):
    where = ["tb.fiscal_year = ?"]
    params: list[Any] = [fiscal_year]
    if thiet_bi_id is not None:
        where.append("bt.thiet_bi_id = ?")
        params.append(thiet_bi_id)
    if diem_tram_id is not None:
        where.append("tb.diem_tram_id = ?")
        params.append(diem_tram_id)
    where_sql = ("WHERE " + " AND ".join(where)) if where else ""
    with db_session() as conn:
        rows = conn.execute(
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
    items = []
    for r in rows:
        d = dict(r)
        try:
            d["ho_so_dinh_kem"] = json.loads(d.get("ho_so_dinh_kem_json") or "[]")
        except Exception:
            d["ho_so_dinh_kem"] = []
        items.append(d)
    return {"items": items}


@app.post("/api/maintenance")
async def create_maintenance(
    thiet_bi_id: int = Form(...),
    ngay_bao_tri: str = Form(...),
    noi_dung_sua_chua: str = Form(...),
    chi_phi: float = Form(0),
    don_vi_sua_chua: str = Form(""),
    nguoi_thuc_hien: str = Form(""),
    lich_bao_duong_tiep_theo: str = Form(""),
    trang_thai_sau_bao_tri: str = Form(""),
    loai_cong_viec: str = Form("Bảo dưỡng / Sửa chữa"),
    so_giay_chung_nhan: str = Form(""),
    ket_qua: str = Form(""),
    ho_so: list[UploadFile] = File(default=[]),
    user: dict = Depends(require_roles("admin", "manager")),
):
    if chi_phi < 0:
        raise HTTPException(status_code=400, detail="Chi phí sửa chữa không được âm.")
    with db_session() as conn:
        eq = conn.execute("SELECT * FROM thiet_bi WHERE id = ?", (thiet_bi_id,)).fetchone()
        if not eq:
            raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị.")
        eq_fy = int(eq["fiscal_year"] or 2026)
        _assert_fiscal_year_open(conn, eq_fy)

        docs = []
        for f in ho_so:
            if f.filename:
                rel_url, f_hash = _save_upload_file(f, "maintenance")
                docs.append({"ten_file": f.filename, "url": rel_url, "sha256": f_hash, "ngay_tai": now_iso()})

        work_type = (loai_cong_viec or "Bảo dưỡng / Sửa chữa").strip() or "Bảo dưỡng / Sửa chữa"
        cur = conn.execute(
            """
            INSERT INTO bao_tri (
                thiet_bi_id, ngay_bao_tri, noi_dung_sua_chua, chi_phi,
                don_vi_sua_chua, nguoi_thuc_hien, lich_bao_duong_tiep_theo,
                trang_thai_sau_bao_tri, loai_cong_viec, so_giay_chung_nhan, ket_qua,
                ho_so_dinh_kem_json, created_by, created_at, fiscal_year
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                thiet_bi_id, ngay_bao_tri.strip(), noi_dung_sua_chua.strip(), chi_phi,
                don_vi_sua_chua.strip(), nguoi_thuc_hien.strip(), lich_bao_duong_tiep_theo.strip(),
                trang_thai_sau_bao_tri.strip(), work_type, so_giay_chung_nhan.strip(), ket_qua.strip(),
                json.dumps(docs, ensure_ascii=False),
                user["usr"], now_iso(), eq_fy,
            ),
        )
        if trang_thai_sau_bao_tri and trang_thai_sau_bao_tri in VALID_STATUSES:
            conn.execute(
                "UPDATE thiet_bi SET tinh_trang = ?, updated_at = ? WHERE id = ?",
                (trang_thai_sau_bao_tri, now_iso(), thiet_bi_id),
            )
        log_audit(
            conn, f"GHI NHẬN {work_type.upper()}", "bao_tri", str(cur.lastrowid),
            f"{work_type} {eq['ma_tai_san']} ngày {ngay_bao_tri} (Chi phí: {chi_phi:,.0f} đ)",
            user["usr"],
        )
    return {"ok": True, "id": cur.lastrowid}


# ---------------------- Disposal (Thanh lý) ----------------------
@app.get("/api/disposal")
async def list_disposal(
    trang_thai_ho_so: Optional[str] = None,
    diem_tram_id: Optional[int] = None,
    fiscal_year: int = 2026,
    user: dict = Depends(get_current_user),
):
    where = ["tb.fiscal_year = ?"]
    params: list[Any] = [fiscal_year]
    if trang_thai_ho_so:
        where.append("tl.trang_thai_ho_so = ?")
        params.append(trang_thai_ho_so)
    if diem_tram_id is not None:
        where.append("tb.diem_tram_id = ?")
        params.append(diem_tram_id)
    where_sql = ("WHERE " + " AND ".join(where)) if where else ""
    with db_session() as conn:
        rows = conn.execute(
            f"""
            SELECT tl.*, dt.ten_diem_tram
            FROM thanh_ly tl
            JOIN thiet_bi tb ON tb.id = tl.thiet_bi_id
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            {where_sql}
            ORDER BY tl.id DESC
            """,
            params,
        ).fetchall()
    items = []
    for r in rows:
        d = dict(r)
        try:
            d["ho_so_dinh_kem"] = json.loads(d.get("ho_so_dinh_kem_json") or "[]")
        except Exception:
            d["ho_so_dinh_kem"] = []
        items.append(d)
    return {"items": items}


@app.post("/api/disposal")
async def create_disposal(
    thiet_bi_id: int = Form(...),
    ly_do_thanh_ly: str = Form(...),
    tinh_trang_thuc_te: str = Form(""),
    de_xuat_thanh_ly: str = Form(""),
    ngay_lap_de_xuat: str = Form(""),
    ngay_phe_duyet: str = Form(""),
    so_quyet_dinh: str = Form(""),
    ngay_thanh_ly: str = Form(""),
    ho_so: list[UploadFile] = File(default=[]),
    user: dict = Depends(require_roles("admin", "manager")),
):
    with db_session() as conn:
        eq = conn.execute("SELECT * FROM thiet_bi WHERE id = ?", (thiet_bi_id,)).fetchone()
        if not eq:
            raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị.")
        eq_fy = int(eq["fiscal_year"] or 2026)
        _assert_fiscal_year_open(conn, eq_fy)

        docs = []
        for f in ho_so:
            if f.filename:
                rel_url, f_hash = _save_upload_file(f, "disposal")
                docs.append({"ten_file": f.filename, "url": rel_url, "sha256": f_hash})

        is_done = bool(so_quyet_dinh.strip() and ngay_thanh_ly.strip())
        if is_done and user["role"] != "admin":
            raise HTTPException(status_code=403, detail="Chỉ Quản trị viên (Trưởng trạm) mới có quyền phê duyệt hoàn tất thanh lý.")

        status_doc = "Đã thanh lý" if is_done else "Chờ thanh lý"
        ts = now_iso()

        cur = conn.execute(
            """
            INSERT INTO thanh_ly (
                thiet_bi_id, ma_tai_san, ten_thiet_bi, nam_su_dung, nguyen_gia,
                ly_do_thanh_ly, tinh_trang_thuc_te, de_xuat_thanh_ly, ngay_lap_de_xuat,
                ngay_phe_duyet, so_quyet_dinh, ngay_thanh_ly, trang_thai_ho_so,
                ho_so_dinh_kem_json, created_by, approved_by, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                thiet_bi_id, eq["ma_tai_san"], eq["ten_thiet_bi"], eq["nam_su_dung"], eq["thanh_tien"],
                ly_do_thanh_ly.strip(), tinh_trang_thuc_te.strip(), de_xuat_thanh_ly.strip(),
                ngay_lap_de_xuat.strip(), ngay_phe_duyet.strip(), so_quyet_dinh.strip(),
                ngay_thanh_ly.strip(), status_doc, json.dumps(docs, ensure_ascii=False),
                user["usr"], user["usr"] if is_done else "", ts, ts,
            ),
        )
        conn.execute(
            "UPDATE thiet_bi SET tinh_trang = ?, updated_at = ? WHERE id = ?",
            (status_doc, ts, thiet_bi_id),
        )
        log_audit(
            conn, "HỒ SƠ THANH LÝ", "thanh_ly", str(cur.lastrowid),
            f"Lập hồ sơ {status_doc} cho {eq['ma_tai_san']} - {eq['ten_thiet_bi']}",
            user["usr"],
        )
    return {"ok": True, "id": cur.lastrowid, "trang_thai_ho_so": status_doc}


@app.put("/api/disposal/{disposal_id}/approve")
async def approve_disposal(
    disposal_id: int,
    payload: DisposalApproveRequest,
    user: dict = Depends(require_roles("admin")),
):
    with db_session() as conn:
        rec = conn.execute("SELECT * FROM thanh_ly WHERE id = ?", (disposal_id,)).fetchone()
        if not rec:
            raise HTTPException(status_code=404, detail="Không tìm thấy hồ sơ thanh lý.")
        _assert_fiscal_year_open(conn, int(rec["fiscal_year"] or 2026))
        ts = now_iso()
        conn.execute(
            """
            UPDATE thanh_ly
            SET so_quyet_dinh = ?, ngay_phe_duyet = ?, ngay_thanh_ly = ?,
                trang_thai_ho_so = 'Đã thanh lý', approved_by = ?, updated_at = ?
            WHERE id = ?
            """,
            (payload.so_quyet_dinh.strip(), payload.ngay_phe_duyet.strip(), payload.ngay_thanh_ly.strip(), user["usr"], ts, disposal_id),
        )
        conn.execute(
            "UPDATE thiet_bi SET tinh_trang = 'Đã thanh lý', updated_at = ? WHERE id = ?",
            (ts, rec["thiet_bi_id"]),
        )
        log_audit(
            conn, "PHÊ DUYỆT THANH LÝ", "thanh_ly", str(disposal_id),
            f"Duyệt thanh lý {rec['ma_tai_san']} theo QĐ {payload.so_quyet_dinh}",
            user["usr"],
        )
    return {"ok": True}


# ---------------------- OCR & Multi-file Import ----------------------
@app.post("/api/ocr/analyze")
async def api_ocr_analyze(
    files: list[UploadFile] = File(...),
    loai_tai_lieu: str = Form("Tự động phân loại"),
    user: dict = Depends(require_roles("admin", "manager")),
):
    if not files:
        raise HTTPException(status_code=400, detail="Vui lòng chọn ít nhất 1 tệp để tải lên.")

    results = []
    with db_session() as conn:
        for f in files:
            if not f.filename:
                continue
            data = await f.read()
            res = analyze_uploaded_file(conn, f.filename, data, user_doc_type=loai_tai_lieu)
            # Lưu tạm bản gốc vào uploads/ocr_imports để có thể đính kèm sau
            ext = Path(f.filename).suffix.lower()
            if ext in ALLOWED_UPLOAD_EXTENSIONS and not res["parse_error"]:
                safe_name = f"{res['file_hash'][:16]}_{Path(f.filename).name}"
                dest = UPLOAD_DIR / "ocr_imports" / safe_name
                dest.parent.mkdir(parents=True, exist_ok=True)
                dest.write_bytes(data)
                res["temp_url"] = f"/uploads/ocr_imports/{safe_name}"
            results.append(res)
    return {"files": results}


@app.post("/api/ocr/confirm")
async def api_ocr_confirm(
    payload: OcrConfirmRequest,
    user: dict = Depends(require_roles("admin", "manager")),
):
    ts = now_iso()
    saved_docs = 0
    skipped_docs = 0
    saved_items = 0
    skipped_items: list[dict[str, str]] = []

    with db_session() as conn:
        _assert_fiscal_year_open(conn, payload.fiscal_year)
        stations = {r["ten_diem_tram"].lower(): r["id"] for r in conn.execute("SELECT id, ten_diem_tram FROM diem_tram").fetchall()}
        default_station = conn.execute("SELECT id FROM diem_tram WHERE id = ?", (payload.diem_tram_id,)).fetchone()
        if not default_station:
            raise HTTPException(status_code=400, detail="Điểm trạm mặc định không tồn tại.")

        for doc in payload.documents:
            dup = conn.execute("SELECT id FROM tai_lieu_chung_tu WHERE file_hash = ?", (doc.file_hash,)).fetchone()
            if dup:
                skipped_docs += 1
                continue
            conn.execute(
                """
                INSERT INTO tai_lieu_chung_tu (
                    loai_tai_lieu, ten_file_goc, duong_dan, file_hash, so_chung_tu,
                    ket_qua_ocr_json, co_du_lieu_benh_nhan, trang_thai, nguoi_tai, thoi_gian_tai
                ) VALUES (?, ?, ?, ?, ?, ?, ?, 'Đã xác nhận', ?, ?)
                """,
                (
                    doc.loai_tai_lieu,
                    doc.filename,
                    f"/uploads/ocr_imports/{doc.file_hash[:16]}_{Path(doc.filename).name}",
                    doc.file_hash,
                    doc.so_chung_tu,
                    json.dumps({"preview": doc.raw_text_preview[:500]}, ensure_ascii=False),
                    int(doc.co_du_lieu_benh_nhan),
                    user["usr"],
                    ts,
                ),
            )
            saved_docs += 1

        for raw_item in payload.items:
            ma_ts = str(raw_item.get("ma_tai_san") or "").strip()
            ten_tb = str(raw_item.get("ten_thiet_bi") or "").strip()
            if not ma_ts or not ten_tb:
                skipped_items.append({"ma_tai_san": ma_ts or "(Trống)", "ly_do": "Thiếu mã tài sản hoặc tên thiết bị"})
                continue

            dup_eq = conn.execute(
                "SELECT id FROM thiet_bi WHERE ma_tai_san = ? AND fiscal_year = ?",
                (ma_ts, payload.fiscal_year),
            ).fetchone()
            if dup_eq:
                if payload.bo_qua_trung_ma:
                    skipped_items.append({"ma_tai_san": ma_ts, "ly_do": "Trùng mã tài sản đã có"})
                    continue
                raise HTTPException(status_code=400, detail=f"Mã tài sản '{ma_ts}' bị trùng lặp.")

            qty = float(raw_item.get("so_luong") or 1)
            price = float(raw_item.get("don_gia") or 0)
            thanh_tien = compute_thanh_tien(qty, price)
            st_name = str(raw_item.get("diem_tram_ten") or "").strip().lower()
            st_id = stations.get(st_name, payload.diem_tram_id)
            tinh_trang = str(raw_item.get("tinh_trang") or "Đang sử dụng tốt").strip()
            if tinh_trang not in VALID_STATUSES:
                tinh_trang = "Đang sử dụng tốt"
            so_ct = str(raw_item.get("so_chung_tu") or "").strip()
            pic = str(raw_item.get("nguoi_phu_trach") or "").strip()

            conn.execute(
                """
                INSERT INTO thiet_bi (
                    ma_tai_san, fiscal_year, ten_thiet_bi, nhom_thiet_bi, chung_loai, hang_san_xuat,
                    model, so_serial, nuoc_san_xuat, don_vi_tinh, so_luong, don_gia, thanh_tien,
                    nguon_kinh_phi, so_chung_tu, so_chung_tu_enc, ngay_tiep_nhan, nam_su_dung,
                    diem_tram_id, vi_tri_su_dung, nguoi_phu_trach, nguoi_phu_trach_enc,
                    thoi_gian_bao_hanh, tinh_trang, da_xac_nhan, created_by, created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?, ?)
                """,
                (
                    ma_ts, payload.fiscal_year, ten_tb,
                    str(raw_item.get("nhom_thiet_bi") or "Khác").strip() or "Khác",
                    str(raw_item.get("chung_loai") or "").strip(),
                    str(raw_item.get("hang_san_xuat") or "").strip(),
                    str(raw_item.get("model") or "").strip(),
                    str(raw_item.get("so_serial") or "").strip(),
                    str(raw_item.get("nuoc_san_xuat") or "").strip(),
                    str(raw_item.get("don_vi_tinh") or "Cái").strip() or "Cái",
                    qty, price, thanh_tien,
                    str(raw_item.get("nguon_kinh_phi") or "").strip(),
                    so_ct, encrypt_sensitive(so_ct),
                    str(raw_item.get("ngay_tiep_nhan") or payload.ngay_thuc_hien or "").strip(),
                    raw_item.get("nam_su_dung"),
                    st_id,
                    str(raw_item.get("vi_tri_su_dung") or "").strip(),
                    pic, encrypt_sensitive(pic),
                    str(raw_item.get("thoi_gian_bao_hanh") or "").strip(),
                    tinh_trang, user["usr"], ts, ts,
                ),
            )
            saved_items += 1

        log_audit(
            conn, "NHẬP DỮ LIỆU OCR/EXCEL", "thiet_bi", "batch",
            f"Lưu {saved_items} thiết bị, {saved_docs} chứng từ (Bỏ qua trùng: {len(skipped_items)} thiết bị, {skipped_docs} file)",
            user["usr"],
        )

    return {
        "ok": True,
        "saved_items": saved_items,
        "saved_docs": saved_docs,
        "skipped_docs": skipped_docs,
        "skipped_items": skipped_items,
    }


@app.get("/api/documents")
async def list_documents(user: dict = Depends(get_current_user)):
    with db_session() as conn:
        rows = conn.execute("SELECT * FROM tai_lieu_chung_tu ORDER BY id DESC LIMIT 100").fetchall()
    return {"items": [dict(r) for r in rows]}


@app.get("/api/ocr/template")
async def download_excel_template(user: dict = Depends(get_current_user)):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Mau_nhap_thiet_bi"
    headers = [
        "Mã tài sản", "Tên trang thiết bị", "Nhóm thiết bị", "Chủng loại",
        "Hãng sản xuất", "Model", "Số serial", "Nước sản xuất", "Đơn vị tính",
        "Số lượng", "Đơn giá", "Thành tiền", "Nguồn kinh phí", "Số chứng từ",
        "Ngày tiếp nhận", "Năm sử dụng", "Điểm trạm", "Vị trí sử dụng",
        "Người phụ trách", "Thời gian bảo hành", "Tình trạng",
    ]
    ws.append(headers)
    buf = io.BytesIO()
    wb.save(buf)
    return Response(
        content=buf.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="mau_nhap_thiet_bi_langbiang.xlsx"'},
    )


# ---------------------- Reports ----------------------
@app.get("/api/reports/preview")
async def preview_report(
    report_type: str = Query(...),
    diem_tram_id: Optional[int] = Query(default=None),
    tinh_trang: Optional[str] = Query(default=None),
    fiscal_year: int = Query(default=2026),
    doc_date: str = Query(default=""),
    user: dict = Depends(get_current_user),
):
    if report_type not in REPORT_TITLES:
        raise HTTPException(status_code=400, detail="Loại báo cáo không hợp lệ.")
    with db_session() as conn:
        return build_report_data(
            conn, report_type, diem_tram_id=diem_tram_id, tinh_trang=tinh_trang,
            fiscal_year=fiscal_year, doc_date=doc_date,
        )


@app.get("/api/reports/export")
async def export_report(
    report_type: str = Query(...),
    fmt: str = Query("xlsx"),
    diem_tram_id: Optional[int] = Query(default=None),
    tinh_trang: Optional[str] = Query(default=None),
    fiscal_year: int = Query(default=2026),
    doc_date: str = Query(default=""),
    user: dict = Depends(get_current_user),
):
    if report_type not in REPORT_TITLES:
        raise HTTPException(status_code=400, detail="Loại báo cáo không hợp lệ.")
    with db_session() as conn:
        data = build_report_data(
            conn, report_type, diem_tram_id=diem_tram_id, tinh_trang=tinh_trang,
            fiscal_year=fiscal_year, doc_date=doc_date,
        )
        log_audit(conn, "XUẤT BÁO CÁO", "reports", report_type, f"Xuất báo cáo {report_type} ({fmt}) năm {fiscal_year}", user["usr"])

    if fmt == "xlsx":
        content = export_report_excel(data)
        media = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ext = "xlsx"
    elif fmt == "pdf":
        content = export_report_pdf(data)
        media = "application/pdf"
        ext = "pdf"
    elif fmt == "docx":
        content = export_report_word(data)
        media = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        ext = "docx"
    else:
        raise HTTPException(status_code=400, detail="Định dạng xuất không hợp lệ (hỗ trợ xlsx, pdf, docx).")

    filename = f"baocao_{report_type}.{ext}"
    return Response(
        content=content,
        media_type=media,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


# ---------------------- Vouchers (Biểu mẫu & Chứng từ) ----------------------
@app.get("/api/vouchers/preview")
async def preview_voucher(
    voucher_type: str = Query(...),
    diem_tram_id: Optional[int] = Query(default=None),
    so_phieu: str = Query(""),
    ngay_lap: str = Query(""),
    nguoi_lap: str = Query(""),
    ben_giao: str = Query(""),
    ben_nhan: str = Query(""),
    ly_do: str = Query(""),
    fiscal_year: int = Query(default=2026),
    user: dict = Depends(get_current_user),
):
    if voucher_type not in VOUCHER_TEMPLATES:
        raise HTTPException(status_code=400, detail="Loại biểu mẫu chứng từ không hợp lệ.")
    with db_session() as conn:
        return build_voucher_data(
            conn, voucher_type, diem_tram_id=diem_tram_id,
            so_phieu=so_phieu, ngay_lap=ngay_lap, nguoi_lap=nguoi_lap,
            ben_giao=ben_giao, ben_nhan=ben_nhan, ly_do=ly_do,
            fiscal_year=fiscal_year,
        )


@app.get("/api/vouchers/export")
async def export_voucher(
    voucher_type: str = Query(...),
    fmt: str = Query("pdf"),
    diem_tram_id: Optional[int] = Query(default=None),
    so_phieu: str = Query(""),
    ngay_lap: str = Query(""),
    nguoi_lap: str = Query(""),
    ben_giao: str = Query(""),
    ben_nhan: str = Query(""),
    ly_do: str = Query(""),
    fiscal_year: int = Query(default=2026),
    user: dict = Depends(get_current_user),
):
    if voucher_type not in VOUCHER_TEMPLATES:
        raise HTTPException(status_code=400, detail="Loại biểu mẫu chứng từ không hợp lệ.")
    with db_session() as conn:
        data = build_voucher_data(
            conn, voucher_type, diem_tram_id=diem_tram_id,
            so_phieu=so_phieu, ngay_lap=ngay_lap, nguoi_lap=nguoi_lap,
            ben_giao=ben_giao, ben_nhan=ben_nhan, ly_do=ly_do,
            fiscal_year=fiscal_year,
        )
        log_audit(conn, "XUẤT BIỂU MẪU", "vouchers", voucher_type, f"Xuất biểu mẫu {voucher_type} ({fmt}) năm {fiscal_year}", user["usr"])

    if fmt == "pdf":
        content = export_voucher_pdf(data)
        media = "application/pdf"
    elif fmt == "docx":
        content = export_voucher_word(data)
        media = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    elif fmt == "xlsx":
        content = export_voucher_excel(data)
        media = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    else:
        raise HTTPException(status_code=400, detail="Định dạng không hỗ trợ (chọn pdf, docx hoặc xlsx).")

    return Response(
        content=content,
        media_type=media,
        headers={"Content-Disposition": f'attachment; filename="bieumau_{voucher_type}.{fmt}"'},
    )


# ---------------------- Audit Logs & Backup/Restore ----------------------
@app.get("/api/audit-logs")
async def list_audit_logs(limit: int = 150, user: dict = Depends(get_current_user)):
    with db_session() as conn:
        rows = conn.execute(
            "SELECT * FROM lich_su_he_thong ORDER BY id DESC LIMIT ?", (min(limit, 500),)
        ).fetchall()
    return {"items": [dict(r) for r in rows]}


@app.get("/api/backup/download")
async def download_backup(user: dict = Depends(require_roles("admin"))):
    zip_bytes = create_backup_zip()
    with db_session() as conn:
        log_audit(conn, "SAO LƯU DỮ LIỆU", "system", "backup", "Tải bản sao lưu toàn hệ thống (.zip)", user["usr"])
    return StreamingResponse(
        io.BytesIO(zip_bytes),
        media_type="application/zip",
        headers={"Content-Disposition": 'attachment; filename="backup_ttbyt_langbiang.zip"'},
    )


@app.post("/api/backup/restore")
async def restore_backup(
    file: UploadFile = File(...),
    user: dict = Depends(require_roles("admin")),
):
    raw = await file.read()
    try:
        info = restore_backup_zip(raw)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    with db_session() as conn:
        log_audit(conn, "KHÔI PHỤC DỮ LIỆU", "system", "restore", f"Khôi phục từ file {file.filename}", user["usr"])
    return {"ok": True, **info}


# ---------------------- Thông tư 22/2026/TT-BYT ----------------------
@app.get("/api/circular22/summary")
async def get_circular22_summary(
    diem_tram_id: Optional[int] = None,
    nhom_stt: str = "",
    trang_thai: str = "",
    search: str = "",
    user: dict = Depends(get_current_user),
):
    with db_session() as conn:
        return build_circular22_summary(
            conn,
            diem_tram_id=diem_tram_id,
            nhom_stt=nhom_stt,
            trang_thai=trang_thai,
            search=search,
        )


@app.put("/api/circular22/items/{stt}")
async def update_circular22_item(
    stt: int,
    payload: Circular22MappingRequest,
    user: dict = Depends(require_roles("admin", "manager")),
):
    if stt < 1 or stt > 155:
        raise HTTPException(status_code=400, detail="STT danh mục Thông tư 22/2026 không hợp lệ (1-155).")
    if payload.trang_thai_danh_gia not in ("auto", "da_co", "chua_co"):
        raise HTTPException(status_code=400, detail="Trạng thái đánh giá không hợp lệ.")

    ts = now_iso()
    ids_json = json.dumps(sorted(set(payload.thiet_bi_ids)), ensure_ascii=False)
    with db_session() as conn:
        if (
            payload.trang_thai_danh_gia == "auto"
            and not payload.thiet_bi_ids
            and payload.so_luong_ngoai == 0
            and not payload.ghi_chu.strip()
        ):
            conn.execute("DELETE FROM thong_tu_22_doi_chieu WHERE tt_stt = ?", (stt,))
        else:
            conn.execute(
                """
                INSERT INTO thong_tu_22_doi_chieu (
                    tt_stt, trang_thai_danh_gia, thiet_bi_ids_json, so_luong_ngoai, ghi_chu, updated_by, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(tt_stt) DO UPDATE SET
                    trang_thai_danh_gia = excluded.trang_thai_danh_gia,
                    thiet_bi_ids_json = excluded.thiet_bi_ids_json,
                    so_luong_ngoai = excluded.so_luong_ngoai,
                    ghi_chu = excluded.ghi_chu,
                    updated_by = excluded.updated_by,
                    updated_at = excluded.updated_at
                """,
                (stt, payload.trang_thai_danh_gia, ids_json, payload.so_luong_ngoai, payload.ghi_chu.strip(), user["usr"], ts),
            )
        log_audit(
            conn,
            "ĐỐI CHIẾU TT22/2026",
            "thong_tu_22",
            str(stt),
            f"Cập nhật đối chiếu STT {stt}: chế độ={payload.trang_thai_danh_gia}, số TB ghép={len(payload.thiet_bi_ids)}",
            user["usr"],
        )
    return {"ok": True}


@app.get("/api/circular22/export")
async def export_circular22_report(
    diem_tram_id: Optional[int] = None,
    user: dict = Depends(get_current_user),
):
    with db_session() as conn:
        station_name = "Tất cả 3 điểm trạm"
        if diem_tram_id:
            st_row = conn.execute("SELECT ten_diem_tram FROM diem_tram WHERE id = ?", (diem_tram_id,)).fetchone()
            if st_row:
                station_name = st_row["ten_diem_tram"]
        summary = build_circular22_summary(conn, diem_tram_id=diem_tram_id)
    content = export_circular22_excel(summary, station_name=station_name)
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="Doi_chieu_Thong_tu_22_2026_TT_BYT.xlsx"'},
    )


# ---------------------- Chỉ tiêu 14 (TTB) & Chỉ tiêu 16 (Bảo dưỡng) ----------------------
class TieuChiFormSavePayload(BaseModel):
    data: dict[str, Any]
    fiscal_year: int = 2026


@app.get("/api/tieuchi/{criterion}/forms")
async def list_tieuchi_forms(
    criterion: str,
    fiscal_year: int = Query(default=2026),
    user: dict = Depends(get_current_user),
):
    if criterion not in ("tc14", "tc16"):
        raise HTTPException(status_code=400, detail="Chỉ tiêu không hợp lệ (chỉ hỗ trợ tc14 hoặc tc16).")
    catalog = discover_forms(criterion)
    with db_session() as conn:
        rows = conn.execute(
            "SELECT form_id, updated_by, updated_at FROM tieuchi_forms WHERE criterion = ? AND fiscal_year = ?",
            (criterion, fiscal_year),
        ).fetchall()
    saved_map = {r["form_id"]: dict(r) for r in rows}

    items = []
    for item in catalog:
        skey = _tieuchi_storage_key(item["form_id"], fiscal_year)
        saved = saved_map.get(skey)
        items.append({
            "form_id": item["form_id"],
            "criterion": item["criterion"],
            "code": item["code"],
            "title": item["title"],
            "file_type": item["file_type"],
            "group_key": item["group_key"],
            "group_label": item["group_label"],
            "filename": item["filename"],
            "rel_path": item["rel_path"],
            "fiscal_year": fiscal_year,
            "has_saved": saved is not None,
            "updated_by": saved["updated_by"] if saved else "",
            "updated_at": saved["updated_at"] if saved else "",
        })
    return {"criterion": criterion, "fiscal_year": fiscal_year, "total": len(items), "items": items}


@app.get("/api/tieuchi/forms/{form_id}")
async def get_tieuchi_form(
    form_id: str,
    fiscal_year: int = Query(default=2026),
    user: dict = Depends(get_current_user),
):
    meta = get_form_meta(form_id)
    if not meta:
        raise HTTPException(status_code=404, detail="Không tìm thấy biểu mẫu.")
    skey = _tieuchi_storage_key(form_id, fiscal_year)
    with db_session() as conn:
        row = conn.execute(
            "SELECT data_json, updated_by, updated_at FROM tieuchi_forms WHERE form_id = ? AND fiscal_year = ?",
            (skey, fiscal_year),
        ).fetchone()
    if row:
        data = normalize_decree30_structure(json.loads(row["data_json"]))
        updated_by = row["updated_by"]
        updated_at = row["updated_at"]
        has_saved = True
    else:
        data = apply_doc_date_to_structure(parse_form_file(meta), fiscal_year=fiscal_year)
        updated_by = ""
        updated_at = ""
        has_saved = False

    return {
        "form_id": meta["form_id"],
        "criterion": meta["criterion"],
        "code": meta["code"],
        "title": meta["title"],
        "file_type": meta["file_type"],
        "group_key": meta["group_key"],
        "group_label": meta["group_label"],
        "filename": meta["filename"],
        "fiscal_year": fiscal_year,
        "has_saved": has_saved,
        "updated_by": updated_by,
        "updated_at": updated_at,
        "data": data,
    }


@app.put("/api/tieuchi/forms/{form_id}")
async def save_tieuchi_form(
    form_id: str,
    payload: TieuChiFormSavePayload,
    fiscal_year: Optional[int] = Query(default=None),
    user: dict = Depends(require_roles("admin", "manager")),
):
    meta = get_form_meta(form_id)
    if not meta:
        raise HTTPException(status_code=404, detail="Không tìm thấy biểu mẫu.")
    fy = fiscal_year if fiscal_year is not None else payload.fiscal_year
    skey = _tieuchi_storage_key(form_id, fy)
    ts = now_iso()
    data_str = json.dumps(payload.data, ensure_ascii=False)
    with db_session() as conn:
        _assert_fiscal_year_open(conn, fy)
        conn.execute(
            """
            INSERT INTO tieuchi_forms (
                form_id, criterion, code, title, group_key, group_label, rel_path, data_json, updated_by, updated_at, fiscal_year
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(form_id) DO UPDATE SET
                data_json = excluded.data_json,
                updated_by = excluded.updated_by,
                updated_at = excluded.updated_at,
                fiscal_year = excluded.fiscal_year
            """,
            (
                skey,
                meta["criterion"],
                meta["code"],
                meta["title"],
                meta["group_key"],
                meta["group_label"],
                meta["rel_path"],
                data_str,
                user["usr"],
                ts,
                fy,
            ),
        )
    return {"ok": True, "fiscal_year": fy, "updated_at": ts, "updated_by": user["usr"]}


@app.post("/api/tieuchi/forms/{form_id}/reset")
async def reset_tieuchi_form(
    form_id: str,
    fiscal_year: int = Query(default=2026),
    user: dict = Depends(require_roles("admin", "manager")),
):
    meta = get_form_meta(form_id)
    if not meta:
        raise HTTPException(status_code=404, detail="Không tìm thấy biểu mẫu.")
    skey = _tieuchi_storage_key(form_id, fiscal_year)
    with db_session() as conn:
        _assert_fiscal_year_open(conn, fiscal_year)
        conn.execute("DELETE FROM tieuchi_forms WHERE form_id = ? AND fiscal_year = ?", (skey, fiscal_year))
        log_audit(conn, "KHÔI PHỤC BIỂU MẪU", "tieuchi_forms", skey, f"Khôi phục gốc {meta['filename']} (năm {fiscal_year})", user["usr"])
    data = apply_doc_date_to_structure(parse_form_file(meta), fiscal_year=fiscal_year)
    return {"ok": True, "data": data}


@app.get("/api/tieuchi/forms/{form_id}/file")
async def get_tieuchi_form_raw_file(
    form_id: str,
    user: dict = Depends(get_current_user),
):
    meta = get_form_meta(form_id)
    if not meta:
        raise HTTPException(status_code=404, detail="Không tìm thấy tài liệu.")
    template_path = Path(meta["template_path"])
    ft = meta.get("file_type", "pdf")
    media_map = {
        "pdf": "application/pdf",
        "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }
    return Response(
        content=template_path.read_bytes(),
        media_type=media_map.get(ft, "application/octet-stream"),
        headers={"Content-Disposition": f'inline; filename="{meta["filename"]}"'},
    )


@app.get("/api/tieuchi/forms/{form_id}/export-docx")
async def export_tieuchi_form_docx(
    form_id: str,
    fiscal_year: int = Query(default=2026),
    doc_date: str = Query(default=""),
    user: dict = Depends(get_current_user),
):
    meta = get_form_meta(form_id)
    if not meta:
        raise HTTPException(status_code=404, detail="Không tìm thấy biểu mẫu.")
    template_path = Path(meta["template_path"])
    ft = meta.get("file_type", "docx")
    skey = _tieuchi_storage_key(form_id, fiscal_year)
    with db_session() as conn:
        row = conn.execute(
            "SELECT data_json FROM tieuchi_forms WHERE form_id = ? AND fiscal_year = ?",
            (skey, fiscal_year),
        ).fetchone()
    if ft == "docx":
        struct = json.loads(row["data_json"]) if row else parse_form_file(meta)
        struct = apply_doc_date_to_structure(struct, doc_date=doc_date, fiscal_year=fiscal_year)
        content = export_structure_to_docx(template_path, struct)
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    elif ft == "xlsx":
        if row:
            content = export_structure_to_xlsx(template_path, json.loads(row["data_json"]))
        else:
            content = template_path.read_bytes()
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    else:
        content = template_path.read_bytes()
        media_type = "application/pdf"

    safe_name = meta["filename"]
    return Response(
        content=content,
        media_type=media_type,
        headers={"Content-Disposition": f'attachment; filename="{safe_name}"'},
    )


# ---------------------- Equipment Mobile Profile & QR / LAN APIs ----------------------
def _build_full_equipment_profile(conn, equip_ref: str) -> Optional[dict[str, Any]]:
    ref = (equip_ref or "").strip()
    if not ref:
        return None
    row = None
    if ref.isdigit():
        row = conn.execute(
            """
            SELECT tb.*, dt.ten_diem_tram, dt.dia_chi AS diem_tram_dia_chi
            FROM thiet_bi tb
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            WHERE tb.id = ?
            """,
            (int(ref),),
        ).fetchone()
    if not row:
        row = conn.execute(
            """
            SELECT tb.*, dt.ten_diem_tram, dt.dia_chi AS diem_tram_dia_chi
            FROM thiet_bi tb
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            WHERE tb.ma_tai_san = ?
            ORDER BY tb.fiscal_year DESC, tb.id DESC
            LIMIT 1
            """,
            (ref,),
        ).fetchone()
    if not row:
        return None

    item = _enrich_equipment_row(row)
    equip_id = int(item["id"])

    transfers = conn.execute(
        "SELECT * FROM lich_su_chuyen_tram WHERE thiet_bi_id = ? ORDER BY thoi_gian DESC, id DESC",
        (equip_id,),
    ).fetchall()
    maint_rows = conn.execute(
        "SELECT * FROM bao_tri WHERE thiet_bi_id = ? ORDER BY ngay_bao_tri DESC, id DESC",
        (equip_id,),
    ).fetchall()
    disposal_rows = conn.execute(
        "SELECT * FROM thanh_ly WHERE thiet_bi_id = ? ORDER BY id DESC",
        (equip_id,),
    ).fetchall()

    maint_list: list[dict[str, Any]] = []
    upcoming_schedules: list[dict[str, Any]] = []
    maint_docs: list[dict[str, Any]] = []

    for m in maint_rows:
        md = dict(m)
        try:
            m_files = json.loads(md.get("ho_so_dinh_kem_json") or "[]")
        except Exception:
            m_files = []
        md["ho_so_dinh_kem"] = m_files
        md["loai_cong_viec"] = md.get("loai_cong_viec") or "Bảo dưỡng / Sửa chữa"
        maint_list.append(md)

        if md.get("lich_bao_duong_tiep_theo"):
            upcoming_schedules.append({
                "ngay_du_kien": md["lich_bao_duong_tiep_theo"],
                "loai_cong_viec": md["loai_cong_viec"],
                "noi_dung": md.get("noi_dung_sua_chua", ""),
                "don_vi": md.get("don_vi_sua_chua", ""),
                "tu_ngay_thuc_hien": md.get("ngay_bao_tri", ""),
            })

        for f in m_files:
            maint_docs.append({
                "ten_file": f.get("ten_file", "Tài liệu"),
                "url": f.get("url", ""),
                "loai_tai_lieu": "Phiếu kiểm định / Hiệu chuẩn"
                if any(k in md["loai_cong_viec"].lower() for k in ("kiểm định", "hiệu chuẩn"))
                else "Hồ sơ bảo dưỡng / Sửa chữa",
                "mo_ta": f"{md['loai_cong_viec']} ngày {md.get('ngay_bao_tri', '')}",
                "ngay_tai": f.get("ngay_tai") or md.get("created_at", ""),
                "nguon": "bao_tri",
                "can_delete": False,
            })

    upcoming_schedules.sort(key=lambda x: x["ngay_du_kien"])

    disposal_list: list[dict[str, Any]] = []
    disposal_docs: list[dict[str, Any]] = []
    for d in disposal_rows:
        dd = dict(d)
        try:
            d_files = json.loads(dd.get("ho_so_dinh_kem_json") or "[]")
        except Exception:
            d_files = []
        dd["ho_so_dinh_kem"] = d_files
        disposal_list.append(dd)
        for f in d_files:
            disposal_docs.append({
                "ten_file": f.get("ten_file", "Hồ sơ thanh lý"),
                "url": f.get("url", ""),
                "loai_tai_lieu": "Hồ sơ thanh lý",
                "mo_ta": dd.get("so_quyet_dinh") or dd.get("ly_do_thanh_ly", ""),
                "ngay_tai": f.get("ngay_tai") or dd.get("created_at", ""),
                "nguon": "thanh_ly",
                "can_delete": False,
            })

    direct_docs: list[dict[str, Any]] = []
    for idx, f in enumerate(item.get("ho_so_dinh_kem") or []):
        direct_docs.append({
            "index": idx,
            "ten_file": f.get("ten_file", "Tài liệu"),
            "url": f.get("url", ""),
            "preview_url": f.get("url", ""),
            "download_url": f.get("url", ""),
            "loai_tai_lieu": f.get("loai_tai_lieu") or "Tài liệu thiết bị",
            "mo_ta": f.get("mo_ta", ""),
            "ngay_tai": f.get("ngay_tai", ""),
            "nguoi_tai": f.get("nguoi_tai", ""),
            "nguon": "thiet_bi",
            "can_delete": True,
        })

    synced_raw = get_synced_dossiers_for_equipment(conn, equip_id)
    synced_docs_vault: list[dict[str, Any]] = []
    for sd in synced_raw:
        synced_docs_vault.append({
            "ten_file": sd.get("doc_title") or sd.get("filename") or "Hồ sơ đồng bộ",
            "filename": sd.get("filename") or "",
            "url": sd.get("download_url") or sd.get("file_url") or "",
            "preview_url": sd.get("preview_url") or sd.get("file_url") or "",
            "download_url": sd.get("download_url") or sd.get("file_url") or "",
            "loai_tai_lieu": sd.get("doc_category") or "Hồ sơ đồng bộ",
            "doc_code": sd.get("doc_code") or "",
            "mo_ta": sd.get("match_reason") or ("Ghép thủ công" if sd.get("is_manual") else "Đồng bộ tự động"),
            "ngay_tai": sd.get("synced_at") or "",
            "nguon": "dong_bo",
            "source_type": sd.get("source_type", ""),
            "source_key": sd.get("source_key", ""),
            "can_delete": False,
        })

    reconcile_info = build_reconciliation_info(
        equip_id=equip_id,
        fiscal_year=int(item.get("fiscal_year") or 2026),
        direct_docs=direct_docs,
        synced_docs=synced_raw,
        maint_count=len(maint_list),
    )

    net_cfg = get_network_config(conn)
    item["lich_su_chuyen_tram"] = [dict(t) for t in transfers]
    item["lich_su_bao_tri"] = maint_list
    item["lich_sap_toi"] = upcoming_schedules
    item["ho_so_thanh_ly"] = disposal_list
    item["synced_dossiers"] = synced_raw
    item["reconcile_info"] = reconcile_info
    item["kho_tai_lieu"] = synced_docs_vault + direct_docs + maint_docs + disposal_docs
    item["profile_url"] = build_equipment_profile_url(net_cfg["base_url"], equip_id)
    item["qr_svg_url"] = f"/api/equipment/{equip_id}/qr.svg"
    return item


@app.get("/thiet-bi/{equip_ref}", response_class=HTMLResponse)
async def equipment_profile_page(equip_ref: str, request: Request):
    token = request.cookies.get("ttbyt_session")
    user = verify_session_token(token)
    with db_session() as conn:
        profile = _build_full_equipment_profile(conn, equip_ref)
        net_cfg = get_network_config(conn)
    if not profile:
        return templates.TemplateResponse(
            request,
            "equipment_profile.html",
            {
                "not_found": True,
                "equip_ref": equip_ref,
                "governing_body": GOVERNING_BODY,
                "org_name": ORGANIZATION_NAME,
                "person_in_charge": PERSON_IN_CHARGE,
                "app_title": APP_TITLE,
                "user": user,
                "can_edit": bool(user and user.get("role") in ("admin", "manager")),
                "valid_statuses": VALID_STATUSES,
                "network_config": net_cfg,
                "eq": None,
            },
            status_code=404,
        )
    return templates.TemplateResponse(
        request,
        "equipment_profile.html",
        {
            "not_found": False,
            "equip_ref": equip_ref,
            "governing_body": GOVERNING_BODY,
            "org_name": ORGANIZATION_NAME,
            "person_in_charge": PERSON_IN_CHARGE,
            "app_title": APP_TITLE,
            "user": user,
            "can_edit": bool(user and user.get("role") in ("admin", "manager")),
            "valid_statuses": VALID_STATUSES,
            "network_config": net_cfg,
            "eq": profile,
        },
    )


@app.get("/api/public/equipment/{equip_ref}")
async def api_public_equipment_profile(equip_ref: str):
    with db_session() as conn:
        profile = _build_full_equipment_profile(conn, equip_ref)
    if not profile:
        raise HTTPException(status_code=404, detail="Không tìm thấy hồ sơ thiết bị.")
    return profile


@app.get("/api/system/network-config")
async def api_get_network_config(user: dict = Depends(get_current_user)):
    with db_session() as conn:
        cfg = get_network_config(conn)
    cfg["label_presets"] = LABEL_PRESETS
    return cfg


@app.put("/api/system/network-config")
async def api_save_network_config(
    payload: NetworkConfigRequest,
    user: dict = Depends(require_roles("admin", "manager")),
):
    try:
        with db_session() as conn:
            cfg = save_network_config(conn, payload.lan_ip, payload.lan_port, payload.lan_scheme)
            log_audit(
                conn,
                "CẤU HÌNH MẠNG LAN QR",
                "system_settings",
                "lan_config",
                f"Cập nhật địa chỉ máy chủ LAN cho QR: {cfg['base_url']}",
                user["usr"],
            )
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    cfg["label_presets"] = LABEL_PRESETS
    return {"ok": True, **cfg}


@app.get("/api/equipment/{equip_id}/qr.svg")
async def api_equipment_qr_svg(equip_id: int, size: int = Query(default=180, ge=80, le=512)):
    with db_session() as conn:
        eq = conn.execute("SELECT id FROM thiet_bi WHERE id = ?", (equip_id,)).fetchone()
        if not eq:
            raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị.")
        cfg = get_network_config(conn)
    profile_url = build_equipment_profile_url(cfg["base_url"], equip_id)
    svg = generate_qr_svg(profile_url, size=size)
    return Response(
        content=svg,
        media_type="image/svg+xml",
        headers={"Cache-Control": "no-store"},
    )


@app.post("/api/qr/batch-generate")
async def api_batch_generate_qr(
    payload: BatchQrRequest,
    user: dict = Depends(get_current_user),
):
    with db_session() as conn:
        cfg = get_network_config(conn)
        where: list[str] = []
        params: list[Any] = []
        if payload.equipment_ids:
            placeholders = ",".join("?" for _ in payload.equipment_ids)
            where.append(f"tb.id IN ({placeholders})")
            params.extend(payload.equipment_ids)
        else:
            where.append("tb.fiscal_year = ?")
            params.append(payload.fiscal_year)
            if payload.diem_tram_id is not None:
                where.append("tb.diem_tram_id = ?")
                params.append(payload.diem_tram_id)
            if payload.tinh_trang:
                where.append("tb.tinh_trang = ?")
                params.append(payload.tinh_trang)
            if payload.nhom_thiet_bi:
                where.append("tb.nhom_thiet_bi = ?")
                params.append(payload.nhom_thiet_bi)
            if payload.q and payload.q.strip():
                like = f"%{payload.q.strip()}%"
                where.append(
                    "(tb.ma_tai_san LIKE ? OR tb.ten_thiet_bi LIKE ? OR tb.model LIKE ? OR tb.so_serial LIKE ?)"
                )
                params.extend([like] * 4)

        where_sql = ("WHERE " + " AND ".join(where)) if where else ""
        rows = conn.execute(
            f"""
            SELECT tb.*, dt.ten_diem_tram
            FROM thiet_bi tb
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            {where_sql}
            ORDER BY tb.id DESC
            """,
            params,
        ).fetchall()

        ts = now_iso()
        ids = [int(r["id"]) for r in rows]
        if ids and user.get("role") in ("admin", "manager"):
            placeholders = ",".join("?" for _ in ids)
            conn.execute(
                f"UPDATE thiet_bi SET qr_generated_at = ? WHERE id IN ({placeholders})",
                [ts] + ids,
            )
            log_audit(
                conn,
                "TẠO MÃ QR HÀNG LOẠT",
                "thiet_bi",
                f"batch:{len(ids)}",
                f"Tạo mã QR hàng loạt cho {len(ids)} thiết bị theo địa chỉ LAN {cfg['base_url']}",
                user["usr"],
            )

        rec_map = get_equipment_reconciliation_map(conn, ids)
        items = []
        for r in rows:
            eq = _enrich_equipment_row(r)
            profile_url = build_equipment_profile_url(cfg["base_url"], int(eq["id"]))
            items.append({
                "id": eq["id"],
                "ma_tai_san": eq["ma_tai_san"],
                "ten_thiet_bi": eq["ten_thiet_bi"],
                "model": eq.get("model", ""),
                "so_serial": eq.get("so_serial", ""),
                "ten_diem_tram": eq.get("ten_diem_tram", ""),
                "vi_tri_su_dung": eq.get("vi_tri_su_dung", ""),
                "tinh_trang": eq.get("tinh_trang", ""),
                "qr_generated_at": ts if ids else eq.get("qr_generated_at", ""),
                "reconcile_info": rec_map.get(int(eq["id"]), {}),
                "profile_url": profile_url,
                "qr_svg_url": f"/api/equipment/{eq['id']}/qr.svg?t={int(uuid.uuid4().int % 1000000)}",
            })

    return {
        "ok": True,
        "count": len(items),
        "network_config": cfg,
        "items": items,
    }


@app.post("/api/qr/labels/pdf")
async def api_export_qr_labels_pdf(
    payload: QrLabelsPdfRequest,
    user: dict = Depends(get_current_user),
):
    if not payload.equipment_ids:
        raise HTTPException(status_code=400, detail="Vui lòng chọn ít nhất 1 thiết bị để xuất tem nhãn QR.")

    with db_session() as conn:
        cfg = get_network_config(conn)
        placeholders = ",".join("?" for _ in payload.equipment_ids)
        rows = conn.execute(
            f"""
            SELECT tb.*, dt.ten_diem_tram
            FROM thiet_bi tb
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            WHERE tb.id IN ({placeholders})
            """,
            payload.equipment_ids,
        ).fetchall()
        rec_map = get_equipment_reconciliation_map(conn, [int(r["id"]) for r in rows])
        row_map = {}
        for r in rows:
            d = dict(r)
            d["reconcile_info"] = rec_map.get(int(d["id"]), {})
            row_map[int(d["id"])] = d
        ordered_items = [row_map[eid] for eid in payload.equipment_ids if eid in row_map]

    if not ordered_items:
        raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị hợp lệ để xuất tem.")

    pdf_bytes = generate_qr_labels_pdf(
        ordered_items,
        base_url=cfg["base_url"],
        preset=payload.preset,
        custom_width_mm=payload.custom_width_mm,
        custom_height_mm=payload.custom_height_mm,
        custom_cols=payload.custom_cols,
    )
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": 'attachment; filename="tem_nhan_qr_doi_soat_ttbyt.pdf"'},
    )


@app.post("/api/qr/sync-dossiers")
async def api_sync_dossiers_to_qr(
    payload: SyncDossiersRequest,
    user: dict = Depends(require_roles("admin", "manager")),
):
    with db_session() as conn:
        result = sync_dossiers_to_equipment(
            conn,
            fiscal_year=payload.fiscal_year,
            diem_tram_id=payload.diem_tram_id,
            equipment_ids=payload.equipment_ids,
            actor=user["usr"],
        )
        log_audit(
            conn,
            "ĐỒNG BỘ HỒ SƠ VÀO QR & TEM ĐỐI SOÁT",
            "thiet_bi_ho_so_dong_bo",
            f"fy:{payload.fiscal_year}",
            f"Phân hệ & đồng bộ hồ sơ TC14/TC16 cho {result['equipment_count']} thiết bị: khớp {result['matched_equipment']} máy với {result['total_links']} hồ sơ (TC14: {result.get('tc14_links', 0)}, TC16: {result.get('tc16_links', 0)}).",
            user["usr"],
        )
    return {"ok": True, **result}


@app.get("/api/equipment/{equip_id}/synced-dossiers")
async def api_get_equipment_synced_dossiers(
    equip_id: int,
    user: dict = Depends(get_current_user),
):
    with db_session() as conn:
        eq = conn.execute(
            """
            SELECT tb.*, dt.ten_diem_tram
            FROM thiet_bi tb
            JOIN diem_tram dt ON dt.id = tb.diem_tram_id
            WHERE tb.id = ?
            """,
            (equip_id,),
        ).fetchone()
        if not eq:
            raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị.")
        synced = get_synced_dossiers_for_equipment(conn, equip_id)
        catalog = list_all_syncable_dossiers(conn, fiscal_year=int(eq["fiscal_year"] or 2026))
        rec_map = get_equipment_reconciliation_map(conn, [equip_id])
    return {
        "equipment": {
            "id": eq["id"],
            "ma_tai_san": eq["ma_tai_san"],
            "ten_thiet_bi": eq["ten_thiet_bi"],
            "model": eq["model"],
            "so_serial": eq["so_serial"],
            "ten_diem_tram": eq["ten_diem_tram"],
            "vi_tri_su_dung": eq["vi_tri_su_dung"],
        },
        "reconcile_info": rec_map.get(equip_id, {}),
        "synced": synced,
        "catalog": catalog,
    }


@app.put("/api/equipment/{equip_id}/synced-dossiers")
async def api_update_equipment_synced_dossiers(
    equip_id: int,
    payload: UpdateEquipmentSyncedDossiersRequest,
    user: dict = Depends(require_roles("admin", "manager")),
):
    with db_session() as conn:
        eq = conn.execute("SELECT * FROM thiet_bi WHERE id = ?", (equip_id,)).fetchone()
        if not eq:
            raise HTTPException(status_code=404, detail="Không tìm thấy thiết bị.")

        catalog = list_all_syncable_dossiers(conn, fiscal_year=int(eq["fiscal_year"] or 2026))
        cat_map = {(c["source_type"], c["source_key"]): c for c in catalog}
        desired = {(lk.source_type, lk.source_key) for lk in payload.links if (lk.source_type, lk.source_key) in cat_map}

        existing = conn.execute(
            "SELECT * FROM thiet_bi_ho_so_dong_bo WHERE thiet_bi_id = ?",
            (equip_id,),
        ).fetchall()
        existing_map = {(r["source_type"], r["source_key"]): dict(r) for r in existing}
        ts = now_iso()

        # Mark previously auto-linked items that were unchecked as excluded; delete manual ones that were unchecked
        for key, row in existing_map.items():
            if key not in desired:
                if row["is_manual"]:
                    conn.execute(
                        "DELETE FROM thiet_bi_ho_so_dong_bo WHERE id = ?",
                        (row["id"],),
                    )
                else:
                    conn.execute(
                        "UPDATE thiet_bi_ho_so_dong_bo SET is_excluded = 1, synced_by = ?, synced_at = ? WHERE id = ?",
                        (user["usr"], ts, row["id"]),
                    )

        # Upsert all desired links
        for key in desired:
            c = cat_map[key]
            if key in existing_map:
                conn.execute(
                    "UPDATE thiet_bi_ho_so_dong_bo SET is_excluded = 0, is_manual = 1, synced_by = ?, synced_at = ? WHERE id = ?",
                    (user["usr"], ts, existing_map[key]["id"]),
                )
            else:
                conn.execute(
                    """
                    INSERT INTO thiet_bi_ho_so_dong_bo (
                        thiet_bi_id, source_type, source_key, doc_category, doc_code,
                        doc_title, filename, file_url, match_score, match_reason,
                        is_manual, is_excluded, synced_by, synced_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1.0, 'Ghép thủ công đúng thiết bị', 1, 0, ?, ?)
                    """,
                    (
                        equip_id,
                        c["source_type"],
                        c["source_key"],
                        c["doc_category"],
                        c["doc_code"],
                        c["doc_title"],
                        c["filename"],
                        c["file_url"],
                        user["usr"],
                        ts,
                    ),
                )

        conn.execute("UPDATE thiet_bi SET qr_generated_at = ? WHERE id = ?", (ts, equip_id))
        log_audit(
            conn,
            "CẬP NHẬT GHÉP HỒ SƠ QR",
            "thiet_bi_ho_so_dong_bo",
            str(equip_id),
            f"Cập nhật {len(desired)} hồ sơ đồng bộ cho thiết bị {eq['ma_tai_san']} - {eq['ten_thiet_bi']}",
            user["usr"],
        )
        rec_map = get_equipment_reconciliation_map(conn, [equip_id])
        synced = get_synced_dossiers_for_equipment(conn, equip_id)

    return {"ok": True, "reconcile_info": rec_map.get(equip_id, {}), "synced": synced}


@app.get("/api/public/tieuchi-forms/{form_id}/preview")
async def api_public_tieuchi_form_preview(
    form_id: str,
    fiscal_year: int = Query(default=2026),
    equip_id: Optional[int] = Query(default=None),
):
    meta = get_form_meta(form_id)
    if not meta:
        raise HTTPException(status_code=404, detail="Không tìm thấy hồ sơ biểu mẫu.")
    ft = meta.get("file_type", "docx")
    template_path = Path(meta["template_path"])
    if ft == "pdf":
        return Response(
            content=template_path.read_bytes(),
            media_type="application/pdf",
            headers={"Content-Disposition": f'inline; filename="{meta["filename"]}"'},
        )
    with db_session() as conn:
        html_str = render_tieuchi_form_preview_html(form_id, conn, fiscal_year=fiscal_year, equip_id=equip_id)
    if not html_str:
        raise HTTPException(status_code=404, detail="Không thể hiển thị xem trước tài liệu này.")
    return HTMLResponse(content=html_str)


@app.get("/api/public/tieuchi-forms/{form_id}/download")
async def api_public_tieuchi_form_download(form_id: str, fiscal_year: int = Query(default=2026)):
    meta = get_form_meta(form_id)
    if not meta:
        raise HTTPException(status_code=404, detail="Không tìm thấy hồ sơ biểu mẫu.")
    template_path = Path(meta["template_path"])
    ft = meta.get("file_type", "docx")
    skey = _tieuchi_storage_key(form_id, fiscal_year)
    with db_session() as conn:
        row = conn.execute(
            "SELECT data_json FROM tieuchi_forms WHERE form_id = ? AND fiscal_year = ?",
            (skey, fiscal_year),
        ).fetchone()
    if ft == "docx":
        struct = json.loads(row["data_json"]) if row else parse_form_file(meta)
        content = export_structure_to_docx(template_path, struct)
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    elif ft == "xlsx":
        content = export_structure_to_xlsx(template_path, json.loads(row["data_json"])) if row else template_path.read_bytes()
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    else:
        content = template_path.read_bytes()
        media_type = "application/pdf"
    return Response(
        content=content,
        media_type=media_type,
        headers={"Content-Disposition": f'attachment; filename="{meta["filename"]}"'},
    )
