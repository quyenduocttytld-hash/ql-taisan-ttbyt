import io
import docx
from fastapi.testclient import TestClient

from app.main import app
from app.security import create_session_token


def _login_admin(client: TestClient):
    token = create_session_token(1, "admin", "admin", "Quản trị viên")
    client.cookies.set("ttbyt_session", token)


def test_fiscal_year_close_rollover_lock_and_date_sync():
    with TestClient(app) as client:
        _login_admin(client)

        # 1. Create an active equipment in 2026 with depreciation info
        st_id = client.get("/api/stations").json()["items"][0]["id"]
        c1 = client.post(
            "/api/equipment",
            json={
                "ma_tai_san": "FY-2026-ACT-01",
                "ten_thiet_bi": "Máy siêu âm 2026",
                "so_luong": 1,
                "don_gia": 100000000,
                "nam_su_dung": 2024,
                "diem_tram_id": st_id,
                "tinh_trang": "Đang sử dụng tốt",
                "co_du_lieu_khau_hao": True,
                "ty_le_hao_mon": 10,
                "fiscal_year": 2026,
            },
        )
        assert c1.status_code == 200
        eq_id = c1.json()["id"]

        # Create a disposed equipment in 2026 (should NOT roll over to 2027)
        c2 = client.post(
            "/api/equipment",
            json={
                "ma_tai_san": "FY-2026-DISP-01",
                "ten_thiet_bi": "Máy cũ đã thanh lý",
                "so_luong": 1,
                "don_gia": 5000000,
                "diem_tram_id": st_id,
                "tinh_trang": "Đã thanh lý",
                "fiscal_year": 2026,
            },
        )
        assert c2.status_code == 200

        # 2. Close 2026 & rollover to 2027
        roll = client.post("/api/fiscal-years/close-and-rollover", json={"from_year": 2026, "to_year": 2027})
        assert roll.status_code == 200
        assert roll.json()["ok"] is True
        assert roll.json()["carried_count"] >= 1

        # 3. Verify 2026 is locked against edits/creates (HTTP 423)
        blocked_create = client.post(
            "/api/equipment",
            json={
                "ma_tai_san": "FY-2026-BLOCKED",
                "ten_thiet_bi": "Không được thêm",
                "so_luong": 1,
                "don_gia": 1000,
                "diem_tram_id": st_id,
                "fiscal_year": 2026,
            },
        )
        assert blocked_create.status_code == 423

        blocked_edit = client.put(
            f"/api/equipment/{eq_id}",
            json={
                "ma_tai_san": "FY-2026-ACT-01",
                "ten_thiet_bi": "Sửa khi đã khóa",
                "so_luong": 1,
                "don_gia": 100000000,
                "diem_tram_id": st_id,
                "fiscal_year": 2026,
            },
        )
        assert blocked_edit.status_code == 423

        # 4. Verify 2027 has active equipment carried over (with opening balance) and NOT disposed one
        eq_2027 = client.get("/api/equipment?fiscal_year=2027").json()["items"]
        codes_2027 = {it["ma_tai_san"] for it in eq_2027}
        assert "FY-2026-ACT-01" in codes_2027
        assert "FY-2026-DISP-01" not in codes_2027
        carried = next(it for it in eq_2027 if it["ma_tai_san"] == "FY-2026-ACT-01")
        assert carried["gia_tri_con_lai_nhap"] is not None
        assert "Số dư đầu kỳ 2027" in carried["ghi_chu"]

        # 5. Verify 2027 TieuChi forms are clean & separated from 2026, and doc_date syncs on export
        tc16_2027 = client.get("/api/tieuchi/tc16/forms?fiscal_year=2027").json()
        assert tc16_2027["fiscal_year"] == 2027
        assert all(not it["has_saved"] for it in tc16_2027["items"])
        first_id = tc16_2027["items"][0]["form_id"]
        exp = client.get(f"/api/tieuchi/forms/{first_id}/export-docx?fiscal_year=2027&doc_date=2027-03-15")
        assert exp.status_code == 200
        doc = docx.Document(io.BytesIO(exp.content))
        assert "Lang Biang – Đà Lạt, ngày 15 tháng 03 năm 2027" in doc.tables[0].rows[0].cells[1].text

        # 6. Verify voucher & report place_date sync
        vc = client.get("/api/vouchers/preview?voucher_type=phieu_nhap_kho&fiscal_year=2027&ngay_lap=2027-04-20").json()
        assert vc["place_date"] == "Lang Biang – Đà Lạt, ngày 20 tháng 04 năm 2027"

        rp = client.get("/api/reports/preview?report_type=toan_tram&fiscal_year=2027&doc_date=2027-05-10").json()
        assert rp["place_date"] == "Lang Biang – Đà Lạt, ngày 10 tháng 05 năm 2027"

        # 7. Admin unlock 2026 works
        unlk = client.post("/api/fiscal-years/2026/unlock")
        assert unlk.status_code == 200
        assert unlk.json()["status"] == "open"
