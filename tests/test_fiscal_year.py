def test_fiscal_year_close_rollover_lock_and_unlock(admin_client):
    # 1. Create active equipment with depreciation & disposed equipment in 2026
    r1 = admin_client.post(
        "/api/equipment",
        json={
            "ma_tai_san": "TB-2026-01",
            "ten_thiet_bi": "Máy siêu âm 2026",
            "diem_tram_id": 1,
            "so_luong": 1,
            "don_gia": 100_000_000,
            "nam_su_dung": 2024,
            "co_du_lieu_khau_hao": True,
            "ty_le_hao_mon": 10,
            "tinh_trang": "Đang sử dụng tốt",
            "fiscal_year": 2026,
        },
    )
    assert r1.status_code == 200, r1.text
    eq1_id = r1.json()["id"]

    r2 = admin_client.post(
        "/api/equipment",
        json={
            "ma_tai_san": "TB-2026-02",
            "ten_thiet_bi": "Máy cũ đã thanh lý",
            "diem_tram_id": 1,
            "so_luong": 1,
            "don_gia": 20_000_000,
            "tinh_trang": "Đã thanh lý",
            "fiscal_year": 2026,
        },
    )
    assert r2.status_code == 200, r2.text

    # 2. Verify 2026 has 2 items, 2027 has 0 items
    eq_2026 = admin_client.get("/api/equipment?fiscal_year=2026").json()["items"]
    eq_2027_before = admin_client.get("/api/equipment?fiscal_year=2027").json()["items"]
    assert len(eq_2026) == 2
    assert len(eq_2027_before) == 0

    # 3. Close 2026 and rollover to 2027
    close_res = admin_client.post(
        "/api/fiscal-years/close-and-rollover",
        json={"from_year": 2026, "to_year": 2027, "note": "Chốt sổ cuối năm 2026"},
    )
    assert close_res.status_code == 200, close_res.text
    close_data = close_res.json()
    assert close_data["carried_count"] == 1
    assert close_data["skipped_count"] == 0

    # 4. Verify 2027 has only the active equipment with remaining value after 2026 depreciation (2026 - 2024 = 2 years -> 80M)
    eq_2027 = admin_client.get("/api/equipment?fiscal_year=2027").json()["items"]
    assert len(eq_2027) == 1
    carried = eq_2027[0]
    assert carried["ma_tai_san"] == "TB-2026-01"
    assert carried["gia_tri_con_lai_nhap"] == 80_000_000
    assert "[Số dư đầu kỳ 2027 - Kết chuyển từ 2026]" in carried["ghi_chu"]

    # 5. Verify 2026 is locked (mutations rejected with 423 Locked)
    locked_create = admin_client.post(
        "/api/equipment",
        json={
            "ma_tai_san": "TB-2026-NEW",
            "ten_thiet_bi": "Không được thêm",
            "diem_tram_id": 1,
            "fiscal_year": 2026,
        },
    )
    assert locked_create.status_code == 423

    locked_delete = admin_client.delete(f"/api/equipment/{eq1_id}")
    assert locked_delete.status_code == 423

    # 6. Verify 2027 is open and accepts new equipment
    r_2027_new = admin_client.post(
        "/api/equipment",
        json={
            "ma_tai_san": "TB-2027-01",
            "ten_thiet_bi": "Máy mới năm 2027",
            "diem_tram_id": 2,
            "ngay_tiep_nhan": "2027-01-15",
            "fiscal_year": 2027,
        },
    )
    assert r_2027_new.status_code == 200

    # 7. Admin unlocks 2026 -> mutations work again
    unlock_res = admin_client.post("/api/fiscal-years/2026/unlock")
    assert unlock_res.status_code == 200
    assert unlock_res.json()["status"] == "open"

    after_unlock = admin_client.post(
        "/api/equipment",
        json={
            "ma_tai_san": "TB-2026-UNLOCKED",
            "ten_thiet_bi": "Đã mở khóa 2026",
            "diem_tram_id": 1,
            "fiscal_year": 2026,
        },
    )
    assert after_unlock.status_code == 200


def test_voucher_and_report_place_date_sync(admin_client):
    # Preview voucher with explicit ngay_lap=2027-03-08
    res = admin_client.get(
        "/api/vouchers/preview?voucher_type=phieu_nhap_kho&ngay_lap=2027-03-08&fiscal_year=2027"
    )
    assert res.status_code == 200, res.text
    data = res.json()
    assert data["place_date"] == "Lang Biang – Đà Lạt, ngày 08 tháng 03 năm 2027"
    assert data["fiscal_year"] == 2027

    # Export Word & PDF & Excel with ngay_lap
    for fmt in ("docx", "pdf", "xlsx"):
        exp = admin_client.get(
            f"/api/vouchers/export?voucher_type=phieu_nhap_kho&fmt={fmt}&ngay_lap=2027-03-08&fiscal_year=2027"
        )
        assert exp.status_code == 200, f"Export {fmt} failed: {exp.text}"
        assert len(exp.content) > 100
