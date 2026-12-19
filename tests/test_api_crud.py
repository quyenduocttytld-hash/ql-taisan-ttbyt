def test_stations_and_3_station_aggregation(admin_client):
    # Kiểm tra 3 điểm trạm mặc định & đổi tên điểm trạm 1
    st_res = admin_client.get("/api/stations")
    assert st_res.status_code == 200
    stations = st_res.json()["items"]
    assert len(stations) == 3

    upd = admin_client.put(
        f"/api/stations/{stations[0]['id']}",
        json={"ten_diem_tram": "Điểm trạm 1 - Trung tâm Langbiang", "dia_chi": "Đà Lạt", "ghi_chu": "Chính"},
    )
    assert upd.status_code == 200

    # Thêm thiết bị vào cả 3 điểm trạm
    items = [
        {"ma_tai_san": "TS-001", "ten_thiet_bi": "Máy siêu âm màu", "nhom_thiet_bi": "Thiết bị chẩn đoán hình ảnh", "so_luong": 1, "don_gia": 120_000_000, "diem_tram_id": 1, "tinh_trang": "Đang sử dụng tốt", "so_chung_tu": "HD-001", "nguoi_phu_trach": "BS. Lan"},
        {"ma_tai_san": "TS-002", "ten_thiet_bi": "Máy đo huyết áp điện tử", "nhom_thiet_bi": "Thiết bị khám chữa bệnh thông thường", "so_luong": 5, "don_gia": 1_500_000, "diem_tram_id": 2, "tinh_trang": "Đang sử dụng nhưng cần sửa chữa"},
        {"ma_tai_san": "TS-003", "ten_thiet_bi": "Tủ lạnh bảo quản vắc xin", "nhom_thiet_bi": "Thiết bị tiêm chủng - dây chuyền lạnh", "so_luong": 2, "don_gia": 25_000_000, "diem_tram_id": 3, "tinh_trang": "Hư hỏng"},
    ]
    for it in items:
        r = admin_client.post("/api/equipment", json=it)
        assert r.status_code == 200

    # Không cho phép trùng mã tài sản
    dup = admin_client.post("/api/equipment", json=items[0])
    assert dup.status_code == 400

    # Không cho phép tự ý xóa thiết bị đã xác nhận
    eq_list = admin_client.get("/api/equipment").json()["items"]
    del_res = admin_client.delete(f"/api/equipment/{eq_list[0]['id']}")
    assert del_res.status_code == 400

    # Kiểm tra tổng hợp toàn trạm (120M + 7.5M + 50M = 177.5M; tổng SL = 8)
    dash_all = admin_client.get("/api/dashboard").json()
    tq = dash_all["tong_quan"]
    assert tq["so_dau_muc"] == 3
    assert tq["tong_so_luong"] == 8.0
    assert tq["tong_nguyen_gia"] == 177_500_000.0
    assert tq["so_con_su_dung"] == 6.0  # 1 + 5
    assert tq["so_hu_hong"] == 2.0
    assert tq["tong_gia_tri_con_lai"] is None  # Không tự tính khi chưa có căn cứ

    # Kiểm tra xem riêng điểm trạm 2
    dash_st2 = admin_client.get("/api/dashboard?diem_tram_id=2").json()
    assert dash_st2["tong_quan"]["tong_so_luong"] == 5.0
    assert dash_st2["tong_quan"]["tong_nguyen_gia"] == 7_500_000.0


def test_transfer_maintenance_disposal_and_rbac(admin_client, test_app):
    from fastapi.testclient import TestClient

    # Tạo thiết bị tại điểm trạm 1
    r = admin_client.post(
        "/api/equipment",
        json={"ma_tai_san": "TS-TR-01", "ten_thiet_bi": "Máy điện tim", "so_luong": 1, "don_gia": 30_000_000, "diem_tram_id": 1, "nam_su_dung": 2020},
    )
    eq_id = r.json()["id"]

    # Chuyển từ Điểm trạm 1 -> Điểm trạm 3 có lưu lịch sử
    tr = admin_client.post(
        f"/api/equipment/{eq_id}/transfer",
        json={"den_diem_tram_id": 3, "vi_tri_moi": "Phòng khám 3", "nguoi_phu_trach_moi": "Y sĩ Minh", "ly_do": "Tăng cường khám"},
    )
    assert tr.status_code == 200
    detail = admin_client.get(f"/api/equipment/{eq_id}").json()
    assert detail["diem_tram_id"] == 3
    assert len(detail["lich_su_chuyen_tram"]) == 1

    # Bảo trì
    mt = admin_client.post(
        "/api/maintenance",
        data={
            "thiet_bi_id": str(eq_id),
            "ngay_bao_tri": "2026-12-01",
            "noi_dung_sua_chua": "Thay dây điện cực",
            "chi_phi": "1200000",
            "don_vi_sua_chua": "Công ty Y tế Lâm Đồng",
            "nguoi_thuc_hien": "KTV Hùng",
            "lich_bao_duong_tiep_theo": "2026-12-20",
            "trang_thai_sau_bao_tri": "Đang sử dụng tốt",
        },
    )
    assert mt.status_code == 200
    assert len(admin_client.get("/api/maintenance").json()["items"]) == 1

    # Thanh lý: đề xuất -> chờ thanh lý -> admin duyệt -> đã thanh lý
    dp = admin_client.post(
        "/api/disposal",
        data={
            "thiet_bi_id": str(eq_id),
            "ly_do_thanh_ly": "Hỏng bo mạch chính không thể sửa",
            "tinh_trang_thuc_te": "Không lên nguồn",
            "de_xuat_thanh_ly": "Thanh lý theo quy định",
            "ngay_lap_de_xuat": "2026-12-02",
        },
    )
    assert dp.status_code == 200
    dp_id = dp.json()["id"]
    assert dp.json()["trang_thai_ho_so"] == "Chờ thanh lý"

    ap = admin_client.put(
        f"/api/disposal/{dp_id}/approve",
        json={"so_quyet_dinh": "QD-99/2026", "ngay_phe_duyet": "2026-12-04", "ngay_thanh_ly": "2026-12-05"},
    )
    assert ap.status_code == 200
    eq_after = admin_client.get(f"/api/equipment/{eq_id}").json()
    assert eq_after["tinh_trang"] == "Đã thanh lý"

    # Kiểm tra RBAC: tạo tài khoản viewer và xác nhận không được thêm thiết bị
    u_res = admin_client.post(
        "/api/users",
        json={"username": "viewer1", "password": "Password123", "full_name": "Nhân viên trạm 1", "role": "viewer"},
    )
    assert u_res.status_code == 200

    viewer_client = TestClient(test_app)
    assert viewer_client.post("/api/auth/login", json={"username": "viewer1", "password": "Password123"}).status_code == 200
    forbidden = viewer_client.post(
        "/api/equipment",
        json={"ma_tai_san": "TS-FORB", "ten_thiet_bi": "Test", "diem_tram_id": 1},
    )
    assert forbidden.status_code == 403
