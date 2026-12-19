from app.calculations import compute_remaining_value, compute_thanh_tien


def test_thanh_tien_calculation():
    assert compute_thanh_tien(3, 15_000_000) == 45_000_000.0
    assert compute_thanh_tien(2.5, 1_200_000) == 3_000_000.0
    assert compute_thanh_tien(0, 500_000) == 0.0


def test_remaining_value_not_auto_calculated_without_basis():
    item = {
        "thanh_tien": 20_000_000,
        "co_du_lieu_khau_hao": 0,
        "ty_le_hao_mon": None,
        "gia_tri_con_lai_nhap": None,
        "nam_su_dung": 2022,
    }
    res = compute_remaining_value(item, reference_year=2026)
    assert res["co_du_lieu_khau_hao"] is False
    assert res["gia_tri_con_lai"] is None
    assert "Chưa có dữ liệu" in res["can_cu"]


def test_remaining_value_with_rate_and_explicit():
    item_rate = {
        "thanh_tien": 100_000_000,
        "co_du_lieu_khau_hao": 1,
        "ty_le_hao_mon": 10.0,
        "gia_tri_con_lai_nhap": None,
        "nam_su_dung": 2023,
    }
    res_rate = compute_remaining_value(item_rate, reference_year=2026)
    assert res_rate["co_du_lieu_khau_hao"] is True
    assert res_rate["gia_tri_con_lai"] == 70_000_000.0

    item_explicit = {
        "thanh_tien": 50_000_000,
        "co_du_lieu_khau_hao": 1,
        "gia_tri_con_lai_nhap": 32_500_000,
    }
    res_exp = compute_remaining_value(item_explicit, reference_year=2026)
    assert res_exp["gia_tri_con_lai"] == 32_500_000.0
