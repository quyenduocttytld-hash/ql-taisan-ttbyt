from app.circular22 import (
    CIRCULAR22_GROUPS,
    CIRCULAR22_ITEMS,
    build_circular22_summary,
    export_circular22_excel,
)
from app.database import db_session, init_db, now_iso


def test_circular22_catalog_integrity():
    assert len(CIRCULAR22_GROUPS) == 10
    assert len(CIRCULAR22_ITEMS) == 155
    assert [it["stt"] for it in CIRCULAR22_ITEMS] == list(range(1, 156))


def test_circular22_summary_mapping_and_export(tmp_path):
    db_path = tmp_path / "test_c22.db"
    init_db(db_path)
    ts = now_iso()

    with db_session(db_path) as conn:
        conn.execute(
            """
            INSERT INTO thiet_bi (
                ma_tai_san, ten_thiet_bi, nhom_thiet_bi, diem_tram_id,
                so_luong, don_gia, thanh_tien, tinh_trang, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, 'Đang sử dụng tốt', ?, ?)
            """,
            ("TT22-001", "Máy điện tim 3 kênh", "Thiết bị chẩn đoán hình ảnh", 1, 2, 15000000, 30000000, ts, ts),
        )
        eq_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]

        summary = build_circular22_summary(conn)
        assert summary["kpi"]["total_types"] == 155
        assert summary["kpi"]["matched_types"] >= 1
        item89 = next(x for x in summary["items"] if x["stt"] == 89)
        assert item89["da_co"] is True
        assert any(e["id"] == eq_id for e in item89["matched_equipment"])

        # Manual override on STT 1
        conn.execute(
            """
            INSERT INTO thong_tu_22_doi_chieu (
                tt_stt, trang_thai_danh_gia, thiet_bi_ids_json, so_luong_ngoai, ghi_chu, updated_by, updated_at
            ) VALUES (?, 'da_co', ?, 1, 'Đã kiểm tra thực tế tại trạm', 'admin', ?)
            """,
            (1, f"[{eq_id}]", ts),
        )
        summary2 = build_circular22_summary(conn)
        item1 = next(x for x in summary2["items"] if x["stt"] == 1)
        assert item1["da_co"] is True
        assert item1["trang_thai_danh_gia"] == "da_co"
        assert item1["ghi_chu"] == "Đã kiểm tra thực tế tại trạm"

        xls_bytes = export_circular22_excel(summary2)
        assert len(xls_bytes) > 5000


def test_circular22_routes_registered():
    from app.main import app

    paths = {r.path for r in app.routes}
    assert "/api/circular22/summary" in paths
    assert "/api/circular22/items/{stt}" in paths
    assert "/api/circular22/export" in paths
