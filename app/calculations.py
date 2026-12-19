from datetime import datetime
import sqlite3
from typing import Any, Optional

from app.config import IN_USE_STATUSES, VALID_STATUSES


def compute_thanh_tien(so_luong: float, don_gia: float) -> float:
    qty = max(0.0, float(so_luong or 0))
    price = max(0.0, float(don_gia or 0))
    return round(qty * price, 2)


def compute_remaining_value(item: dict[str, Any], reference_year: Optional[int] = None) -> dict[str, Any]:
    """
    Chỉ tính giá trị còn lại khi có căn cứ khấu hao/hao mòn thực tế.
    Không tự tính giá trị còn lại khi chưa có căn cứ.
    """
    nguyen_gia = float(item.get("thanh_tien") or 0)
    has_dep = bool(item.get("co_du_lieu_khau_hao"))
    explicit_val = item.get("gia_tri_con_lai_nhap")
    rate = item.get("ty_le_hao_mon")
    nam_su_dung = item.get("nam_su_dung")

    if not has_dep:
        return {
            "co_du_lieu_khau_hao": False,
            "gia_tri_con_lai": None,
            "gia_tri_hao_mon_luy_ke": None,
            "can_cu": "Chưa có dữ liệu hao mòn/khấu hao",
        }

    if explicit_val is not None and explicit_val != "":
        rem = round(max(0.0, min(nguyen_gia, float(explicit_val))), 2)
        return {
            "co_du_lieu_khau_hao": True,
            "gia_tri_con_lai": rem,
            "gia_tri_hao_mon_luy_ke": round(max(0.0, nguyen_gia - rem), 2),
            "can_cu": "Theo giá trị còn lại đã nhập",
        }

    if rate is not None and float(rate) > 0 and nam_su_dung:
        yr = reference_year or datetime.now().year
        years_used = max(0, yr - int(nam_su_dung))
        depreciated = round(min(nguyen_gia, nguyen_gia * (float(rate) / 100.0) * years_used), 2)
        rem = round(max(0.0, nguyen_gia - depreciated), 2)
        return {
            "co_du_lieu_khau_hao": True,
            "gia_tri_con_lai": rem,
            "gia_tri_hao_mon_luy_ke": depreciated,
            "can_cu": f"Tỷ lệ hao mòn {float(rate):g}%/năm ({years_used} năm)",
        }

    return {
        "co_du_lieu_khau_hao": False,
        "gia_tri_con_lai": None,
        "gia_tri_hao_mon_luy_ke": None,
        "can_cu": "Chưa đủ căn cứ tính hao mòn",
    }


def get_dashboard_summary(
    conn: sqlite3.Connection,
    diem_tram_id: Optional[int] = None,
    fiscal_year: int = 2026,
) -> dict[str, Any]:
    where_parts = ["tb.fiscal_year = ?"]
    params: list[Any] = [fiscal_year]
    if diem_tram_id is not None:
        where_parts.append("tb.diem_tram_id = ?")
        params.append(diem_tram_id)
    where_clause = "WHERE " + " AND ".join(where_parts)

    rows = conn.execute(
        f"""
        SELECT tb.*, dt.ten_diem_tram
        FROM thiet_bi tb
        JOIN diem_tram dt ON dt.id = tb.diem_tram_id
        {where_clause}
        """,
        params,
    ).fetchall()

    tong_so_luong = 0.0
    tong_nguyen_gia = 0.0
    tong_gia_tri_con_lai = 0.0
    so_thiet_bi_co_khau_hao = 0

    status_counts = {s: {"so_dau_muc": 0, "so_luong": 0.0, "nguyen_gia": 0.0} for s in VALID_STATUSES}
    group_map: dict[str, dict[str, Any]] = {}

    so_con_su_dung = 0.0
    so_hu_hong = 0.0
    so_cho_thanh_ly = 0.0
    so_da_thanh_ly = 0.0

    dau_muc_con_su_dung = 0
    dau_muc_hu_hong = 0
    dau_muc_cho_thanh_ly = 0
    dau_muc_da_thanh_ly = 0

    for row in rows:
        item = dict(row)
        qty = float(item["so_luong"] or 0)
        val = float(item["thanh_tien"] or 0)
        st = item["tinh_trang"]
        grp = item["nhom_thiet_bi"] or "Khác"

        tong_so_luong += qty
        tong_nguyen_gia += val

        dep_info = compute_remaining_value(item, reference_year=fiscal_year)
        if dep_info["co_du_lieu_khau_hao"] and dep_info["gia_tri_con_lai"] is not None:
            tong_gia_tri_con_lai += dep_info["gia_tri_con_lai"]
            so_thiet_bi_co_khau_hao += 1

        if st not in status_counts:
            status_counts[st] = {"so_dau_muc": 0, "so_luong": 0.0, "nguyen_gia": 0.0}
        status_counts[st]["so_dau_muc"] += 1
        status_counts[st]["so_luong"] += qty
        status_counts[st]["nguyen_gia"] += val

        if st in IN_USE_STATUSES:
            so_con_su_dung += qty
            dau_muc_con_su_dung += 1
        elif st == "Hư hỏng":
            so_hu_hong += qty
            dau_muc_hu_hong += 1
        elif st == "Chờ thanh lý":
            so_cho_thanh_ly += qty
            dau_muc_cho_thanh_ly += 1
        elif st == "Đã thanh lý":
            so_da_thanh_ly += qty
            dau_muc_da_thanh_ly += 1

        if grp not in group_map:
            group_map[grp] = {
                "nhom_thiet_bi": grp,
                "so_dau_muc": 0,
                "tong_so_luong": 0.0,
                "tong_nguyen_gia": 0.0,
            }
        group_map[grp]["so_dau_muc"] += 1
        group_map[grp]["tong_so_luong"] += qty
        group_map[grp]["tong_nguyen_gia"] += val

    # Tổng hợp theo từng điểm trạm (luôn hiển thị đủ các điểm trạm để đối chiếu)
    station_rows = conn.execute("SELECT id, ma_diem_tram, ten_diem_tram FROM diem_tram ORDER BY id ASC").fetchall()
    station_summary = []
    for st_row in station_rows:
        st_id = st_row["id"]
        st_items = conn.execute(
            "SELECT so_luong, thanh_tien, tinh_trang FROM thiet_bi WHERE diem_tram_id = ? AND fiscal_year = ?",
            (st_id, fiscal_year),
        ).fetchall()
        st_qty = sum(float(r["so_luong"] or 0) for r in st_items)
        st_val = sum(float(r["thanh_tien"] or 0) for r in st_items)
        st_in_use = sum(float(r["so_luong"] or 0) for r in st_items if r["tinh_trang"] in IN_USE_STATUSES)
        st_broken = sum(float(r["so_luong"] or 0) for r in st_items if r["tinh_trang"] == "Hư hỏng")
        st_wait_disp = sum(float(r["so_luong"] or 0) for r in st_items if r["tinh_trang"] == "Chờ thanh lý")
        st_disposed = sum(float(r["so_luong"] or 0) for r in st_items if r["tinh_trang"] == "Đã thanh lý")
        station_summary.append(
            {
                "id": st_id,
                "ma_diem_tram": st_row["ma_diem_tram"],
                "ten_diem_tram": st_row["ten_diem_tram"],
                "so_dau_muc": len(st_items),
                "tong_so_luong": round(st_qty, 2),
                "tong_nguyen_gia": round(st_val, 2),
                "con_su_dung": round(st_in_use, 2),
                "hu_hong": round(st_broken, 2),
                "cho_thanh_ly": round(st_wait_disp, 2),
                "da_thanh_ly": round(st_disposed, 2),
            }
        )

    # Cảnh báo bảo dưỡng sắp tới (trong 30 ngày hoặc quá hạn)
    today_str = datetime.now().strftime("%Y-%m-%d")
    maint_alerts = conn.execute(
        """
        SELECT bt.id, bt.thiet_bi_id, bt.lich_bao_duong_tiep_theo, tb.ma_tai_san, tb.ten_thiet_bi, dt.ten_diem_tram
        FROM bao_tri bt
        JOIN thiet_bi tb ON tb.id = bt.thiet_bi_id
        JOIN diem_tram dt ON dt.id = tb.diem_tram_id
        WHERE bt.lich_bao_duong_tiep_theo != ''
          AND tb.fiscal_year = ?
          AND tb.tinh_trang != 'Đã thanh lý'
          AND date(bt.lich_bao_duong_tiep_theo) <= date(?, '+30 day')
        ORDER BY bt.lich_bao_duong_tiep_theo ASC
        LIMIT 20
        """,
        (fiscal_year, today_str),
    ).fetchall()

    return {
        "tong_quan": {
            "so_dau_muc": len(rows),
            "tong_so_luong": round(tong_so_luong, 2),
            "tong_nguyen_gia": round(tong_nguyen_gia, 2),
            "tong_gia_tri_con_lai": round(tong_gia_tri_con_lai, 2) if so_thiet_bi_co_khau_hao > 0 else None,
            "so_thiet_bi_co_khau_hao": so_thiet_bi_co_khau_hao,
            "so_con_su_dung": round(so_con_su_dung, 2),
            "dau_muc_con_su_dung": dau_muc_con_su_dung,
            "so_hu_hong": round(so_hu_hong, 2),
            "dau_muc_hu_hong": dau_muc_hu_hong,
            "so_cho_thanh_ly": round(so_cho_thanh_ly, 2),
            "dau_muc_cho_thanh_ly": dau_muc_cho_thanh_ly,
            "so_da_thanh_ly": round(so_da_thanh_ly, 2),
            "dau_muc_da_thanh_ly": dau_muc_da_thanh_ly,
        },
        "theo_tinh_trang": [
            {
                "tinh_trang": k,
                "so_dau_muc": v["so_dau_muc"],
                "so_luong": round(v["so_luong"], 2),
                "nguyen_gia": round(v["nguyen_gia"], 2),
            }
            for k, v in status_counts.items()
        ],
        "theo_nhom_tai_san": sorted(
            [
                {
                    **g,
                    "tong_so_luong": round(g["tong_so_luong"], 2),
                    "tong_nguyen_gia": round(g["tong_nguyen_gia"], 2),
                }
                for g in group_map.values()
            ],
            key=lambda x: x["tong_nguyen_gia"],
            reverse=True,
        ),
        "theo_diem_tram": station_summary,
        "canh_bao_bao_duong": [dict(r) for r in maint_alerts],
    }
