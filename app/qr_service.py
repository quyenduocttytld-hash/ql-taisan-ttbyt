import io
import ipaddress
import os
import re
import socket
import sqlite3
from pathlib import Path
from typing import Any, Optional

from reportlab.graphics import renderPDF, renderSVG
from reportlab.graphics.barcode import qr
from reportlab.graphics.shapes import Drawing, Rect
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

from app.config import ORGANIZATION_NAME
from app.database import now_iso

LABEL_PRESETS: dict[str, dict[str, Any]] = {
    "a4_3x7": {
        "name": "A4 - 3 cột × 7 hàng (21 tem/trang - 63.5 × 38.1 mm)",
        "cols": 3,
        "rows": 7,
        "width_mm": 63.5,
        "height_mm": 38.1,
        "gap_x_mm": 2.5,
        "gap_y_mm": 1.5,
        "margin_x_mm": 7.2,
        "margin_y_mm": 10.0,
    },
    "a4_2x5": {
        "name": "A4 - 2 cột × 5 hàng (10 tem/trang - 95 × 52 mm, tem lớn)",
        "cols": 2,
        "rows": 5,
        "width_mm": 95.0,
        "height_mm": 52.0,
        "gap_x_mm": 4.0,
        "gap_y_mm": 3.5,
        "margin_x_mm": 8.0,
        "margin_y_mm": 11.5,
    },
    "a4_3x8": {
        "name": "A4 - 3 cột × 8 hàng (24 tem/trang - 64 × 33.8 mm)",
        "cols": 3,
        "rows": 8,
        "width_mm": 64.0,
        "height_mm": 33.8,
        "gap_x_mm": 2.0,
        "gap_y_mm": 1.2,
        "margin_x_mm": 7.0,
        "margin_y_mm": 9.0,
    },
    "a4_2x4": {
        "name": "A4 - 2 cột × 4 hàng (8 tem/trang - 95 × 66 mm, tem siêu lớn)",
        "cols": 2,
        "rows": 4,
        "width_mm": 95.0,
        "height_mm": 66.0,
        "gap_x_mm": 4.0,
        "gap_y_mm": 4.0,
        "margin_x_mm": 8.0,
        "margin_y_mm": 10.5,
    },
}


def _is_private_lan_ip(ip_str: str) -> bool:
    try:
        ip = ipaddress.ip_address(ip_str)
        if ip.version != 4:
            return False
        if ip.is_loopback or ip.is_link_local or ip.is_multicast or ip.is_unspecified:
            return False
        return ip.is_private
    except ValueError:
        return False


def detect_lan_ips() -> list[str]:
    """Detect all usable IPv4 LAN addresses of this server, primary first."""
    found: list[str] = []

    # 1. UDP socket probe (does not transmit packets, picks OS default route interface)
    for target in (("192.168.1.1", 80), ("10.0.0.1", 80), ("8.8.8.8", 80)):
        try:
            s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            s.settimeout(0.2)
            s.connect(target)
            ip = s.getsockname()[0]
            s.close()
            if _is_private_lan_ip(ip) and ip not in found:
                found.append(ip)
        except Exception:
            pass

    # 2. All local host addresses
    try:
        hostname = socket.gethostname()
        for info in socket.getaddrinfo(hostname, None, socket.AF_INET):
            ip = info[4][0]
            if _is_private_lan_ip(ip) and ip not in found:
                found.append(ip)
    except Exception:
        pass

    # Sort so 192.168.x.x comes first, then 10.x.x.x, then 172.16-31.x.x
    def _rank(ip_str: str) -> tuple[int, str]:
        if ip_str.startswith("192.168."):
            return (0, ip_str)
        if ip_str.startswith("10."):
            return (1, ip_str)
        return (2, ip_str)

    if len(found) > 1:
        primary = found[0]
        rest = sorted(found[1:], key=_rank)
        found = [primary] + rest

    return found


def _get_setting(conn: sqlite3.Connection, key: str, default: str = "") -> str:
    row = conn.execute(
        "SELECT setting_value FROM system_settings WHERE setting_key = ?", (key,)
    ).fetchone()
    return str(row["setting_value"]) if row else default


def _set_setting(conn: sqlite3.Connection, key: str, value: str) -> None:
    conn.execute(
        """
        INSERT INTO system_settings (setting_key, setting_value, updated_at)
        VALUES (?, ?, ?)
        ON CONFLICT(setting_key) DO UPDATE SET setting_value = excluded.setting_value, updated_at = excluded.updated_at
        """,
        (key, value, now_iso()),
    )


def get_network_config(conn: sqlite3.Connection) -> dict[str, Any]:
    detected_ips = detect_lan_ips()
    default_ip = detected_ips[0] if detected_ips else "127.0.0.1"
    default_port = os.environ.get("TTBYT_PORT", "8000")

    lan_scheme = (_get_setting(conn, "lan_scheme", "http") or "http").strip().lower()
    if lan_scheme not in ("http", "https"):
        lan_scheme = "http"

    saved_ip = _get_setting(conn, "lan_ip", "").strip()
    lan_ip = saved_ip or default_ip

    saved_port = _get_setting(conn, "lan_port", "").strip()
    lan_port = saved_port or str(default_port)

    base_url = build_base_url(lan_scheme, lan_ip, lan_port)
    is_localhost = lan_ip.lower() in ("localhost", "127.0.0.1", "0.0.0.0", "::1")

    return {
        "lan_scheme": lan_scheme,
        "lan_ip": lan_ip,
        "lan_port": lan_port,
        "base_url": base_url,
        "is_configured": bool(saved_ip),
        "is_localhost": is_localhost,
        "detected_ips": detected_ips,
    }


def save_network_config(
    conn: sqlite3.Connection, lan_ip: str, lan_port: str = "8000", lan_scheme: str = "http"
) -> dict[str, Any]:
    scheme = (lan_scheme or "http").strip().lower()
    if scheme not in ("http", "https"):
        scheme = "http"

    clean_ip = (lan_ip or "").strip()
    clean_ip = re.sub(r"^https?://", "", clean_ip, flags=re.IGNORECASE).strip("/")
    # If user pasted ip:port into lan_ip field, split gracefully
    if ":" in clean_ip and not clean_ip.startswith("["):
        parts = clean_ip.split(":", 1)
        clean_ip = parts[0].strip()
        if parts[1].strip().isdigit():
            lan_port = parts[1].strip()

    clean_port = str(lan_port or "").strip()
    if clean_port and not clean_port.isdigit():
        raise ValueError("Cổng kết nối (Port) phải là số nguyên hợp lệ (ví dụ: 8000).")
    if not clean_ip:
        raise ValueError("Địa chỉ IP hoặc tên miền mạng nội bộ không được để trống.")

    _set_setting(conn, "lan_scheme", scheme)
    _set_setting(conn, "lan_ip", clean_ip)
    _set_setting(conn, "lan_port", clean_port)
    return get_network_config(conn)


def build_base_url(scheme: str, host: str, port: str = "") -> str:
    scheme = (scheme or "http").strip().lower()
    host = (host or "127.0.0.1").strip().rstrip("/")
    port = str(port or "").strip()
    if not port or (scheme == "http" and port == "80") or (scheme == "https" and port == "443"):
        return f"{scheme}://{host}"
    return f"{scheme}://{host}:{port}"


def build_equipment_profile_url(base_url: str, equip_id: int) -> str:
    return f"{base_url.rstrip('/')}/thiet-bi/{equip_id}"


def generate_qr_svg(data: str, size: int = 180, pad: int = 8) -> str:
    """Generate a crisp, offline vector SVG QR code with white quiet zone."""
    qr_widget = qr.QrCodeWidget(data, barLevel="M")
    bounds = qr_widget.getBounds()
    w = bounds[2] - bounds[0]
    h = bounds[3] - bounds[1]
    inner = max(20, size - 2 * pad)
    sx = inner / w if w else 1.0
    sy = inner / h if h else 1.0

    drawing = Drawing(size, size)
    drawing.add(Rect(0, 0, size, size, fillColor=colors.white, strokeColor=None))
    qr_group = Drawing(
        inner,
        inner,
        transform=[sx, 0, 0, sy, pad - bounds[0] * sx, pad - bounds[1] * sy],
    )
    qr_group.add(qr_widget)
    drawing.add(qr_group)

    svg_str = renderSVG.drawToString(drawing)
    # Strip XML declaration for clean inline HTML embedding if needed, keep valid SVG
    svg_str = re.sub(r"<\?xml[^>]*\?>\s*", "", svg_str)
    svg_str = re.sub(r"<!DOCTYPE[^>]*>\s*", "", svg_str)
    return svg_str


def _ensure_pdf_fonts() -> tuple[str, str]:
    registered = set(pdfmetrics.getRegisteredFontNames())
    arial_reg = Path(r"C:\Windows\Fonts\arial.ttf")
    arial_bold = Path(r"C:\Windows\Fonts\arialbd.ttf")
    if arial_reg.exists() and arial_bold.exists():
        if "VN_Arial" not in registered:
            pdfmetrics.registerFont(TTFont("VN_Arial", str(arial_reg)))
        if "VN_Arial_Bold" not in registered:
            pdfmetrics.registerFont(TTFont("VN_Arial_Bold", str(arial_bold)))
        return "VN_Arial", "VN_Arial_Bold"
    return "Helvetica", "Helvetica-Bold"


def _wrap_text(c: canvas.Canvas, text: str, font_name: str, font_size: float, max_width: float, max_lines: int = 2) -> list[str]:
    text = (text or "").strip()
    if not text:
        return ["-"]
    words = text.split()
    lines: list[str] = []
    cur = ""
    for w in words:
        cand = f"{cur} {w}".strip() if cur else w
        if c.stringWidth(cand, font_name, font_size) <= max_width:
            cur = cand
        else:
            if cur:
                lines.append(cur)
                if len(lines) >= max_lines:
                    break
                cur = w
            else:
                # Single word wider than max_width -> truncate
                cut = w
                while len(cut) > 3 and c.stringWidth(cut + "…", font_name, font_size) > max_width:
                    cut = cut[:-1]
                lines.append(cut + "…")
                if len(lines) >= max_lines:
                    cur = ""
                    break
                cur = ""
    if cur and len(lines) < max_lines:
        lines.append(cur)
    elif cur and len(lines) == max_lines:
        last = lines[-1]
        while len(last) > 3 and c.stringWidth(last + "…", font_name, font_size) > max_width:
            last = last[:-1]
        lines[-1] = last + "…"
    return lines or ["-"]


def generate_qr_labels_pdf(
    items: list[dict[str, Any]],
    base_url: str,
    preset: str = "a4_3x7",
    custom_width_mm: Optional[float] = None,
    custom_height_mm: Optional[float] = None,
    custom_cols: Optional[int] = None,
) -> bytes:
    """Render an A4 PDF sheet of QR equipment labels with exact millimeter sizing."""
    buf = io.BytesIO()
    page_w, page_h = A4  # 210mm x 297mm
    c = canvas.Canvas(buf, pagesize=A4)
    c.setTitle(f"Tem nhãn QR Thiết bị - {ORGANIZATION_NAME}")
    font_reg, font_bold = _ensure_pdf_fonts()

    if preset == "custom" and custom_width_mm and custom_height_mm:
        lbl_w_mm = max(35.0, min(195.0, float(custom_width_mm)))
        lbl_h_mm = max(22.0, min(140.0, float(custom_height_mm)))
        gap_x_mm = 2.5
        gap_y_mm = 2.0
        usable_w_mm = 210.0 - 14.0
        usable_h_mm = 297.0 - 18.0
        auto_cols = max(1, int((usable_w_mm + gap_x_mm) // (lbl_w_mm + gap_x_mm)))
        cols = max(1, min(auto_cols, int(custom_cols))) if custom_cols else auto_cols
        rows = max(1, int((usable_h_mm + gap_y_mm) // (lbl_h_mm + gap_y_mm)))
        total_grid_w = cols * lbl_w_mm + (cols - 1) * gap_x_mm
        total_grid_h = rows * lbl_h_mm + (rows - 1) * gap_y_mm
        margin_x_mm = max(5.0, (210.0 - total_grid_w) / 2.0)
        margin_y_mm = max(6.0, (297.0 - total_grid_h) / 2.0)
    else:
        cfg = LABEL_PRESETS.get(preset, LABEL_PRESETS["a4_3x7"])
        cols = cfg["cols"]
        rows = cfg["rows"]
        lbl_w_mm = cfg["width_mm"]
        lbl_h_mm = cfg["height_mm"]
        gap_x_mm = cfg["gap_x_mm"]
        gap_y_mm = cfg["gap_y_mm"]
        margin_x_mm = cfg["margin_x_mm"]
        margin_y_mm = cfg["margin_y_mm"]

    per_page = cols * rows
    lbl_w = lbl_w_mm * mm
    lbl_h = lbl_h_mm * mm
    gap_x = gap_x_mm * mm
    gap_y = gap_y_mm * mm
    margin_x = margin_x_mm * mm
    margin_y = margin_y_mm * mm

    # Scale typography smoothly to label height
    scale = max(0.75, min(1.35, lbl_h_mm / 38.1))
    header_h = max(4.4 * mm, min(7.0 * mm, 4.8 * mm * scale))
    pad = max(1.6 * mm, 2.0 * mm * scale)

    for idx, item in enumerate(items):
        pos_on_page = idx % per_page
        if idx > 0 and pos_on_page == 0:
            c.showPage()

        r = pos_on_page // cols
        col = pos_on_page % cols

        x = margin_x + col * (lbl_w + gap_x)
        y = page_h - margin_y - (r + 1) * lbl_h - r * gap_y

        # Outer card border
        c.setStrokeColor(colors.HexColor("#94a3b8"))
        c.setLineWidth(0.5)
        c.setFillColor(colors.white)
        c.roundRect(x, y, lbl_w, lbl_h, 2.0 * mm, stroke=1, fill=1)

        # Header strip
        c.setFillColor(colors.HexColor("#0f4c81"))
        c.rect(x, y + lbl_h - header_h, lbl_w, header_h, stroke=0, fill=1)
        c.setFillColor(colors.white)
        hdr_font_size = max(5.2, min(8.2, 5.8 * scale))
        c.setFont(font_bold, hdr_font_size)
        org_short = "TRẠM Y TẾ P. LANGBIANG - ĐÀ LẠT  |  TEM QR ĐỐI SOÁT TTBYT"
        if c.stringWidth(org_short, font_bold, hdr_font_size) > (lbl_w - 2 * pad):
            org_short = "TYT P. LANGBIANG | TEM QR ĐỐI SOÁT"
        c.drawString(x + pad, y + lbl_h - header_h + (header_h - hdr_font_size) / 2.0 + 0.6, org_short)

        # Body area
        body_h = lbl_h - header_h - 2 * pad
        qr_side = min(body_h, lbl_w * 0.36)
        qr_x = x + pad
        qr_y = y + pad + (body_h - qr_side) / 2.0

        # Draw crisp vector QR code
        profile_url = build_equipment_profile_url(base_url, int(item["id"]))
        qr_widget = qr.QrCodeWidget(profile_url, barLevel="M")
        b = qr_widget.getBounds()
        qw = b[2] - b[0]
        qh = b[3] - b[1]
        d = Drawing(
            qr_side,
            qr_side,
            transform=[qr_side / qw, 0, 0, qr_side / qh, -b[0] * (qr_side / qw), -b[1] * (qr_side / qh)],
        )
        d.add(qr_widget)
        renderPDF.draw(d, c, qr_x, qr_y)

        # Right text block
        txt_x = qr_x + qr_side + pad * 1.15
        txt_w = max(12 * mm, (x + lbl_w - pad) - txt_x)
        cursor_y = y + lbl_h - header_h - pad

        title_size = max(6.4, min(10.5, 7.2 * scale))
        meta_size = max(5.4, min(8.6, 6.0 * scale))
        line_gap = title_size * 1.18
        meta_gap = meta_size * 1.28

        # Equipment name (bold, up to 2 lines)
        c.setFillColor(colors.HexColor("#0f172a"))
        c.setFont(font_bold, title_size)
        name_lines = _wrap_text(c, item.get("ten_thiet_bi", ""), font_bold, title_size, txt_w, max_lines=2)
        for ln in name_lines:
            cursor_y -= line_gap
            c.drawString(txt_x, cursor_y + 1.5, ln)

        cursor_y -= 1.2 * mm * scale

        # Asset code & reconciliation metadata
        ma_ts = item.get("ma_tai_san") or "-"
        serial = item.get("so_serial") or "-"
        tram = item.get("ten_diem_tram") or ""
        vi_tri = item.get("vi_tri_su_dung") or ""
        dept_text = f"{tram} - {vi_tri}".strip(" -") if vi_tri else (tram or "-")
        rec = item.get("reconcile_info") or {}
        rec_summary = rec.get("label_summary") or ""
        rec_code = rec.get("reconcile_code") or ""

        meta_rows = [
            ("Mã TS: ", ma_ts, colors.HexColor("#0f4c81"), True),
            ("Serial: ", serial, colors.HexColor("#334155"), False),
            ("Khoa/Phòng: ", dept_text, colors.HexColor("#0d9488"), False),
        ]
        if rec_summary:
            rec_color = colors.HexColor("#15803d") if rec.get("is_complete") else colors.HexColor("#b45309")
            meta_rows.append(("Hồ sơ: ", rec_summary, rec_color, True))
        if rec_code and lbl_h_mm >= 44:
            meta_rows.append(("Mã ĐS: ", rec_code, colors.HexColor("#475569"), False))
        for label_prefix, val, val_color, is_bold_val in meta_rows:
            if cursor_y - meta_gap < y + pad * 0.5:
                break
            cursor_y -= meta_gap
            c.setFont(font_bold, meta_size)
            c.setFillColor(colors.HexColor("#475569"))
            pw = c.stringWidth(label_prefix, font_bold, meta_size)
            c.drawString(txt_x, cursor_y + 1.0, label_prefix)

            val_font = font_bold if is_bold_val else font_reg
            c.setFont(val_font, meta_size)
            c.setFillColor(val_color)
            avail = max(8 * mm, txt_w - pw)
            wrapped_val = _wrap_text(c, val, val_font, meta_size, avail, max_lines=1)[0]
            c.drawString(txt_x + pw, cursor_y + 1.0, wrapped_val)

    c.save()
    return buf.getvalue()
