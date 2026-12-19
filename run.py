import os
import sys
from pathlib import Path

import uvicorn

if __name__ == "__main__":
    base_dir = Path(__file__).resolve().parent
    log_dir = base_dir / "data"
    log_dir.mkdir(parents=True, exist_ok=True)
    log_file = None

    if sys.stdout is None or sys.stderr is None:
        log_file = open(log_dir / "server.log", "a", encoding="utf-8", buffering=1)
        if sys.stdout is None:
            sys.stdout = log_file
        if sys.stderr is None:
            sys.stderr = log_file

    host = os.environ.get("TTBYT_HOST", "0.0.0.0")
    port = int(os.environ.get("TTBYT_PORT", "8000"))
    use_colors = bool(getattr(sys.stdout, "isatty", lambda: False)())
    try:
        from app.qr_service import detect_lan_ips

        lan_ips = detect_lan_ips()
        print(f"=== Hệ thống Quản lý Tài sản công - TTBYT ===")
        print(f"Truy cập máy chủ : http://127.0.0.1:{port}")
        for ip in lan_ips:
            print(f"Truy cập mạng LAN: http://{ip}:{port}")
    except Exception:
        pass
    uvicorn.run("app.main:app", host=host, port=port, reload=False, use_colors=use_colors)
