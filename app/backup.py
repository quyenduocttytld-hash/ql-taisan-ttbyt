import io
import json
import shutil
import sqlite3
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path

from app.config import UPLOAD_DIR
from app.database import get_db_path
from app.security import compute_file_sha256


def create_backup_zip() -> bytes:
    db_path = get_db_path()
    if not db_path.exists():
        raise FileNotFoundError("Không tìm thấy tệp cơ sở dữ liệu.")

    buf = io.BytesIO()
    manifest = {
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "app": "TTBYT_LANGBIANG",
        "files": {},
    }

    with tempfile.TemporaryDirectory() as tmpdir:
        snap_db = Path(tmpdir) / "ttbyt_langbiang.db"
        src_conn = sqlite3.connect(str(db_path))
        dst_conn = sqlite3.connect(str(snap_db))
        try:
            src_conn.backup(dst_conn)
        finally:
            dst_conn.close()
            src_conn.close()

        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            db_bytes = snap_db.read_bytes()
            zf.writestr("database/ttbyt_langbiang.db", db_bytes)
            manifest["files"]["database/ttbyt_langbiang.db"] = compute_file_sha256(db_bytes)

            if UPLOAD_DIR.exists():
                for file_path in UPLOAD_DIR.rglob("*"):
                    if file_path.is_file():
                        rel = file_path.relative_to(UPLOAD_DIR).as_posix()
                        arc_name = f"uploads/{rel}"
                        f_bytes = file_path.read_bytes()
                        zf.writestr(arc_name, f_bytes)
                        manifest["files"][arc_name] = compute_file_sha256(f_bytes)

            zf.writestr("manifest.json", json.dumps(manifest, ensure_ascii=False, indent=2))

    return buf.getvalue()


def restore_backup_zip(zip_bytes: bytes) -> dict:
    db_path = get_db_path()
    try:
        zf = zipfile.ZipFile(io.BytesIO(zip_bytes), "r")
    except zipfile.BadZipFile as exc:
        raise ValueError("Tệp sao lưu không hợp lệ (không phải định dạng ZIP).") from exc

    with zf:
        names = set(zf.namelist())
        if "manifest.json" not in names or "database/ttbyt_langbiang.db" not in names:
            raise ValueError("Tệp sao lưu thiếu manifest.json hoặc cơ sở dữ liệu.")

        manifest = json.loads(zf.read("manifest.json").decode("utf-8"))
        expected_files = manifest.get("files", {})
        for arc_name, expected_hash in expected_files.items():
            if arc_name not in names:
                raise ValueError(f"Tệp sao lưu bị thiếu thành phần: {arc_name}")
            actual_hash = compute_file_sha256(zf.read(arc_name))
            if actual_hash != expected_hash:
                raise ValueError(f"Kiểm tra toàn vẹn thất bại tại: {arc_name}")

        # Kiểm tra file DB hợp lệ bằng SQLite
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_db = Path(tmpdir) / "restore.db"
            tmp_db.write_bytes(zf.read("database/ttbyt_langbiang.db"))
            check_conn = sqlite3.connect(str(tmp_db))
            try:
                tables = {
                    r[0]
                    for r in check_conn.execute(
                        "SELECT name FROM sqlite_master WHERE type='table'"
                    ).fetchall()
                }
                required = {"diem_tram", "thiet_bi", "users", "lich_su_he_thong"}
                if not required.issubset(tables):
                    raise ValueError("Cơ sở dữ liệu trong bản sao lưu không đúng cấu trúc hệ thống.")
            finally:
                check_conn.close()

            # Sao lưu nhanh bản hiện tại trước khi ghi đè
            if db_path.exists():
                pre_restore = db_path.with_suffix(".pre_restore.bak")
                shutil.copy2(db_path, pre_restore)

            # Xóa WAL/SHM cũ nếu có trước khi thay thế DB
            for suffix in ("-wal", "-shm"):
                p = Path(str(db_path) + suffix)
                if p.exists():
                    p.unlink()

            db_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(tmp_db, db_path)

        # Khôi phục uploads
        UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
        restored_uploads = 0
        for arc_name in names:
            if arc_name.startswith("uploads/") and not arc_name.endswith("/"):
                rel = arc_name[len("uploads/"):]
                # Chống path traversal
                target = (UPLOAD_DIR / rel).resolve()
                if not str(target).startswith(str(UPLOAD_DIR.resolve())):
                    continue
                target.parent.mkdir(parents=True, exist_ok=True)
                target.write_bytes(zf.read(arc_name))
                restored_uploads += 1

    return {
        "restored_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "backup_created_at": manifest.get("created_at", ""),
        "restored_uploads": restored_uploads,
    }
