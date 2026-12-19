import base64
import hashlib
import hmac
import json
import os
import re
import secrets
import time
from typing import Optional

from cryptography.fernet import Fernet, InvalidToken
from fastapi import Cookie, Depends, HTTPException, Request, status

from app.config import FERNET_KEY_PATH, SECRET_KEY_PATH, ensure_directories


def _load_or_create_secret_key() -> bytes:
    ensure_directories()
    if SECRET_KEY_PATH.exists():
        return SECRET_KEY_PATH.read_bytes().strip()
    key = secrets.token_bytes(32)
    SECRET_KEY_PATH.write_bytes(key)
    return key


def _load_or_create_fernet() -> Fernet:
    ensure_directories()
    if FERNET_KEY_PATH.exists():
        key = FERNET_KEY_PATH.read_bytes().strip()
    else:
        key = Fernet.generate_key()
        FERNET_KEY_PATH.write_bytes(key)
    return Fernet(key)


def hash_password(password: str) -> str:
    salt = secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 200_000)
    return f"pbkdf2_sha256$200000${base64.b64encode(salt).decode()}${base64.b64encode(dk).decode()}"


def verify_password(password: str, stored_hash: str) -> bool:
    try:
        algo, iter_str, salt_b64, dk_b64 = stored_hash.split("$")
        if algo != "pbkdf2_sha256":
            return False
        iterations = int(iter_str)
        salt = base64.b64decode(salt_b64)
        expected = base64.b64decode(dk_b64)
        actual = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, iterations)
        return hmac.compare_digest(actual, expected)
    except Exception:
        return False


def create_session_token(user_id: int, username: str, role: str, full_name: str, ttl_seconds: int = 86400) -> str:
    payload = {
        "uid": user_id,
        "usr": username,
        "role": role,
        "name": full_name,
        "exp": int(time.time()) + ttl_seconds,
    }
    raw = base64.urlsafe_b64encode(json.dumps(payload, ensure_ascii=False).encode("utf-8")).decode("ascii")
    sig = hmac.new(_load_or_create_secret_key(), raw.encode("ascii"), hashlib.sha256).hexdigest()
    return f"{raw}.{sig}"


def verify_session_token(token: Optional[str]) -> Optional[dict]:
    if not token or "." not in token:
        return None
    try:
        raw, sig = token.rsplit(".", 1)
        expected_sig = hmac.new(_load_or_create_secret_key(), raw.encode("ascii"), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expected_sig):
            return None
        payload = json.loads(base64.urlsafe_b64decode(raw.encode("ascii")).decode("utf-8"))
        if int(payload.get("exp", 0)) < int(time.time()):
            return None
        return payload
    except Exception:
        return None


def encrypt_sensitive(value: Optional[str]) -> str:
    if not value:
        return ""
    f = _load_or_create_fernet()
    return f.encrypt(value.encode("utf-8")).decode("ascii")


def decrypt_sensitive(token: Optional[str]) -> str:
    if not token:
        return ""
    try:
        f = _load_or_create_fernet()
        return f.decrypt(token.encode("ascii")).decode("utf-8")
    except (InvalidToken, Exception):
        return token


# Kiểm soát thông tin người bệnh (PII/PHI) - không gửi dữ liệu định danh bệnh nhân ra bên ngoài
_PATIENT_PATTERNS = [
    (re.compile(r"(?i)\b(họ\s*tên\s*bệnh\s*nhân|tên\s*bệnh\s*nhân|bệnh\s*nhân\s*:)\b"), "Thông tin họ tên bệnh nhân"),
    (re.compile(r"(?i)\b(mã\s*bệnh\s*nhân|số\s*hồ\s*sơ\s*bệnh\s*án|bệnh\s*án)\b"), "Mã hồ sơ bệnh án"),
    (re.compile(r"(?i)\b(số\s*thẻ\s*bhyt|mã\s*bhyt|bảo\s*hiểm\s*y\s*tế)\b"), "Mã thẻ BHYT"),
    (re.compile(r"\b[A-Z]{2}\d{13}\b"), "Định dạng mã thẻ BHYT 15 ký tự"),
    (re.compile(r"(?i)\b(cccd|cmnd|căn\s*cước\s*công\s*dân)\s*[:#]?\s*\d{9,12}\b"), "Số CCCD/CMND"),
    (re.compile(r"(?i)\b(chẩn\s*đoán|kết\s*quả\s*xét\s*nghiệm\s*của\s*bệnh\s*nhân)\b"), "Thông tin lâm sàng bệnh nhân"),
]


def detect_patient_pii(text: str) -> dict:
    """Phát hiện dấu hiệu dữ liệu định danh người bệnh trong văn bản trích xuất."""
    if not text:
        return {"has_pii": False, "warnings": []}
    warnings = []
    for pattern, label in _PATIENT_PATTERNS:
        if pattern.search(text):
            warnings.append(label)
    return {
        "has_pii": len(warnings) > 0,
        "warnings": list(dict.fromkeys(warnings)),
    }


def redact_patient_pii(text: str) -> str:
    """Che thông tin nhạy cảm người bệnh nếu người dùng không có quyền xem."""
    if not text:
        return ""
    masked = re.sub(r"\b[A-Z]{2}\d{13}\b", "[ĐÃ CHE MÃ BHYT]", text)
    masked = re.sub(r"\b\d{12}\b", "[ĐÃ CHE CCCD]", masked)
    return masked


def compute_file_sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


async def get_current_user(
    request: Request,
    ttbyt_session: Optional[str] = Cookie(default=None),
) -> dict:
    token = ttbyt_session
    if not token:
        auth_header = request.headers.get("Authorization", "")
        if auth_header.startswith("Bearer "):
            token = auth_header[7:].strip()
    user = verify_session_token(token)
    if not user:
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Phiên đăng nhập đã hết hạn hoặc chưa đăng nhập. Vui lòng đăng nhập lại.",
        )
    return user


def require_roles(*allowed_roles: str):
    async def _checker(user: dict = Depends(get_current_user)) -> dict:
        if user.get("role") not in allowed_roles:
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail="Bạn không có quyền thực hiện thao tác này.",
            )
        return user
    return _checker
