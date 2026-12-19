import importlib
import os
import sys
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


@pytest.fixture()
def test_app(tmp_path):
    data_dir = tmp_path / "data"
    upload_dir = tmp_path / "uploads"
    db_path = data_dir / "test_ttbyt.db"

    os.environ["TTBYT_DATA_DIR"] = str(data_dir)
    os.environ["TTBYT_UPLOAD_DIR"] = str(upload_dir)
    os.environ["TTBYT_DB_PATH"] = str(db_path)

    import app.config as cfg
    import app.security as sec
    import app.database as db
    import app.backup as bkp
    import app.main as main_mod

    importlib.reload(cfg)
    importlib.reload(sec)
    importlib.reload(db)
    importlib.reload(bkp)
    importlib.reload(main_mod)

    db.init_db(db_path)
    return main_mod.app


@pytest.fixture()
def client(test_app):
    return TestClient(test_app)


@pytest.fixture()
def admin_client(test_app):
    c = TestClient(test_app)
    res = c.post("/api/auth/login", json={"username": "admin", "password": "Langbiang@2026"})
    assert res.status_code == 200
    return c
