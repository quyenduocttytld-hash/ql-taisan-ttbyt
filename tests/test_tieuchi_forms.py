import io
import docx
from fastapi.testclient import TestClient

from app.main import app
from app.security import create_session_token


def _login_admin(client: TestClient):
    token = create_session_token(1, "admin", "admin", "Quản trị viên")
    client.cookies.set("ttbyt_session", token)


def test_list_tc14_and_tc16_forms():
    with TestClient(app) as client:
        _login_admin(client)

        r14 = client.get("/api/tieuchi/tc14/forms")
        assert r14.status_code == 200
        d14 = r14.json()
        assert d14["criterion"] == "tc14"
        assert d14["total"] == 72
        docx_xlsx_14 = [x for x in d14["items"] if x["file_type"] in ("docx", "xlsx")]
        assert len(docx_xlsx_14) == 63
        assert all(x["has_saved"] for x in docx_xlsx_14)

        r16 = client.get("/api/tieuchi/tc16/forms")
        assert r16.status_code == 200
        d16 = r16.json()
        assert d16["criterion"] == "tc16"
        assert d16["total"] == 12
        assert all(x["has_saved"] for x in d16["items"])


def test_edit_autosave_export_and_reset_tieuchi_form():
    with TestClient(app) as client:
        _login_admin(client)

        r16 = client.get("/api/tieuchi/tc16/forms")
        first_id = r16.json()["items"][0]["form_id"]

        # Load original form
        g1 = client.get(f"/api/tieuchi/forms/{first_id}")
        assert g1.status_code == 200
        form_data = g1.json()["data"]
        assert len(form_data["blocks"]) > 0

        # Find first data table, edit a cell and add a row
        data_tbl = next(b for b in form_data["blocks"] if b["type"] == "table" and b["role"] == "data")
        orig_row_count = len(data_tbl["rows"])
        col_count = len(data_tbl["rows"][0])
        new_row = [""] * col_count
        new_row[0] = "99"
        if col_count > 1:
            new_row[1] = "Thiết bị kiểm thử tự động"
        data_tbl["rows"].append(new_row)

        # Auto-save via PUT
        s1 = client.put(f"/api/tieuchi/forms/{first_id}", json={"data": form_data})
        assert s1.status_code == 200
        assert s1.json()["ok"] is True

        # Verify persisted
        g2 = client.get(f"/api/tieuchi/forms/{first_id}")
        assert g2.status_code == 200
        assert g2.json()["has_saved"] is True
        saved_tbl = next(b for b in g2.json()["data"]["blocks"] if b["type"] == "table" and b["role"] == "data")
        assert len(saved_tbl["rows"]) == orig_row_count + 1
        assert saved_tbl["rows"][-1][0] == "99"

        # Export to .docx and verify content
        exp = client.get(f"/api/tieuchi/forms/{first_id}/export-docx")
        assert exp.status_code == 200
        assert "wordprocessingml.document" in exp.headers["content-type"]
        exported_doc = docx.Document(io.BytesIO(exp.content))
        tbl_idx = data_tbl["index"]
        assert len(exported_doc.tables[tbl_idx].rows) == orig_row_count + 1
        assert exported_doc.tables[tbl_idx].rows[-1].cells[0].text.strip() == "99"

        # Reset back to original
        rst = client.post(f"/api/tieuchi/forms/{first_id}/reset")
        assert rst.status_code == 200
        assert rst.json()["ok"] is True
        rst_tbl = next(b for b in rst.json()["data"]["blocks"] if b["type"] == "table" and b["role"] == "data")
        assert len(rst_tbl["rows"]) == orig_row_count


def test_decree30_header_and_docx_export_compliance():
    from docx.oxml.ns import qn

    with TestClient(app) as client:
        _login_admin(client)

        r14 = client.get("/api/tieuchi/tc14/forms")
        assert r14.status_code == 200
        docx_items = [x for x in r14.json()["items"] if x["file_type"] == "docx"]
        assert len(docx_items) > 0

        # Check sample forms including ones that previously had abbreviated station names
        for item in docx_items[:5]:
            fid = item["form_id"]
            g = client.get(f"/api/tieuchi/forms/{fid}")
            assert g.status_code == 200
            hdr = next(b for b in g.json()["data"]["blocks"] if b["type"] == "table" and b["role"] == "header")
            left_lines = [ln.strip() for ln in hdr["rows"][0][0].splitlines() if ln.strip()]
            assert "TRẠM Y TẾ PHƯỜNG LANG BIANG – ĐÀ LẠT" in left_lines
            org_idx = left_lines.index("TRẠM Y TẾ PHƯỜNG LANG BIANG – ĐÀ LẠT")
            assert org_idx + 1 < len(left_lines) and left_lines[org_idx + 1] == "──────────"

            exp = client.get(f"/api/tieuchi/forms/{fid}/export-docx")
            assert exp.status_code == 200
            doc = docx.Document(io.BytesIO(exp.content))

            # Verify standard Decree 30/2020/NĐ-CP margins (20, 20, 30, 15 mm)
            sec = doc.sections[0]
            assert abs(sec.top_margin.mm - 20.0) < 0.2
            assert abs(sec.bottom_margin.mm - 20.0) < 0.2
            assert abs(sec.left_margin.mm - 30.0) < 0.2
            assert abs(sec.right_margin.mm - 15.0) < 0.2

            # Verify Times New Roman
            assert doc.styles["Normal"].font.name == "Times New Roman"

            # Verify 45% - 55% header table column widths
            hdr_tbl = doc.tables[hdr["index"]]
            tcW_left = hdr_tbl.rows[0].cells[0]._tc.tcPr.find(qn("w:tcW"))
            tcW_right = hdr_tbl.rows[0].cells[1]._tc.tcPr.find(qn("w:tcW"))
            assert tcW_left.get(qn("w:w")) == "2250"
            assert tcW_right.get(qn("w:w")) == "2750"
            assert "TRẠM Y TẾ PHƯỜNG LANG BIANG – ĐÀ LẠT" in hdr_tbl.rows[0].cells[0].text
            assert "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in hdr_tbl.rows[0].cells[1].text
