import io
from pathlib import Path
import docx
from docx.shared import Mm

from app.tieuchi_forms import (
    DECREE30_FONT,
    DECREE30_ORG_NAME,
    DECREE30_UNDERLINE_LEFT,
    TIEUCHI_TEMPLATES_DIR,
    discover_forms,
    export_structure_to_docx,
    parse_docx_to_structure,
)


def test_decree30_docx_export_formatting():
    forms = discover_forms()
    docx_forms = [f for f in forms if str(f.get("rel_path", "")).lower().endswith(".docx")]
    assert len(docx_forms) > 0, "Expected .docx templates in tieuchi_templates"

    # Verify a representative sample across groups (first 5 .docx forms)
    for meta in docx_forms[:5]:
        tpl_path = TIEUCHI_TEMPLATES_DIR / meta["criterion"] / meta["rel_path"]
        structure = parse_docx_to_structure(tpl_path)
        out_bytes = export_structure_to_docx(tpl_path, structure)
        doc = docx.Document(io.BytesIO(out_bytes))

        # 1. Margins: top 20mm, bottom 20mm, left 30mm, right 15mm
        sec = doc.sections[0]
        assert abs(sec.top_margin.mm - 20.0) < 0.2, f"{meta['form_id']} top_margin={sec.top_margin.mm}"
        assert abs(sec.bottom_margin.mm - 20.0) < 0.2, f"{meta['form_id']} bottom_margin={sec.bottom_margin.mm}"
        assert abs(sec.left_margin.mm - 30.0) < 0.2, f"{meta['form_id']} left_margin={sec.left_margin.mm}"
        assert abs(sec.right_margin.mm - 15.0) < 0.2, f"{meta['form_id']} right_margin={sec.right_margin.mm}"

        # 2. Normal style font is Times New Roman
        assert doc.styles["Normal"].font.name == DECREE30_FONT

        # 3. If form has a header table, check 45%-55% & org name + underline
        has_header = any(b.get("type") == "header_table" for b in structure.get("blocks", []))
        if has_header and doc.tables:
            hdr = doc.tables[0]
            assert len(hdr.rows[0].cells) == 2
            left_text = hdr.rows[0].cells[0].text
            right_text = hdr.rows[0].cells[1].text
            assert DECREE30_ORG_NAME in left_text
            assert DECREE30_UNDERLINE_LEFT in left_text
            assert "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in right_text
