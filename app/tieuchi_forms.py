from __future__ import annotations

import copy
import io
import json
import re
from pathlib import Path
from typing import Any, Dict, List, Optional

import docx
import openpyxl
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from app.config import DATA_DIR

DECREE30_FONT = "Times New Roman"
DECREE30_ORG_PARENT = "UBND PHƯỜNG LANG BIANG – ĐÀ LẠT"
DECREE30_ORG_NAME = "TRẠM Y TẾ PHƯỜNG LANG BIANG – ĐÀ LẠT"
DECREE30_UNDERLINE_LEFT = "──────────"
DECREE30_UNDERLINE_RIGHT = "──────────────"
_DASH_LINE_RE = re.compile(r"^[—–\-_─━=]{3,}$")
_STATION_NAME_RE = re.compile(
    r"^(?:TRẠM\s+Y\s+TẾ|TYT)\s+PHƯỜNG\s+LANG\s*BIANG(?:\s*[-–—]\s*ĐÀ\s*LẠT)?$",
    re.IGNORECASE,
)
_PARENT_ORG_RE = re.compile(
    r"^UBND\s+PHƯỜNG\s+LANG\s*BIANG(?:\s*[-–—]\s*ĐÀ\s*LẠT)?$",
    re.IGNORECASE,
)

TIEUCHI_TEMPLATES_DIR = DATA_DIR / "tieuchi_templates"
SUPPORTED_EXTS = {".docx", ".pdf", ".xlsx"}

TC14_GROUP_LABELS = {
    "TTB 2027": "Biểu mẫu chung (TTB 2027)",
    "Ly_Lich_Rieng_Tung_Thiet_Bi": "Lý lịch riêng từng thiết bị",
    "SOP_Rieng_Tung_Thiet_Bi 2027": "Quy trình vận hành chuẩn (SOP)",
    "So_Theo_Doi_BM_TC14_10  2027": "Sổ theo dõi sử dụng (BM-TC14-10)",
    "HỒ SƠ TTB LANGBIANG-ĐÀ LẠT": "Hồ sơ TTB Langbiang - Đà Lạt (PDF)",
    "root_docs": "Văn bản pháp lý & Kiểm kê 2026",
}

TC14_GROUP_ORDER = {
    "TTB 2027": 1,
    "Ly_Lich_Rieng_Tung_Thiet_Bi": 2,
    "SOP_Rieng_Tung_Thiet_Bi 2027": 3,
    "So_Theo_Doi_BM_TC14_10  2027": 4,
    "HỒ SƠ TTB LANGBIANG-ĐÀ LẠT": 5,
    "root_docs": 6,
}


def _slugify(text: str) -> str:
    s = re.sub(r"[^a-zA-Z0-9]+", "_", text).strip("_")
    return s.lower()


def _extract_code_and_title(rel_path: Path, criterion: str) -> tuple[str, str]:
    stem = rel_path.stem
    ext = rel_path.suffix.lower()
    parts = rel_path.parts
    folder = parts[0] if len(parts) > 1 else ""

    # Try to find BM-TC14-XX or BM_TC14_XX or BM-TC16-XX
    m = re.search(r"BM[-_]TC(\d+)[-_](\d+)", stem, re.IGNORECASE)
    if m:
        code = f"BM-TC{m.group(1)}-{m.group(2)}"
    elif folder == "Ly_Lich_Rieng_Tung_Thiet_Bi":
        num = stem.split("_")[0]
        code = f"LL-TTBYT-{num}"
    elif folder == "SOP_Rieng_Tung_Thiet_Bi 2027":
        num = stem.split("_")[0]
        code = f"SOP-TTBYT-{num}"
    elif folder == "So_Theo_Doi_BM_TC14_10  2027":
        num = stem.split("_")[0]
        code = f"BM-TC14-10-{num}"
    elif ext == ".pdf":
        code = "PDF"
    elif ext == ".xlsx":
        code = "EXCEL"
    else:
        code = f"{criterion.upper()}-{stem[:8]}"

    # Clean human-readable fallback title from filename
    clean = re.sub(r"^\d+_", "", stem)
    clean = re.sub(r"_?BM[-_]TC\d+[-_]\d+_?", " ", clean, flags=re.IGNORECASE)
    clean = clean.replace("_", " ").strip()
    return code, clean or stem


def discover_forms(criterion: Optional[str] = None) -> List[Dict[str, Any]]:
    """Discover all .docx, .pdf, and .xlsx files under data/tieuchi_templates/{tc14,tc16}."""
    criteria = [criterion] if criterion in ("tc14", "tc16") else ["tc14", "tc16"]
    items: List[Dict[str, Any]] = []

    for crit in criteria:
        root = TIEUCHI_TEMPLATES_DIR / crit
        if not root.exists():
            continue
        all_files = [p for p in root.rglob("*") if p.is_file() and p.suffix.lower() in SUPPORTED_EXTS]
        files = sorted(all_files, key=lambda p: (
            TC14_GROUP_ORDER.get(
                p.relative_to(root).parts[0] if len(p.relative_to(root).parts) > 1 else "root_docs",
                99,
            ) if crit == "tc14" else 0,
            str(p.relative_to(root)).lower(),
        ))
        for p in files:
            rel = p.relative_to(root)
            folder = rel.parts[0] if len(rel.parts) > 1 else ""
            if crit == "tc14":
                group_key = folder or "root_docs"
                group_label = TC14_GROUP_LABELS.get(group_key, folder or "Văn bản pháp lý & Kiểm kê 2026")
            else:
                group_key = "tc16_main"
                group_label = "Biểu mẫu Chỉ tiêu 16 - Bảo dưỡng"

            code, fallback_title = _extract_code_and_title(rel, crit)
            ext = p.suffix.lower().lstrip(".")
            form_id = f"{crit}__{_slugify(str(rel.with_suffix('')))}"

            items.append({
                "form_id": form_id,
                "criterion": crit,
                "code": code,
                "title": fallback_title,
                "file_type": ext,
                "group_key": group_key,
                "group_label": group_label,
                "filename": p.name,
                "rel_path": str(rel).replace("\\", "/"),
                "template_path": str(p),
            })
    return items


def get_form_meta(form_id: str) -> Optional[Dict[str, Any]]:
    for item in discover_forms():
        if item["form_id"] == form_id:
            return item
    return None


def _get_paragraph_alignment(para: docx.text.paragraph.Paragraph) -> str:
    al = para.alignment
    if al is None:
        return "left"
    name = str(al).lower()
    if "center" in name:
        return "center"
    if "right" in name:
        return "right"
    if "justify" in name:
        return "justify"
    return "left"


def _is_paragraph_bold(para: docx.text.paragraph.Paragraph) -> bool:
    runs = [r for r in para.runs if r.text.strip()]
    if not runs:
        return False
    bold_count = sum(1 for r in runs if r.bold)
    return bold_count >= max(1, len(runs) * 0.6)


def _is_paragraph_italic(para: docx.text.paragraph.Paragraph) -> bool:
    runs = [r for r in para.runs if r.text.strip()]
    if not runs:
        return False
    italic_count = sum(1 for r in runs if r.italic)
    return italic_count >= max(1, len(runs) * 0.6)


def parse_docx_to_structure(docx_path: Path) -> Dict[str, Any]:
    """Parse a .docx template into an ordered list of editable blocks (paragraphs & tables)."""
    doc = docx.Document(str(docx_path))

    para_map = {p._p: idx for idx, p in enumerate(doc.paragraphs)}
    table_map = {t._tbl: idx for idx, t in enumerate(doc.tables)}
    total_tables = len(doc.tables)

    blocks: List[Dict[str, Any]] = []
    doc_title = ""

    for child in doc.element.body:
        tag = child.tag
        if tag == qn("w:p"):
            p_idx = para_map.get(child)
            if p_idx is None:
                continue
            para = doc.paragraphs[p_idx]
            text = para.text
            if not text.strip():
                continue
            align = _get_paragraph_alignment(para)
            bold = _is_paragraph_bold(para)
            italic = _is_paragraph_italic(para)
            if not doc_title and len(text.strip()) > 3:
                doc_title = text.strip()
            blocks.append({
                "type": "paragraph",
                "index": p_idx,
                "text": text,
                "align": align,
                "bold": bold,
                "italic": italic,
            })
        elif tag == qn("w:tbl"):
            t_idx = table_map.get(child)
            if t_idx is None:
                continue
            tbl = doc.tables[t_idx]
            rows: List[List[str]] = []
            for row in tbl.rows:
                rows.append([cell.text.strip() for cell in row.cells])

            num_rows = len(rows)
            num_cols = len(rows[0]) if num_rows > 0 else 0
            flat_text = " ".join(" ".join(r) for r in rows).upper()

            role = "data"
            if t_idx == 0 and num_rows <= 2 and num_cols == 2 and (
                "CỘNG HÒA" in flat_text or "UBND" in flat_text or "TRẠM Y TẾ" in flat_text
            ):
                role = "header"
            elif t_idx == total_tables - 1 and num_rows <= 2 and num_cols in (2, 3) and (
                "KÝ" in flat_text or "GIÁM ĐỐC" in flat_text or "PHỤ TRÁCH" in flat_text or "NGƯỜI SOẠN" in flat_text
            ):
                role = "signature"

            # Detect key-value table (2 columns where col 0 ends with ':')
            is_key_value = False
            header_rows = 1
            if role == "data" and num_cols == 2 and num_rows >= 2:
                colon_count = sum(1 for r in rows if r[0].strip().endswith(":"))
                if colon_count >= max(1, num_rows // 2):
                    is_key_value = True
                    header_rows = 0

            # Detect merged banner row 0 (all cells identical in row 0, e.g., So_Theo_Doi_BM_TC14_10)
            if role == "data" and not is_key_value and num_rows >= 2 and num_cols >= 3:
                if len(set(rows[0])) == 1 and rows[0][0]:
                    header_rows = 2

            blocks.append({
                "type": "table",
                "index": t_idx,
                "role": role,
                "is_key_value": is_key_value,
                "header_rows": header_rows,
                "rows": rows,
            })

    result = {
        "doc_title": doc_title,
        "blocks": blocks,
    }
    return normalize_decree30_structure(result)


def _normalize_header_left_cell(text: str) -> str:
    raw_lines = [ln.strip() for ln in (text or "").splitlines() if ln.strip()]
    if not raw_lines:
        return text
    out: List[str] = []
    i = 0
    while i < len(raw_lines):
        ln = raw_lines[i]
        if _PARENT_ORG_RE.match(ln):
            out.append(DECREE30_ORG_PARENT)
        elif _STATION_NAME_RE.match(ln):
            out.append(DECREE30_ORG_NAME)
            # Ensure short centered underline immediately below station name
            if i + 1 < len(raw_lines) and _DASH_LINE_RE.match(raw_lines[i + 1]):
                out.append(DECREE30_UNDERLINE_LEFT)
                i += 1
            else:
                out.append(DECREE30_UNDERLINE_LEFT)
        elif _DASH_LINE_RE.match(ln):
            out.append(DECREE30_UNDERLINE_LEFT)
        else:
            out.append(ln)
        i += 1
    return "\n".join(out)


def _normalize_header_right_cell(text: str) -> str:
    raw_lines = [ln.strip() for ln in (text or "").splitlines() if ln.strip()]
    if not raw_lines:
        return text
    out: List[str] = []
    for ln in raw_lines:
        upper = ln.upper()
        if "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in upper:
            out.append("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")
        elif "ĐỘC LẬP" in upper and "HẠNH PHÚC" in upper:
            out.append("Độc lập – Tự do – Hạnh phúc")
        elif _DASH_LINE_RE.match(ln):
            out.append(DECREE30_UNDERLINE_RIGHT)
        else:
            out.append(ln)
    return "\n".join(out)


def normalize_decree30_structure(structure: Dict[str, Any]) -> Dict[str, Any]:
    """Normalize header tables in parsed/saved structure to comply with Decree 30/2020/NĐ-CP."""
    if not isinstance(structure, dict):
        return structure
    blocks = structure.get("blocks")
    if not isinstance(blocks, list):
        return structure
    for blk in blocks:
        if blk.get("type") == "table" and blk.get("role") == "header":
            rows = blk.get("rows") or []
            if rows and len(rows[0]) >= 2:
                rows[0][0] = _normalize_header_left_cell(str(rows[0][0]))
                rows[0][1] = _normalize_header_right_cell(str(rows[0][1]))
    return structure


def apply_doc_date_to_structure(
    structure: Dict[str, Any],
    doc_date: str = "",
    fiscal_year: Optional[int] = None,
) -> Dict[str, Any]:
    """Sync the place/date line in header tables with doc_date (YYYY-MM-DD) or fiscal_year."""
    if not isinstance(structure, dict):
        return structure
    blocks = structure.get("blocks")
    if not isinstance(blocks, list):
        return structure

    target_line: Optional[str] = None
    if doc_date and doc_date.strip():
        m = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", doc_date.strip())
        if m:
            target_line = f"Lang Biang – Đà Lạt, ngày {m.group(3)} tháng {m.group(2)} năm {m.group(1)}"

    for blk in blocks:
        if blk.get("type") == "table" and blk.get("role") == "header":
            rows = blk.get("rows") or []
            if rows and len(rows[0]) >= 2:
                lines = [ln.strip() for ln in str(rows[0][1]).splitlines() if ln.strip()]
                new_lines: List[str] = []
                for ln in lines:
                    if "ngày" in ln.lower() and "tháng" in ln.lower() and "năm" in ln.lower():
                        if target_line:
                            new_lines.append(target_line)
                        elif fiscal_year is not None:
                            new_lines.append(re.sub(r"năm\s+\d{4}", f"năm {fiscal_year}", ln, flags=re.IGNORECASE))
                        else:
                            new_lines.append(ln)
                    else:
                        new_lines.append(ln)
                rows[0][1] = "\n".join(new_lines)
    return structure


def _set_paragraph_text_preserve_format(para: docx.text.paragraph.Paragraph, new_text: str) -> None:
    if para.runs:
        para.runs[0].text = new_text
        for r in para.runs[1:]:
            r.text = ""
    else:
        para.text = new_text


def _set_cell_text_preserve_format(cell: docx.table._Cell, new_text: str) -> None:
    lines = new_text.split("\n")
    if not cell.paragraphs:
        cell.text = new_text
        return
    # Update first paragraph, clear extra paragraphs if any, or join with newline in first run
    first_para = cell.paragraphs[0]
    _set_paragraph_text_preserve_format(first_para, lines[0])
    # Remove extra paragraphs beyond what we need or update them
    for extra_p in cell.paragraphs[1:]:
        p_el = extra_p._element
        p_el.getparent().remove(p_el)
    for line in lines[1:]:
        new_p = cell.add_paragraph()
        if first_para.runs:
            src_r = first_para.runs[0]
            r = new_p.add_run(line)
            r.bold = src_r.bold
            r.italic = src_r.italic
            r.font.name = src_r.font.name
            r.font.size = src_r.font.size
            if src_r.font.color and src_r.font.color.rgb:
                r.font.color.rgb = src_r.font.color.rgb
        else:
            new_p.text = line


def _set_run_font_times_new_roman(run: docx.text.run.Run) -> None:
    run.font.name = DECREE30_FONT
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), DECREE30_FONT)
    rFonts.set(qn("w:hAnsi"), DECREE30_FONT)
    rFonts.set(qn("w:cs"), DECREE30_FONT)
    rFonts.set(qn("w:eastAsia"), DECREE30_FONT)


def _apply_decree30_page_and_font(doc: docx.Document) -> None:
    """Apply Decree 30/2020/NĐ-CP page margins (top 20mm, bottom 20mm, left 30mm, right 15mm) and Times New Roman."""
    for section in doc.sections:
        section.top_margin = Mm(20)
        section.bottom_margin = Mm(20)
        section.left_margin = Mm(30)
        section.right_margin = Mm(15)

    try:
        normal_style = doc.styles["Normal"]
        normal_style.font.name = DECREE30_FONT
        rPr = normal_style.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rFonts.set(qn(attr), DECREE30_FONT)
    except Exception:
        pass

    for para in doc.paragraphs:
        for run in para.runs:
            _set_run_font_times_new_roman(run)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        _set_run_font_times_new_roman(run)


def _set_table_borderless_fixed_45_55(tbl: docx.table.Table, usable_width_emu: int) -> None:
    """Format header table as borderless 2-column fixed layout with 45% - 55% column widths."""
    tblPr = tbl._tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl._tbl.insert(0, tblPr)

    # Full width (100% = 5000 pct)
    for old in tblPr.findall(qn("w:tblW")):
        tblPr.remove(old)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), "5000")
    tblW.set(qn("w:type"), "pct")
    tblPr.append(tblW)

    # Fixed layout
    for old in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(old)
    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    # Remove all borders
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    tblBorders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "none")
        b.set(qn("w:sz"), "0")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "auto")
        tblBorders.append(b)
    tblPr.append(tblBorders)

    # Minimal cell margins so single-line motto & date never wrap
    for old in tblPr.findall(qn("w:tblCellMar")):
        tblPr.remove(old)
    tblCellMar = OxmlElement("w:tblCellMar")
    for side, val in (("top", "0"), ("bottom", "0"), ("left", "30"), ("right", "30")):
        m = OxmlElement(f"w:{side}")
        m.set(qn("w:w"), val)
        m.set(qn("w:type"), "dxa")
        tblCellMar.append(m)
    tblPr.append(tblCellMar)

    # Update tblGrid widths (dxa: 1 inch = 914400 EMU = 1440 dxa -> 1 dxa = 635 EMU)
    total_dxa = max(1000, int(round(usable_width_emu / 635)))
    left_dxa = int(round(total_dxa * 0.45))
    right_dxa = total_dxa - left_dxa

    tblGrid = tbl._tbl.find(qn("w:tblGrid"))
    if tblGrid is not None:
        tbl._tbl.remove(tblGrid)
    tblGrid = OxmlElement("w:tblGrid")
    for w_dxa in (left_dxa, right_dxa):
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w_dxa))
        tblGrid.append(gc)
    tblPr.addnext(tblGrid)

    for row in tbl.rows:
        if len(row.cells) >= 2:
            for cell, pct_val, dxa_val in (
                (row.cells[0], "2250", left_dxa),
                (row.cells[1], "2750", right_dxa),
            ):
                tcPr = cell._tc.get_or_add_tcPr()
                for old in tcPr.findall(qn("w:tcW")):
                    tcPr.remove(old)
                tcW = OxmlElement("w:tcW")
                tcW.set(qn("w:w"), pct_val)
                tcW.set(qn("w:type"), "pct")
                tcPr.append(tcW)


def _format_decree30_header_cell(cell: docx.table._Cell, text: str, is_right: bool) -> None:
    """Write and format Decree 30/2020/NĐ-CP header cell paragraphs."""
    lines = [ln.strip() for ln in (text or "").splitlines() if ln.strip()]
    # Clear existing paragraphs
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    first_p = cell.paragraphs[0]
    first_p.text = ""

    for idx, line in enumerate(lines):
        p = first_p if idx == 0 else cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.1

        run = p.add_run(line)
        _set_run_font_times_new_roman(run)
        upper = line.upper()

        if not is_right:
            if _PARENT_ORG_RE.match(line):
                run.bold = False
                run.font.size = Pt(11)
            elif _STATION_NAME_RE.match(line) or line == DECREE30_ORG_NAME:
                run.bold = True
                run.font.size = Pt(11)
            elif _DASH_LINE_RE.match(line):
                run.bold = True
                run.font.size = Pt(10)
                p.paragraph_format.space_after = Pt(2)
            elif upper.startswith("MÃ HIỆU"):
                run.italic = True
                run.bold = False
                run.font.size = Pt(10.5)
            else:
                run.bold = False
                run.font.size = Pt(11)
        else:
            if "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in upper:
                run.bold = True
                run.font.size = Pt(11.5)
            elif "ĐỘC LẬP" in upper and "HẠNH PHÚC" in upper:
                run.bold = True
                run.font.size = Pt(12)
            elif _DASH_LINE_RE.match(line):
                run.bold = True
                run.font.size = Pt(10)
                p.paragraph_format.space_after = Pt(3)
            else:
                # Date & place line (e.g. Lang Biang – Đà Lạt, ngày .... tháng .... năm 2026)
                run.italic = True
                run.bold = False
                run.font.size = Pt(11.5)


def export_structure_to_docx(template_path: Path, structure: Dict[str, Any]) -> bytes:
    """Apply edited structure back onto the original .docx template, enforcing Decree 30/2020/NĐ-CP formatting."""
    structure = normalize_decree30_structure(copy.deepcopy(structure))
    doc = docx.Document(str(template_path))
    blocks = structure.get("blocks", [])

    # Apply standard Decree 30/2020/NĐ-CP margins first so usable width is accurate
    for section in doc.sections:
        section.top_margin = Mm(20)
        section.bottom_margin = Mm(20)
        section.left_margin = Mm(30)
        section.right_margin = Mm(15)

    sec0 = doc.sections[0]
    usable_width_emu = int(sec0.page_width - sec0.left_margin - sec0.right_margin)

    for blk in blocks:
        btype = blk.get("type")
        idx = blk.get("index")
        if btype == "paragraph" and isinstance(idx, int) and 0 <= idx < len(doc.paragraphs):
            new_text = blk.get("text", "")
            para = doc.paragraphs[idx]
            if para.text != new_text:
                _set_paragraph_text_preserve_format(para, new_text)

        elif btype == "table" and isinstance(idx, int) and 0 <= idx < len(doc.tables):
            tbl = doc.tables[idx]
            new_rows: List[List[str]] = blk.get("rows", [])
            if not new_rows:
                continue

            if blk.get("role") == "header" and len(new_rows[0]) >= 2 and len(tbl.rows) >= 1 and len(tbl.rows[0].cells) >= 2:
                _set_table_borderless_fixed_45_55(tbl, usable_width_emu)
                _format_decree30_header_cell(tbl.rows[0].cells[0], str(new_rows[0][0]), is_right=False)
                _format_decree30_header_cell(tbl.rows[0].cells[1], str(new_rows[0][1]), is_right=True)
                continue

            cur_count = len(tbl.rows)
            target_count = len(new_rows)

            # Add rows by cloning last row XML if user added rows
            if target_count > cur_count and cur_count > 0:
                template_tr = tbl.rows[-1]._tr
                for _ in range(target_count - cur_count):
                    new_tr = copy.deepcopy(template_tr)
                    tbl._tbl.append(new_tr)
            # Remove extra rows if user deleted rows
            elif target_count < cur_count:
                for r_i in range(cur_count - 1, target_count - 1, -1):
                    tr = tbl.rows[r_i]._tr
                    tbl._tbl.remove(tr)

            # Populate cells
            for r_i, row_vals in enumerate(new_rows):
                if r_i >= len(tbl.rows):
                    break
                row_cells = tbl.rows[r_i].cells
                seen_tc = set()
                for c_i, cell in enumerate(row_cells):
                    if id(cell._tc) in seen_tc:
                        continue
                    seen_tc.add(id(cell._tc))
                    if c_i < len(row_vals):
                        new_val = str(row_vals[c_i])
                        if cell.text.strip() != new_val.strip():
                            _set_cell_text_preserve_format(cell, new_val)

    _apply_decree30_page_and_font(doc)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def parse_xlsx_to_structure(xlsx_path: Path) -> Dict[str, Any]:
    """Parse an Excel .xlsx workbook into editable table blocks (one per sheet)."""
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    blocks: List[Dict[str, Any]] = []
    for idx, sheet_name in enumerate(wb.sheetnames):
        ws = wb[sheet_name]
        raw_rows: List[List[str]] = []
        max_col = 0
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else str(v) for v in row]
            if any(v.strip() for v in vals):
                # Trim trailing empty cells
                while vals and not vals[-1].strip():
                    vals.pop()
                max_col = max(max_col, len(vals))
                raw_rows.append(vals)
        if not raw_rows or max_col == 0:
            continue
        # Pad rows to uniform column count
        padded = [r + [""] * (max_col - len(r)) for r in raw_rows]
        blocks.append({
            "type": "paragraph",
            "index": -1,
            "text": f"Sheet: {sheet_name}",
            "align": "left",
            "bold": True,
            "italic": False,
        })
        blocks.append({
            "type": "table",
            "index": idx,
            "sheet_name": sheet_name,
            "role": "data",
            "is_key_value": False,
            "header_rows": 1,
            "rows": padded,
        })
    return {
        "doc_title": xlsx_path.stem,
        "blocks": blocks,
    }


def export_structure_to_xlsx(template_path: Path, structure: Dict[str, Any]) -> bytes:
    """Export edited Excel structure to .xlsx bytes."""
    wb = openpyxl.Workbook()
    first = True
    for blk in structure.get("blocks", []):
        if blk.get("type") != "table":
            continue
        sheet_name = str(blk.get("sheet_name") or f"Sheet{blk.get('index', 0) + 1}")[:31]
        if first:
            ws = wb.active
            ws.title = sheet_name
            first = False
        else:
            ws = wb.create_sheet(title=sheet_name)
        for row in blk.get("rows", []):
            ws.append(row)
    if first:
        return template_path.read_bytes()
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def parse_form_file(meta: Dict[str, Any]) -> Dict[str, Any]:
    ft = meta.get("file_type", "docx")
    path = Path(meta["template_path"])
    if ft == "docx":
        return parse_docx_to_structure(path)
    if ft == "xlsx":
        return parse_xlsx_to_structure(path)
    return {"doc_title": meta["title"], "blocks": []}


def seed_all_tieuchi_forms(conn, now_str: str) -> int:
    """Pre-seed all TC14 & TC16 .docx and .xlsx forms into tieuchi_forms if not already present."""
    catalog = discover_forms()
    existing = {r["form_id"] for r in conn.execute("SELECT form_id FROM tieuchi_forms").fetchall()}
    inserted = 0
    for meta in catalog:
        if meta["form_id"] in existing:
            continue
        if meta["file_type"] not in ("docx", "xlsx"):
            continue
        data = parse_form_file(meta)
        conn.execute(
            """
            INSERT INTO tieuchi_forms (
                form_id, criterion, code, title, group_key, group_label, rel_path, data_json, updated_by, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                meta["form_id"],
                meta["criterion"],
                meta["code"],
                meta["title"],
                meta["group_key"],
                meta["group_label"],
                meta["rel_path"],
                json.dumps(data, ensure_ascii=False),
                "system_seed",
                now_str,
            ),
        )
        inserted += 1
    return inserted
