"""
format_docx.py
==============
Công cụ chuẩn hóa định dạng toàn diện cho tài liệu Microsoft Word (.docx) có sẵn
theo nguyên tắc chỉ định dạng, không sửa đổi nội dung văn bản gốc:
- Khổ giấy A4, lề chuẩn vn-standard (giữ nguyên hướng trang Ngang nếu có)
- Đồng bộ font chữ Unicode 4 vùng (ascii, hAnsi, cs, eastAsia), xóa theme font ẩn
- Tự động nhận diện và gắn Style Heading 1/2/3 (<w:caps/>, tự tạo Style nếu file gốc thiếu),
  chuẩn hóa TOC 1–3, TableofFigures & chú thích SEQ, tự động sang trang mục lớn (--section-page-break)
- Bảo vệ trang bìa (Title/Subtitle, khung viền offsetFrom='page', neo ngày tháng cuối bìa) và danh sách
- Bảng màu cơ bản 4 màu (#000000, #808080, #F2F2F2, #FFFFFF), tự trung hòa màu nổi về bảng màu cơ bản
- Chuẩn hóa bảng dữ liệu khớp bề rộng vùng in của từng section (tblHeader, cantSplit)
- Co giãn ảnh tràn lề giữ tỷ lệ, tách ngắt dòng mềm (\\n / <w:br/>) trong đoạn căn đều
- Giữ nguyên Header/Footer tùy chỉnh có sẵn; mặc định đánh số La Mã tiền nội dung & Ả Rập nội dung
  chính, hỗ trợ --page-number-style (vn-footer|nd30|thesis), 6 vị trí, 5 định dạng và xuất PDF (--pdf)
- Tự động kiểm tra cấu trúc (audit) sau khi xuất file và dự phòng Python thuần đầy đủ (stdlib_fallback.py)

Cách dùng:
    python3 format_docx.py tai_lieu.docx --inspect
    python3 format_docx.py tai_lieu.docx -o tai_lieu_formatted.docx --preset vn-standard
    python3 format_docx.py tai_lieu.docx --page-number-style nd30
"""

import argparse
import copy
import json
import os
import re
import shutil
import subprocess
import sys
from typing import Any, Dict, List, Optional, Tuple

_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
if _THIS_DIR not in sys.path:
    sys.path.insert(0, _THIS_DIR)

from report_presets import (
    PAGE_NUMBER_FORMATS,
    PAGE_NUMBER_POSITIONS,
    PAGE_NUMBER_STYLES,
    ReportPreset,
    apply_preset_overrides,
    compute_cover_section_margins_cm,
    compute_section_page_plans,
    detect_single_section_cover,
    get_preset,
    is_cover_location_date,
    is_frontmatter_heading_text,
    is_grayscale_hex,
    is_major_unnumbered_heading,
    is_non_indented_list_like,
    paragraph_page_break_flags,
    parse_margins,
)

try:
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    from docx_helpers import (
        clear_section_header_footer,
        collapse_empty_paragraph,
        compute_smart_col_widths,
        configure_document_styles,
        configure_page_setup,
        enable_update_fields_on_open,
        extract_pg_border_info,
        format_data_table,
        get_section_pg_num_type,
        hf_part_has_content,
        inspect_hf_part,
        is_borderless_layout_table,
        neutralize_element_colors_to_mono,
        remove_paragraph_bottom_border,
        run_effective_color_hex,
        section_is_landscape,
        set_paragraph_bottom_border,
        set_paragraph_bottom_frame,
        set_paragraph_page_break_before,
        set_run_font,
        set_section_pg_num_type,
        set_table_fixed_widths,
        setup_header_footer,
        sync_existing_header_footer_fonts,
    )
    HAS_PYTHON_DOCX = True
except ImportError:
    HAS_PYTHON_DOCX = False

MONOSPACE_FONTS = {
    "consolas", "courier new", "courier", "cascadia code", "cascadia mono",
    "fira code", "jetbrains mono", "source code pro", "menlo", "monaco",
}

CAPTION_RE = re.compile(
    r"^(?:Hình|Figure|Bảng|Table)(?:\s+\d+(?:\.\d+)*\s*(?:[:.\-]\s*|\s+)|(?:\s*[:.]))\S.+",
    re.IGNORECASE,
)
EXCLUDE_HEADING_RE = re.compile(
    r"^(Hình|Figure|Bảng|Table|Ghi chú|Lưu ý|Chú thích|Nguồn|Source|Tài liệu)\b",
    re.IGNORECASE,
)
H1_TEXT_RE = re.compile(
    r"^(?:CHƯƠNG|PHẦN|CHAPTER|PART)\s+[\dIVXLCDM]+(?:[:.\-\s].*)?$|"
    r"^(?:[IVXLCDM]+|\d+)\.\s+\S+.*$",
    re.IGNORECASE,
)
H2_TEXT_RE = re.compile(r"^\d+\.\d+\.?\s+\S+.*$")
H3_TEXT_RE = re.compile(r"^\d+\.\d+\.\d+\.?\s+\S+.*$")


WEB_SANDBOX_UPLOAD_DIRS = ("/mnt/data", "/mnt/user-data/uploads")
WEB_SANDBOX_OUTPUT_DIRS = ("/mnt/user-data/outputs",)


def _resolve_input_path(input_path: str) -> str:
    """Tìm file .docx đầu vào (hỗ trợ cả đường dẫn trực tiếp lẫn thư mục upload của AI Web)."""
    direct = os.path.abspath(input_path)
    if os.path.exists(direct):
        return direct
    if not os.path.isabs(input_path):
        basename = os.path.basename(input_path)
        for candidate_dir in WEB_SANDBOX_UPLOAD_DIRS:
            for candidate in (os.path.join(candidate_dir, input_path), os.path.join(candidate_dir, basename)):
                if os.path.exists(candidate):
                    return candidate
    raise FileNotFoundError(f"Không tìm thấy file: {direct}")


def _resolve_default_output_path(in_abs: str) -> str:
    """Chọn đường dẫn xuất mặc định an toàn (tự chuyển sang thư mục outputs hoặc cwd nếu thư mục gốc chỉ đọc)."""
    in_dir = os.path.dirname(in_abs)
    stem_name, ext = os.path.splitext(os.path.basename(in_abs))
    out_filename = f"{stem_name}_formatted{ext or '.docx'}"

    norm_in_dir = in_dir.replace("\\", "/").rstrip("/")
    if norm_in_dir.startswith("/mnt/user-data/uploads"):
        for out_dir in WEB_SANDBOX_OUTPUT_DIRS:
            if os.path.isdir(out_dir) and os.access(out_dir, os.W_OK):
                return os.path.join(out_dir, out_filename)

    if os.access(in_dir, os.W_OK):
        return os.path.join(in_dir, out_filename)

    for out_dir in WEB_SANDBOX_OUTPUT_DIRS:
        if os.path.isdir(out_dir) and os.access(out_dir, os.W_OK):
            return os.path.join(out_dir, out_filename)

    return os.path.join(os.getcwd(), out_filename)


def _resolve_engine(engine: str) -> str:
    norm = (engine or "auto").strip().lower()
    if norm not in ("auto", "python-docx", "stdlib"):
        raise ValueError(f"Engine không hợp lệ: '{engine}'. Chọn: auto | python-docx | stdlib")
    if norm == "python-docx" and not HAS_PYTHON_DOCX:
        raise RuntimeError("Đã yêu cầu --engine python-docx nhưng môi trường chưa cài đặt python-docx.")
    if norm == "stdlib" or not HAS_PYTHON_DOCX:
        return "stdlib"
    return "python-docx"


def _is_mono_run(run) -> bool:
    name = (run.font.name or "").strip().lower()
    if name in MONOSPACE_FONTS:
        return True
    rPr = run._r.rPr
    if rPr is not None:
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is not None:
            for attr in ("w:ascii", "w:hAnsi"):
                val = (rFonts.get(qn(attr)) or "").strip().lower()
                if val in MONOSPACE_FONTS:
                    return True
    return False


def _paragraph_has_drawing(paragraph) -> bool:
    el = paragraph._p
    return el.find(".//" + qn("w:drawing")) is not None or el.find(".//" + qn("w:pict")) is not None


def _paragraph_has_field(paragraph) -> bool:
    el = paragraph._p
    return el.find(".//" + qn("w:fldChar")) is not None or el.find(".//" + qn("w:fldSimple")) is not None


def _paragraph_field_instrs(paragraph) -> List[str]:
    el = paragraph._p
    instrs: List[str] = []
    for instr in el.findall(".//" + qn("w:instrText")):
        if instr.text:
            instrs.append(instr.text)
    for fld in el.findall(".//" + qn("w:fldSimple")):
        raw = fld.get(qn("w:instr"))
        if raw:
            instrs.append(raw)
    return instrs


def _paragraph_has_hyperlink(paragraph) -> bool:
    return paragraph._p.find(qn("w:hyperlink")) is not None


def _paragraph_has_numbering(paragraph) -> bool:
    pPr = paragraph._p.pPr
    return pPr is not None and pPr.find(qn("w:numPr")) is not None


def _paragraph_is_list(paragraph) -> bool:
    if _paragraph_has_numbering(paragraph):
        return True
    sname = (paragraph.style.name if paragraph.style else "").strip().lower()
    return "list" in sname or "bullet" in sname


def _paragraph_is_all_bold(paragraph) -> bool:
    has_text = False
    for r in paragraph.runs:
        if r.text.strip():
            has_text = True
            if not r.bold:
                return False
    return has_text


def _detect_heading_level(paragraph) -> Optional[int]:
    """Nhận diện cấp Heading từ style hiện tại hoặc cấu trúc văn bản (bảo vệ Title/Subtitle & list)."""
    sname = (paragraph.style.name if paragraph.style else "").strip().lower()
    if sname in ("title", "subtitle", "tiêu đề", "phụ đề"):
        return None
    if sname in ("heading 1", "tiêu đề 1"):
        return 1
    if sname in ("heading 2", "tiêu đề 2"):
        return 2
    if sname in ("heading 3", "tiêu đề 3"):
        return 3

    text = paragraph.text.strip()
    if not text or len(text) > 140 or "\n" in text:
        return None
    if _paragraph_has_drawing(paragraph) or _paragraph_has_field(paragraph) or _paragraph_is_list(paragraph):
        return None
    if EXCLUDE_HEADING_RE.match(text):
        return None
    if text.endswith((":", ";", ",")):
        return None
    if text[0] in ("•", "-", "*", "–", "+"):
        return None

    is_bold = _paragraph_is_all_bold(paragraph)
    if H3_TEXT_RE.match(text) and is_bold:
        return 3
    if H2_TEXT_RE.match(text) and is_bold:
        return 2
    if H1_TEXT_RE.match(text) and is_bold:
        if re.match(r"^\d+\.\s+", text) and not text.isupper() and len(text) > 70:
            return None
        return 1
    return None


def _map_elements_to_sections(doc) -> Tuple[Dict[object, int], Dict[object, int]]:
    """Ánh xạ từng <w:p> và <w:tbl> trực tiếp trong w:body về chỉ số section chứa nó."""
    p_sec: Dict[object, int] = {}
    tbl_sec: Dict[object, int] = {}
    cur_sec = 0
    body = doc.element.body
    p_tag = qn("w:p")
    tbl_tag = qn("w:tbl")
    pPr_tag = qn("w:pPr")
    sectPr_tag = qn("w:sectPr")

    for child in list(body):
        if child.tag == p_tag:
            p_sec[child] = cur_sec
            pPr = child.find(pPr_tag)
            if pPr is not None and pPr.find(sectPr_tag) is not None:
                cur_sec += 1
        elif child.tag == tbl_tag:
            tbl_sec[child] = cur_sec
    return p_sec, tbl_sec


def _split_soft_breaks_in_paragraph(paragraph) -> int:
    """
    Nếu đoạn đang căn đều (JUSTIFY) và chứa \\n hoặc <w:br/> (không phải ngắt trang),
    tách thành nhiều đoạn riêng biệt để tránh kéo dãn chữ bất thường.
    """
    p_el = paragraph._p
    has_soft_br = False
    for br in p_el.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) in (None, "textWrapping"):
            has_soft_br = True
            break
    has_newline = any("\n" in r.text for r in paragraph.runs)
    if not has_soft_br and not has_newline:
        return 0

    lines: List[List[Tuple[Optional[object], str]]] = [[]]
    for r in paragraph.runs:
        rPr_copy = copy.deepcopy(r._r.rPr) if r._r.rPr is not None else None
        for child in list(r._r):
            tag = child.tag
            if tag == qn("w:t"):
                txt = child.text or ""
                parts = txt.split("\n")
                for p_idx, part in enumerate(parts):
                    if p_idx > 0:
                        lines.append([])
                    if part:
                        lines[-1].append((rPr_copy, part))
            elif tag == qn("w:br"):
                if child.get(qn("w:type")) in (None, "textWrapping"):
                    lines.append([])
            elif tag == qn("w:tab"):
                lines[-1].append((rPr_copy, "\t"))

    non_empty_lines = [ln for ln in lines if any(seg[1].strip() for seg in ln)]
    if len(non_empty_lines) <= 1:
        return 0

    pPr_orig = p_el.find(qn("w:pPr"))
    pPr_template = copy.deepcopy(pPr_orig) if pPr_orig is not None else None
    if pPr_template is not None:
        sect = pPr_template.find(qn("w:sectPr"))
        if sect is not None:
            pPr_template.remove(sect)

    for r_el in list(p_el.findall(qn("w:r"))):
        p_el.remove(r_el)

    def _populate_p(target_p_el, segments: List[Tuple[Optional[object], str]]) -> None:
        for rPr_c, text_val in segments:
            r_el = OxmlElement("w:r")
            if rPr_c is not None:
                r_el.append(copy.deepcopy(rPr_c))
            t_el = OxmlElement("w:t")
            t_el.set(qn("xml:space"), "preserve")
            t_el.text = text_val
            r_el.append(t_el)
            target_p_el.append(r_el)

    _populate_p(p_el, non_empty_lines[0])

    anchor = p_el
    created = 0
    for segs in non_empty_lines[1:]:
        new_p = OxmlElement("w:p")
        if pPr_template is not None:
            new_p.append(copy.deepcopy(pPr_template))
        _populate_p(new_p, segs)
        anchor.addnext(new_p)
        anchor = new_p
        created += 1
    return created


def _clamp_paragraph_images(paragraph, max_width_cm: float) -> int:
    """Thu nhỏ các ảnh vượt quá bề rộng khả dụng, giữ nguyên tỷ lệ khung hình."""
    max_emu = int(round(max_width_cm * 360000))
    resized = 0
    for extent in paragraph._p.findall(".//" + qn("wp:extent")):
        try:
            cx = int(extent.get("cx", "0"))
            cy = int(extent.get("cy", "0"))
        except ValueError:
            continue
        if cx > max_emu and cx > 0:
            scale = max_emu / float(cx)
            new_cx = max_emu
            new_cy = int(round(cy * scale))
            extent.set("cx", str(new_cx))
            extent.set("cy", str(new_cy))
            parent = extent.getparent()
            if parent is not None:
                for a_ext in parent.findall(".//" + qn("a:ext")):
                    try:
                        if int(a_ext.get("cx", "0")) == cx:
                            a_ext.set("cx", str(new_cx))
                            a_ext.set("cy", str(new_cy))
                    except ValueError:
                        pass
            resized += 1
    return resized


def _extract_existing_col_widths_cm(table) -> Optional[List[float]]:
    """Đọc tỷ lệ bề rộng các cột hiện có từ tblGrid (nếu có)."""
    tblGrid = table._tbl.tblGrid
    if tblGrid is None:
        return None
    gridCols = tblGrid.findall(qn("w:gridCol"))
    if not gridCols:
        return None
    widths = []
    for gc in gridCols:
        w = gc.get(qn("w:w"))
        if not w:
            return None
        try:
            widths.append(int(w) * 2.54 / 1440.0)
        except ValueError:
            return None
    if not widths or any(w <= 0 for w in widths):
        return None
    return widths


def audit_docx(docx_path: str, engine: str = "auto") -> Dict[str, Any]:
    """Kiểm tra các lỗi kỹ thuật thường gặp trong file .docx (tràn bảng/ảnh, giãn chữ)."""
    chosen = _resolve_engine(engine)
    if chosen == "stdlib":
        from stdlib_fallback import audit_docx_stdlib
        return audit_docx_stdlib(docx_path)

    doc = docx.Document(docx_path)
    issues: List[str] = []
    p_sec_map, tbl_sec_map = _map_elements_to_sections(doc)

    sections_info = []
    sec_printable_cms: List[float] = []
    sec_printable_dxas: List[int] = []
    for idx, sec in enumerate(doc.sections):
        pw_cm = round((sec.page_width or 0) * 2.54 / 914400.0, 2)
        ph_cm = round((sec.page_height or 0) * 2.54 / 914400.0, 2)
        ml_cm = round((sec.left_margin or 0) * 2.54 / 914400.0, 2)
        mr_cm = round((sec.right_margin or 0) * 2.54 / 914400.0, 2)
        printable_cm = round(pw_cm - ml_cm - mr_cm, 2)
        printable_dxa = int(round(printable_cm * 1440.0 / 2.54))
        sec_printable_cms.append(printable_cm)
        sec_printable_dxas.append(printable_dxa)
        sections_info.append({
            "section": idx,
            "orientation": "landscape" if section_is_landscape(sec) else "portrait",
            "page_cm": f"{pw_cm}x{ph_cm}",
            "printable_cm": printable_cm,
        })

    justify_newlines = 0
    heading_counts = {"Heading 1": 0, "Heading 2": 0, "Heading 3": 0}
    oversized_images = 0

    for p in doc.paragraphs:
        sname = p.style.name if p.style else ""
        if sname in heading_counts:
            heading_counts[sname] += 1
        if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
            has_br = any(
                br.get(qn("w:type")) in (None, "textWrapping")
                for br in p._p.findall(".//" + qn("w:br"))
            )
            if "\n" in p.text or has_br:
                justify_newlines += 1

        sec_idx = p_sec_map.get(p._p, max(0, len(sec_printable_cms) - 1))
        sec_p_cm = sec_printable_cms[sec_idx] if sec_idx < len(sec_printable_cms) else 16.0
        max_emu = int(round(sec_p_cm * 360000))
        for ext in p._p.findall(".//" + qn("wp:extent")):
            try:
                cx = int(ext.get("cx", "0"))
                if cx > max_emu + 18000:
                    oversized_images += 1
            except ValueError:
                pass

    if justify_newlines > 0:
        issues.append(f"Có {justify_newlines} đoạn văn căn đều (JUSTIFY) chứa ngắt dòng mềm (\\n hoặc <w:br/>).")
    if oversized_images > 0:
        issues.append(f"Có {oversized_images} hình ảnh vượt quá bề rộng vùng in.")

    overflow_tables = 0
    for tbl in doc.tables:
        sec_idx = tbl_sec_map.get(tbl._tbl, max(0, len(sec_printable_dxas) - 1))
        sec_dxa = sec_printable_dxas[sec_idx] if sec_idx < len(sec_printable_dxas) else 0
        tblPr = tbl._tbl.tblPr
        tblW = tblPr.find(qn("w:tblW")) if tblPr is not None else None
        if tblW is not None and tblW.get(qn("w:type")) == "dxa" and sec_dxa > 0:
            try:
                w_dxa = int(tblW.get(qn("w:w"), "0"))
                if w_dxa > sec_dxa + 60:
                    overflow_tables += 1
            except ValueError:
                pass
    if overflow_tables > 0:
        issues.append(f"Có {overflow_tables} bảng có bề rộng vượt quá vùng in khả dụng.")

    return {
        "sections": sections_info,
        "headings": heading_counts,
        "tables_total": len(doc.tables),
        "issues": issues,
        "passed": len(issues) == 0,
    }


def inspect_docx(docx_path: str, engine: str = "auto") -> Dict[str, Any]:
    """Phân tích cấu trúc, font chữ, section và đề xuất preset cho file .docx."""
    in_abs = _resolve_input_path(docx_path)

    chosen = _resolve_engine(engine)
    if chosen == "stdlib":
        from stdlib_fallback import inspect_docx_stdlib
        return inspect_docx_stdlib(in_abs)

    doc = docx.Document(in_abs)
    fonts_used = set()
    sample_headings: List[str] = []
    non_empty = 0
    detected_headings = 0
    title_subtitle = 0
    list_paragraphs = 0
    sample_texts: List[str] = []

    for p in doc.paragraphs:
        txt = p.text.strip()
        if txt:
            non_empty += 1
            if len(sample_texts) < 40:
                sample_texts.append(txt)
        sname = (p.style.name if p.style else "").strip().lower()
        if sname in ("title", "subtitle", "tiêu đề", "phụ đề"):
            title_subtitle += 1
        if _paragraph_is_list(p):
            list_paragraphs += 1
        hl = _detect_heading_level(p)
        if hl:
            detected_headings += 1
            if len(sample_headings) < 8:
                sample_headings.append(f"H{hl}: {txt[:80]}")
        for r in p.runs:
            if r.font.name:
                fonts_used.add(r.font.name)
            rPr = r._r.rPr
            rFonts = rPr.find(qn("w:rFonts")) if rPr is not None else None
            if rFonts is not None:
                val = rFonts.get(qn("w:ascii")) or rFonts.get(qn("w:hAnsi"))
                if val:
                    fonts_used.add(val)

    for tbl in doc.tables:
        for row in tbl.rows[:3]:
            for cell in row.cells:
                ct = cell.text.strip()
                if ct and len(sample_texts) < 50:
                    sample_texts.append(ct)

    audit = audit_docx(in_abs, engine=chosen)
    sec_details = []
    has_any_header = False
    has_any_footer = False
    for idx, sec in enumerate(doc.sections):
        hdr_state, hdr_has_pn, h_txt = inspect_hf_part(sec.header)
        ftr_state, ftr_has_pn, f_txt = inspect_hf_part(sec.footer)
        pg_fmt, pg_start = get_section_pg_num_type(sec)
        if hdr_state != "empty":
            has_any_header = True
        if ftr_state != "empty":
            has_any_footer = True
        base_info = audit["sections"][idx] if idx < len(audit["sections"]) else {}
        sec_details.append({
            **base_info,
            "margins_cm": {
                "top": round((sec.top_margin or 0) * 2.54 / 914400.0, 2),
                "bottom": round((sec.bottom_margin or 0) * 2.54 / 914400.0, 2),
                "left": round((sec.left_margin or 0) * 2.54 / 914400.0, 2),
                "right": round((sec.right_margin or 0) * 2.54 / 914400.0, 2),
            },
            "has_pg_borders": sec._sectPr.find(qn("w:pgBorders")) is not None,
            "different_first_page": bool(sec.different_first_page_header_footer),
            "pg_num_type": {"fmt": pg_fmt, "start": pg_start} if (pg_fmt or pg_start is not None) else None,
            "header_state": hdr_state,
            "footer_state": ftr_state,
            "has_page_number_field": bool(hdr_has_pn or ftr_has_pn),
            "header_preview": h_txt[:80],
            "footer_preview": f_txt[:80],
        })

    return {
        "file": in_abs,
        "engine": chosen,
        "sections": sec_details,
        "fonts_used": sorted(fonts_used),
        "paragraph_stats": {
            "total": len(doc.paragraphs),
            "non_empty": non_empty,
            "heading_styles": audit["headings"],
            "detected_headings": detected_headings,
            "title_subtitle": title_subtitle,
            "list_paragraphs": list_paragraphs,
        },
        "sample_headings": sample_headings,
        "tables_total": audit["tables_total"],
        "has_existing_headers": has_any_header,
        "has_existing_footers": has_any_footer,
        "suggested_preset": "vn-standard",
        "issues": audit["issues"],
    }


def reformat_docx(
    input_path: str,
    output_path: Optional[str] = None,
    preset_name: str = "vn-standard",
    detect_headings: bool = True,
    header_left: Optional[str] = None,
    header_right: Optional[str] = None,
    footer_left: Optional[str] = None,
    skip_first_page_hf: str = "auto",
    in_place: bool = False,
    preset_obj: Optional[ReportPreset] = None,
    header_mode: str = "auto",
    no_header: bool = False,
    no_footer: bool = False,
    preserve_orientation: bool = True,
    engine: str = "auto",
    force_page_numbers: bool = False,
) -> Dict[str, Any]:
    """Chuẩn hóa định dạng cho một file .docx có sẵn và trả về thống kê + audit."""
    in_abs = _resolve_input_path(input_path)

    if in_place:
        out_abs = in_abs
    elif output_path:
        out_abs = os.path.abspath(output_path)
    else:
        out_abs = _resolve_default_output_path(in_abs)

    preset: ReportPreset = preset_obj if preset_obj is not None else get_preset(preset_name)
    chosen = _resolve_engine(engine)

    if chosen == "stdlib":
        from stdlib_fallback import reformat_docx_stdlib
        return reformat_docx_stdlib(
            input_path=in_abs,
            output_path=out_abs,
            preset=preset,
            detect_headings=detect_headings,
            header_mode=header_mode,
            no_header=no_header,
            no_footer=no_footer,
            header_left=header_left,
            header_right=header_right,
            footer_left=footer_left,
            skip_first_page_hf=skip_first_page_hf,
            force_page_numbers=force_page_numbers,
        )

    doc = docx.Document(in_abs)
    if preset.page_start_section is not None and preset.page_start_section >= len(doc.sections):
        raise ValueError(
            f"--page-start-section {preset.page_start_section} vượt quá số section hiện có (0..{len(doc.sections) - 1})."
        )

    # 1. Chuẩn hóa Page Setup (giữ hướng trang Ngang) & Styles (tự tạo nếu thiếu)
    sec_printable_widths = [
        configure_page_setup(sec, preset, preserve_orientation=preserve_orientation)
        for sec in doc.sections
    ]
    default_printable = sec_printable_widths[-1] if sec_printable_widths else preset.printable_width_cm
    configure_document_styles(doc, preset)
    enable_update_fields_on_open(doc)
    for sec in doc.sections:
        pg_bdr_el = sec._sectPr.find(qn("w:pgBorders"))
        if pg_bdr_el is not None:
            neutralize_element_colors_to_mono(pg_bdr_el, border_hex=preset.colors.text)

    stats: Dict[str, Any] = {
        "input": in_abs,
        "output": out_abs,
        "engine": "python-docx",
        "preset": preset.name,
        "sections": len(doc.sections),
        "headings_formatted": 0,
        "headings_promoted": 0,
        "section_page_breaks": 0,
        "paragraphs_formatted": 0,
        "justified_splits": 0,
        "captions_formatted": 0,
        "images_resized": 0,
        "tables_formatted": 0,
        "layout_tables_preserved": 0,
        "warnings": [],
    }

    # 2. Tách ngắt dòng mềm trong đoạn văn xuôi căn đều (bỏ qua drawing/field/hyperlink/framePr)
    for p in list(doc.paragraphs):
        if _paragraph_has_drawing(p) or _paragraph_has_field(p) or _paragraph_has_hyperlink(p):
            continue
        pPr_chk = p._p.pPr
        if pPr_chk is not None and pPr_chk.find(qn("w:framePr")) is not None:
            continue
        if p.alignment in (WD_ALIGN_PARAGRAPH.JUSTIFY, WD_ALIGN_PARAGRAPH.LEFT, None):
            if preset.body_align == "justify" or p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                stats["justified_splits"] += _split_soft_breaks_in_paragraph(p)

    # Cập nhật mapping đoạn văn & bảng về section sau khi tách
    p_sec_map, tbl_sec_map = _map_elements_to_sections(doc)

    # Thu thập tín hiệu trang bìa cho tài liệu 1 section (trước khi chỉnh sửa run font)
    single_section_has_cover = False
    if len(doc.sections) == 1:
        has_pg_bdr0 = doc.sections[0]._sectPr.find(qn("w:pgBorders")) is not None
        para_signals = []
        for p in doc.paragraphs:
            sname_p = (p.style.name if p.style else "").strip().lower()
            is_title_p = sname_p in ("title", "subtitle", "tiêu đề", "phụ đề")
            is_centered_p = p.alignment == WD_ALIGN_PARAGRAPH.CENTER
            sizes = [r.font.size.pt for r in p.runs if r.font.size is not None]
            max_pt_p = max(sizes) if sizes else None
            br_before_p = bool(p.paragraph_format.page_break_before)
            br_inside_p = any(
                br.get(qn("w:type")) == "page"
                for br in p._p.findall(".//" + qn("w:br"))
            )
            para_signals.append((p.text, is_title_p, is_centered_p, max_pt_p, br_before_p, br_inside_p))
        single_section_has_cover = detect_single_section_cover(has_pg_bdr0, para_signals)

    section_h1s: List[List[str]] = [[] for _ in doc.sections]
    section_has_toc: List[bool] = [False for _ in doc.sections]
    sec0_has_title_style = False
    sec0_has_h1 = False
    sec0_non_empty_count = 0

    # Xác định section 0 có phải trang bìa riêng cần bảo vệ không
    cover_section_active = False
    if len(doc.sections) > 1:
        sec0 = doc.sections[0]
        has_pg_border = sec0._sectPr.find(qn("w:pgBorders")) is not None
        sec0_non_empty = [
            p for p in doc.paragraphs
            if p_sec_map.get(p._p) == 0 and (p.text.strip() or _paragraph_has_field(p))
        ]
        sec0_has_title = any(
            ((p.style.name if p.style else "").strip().lower() in ("title", "subtitle", "tiêu đề", "phụ đề"))
            for p in sec0_non_empty
        )
        sec0_looks_frontmatter = any(
            (
                _paragraph_has_field(p)
                and any("TOC" in ins.upper() for ins in _paragraph_field_instrs(p))
            )
            or is_frontmatter_heading_text(p.text)
            for p in sec0_non_empty
        )
        cover_section_active = (
            has_pg_border
            or sec0_has_title
            or (len(sec0_non_empty) <= 25 and not sec0_looks_frontmatter)
        )

    if cover_section_active:
        sec0 = doc.sections[0]
        has_pg_border = sec0._sectPr.find(qn("w:pgBorders")) is not None
        offset_from, bdr_spaces = extract_pg_border_info(sec0._sectPr) if has_pg_border else ("text", {})
        if has_pg_border:
            t_cm, b_cm, l_cm, r_cm = compute_cover_section_margins_cm(preset, offset_from, bdr_spaces)
            sec0.top_margin = Cm(t_cm)
            sec0.bottom_margin = Cm(b_cm)
            sec0.left_margin = Cm(l_cm)
            sec0.right_margin = Cm(r_cm)
            page_w_cm = preset.page_height_cm if section_is_landscape(sec0) else preset.page_width_cm
            sec_printable_widths[0] = round(max(4.0, page_w_cm - l_cm - r_cm), 2)

        fp_footer_txt = "".join(p.text.strip() for p in sec0.first_page_footer.paragraphs)
        if not fp_footer_txt:
            p_by_el = {p._p: p for p in doc.paragraphs}
            sec0_children = [
                ch for ch in list(doc.element.body)
                if p_sec_map.get(ch) == 0 or tbl_sec_map.get(ch) == 0
            ]
            last_idx = -1
            for idx in range(len(sec0_children) - 1, -1, -1):
                ch = sec0_children[idx]
                if ch.tag == qn("w:tbl"):
                    if any((t.text or "").strip() for t in ch.findall(".//" + qn("w:t"))):
                        last_idx = idx
                        break
                elif ch.tag == qn("w:p"):
                    p_obj = p_by_el.get(ch)
                    if p_obj is not None and (
                        p_obj.text.strip() or _paragraph_has_drawing(p_obj) or _paragraph_has_field(p_obj)
                    ):
                        last_idx = idx
                        break

            if last_idx >= 0 and sec0_children[last_idx].tag == qn("w:p"):
                p_last = p_by_el[sec0_children[last_idx]]
                if (
                    not _paragraph_has_drawing(p_last)
                    and not _paragraph_has_field(p_last)
                    and not _paragraph_has_hyperlink(p_last)
                    and not _paragraph_is_list(p_last)
                ):
                    pPr_last = p_last._p.pPr
                    has_frame = pPr_last is not None and pPr_last.find(qn("w:framePr")) is not None
                    if has_frame or ("\n" not in p_last.text and is_cover_location_date(p_last.text)):
                        h_anchor = "page" if (has_pg_border and offset_from == "page") else "margin"
                        set_paragraph_bottom_frame(p_last, sec_printable_widths[0], h_anchor=h_anchor)
                        for tail_ch in sec0_children[last_idx + 1:]:
                            tail_p = p_by_el.get(tail_ch)
                            if tail_p is not None:
                                collapse_empty_paragraph(tail_p)

    # 3. Duyệt & chuẩn hóa toàn bộ đoạn văn bản
    p_after_nonempty_tbl = set()
    saw_nonempty_tbl = False
    for ch in list(doc.element.body):
        if ch.tag == qn("w:tbl"):
            if (
                any((t.text or "").strip() for t in ch.findall(".//" + qn("w:t")))
                or ch.find(".//" + qn("w:drawing")) is not None
                or ch.find(".//" + qn("w:pict")) is not None
            ):
                saw_nonempty_tbl = True
        elif ch.tag == qn("w:p") and saw_nonempty_tbl:
            p_after_nonempty_tbl.add(ch)
            saw_nonempty_tbl = False

    prev_sec_idx: Optional[int] = None
    seen_major_in_section = False
    pending_page_break = False

    for p in doc.paragraphs:
        sec_idx = p_sec_map.get(p._p, max(0, len(sec_printable_widths) - 1))
        if sec_idx != prev_sec_idx:
            prev_sec_idx = sec_idx
            seen_major_in_section = False
            pending_page_break = False
        elif p._p in p_after_nonempty_tbl:
            pending_page_break = False

        sec_printable = sec_printable_widths[sec_idx] if sec_idx < len(sec_printable_widths) else default_printable
        has_p_content, starts_br, ends_br = paragraph_page_break_flags(p._p)

        if _paragraph_has_drawing(p):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if not _paragraph_is_list(p):
                p.paragraph_format.first_line_indent = Cm(0)
            stats["images_resized"] += _clamp_paragraph_images(p, sec_printable)
            pending_page_break = ends_br
            continue

        if _paragraph_has_field(p):
            instrs = _paragraph_field_instrs(p)
            has_toc_instr = any("TOC" in ins.upper() for ins in instrs)
            if has_toc_instr and 0 <= sec_idx < len(section_has_toc):
                section_has_toc[sec_idx] = True
            has_seq_instr = any("SEQ" in ins.upper() for ins in instrs)
            cand_txt = p.text.strip()
            is_seq_caption = (
                not has_toc_instr
                and has_seq_instr
                and not (cover_section_active and sec_idx == 0)
                and bool(CAPTION_RE.match(cand_txt))
                and len(cand_txt) <= 220
            )
            if not is_seq_caption:
                for r in p.runs:
                    if not _is_mono_run(r):
                        set_run_font(r, preset.font_body)
                if has_toc_instr:
                    seen_major_in_section = True
                pending_page_break = ends_br
                continue

        text = p.text.strip()
        if not text:
            if ends_br:
                pending_page_break = True
            elif has_p_content:
                pending_page_break = False
            continue

        sname = (p.style.name if p.style else "").strip().lower()
        is_title_style = sname in ("title", "subtitle", "tiêu đề", "phụ đề")
        if sec_idx == 0:
            sec0_non_empty_count += 1
            if is_title_style:
                sec0_has_title_style = True
            elif sname in ("heading 1", "tiêu đề 1") or (detect_headings and _detect_heading_level(p) == 1):
                sec0_has_h1 = True
        in_cover_sec = cover_section_active and sec_idx == 0

        # Kiểm tra Heading (bảo vệ Title/Subtitle và trang bìa)
        h_level: Optional[int] = None
        if not is_title_style and not in_cover_sec:
            h_level = _detect_heading_level(p) if detect_headings else None
            if h_level is None:
                if sname in ("heading 1", "tiêu đề 1"):
                    h_level = 1
                elif sname in ("heading 2", "tiêu đề 2"):
                    h_level = 2
                elif sname in ("heading 3", "tiêu đề 3"):
                    h_level = 3

        if h_level in (1, 2, 3):
            if h_level == 1 and 0 <= sec_idx < len(section_h1s):
                section_h1s[sec_idx].append(text)
            orig_style = sname
            target_style_name = f"Heading {h_level}"
            if orig_style != target_style_name.lower():
                stats["headings_promoted"] += 1
            p.style = doc.styles[target_style_name]
            p.paragraph_format.keep_with_next = True
            if not _paragraph_is_list(p):
                p.paragraph_format.first_line_indent = Cm(0)
            if p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT

            if h_level == 1:
                if seen_major_in_section:
                    if preset.section_page_break:
                        if not pending_page_break and not starts_br:
                            set_paragraph_page_break_before(p, True)
                            stats["section_page_breaks"] += 1
                    else:
                        set_paragraph_page_break_before(p, False)
                seen_major_in_section = True
                for r in p.runs:
                    set_run_font(
                        r,
                        preset.font_heading,
                        preset.h1_size_pt,
                        bold=preset.h1_bold,
                        color_hex=preset.colors.text,
                        all_caps=preset.h1_uppercase,
                    )
                if preset.h1_bottom_border and p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                    set_paragraph_bottom_border(p, preset.colors.text, sz="6", space="4")
                else:
                    remove_paragraph_bottom_border(p)
            elif h_level == 2:
                for r in p.runs:
                    set_run_font(r, preset.font_heading, preset.h2_size_pt, bold=preset.h2_bold, color_hex=preset.colors.text)
            else:
                for r in p.runs:
                    set_run_font(r, preset.font_heading, preset.h3_size_pt, bold=preset.h3_bold, italic=preset.h3_italic, color_hex=preset.colors.text)
            stats["headings_formatted"] += 1
            pending_page_break = ends_br
            continue

        # Kiểm tra Caption (Hình X / Bảng X)
        if CAPTION_RE.match(text) and len(text) <= 220 and not in_cover_sec:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.15
            is_table_cap = text.lower().startswith(("bảng", "table"))
            if is_table_cap:
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.keep_with_next = True
            else:
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(8)
            for r in p.runs:
                set_run_font(
                    r,
                    preset.font_body,
                    preset.caption_size_pt,
                    italic=preset.caption_italic,
                    color_hex=preset.colors.text,
                )
            stats["captions_formatted"] += 1
            pending_page_break = ends_br
            continue

        # Đoạn văn bản thường (bảo vệ căn giữa/phải, Title/Subtitle, trang bìa và danh sách numPr)
        is_centered_or_right = p.alignment in (WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT)
        is_list_para = _paragraph_is_list(p)
        run_sizes = [r.font.size.pt for r in p.runs if r.font.size is not None]
        max_run_pt = max(run_sizes) if run_sizes else None
        is_major_unnumbered = (
            not in_cover_sec
            and not is_title_style
            and not is_list_para
            and is_major_unnumbered_heading(
                text,
                is_all_bold=_paragraph_is_all_bold(p),
                is_centered=(p.alignment == WD_ALIGN_PARAGRAPH.CENTER),
                max_pt=max_run_pt,
                style_name=sname,
            )
        )

        if is_major_unnumbered:
            if 0 <= sec_idx < len(section_h1s):
                section_h1s[sec_idx].append(text)
            if seen_major_in_section:
                if preset.section_page_break:
                    if not pending_page_break and not starts_br:
                        set_paragraph_page_break_before(p, True)
                        stats["section_page_breaks"] += 1
                else:
                    set_paragraph_page_break_before(p, False)
            seen_major_in_section = True
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.first_line_indent = Cm(0)
            if not is_centered_or_right:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        elif not is_centered_or_right and not in_cover_sec and not is_title_style:
            non_empty_runs = [r for r in p.runs if r.text.strip()]
            is_all_mono_para = bool(non_empty_runs) and all(_is_mono_run(r) for r in non_empty_runs)
            if is_all_mono_para:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.first_line_indent = Cm(0)
            else:
                p.alignment = (
                    WD_ALIGN_PARAGRAPH.JUSTIFY
                    if preset.body_align == "justify"
                    else WD_ALIGN_PARAGRAPH.LEFT
                )
                if not is_list_para and (p.paragraph_format.left_indent or 0) == 0:
                    if is_non_indented_list_like(text):
                        p.paragraph_format.first_line_indent = Cm(0)
                    else:
                        p.paragraph_format.first_line_indent = Cm(preset.first_line_indent_cm)

        if not in_cover_sec:
            p.paragraph_format.line_spacing = preset.line_spacing
            if p.paragraph_format.space_after is None:
                p.paragraph_format.space_after = Pt(preset.space_after_pt)

        for r in p.runs:
            if _is_mono_run(r):
                set_run_font(r, preset.font_mono, max(9.0, preset.body_size_pt - 2.0), color_hex=preset.colors.text)
            elif is_title_style or in_cover_sec or (is_centered_or_right and r.font.size and r.font.size >= Pt(14)):
                mono_hex = (
                    preset.colors.text
                    if not is_grayscale_hex(run_effective_color_hex(r))
                    else None
                )
                set_run_font(r, preset.font_heading, color_hex=mono_hex)
            else:
                set_run_font(r, preset.font_body, preset.body_size_pt, color_hex=preset.colors.text)
        if is_title_style:
            remove_paragraph_bottom_border(p)
        neutralize_element_colors_to_mono(
            p._p,
            border_hex=preset.colors.border,
            fill_hex=preset.colors.surface,
        )
        stats["paragraphs_formatted"] += 1
        pending_page_break = ends_br

    # 4. Chuẩn hóa toàn bộ bảng theo bề rộng section chứa bảng
    for tbl in doc.tables:
        sec_idx = tbl_sec_map.get(tbl._tbl, max(0, len(sec_printable_widths) - 1))
        sec_printable = sec_printable_widths[sec_idx] if sec_idx < len(sec_printable_widths) else default_printable

        is_single_box = len(tbl.rows) == 1 and len(tbl.columns) == 1
        if is_borderless_layout_table(tbl) or is_single_box:
            orig_w = _extract_existing_col_widths_cm(tbl)
            if orig_w and sum(orig_w) > sec_printable:
                scale = sec_printable / sum(orig_w)
                set_table_fixed_widths(tbl, [round(w * scale, 2) for w in orig_w])
            for row in tbl.rows:
                for cell in row.cells:
                    for cp in cell.paragraphs:
                        for r in cp.runs:
                            if not _is_mono_run(r):
                                mono_hex = (
                                    preset.colors.text
                                    if not is_grayscale_hex(run_effective_color_hex(r))
                                    else None
                                )
                                set_run_font(r, preset.font_body, color_hex=mono_hex)
            neutralize_element_colors_to_mono(
                tbl._tbl,
                border_hex=preset.colors.border,
                fill_hex=preset.colors.surface,
            )
            stats["layout_tables_preserved"] += 1
            continue

        orig_widths = _extract_existing_col_widths_cm(tbl)
        num_cols = max((len(r.cells) for r in tbl.rows), default=1)
        if orig_widths and len(orig_widths) == num_cols:
            if max(orig_widths) - min(orig_widths) < 0.15 and num_cols >= 2:
                target_widths = compute_smart_col_widths(tbl, sec_printable)
            else:
                scale = sec_printable / sum(orig_widths)
                target_widths = [round(w * scale, 2) for w in orig_widths]
        else:
            target_widths = compute_smart_col_widths(tbl, sec_printable)

        format_data_table(
            tbl,
            preset,
            col_widths_cm=target_widths,
            has_header=True,
            printable_width_cm=sec_printable,
            is_mono_fn=_is_mono_run,
        )
        for row in tbl.rows:
            for cell in row.cells:
                for cp in cell.paragraphs:
                    if _paragraph_has_drawing(cp):
                        stats["images_resized"] += _clamp_paragraph_images(cp, sec_printable * 0.9)
        stats["tables_formatted"] += 1

    # 5. Thiết lập Header, Footer & Đánh số trang
    eff_header_mode = (header_mode or "auto").strip().lower()
    eff_header_left = (header_left or "")[:60]
    eff_header_right = header_right or ""
    eff_footer_left = footer_left or ""

    if eff_header_mode == "keep":
        if preset.page_number_explicit or force_page_numbers:
            stats["warnings"].append(
                "Đang dùng --header-mode keep (--keep-hf): giữ nguyên Header/Footer gốc và bỏ qua cấu hình đánh số trang mới."
            )
        for sec in doc.sections:
            sync_existing_header_footer_fonts(sec, preset)
    else:
        # Chụp nhanh trạng thái Header/Footer và pgNumType gốc của từng section trước khi sửa
        orig_hdr_states: List[str] = []
        orig_ftr_states: List[str] = []
        orig_fp_hdr_states: List[str] = []
        orig_fp_ftr_states: List[str] = []
        orig_sec_diff_first: List[bool] = []
        orig_sec_has_pg_borders: List[bool] = []
        orig_pg_fmts: List[Optional[str]] = []
        orig_pg_starts: List[Optional[int]] = []

        for s in doc.sections:
            h_st, _, _ = inspect_hf_part(s.header)
            f_st, _, _ = inspect_hf_part(s.footer)
            diff_orig = bool(s.different_first_page_header_footer)
            fp_h_st = inspect_hf_part(s.first_page_header)[0] if diff_orig else "empty"
            fp_f_st = inspect_hf_part(s.first_page_footer)[0] if diff_orig else "empty"
            pg_fmt, pg_start = get_section_pg_num_type(s)
            orig_hdr_states.append(h_st)
            orig_ftr_states.append(f_st)
            orig_fp_hdr_states.append(fp_h_st)
            orig_fp_ftr_states.append(fp_f_st)
            orig_sec_diff_first.append(diff_orig)
            orig_sec_has_pg_borders.append(s._sectPr.find(qn("w:pgBorders")) is not None)
            orig_pg_fmts.append(pg_fmt)
            orig_pg_starts.append(pg_start)

        plans, plan_warnings = compute_section_page_plans(
            num_sections=len(doc.sections),
            preset=preset,
            header_mode=eff_header_mode,
            no_header=no_header,
            no_footer=no_footer,
            header_left=header_left,
            header_right=header_right,
            footer_left=footer_left,
            skip_first_page_hf=skip_first_page_hf,
            force_page_numbers=force_page_numbers,
            cover_section_active=cover_section_active,
            single_section_has_cover=single_section_has_cover,
            sec0_has_title_style=sec0_has_title_style,
            sec0_has_h1=sec0_has_h1,
            sec0_has_frontmatter=bool(
                section_has_toc[0] or any(is_frontmatter_heading_text(h) for h in section_h1s[0])
            ),
            sec0_non_empty_count=sec0_non_empty_count,
            orig_sec_diff_first=orig_sec_diff_first,
            orig_sec_has_pg_borders=orig_sec_has_pg_borders,
            orig_hdr_states=orig_hdr_states,
            orig_ftr_states=orig_ftr_states,
            orig_fp_hdr_states=orig_fp_hdr_states,
            orig_fp_ftr_states=orig_fp_ftr_states,
            orig_pg_starts=orig_pg_starts,
            orig_pg_fmts=orig_pg_fmts,
            section_h1s=section_h1s,
            section_has_toc=section_has_toc,
        )
        stats["warnings"].extend(plan_warnings)

        for idx, sec in enumerate(doc.sections):
            plan = plans[idx]
            sec_printable = sec_printable_widths[idx] if idx < len(sec_printable_widths) else default_printable
            if plan.pg_num_fmt is not None or plan.pg_num_start is not None:
                set_section_pg_num_type(sec, fmt=plan.pg_num_fmt, start=plan.pg_num_start)

            if plan.header_action == "keep":
                sync_existing_header_footer_fonts(sec, preset, sync_header=True, sync_footer=False)
            if plan.footer_action == "keep":
                sync_existing_header_footer_fonts(sec, preset, sync_header=False, sync_footer=True)

            if plan.header_action == "clear" and plan.footer_action == "clear" and not plan.different_first_page:
                clear_section_header_footer(sec, clear_header=True, clear_footer=True)
            else:
                setup_header_footer(
                    sec,
                    preset,
                    header_left=eff_header_left,
                    header_right=eff_header_right,
                    footer_left=eff_footer_left,
                    different_first_page=plan.different_first_page,
                    use_section_pages=plan.use_section_pages,
                    section_printable_cm=sec_printable,
                    include_header=(plan.header_action == "write"),
                    include_footer=(plan.footer_action == "write"),
                    clear_header=(plan.header_action == "clear"),
                    clear_footer=(plan.footer_action == "clear"),
                    show_total_pages=plan.show_total_pages,
                    header_pn_slot=plan.header_pn_slot,
                    footer_pn_slot=plan.footer_pn_slot,
                    clear_first_page_header=plan.clear_first_page_header,
                    clear_first_page_footer=plan.clear_first_page_footer,
                )

    os.makedirs(os.path.dirname(out_abs), exist_ok=True)
    doc.save(out_abs)
    stats["audit"] = audit_docx(out_abs, engine="python-docx")
    return stats


def _ps_escape(path: str) -> str:
    return path.replace("'", "''")


def export_pdf_via_word_com(docx_path: str, pdf_path: str, update_docx: bool = True) -> bool:
    """Dùng Microsoft Word COM (Windows) để cập nhật TOC/Fields và xuất PDF vector chuẩn."""
    if sys.platform != "win32":
        return False

    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)
    os.makedirs(os.path.dirname(abs_pdf), exist_ok=True)

    save_docx_cmd = "$doc.Save()" if update_docx else ""
    ps_script = f"""
$ErrorActionPreference = 'Stop'
$word = $null
$doc = $null
try {{
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open('{_ps_escape(abs_docx)}')
    foreach ($toc in $doc.TablesOfContents) {{
        $toc.Update()
    }}
    foreach ($tof in $doc.TablesOfFigures) {{
        $tof.Update()
    }}
    $doc.Fields.Update() | Out-Null
    {save_docx_cmd}
    $doc.SaveAs([ref]'{_ps_escape(abs_pdf)}', [ref]17)
}} finally {{
    if ($doc -ne $null) {{ $doc.Close([ref]$false) }}
    if ($word -ne $null) {{ $word.Quit() }}
}}
"""
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps_script],
        capture_output=True,
        text=True,
        timeout=120,
    )
    if proc.returncode != 0:
        sys.stderr.write(f"[Word COM stderr]: {proc.stderr.strip()}\n")
        return False
    return os.path.exists(abs_pdf)


def export_pdf_via_libreoffice(docx_path: str, pdf_path: str) -> bool:
    """Fallback xuất PDF bằng LibreOffice headless nếu không có Word COM."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return False
    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)
    out_dir = os.path.dirname(abs_pdf)
    os.makedirs(out_dir, exist_ok=True)

    proc = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir, abs_docx],
        capture_output=True,
        text=True,
        timeout=120,
    )
    if proc.returncode != 0:
        return False
    default_pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(abs_docx))[0] + ".pdf")
    if os.path.exists(default_pdf) and os.path.abspath(default_pdf) != abs_pdf:
        shutil.move(default_pdf, abs_pdf)
    return os.path.exists(abs_pdf)


def inspect_pdf_summary(pdf_path: str) -> Optional[Dict[str, Any]]:
    """Đọc số trang và tóm tắt đầu mỗi trang PDF (nếu có pypdf)."""
    try:
        from pypdf import PdfReader
    except ImportError:
        return None

    reader = PdfReader(pdf_path)
    pages_summary = []
    blank_pages = []
    for idx, page in enumerate(reader.pages, start=1):
        txt = (page.extract_text() or "").strip()
        lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
        preview = " | ".join(lines[:2])[:120]
        if not lines:
            blank_pages.append(idx)
        pages_summary.append({"page": idx, "preview": preview})

    return {
        "page_count": len(reader.pages),
        "blank_pages": blank_pages,
        "pages": pages_summary,
    }


def _build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Phân tích cấu trúc, chuẩn hóa định dạng tài liệu Microsoft Word (.docx) có sẵn theo chuẩn Việt Nam (vn-standard) và kiểm tra lỗi tự động."
    )
    parser.add_argument("input", help="Đường dẫn file .docx cần kiểm tra hoặc định dạng")
    parser.add_argument("-o", "--output", default=None, help="Đường dẫn file .docx đầu ra (mặc định <ten>_formatted.docx)")
    parser.add_argument("--preset", default="vn-standard", help="Preset chuẩn mặc định: vn-standard")
    parser.add_argument("--inspect", action="store_true", help="Chỉ phân tích cấu trúc tài liệu và đề xuất preset (không sửa file)")
    parser.add_argument("--engine", choices=["auto", "python-docx", "stdlib"], default="auto", help="Động cơ xử lý XML")
    parser.add_argument("--in-place", action="store_true", help="Ghi đè trực tiếp lên file đầu vào")
    parser.add_argument("--no-detect-headings", action="store_true", help="Không tự nhận diện Heading từ text in đậm")

    # Tùy biến ghi đè preset
    parser.add_argument("--font", default=None, help="Ghi đè cả font nội dung và font tiêu đề (VD: Arial)")
    parser.add_argument("--font-body", default=None, help="Ghi đè font nội dung chính")
    parser.add_argument("--font-heading", default=None, help="Ghi đè font tiêu đề")
    parser.add_argument("--font-mono", default=None, help="Ghi đè font mã nguồn")
    parser.add_argument("--size", type=float, default=None, help="Ghi đè cỡ chữ nội dung (pt)")
    parser.add_argument("--line-spacing", type=float, default=None, help="Ghi đè giãn dòng (VD: 1.3, 1.5)")
    parser.add_argument("--space-after", type=float, default=None, help="Ghi đè khoảng cách sau đoạn (pt)")
    parser.add_argument("--margins", default=None, help="Ghi đè lề trang cm: '2.0' hoặc 'Top,Bottom,Left,Right' (VD: '2,2,3,2')")
    parser.add_argument("--align", choices=["justify", "left"], default=None, help="Ghi đè căn lề văn xuôi")
    parser.add_argument("--indent", type=float, default=None, help="Ghi đè thụt đầu dòng đoạn văn (cm)")

    h1_case_grp = parser.add_mutually_exclusive_group()
    h1_case_grp.add_argument("--h1-uppercase", dest="h1_uppercase", action="store_true", default=None, help="Ép Heading 1 viết HOA")
    h1_case_grp.add_argument("--no-h1-uppercase", dest="h1_uppercase", action="store_false", help="Không ép Heading 1 viết HOA")

    h1_bdr_grp = parser.add_mutually_exclusive_group()
    h1_bdr_grp.add_argument("--h1-border", dest="h1_border", action="store_true", default=None, help="Bật đường kẻ dưới Heading 1 (mặc định tắt)")
    h1_bdr_grp.add_argument("--no-h1-border", dest="h1_border", action="store_false", help="Tắt đường kẻ dưới Heading 1 (mặc định)")

    sec_pb_grp = parser.add_mutually_exclusive_group()
    sec_pb_grp.add_argument(
        "--section-page-break",
        dest="section_page_break",
        action="store_true",
        default=None,
        help="Bắt đầu mỗi mục lớn tiếp theo (Mục lục, Danh mục, Heading 1) ở trang mới (mặc định bật)",
    )
    sec_pb_grp.add_argument(
        "--no-section-page-break",
        dest="section_page_break",
        action="store_false",
        help="Không tự động ngắt trang trước mục lớn tiếp theo",
    )

    # Kiểm soát Header / Footer
    parser.add_argument("--header-mode", choices=["auto", "keep", "none"], default="auto", help="Chế độ xử lý Header/Footer")
    parser.add_argument("--keep-hf", action="store_true", help="Giữ nguyên nội dung Header/Footer gốc (tương đương --header-mode keep)")
    parser.add_argument("--no-header", action="store_true", help="Xóa / không tạo Header")
    parser.add_argument("--no-footer", action="store_true", help="Xóa / không tạo Footer")
    parser.add_argument("--header-left", default=None, help="Chuỗi tiêu đề bên trái Header")
    parser.add_argument("--header-right", default=None, help="Chuỗi phụ bên phải Header (VD mã tài liệu)")
    parser.add_argument("--footer-left", default=None, help="Chuỗi bên trái Footer (VD tên đơn vị)")
    parser.add_argument(
        "--skip-first-page-hf",
        choices=["auto", "always", "never"],
        default="auto",
        help="Ẩn Header/Footer trên trang đầu tiên (trang bìa)",
    )

    # Tùy biến đánh số trang
    parser.add_argument(
        "--page-number-style",
        choices=list(PAGE_NUMBER_STYLES),
        default=None,
        help="Mẫu đánh số trang nhanh: vn-footer (mặc định: Footer giữa 10pt nghiêng + La Mã tiền nội dung), nd30 (Header giữa 13pt, ẩn trang 1), thesis (Footer giữa 12pt + La Mã tiền nội dung)",
    )
    parser.add_argument(
        "--page-number-pos",
        choices=list(PAGE_NUMBER_POSITIONS),
        default=None,
        help="Vị trí đặt số trang: footer-right|footer-center|footer-left|header-center|header-right|header-left|none",
    )
    parser.add_argument(
        "--page-number-format",
        choices=list(PAGE_NUMBER_FORMATS),
        default=None,
        help="Định dạng hiển thị số trang: page-of-total (Trang X / Y), page (Trang X), number (X), x-of-y (X / Y), dash (- X -)",
    )
    parser.add_argument("--page-number-label", default=None, help="Nhãn đứng trước số trang (mặc định 'Trang', VD 'Page')")
    parser.add_argument("--page-number-size", type=float, default=None, help="Cỡ chữ số trang (pt)")
    pn_italic_grp = parser.add_mutually_exclusive_group()
    pn_italic_grp.add_argument("--page-number-italic", dest="page_number_italic", action="store_true", default=None, help="In nghiêng số trang")
    pn_italic_grp.add_argument("--no-page-number-italic", dest="page_number_italic", action="store_false", help="Số trang chữ đứng (không nghiêng)")
    fm_roman_grp = parser.add_mutually_exclusive_group()
    fm_roman_grp.add_argument("--frontmatter-roman", dest="frontmatter_roman", action="store_true", default=None, help="Đánh số La Mã thường (i, ii, iii) cho phần tiền nội dung")
    fm_roman_grp.add_argument("--no-frontmatter-roman", dest="frontmatter_roman", action="store_false", help="Giữ trống phần tiền nội dung thay vì đánh số La Mã")
    parser.add_argument("--page-start-section", type=int, default=None, help="Chỉ số section (0-based khớp --inspect) bắt đầu đánh số Ả Rập từ 1")
    parser.add_argument("--no-page-numbers", action="store_true", help="Tắt đánh số trang (tương đương --page-number-pos none)")
    parser.add_argument("--force-page-numbers", action="store_true", help="Ép ghi số trang vào vùng đích ngay cả khi đã có chữ tùy chỉnh")

    # Tùy chọn xuất PDF kiểm tra
    parser.add_argument("--pdf", nargs="?", const="", default=None, help="Xuất thêm PDF kiểm chứng (nếu có Word COM hoặc LibreOffice)")
    parser.add_argument("--no-update-docx", action="store_true", help="Không lưu lại bản .docx sau khi Word COM cập nhật TOC")
    return parser


def main(argv: Optional[List[str]] = None) -> None:
    parser = _build_arg_parser()
    args = parser.parse_args(argv)

    if args.inspect:
        info = inspect_docx(args.input, engine=args.engine)
        print(json.dumps(info, ensure_ascii=False, indent=2))
        return

    base_preset = get_preset(args.preset)
    margins_tuple = parse_margins(args.margins) if args.margins else None
    eff_preset = apply_preset_overrides(
        base_preset,
        font=args.font,
        font_body=args.font_body,
        font_heading=args.font_heading,
        font_mono=args.font_mono,
        size=args.size,
        line_spacing=args.line_spacing,
        space_after=args.space_after,
        margins=margins_tuple,
        align=args.align,
        indent=args.indent,
        h1_uppercase=args.h1_uppercase,
        h1_border=args.h1_border,
        section_page_break=args.section_page_break,
        page_number_style=args.page_number_style,
        page_number_pos=args.page_number_pos,
        page_number_format=args.page_number_format,
        page_number_label=args.page_number_label,
        page_number_size=args.page_number_size,
        page_number_italic=args.page_number_italic,
        frontmatter_roman=args.frontmatter_roman,
        page_start_section=args.page_start_section,
        no_page_numbers=args.no_page_numbers,
    )
    eff_header_mode = "keep" if args.keep_hf else args.header_mode

    res = reformat_docx(
        input_path=args.input,
        output_path=args.output,
        preset_name=eff_preset.name,
        preset_obj=eff_preset,
        detect_headings=not args.no_detect_headings,
        header_left=args.header_left,
        header_right=args.header_right,
        footer_left=args.footer_left,
        skip_first_page_hf=args.skip_first_page_hf,
        in_place=args.in_place,
        header_mode=eff_header_mode,
        no_header=args.no_header,
        no_footer=args.no_footer,
        engine=args.engine,
        force_page_numbers=args.force_page_numbers,
    )

    print("OK: Định dạng tài liệu hoàn tất:")
    for k, v in res.items():
        if k in ("audit", "warnings"):
            continue
        print(f"  - {k}: {v}")

    for warn in res.get("warnings") or []:
        print(f"  [!] Cảnh báo: {warn}")

    audit = res.get("audit", {})
    print("=== KIỂM TRA CẤU TRÚC DOCX ===")
    print(f"  - Sections: {audit.get('sections')}")
    print(f"  - Headings: {audit.get('headings')}, Tables: {audit.get('tables_total')}")
    if audit.get("issues"):
        for issue in audit["issues"]:
            print(f"  [!] {issue}")
    else:
        print("  - Trạng thái: ĐẠT (không phát hiện lỗi tràn lề / giãn chữ / tràn bảng).")

    if args.pdf is not None:
        out_docx = str(res["output"])
        pdf_path = args.pdf if args.pdf else (os.path.splitext(out_docx)[0] + ".pdf")
        ok = export_pdf_via_word_com(out_docx, pdf_path, update_docx=not args.no_update_docx)
        pdf_engine = "Microsoft Word COM"
        if not ok:
            ok = export_pdf_via_libreoffice(out_docx, pdf_path)
            pdf_engine = "LibreOffice Headless"
        if ok:
            print(f"OK: Đã xuất PDF bằng {pdf_engine} tại {os.path.abspath(pdf_path)}")
            pdf_info = inspect_pdf_summary(pdf_path)
            if pdf_info:
                print(f"  - Tổng số trang PDF: {pdf_info['page_count']}")
                if pdf_info["blank_pages"]:
                    print(f"  [!] Cảnh báo trang trắng: {pdf_info['blank_pages']}")
        else:
            print("[!] Không tìm thấy Microsoft Word COM hoặc LibreOffice để xuất PDF; file .docx vẫn đã xuất hoàn tất.")


if __name__ == "__main__":
    main()
