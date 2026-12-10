"""
reformat_report.py
==================
Chuẩn hóa định dạng cho file báo cáo Microsoft Word (.docx) đã có sẵn:
- Khổ giấy A4, lề chuẩn (vn-standard 2-2-3-2 cm | modern 2.2 cm | vn-admin)
- Đồng bộ font chữ Unicode 4 vùng (ascii, hAnsi, cs, eastAsia)
- Tự động nhận diện và gắn Style Heading 1/2/3 cho các tiêu đề gõ tay
- Chuẩn hóa toàn bộ bảng dữ liệu (khớp bề rộng in, tblHeader, cantSplit, padding, màu sắc)
- Co giãn ảnh tràn lề vừa khung in, chuẩn hóa chú thích Hình / Bảng
- Tách ngắt dòng (\n / <w:br/>) trong đoạn căn đều để chống lỗi kéo dãn chữ
- Cập nhật Header & Footer đánh số trang động (Trang X / Y)

Cách dùng:
    py reformat_report.py raw_report.docx -o formatted_report.docx --preset vn-standard
"""

import argparse
import copy
import os
import re
import sys
from typing import Dict, List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from docx_helpers import (
    compute_smart_col_widths,
    configure_document_styles,
    configure_page_setup,
    enable_update_fields_on_open,
    format_data_table,
    is_borderless_layout_table,
    set_paragraph_bottom_border,
    set_run_font,
    set_table_fixed_widths,
    setup_header_footer,
)
from report_presets import ReportPreset, get_preset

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


def _paragraph_is_all_bold(paragraph) -> bool:
    has_text = False
    for r in paragraph.runs:
        if r.text.strip():
            has_text = True
            if not r.bold:
                return False
    return has_text


def _detect_heading_level(paragraph) -> Optional[int]:
    """Nhận diện cấp Heading từ style hiện tại hoặc cấu trúc văn bản."""
    sname = (paragraph.style.name if paragraph.style else "").strip().lower()
    if sname in ("heading 1", "title", "tiêu đề 1"):
        return 1
    if sname in ("heading 2", "subtitle", "tiêu đề 2"):
        return 2
    if sname in ("heading 3", "tiêu đề 3"):
        return 3

    text = paragraph.text.strip()
    if not text or len(text) > 140 or "\n" in text:
        return None
    if _paragraph_has_drawing(paragraph) or _paragraph_has_field(paragraph):
        return None
    if EXCLUDE_HEADING_RE.match(text):
        return None
    if text.endswith((":", ";", ",")):
        return None
    # Bỏ qua bullet / list
    if text[0] in ("•", "-", "*", "–", "+"):
        return None

    is_bold = _paragraph_is_all_bold(paragraph)
    if H3_TEXT_RE.match(text) and is_bold:
        return 3
    if H2_TEXT_RE.match(text) and is_bold:
        return 2
    if H1_TEXT_RE.match(text) and is_bold:
        # Tránh nhận nhầm danh sách đánh số "1. Bước thực hiện..." dài như đoạn văn
        if re.match(r"^\d+\.\s+", text) and not text.isupper() and len(text) > 70:
            return None
        return 1
    return None


def _split_soft_breaks_in_paragraph(paragraph) -> int:
    """
    Nếu đoạn đang căn đều (JUSTIFY) và chứa \n hoặc <w:br/> (không phải ngắt trang),
    tách thành nhiều đoạn riêng biệt để tránh kéo dãn chữ bất thường.
    Trả về số đoạn mới được tách thêm.
    """
    p_el = paragraph._p
    # Kiểm tra có ngắt dòng mềm không
    has_soft_br = False
    for br in p_el.findall(".//" + qn("w:br")):
        btype = br.get(qn("w:type"))
        if btype in (None, "textWrapping"):
            has_soft_br = True
            break
    has_newline = any("\n" in r.text for r in paragraph.runs)
    if not has_soft_br and not has_newline:
        return 0

    # Gom nội dung từng dòng theo runs (giữ nguyên rPr của từng mảnh)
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
                btype = child.get(qn("w:type"))
                if btype in (None, "textWrapping"):
                    lines.append([])
            elif tag == qn("w:tab"):
                lines[-1].append((rPr_copy, "\t"))

    non_empty_lines = [ln for ln in lines if any(seg[1].strip() for seg in ln)]
    if len(non_empty_lines) <= 1:
        return 0

    # Giữ lại pPr gốc (bỏ sectPr nếu có để không nhân bản ngắt section)
    pPr_orig = p_el.find(qn("w:pPr"))
    pPr_template = copy.deepcopy(pPr_orig) if pPr_orig is not None else None
    if pPr_template is not None:
        sect = pPr_template.find(qn("w:sectPr"))
        if sect is not None:
            pPr_template.remove(sect)

    # Xóa các run cũ của đoạn gốc và điền dòng đầu tiên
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
            # Đồng bộ kích thước bên trong a:ext của pic:spPr nếu cùng parent inline/anchor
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
) -> Dict[str, object]:
    """Chuẩn hóa định dạng cho một file .docx có sẵn và trả về thống kê kết quả."""
    in_abs = os.path.abspath(input_path)
    if not os.path.exists(in_abs):
        raise FileNotFoundError(f"Không tìm thấy file: {in_abs}")

    if in_place:
        out_abs = in_abs
    elif output_path:
        out_abs = os.path.abspath(output_path)
    else:
        stem, ext = os.path.splitext(in_abs)
        out_abs = f"{stem}_formatted{ext}"

    preset: ReportPreset = get_preset(preset_name)
    doc = docx.Document(in_abs)

    # 1. Chuẩn hóa Page Setup & Styles
    for sec in doc.sections:
        configure_page_setup(sec, preset)
    configure_document_styles(doc, preset)
    enable_update_fields_on_open(doc)

    stats = {
        "input": in_abs,
        "output": out_abs,
        "preset": preset.name,
        "sections": len(doc.sections),
        "headings_formatted": 0,
        "headings_promoted": 0,
        "paragraphs_formatted": 0,
        "justified_splits": 0,
        "captions_formatted": 0,
        "images_resized": 0,
        "tables_formatted": 0,
        "layout_tables_preserved": 0,
    }

    # 2. Tách ngắt dòng mềm trong đoạn văn xuôi căn đều trước khi chuẩn hóa style
    for p in list(doc.paragraphs):
        if _paragraph_has_drawing(p) or _paragraph_has_field(p):
            continue
        if p.alignment in (WD_ALIGN_PARAGRAPH.JUSTIFY, WD_ALIGN_PARAGRAPH.LEFT, None):
            if preset.body_align == "justify" or p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                stats["justified_splits"] += _split_soft_breaks_in_paragraph(p)

    # 3. Duyệt & chuẩn hóa toàn bộ đoạn văn bản
    for p in doc.paragraphs:
        if _paragraph_has_drawing(p):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Cm(0)
            stats["images_resized"] += _clamp_paragraph_images(p, preset.printable_width_cm)
            continue

        if _paragraph_has_field(p):
            # Giữ nguyên các field như TOC nhưng đồng bộ font
            for r in p.runs:
                if not _is_mono_run(r):
                    set_run_font(r, preset.font_body)
            continue

        text = p.text.strip()
        if not text:
            continue

        # Kiểm tra Heading
        h_level = _detect_heading_level(p) if detect_headings else None
        if h_level is None:
            sname = (p.style.name if p.style else "").strip().lower()
            if sname in ("heading 1", "title"):
                h_level = 1
            elif sname in ("heading 2", "subtitle"):
                h_level = 2
            elif sname == "heading 3":
                h_level = 3

        if h_level in (1, 2, 3):
            orig_style = (p.style.name if p.style else "").strip().lower()
            target_style_name = f"Heading {h_level}"
            if orig_style != target_style_name.lower():
                stats["headings_promoted"] += 1
            p.style = doc.styles[target_style_name]
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.first_line_indent = Cm(0)
            if p.alignment not in (WD_ALIGN_PARAGRAPH.CENTER,):
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT

            if h_level == 1:
                if preset.h1_uppercase and not text.isupper():
                    for r in p.runs:
                        r.text = r.text.upper()
                for r in p.runs:
                    set_run_font(r, preset.font_heading, preset.h1_size_pt, bold=preset.h1_bold, color_hex=preset.colors.primary)
                if preset.h1_bottom_border and p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                    set_paragraph_bottom_border(p, preset.colors.secondary, sz="6", space="4")
            elif h_level == 2:
                for r in p.runs:
                    set_run_font(r, preset.font_heading, preset.h2_size_pt, bold=preset.h2_bold, color_hex=preset.colors.secondary)
            else:
                for r in p.runs:
                    set_run_font(r, preset.font_heading, preset.h3_size_pt, bold=preset.h3_bold, italic=preset.h3_italic, color_hex=preset.colors.tertiary)
            stats["headings_formatted"] += 1
            continue

        # Kiểm tra Caption (Hình X / Bảng X)
        if CAPTION_RE.match(text) and len(text) <= 220:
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
                    color_hex=preset.colors.muted,
                )
            stats["captions_formatted"] += 1
            continue

        # Đoạn văn bản thường (giữ nguyên căn giữa/phải nếu có)
        is_centered_or_right = p.alignment in (WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT)
        if not is_centered_or_right:
            p.alignment = (
                WD_ALIGN_PARAGRAPH.JUSTIFY
                if preset.body_align == "justify"
                else WD_ALIGN_PARAGRAPH.LEFT
            )
            # Chỉ áp dụng first_line_indent nếu đoạn không có thụt lề danh sách
            if (p.paragraph_format.left_indent or 0) == 0 and p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                p.paragraph_format.first_line_indent = Cm(preset.first_line_indent_cm)

        p.paragraph_format.line_spacing = preset.line_spacing
        if p.paragraph_format.space_after is None:
            p.paragraph_format.space_after = Pt(preset.space_after_pt)

        for r in p.runs:
            if _is_mono_run(r):
                set_run_font(r, preset.font_mono, max(9.0, preset.body_size_pt - 2.0), color_hex=preset.colors.secondary)
            elif is_centered_or_right and r.font.size and r.font.size >= Pt(14):
                # Bảo toàn cỡ chữ lớn trên trang bìa/tiêu đề căn giữa, chỉ đồng bộ phông chữ
                set_run_font(r, preset.font_heading)
            else:
                set_run_font(r, preset.font_body, preset.body_size_pt, color_hex=preset.colors.text)
        stats["paragraphs_formatted"] += 1

    # 4. Chuẩn hóa toàn bộ bảng
    for tbl in doc.tables:
        is_single_box = len(tbl.rows) == 1 and len(tbl.columns) == 1
        if is_borderless_layout_table(tbl) or is_single_box:
            # Giữ bảng dàn trang không viền hoặc hộp 1x1 (callout, code block, title box)
            orig_w = _extract_existing_col_widths_cm(tbl)
            if orig_w:
                total_w = sum(orig_w)
                if total_w > preset.printable_width_cm:
                    scale = preset.printable_width_cm / total_w
                    set_table_fixed_widths(tbl, [round(w * scale, 2) for w in orig_w])
            for row in tbl.rows:
                for cell in row.cells:
                    for cp in cell.paragraphs:
                        for r in cp.runs:
                            if not _is_mono_run(r):
                                set_run_font(r, preset.font_body)
            stats["layout_tables_preserved"] += 1
            continue

        orig_widths = _extract_existing_col_widths_cm(tbl)
        num_cols = max((len(r.cells) for r in tbl.rows), default=1)
        if orig_widths and len(orig_widths) == num_cols:
            # Nếu các cột gần như bằng nhau tuyệt đối, tính lại theo nội dung thông minh
            if max(orig_widths) - min(orig_widths) < 0.15 and num_cols >= 2:
                target_widths = compute_smart_col_widths(tbl, preset.printable_width_cm)
            else:
                scale = preset.printable_width_cm / sum(orig_widths)
                target_widths = [round(w * scale, 2) for w in orig_widths]
        else:
            target_widths = compute_smart_col_widths(tbl, preset.printable_width_cm)

        format_data_table(tbl, preset, col_widths_cm=target_widths, has_header=True)
        for row in tbl.rows:
            for cell in row.cells:
                for cp in cell.paragraphs:
                    if _paragraph_has_drawing(cp):
                        stats["images_resized"] += _clamp_paragraph_images(cp, preset.printable_width_cm * 0.9)
        stats["tables_formatted"] += 1

    # 5. Thiết lập Header & Footer
    existing_hl, existing_hr, existing_fl = "", "", ""
    for sec in doc.sections:
        h_txt = " ".join(p.text for p in sec.header.paragraphs).strip()
        if h_txt and not existing_hl:
            if "\t" in h_txt:
                parts = [x.strip() for x in h_txt.split("\t", 1)]
                existing_hl, existing_hr = parts[0], parts[1]
            else:
                existing_hl = h_txt
        f_txt = " ".join(p.text for p in sec.footer.paragraphs).strip()
        if f_txt and "\t" in f_txt and not existing_fl:
            existing_fl = f_txt.split("\t", 1)[0].strip()

    doc_title = header_left if header_left is not None else existing_hl
    if not doc_title:
        # Lấy Heading 1 đầu tiên làm gợi ý header nếu tài liệu chưa có header
        for p in doc.paragraphs:
            if p.style and p.style.name == "Heading 1" and p.text.strip():
                doc_title = p.text.strip()
                break
        doc_title = doc_title or ""
    if len(doc_title) > 60:
        doc_title = doc_title[:57].rstrip() + "..."
    eff_header_right = header_right if header_right is not None else existing_hr
    eff_footer_left = footer_left if footer_left is not None else existing_fl

    for idx, sec in enumerate(doc.sections):
        if skip_first_page_hf == "always":
            diff_first = idx == 0
        elif skip_first_page_hf == "never":
            diff_first = False
        else:
            # auto: nếu chỉ có 1 section và đang có bìa/nhiều trang hoặc đã bật different_first_page
            diff_first = (idx == 0) and (
                sec.different_first_page_header_footer or len(doc.sections) > 1
            )
        # Nếu có >= 2 sections và section 0 là trang bìa (có viền trang hoặc header/footer đang trống)
        has_pg_border = sec._sectPr.find(qn("w:pgBorders")) is not None
        sec_hf_empty = (
            not "".join(p.text.strip() for p in sec.header.paragraphs)
            and not "".join(p.text.strip() for p in sec.footer.paragraphs)
        )
        if idx == 0 and len(doc.sections) > 1 and (has_pg_border or sec_hf_empty):
            sec.different_first_page_header_footer = True
            continue
        pg_num_type = sec._sectPr.find(qn("w:pgNumType"))
        use_sec_pages = (
            idx > 0
            and pg_num_type is not None
            and pg_num_type.get(qn("w:start")) == "1"
        )
        setup_header_footer(
            sec,
            preset,
            header_left=doc_title,
            header_right=eff_header_right,
            footer_left=eff_footer_left,
            different_first_page=diff_first,
            use_section_pages=use_sec_pages,
        )

    os.makedirs(os.path.dirname(out_abs), exist_ok=True)
    doc.save(out_abs)
    return stats


def main() -> None:
    parser = argparse.ArgumentParser(description="Chuẩn hóa định dạng file báo cáo .docx có sẵn.")
    parser.add_argument("input", help="Đường dẫn file .docx cần chuẩn hóa")
    parser.add_argument("-o", "--output", default=None, help="Đường dẫn file .docx đầu ra")
    parser.add_argument("--preset", default="vn-standard", help="Preset: vn-standard | modern | vn-admin")
    parser.add_argument("--in-place", action="store_true", help="Ghi đè trực tiếp lên file đầu vào")
    parser.add_argument("--no-detect-headings", action="store_true", help="Không tự nhận diện Heading từ text in đậm")
    parser.add_argument("--header-left", default=None, help="Chuỗi tiêu đề bên trái Header")
    parser.add_argument("--header-right", default=None, help="Chuỗi phụ bên phải Header (VD mã tài liệu)")
    parser.add_argument("--footer-left", default=None, help="Chuỗi bên trái Footer (VD tên đơn vị)")
    parser.add_argument(
        "--skip-first-page-hf",
        choices=["auto", "always", "never"],
        default="auto",
        help="Ẩn Header/Footer trên trang đầu tiên (trang bìa)",
    )
    args = parser.parse_args()

    res = reformat_docx(
        input_path=args.input,
        output_path=args.output,
        preset_name=args.preset,
        detect_headings=not args.no_detect_headings,
        header_left=args.header_left,
        header_right=args.header_right,
        footer_left=args.footer_left,
        skip_first_page_hf=args.skip_first_page_hf,
        in_place=args.in_place,
    )
    print("OK: Chuẩn hóa báo cáo hoàn tất:")
    for k, v in res.items():
        print(f"  - {k}: {v}")


if __name__ == "__main__":
    main()
