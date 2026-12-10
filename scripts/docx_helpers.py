"""
docx_helpers.py
===============
Thư viện hàm thao tác Microsoft Word (.docx) và OOXML an toàn, chuẩn hóa.
Mọi hàm sửa XML đều xóa phần tử trùng lặp và chèn đúng thứ tự schema OOXML
để tương thích hoàn hảo với Microsoft Word và LibreOffice.
"""

import os
import re
from typing import Dict, List, Optional, Sequence, Tuple

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

from report_presets import ReportPreset

# Thứ tự schema chuẩn cho các phần tử OOXML hay can thiệp
SECTPR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
    "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
    "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
]

TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
    "tblDescription", "tblPrChange",
]

TCPR_ORDER = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
    "headers", "tcPrChange",
]

PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct",
    "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid",
    "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap",
    "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
    "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
]


def cm_to_dxa(cm_val: float) -> int:
    """Chuyển đổi cm sang twips/dxa (1 inch = 1440 dxa = 2.54 cm)."""
    return int(round(cm_val * 1440.0 / 2.54))


def hex_to_rgb(hex_color: str) -> RGBColor:
    """Chuyển chuỗi Hex (VD '002060' hoặc '#002060') sang RGBColor."""
    clean = hex_color.strip().lstrip("#")
    if len(clean) != 6:
        raise ValueError(f"Mã màu hex không hợp lệ: {hex_color}")
    return RGBColor(int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16))


def set_xml_child_ordered(parent, new_el, tag_local: str, order_list: Sequence[str]) -> None:
    """Xóa phần tử trùng tên (nếu có) và chèn phần tử mới theo đúng thứ tự schema OOXML."""
    target_qn = qn(f"w:{tag_local}")
    for existing in list(parent.findall(target_qn)):
        parent.remove(existing)

    if tag_local not in order_list:
        parent.append(new_el)
        return

    target_idx = order_list.index(tag_local)
    order_map = {qn(f"w:{name}"): idx for idx, name in enumerate(order_list)}
    for idx, child in enumerate(list(parent)):
        child_rank = order_map.get(child.tag, len(order_list))
        if child_rank > target_idx:
            parent.insert(idx, new_el)
            return
    parent.append(new_el)


def remove_xml_child(parent, tag_local: str) -> None:
    """Xóa toàn bộ phần tử con có tag w:<tag_local>."""
    target_qn = qn(f"w:{tag_local}")
    for existing in list(parent.findall(target_qn)):
        parent.remove(existing)


def set_run_font(run, font_name: str, size_pt: Optional[float] = None,
                 bold: Optional[bool] = None, italic: Optional[bool] = None,
                 color_hex: Optional[str] = None, underline: Optional[bool] = None) -> None:
    """Thiết lập đầy đủ thuộc tính font (bao gồm 4 vùng ascii/hAnsi/cs/eastAsia cho tiếng Việt)."""
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)

    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color_hex is not None:
        run.font.color.rgb = hex_to_rgb(color_hex)
    if underline is not None:
        run.font.underline = underline


def set_style_font(style, font_name: str, size_pt: Optional[float] = None,
                   bold: Optional[bool] = None, italic: Optional[bool] = None,
                   color_hex: Optional[str] = None) -> None:
    """Cấu hình font đầy đủ cho một Word Style."""
    style.font.name = font_name
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)

    if size_pt is not None:
        style.font.size = Pt(size_pt)
    if bold is not None:
        style.font.bold = bold
    if italic is not None:
        style.font.italic = italic
    if color_hex is not None:
        style.font.color.rgb = hex_to_rgb(color_hex)


def configure_page_setup(section, preset: ReportPreset) -> None:
    """Thiết lập khổ giấy và lề trang cho một section."""
    section.page_width = Cm(preset.page_width_cm)
    section.page_height = Cm(preset.page_height_cm)
    section.top_margin = Cm(preset.margin_top_cm)
    section.bottom_margin = Cm(preset.margin_bottom_cm)
    section.left_margin = Cm(preset.margin_left_cm)
    section.right_margin = Cm(preset.margin_right_cm)
    section.header_distance = Cm(preset.header_distance_cm)
    section.footer_distance = Cm(preset.footer_distance_cm)


def configure_document_styles(doc: docx.Document, preset: ReportPreset) -> None:
    """Chuẩn hóa bộ styles gốc (Normal, Heading 1..3) theo preset."""
    normal = doc.styles["Normal"]
    set_style_font(
        normal,
        preset.font_body,
        size_pt=preset.body_size_pt,
        bold=False,
        italic=False,
        color_hex=preset.colors.text,
    )
    pf = normal.paragraph_format
    pf.line_spacing = preset.line_spacing
    pf.space_before = Pt(preset.space_before_pt)
    pf.space_after = Pt(preset.space_after_pt)
    pf.alignment = (
        WD_ALIGN_PARAGRAPH.JUSTIFY
        if preset.body_align == "justify"
        else WD_ALIGN_PARAGRAPH.LEFT
    )
    pf.first_line_indent = Cm(preset.first_line_indent_cm)

    # Heading 1
    h1 = doc.styles["Heading 1"]
    set_style_font(
        h1,
        preset.font_heading,
        size_pt=preset.h1_size_pt,
        bold=preset.h1_bold,
        italic=False,
        color_hex=preset.colors.primary,
    )
    h1_pf = h1.paragraph_format
    h1_pf.space_before = Pt(preset.h1_space_before_pt)
    h1_pf.space_after = Pt(preset.h1_space_after_pt)
    h1_pf.line_spacing = 1.15
    h1_pf.keep_with_next = True
    h1_pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h1_pf.first_line_indent = Cm(0)

    # Heading 2
    h2 = doc.styles["Heading 2"]
    set_style_font(
        h2,
        preset.font_heading,
        size_pt=preset.h2_size_pt,
        bold=preset.h2_bold,
        italic=False,
        color_hex=preset.colors.secondary,
    )
    h2_pf = h2.paragraph_format
    h2_pf.space_before = Pt(preset.h2_space_before_pt)
    h2_pf.space_after = Pt(preset.h2_space_after_pt)
    h2_pf.line_spacing = 1.15
    h2_pf.keep_with_next = True
    h2_pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h2_pf.first_line_indent = Cm(0)

    # Heading 3
    h3 = doc.styles["Heading 3"]
    set_style_font(
        h3,
        preset.font_heading,
        size_pt=preset.h3_size_pt,
        bold=preset.h3_bold,
        italic=preset.h3_italic,
        color_hex=preset.colors.tertiary,
    )
    h3_pf = h3.paragraph_format
    h3_pf.space_before = Pt(preset.h3_space_before_pt)
    h3_pf.space_after = Pt(preset.h3_space_after_pt)
    h3_pf.line_spacing = 1.15
    h3_pf.keep_with_next = True
    h3_pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h3_pf.first_line_indent = Cm(0)


def enable_update_fields_on_open(doc: docx.Document) -> None:
    """Bật cờ updateFields để Word tự cập nhật Mục lục và số trang khi mở file."""
    settings = doc.settings.element
    el = parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>')
    for existing in list(settings.findall(qn("w:updateFields"))):
        settings.remove(existing)
    settings.append(el)


def set_paragraph_bottom_border(paragraph, color_hex: str, sz: str = "6", space: str = "4") -> None:
    """Thêm đường kẻ mảnh bên dưới đoạn văn (thường dùng cho Heading 1 hoặc Header)."""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="{space}" w:color="{color_hex}"/>'
        f'</w:pBdr>'
    )
    set_xml_child_ordered(pPr, pBdr, "pBdr", PPR_ORDER)


def set_section_page_border(section, color_hex: str = "002060", val: str = "double",
                            sz: str = "12", space: str = "24") -> None:
    """Thêm khung viền quanh trang (dùng cho trang bìa báo cáo chuẩn Việt Nam)."""
    sectPr = section._sectPr
    pgBorders = parse_xml(
        f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="{space}" w:color="{color_hex}"/>'
        f'<w:left w:val="{val}" w:sz="{sz}" w:space="{space}" w:color="{color_hex}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="{space}" w:color="{color_hex}"/>'
        f'<w:right w:val="{val}" w:sz="{sz}" w:space="{space}" w:color="{color_hex}"/>'
        f'</w:pgBorders>'
    )
    set_xml_child_ordered(sectPr, pgBorders, "pgBorders", SECTPR_ORDER)


def clear_section_page_border(section) -> None:
    """Xóa khung viền trang (đảm bảo các trang nội dung không dính viền trang bìa)."""
    remove_xml_child(section._sectPr, "pgBorders")


def set_section_page_number_start(section, start: int = 1) -> None:
    """Đặt lại số trang bắt đầu từ giá trị chỉ định (thường dùng cho section nội dung)."""
    sectPr = section._sectPr
    pgNumType = parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="{start}"/>')
    set_xml_child_ordered(sectPr, pgNumType, "pgNumType", SECTPR_ORDER)


def add_field(paragraph, field_name: str, font_name: str, size_pt: float,
              italic: bool = False, bold: bool = False, color_hex: str = "595959",
              placeholder: str = "1") -> None:
    """Chèn mã trường động Word (PAGE, NUMPAGES, SECTIONPAGES...)."""
    r_begin = paragraph.add_run()
    set_run_font(r_begin, font_name, size_pt, bold=bold, italic=italic, color_hex=color_hex)
    r_begin._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))

    r_instr = paragraph.add_run()
    set_run_font(r_instr, font_name, size_pt, bold=bold, italic=italic, color_hex=color_hex)
    r_instr._r.append(
        parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> {field_name} </w:instrText>')
    )

    r_sep = paragraph.add_run()
    set_run_font(r_sep, font_name, size_pt, bold=bold, italic=italic, color_hex=color_hex)
    r_sep._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))

    r_val = paragraph.add_run(placeholder)
    set_run_font(r_val, font_name, size_pt, bold=bold, italic=italic, color_hex=color_hex)

    r_end = paragraph.add_run()
    set_run_font(r_end, font_name, size_pt, bold=bold, italic=italic, color_hex=color_hex)
    r_end._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))


def setup_header_footer(section, preset: ReportPreset, header_left: str = "",
                        header_right: str = "", footer_left: str = "",
                        different_first_page: bool = False,
                        use_section_pages: bool = False) -> None:
    """Thiết lập Header (có đường kẻ mảnh) và Footer (Trang X / Y) cho section."""
    section.different_first_page_header_footer = different_first_page
    if different_first_page:
        # Đảm bảo trang đầu của section (nếu dùng làm bìa) hoàn toàn sạch
        for p in section.first_page_header.paragraphs:
            p.text = ""
        for p in section.first_page_footer.paragraphs:
            p.text = ""

    printable_cm = preset.printable_width_cm
    color_muted = preset.colors.muted

    # Header
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    hp.text = ""
    hp.paragraph_format.space_before = Pt(0)
    hp.paragraph_format.space_after = Pt(4)
    hp.paragraph_format.tab_stops.clear_all()
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(printable_cm), WD_TAB_ALIGNMENT.RIGHT)

    if header_left or header_right:
        hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if header_left:
            r_hl = hp.add_run(header_left)
            set_run_font(r_hl, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
        if header_right:
            r_tab = hp.add_run("\t" + header_right)
            set_run_font(r_tab, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
        set_paragraph_bottom_border(hp, preset.colors.border, sz="4", space="3")
    else:
        remove_xml_child(hp._p.get_or_add_pPr(), "pBdr")

    # Footer
    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    fp.text = ""
    fp.paragraph_format.space_before = Pt(4)
    fp.paragraph_format.space_after = Pt(0)
    fp.paragraph_format.tab_stops.clear_all()
    fp.paragraph_format.tab_stops.add_tab_stop(Cm(printable_cm), WD_TAB_ALIGNMENT.RIGHT)
    fp.alignment = WD_ALIGN_PARAGRAPH.LEFT

    if footer_left:
        r_fl = fp.add_run(footer_left + "\t")
        set_run_font(r_fl, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
    else:
        fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    r_lbl = fp.add_run(f"{preset.page_number_label} ")
    set_run_font(r_lbl, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
    add_field(fp, "PAGE", preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
    r_slash = fp.add_run(" / ")
    set_run_font(r_slash, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
    total_field = "SECTIONPAGES" if use_section_pages else "NUMPAGES"
    add_field(fp, total_field, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)


def add_toc_section(doc: docx.Document, preset: ReportPreset, toc_title: str = "MỤC LỤC") -> None:
    """Chèn trang Mục lục tự động (Word TOC field)."""
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(6)
    p_title.paragraph_format.space_after = Pt(12)
    p_title.paragraph_format.keep_with_next = True
    r_t = p_title.add_run(toc_title)
    set_run_font(r_t, preset.font_heading, preset.h1_size_pt, bold=True, color_hex=preset.colors.primary)

    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(0)
    p_toc.paragraph_format.space_after = Pt(6)

    r_begin = p_toc.add_run()
    r_begin._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))

    r_instr = p_toc.add_run()
    r_instr._r.append(
        parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText>')
    )

    r_sep = p_toc.add_run()
    r_sep._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))

    r_hint = p_toc.add_run(
        "[Mục lục tự động: nhấn F9 trong Microsoft Word hoặc chạy export_and_verify.py để cập nhật số trang]"
    )
    set_run_font(r_hint, preset.font_body, preset.body_size_pt - 1, italic=True, color_hex=preset.colors.muted)

    r_end = p_toc.add_run()
    r_end._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))

    doc.add_page_break()


def set_cell_background(cell, fill_hex: str) -> None:
    """Đặt màu nền cho ô bảng, ghi đè sạch màu cũ nếu có."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex.lstrip("#")}"/>')
    set_xml_child_ordered(tcPr, shd, "shd", TCPR_ORDER)


def set_cell_margins(cell, top: int = 90, bottom: int = 90, left: int = 130, right: int = 130) -> None:
    """Đặt khoảng đệm bên trong ô (dxa)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    set_xml_child_ordered(tcPr, tcMar, "tcMar", TCPR_ORDER)


def set_cell_width_dxa(cell, width_dxa: int) -> None:
    """Thiết lập độ rộng cố định cho ô bảng bằng dxa."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = parse_xml(f'<w:tcW {nsdecls("w")} w:w="{width_dxa}" w:type="dxa"/>')
    set_xml_child_ordered(tcPr, tcW, "tcW", TCPR_ORDER)


def set_table_borders(table, color_hex: str = "A6B1C2", sz: str = "4",
                      val: str = "single", inside_v: bool = True) -> None:
    """Thiết lập viền bảng thanh mảnh (xóa viền cũ trước khi gán)."""
    tblPr = table._tbl.tblPr
    v_val = val if inside_v else "none"
    v_sz = sz if inside_v else "0"
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideV w:val="{v_val}" w:sz="{v_sz}" w:space="0" w:color="{color_hex}"/>'
        f'</w:tblBorders>'
    )
    set_xml_child_ordered(tblPr, borders, "tblBorders", TBLPR_ORDER)


def set_table_fixed_widths(table, col_widths_cm: Sequence[float]) -> None:
    """Ép bảng dùng layout cố định với tổng bề rộng và độ rộng từng cột chính xác."""
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    total_dxa = sum(cm_to_dxa(w) for w in col_widths_cm)

    tblPr = table._tbl.tblPr
    tblW = parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>')
    set_xml_child_ordered(tblPr, tblW, "tblW", TBLPR_ORDER)

    tblLayout = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>')
    set_xml_child_ordered(tblPr, tblLayout, "tblLayout", TBLPR_ORDER)

    # Cập nhật tblGrid
    tblGrid = table._tbl.tblGrid
    if tblGrid is None:
        tblGrid = OxmlElement("w:tblGrid")
        table._tbl.insert(1, tblGrid)
    for child in list(tblGrid):
        tblGrid.remove(child)
    col_dxas = [cm_to_dxa(w) for w in col_widths_cm]
    for dxa in col_dxas:
        gridCol = OxmlElement("w:gridCol")
        gridCol.set(qn("w:w"), str(dxa))
        tblGrid.append(gridCol)

    for row in table.rows:
        if len(row.cells) == len(col_dxas):
            idx = 0
            while idx < len(row.cells):
                tc = row.cells[idx]._tc
                span_dxa = col_dxas[idx]
                next_idx = idx + 1
                while next_idx < len(row.cells) and row.cells[next_idx]._tc is tc:
                    span_dxa += col_dxas[next_idx]
                    next_idx += 1
                set_cell_width_dxa(row.cells[idx], span_dxa)
                idx = next_idx


def set_row_repeat_header(row, enabled: bool = True) -> None:
    """Đánh dấu dòng đầu tiên tự động lặp lại khi bảng tràn sang trang mới."""
    trPr = row._tr.get_or_add_trPr()
    remove_xml_child(trPr, "tblHeader")
    if enabled:
        trPr.append(OxmlElement("w:tblHeader"))


def set_row_cant_split(row, enabled: bool = True) -> None:
    """Chống cắt đôi một hàng bảng qua hai trang."""
    trPr = row._tr.get_or_add_trPr()
    remove_xml_child(trPr, "cantSplit")
    if enabled:
        trPr.append(OxmlElement("w:cantSplit"))


def is_borderless_layout_table(table) -> bool:
    """Nhận diện bảng dàn trang không viền (như Quốc hiệu, Chữ ký, Header 2 cột)."""
    tblPr = table._tbl.tblPr
    tblBorders = tblPr.find(qn("w:tblBorders"))
    if tblBorders is not None:
        vals = [child.get(qn("w:val")) for child in tblBorders]
        if vals and all(v in ("none", "nil") for v in vals):
            return True
    style_name = table.style.name.lower() if table.style and table.style.name else ""
    if "normal" in style_name and tblBorders is None:
        has_cell_border = False
        explicit_none = False
        for row in table.rows:
            for cell in row.cells:
                tcPr = cell._tc.tcPr
                if tcPr is not None:
                    tcB = tcPr.find(qn("w:tcBorders"))
                    if tcB is not None:
                        bvals = [c.get(qn("w:val")) for c in tcB]
                        if bvals and all(v in ("none", "nil") for v in bvals):
                            explicit_none = True
                        elif any(v not in ("none", "nil", None) for v in bvals):
                            has_cell_border = True
        if explicit_none and not has_cell_border:
            return True
        if not has_cell_border and len(table.rows) == 1 and len(table.columns) <= 2:
            return True
    return False


def format_data_table(table, preset: ReportPreset, col_widths_cm: Optional[Sequence[float]] = None,
                      has_header: bool = True, align_numeric_right: bool = True) -> None:
    """Chuẩn hóa toàn diện một bảng dữ liệu trong báo cáo."""
    printable_cm = preset.printable_width_cm
    num_cols = max((len(r.cells) for r in table.rows), default=1)

    if col_widths_cm is None:
        col_widths_cm = compute_smart_col_widths(table, printable_cm)
    elif len(col_widths_cm) == num_cols:
        total = sum(col_widths_cm)
        if total > 0 and abs(total - printable_cm) > 0.05:
            scale = printable_cm / total
            col_widths_cm = [round(w * scale, 2) for w in col_widths_cm]

    set_table_fixed_widths(table, col_widths_cm)
    set_table_borders(table, color_hex=preset.colors.border, sz="4", val="single", inside_v=True)

    num_pattern = re.compile(r"^[\+\-]?[\d\s.,]+%?$|^(STT|#)$", re.IGNORECASE)

    for r_idx, row in enumerate(table.rows):
        is_hdr = has_header and r_idx == 0
        set_row_repeat_header(row, enabled=is_hdr)
        set_row_cant_split(row, enabled=True)

        seen_tc = set()
        for c_idx, cell in enumerate(row.cells):
            tc_id = id(cell._tc)
            if tc_id in seen_tc:
                continue
            seen_tc.add(tc_id)

            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=90, bottom=90, left=120, right=120)

            if is_hdr:
                set_cell_background(cell, preset.colors.table_header_bg)
            elif preset.table_stripe and r_idx % 2 == 1:
                set_cell_background(cell, preset.colors.table_stripe_bg)
            else:
                set_cell_background(cell, "FFFFFF")

            cell_text = cell.text.strip()
            is_short_index = c_idx == 0 and len(cell_text) <= 6 and (
                cell_text.isdigit() or cell_text.upper() in ("STT", "#")
            )
            is_numeric = align_numeric_right and not is_hdr and bool(num_pattern.match(cell_text)) and not is_short_index

            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(1)
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.first_line_indent = Cm(0)

                if is_hdr:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif is_short_index:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif is_numeric:
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                elif p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

                for run in p.runs:
                    fg = preset.colors.table_header_fg if is_hdr else preset.colors.text
                    bold_val = preset.table_header_bold if is_hdr else run.bold
                    set_run_font(
                        run,
                        preset.font_body,
                        size_pt=preset.table_font_size_pt,
                        bold=bold_val,
                        color_hex=fg,
                    )


def compute_smart_col_widths(table, total_width_cm: float) -> List[float]:
    """Ước lượng độ rộng cột thông minh dựa trên độ dài nội dung lớn nhất mỗi cột."""
    num_cols = max((len(r.cells) for r in table.rows), default=1)
    if num_cols <= 0:
        return []
    max_lens = [4.0] * num_cols
    for r_idx, row in enumerate(table.rows):
        if len(row.cells) != num_cols:
            continue
        for c_idx, cell in enumerate(row.cells):
            text_len = max((len(line.strip()) for line in cell.text.splitlines()), default=0)
            # Ưu tiên cột STT nhỏ gọn
            if r_idx == 0 and cell.text.strip().upper() in ("STT", "#"):
                max_lens[c_idx] = min(max_lens[c_idx], 4.0)
            else:
                # Giới hạn trọng số tránh cột quá hẹp hoặc quá rộng
                weight = min(max(text_len, 4), 48)
                if weight > max_lens[c_idx]:
                    max_lens[c_idx] = float(weight)

    # Giảm hệ số nếu cột 0 là STT
    if table.rows and len(table.rows[0].cells) == num_cols:
        first_hdr = table.rows[0].cells[0].text.strip().upper()
        if first_hdr in ("STT", "#"):
            max_lens[0] = 3.2

    total_weight = sum(max_lens) or float(num_cols)
    min_col = min(1.4, total_width_cm / (num_cols * 1.5))
    raw_widths = [max(min_col, total_width_cm * (w / total_weight)) for w in max_lens]
    scale = total_width_cm / sum(raw_widths)
    widths = [round(w * scale, 2) for w in raw_widths]
    # Bù sai số làm tròn vào cột rộng nhất
    diff = round(total_width_cm - sum(widths), 2)
    if diff != 0 and widths:
        max_idx = max(range(len(widths)), key=lambda i: widths[i])
        widths[max_idx] = round(widths[max_idx] + diff, 2)
    return widths


def add_callout_box(doc: docx.Document, preset: ReportPreset, kind: str,
                    title: str, lines: Sequence[str]) -> None:
    """Tạo hộp thông báo/ghi chú (NOTE, TIP, WARNING, IMPORTANT) có thanh viền trái nổi bật."""
    kind_upper = kind.strip().upper()
    if kind_upper in ("WARNING", "CAUTION"):
        bg = preset.colors.callout_warn_bg
        border = preset.colors.callout_warn_border
        default_title = "Cảnh báo" if preset.name.startswith("vn") else "Warning"
    elif kind_upper == "TIP":
        bg = preset.colors.callout_tip_bg
        border = preset.colors.callout_tip_border
        default_title = "Gợi ý" if preset.name.startswith("vn") else "Tip"
    else:
        bg = preset.colors.callout_note_bg
        border = preset.colors.callout_note_border
        default_title = "Lưu ý" if kind_upper == "IMPORTANT" else (
            "Ghi chú" if preset.name.startswith("vn") else "Note"
        )

    tbl = doc.add_table(rows=1, cols=1)
    set_table_fixed_widths(tbl, [preset.printable_width_cm])
    set_row_cant_split(tbl.rows[0], enabled=True)

    # Xóa viền chung, chỉ gắn viền trái dày
    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{bg}"/>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{bg}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{bg}"/>'
        f'</w:tblBorders>'
    )
    set_xml_child_ordered(tblPr, borders, "tblBorders", TBLPR_ORDER)

    cell = tbl.cell(0, 0)
    set_cell_background(cell, bg)
    set_cell_margins(cell, top=120, bottom=120, left=180, right=150)

    p0 = cell.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(3)
    p0.paragraph_format.line_spacing = 1.2
    r_title = p0.add_run(title or default_title)
    set_run_font(r_title, preset.font_body, preset.body_size_pt - 0.5, bold=True, color_hex=border)

    for idx, text in enumerate(lines):
        p = cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2 if idx < len(lines) - 1 else 0)
        p.paragraph_format.line_spacing = 1.2
        r = p.add_run(text)
        set_run_font(r, preset.font_body, preset.body_size_pt - 0.5, color_hex=preset.colors.text)

    # Tạo khoảng cách nhỏ sau hộp callout
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    sp.paragraph_format.line_spacing = 1.0


def add_code_block(doc: docx.Document, preset: ReportPreset, code_lines: Sequence[str],
                   language: str = "") -> None:
    """Chèn khối mã nguồn / log với font monospace, nền xám nhạt và viền mảnh."""
    tbl = doc.add_table(rows=1, cols=1)
    set_table_fixed_widths(tbl, [preset.printable_width_cm])
    set_table_borders(tbl, color_hex=preset.colors.code_border, sz="4", val="single", inside_v=False)

    cell = tbl.cell(0, 0)
    set_cell_background(cell, preset.colors.code_bg)
    set_cell_margins(cell, top=110, bottom=110, left=150, right=150)

    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.1

    if language:
        p_lang = p
        r_lang = p_lang.add_run(f"[{language}]")
        set_run_font(r_lang, preset.font_mono, 8.5, bold=True, color_hex=preset.colors.muted)
        p_lang.paragraph_format.space_after = Pt(3)
        p = cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.1

    for idx, line in enumerate(code_lines):
        if idx > 0:
            p = cell.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.1
        r = p.add_run(line if line != "" else " ")
        set_run_font(r, preset.font_mono, 9.5, color_hex=preset.colors.text)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    sp.paragraph_format.line_spacing = 1.0


def add_caption(doc: docx.Document, preset: ReportPreset, label: str, text: str,
                above_object: bool = False) -> None:
    """Thêm dòng chú thích Bảng hoặc Hình chuẩn hóa."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.15
    if above_object:
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
    else:
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(8)
        p.paragraph_format.keep_with_next = False

    r_lbl = p.add_run(label + " ")
    set_run_font(r_lbl, preset.font_body, preset.caption_size_pt, bold=True,
                 italic=preset.caption_italic, color_hex=preset.colors.secondary)
    r_txt = p.add_run(text)
    set_run_font(r_txt, preset.font_body, preset.caption_size_pt, bold=False,
                 italic=preset.caption_italic, color_hex=preset.colors.muted)


def add_image_with_caption(doc: docx.Document, preset: ReportPreset, image_path: str,
                           caption_text: str = "", figure_num: Optional[int] = None,
                           max_width_cm: Optional[float] = None) -> None:
    """Chèn ảnh căn giữa, tự co giãn vừa vùng in và thêm chú thích Hình X."""
    if not os.path.exists(image_path):
        p_miss = doc.add_paragraph()
        p_miss.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_miss = p_miss.add_run(f"[Không tìm thấy hình ảnh: {image_path}]")
        set_run_font(r_miss, preset.font_body, preset.caption_size_pt, italic=True, color_hex="990000")
        return

    target_max = min(max_width_cm or preset.printable_width_cm, preset.printable_width_cm)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.first_line_indent = Cm(0)
    if caption_text:
        p_img.paragraph_format.keep_with_next = True

    run = p_img.add_run()
    width_arg = Cm(target_max)
    try:
        from PIL import Image
        with Image.open(image_path) as im:
            w_px, h_px = im.size
            dpi_x = im.info.get("dpi", (96, 96))[0] or 96
            natural_cm = w_px / dpi_x * 2.54
            if 0 < natural_cm < target_max:
                width_arg = Cm(natural_cm)
    except Exception:
        pass
    run.add_picture(image_path, width=width_arg)

    if caption_text:
        prefix = f"Hình {figure_num}." if figure_num is not None else "Hình:"
        clean_cap = re.sub(r"^(Hình|Figure)\s*\d*[:.]?\s*", "", caption_text, flags=re.IGNORECASE)
        add_caption(doc, preset, prefix, clean_cap, above_object=False)


def add_cover_page(doc: docx.Document, preset: ReportPreset, meta: Dict[str, str]) -> None:
    """Tạo trang bìa báo cáo phù hợp với từng preset (classic_border / modern_band / admin_header)."""
    sec0 = doc.sections[0]
    configure_page_setup(sec0, preset)

    if preset.cover_style == "admin_header":
        _build_admin_header_block(doc, preset, meta)
        return

    if preset.cover_style == "classic_border":
        set_section_page_border(sec0, color_hex=preset.colors.primary, val="double", sz="12", space="24")
        _build_classic_cover(doc, preset, meta)
    else:
        clear_section_page_border(sec0)
        _build_modern_cover(doc, preset, meta)

    # Tạo section mới cho phần nội dung để tách biệt viền bìa và Header/Footer
    sec1 = doc.add_section()
    configure_page_setup(sec1, preset)
    clear_section_page_border(sec1)
    set_section_page_number_start(sec1, start=1)


def _build_classic_cover(doc: docx.Document, preset: ReportPreset, meta: Dict[str, str]) -> None:
    org = meta.get("organization", "").strip()
    dept = meta.get("department", "").strip()
    report_type = meta.get("report_type", "BÁO CÁO KỸ THUẬT").strip().upper()
    title = meta.get("title", "TIÊU ĐỀ BÁO CÁO").strip().upper()
    subtitle = meta.get("subtitle", "").strip()

    if org:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(18)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.first_line_indent = Cm(0)
        r = p.add_run(org.upper())
        set_run_font(r, preset.font_heading, 13.5, bold=True, color_hex=preset.colors.primary)

    if dept:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.first_line_indent = Cm(0)
        r = p.add_run(dept.upper())
        set_run_font(r, preset.font_heading, 12.5, bold=True, color_hex=preset.colors.secondary)

    # Đường kẻ ngang trang trí
    p_sep = doc.add_paragraph()
    p_sep.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sep.paragraph_format.space_before = Pt(2)
    p_sep.paragraph_format.space_after = Pt(48)
    r_sep = p_sep.add_run("————— ❖ —————")
    set_run_font(r_sep, preset.font_body, 11, color_hex=preset.colors.secondary)

    # Loại báo cáo
    p_type = doc.add_paragraph()
    p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_type.paragraph_format.space_before = Pt(16)
    p_type.paragraph_format.space_after = Pt(14)
    r_type = p_type.add_run(report_type)
    set_run_font(r_type, preset.font_heading, 16, bold=True, color_hex=preset.colors.secondary)

    # Tiêu đề chính trong hộp khung nhẹ
    tbl_title = doc.add_table(rows=1, cols=1)
    set_table_fixed_widths(tbl_title, [preset.printable_width_cm - 1.0])
    set_table_borders(tbl_title, color_hex=preset.colors.primary, sz="8", val="single", inside_v=False)
    c_title = tbl_title.cell(0, 0)
    set_cell_background(c_title, preset.colors.table_header_bg)
    set_cell_margins(c_title, top=220, bottom=220, left=200, right=200)
    p_t = c_title.paragraphs[0]
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_before = Pt(0)
    p_t.paragraph_format.space_after = Pt(6 if subtitle else 0)
    p_t.paragraph_format.line_spacing = 1.25
    r_t = p_t.add_run(title)
    set_run_font(r_t, preset.font_heading, 18, bold=True, color_hex=preset.colors.primary)

    if subtitle:
        p_sub = c_title.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.paragraph_format.space_before = Pt(2)
        p_sub.paragraph_format.space_after = Pt(0)
        p_sub.paragraph_format.line_spacing = 1.25
        r_sub = p_sub.add_run(subtitle)
        set_run_font(r_sub, preset.font_body, 13, italic=True, color_hex=preset.colors.text)

    # Khoảng trống đẩy bảng thông tin xuống dưới
    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(54)
    p_gap.paragraph_format.space_after = Pt(0)

    # Bảng thông tin metadata không viền
    info_rows: List[Tuple[str, str]] = []
    field_map = [
        ("report_code", "Mã tài liệu"),
        ("course", "Học phần / Dự án"),
        ("instructor", "Giảng viên hướng dẫn"),
        ("author", "Người thực hiện"),
        ("reviewer", "Người kiểm tra / Phê duyệt"),
        ("version", "Phiên bản"),
    ]
    for key, label in field_map:
        val = meta.get(key, "").strip()
        if val:
            info_rows.append((label, val))

    if info_rows:
        info_total = min(14.0, preset.printable_width_cm - 1.0)
        col0_w = round(info_total * 0.37, 2)
        col1_w = round(info_total - col0_w, 2)
        tbl_info = doc.add_table(rows=len(info_rows), cols=2)
        set_table_fixed_widths(tbl_info, [col0_w, col1_w])
        set_table_borders(tbl_info, color_hex="FFFFFF", sz="0", val="none", inside_v=False)
        for idx, (lbl, val) in enumerate(info_rows):
            row = tbl_info.rows[idx]
            set_row_cant_split(row, True)
            c0, c1 = row.cells[0], row.cells[1]
            set_cell_margins(c0, top=60, bottom=60, left=80, right=80)
            set_cell_margins(c1, top=60, bottom=60, left=80, right=80)
            p0 = c0.paragraphs[0]
            p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p0.paragraph_format.space_after = Pt(0)
            r0 = p0.add_run(f"{lbl}:")
            set_run_font(r0, preset.font_body, 12.5, bold=True, color_hex=preset.colors.secondary)

            p1 = c1.paragraphs[0]
            p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p1.paragraph_format.space_after = Pt(0)
            r1 = p1.add_run(val)
            set_run_font(r1, preset.font_body, 12.5, bold=False, color_hex=preset.colors.text)

    # Địa danh & Ngày tháng ở cuối bìa
    location = meta.get("location", "").strip()
    date_str = meta.get("date", "").strip()
    footer_line = ", ".join(x for x in (location, date_str) if x)
    if footer_line:
        p_loc = doc.add_paragraph()
        p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_loc.paragraph_format.space_before = Pt(54)
        p_loc.paragraph_format.space_after = Pt(0)
        r_loc = p_loc.add_run(footer_line)
        set_run_font(r_loc, preset.font_body, 12.5, bold=True, italic=True, color_hex=preset.colors.primary)


def _build_modern_cover(doc: docx.Document, preset: ReportPreset, meta: Dict[str, str]) -> None:
    org = meta.get("organization", "").strip()
    dept = meta.get("department", "").strip()
    report_type = meta.get("report_type", "TECHNICAL REPORT").strip().upper()
    title = meta.get("title", "Report Title").strip()
    subtitle = meta.get("subtitle", "").strip()

    # Thanh nhấn màu phía trên cùng
    tbl_bar = doc.add_table(rows=1, cols=1)
    set_table_fixed_widths(tbl_bar, [preset.printable_width_cm])
    set_table_borders(tbl_bar, color_hex=preset.colors.primary, sz="0", val="none", inside_v=False)
    bar_cell = tbl_bar.cell(0, 0)
    set_cell_background(bar_cell, preset.colors.primary)
    set_cell_margins(bar_cell, top=140, bottom=140, left=180, right=180)
    p_bar = bar_cell.paragraphs[0]
    p_bar.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_bar.paragraph_format.space_after = Pt(0)
    top_text = "  |  ".join(x for x in (org, dept) if x) or report_type
    r_bar = p_bar.add_run(top_text.upper())
    set_run_font(r_bar, preset.font_heading, 10.5, bold=True, color_hex="FFFFFF")

    p_type = doc.add_paragraph()
    p_type.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_type.paragraph_format.space_before = Pt(56)
    p_type.paragraph_format.space_after = Pt(8)
    r_type = p_type.add_run(report_type)
    set_run_font(r_type, preset.font_heading, 11, bold=True, color_hex=preset.colors.tertiary)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(12)
    p_title.paragraph_format.line_spacing = 1.15
    r_title = p_title.add_run(title)
    set_run_font(r_title, preset.font_heading, 26, bold=True, color_hex=preset.colors.primary)

    if subtitle:
        p_sub = doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(18)
        p_sub.paragraph_format.line_spacing = 1.3
        r_sub = p_sub.add_run(subtitle)
        set_run_font(r_sub, preset.font_body, 13, color_hex=preset.colors.muted)

    # Đường vạch accent
    p_rule = doc.add_paragraph()
    p_rule.paragraph_format.space_before = Pt(4)
    p_rule.paragraph_format.space_after = Pt(80)
    set_paragraph_bottom_border(p_rule, preset.colors.tertiary, sz="18", space="4")

    # Bảng metadata gọn nhẹ
    info_rows = []
    for key, label in [
        ("report_code", "Document ID"),
        ("author", "Author"),
        ("reviewer", "Reviewed By"),
        ("version", "Version"),
        ("date", "Date"),
        ("location", "Location"),
    ]:
        val = meta.get(key, "").strip()
        if val:
            info_rows.append((label, val))

    if info_rows:
        tbl_meta = doc.add_table(rows=len(info_rows), cols=2)
        set_table_fixed_widths(tbl_meta, [4.2, preset.printable_width_cm - 4.2])
        tblPr = tbl_meta._tbl.tblPr
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{preset.colors.border}"/>'
            f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{preset.colors.border}"/>'
            f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{preset.colors.code_bg}"/>'
            f'<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'</w:tblBorders>'
        )
        set_xml_child_ordered(tblPr, borders, "tblBorders", TBLPR_ORDER)

        for idx, (lbl, val) in enumerate(info_rows):
            row = tbl_meta.rows[idx]
            set_row_cant_split(row, True)
            c0, c1 = row.cells[0], row.cells[1]
            set_cell_margins(c0, top=80, bottom=80, left=80, right=80)
            set_cell_margins(c1, top=80, bottom=80, left=80, right=80)
            p0 = c0.paragraphs[0]
            p0.paragraph_format.space_after = Pt(0)
            r0 = p0.add_run(lbl.upper())
            set_run_font(r0, preset.font_body, 9.5, bold=True, color_hex=preset.colors.muted)

            p1 = c1.paragraphs[0]
            p1.paragraph_format.space_after = Pt(0)
            r1 = p1.add_run(val)
            set_run_font(r1, preset.font_body, 11, bold=False, color_hex=preset.colors.text)


def _build_admin_header_block(doc: docx.Document, preset: ReportPreset, meta: Dict[str, str]) -> None:
    """Khối tiêu đề hành chính chuẩn Nghị định 30/2020/NĐ-CP (không tách trang bìa)."""
    org = meta.get("organization", "CƠ QUAN CHỦ QUẢN").strip().upper()
    dept = meta.get("department", "ĐƠN VỊ BAN HÀNH").strip().upper()
    report_code = meta.get("report_code", "Số: .../BC-...").strip()
    location = meta.get("location", "Hà Nội").strip()
    date_str = meta.get("date", "ngày ... tháng ... năm ...").strip()
    title = meta.get("title", "BÁO CÁO").strip().upper()
    subtitle = meta.get("subtitle", "").strip()

    tbl = doc.add_table(rows=1, cols=2)
    left_w = round(preset.printable_width_cm * 0.41, 2)
    right_w = round(preset.printable_width_cm - left_w, 2)
    set_table_fixed_widths(tbl, [left_w, right_w])
    set_table_borders(tbl, color_hex="FFFFFF", sz="0", val="none", inside_v=False)
    c0, c1 = tbl.cell(0, 0), tbl.cell(0, 1)
    set_cell_margins(c0, top=20, bottom=40, left=20, right=60)
    set_cell_margins(c1, top=20, bottom=40, left=60, right=20)

    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(1)
    set_run_font(p0.add_run(org), preset.font_body, 12, bold=False, color_hex=preset.colors.text)

    p0b = c0.add_paragraph()
    p0b.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0b.paragraph_format.space_after = Pt(2)
    set_run_font(p0b.add_run(dept), preset.font_body, 12, bold=True, color_hex=preset.colors.text)

    p0c = c0.add_paragraph()
    p0c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0c.paragraph_format.space_after = Pt(4)
    set_run_font(p0c.add_run("—————"), preset.font_body, 10, color_hex=preset.colors.text)

    p0d = c0.add_paragraph()
    p0d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0d.paragraph_format.space_after = Pt(0)
    set_run_font(p0d.add_run(report_code), preset.font_body, 12.5, color_hex=preset.colors.text)

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_after = Pt(1)
    set_run_font(p1.add_run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"), preset.font_body, 12, bold=True, color_hex=preset.colors.text)

    p1b = c1.add_paragraph()
    p1b.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1b.paragraph_format.space_after = Pt(2)
    set_run_font(p1b.add_run("Độc lập - Tự do - Hạnh phúc"), preset.font_body, 13, bold=True, color_hex=preset.colors.text)

    p1c = c1.add_paragraph()
    p1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1c.paragraph_format.space_after = Pt(4)
    set_run_font(p1c.add_run("———————————"), preset.font_body, 10, color_hex=preset.colors.text)

    p1d = c1.add_paragraph()
    p1d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1d.paragraph_format.space_after = Pt(0)
    loc_date = f"{location}, {date_str}" if location else date_str
    set_run_font(p1d.add_run(loc_date), preset.font_body, 13, italic=True, color_hex=preset.colors.text)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(14)
    p_title.paragraph_format.space_after = Pt(4 if subtitle else 12)
    set_run_font(p_title.add_run(title), preset.font_heading, 14, bold=True, color_hex=preset.colors.primary)

    if subtitle:
        p_sub = doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(12)
        set_run_font(p_sub.add_run(subtitle), preset.font_body, 13.5, bold=True, color_hex=preset.colors.text)


def add_signature_block(doc: docx.Document, preset: ReportPreset,
                        left_title: str, left_name: str,
                        right_title: str, right_name: str) -> None:
    """Chèn bảng chữ ký nghiệm thu / ban hành 2 cột không viền ở cuối báo cáo."""
    tbl = doc.add_table(rows=1, cols=2)
    half = round(preset.printable_width_cm / 2.0, 2)
    set_table_fixed_widths(tbl, [half, round(preset.printable_width_cm - half, 2)])
    set_table_borders(tbl, color_hex="FFFFFF", sz="0", val="none", inside_v=False)
    set_row_cant_split(tbl.rows[0], True)

    for cell, role, person in ((tbl.cell(0, 0), left_title, left_name), (tbl.cell(0, 1), right_title, right_name)):
        set_cell_margins(cell, top=140, bottom=80, left=60, right=60)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        set_run_font(p.add_run(role.upper()), preset.font_body, preset.body_size_pt - 1, bold=True, color_hex=preset.colors.text)

        p_note = cell.add_paragraph()
        p_note.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_note.paragraph_format.space_after = Pt(42)
        set_run_font(p_note.add_run("(Ký và ghi rõ họ tên)"), preset.font_body, 10.5, italic=True, color_hex=preset.colors.muted)

        if person:
            p_name = cell.add_paragraph()
            p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_name.paragraph_format.space_after = Pt(0)
            set_run_font(p_name.add_run(person), preset.font_body, preset.body_size_pt - 0.5, bold=True, color_hex=preset.colors.text)
