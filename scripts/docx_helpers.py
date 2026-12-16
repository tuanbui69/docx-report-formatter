"""
docx_helpers.py
===============
Thư viện hàm thao tác Microsoft Word (.docx) và OOXML an toàn, chuẩn hóa
dành riêng cho luồng định dạng tài liệu. Mọi hàm sửa XML đều xóa phần tử
trùng lặp và chèn đúng thứ tự schema OOXML để tương thích hoàn hảo với
Microsoft Word, LibreOffice và Google Docs.
"""

import re
from typing import Callable, Dict, List, Optional, Sequence, Tuple

import docx
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from report_presets import ReportPreset, is_grayscale_hex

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

THEME_FONT_ATTRS = ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme")
FONT_REGION_ATTRS = ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia")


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


def _apply_rfonts_element(rPr, font_name: str) -> None:
    """Gán đủ 4 vùng font và xóa thuộc tính theme font để tránh Word tự nhảy phông."""
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        r_style = rPr.find(qn("w:rStyle"))
        if r_style is not None:
            r_style.addnext(rFonts)
        else:
            rPr.insert(0, rFonts)
    for attr in THEME_FONT_ATTRS:
        qn_attr = qn(attr)
        if qn_attr in rFonts.attrib:
            del rFonts.attrib[qn_attr]
    for attr in FONT_REGION_ATTRS:
        rFonts.set(qn(attr), font_name)


def set_run_font(
    run,
    font_name: str,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_hex: Optional[str] = None,
    underline: Optional[bool] = None,
    all_caps: Optional[bool] = None,
) -> None:
    """Thiết lập đầy đủ thuộc tính font (bao gồm 4 vùng ascii/hAnsi/cs/eastAsia cho tiếng Việt)."""
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    _apply_rfonts_element(rPr, font_name)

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
    if all_caps is not None:
        run.font.all_caps = all_caps


def set_style_font(
    style,
    font_name: str,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_hex: Optional[str] = None,
    all_caps: Optional[bool] = None,
) -> None:
    """Cấu hình font đầy đủ cho một Word Style."""
    style.font.name = font_name
    rPr = style.element.get_or_add_rPr()
    _apply_rfonts_element(rPr, font_name)

    if size_pt is not None:
        style.font.size = Pt(size_pt)
    if bold is not None:
        style.font.bold = bold
    if italic is not None:
        style.font.italic = italic
    if color_hex is not None:
        style.font.color.rgb = hex_to_rgb(color_hex)
    if all_caps is not None:
        style.font.all_caps = all_caps


def ensure_paragraph_style(
    doc: docx.Document,
    style_name: str,
    base_style=None,
    outline_level: Optional[int] = None,
):
    """
    Tìm style đoạn văn theo tên/ID; nếu file .docx gốc thiếu (Google Docs, WPS, PDF->Word)
    thì tự tạo mới để tránh KeyError và gắn outlineLvl cho TOC.
    """
    target_lower = style_name.strip().lower()
    target_compact = target_lower.replace(" ", "")
    style = None

    try:
        style = doc.styles[style_name]
    except KeyError:
        for st in doc.styles:
            if st.type != WD_STYLE_TYPE.PARAGRAPH:
                continue
            sname = (st.name or "").strip().lower()
            sid = (st.style_id or "").strip().lower()
            if sname == target_lower or sid == target_compact:
                style = st
                break

    if style is None:
        style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
        style.quick_style = True
        if base_style is not None:
            style.base_style = base_style

    if outline_level is not None:
        pPr = style.element.get_or_add_pPr()
        outline_el = parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="{outline_level}"/>')
        set_xml_child_ordered(pPr, outline_el, "outlineLvl", PPR_ORDER)

    return style


def section_is_landscape(section) -> bool:
    """Kiểm tra một section có đang ở khổ Ngang (Landscape) hay không."""
    if section.orientation == WD_ORIENT.LANDSCAPE:
        return True
    pw = section.page_width or 0
    ph = section.page_height or 0
    return pw > ph and ph > 0


def configure_page_setup(
    section,
    preset: ReportPreset,
    preserve_orientation: bool = True,
) -> float:
    """
    Thiết lập khổ giấy và lề trang cho một section (giữ nguyên hướng Ngang nếu có)
    và trả về bề rộng vùng in khả dụng (cm) của section đó.
    """
    is_land = preserve_orientation and section_is_landscape(section)
    if is_land:
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Cm(preset.page_height_cm)
        section.page_height = Cm(preset.page_width_cm)
    else:
        section.orientation = WD_ORIENT.PORTRAIT
        section.page_width = Cm(preset.page_width_cm)
        section.page_height = Cm(preset.page_height_cm)

    section.top_margin = Cm(preset.margin_top_cm)
    section.bottom_margin = Cm(preset.margin_bottom_cm)
    section.left_margin = Cm(preset.margin_left_cm)
    section.right_margin = Cm(preset.margin_right_cm)
    section.header_distance = Cm(preset.header_distance_cm)
    section.footer_distance = Cm(preset.footer_distance_cm)
    return preset.printable_width_for_section(is_landscape=is_land)


def configure_document_styles(doc: docx.Document, preset: ReportPreset) -> None:
    """Chuẩn hóa bộ styles gốc (Normal, Heading 1..3) theo preset."""
    normal = ensure_paragraph_style(doc, "Normal")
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
    # Giữ Normal = 0 để không làm lệch bảng dàn trang, Mục lục, Tiêu đề và danh sách kế thừa
    pf.first_line_indent = Cm(0)

    # Heading 1
    h1 = ensure_paragraph_style(doc, "Heading 1", base_style=normal, outline_level=0)
    set_style_font(
        h1,
        preset.font_heading,
        size_pt=preset.h1_size_pt,
        bold=preset.h1_bold,
        italic=False,
        color_hex=preset.colors.primary,
        all_caps=preset.h1_uppercase,
    )
    h1_pf = h1.paragraph_format
    h1_pf.space_before = Pt(preset.h1_space_before_pt)
    h1_pf.space_after = Pt(preset.h1_space_after_pt)
    h1_pf.line_spacing = 1.15
    h1_pf.keep_with_next = True
    h1_pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h1_pf.first_line_indent = Cm(0)

    # Heading 2
    h2 = ensure_paragraph_style(doc, "Heading 2", base_style=normal, outline_level=1)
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
    h3 = ensure_paragraph_style(doc, "Heading 3", base_style=normal, outline_level=2)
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

    has_toc_field = any(
        "TOC" in (instr.text or "").upper()
        for p in doc.paragraphs
        for instr in p._p.findall(".//" + qn("w:instrText"))
    )
    if has_toc_field:
        for toc_idx, is_lvl1 in ((1, True), (2, False), (3, False)):
            toc_name = f"toc {toc_idx}"
            toc_st = ensure_paragraph_style(doc, toc_name, base_style=normal)
            # Đảm bảo Word nhận diện đây là built-in style toc 1/2/3 thay vì customStyle
            toc_st.element.attrib.pop(qn("w:customStyle"), None)
            name_el = toc_st.element.find(qn("w:name"))
            if name_el is not None:
                name_el.set(qn("w:val"), toc_name)
            if toc_st.style_id.lower() == f"toc{toc_idx}" and toc_st.style_id != f"TOC{toc_idx}":
                toc_st.style_id = f"TOC{toc_idx}"
            set_style_font(
                toc_st,
                preset.font_body,
                all_caps=(preset.h1_uppercase if is_lvl1 else None),
            )

    if preset.monochrome:
        for st in doc.styles:
            if st.type != WD_STYLE_TYPE.PARAGRAPH:
                continue
            sname = (st.name or "").strip().lower()
            if sname in ("title", "subtitle", "tiêu đề", "phụ đề"):
                set_style_font(st, preset.font_heading, color_hex=preset.colors.primary)
                if sname in ("title", "tiêu đề"):
                    st_pPr = st.element.find(qn("w:pPr"))
                    if st_pPr is not None:
                        remove_xml_child(st_pPr, "pBdr")


def neutralize_element_colors_to_mono(el, border_hex: str = "1F1F1F", fill_hex: str = "F7F7F7") -> None:
    """Chuyển các màu sắc nổi (viền trang/đoạn/bảng, nền tô) trong phần tử XML sang thang đơn sắc."""
    for tag in ("pgBorders", "pBdr", "tblBorders", "tcBorders"):
        for bdr in ([el] if el.tag == qn(f"w:{tag}") else el.findall(".//" + qn(f"w:{tag}"))):
            for child in list(bdr):
                col = child.get(qn("w:color"))
                if col and not is_grayscale_hex(col):
                    child.set(qn("w:color"), border_hex.lstrip("#"))
                for attr in ("w:themeColor", "w:themeShade", "w:themeTint"):
                    qn_attr = qn(attr)
                    if qn_attr in child.attrib:
                        del child.attrib[qn_attr]

    for shd in el.findall(".//" + qn("w:shd")):
        fill = shd.get(qn("w:fill"))
        if fill and not is_grayscale_hex(fill):
            shd.set(qn("w:fill"), fill_hex.lstrip("#"))
        for attr in ("w:themeFill", "w:themeFillShade", "w:themeFillTint"):
            qn_attr = qn(attr)
            if qn_attr in shd.attrib:
                del shd.attrib[qn_attr]


def run_effective_color_hex(run) -> Optional[str]:
    """Đọc mã màu hex hiện tại của run (nếu có)."""
    rPr = run._r.rPr
    if rPr is None:
        return None
    col_el = rPr.find(qn("w:color"))
    return col_el.get(qn("w:val")) if col_el is not None else None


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


def remove_paragraph_bottom_border(paragraph) -> None:
    """Xóa đường kẻ bên dưới đoạn văn nếu có."""
    pPr = paragraph._p.pPr
    if pPr is not None:
        remove_xml_child(pPr, "pBdr")


def extract_pg_border_info(sectPr) -> Tuple[str, Dict[str, Optional[float]]]:
    """Đọc chế độ căn viền (offsetFrom) và khoảng đệm từng cạnh (pt) của w:pgBorders."""
    pg_borders = sectPr.find(qn("w:pgBorders"))
    if pg_borders is None:
        return ("text", {})
    offset_from = (pg_borders.get(qn("w:offsetFrom")) or "text").strip().lower()
    spaces: Dict[str, Optional[float]] = {}
    for side in ("top", "bottom", "left", "right"):
        side_el = pg_borders.find(qn(f"w:{side}"))
        if side_el is not None and (side_el.get(qn("w:val")) or "").lower() not in ("", "none", "nil"):
            sp_raw = side_el.get(qn("w:space"))
            try:
                spaces[side] = float(sp_raw) if sp_raw is not None else 0.0
            except ValueError:
                spaces[side] = 0.0
    return (offset_from, spaces)


def set_paragraph_bottom_frame(paragraph, width_cm: float, h_anchor: str = "page") -> None:
    """Gắn w:framePr cố định đoạn văn căn giữa theo chiều ngang và bám sát cạnh dưới vùng lề trang."""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.first_line_indent = Cm(0)

    pPr = paragraph._p.get_or_add_pPr()
    width_dxa = cm_to_dxa(max(4.0, width_cm))
    frame_el = parse_xml(
        f'<w:framePr {nsdecls("w")} w:w="{width_dxa}" w:hRule="auto" '
        f'w:vSpace="0" w:hSpace="0" w:wrap="around" '
        f'w:hAnchor="{h_anchor}" w:xAlign="center" '
        f'w:vAnchor="margin" w:yAlign="bottom"/>'
    )
    set_xml_child_ordered(pPr, frame_el, "framePr", PPR_ORDER)


def collapse_empty_paragraph(paragraph) -> None:
    """Thu gọn chiều cao đoạn trống (VD đoạn chứa sectPr cuối trang bìa) để tránh đẩy sang trang trắng."""
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pPr = paragraph._p.get_or_add_pPr()
    rpr_el = parse_xml(f'<w:rPr {nsdecls("w")}><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>')
    set_xml_child_ordered(pPr, rpr_el, "rPr", PPR_ORDER)


def add_field(
    paragraph,
    field_name: str,
    font_name: str,
    size_pt: float,
    italic: bool = False,
    bold: bool = False,
    color_hex: str = "595959",
    placeholder: str = "1",
) -> None:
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


def _clear_header_or_footer_content(part) -> None:
    """Xóa sạch nội dung văn bản và đường kẻ dư thừa trong Header/Footer."""
    if not part.paragraphs:
        return
    first_p = part.paragraphs[0]
    first_p.text = ""
    remove_paragraph_bottom_border(first_p)
    for extra_p in list(part.paragraphs[1:]):
        p_el = extra_p._p
        parent = p_el.getparent()
        if parent is not None:
            parent.remove(p_el)


def hf_part_has_content(hf_part) -> bool:
    """Kiểm tra một vùng Header/Footer có chứa văn bản, bảng, hình ảnh hay mã trường hay không."""
    if hf_part is None:
        return False
    for p in hf_part.paragraphs:
        if p.text.strip():
            return True
        el = p._p
        if (
            el.find(".//" + qn("w:drawing")) is not None
            or el.find(".//" + qn("w:pict")) is not None
            or el.find(".//" + qn("w:fldChar")) is not None
            or el.find(".//" + qn("w:fldSimple")) is not None
        ):
            return True
    for tbl in hf_part.tables:
        for row in tbl.rows:
            for cell in row.cells:
                if cell.text.strip():
                    return True
    return False


def sync_existing_header_footer_fonts(
    section,
    preset: ReportPreset,
    sync_header: bool = True,
    sync_footer: bool = True,
) -> None:
    """Giữ nguyên nội dung Header/Footer gốc nhưng đồng bộ font Unicode 4 vùng."""
    parts = []
    if sync_header:
        parts.extend([section.header, section.first_page_header])
    if sync_footer:
        parts.extend([section.footer, section.first_page_footer])
    for hf_part in parts:
        if hf_part is None:
            continue
        for p in hf_part.paragraphs:
            for r in p.runs:
                mono_hex = (
                    preset.colors.muted
                    if (preset.monochrome and not is_grayscale_hex(run_effective_color_hex(r)))
                    else None
                )
                set_run_font(r, preset.font_body, color_hex=mono_hex)
        for tbl in hf_part.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for cp in cell.paragraphs:
                        for r in cp.runs:
                            mono_hex = (
                                preset.colors.muted
                                if (preset.monochrome and not is_grayscale_hex(run_effective_color_hex(r)))
                                else None
                            )
                            set_run_font(r, preset.font_body, color_hex=mono_hex)
        if preset.monochrome:
            neutralize_element_colors_to_mono(hf_part._element, border_hex=preset.colors.border)


def _reset_hf_tab_stops(paragraph, printable_cm: float) -> None:
    """Xóa tab mặc định (4680/9360) kế thừa từ style Header/Footer và đặt tab phải sát lề phải."""
    pPr = paragraph._p.get_or_add_pPr()
    pos_dxa = cm_to_dxa(printable_cm)
    tabs_el = parse_xml(
        f'<w:tabs {nsdecls("w")}>'
        f'<w:tab w:val="clear" w:pos="4680"/>'
        f'<w:tab w:val="clear" w:pos="9360"/>'
        f'<w:tab w:val="right" w:pos="{pos_dxa}"/>'
        f'</w:tabs>'
    )
    set_xml_child_ordered(pPr, tabs_el, "tabs", PPR_ORDER)


def clear_section_header_footer(
    section,
    clear_header: bool = True,
    clear_footer: bool = True,
) -> None:
    """Ngắt liên kết và xóa sạch vùng Header/Footer được chọn cho một section."""
    if clear_header and clear_footer:
        section.different_first_page_header_footer = False
    target_parts = []
    if clear_header:
        target_parts.extend((section.header, section.first_page_header))
    if clear_footer:
        target_parts.extend((section.footer, section.first_page_footer))
    for part in target_parts:
        if part is None:
            continue
        if hasattr(part, "is_linked_to_previous"):
            part.is_linked_to_previous = False
        _clear_header_or_footer_content(part)


def setup_header_footer(
    section,
    preset: ReportPreset,
    header_left: str = "",
    header_right: str = "",
    footer_left: str = "",
    different_first_page: bool = False,
    use_section_pages: bool = False,
    section_printable_cm: Optional[float] = None,
    include_header: bool = True,
    include_footer: bool = True,
    clear_header: bool = False,
    clear_footer: bool = False,
    show_total_pages: bool = True,
) -> None:
    """Thiết lập Header (có đường kẻ mảnh) và Footer (Trang X / Y hoặc Trang X) cho section."""
    section.different_first_page_header_footer = different_first_page
    if different_first_page:
        _clear_header_or_footer_content(section.first_page_header)
        _clear_header_or_footer_content(section.first_page_footer)

    printable_cm = section_printable_cm if section_printable_cm is not None else preset.printable_width_cm
    color_muted = preset.colors.muted

    # Header
    header = section.header
    if clear_header or not include_header:
        if clear_header:
            header.is_linked_to_previous = False
            _clear_header_or_footer_content(header)
    else:
        header.is_linked_to_previous = False
        _clear_header_or_footer_content(header)
        hp = header.paragraphs[0]
        hp.paragraph_format.space_before = Pt(0)
        hp.paragraph_format.space_after = Pt(4)
        _reset_hf_tab_stops(hp, printable_cm)

        if header_left or header_right:
            hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
            if header_left:
                r_hl = hp.add_run(header_left)
                set_run_font(r_hl, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
            if header_right:
                r_tab = hp.add_run("\t" + header_right)
                set_run_font(r_tab, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
            set_paragraph_bottom_border(hp, preset.colors.border, sz="4", space="3")

    # Footer
    footer = section.footer
    if clear_footer or not include_footer:
        if clear_footer:
            footer.is_linked_to_previous = False
            _clear_header_or_footer_content(footer)
    else:
        footer.is_linked_to_previous = False
        _clear_header_or_footer_content(footer)
        fp = footer.paragraphs[0]
        fp.paragraph_format.space_before = Pt(4)
        fp.paragraph_format.space_after = Pt(0)
        _reset_hf_tab_stops(fp, printable_cm)
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT

        if footer_left:
            r_fl = fp.add_run(footer_left + "\t")
            set_run_font(r_fl, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
        else:
            fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        r_lbl = fp.add_run(f"{preset.page_number_label} ")
        set_run_font(r_lbl, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
        add_field(fp, "PAGE", preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
        if show_total_pages:
            r_slash = fp.add_run(" / ")
            set_run_font(r_slash, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)
            total_field = "SECTIONPAGES" if use_section_pages else "NUMPAGES"
            add_field(fp, total_field, preset.font_body, preset.hf_size_pt, italic=True, color_hex=color_muted)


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


def set_table_borders(
    table,
    color_hex: str = "A6B1C2",
    sz: str = "4",
    val: str = "single",
    inside_v: bool = True,
    outer_sides: bool = True,
    top_bottom_color_hex: Optional[str] = None,
    top_bottom_sz: Optional[str] = None,
) -> None:
    """Thiết lập viền bảng thanh mảnh (hỗ trợ khung lưới đầy đủ hoặc chỉ kẻ ngang booktabs)."""
    tblPr = table._tbl.tblPr
    clean_color = color_hex.lstrip("#")
    tb_color = (top_bottom_color_hex or clean_color).lstrip("#")
    tb_sz = top_bottom_sz or sz

    side_val = val if outer_sides else "none"
    side_sz = sz if outer_sides else "0"
    side_col = clean_color if outer_sides else "auto"

    v_val = val if inside_v else "none"
    v_sz = sz if inside_v else "0"
    v_col = clean_color if inside_v else "auto"

    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{tb_sz}" w:space="0" w:color="{tb_color}"/>'
        f'<w:left w:val="{side_val}" w:sz="{side_sz}" w:space="0" w:color="{side_col}"/>'
        f'<w:bottom w:val="{val}" w:sz="{tb_sz}" w:space="0" w:color="{tb_color}"/>'
        f'<w:right w:val="{side_val}" w:sz="{side_sz}" w:space="0" w:color="{side_col}"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{clean_color}"/>'
        f'<w:insideV w:val="{v_val}" w:sz="{v_sz}" w:space="0" w:color="{v_col}"/>'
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
        else:
            # Hàng có cấu trúc gộp cột bất quy tắc: tính theo gridSpan thực tế của từng w:tc
            col_cursor = 0
            seen_tcs = set()
            for cell in row.cells:
                tc = cell._tc
                if tc in seen_tcs:
                    continue
                seen_tcs.add(tc)
                tcPr = tc.tcPr
                gs_el = tcPr.find(qn("w:gridSpan")) if tcPr is not None else None
                try:
                    span = int(gs_el.get(qn("w:val"), "1")) if gs_el is not None else 1
                except ValueError:
                    span = 1
                span = max(1, span)
                if col_cursor < len(col_dxas):
                    end_idx = min(len(col_dxas), col_cursor + span)
                    span_dxa = sum(col_dxas[col_cursor:end_idx])
                    set_cell_width_dxa(cell, span_dxa)
                col_cursor += span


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


def _style_has_visible_borders(style) -> bool:
    """Kiểm tra style của bảng có định nghĩa viền hiển thị hay không."""
    if style is None:
        return False
    style_name = (style.name or "").lower()
    if "grid" in style_name:
        return True
    tblPr = style._element.find(qn("w:tblPr"))
    if tblPr is None:
        return False
    tblBorders = tblPr.find(qn("w:tblBorders"))
    if tblBorders is None:
        return False
    for child in tblBorders:
        val = child.get(qn("w:val"))
        if val not in (None, "none", "nil"):
            return True
    return False


def is_borderless_layout_table(table) -> bool:
    """Nhận diện bảng dàn trang không viền (như Quốc hiệu, Chữ ký, Header 2 cột)."""
    tblPr = table._tbl.tblPr
    tblBorders = tblPr.find(qn("w:tblBorders")) if tblPr is not None else None
    if tblBorders is not None:
        vals = [child.get(qn("w:val")) for child in tblBorders]
        if vals and all(v in ("none", "nil") for v in vals):
            return True
        if any(v not in (None, "none", "nil") for v in vals):
            return False

    style_has_borders = _style_has_visible_borders(table.style)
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
    if not style_has_borders and not has_cell_border:
        if len(table.rows) <= 2 and len(table.columns) <= 2:
            return True
    return False


def format_data_table(
    table,
    preset: ReportPreset,
    col_widths_cm: Optional[Sequence[float]] = None,
    has_header: bool = True,
    align_numeric_right: bool = True,
    printable_width_cm: Optional[float] = None,
    is_mono_fn: Optional[Callable[[object], bool]] = None,
) -> None:
    """Chuẩn hóa toàn diện một bảng dữ liệu trong tài liệu."""
    printable_cm = printable_width_cm if printable_width_cm is not None else preset.printable_width_cm
    num_cols = max((len(r.cells) for r in table.rows), default=1)

    if col_widths_cm is None:
        col_widths_cm = compute_smart_col_widths(table, printable_cm)
    elif len(col_widths_cm) == num_cols:
        total = sum(col_widths_cm)
        if total > 0 and abs(total - printable_cm) > 0.05:
            scale = printable_cm / total
            col_widths_cm = [round(w * scale, 2) for w in col_widths_cm]

    set_table_fixed_widths(table, col_widths_cm)
    is_horizontal = preset.table_border_style == "horizontal"
    rule_strong = (
        preset.colors.muted if preset.monochrome else preset.colors.secondary
    ).lstrip("#")
    if is_horizontal:
        set_table_borders(
            table,
            color_hex=preset.colors.border,
            sz="4",
            val="single",
            inside_v=False,
            outer_sides=False,
            top_bottom_color_hex=rule_strong,
            top_bottom_sz="6",
        )
    else:
        set_table_borders(table, color_hex=preset.colors.border, sz="4", val="single", inside_v=True)

    num_pattern = re.compile(r"^[\+\-]?[\d\s.,]+%?$|^(STT|#)$", re.IGNORECASE)

    for r_idx, row in enumerate(table.rows):
        is_hdr = has_header and r_idx == 0
        set_row_repeat_header(row, enabled=is_hdr)
        set_row_cant_split(row, enabled=True)

        seen_tc = set()
        for c_idx, cell in enumerate(row.cells):
            if cell._tc in seen_tc:
                continue
            seen_tc.add(cell._tc)

            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=90, bottom=90, left=120, right=120)

            tcPr_cell = cell._tc.get_or_add_tcPr()
            if is_horizontal and is_hdr:
                hdr_tc_bdr = parse_xml(
                    f'<w:tcBorders {nsdecls("w")}>'
                    f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{rule_strong}"/>'
                    f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                    f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{rule_strong}"/>'
                    f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                    f'</w:tcBorders>'
                )
                set_xml_child_ordered(tcPr_cell, hdr_tc_bdr, "tcBorders", TCPR_ORDER)
            else:
                remove_xml_child(tcPr_cell, "tcBorders")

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
                pPr = p._p.pPr
                has_num_pr = pPr is not None and pPr.find(qn("w:numPr")) is not None
                if not has_num_pr:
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
                    if is_mono_fn and is_mono_fn(run):
                        set_run_font(
                            run,
                            preset.font_mono,
                            size_pt=max(8.5, preset.table_font_size_pt - 1.0),
                            color_hex=preset.colors.secondary,
                        )
                        continue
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
            if r_idx == 0 and cell.text.strip().upper() in ("STT", "#"):
                max_lens[c_idx] = min(max_lens[c_idx], 4.0)
            else:
                weight = min(max(text_len, 4), 48)
                if weight > max_lens[c_idx]:
                    max_lens[c_idx] = float(weight)

    if table.rows and len(table.rows[0].cells) == num_cols:
        first_hdr = table.rows[0].cells[0].text.strip().upper()
        if first_hdr in ("STT", "#"):
            max_lens[0] = 3.2

    total_weight = sum(max_lens) or float(num_cols)
    min_col = min(1.4, total_width_cm / (num_cols * 1.5))
    raw_widths = [max(min_col, total_width_cm * (w / total_weight)) for w in max_lens]
    scale = total_width_cm / sum(raw_widths)
    widths = [round(w * scale, 2) for w in raw_widths]
    diff = round(total_width_cm - sum(widths), 2)
    if diff != 0 and widths:
        max_idx = max(range(len(widths)), key=lambda i: widths[i])
        widths[max_idx] = round(widths[max_idx] + diff, 2)
    return widths
