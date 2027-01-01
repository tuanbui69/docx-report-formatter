"""
backend_docx.py
===============
Backend định dạng OOXML chạy trên `python-docx` + `lxml`, thực thi chính xác
quy chuẩn từ `report_spec.py` và kế hoạch phân tích từ `doc_analyzer.py`.

Cũng xuất các helper OOXML cơ bản (`set_xml_child_ordered`, `remove_xml_child`,
`set_table_fixed_widths`, `set_table_borders`, `set_paragraph_bottom_frame`,
`collapse_empty_paragraph`, `set_cell_margins`, `set_row_cant_split`) phục vụ
tái tạo báo cáo mẫu trong `examples/create_sample_report.py`.
"""

import copy
import os
import tempfile
from typing import Any, Dict, List, Optional, Sequence, Tuple

import docx
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from doc_analyzer import (
    CanonicalStyleRegistry,
    SectionSnapshot,
    compute_cover_section_margins_cm,
    compute_section_page_plans,
    detect_cover_section,
    detect_heading_level,
    detect_single_section_cover,
    extract_paragraph_text,
    extract_pg_border_info_el,
    get_body_sections_and_maps,
    get_p_style_id,
    get_sect_pg_num_type_el,
    inspect_hf_element_stats,
    is_borderless_layout_table_el,
    is_caption_text,
    is_cover_location_date,
    is_frontmatter_heading_text,
    is_major_unnumbered_heading,
    is_mono_run_el,
    is_non_indented_list_like,
    is_numeric_cell,
    is_short_index_cell,
    is_single_box_table_el,
    is_table_caption_text,
    paragraph_direct_jc,
    paragraph_effective_jc,
    paragraph_field_instrs,
    paragraph_has_drawing,
    paragraph_has_field,
    paragraph_has_frame,
    paragraph_has_hyperlink,
    paragraph_has_numbering,
    paragraph_has_page_break_before,
    paragraph_is_all_bold,
    paragraph_is_all_mono,
    paragraph_is_list,
    paragraph_left_indent_dxa,
    paragraph_max_size_pt,
    paragraph_page_break_flags,
    plan_auto_section_splits,
    resolve_data_table_col_widths,
    run_color_hex_el,
    run_size_pt_el,
    section_is_landscape_el,
    extract_existing_col_widths_cm_el,
)
from ooxml_audit import audit_docx
from report_spec import (
    FONT_REGION_ATTRS,
    PPR_ORDER,
    RPR_ORDER,
    ReportSpec,
    SECTPR_ORDER,
    TBLPR_ORDER,
    TCPR_ORDER,
    THEME_FONT_ATTRS,
    W_NS,
    cm_to_dxa,
    cm_to_emu,
    is_grayscale_hex,
    pt_to_half_pt,
    pt_to_twips,
)

# =============================================================================
# Low-Level OOXML Helpers (lxml / python-docx)
# =============================================================================


def hex_to_rgb(hex_color: str) -> RGBColor:
    clean = hex_color.strip().lstrip("#")
    if len(clean) != 6:
        raise ValueError(f"Mã màu hex không hợp lệ: {hex_color}")
    return RGBColor(int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16))


def insert_xml_child_ordered(parent, new_el, tag_local: str, order_list: Sequence[str]) -> None:
    """Chèn phần tử mới theo đúng thứ tự schema OOXML mà không xóa các phần tử cùng thẻ."""
    if tag_local not in order_list:
        parent.append(new_el)
        return
    target_idx = order_list.index(tag_local)
    order_map = {qn(f"w:{name}"): idx for idx, name in enumerate(order_list)}
    for idx, child in enumerate(list(parent)):
        if order_map.get(child.tag, len(order_list)) > target_idx:
            parent.insert(idx, new_el)
            return
    parent.append(new_el)


def set_xml_child_ordered(parent, new_el, tag_local: str, order_list: Sequence[str]) -> None:
    """Xóa phần tử trùng tên và chèn phần tử mới theo đúng thứ tự schema OOXML."""
    target_qn = qn(f"w:{tag_local}")
    for existing in list(parent.findall(target_qn)):
        parent.remove(existing)
    insert_xml_child_ordered(parent, new_el, tag_local, order_list)


def remove_xml_child(parent, tag_local: str) -> None:
    target_qn = qn(f"w:{tag_local}")
    for existing in list(parent.findall(target_qn)):
        parent.remove(existing)


def _set_rpr_font_el(
    rPr,
    font_name: str,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_hex: Optional[str] = None,
    all_caps: Optional[bool] = None,
) -> None:
    """Cấu hình font 4 vùng Unicode, xóa theme font, đồng bộ cả sz/szCs và thứ tự RPR_ORDER."""
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        set_xml_child_ordered(rPr, rFonts, "rFonts", RPR_ORDER)
    for attr in THEME_FONT_ATTRS:
        rFonts.attrib.pop(qn(f"w:{attr}"), None)
    for attr in FONT_REGION_ATTRS:
        rFonts.set(qn(f"w:{attr}"), font_name)

    if bold is not None:
        for tag in ("b", "bCs"):
            el = OxmlElement(f"w:{tag}")
            if not bold:
                el.set(qn("w:val"), "0")
            set_xml_child_ordered(rPr, el, tag, RPR_ORDER)

    if italic is not None:
        for tag in ("i", "iCs"):
            el = OxmlElement(f"w:{tag}")
            if not italic:
                el.set(qn("w:val"), "0")
            set_xml_child_ordered(rPr, el, tag, RPR_ORDER)

    if all_caps is not None:
        if all_caps:
            set_xml_child_ordered(rPr, OxmlElement("w:caps"), "caps", RPR_ORDER)
        else:
            el = OxmlElement("w:caps")
            el.set(qn("w:val"), "0")
            set_xml_child_ordered(rPr, el, "caps", RPR_ORDER)

    if color_hex is not None:
        col = OxmlElement("w:color")
        col.set(qn("w:val"), color_hex.lstrip("#").upper())
        set_xml_child_ordered(rPr, col, "color", RPR_ORDER)

    if size_pt is not None:
        hp = str(pt_to_half_pt(size_pt))
        for tag in ("sz", "szCs"):
            el = OxmlElement(f"w:{tag}")
            el.set(qn("w:val"), hp)
            set_xml_child_ordered(rPr, el, tag, RPR_ORDER)


def _set_run_font_el(
    r_el,
    font_name: str,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_hex: Optional[str] = None,
    all_caps: Optional[bool] = None,
) -> None:
    rPr = r_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        r_el.insert(0, rPr)
    _set_rpr_font_el(
        rPr,
        font_name,
        size_pt=size_pt,
        bold=bold,
        italic=italic,
        color_hex=color_hex,
        all_caps=all_caps,
    )


def _set_p_jc_el(p_el, val: str) -> None:
    pPr = p_el.get_or_add_pPr()
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), val)
    set_xml_child_ordered(pPr, jc, "jc", PPR_ORDER)


def _set_p_indent_el(
    p_el,
    *,
    first_line_cm: Optional[float] = None,
    left_cm: Optional[float] = None,
) -> None:
    pPr = p_el.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        set_xml_child_ordered(pPr, ind, "ind", PPR_ORDER)
    if first_line_cm is not None:
        ind.attrib.pop(qn("w:hanging"), None)
        ind.set(qn("w:firstLine"), str(cm_to_dxa(first_line_cm)))
    if left_cm is not None:
        ind.attrib.pop(qn("w:start"), None)
        ind.set(qn("w:left"), str(cm_to_dxa(left_cm)))


def _set_p_spacing_el(
    p_el,
    *,
    line_mult: Optional[float] = None,
    before_pt: Optional[float] = None,
    after_pt: Optional[float] = None,
) -> None:
    pPr = p_el.get_or_add_pPr()
    sp = pPr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        set_xml_child_ordered(pPr, sp, "spacing", PPR_ORDER)
    if line_mult is not None:
        sp.set(qn("w:line"), str(int(round(line_mult * 240))))
        sp.set(qn("w:lineRule"), "auto")
    if before_pt is not None:
        sp.set(qn("w:before"), str(pt_to_twips(before_pt)))
    if after_pt is not None:
        sp.set(qn("w:after"), str(pt_to_twips(after_pt)))


def _set_p_keep_next_el(p_el, enabled: bool = True) -> None:
    if enabled:
        pPr = p_el.get_or_add_pPr()
        set_xml_child_ordered(pPr, OxmlElement("w:keepNext"), "keepNext", PPR_ORDER)
    else:
        pPr = p_el.pPr
        if pPr is not None:
            remove_xml_child(pPr, "keepNext")


def _set_p_page_break_before_el(p_el, enabled: bool = True) -> None:
    if enabled:
        pPr = p_el.get_or_add_pPr()
        set_xml_child_ordered(pPr, OxmlElement("w:pageBreakBefore"), "pageBreakBefore", PPR_ORDER)
    else:
        pPr = p_el.pPr
        if pPr is not None:
            remove_xml_child(pPr, "pageBreakBefore")


def set_paragraph_bottom_border(paragraph, color_hex: str, sz: str = "6", space: str = "4") -> None:
    p_el = paragraph._p if hasattr(paragraph, "_p") else paragraph
    pPr = p_el.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="{space}" w:color="{color_hex.lstrip("#")}"/>'
        f'</w:pBdr>'
    )
    set_xml_child_ordered(pPr, pBdr, "pBdr", PPR_ORDER)


def remove_paragraph_bottom_border(paragraph) -> None:
    p_el = paragraph._p if hasattr(paragraph, "_p") else paragraph
    pPr = p_el.pPr
    if pPr is not None:
        remove_xml_child(pPr, "pBdr")


def set_paragraph_bottom_frame(paragraph, width_cm: float, h_anchor: str = "page") -> None:
    """Cố định đoạn địa điểm & thời gian cuối bìa căn giữa sát đáy trang."""
    p_el = paragraph._p if hasattr(paragraph, "_p") else paragraph
    _set_p_jc_el(p_el, "center")
    _set_p_spacing_el(p_el, line_mult=1.0, before_pt=0.0, after_pt=0.0)
    _set_p_indent_el(p_el, first_line_cm=0.0, left_cm=0.0)
    pPr = p_el.get_or_add_pPr()
    width_dxa = cm_to_dxa(max(4.0, width_cm))
    frame_el = parse_xml(
        f'<w:framePr {nsdecls("w")} w:w="{width_dxa}" w:hRule="auto" '
        f'w:vSpace="0" w:hSpace="0" w:wrap="around" '
        f'w:hAnchor="{h_anchor}" w:xAlign="center" '
        f'w:vAnchor="margin" w:yAlign="bottom"/>'
    )
    set_xml_child_ordered(pPr, frame_el, "framePr", PPR_ORDER)


def collapse_empty_paragraph(paragraph) -> None:
    p_el = paragraph._p if hasattr(paragraph, "_p") else paragraph
    _set_p_spacing_el(p_el, line_mult=1.0, before_pt=0.0, after_pt=0.0)
    pPr = p_el.get_or_add_pPr()
    rpr_el = parse_xml(f'<w:rPr {nsdecls("w")}><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>')
    set_xml_child_ordered(pPr, rpr_el, "rPr", PPR_ORDER)


def neutralize_element_colors_to_mono(el, border_hex: str = "808080", fill_hex: str = "F2F2F2") -> None:
    """Trung hòa màu nổi trên viền và nền shading về bảng màu cơ bản 4 màu."""
    for tag in ("pgBorders", "pBdr", "tblBorders", "tcBorders"):
        targets = [el] if el.tag == qn(f"w:{tag}") else el.findall(".//" + qn(f"w:{tag}"))
        for bdr in targets:
            for child in list(bdr):
                col = child.get(qn("w:color"))
                if col and not is_grayscale_hex(col):
                    child.set(qn("w:color"), border_hex.lstrip("#"))
                for attr in ("w:themeColor", "w:themeShade", "w:themeTint"):
                    child.attrib.pop(qn(attr), None)

    for shd in el.findall(".//" + qn("w:shd")):
        fill = shd.get(qn("w:fill"))
        if fill and not is_grayscale_hex(fill):
            shd.set(qn("w:fill"), fill_hex.lstrip("#"))
        for attr in ("w:themeFill", "w:themeFillShade", "w:themeFillTint"):
            shd.attrib.pop(qn(attr), None)


def enable_update_fields_on_open(doc: docx.Document) -> None:
    settings = doc.settings.element
    remove_xml_child(settings, "updateFields")
    settings.append(parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>'))


def set_cover_double_border(sectPr, color_hex: str = "000000") -> None:
    """Vẽ khung viền đôi (#000000) chuẩn báo cáo mẫu cho section trang bìa."""
    pg_bdr = parse_xml(
        f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page" w:zOrder="front" w:display="allPages">'
        f'<w:top w:val="double" w:sz="12" w:space="24" w:color="{color_hex.lstrip("#")}"/>'
        f'<w:left w:val="double" w:sz="12" w:space="24" w:color="{color_hex.lstrip("#")}"/>'
        f'<w:bottom w:val="double" w:sz="12" w:space="24" w:color="{color_hex.lstrip("#")}"/>'
        f'<w:right w:val="double" w:sz="12" w:space="24" w:color="{color_hex.lstrip("#")}"/>'
        f'</w:pgBorders>'
    )
    set_xml_child_ordered(sectPr, pg_bdr, "pgBorders", SECTPR_ORDER)


# =============================================================================
# Table Helpers (lxml / python-docx)
# =============================================================================


def set_cell_background(cell, fill_hex: str) -> None:
    tc_el = cell._tc if hasattr(cell, "_tc") else cell
    tcPr = tc_el.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex.lstrip("#")}"/>')
    set_xml_child_ordered(tcPr, shd, "shd", TCPR_ORDER)


def set_cell_margins(cell, top: int = 90, bottom: int = 90, left: int = 120, right: int = 120) -> None:
    tc_el = cell._tc if hasattr(cell, "_tc") else cell
    tcPr = tc_el.get_or_add_tcPr()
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
    tc_el = cell._tc if hasattr(cell, "_tc") else cell
    tcPr = tc_el.get_or_add_tcPr()
    tcW = parse_xml(f'<w:tcW {nsdecls("w")} w:w="{width_dxa}" w:type="dxa"/>')
    set_xml_child_ordered(tcPr, tcW, "tcW", TCPR_ORDER)


def set_table_borders(
    table,
    color_hex: str = "808080",
    sz: str = "4",
    val: str = "single",
    inside_v: bool = True,
) -> None:
    tbl_el = table._tbl if hasattr(table, "_tbl") else table
    tblPr = tbl_el.tblPr
    v_val = val if inside_v else "none"
    v_sz = sz if inside_v else "0"
    c = color_hex.lstrip("#")
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{c}"/>'
        f'<w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{c}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{c}"/>'
        f'<w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{c}"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{c}"/>'
        f'<w:insideV w:val="{v_val}" w:sz="{v_sz}" w:space="0" w:color="{c}"/>'
        f'</w:tblBorders>'
    )
    set_xml_child_ordered(tblPr, borders, "tblBorders", TBLPR_ORDER)


def set_table_fixed_widths(table, col_widths_cm: Sequence[float]) -> None:
    tbl_el = table._tbl if hasattr(table, "_tbl") else table
    col_dxas = [cm_to_dxa(w) for w in col_widths_cm]
    total_dxa = sum(col_dxas)

    tblPr = tbl_el.tblPr
    set_xml_child_ordered(tblPr, parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>'), "tblW", TBLPR_ORDER)
    set_xml_child_ordered(tblPr, parse_xml(f'<w:jc {nsdecls("w")} w:val="center"/>'), "jc", TBLPR_ORDER)
    set_xml_child_ordered(tblPr, parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'), "tblLayout", TBLPR_ORDER)

    tblGrid = tbl_el.find(qn("w:tblGrid"))
    if tblGrid is None:
        tblGrid = OxmlElement("w:tblGrid")
        tbl_el.insert(1, tblGrid)
    for ch in list(tblGrid):
        tblGrid.remove(ch)
    for dxa in col_dxas:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(dxa))
        tblGrid.append(gc)

    for tr in tbl_el.findall(qn("w:tr")):
        col_cursor = 0
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.get_or_add_tcPr()
            gs = tcPr.find(qn("w:gridSpan"))
            try:
                span = max(1, int(gs.get(qn("w:val")) or "1")) if gs is not None else 1
            except ValueError:
                span = 1
            if col_cursor < len(col_dxas):
                end_idx = min(len(col_dxas), col_cursor + span)
                set_cell_width_dxa(tc, sum(col_dxas[col_cursor:end_idx]))
            col_cursor += span


def set_row_cant_split(row, enabled: bool = True) -> None:
    tr_el = row._tr if hasattr(row, "_tr") else row
    trPr = tr_el.get_or_add_trPr()
    remove_xml_child(trPr, "cantSplit")
    if enabled:
        trPr.append(OxmlElement("w:cantSplit"))


def _set_row_repeat_header_el(tr_el, enabled: bool = True) -> None:
    trPr = tr_el.get_or_add_trPr()
    remove_xml_child(trPr, "tblHeader")
    if enabled:
        trPr.append(OxmlElement("w:tblHeader"))


# =============================================================================
# Stage 0: Safe Auto Section Splitting
# =============================================================================


def _strip_leading_page_breaks(p_el) -> None:
    """Xóa pageBreakBefore và <w:br w:type='page'/> ở đầu đoạn khi chuyển thành Section Break."""
    _set_p_page_break_before_el(p_el, False)
    for r_el in list(p_el.findall(qn("w:r"))):
        removed_any = False
        stop = False
        for ch in list(r_el):
            if ch.tag == qn("w:rPr"):
                continue
            if ch.tag == qn("w:br") and (ch.get(qn("w:type")) or "").lower() == "page":
                r_el.remove(ch)
                removed_any = True
            elif ch.tag == qn("w:t") and not (ch.text or "").strip():
                continue
            else:
                stop = True
                break
        if removed_any and not [c for c in list(r_el) if c.tag != qn("w:rPr")]:
            p_el.remove(r_el)
        if stop:
            break


def _strip_trailing_page_breaks(p_el) -> None:
    """Xóa <w:br w:type='page'/> ở cuối đoạn trước điểm chèn Section Break."""
    for r_el in reversed(list(p_el.findall(qn("w:r")))):
        removed_any = False
        stop = False
        for ch in reversed(list(r_el)):
            if ch.tag == qn("w:rPr"):
                continue
            if ch.tag == qn("w:br") and (ch.get(qn("w:type")) or "").lower() == "page":
                r_el.remove(ch)
                removed_any = True
            elif ch.tag == qn("w:t") and not (ch.text or "").strip():
                continue
            else:
                stop = True
                break
        if removed_any and not [c for c in list(r_el) if c.tag != qn("w:rPr")]:
            p_el.remove(r_el)
        if stop:
            break


def _apply_auto_section_splits(doc: docx.Document, style_reg: CanonicalStyleRegistry, detect_headings: bool) -> int:
    body = doc.element.body
    splits = plan_auto_section_splits(body, style_reg, detect_headings=detect_headings, w_ns=W_NS)
    if not splits:
        return 0

    sections, _, _ = get_body_sections_and_maps(body, W_NS)
    children = list(body)

    splits_by_sec: Dict[int, List] = {}
    for sp in splits:
        splits_by_sec.setdefault(sp.source_section, []).append(sp)

    for sec_idx in sorted(splits_by_sec.keys(), reverse=True):
        sec_splits = sorted(splits_by_sec[sec_idx], key=lambda s: s.body_child_index)
        host_sectPr = sections[sec_idx]
        orig_sectPr = copy.deepcopy(host_sectPr)
        has_cover_split = any(sp.kind == "after_cover" for sp in sec_splits)

        # Phần cuối cùng (host_sectPr) kế thừa Header/Footer từ phần đầu tiên của section gốc,
        # không lặp lại titlePg/pgNumType của trang đầu gốc và luôn bắt đầu trên trang mới.
        for tag in ("headerReference", "footerReference", "titlePg", "pgNumType"):
            remove_xml_child(host_sectPr, tag)
        if has_cover_split:
            remove_xml_child(host_sectPr, "pgBorders")
        type_el = OxmlElement("w:type")
        type_el.set(qn("w:val"), "nextPage")
        set_xml_child_ordered(host_sectPr, type_el, "type", SECTPR_ORDER)

        # Chèn ngược từ ranh giới cuối về đầu để giữ ổn định vị trí phần tử con trong body
        for pos_in_sec in range(len(sec_splits) - 1, -1, -1):
            sp = sec_splits[pos_in_sec]
            target_el = children[sp.body_child_index]
            prev_el = children[sp.body_child_index - 1] if sp.body_child_index > 0 else None

            # Loại bỏ ngắt trang dư thừa tại ranh giới
            if target_el.tag == qn("w:p"):
                _strip_leading_page_breaks(target_el)
            if prev_el is not None and prev_el.tag == qn("w:p"):
                _strip_trailing_page_breaks(prev_el)

            ending_sectPr = copy.deepcopy(orig_sectPr)
            if pos_in_sec == 0:
                # Section đầu tiên giữ headerReference, footerReference, titlePg, pgNumType
                # và kiểu section gốc để các section sau kế thừa tự nhiên và --keep-hf bảo toàn gốc.
                if sp.kind != "after_cover":
                    remove_xml_child(ending_sectPr, "pgBorders")
            else:
                for tag in ("headerReference", "footerReference", "titlePg", "pgNumType"):
                    remove_xml_child(ending_sectPr, tag)
                remove_xml_child(ending_sectPr, "pgBorders")
                mid_type = OxmlElement("w:type")
                mid_type.set(qn("w:val"), "nextPage")
                set_xml_child_ordered(ending_sectPr, mid_type, "type", SECTPR_ORDER)

            # Gắn ending_sectPr vào đoạn liền trước hoặc tạo carrier <w:p> thu gọn nếu liền trước là bảng
            can_attach_prev = (
                prev_el is not None
                and prev_el.tag == qn("w:p")
                and (prev_el.pPr is None or prev_el.pPr.find(qn("w:sectPr")) is None)
            )
            if can_attach_prev:
                pPr = prev_el.get_or_add_pPr()
                set_xml_child_ordered(pPr, ending_sectPr, "sectPr", PPR_ORDER)
            else:
                carrier = OxmlElement("w:p")
                pPr = OxmlElement("w:pPr")
                carrier.append(pPr)
                collapse_empty_paragraph(carrier)
                set_xml_child_ordered(pPr, ending_sectPr, "sectPr", PPR_ORDER)
                target_el.addprevious(carrier)

    return len(splits)


# =============================================================================
# Stage 1: Styles Configuration (Canonical Style Registry Aware)
# =============================================================================


def _ensure_style_element(
    doc: docx.Document,
    style_reg: CanonicalStyleRegistry,
    canonical_name: str,
    default_id: str,
    *,
    base_style_id: Optional[str] = None,
    outline_level: Optional[int] = None,
    builtin_no_custom: bool = False,
):
    """Tìm style theo tên chuẩn (kể cả Word tiếng Việt) hoặc tạo mới đúng schema OOXML."""
    styles_root = doc.styles.element
    existing_id = style_reg.style_id_for_canonical(canonical_name, "paragraph")
    style_el = None
    if existing_id:
        for s_el in styles_root.findall(qn("w:style")):
            if s_el.get(qn("w:styleId")) == existing_id:
                style_el = s_el
                break

    if style_el is None:
        style_el = OxmlElement("w:style")
        style_el.set(qn("w:type"), "paragraph")
        style_el.set(qn("w:styleId"), default_id)
        name_el = OxmlElement("w:name")
        name_el.set(qn("w:val"), canonical_name)
        style_el.append(name_el)
        if base_style_id:
            bo = OxmlElement("w:basedOn")
            bo.set(qn("w:val"), base_style_id)
            style_el.append(bo)
        style_el.append(OxmlElement("w:qFormat"))
        styles_root.append(style_el)
    elif builtin_no_custom:
        style_el.attrib.pop(qn("w:customStyle"), None)

    if outline_level is not None:
        pPr = style_el.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            style_el.append(pPr)
        ol = OxmlElement("w:outlineLvl")
        ol.set(qn("w:val"), str(outline_level))
        set_xml_child_ordered(pPr, ol, "outlineLvl", PPR_ORDER)

    return style_el


def _set_style_ppr(
    style_el,
    *,
    jc: Optional[str] = None,
    line_mult: Optional[float] = None,
    before_pt: Optional[float] = None,
    after_pt: Optional[float] = None,
    first_line_cm: Optional[float] = None,
    left_cm: Optional[float] = None,
    keep_next: Optional[bool] = None,
    keep_lines: Optional[bool] = None,
    clear_page_break_before: bool = False,
) -> None:
    pPr = style_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        style_el.append(pPr)

    if keep_next is not None:
        if keep_next:
            set_xml_child_ordered(pPr, OxmlElement("w:keepNext"), "keepNext", PPR_ORDER)
        else:
            remove_xml_child(pPr, "keepNext")
    if keep_lines is not None:
        if keep_lines:
            set_xml_child_ordered(pPr, OxmlElement("w:keepLines"), "keepLines", PPR_ORDER)
        else:
            remove_xml_child(pPr, "keepLines")
    if clear_page_break_before:
        remove_xml_child(pPr, "pageBreakBefore")

    if line_mult is not None or before_pt is not None or after_pt is not None:
        sp = pPr.find(qn("w:spacing"))
        if sp is None:
            sp = OxmlElement("w:spacing")
            set_xml_child_ordered(pPr, sp, "spacing", PPR_ORDER)
        if line_mult is not None:
            sp.set(qn("w:line"), str(int(round(line_mult * 240))))
            sp.set(qn("w:lineRule"), "auto")
        if before_pt is not None:
            sp.set(qn("w:before"), str(pt_to_twips(before_pt)))
        if after_pt is not None:
            sp.set(qn("w:after"), str(pt_to_twips(after_pt)))

    if first_line_cm is not None or left_cm is not None:
        ind = pPr.find(qn("w:ind"))
        if ind is None:
            ind = OxmlElement("w:ind")
            set_xml_child_ordered(pPr, ind, "ind", PPR_ORDER)
        if first_line_cm is not None:
            ind.attrib.pop(qn("w:hanging"), None)
            ind.set(qn("w:firstLine"), str(cm_to_dxa(first_line_cm)))
        if left_cm is not None:
            ind.attrib.pop(qn("w:start"), None)
            ind.set(qn("w:left"), str(cm_to_dxa(left_cm)))

    if jc is not None:
        jc_el = OxmlElement("w:jc")
        jc_el.set(qn("w:val"), jc)
        set_xml_child_ordered(pPr, jc_el, "jc", PPR_ORDER)


def _set_style_rpr(
    style_el,
    font_name: str,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_hex: Optional[str] = None,
    all_caps: Optional[bool] = None,
) -> None:
    rPr = style_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        style_el.append(rPr)
    _set_rpr_font_el(
        rPr,
        font_name,
        size_pt=size_pt,
        bold=bold,
        italic=italic,
        color_hex=color_hex,
        all_caps=all_caps,
    )


def _configure_styles(doc: docx.Document, spec: ReportSpec, style_reg: CanonicalStyleRegistry) -> CanonicalStyleRegistry:
    """Chuẩn hóa Normal, Heading 1–4, TOC 1–4, TableofFigures, Title/Subtitle."""
    normal_el = _ensure_style_element(doc, style_reg, "Normal", "Normal")
    normal_id = normal_el.get(qn("w:styleId")) or "Normal"
    _set_style_rpr(
        normal_el,
        spec.font_body,
        size_pt=spec.body_size_pt,
        bold=False,
        italic=False,
        color_hex=spec.colors.text,
    )
    _set_style_ppr(
        normal_el,
        jc="both" if spec.body_align == "justify" else "left",
        line_mult=spec.line_spacing,
        before_pt=spec.space_before_pt,
        after_pt=spec.space_after_pt,
        first_line_cm=0.0,
        left_cm=0.0,
    )

    for lvl in (1, 2, 3, 4):
        sz, bold, italic, sb, sa, align, caps = spec.heading_params(lvl)
        h_el = _ensure_style_element(
            doc,
            style_reg,
            f"heading {lvl}",
            f"Heading{lvl}",
            base_style_id=normal_id,
            outline_level=lvl - 1,
        )
        _set_style_rpr(
            h_el,
            spec.font_heading,
            size_pt=sz,
            bold=bold,
            italic=italic,
            color_hex=spec.colors.text,
            all_caps=(caps if lvl == 1 else None),
        )
        _set_style_ppr(
            h_el,
            jc=align,
            line_mult=1.15,
            before_pt=sb,
            after_pt=sa,
            first_line_cm=0.0,
            left_cm=0.0,
            keep_next=True,
            keep_lines=True,
            clear_page_break_before=(lvl == 1),
        )

    # Caption style (đặt italic ở mức style thay vì run để Word TableofFigures giữ chữ đứng khi F9)
    cap_el = _ensure_style_element(
        doc,
        style_reg,
        "caption",
        "Caption",
        base_style_id=normal_id,
        builtin_no_custom=True,
    )
    _set_style_rpr(
        cap_el,
        spec.font_body,
        size_pt=spec.caption_size_pt,
        bold=False,
        italic=spec.caption_italic,
        color_hex=spec.colors.text,
    )
    _set_style_ppr(
        cap_el,
        jc="center",
        line_mult=1.15,
        before_pt=3.0,
        after_pt=6.0,
        first_line_cm=0.0,
        left_cm=0.0,
    )

    # Kiểm tra tài liệu có trường TOC / TableofFigures không
    body = doc.element.body
    toc_instrs: List[str] = []
    for p_el in body.findall(qn("w:p")):
        for ins in paragraph_field_instrs(p_el, W_NS):
            toc_instrs.append(ins.upper())

    has_toc = any("TOC" in ins for ins in toc_instrs)
    has_tof = any("TOC" in ins and "\\C" in ins for ins in toc_instrs)
    toc_wants_lvl4 = any("1-4" in ins or "1-5" in ins for ins in toc_instrs) or (
        style_reg.style_id_for_canonical("toc 4", "paragraph") is not None
    )

    if has_toc or style_reg.style_id_for_canonical("toc 1", "paragraph") is not None:
        toc_defs = [
            (1, spec.toc1_indent_cm, spec.toc1_bold, spec.h1_uppercase, 2.0),
            (2, spec.toc2_indent_cm, False, False, 0.0),
            (3, spec.toc3_indent_cm, False, False, 0.0),
        ]
        if toc_wants_lvl4:
            toc_defs.append((4, spec.toc4_indent_cm, False, False, 0.0))

        for lvl, ind_cm, is_bold, is_caps, sb in toc_defs:
            toc_el = _ensure_style_element(
                doc,
                style_reg,
                f"toc {lvl}",
                f"TOC{lvl}",
                base_style_id=normal_id,
                builtin_no_custom=True,
            )
            _set_style_rpr(
                toc_el,
                spec.font_body,
                size_pt=spec.body_size_pt,
                bold=is_bold,
                italic=False,
                color_hex=spec.colors.text,
                all_caps=is_caps if lvl == 1 else False,
            )
            _set_style_ppr(
                toc_el,
                jc="left",
                line_mult=1.25,
                before_pt=sb,
                after_pt=2.0,
                first_line_cm=0.0,
                left_cm=ind_cm,
            )

    if has_tof or style_reg.style_id_for_canonical("table of figures", "paragraph") is not None:
        tof_el = _ensure_style_element(
            doc,
            style_reg,
            "table of figures",
            "TableofFigures",
            base_style_id=normal_id,
            builtin_no_custom=True,
        )
        _set_style_rpr(
            tof_el,
            spec.font_body,
            size_pt=spec.body_size_pt,
            bold=False,
            italic=spec.tof_italic,
            color_hex=spec.colors.text,
        )
        _set_style_ppr(
            tof_el,
            jc="left",
            line_mult=spec.line_spacing,
            before_pt=0.0,
            after_pt=spec.space_after_pt,
            first_line_cm=0.0,
            left_cm=0.0,
        )

    for s_el in doc.styles.element.findall(qn("w:style")):
        if (s_el.get(qn("w:type")) or "") != "paragraph":
            continue
        sid = s_el.get(qn("w:styleId"))
        if style_reg.is_title_or_subtitle(sid):
            _set_style_rpr(s_el, spec.font_heading, color_hex=spec.colors.text)
            if style_reg.canonical_name_for_id(sid) in ("title", "tiêu đề"):
                pPr = s_el.find(qn("w:pPr"))
                if pPr is not None:
                    remove_xml_child(pPr, "pBdr")

    return CanonicalStyleRegistry(doc.styles.element, W_NS)


# =============================================================================
# Stage 2 & Image Clamping Helpers
# =============================================================================


_ALLOWED_SPLIT_P_CHILDREN_DOCX = frozenset({qn("w:pPr"), qn("w:r"), qn("w:proofErr")})
_UNSAFE_SPLIT_RUN_CHILDREN_DOCX = frozenset({
    qn("w:fldChar"),
    qn("w:instrText"),
    qn("w:drawing"),
    qn("w:pict"),
    qn("w:object"),
})


def _split_soft_breaks_el(p_el) -> int:
    has_soft_br = any(
        br.get(qn("w:type")) in (None, "textWrapping")
        for br in p_el.findall(".//" + qn("w:br"))
    )
    has_newline = any("\n" in (t.text or "") for t in p_el.findall(".//" + qn("w:t")))
    if not has_soft_br and not has_newline:
        return 0

    # Chỉ tách khi đoạn không chứa phần tử cấp đoạn đặc biệt (bookmark, comment, oMath, ins/del, sdt...)
    for ch in list(p_el):
        if ch.tag not in _ALLOWED_SPLIT_P_CHILDREN_DOCX:
            return 0

    # Mỗi đoạn tử là (run_group_id, rPr_copy, node_copy) để bảo toàn tuyệt đối mọi node trong run
    lines: List[List[Tuple[int, Optional[object], object]]] = [[]]
    w_rPr = qn("w:rPr")
    w_t = qn("w:t")
    w_br = qn("w:br")
    w_type = qn("w:type")
    w_lrpb = qn("w:lastRenderedPageBreak")

    for r_idx, r_el in enumerate(p_el.findall(qn("w:r"))):
        rPr = r_el.find(w_rPr)
        rPr_copy = copy.deepcopy(rPr) if rPr is not None else None
        for ch in list(r_el):
            if ch.tag == w_rPr:
                continue
            if ch.tag in _UNSAFE_SPLIT_RUN_CHILDREN_DOCX:
                return 0
            if ch.tag == w_t:
                parts = (ch.text or "").split("\n")
                for idx, part in enumerate(parts):
                    if idx > 0:
                        lines.append([])
                    if part:
                        t_el = OxmlElement("w:t")
                        t_el.set(qn("xml:space"), "preserve")
                        t_el.text = part
                        lines[-1].append((r_idx, rPr_copy, t_el))
            elif ch.tag == w_br and ch.get(w_type) in (None, "textWrapping"):
                lines.append([])
            else:
                lines[-1].append((r_idx, rPr_copy, copy.deepcopy(ch)))

    def _line_has_content(ln) -> bool:
        for _, _, node in ln:
            if node.tag == w_t:
                if node.text:
                    return True
            elif node.tag != w_lrpb:
                return True
        return False

    non_empty = [ln for ln in lines if _line_has_content(ln)]
    if len(non_empty) <= 1:
        return 0

    pPr_orig = p_el.find(qn("w:pPr"))
    orig_sectPr = None
    if pPr_orig is not None:
        sp = pPr_orig.find(qn("w:sectPr"))
        if sp is not None:
            orig_sectPr = copy.deepcopy(sp)
            pPr_orig.remove(sp)
    pPr_template = copy.deepcopy(pPr_orig) if pPr_orig is not None else None

    for ch in list(p_el):
        if ch.tag != qn("w:pPr"):
            p_el.remove(ch)

    def _populate(target_p, segs) -> None:
        cur_gid: Optional[int] = None
        cur_r = None
        for gid, rPr_c, node in segs:
            if cur_r is None or gid != cur_gid:
                cur_r = OxmlElement("w:r")
                if rPr_c is not None:
                    cur_r.append(copy.deepcopy(rPr_c))
                target_p.append(cur_r)
                cur_gid = gid
            cur_r.append(copy.deepcopy(node))

    _populate(p_el, non_empty[0])
    anchor = p_el
    created = 0
    for segs in non_empty[1:]:
        new_p = OxmlElement("w:p")
        if pPr_template is not None:
            new_p.append(copy.deepcopy(pPr_template))
        _populate(new_p, segs)
        anchor.addnext(new_p)
        anchor = new_p
        created += 1

    if orig_sectPr is not None:
        last_pPr = anchor.get_or_add_pPr()
        set_xml_child_ordered(last_pPr, orig_sectPr, "sectPr", PPR_ORDER)
    return created


def _clamp_images_el(p_el, max_width_cm: float) -> int:
    max_emu = cm_to_emu(max_width_cm)
    resized = 0
    for ext in p_el.findall(".//" + qn("wp:extent")):
        try:
            cx = int(ext.get("cx", "0"))
            cy = int(ext.get("cy", "0"))
        except ValueError:
            continue
        if cx > max_emu and cx > 0:
            scale = max_emu / float(cx)
            new_cx = max_emu
            new_cy = int(round(cy * scale))
            ext.set("cx", str(new_cx))
            ext.set("cy", str(new_cy))
            parent = ext.getparent()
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


# =============================================================================
# Stage 6: Header / Footer / Page Numbering Helpers
# =============================================================================


def _clear_hf_part(part) -> None:
    el = part._element
    for ch in list(el):
        if ch.tag in (qn("w:sdt"), qn("w:tbl")):
            el.remove(ch)
    if not part.paragraphs:
        part.add_paragraph()
    first_p = part.paragraphs[0]._p
    for ch in list(first_p):
        if ch.tag != qn("w:pPr"):
            first_p.remove(ch)
    remove_paragraph_bottom_border(first_p)
    for extra in list(part.paragraphs[1:]):
        p_el = extra._p
        parent = p_el.getparent()
        if parent is not None:
            parent.remove(p_el)


def _inspect_hf_readonly(all_secs, idx: int, attr: str) -> Tuple[str, bool, str]:
    """Đọc trạng thái Header/Footer (gồm kế thừa) mà không tạo part rỗng phát sinh trên Section 0."""
    for prev_i in range(idx, -1, -1):
        hf_obj = getattr(all_secs[prev_i], attr)
        if not hf_obj.is_linked_to_previous:
            return inspect_hf_element_stats(hf_obj._element, W_NS)
    return "empty", False, ""


def _paragraph_has_soft_break(p_el) -> bool:
    return any(
        br.get(qn("w:type")) in (None, "textWrapping")
        for br in p_el.findall(".//" + qn("w:br"))
    ) or any("\n" in (t.text or "") for t in p_el.findall(".//" + qn("w:t")))


def _sync_hf_part_fonts(part, spec: ReportSpec) -> None:
    if part is None or part.is_linked_to_previous:
        return
    for r_el in part._element.findall(".//" + qn("w:r")):
        mono_hex = spec.colors.text if not is_grayscale_hex(run_color_hex_el(r_el, W_NS)) else None
        _set_run_font_el(r_el, spec.font_body, color_hex=mono_hex)
    neutralize_element_colors_to_mono(part._element, border_hex=spec.colors.border, fill_hex=spec.colors.surface)


def _clone_inherited_hf_part(source_hf, target_hf) -> None:
    """Tách liên kết và sao chép nguyên vẹn XML cùng relationships của Header/Footer kế thừa."""
    src_part = source_hf.part
    src_el = copy.deepcopy(src_part.element)
    target_hf.is_linked_to_previous = False
    dst_part = target_hf.part
    dst_el = dst_part.element

    rid_map: Dict[str, str] = {}
    for old_rid, rel in src_part.rels.items():
        if rel.is_external:
            new_rid = dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            new_rid = dst_part.relate_to(rel.target_part, rel.reltype)
        if new_rid != old_rid:
            rid_map[old_rid] = new_rid

    if rid_map:
        r_attrs = (qn("r:id"), qn("r:embed"), qn("r:link"))
        for node in src_el.iter():
            for attr in r_attrs:
                val = node.get(attr)
                if val in rid_map:
                    node.set(attr, rid_map[val])

    for ch in list(dst_el):
        dst_el.remove(ch)
    for ch in list(src_el):
        dst_el.append(ch)


def _ensure_own_hf_part_docx(all_secs, sec, attr: str):
    """Đảm bảo vùng Header/Footer có part độc lập trước khi xóa/ghi (kể cả khi dùng chung Part với vùng khác)."""
    hf_obj = getattr(sec, attr)
    if hf_obj.is_linked_to_previous:
        hf_obj.is_linked_to_previous = False
        return hf_obj

    target_part = hf_obj.part
    all_attrs = (
        "header",
        "first_page_header",
        "even_page_header",
        "footer",
        "first_page_footer",
        "even_page_footer",
    )
    ref_count = 0
    for s in all_secs:
        for a in all_attrs:
            other = getattr(s, a)
            if not other.is_linked_to_previous and other.part is target_part:
                ref_count += 1
    if ref_count <= 1:
        return hf_obj

    is_hdr = "header" in attr
    local = "headerReference" if is_hdr else "footerReference"
    ref_type = "first" if attr.startswith("first_page_") else ("even" if attr.startswith("even_page_") else "default")
    for ex in list(sec._sectPr.findall(qn(f"w:{local}"))):
        if (ex.get(qn("w:type")) or "default").lower() == ref_type:
            sec._sectPr.remove(ex)
    _, new_rid = (
        hf_obj._document_part.add_header_part() if is_hdr else hf_obj._document_part.add_footer_part()
    )
    ref_el = OxmlElement(f"w:{local}")
    ref_el.set(qn("w:type"), ref_type)
    ref_el.set(qn("r:id"), new_rid)
    insert_xml_child_ordered(sec._sectPr, ref_el, local, SECTPR_ORDER)
    return getattr(sec, attr)


def _add_hf_field(p_el, field_name: str, font_name: str, size_pt: float, italic: bool, color_hex: str) -> None:
    def _mk_r():
        r = OxmlElement("w:r")
        _set_run_font_el(r, font_name, size_pt=size_pt, italic=italic, color_hex=color_hex)
        return r

    rb = _mk_r()
    fc_b = OxmlElement("w:fldChar")
    fc_b.set(qn("w:fldCharType"), "begin")
    rb.append(fc_b)
    p_el.append(rb)

    ri = _mk_r()
    ins = OxmlElement("w:instrText")
    ins.set(qn("xml:space"), "preserve")
    ins.text = f" {field_name} "
    ri.append(ins)
    p_el.append(ri)

    rs = _mk_r()
    fc_s = OxmlElement("w:fldChar")
    fc_s.set(qn("w:fldCharType"), "separate")
    rs.append(fc_s)
    p_el.append(rs)

    rv = _mk_r()
    tv = OxmlElement("w:t")
    tv.text = "1"
    rv.append(tv)
    p_el.append(rv)

    re_el = _mk_r()
    fc_e = OxmlElement("w:fldChar")
    fc_e.set(qn("w:fldCharType"), "end")
    re_el.append(fc_e)
    p_el.append(re_el)


def _add_hf_text(p_el, text: str, font_name: str, size_pt: float, italic: bool, color_hex: str) -> None:
    r = OxmlElement("w:r")
    _set_run_font_el(r, font_name, size_pt=size_pt, italic=italic, color_hex=color_hex)
    if text == "\t":
        r.append(OxmlElement("w:tab"))
    else:
        t = OxmlElement("w:t")
        if text != text.strip():
            t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
    p_el.append(r)


def _append_page_number_runs(p_el, spec: ReportSpec, use_section_pages: bool, show_total_pages: bool) -> None:
    sz = spec.page_number_size_pt
    it = spec.page_number_italic
    col = spec.resolved_page_number_color()
    fmt = spec.page_number_format
    label = spec.page_number_label
    total_fld = "SECTIONPAGES" if use_section_pages else "NUMPAGES"

    if fmt == "number":
        _add_hf_field(p_el, "PAGE", spec.font_body, sz, it, col)
    elif fmt == "dash":
        _add_hf_text(p_el, "- ", spec.font_body, sz, it, col)
        _add_hf_field(p_el, "PAGE", spec.font_body, sz, it, col)
        _add_hf_text(p_el, " -", spec.font_body, sz, it, col)
    elif fmt == "page":
        if label:
            _add_hf_text(p_el, f"{label} ", spec.font_body, sz, it, col)
        _add_hf_field(p_el, "PAGE", spec.font_body, sz, it, col)
    elif fmt == "x-of-y":
        _add_hf_field(p_el, "PAGE", spec.font_body, sz, it, col)
        if show_total_pages:
            _add_hf_text(p_el, " / ", spec.font_body, sz, it, col)
            _add_hf_field(p_el, total_fld, spec.font_body, sz, it, col)
    else:  # page-of-total
        if label:
            _add_hf_text(p_el, f"{label} ", spec.font_body, sz, it, col)
        _add_hf_field(p_el, "PAGE", spec.font_body, sz, it, col)
        if show_total_pages:
            _add_hf_text(p_el, " / ", spec.font_body, sz, it, col)
            _add_hf_field(p_el, total_fld, spec.font_body, sz, it, col)


def _populate_hf_line(
    p_el,
    left_text: str,
    right_text: str,
    pn_slot: Optional[str],
    spec: ReportSpec,
    printable_cm: float,
    is_header: bool,
    use_section_pages: bool,
    show_total_pages: bool,
) -> None:
    has_left = bool(left_text)
    has_right = bool(right_text)

    def _reset_tabs(inc_center: bool, inc_right: bool) -> None:
        pPr = p_el.get_or_add_pPr()
        nodes = [
            '<w:tab w:val="clear" w:pos="4680"/>',
            '<w:tab w:val="clear" w:pos="9360"/>',
        ]
        if inc_center:
            nodes.append(f'<w:tab w:val="center" w:pos="{cm_to_dxa(printable_cm / 2.0)}"/>')
        if inc_right:
            nodes.append(f'<w:tab w:val="right" w:pos="{cm_to_dxa(printable_cm)}"/>')
        tabs_el = parse_xml(f'<w:tabs {nsdecls("w")}>{"".join(nodes)}</w:tabs>')
        set_xml_child_ordered(pPr, tabs_el, "tabs", PPR_ORDER)

    if not has_left and not has_right and pn_slot is not None:
        _reset_tabs(False, False)
        _set_p_jc_el(p_el, pn_slot if pn_slot in ("left", "center", "right") else "right")
        _append_page_number_runs(p_el, spec, use_section_pages, show_total_pages)
    else:
        has_center = pn_slot == "center"
        has_right_slot = has_right or pn_slot == "right"
        _reset_tabs(has_center, has_right_slot)
        _set_p_jc_el(p_el, "left")

        if has_left:
            _add_hf_text(p_el, left_text, spec.font_body, spec.hf_size_pt, True, spec.colors.text)
        if pn_slot == "left":
            if has_left:
                _add_hf_text(p_el, " · ", spec.font_body, spec.hf_size_pt, True, spec.colors.text)
            _append_page_number_runs(p_el, spec, use_section_pages, show_total_pages)
        if has_center:
            _add_hf_text(p_el, "\t", spec.font_body, spec.hf_size_pt, True, spec.colors.text)
            _append_page_number_runs(p_el, spec, use_section_pages, show_total_pages)
        if has_right_slot:
            _add_hf_text(p_el, "\t", spec.font_body, spec.hf_size_pt, True, spec.colors.text)
            if has_right:
                _add_hf_text(p_el, right_text, spec.font_body, spec.hf_size_pt, True, spec.colors.text)
            if pn_slot == "right":
                if has_right:
                    _add_hf_text(p_el, " · ", spec.font_body, spec.hf_size_pt, True, spec.colors.text)
                _append_page_number_runs(p_el, spec, use_section_pages, show_total_pages)

    if is_header and (has_left or has_right):
        set_paragraph_bottom_border(p_el, spec.colors.border, sz="4", space="3")


def _set_sect_pg_num_type(sectPr, fmt: Optional[str], start: Optional[int]) -> None:
    ex_fmt, ex_start = get_sect_pg_num_type_el(sectPr, W_NS)
    eff_fmt = fmt if fmt is not None else ex_fmt
    eff_start = start if start is not None else ex_start
    if eff_fmt is None and eff_start is None:
        remove_xml_child(sectPr, "pgNumType")
        return
    pg_el = OxmlElement("w:pgNumType")
    if eff_fmt:
        pg_el.set(qn("w:fmt"), eff_fmt)
    if eff_start is not None:
        pg_el.set(qn("w:start"), str(eff_start))
    set_xml_child_ordered(sectPr, pg_el, "pgNumType", SECTPR_ORDER)


# =============================================================================
# Main Reformat Pipeline (python-docx / lxml)
# =============================================================================


def reformat_docx_python(
    input_path: str,
    output_path: str,
    spec: ReportSpec,
    *,
    detect_headings: bool = True,
    header_mode: str = "auto",
    no_header: bool = False,
    no_footer: bool = False,
    header_left: Optional[str] = None,
    header_right: Optional[str] = None,
    footer_left: Optional[str] = None,
    skip_first_page_hf: str = "auto",
    preserve_orientation: bool = True,
    force_page_numbers: bool = False,
) -> Dict[str, Any]:
    """Chuẩn hóa toàn diện file .docx bằng python-docx + lxml theo đúng 7 bước đối xứng."""
    doc = docx.Document(input_path)
    body = doc.element.body
    init_secs, init_p_map, init_tbl_map = get_body_sections_and_maps(body, W_NS)
    if body.find(qn("w:sectPr")) is None and (
        not init_secs
        or any(s >= len(init_secs) for s in init_p_map.values())
        or any(s >= len(init_secs) for s in init_tbl_map.values())
    ):
        body.append(OxmlElement("w:sectPr"))
    style_reg = CanonicalStyleRegistry(doc.styles.element, W_NS)

    # Stage 0: Safe Auto Section Splitting
    auto_splits = 0
    if spec.auto_sections:
        auto_splits = _apply_auto_section_splits(doc, style_reg, detect_headings=detect_headings)

    if spec.page_start_section is not None and spec.page_start_section >= len(doc.sections):
        raise ValueError(
            f"--page-start-section {spec.page_start_section} vượt quá số section hiện có (0..{len(doc.sections) - 1})."
        )

    # Stage 1: Page Setup, Styles & updateFields
    sec_printable_widths: List[float] = []
    for sec in doc.sections:
        is_land = preserve_orientation and section_is_landscape_el(sec._sectPr, W_NS)
        if is_land:
            sec.orientation = WD_ORIENT.LANDSCAPE
            sec.page_width = Cm(spec.page_height_cm)
            sec.page_height = Cm(spec.page_width_cm)
        else:
            sec.orientation = WD_ORIENT.PORTRAIT
            sec.page_width = Cm(spec.page_width_cm)
            sec.page_height = Cm(spec.page_height_cm)
        sec.top_margin = Cm(spec.margin_top_cm)
        sec.bottom_margin = Cm(spec.margin_bottom_cm)
        sec.left_margin = Cm(spec.margin_left_cm)
        sec.right_margin = Cm(spec.margin_right_cm)
        sec.header_distance = Cm(spec.header_distance_cm)
        sec.footer_distance = Cm(spec.footer_distance_cm)
        sec_printable_widths.append(spec.printable_width_for_section(is_landscape=is_land))

        pg_bdr = sec._sectPr.find(qn("w:pgBorders"))
        if pg_bdr is not None:
            neutralize_element_colors_to_mono(pg_bdr, border_hex=spec.colors.text)

    default_printable = sec_printable_widths[-1] if sec_printable_widths else spec.printable_width_cm
    style_reg = _configure_styles(doc, spec, style_reg)
    enable_update_fields_on_open(doc)

    stats: Dict[str, Any] = {
        "input": input_path,
        "output": output_path,
        "engine": "python-docx",
        "preset": spec.name,
        "sections": len(doc.sections),
        "auto_section_splits": auto_splits,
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

    body = doc.element.body

    # Stage 2: Split soft breaks in JUSTIFY paragraphs (không tách đoạn danh sách để bảo toàn đánh số)
    for p_el in list(body.findall(qn("w:p"))):
        if (
            paragraph_has_drawing(p_el, W_NS)
            or paragraph_has_field(p_el, W_NS)
            or paragraph_has_hyperlink(p_el, W_NS)
            or paragraph_has_frame(p_el, W_NS)
            or paragraph_is_list(p_el, style_reg, W_NS)
        ):
            continue
        direct_jc = paragraph_direct_jc(p_el, W_NS)
        if direct_jc in ("both", "left", None):
            if spec.body_align == "justify" or direct_jc == "both":
                stats["justified_splits"] += _split_soft_breaks_el(p_el)

    sections_els, p_sec_map, tbl_sec_map = get_body_sections_and_maps(body, W_NS)

    # Single-section cover detection (khi --no-auto-sections hoặc file 1 section)
    single_section_has_cover = False
    if len(sections_els) == 1:
        has_pg_bdr0 = sections_els[0].find(qn("w:pgBorders")) is not None
        para_signals = []
        for p_el in body.findall(qn("w:p")):
            sid = get_p_style_id(p_el, W_NS)
            txt = extract_paragraph_text(p_el, W_NS)
            is_title = style_reg.is_title_or_subtitle(sid)
            is_centered = paragraph_effective_jc(p_el, style_reg, W_NS) == "center"
            max_pt = paragraph_max_size_pt(p_el, style_reg, W_NS)
            br_before = paragraph_has_page_break_before(p_el, W_NS)
            br_inside = any(
                (br.get(qn("w:type")) or "").lower() == "page"
                for br in p_el.findall(".//" + qn("w:br"))
            )
            para_signals.append((txt, is_title, is_centered, max_pt, br_before, br_inside))
        single_section_has_cover = detect_single_section_cover(has_pg_bdr0, para_signals)

    # Stage 3: Cover section detection, opt-in --cover-border, margins & bottom anchoring
    cover_section_active = detect_cover_section(
        body,
        sections_els,
        p_sec_map,
        tbl_sec_map,
        style_reg,
        detect_headings=detect_headings,
        w_ns=W_NS,
    )

    if cover_section_active:
        sec0 = doc.sections[0]
        sec0_el = sec0._sectPr
        if spec.cover_border and sec0_el.find(qn("w:pgBorders")) is None:
            set_cover_double_border(sec0_el, spec.colors.text)
        has_pg_bdr0 = sec0_el.find(qn("w:pgBorders")) is not None
        offset_from, bdr_spaces = extract_pg_border_info_el(sec0_el, W_NS) if has_pg_bdr0 else ("text", {})
        if has_pg_bdr0:
            t_cm, b_cm, l_cm, r_cm = compute_cover_section_margins_cm(spec, offset_from, bdr_spaces)
            sec0.top_margin = Cm(t_cm)
            sec0.bottom_margin = Cm(b_cm)
            sec0.left_margin = Cm(l_cm)
            sec0.right_margin = Cm(r_cm)
            page_w_cm = spec.page_height_cm if section_is_landscape_el(sec0_el, W_NS) else spec.page_width_cm
            sec_printable_widths[0] = round(max(4.0, page_w_cm - l_cm - r_cm), 2)

        fp_ftr_state, _, _ = inspect_hf_element_stats(sec0.first_page_footer._element, W_NS)
        if fp_ftr_state == "empty":
            sec0_children = [
                ch for ch in list(body)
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
                    if (
                        extract_paragraph_text(ch, W_NS).strip()
                        or paragraph_has_drawing(ch, W_NS)
                        or paragraph_has_field(ch, W_NS)
                    ):
                        last_idx = idx
                        break

            if last_idx >= 0 and sec0_children[last_idx].tag == qn("w:p"):
                p_last = sec0_children[last_idx]
                txt_last = extract_paragraph_text(p_last, W_NS)
                if (
                    not paragraph_has_drawing(p_last, W_NS)
                    and not paragraph_has_field(p_last, W_NS)
                    and not paragraph_has_hyperlink(p_last, W_NS)
                    and not paragraph_is_list(p_last, style_reg, W_NS)
                ):
                    if paragraph_has_frame(p_last, W_NS) or ("\n" not in txt_last and is_cover_location_date(txt_last)):
                        h_anchor = "page" if (has_pg_bdr0 and offset_from == "page") else "margin"
                        set_paragraph_bottom_frame(p_last, sec_printable_widths[0], h_anchor=h_anchor)
                        for tail_ch in sec0_children[last_idx + 1:]:
                            if tail_ch.tag == qn("w:p"):
                                collapse_empty_paragraph(tail_ch)

    # Stage 4: Paragraphs Pass
    section_h1s: List[List[str]] = [[] for _ in sections_els]
    section_has_toc: List[bool] = [False for _ in sections_els]
    sec0_has_title_style = False
    sec0_has_h1 = False
    sec0_non_empty_count = 0

    p_after_nonempty_tbl = set()
    saw_nonempty_tbl = False
    for ch in list(body):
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

    def _format_cached_toc_or_tof(p_el, sid: Optional[str]) -> None:
        cname = style_reg.canonical_name_for_id(sid)
        if cname == "table of figures":
            _set_p_jc_el(p_el, "left")
            _set_p_indent_el(p_el, first_line_cm=0.0, left_cm=0.0)
            _set_p_spacing_el(p_el, line_mult=spec.line_spacing, before_pt=0.0, after_pt=spec.space_after_pt)
            for r_el in p_el.findall(".//" + qn("w:r")):
                _set_run_font_el(
                    r_el,
                    spec.font_body,
                    size_pt=spec.body_size_pt,
                    bold=False,
                    italic=spec.tof_italic,
                    color_hex=spec.colors.text,
                )
        elif cname.startswith("toc "):
            try:
                lvl = int(cname.split()[-1])
            except ValueError:
                lvl = 1
            ind_map = {1: spec.toc1_indent_cm, 2: spec.toc2_indent_cm, 3: spec.toc3_indent_cm, 4: spec.toc4_indent_cm}
            _set_p_jc_el(p_el, "left")
            _set_p_indent_el(p_el, first_line_cm=0.0, left_cm=ind_map.get(lvl, 0.0))
            _set_p_spacing_el(p_el, line_mult=1.25, before_pt=(2.0 if lvl == 1 else 0.0), after_pt=2.0)
            for r_el in p_el.findall(".//" + qn("w:r")):
                _set_run_font_el(
                    r_el,
                    spec.font_body,
                    size_pt=spec.body_size_pt,
                    bold=(spec.toc1_bold if lvl == 1 else False),
                    italic=False,
                    color_hex=spec.colors.text,
                    all_caps=(spec.h1_uppercase if lvl == 1 else False),
                )

    for p_el in body.findall(qn("w:p")):
        sec_idx = p_sec_map.get(p_el, max(0, len(sec_printable_widths) - 1))
        if sec_idx != prev_sec_idx:
            prev_sec_idx = sec_idx
            seen_major_in_section = False
            pending_page_break = False
        elif p_el in p_after_nonempty_tbl:
            pending_page_break = False

        sec_printable = sec_printable_widths[sec_idx] if sec_idx < len(sec_printable_widths) else default_printable
        has_p_content, starts_br, ends_br = paragraph_page_break_flags(p_el, W_NS)
        sid = get_p_style_id(p_el, W_NS)
        cname = style_reg.canonical_name_for_id(sid)

        if paragraph_has_drawing(p_el, W_NS):
            _set_p_jc_el(p_el, "center")
            if not paragraph_is_list(p_el, style_reg, W_NS):
                _set_p_indent_el(p_el, first_line_cm=0.0)
            stats["images_resized"] += _clamp_images_el(p_el, sec_printable)
            pending_page_break = ends_br
            continue

        if paragraph_has_field(p_el, W_NS):
            instrs = paragraph_field_instrs(p_el, W_NS)
            has_toc_instr = any("TOC" in ins.upper() for ins in instrs)
            if has_toc_instr and 0 <= sec_idx < len(section_has_toc):
                section_has_toc[sec_idx] = True
            has_seq_instr = any("SEQ" in ins.upper() for ins in instrs)
            cand_txt = extract_paragraph_text(p_el, W_NS).strip()
            is_seq_caption = (
                not has_toc_instr
                and has_seq_instr
                and not (cover_section_active and sec_idx == 0)
                and is_caption_text(cand_txt)
            )
            if not is_seq_caption:
                if style_reg.is_toc_or_tof_style(sid):
                    _format_cached_toc_or_tof(p_el, sid)
                else:
                    for r_el in p_el.findall(".//" + qn("w:r")):
                        if not is_mono_run_el(r_el, W_NS):
                            _set_run_font_el(r_el, spec.font_body)
                if has_toc_instr or style_reg.is_toc_or_tof_style(sid):
                    seen_major_in_section = True
                pending_page_break = ends_br
                continue

        # Cached middle TOC / Table of Figures paragraphs (nằm trong trường đa đoạn không chứa fldChar)
        if style_reg.is_toc_or_tof_style(sid):
            _format_cached_toc_or_tof(p_el, sid)
            if 0 <= sec_idx < len(section_has_toc):
                section_has_toc[sec_idx] = True
            seen_major_in_section = True
            pending_page_break = ends_br
            continue

        text = extract_paragraph_text(p_el, W_NS).strip()
        if not text:
            if ends_br:
                pending_page_break = True
            elif has_p_content:
                pending_page_break = False
            continue

        is_title_style = style_reg.is_title_or_subtitle(sid)
        in_cover_sec = cover_section_active and sec_idx == 0

        if sec_idx == 0:
            sec0_non_empty_count += 1
            if is_title_style:
                sec0_has_title_style = True
            elif detect_heading_level(p_el, style_reg, detect_headings=detect_headings, w_ns=W_NS) == 1:
                sec0_has_h1 = True

        # Heading 1–4
        h_level: Optional[int] = None
        if not is_title_style and not in_cover_sec:
            h_level = detect_heading_level(p_el, style_reg, detect_headings=detect_headings, w_ns=W_NS)

        if h_level in (1, 2, 3, 4):
            if h_level == 1 and 0 <= sec_idx < len(section_h1s):
                section_h1s[sec_idx].append(text)
            if style_reg.heading_level_for_style(sid) != h_level:
                stats["headings_promoted"] += 1

            target_sid = style_reg.style_id_for_canonical(f"heading {h_level}", "paragraph") or f"Heading{h_level}"
            pPr = p_el.get_or_add_pPr()
            ps = OxmlElement("w:pStyle")
            ps.set(qn("w:val"), target_sid)
            set_xml_child_ordered(pPr, ps, "pStyle", PPR_ORDER)

            sz, bold, italic, sb, sa, align, caps = spec.heading_params(h_level)
            _set_p_keep_next_el(p_el, True)
            _set_p_spacing_el(p_el, line_mult=1.15, before_pt=sb, after_pt=sa)
            if not paragraph_is_list(p_el, style_reg, W_NS):
                _set_p_indent_el(p_el, first_line_cm=0.0, left_cm=0.0)
            _set_p_jc_el(p_el, align)

            if h_level == 1:
                if seen_major_in_section:
                    if spec.section_page_break:
                        if not pending_page_break and not starts_br:
                            _set_p_page_break_before_el(p_el, True)
                            stats["section_page_breaks"] += 1
                    else:
                        _set_p_page_break_before_el(p_el, False)
                seen_major_in_section = True
                if spec.h1_bottom_border:
                    set_paragraph_bottom_border(p_el, spec.colors.text, sz="6", space="4")
                else:
                    remove_paragraph_bottom_border(p_el)

            for r_el in p_el.findall(".//" + qn("w:r")):
                _set_run_font_el(
                    r_el,
                    spec.font_heading,
                    size_pt=sz,
                    bold=bold,
                    italic=italic,
                    color_hex=spec.colors.text,
                    all_caps=(caps if h_level == 1 else None),
                )
            stats["headings_formatted"] += 1
            pending_page_break = ends_br
            continue

        # Caption (Bảng X. / Hình X.) — gắn style Caption và bỏ nghiêng trực tiếp ở run để LOT/LOF luôn chữ đứng
        if is_caption_text(text) and not in_cover_sec:
            cap_sid = style_reg.style_id_for_canonical("caption", "paragraph") or "Caption"
            pPr = p_el.get_or_add_pPr()
            ps = OxmlElement("w:pStyle")
            ps.set(qn("w:val"), cap_sid)
            set_xml_child_ordered(pPr, ps, "pStyle", PPR_ORDER)
            _set_p_jc_el(p_el, "center")
            _set_p_indent_el(p_el, first_line_cm=0.0, left_cm=0.0)
            if is_table_caption_text(text):
                _set_p_spacing_el(p_el, line_mult=1.15, before_pt=6.0, after_pt=3.0)
                _set_p_keep_next_el(p_el, True)
            else:
                _set_p_spacing_el(p_el, line_mult=1.15, before_pt=3.0, after_pt=8.0)
            for r_el in p_el.findall(".//" + qn("w:r")):
                _set_run_font_el(
                    r_el,
                    spec.font_body,
                    size_pt=spec.caption_size_pt,
                    color_hex=spec.colors.text,
                )
                rPr_c = r_el.find(qn("w:rPr"))
                if rPr_c is not None:
                    remove_xml_child(rPr_c, "i")
                    remove_xml_child(rPr_c, "iCs")
            stats["captions_formatted"] += 1
            pending_page_break = ends_br
            continue

        # Major unnumbered headings (MỤC LỤC, DANH MỤC..., LỜI CẢM ƠN, TÀI LIỆU THAM KHẢO, PHỤ LỤC...)
        eff_jc = paragraph_effective_jc(p_el, style_reg, W_NS)
        is_centered_or_right = eff_jc in ("center", "right")
        is_list_p = paragraph_is_list(p_el, style_reg, W_NS)
        max_pt = paragraph_max_size_pt(p_el, style_reg, W_NS)
        is_major_unnum = (
            not in_cover_sec
            and not is_title_style
            and not is_list_p
            and is_major_unnumbered_heading(
                text,
                is_all_bold=paragraph_is_all_bold(p_el, style_reg, W_NS),
                is_centered=(eff_jc == "center"),
                max_pt=max_pt,
                canonical_style=cname,
            )
        )

        if is_major_unnum:
            if 0 <= sec_idx < len(section_h1s):
                section_h1s[sec_idx].append(text)
            if seen_major_in_section:
                if spec.section_page_break:
                    if not pending_page_break and not starts_br:
                        _set_p_page_break_before_el(p_el, True)
                        stats["section_page_breaks"] += 1
                else:
                    _set_p_page_break_before_el(p_el, False)
            seen_major_in_section = True
            _set_p_keep_next_el(p_el, True)
            _set_p_indent_el(p_el, first_line_cm=0.0, left_cm=0.0)
            _set_p_jc_el(p_el, spec.h1_align)
            _set_p_spacing_el(p_el, line_mult=1.15, before_pt=spec.h1_space_before_pt, after_pt=spec.h1_space_after_pt)
            for r_el in p_el.findall(".//" + qn("w:r")):
                _set_run_font_el(
                    r_el,
                    spec.font_heading,
                    size_pt=spec.h1_size_pt,
                    bold=spec.h1_bold,
                    italic=False,
                    color_hex=spec.colors.text,
                    all_caps=spec.h1_uppercase,
                )
            neutralize_element_colors_to_mono(p_el, border_hex=spec.colors.border, fill_hex=spec.colors.surface)
            stats["paragraphs_formatted"] += 1
            pending_page_break = ends_br
            continue

        # Văn xuôi / Hộp code / Danh sách / Bìa
        if not is_centered_or_right and not in_cover_sec and not is_title_style:
            if paragraph_is_all_mono(p_el, W_NS):
                _set_p_jc_el(p_el, "left")
                _set_p_indent_el(p_el, first_line_cm=0.0)
            else:
                target_jc = (
                    "left"
                    if (is_list_p and _paragraph_has_soft_break(p_el))
                    else ("both" if spec.body_align == "justify" else "left")
                )
                _set_p_jc_el(p_el, target_jc)
                if not is_list_p and paragraph_left_indent_dxa(p_el, W_NS) == 0:
                    if is_non_indented_list_like(text):
                        _set_p_indent_el(p_el, first_line_cm=0.0)
                    else:
                        _set_p_indent_el(p_el, first_line_cm=spec.first_line_indent_cm)

        if not in_cover_sec and not is_title_style:
            _set_p_spacing_el(p_el, line_mult=spec.line_spacing, after_pt=spec.space_after_pt)

        for r_el in p_el.findall(".//" + qn("w:r")):
            if is_mono_run_el(r_el, W_NS):
                _set_run_font_el(
                    r_el,
                    spec.font_mono,
                    size_pt=max(9.0, spec.body_size_pt - 2.0),
                    color_hex=spec.colors.text,
                )
            elif is_title_style or in_cover_sec or (is_centered_or_right and (run_size_pt_el(r_el, W_NS) or 0.0) >= 14.0):
                mono_hex = spec.colors.text if not is_grayscale_hex(run_color_hex_el(r_el, W_NS)) else None
                _set_run_font_el(r_el, spec.font_heading, color_hex=mono_hex)
            else:
                _set_run_font_el(
                    r_el,
                    spec.font_body,
                    size_pt=spec.body_size_pt,
                    color_hex=spec.colors.text,
                )
        if is_title_style:
            remove_paragraph_bottom_border(p_el)
        neutralize_element_colors_to_mono(p_el, border_hex=spec.colors.border, fill_hex=spec.colors.surface)
        stats["paragraphs_formatted"] += 1
        pending_page_break = ends_br

    # Stage 5: Tables Pass
    for tbl_el in body.findall(qn("w:tbl")):
        sec_idx = tbl_sec_map.get(tbl_el, max(0, len(sec_printable_widths) - 1))
        sec_printable = sec_printable_widths[sec_idx] if sec_idx < len(sec_printable_widths) else default_printable

        if is_borderless_layout_table_el(tbl_el, style_reg, W_NS) or is_single_box_table_el(tbl_el, W_NS):
            orig_w = extract_existing_col_widths_cm_el(tbl_el, W_NS)
            if orig_w and sum(orig_w) > sec_printable:
                scale = sec_printable / sum(orig_w)
                set_table_fixed_widths(tbl_el, [round(w * scale, 2) for w in orig_w])
            for r_el in tbl_el.findall(".//" + qn("w:r")):
                if is_mono_run_el(r_el, W_NS):
                    _set_run_font_el(
                        r_el,
                        spec.font_mono,
                        size_pt=max(9.0, spec.body_size_pt - 2.0),
                        color_hex=spec.colors.text,
                    )
                else:
                    mono_hex = spec.colors.text if not is_grayscale_hex(run_color_hex_el(r_el, W_NS)) else None
                    _set_run_font_el(r_el, spec.font_body, color_hex=mono_hex)
            neutralize_element_colors_to_mono(tbl_el, border_hex=spec.colors.border, fill_hex=spec.colors.surface)
            stats["layout_tables_preserved"] += 1
            continue

        col_widths = resolve_data_table_col_widths(tbl_el, sec_printable, W_NS)
        set_table_fixed_widths(tbl_el, col_widths)
        set_table_borders(tbl_el, color_hex=spec.colors.border, sz=spec.table_border_sz, val="single", inside_v=True)

        for r_idx, tr_el in enumerate(tbl_el.findall(qn("w:tr"))):
            is_hdr = r_idx == 0
            _set_row_repeat_header_el(tr_el, enabled=is_hdr)
            set_row_cant_split(tr_el, enabled=True)

            for c_idx, tc_el in enumerate(tr_el.findall(qn("w:tc"))):
                tcPr = tc_el.get_or_add_tcPr()
                remove_xml_child(tcPr, "tcBorders")
                set_xml_child_ordered(tcPr, parse_xml(f'<w:vAlign {nsdecls("w")} w:val="center"/>'), "vAlign", TCPR_ORDER)
                set_cell_margins(tc_el, top=90, bottom=90, left=120, right=120)
                set_cell_background(tc_el, spec.colors.surface if is_hdr else spec.colors.background)

                cell_txt = " ".join(extract_paragraph_text(p, W_NS).strip() for p in tc_el.findall(qn("w:p"))).strip()
                short_idx = is_short_index_cell(c_idx, cell_txt)
                numeric = is_numeric_cell(c_idx, cell_txt, is_hdr)

                for cp_el in tc_el.findall(qn("w:p")):
                    if paragraph_has_drawing(cp_el, W_NS):
                        stats["images_resized"] += _clamp_images_el(cp_el, sec_printable * 0.9)
                    _set_p_spacing_el(cp_el, line_mult=1.15, before_pt=1.0, after_pt=1.0)
                    if not paragraph_has_numbering(cp_el, W_NS):
                        _set_p_indent_el(cp_el, first_line_cm=0.0)

                    if is_hdr or short_idx:
                        _set_p_jc_el(cp_el, "center")
                    elif numeric:
                        _set_p_jc_el(cp_el, "right")
                    else:
                        cur_jc = paragraph_direct_jc(cp_el, W_NS)
                        if cur_jc not in ("center", "right"):
                            _set_p_jc_el(cp_el, "both" if spec.table_text_align == "justify" else "left")

                    for r_el in cp_el.findall(".//" + qn("w:r")):
                        if is_mono_run_el(r_el, W_NS):
                            _set_run_font_el(
                                r_el,
                                spec.font_mono,
                                size_pt=max(8.5, spec.table_font_size_pt - 1.0),
                                color_hex=spec.colors.text,
                            )
                        else:
                            _set_run_font_el(
                                r_el,
                                spec.font_body,
                                size_pt=spec.table_font_size_pt,
                                bold=(spec.table_header_bold if is_hdr else None),
                                color_hex=spec.colors.text,
                            )

        stats["tables_formatted"] += 1

    # Thu gọn đoạn trống bắt buộc ngay sau bảng ở cuối section/tài liệu để tránh phát sinh trang trống cuối
    body_children = list(body)
    for b_idx, ch in enumerate(body_children):
        if ch.tag != qn("w:p") or b_idx == 0 or body_children[b_idx - 1].tag != qn("w:tbl"):
            continue
        if (
            extract_paragraph_text(ch, W_NS).strip()
            or paragraph_has_drawing(ch, W_NS)
            or paragraph_has_field(ch, W_NS)
        ):
            continue
        pPr_ch = ch.pPr
        ends_section = pPr_ch is not None and pPr_ch.find(qn("w:sectPr")) is not None
        is_last_block = all(nxt.tag == qn("w:sectPr") for nxt in body_children[b_idx + 1:])
        if ends_section or is_last_block:
            collapse_empty_paragraph(ch)

    non_sect_children = [ch for ch in list(body) if ch.tag != qn("w:sectPr")]
    if non_sect_children and non_sect_children[-1].tag == qn("w:tbl"):
        tail_p = OxmlElement("w:p")
        collapse_empty_paragraph(tail_p)
        non_sect_children[-1].addnext(tail_p)

    # Stage 6: Header, Footer & Page Numbering
    eff_header_mode = (header_mode or "auto").strip().lower()
    eff_header_left = (header_left or "")[:60]
    eff_header_right = header_right or ""
    eff_footer_left = footer_left or ""
    even_and_odd = bool(doc.settings.odd_and_even_pages_header_footer)
    all_secs = list(doc.sections)

    if eff_header_mode == "keep":
        if spec.page_number_explicit or force_page_numbers:
            stats["warnings"].append(
                "Đang dùng --header-mode keep (--keep-hf): giữ nguyên Header/Footer gốc và bỏ qua cấu hình đánh số trang mới."
            )
        for sec in all_secs:
            _sync_hf_part_fonts(sec.header, spec)
            _sync_hf_part_fonts(sec.first_page_header, spec)
            _sync_hf_part_fonts(sec.even_page_header, spec)
            _sync_hf_part_fonts(sec.footer, spec)
            _sync_hf_part_fonts(sec.first_page_footer, spec)
            _sync_hf_part_fonts(sec.even_page_footer, spec)
    else:
        snapshots: List[SectionSnapshot] = []
        for idx, sec in enumerate(all_secs):
            h_st, _, _ = _inspect_hf_readonly(all_secs, idx, "header")
            f_st, _, _ = _inspect_hf_readonly(all_secs, idx, "footer")
            diff_orig = bool(sec.different_first_page_header_footer)
            fp_h_st = _inspect_hf_readonly(all_secs, idx, "first_page_header")[0] if diff_orig else "empty"
            fp_f_st = _inspect_hf_readonly(all_secs, idx, "first_page_footer")[0] if diff_orig else "empty"
            ev_h_st = _inspect_hf_readonly(all_secs, idx, "even_page_header")[0] if even_and_odd else "empty"
            ev_f_st = _inspect_hf_readonly(all_secs, idx, "even_page_footer")[0] if even_and_odd else "empty"
            pg_fmt, pg_start = get_sect_pg_num_type_el(sec._sectPr, W_NS)
            snapshots.append(
                SectionSnapshot(
                    diff_first=diff_orig,
                    has_pg_borders=sec._sectPr.find(qn("w:pgBorders")) is not None,
                    hdr_state=h_st,
                    ftr_state=f_st,
                    fp_hdr_state=fp_h_st,
                    fp_ftr_state=fp_f_st,
                    even_hdr_state=ev_h_st,
                    even_ftr_state=ev_f_st,
                    pg_fmt=pg_fmt,
                    pg_start=pg_start,
                    h1_texts=tuple(section_h1s[idx]),
                    has_toc=section_has_toc[idx],
                )
            )

        plans, plan_warnings = compute_section_page_plans(
            snapshots,
            spec,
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
            even_and_odd_headers=even_and_odd,
        )
        stats["warnings"].extend(plan_warnings)

        # Bảo vệ các section sau kế thừa Header/Footer (keep) trước khi section trước ghi đè/xóa
        hf_protect_specs = [
            ("header", "header_action", False),
            ("footer", "footer_action", False),
            ("first_page_header", "header_action", True),
            ("first_page_footer", "footer_action", True),
        ]
        if even_and_odd:
            hf_protect_specs.extend([
                ("even_page_header", "header_action", False),
                ("even_page_footer", "footer_action", False),
            ])
        for idx in range(len(all_secs) - 1, 0, -1):
            sec = all_secs[idx]
            plan = plans[idx]
            for attr, action_key, is_first in hf_protect_specs:
                hf_obj = getattr(sec, attr)
                if not hf_obj.is_linked_to_previous:
                    continue
                if is_first:
                    if not plan.different_first_page:
                        continue
                    clear_flag = plan.clear_first_page_header if attr == "first_page_header" else plan.clear_first_page_footer
                    if clear_flag:
                        continue
                elif getattr(plan, action_key) != "keep":
                    continue

                owner_idx: Optional[int] = None
                for prev_i in range(idx - 1, -1, -1):
                    if not getattr(all_secs[prev_i], attr).is_linked_to_previous:
                        owner_idx = prev_i
                        break
                if owner_idx is None:
                    continue

                ancestors_mutate = False
                for j in range(owner_idx, idx):
                    p_j = plans[j]
                    if is_first:
                        cf_j = p_j.clear_first_page_header if attr == "first_page_header" else p_j.clear_first_page_footer
                        if cf_j or (not p_j.different_first_page and getattr(p_j, action_key) == "clear"):
                            ancestors_mutate = True
                            break
                    elif getattr(p_j, action_key) != "keep":
                        ancestors_mutate = True
                        break
                if ancestors_mutate:
                    _clone_inherited_hf_part(getattr(all_secs[owner_idx], attr), hf_obj)

        for idx, sec in enumerate(all_secs):
            plan = plans[idx]
            sec_printable = sec_printable_widths[idx] if idx < len(sec_printable_widths) else default_printable
            if plan.pg_num_fmt is not None or plan.pg_num_start is not None:
                _set_sect_pg_num_type(sec._sectPr, fmt=plan.pg_num_fmt, start=plan.pg_num_start)

            if plan.header_action == "keep":
                _sync_hf_part_fonts(sec.header, spec)
                _sync_hf_part_fonts(sec.first_page_header, spec)
                if even_and_odd:
                    _sync_hf_part_fonts(sec.even_page_header, spec)
            if plan.footer_action == "keep":
                _sync_hf_part_fonts(sec.footer, spec)
                _sync_hf_part_fonts(sec.first_page_footer, spec)
                if even_and_odd:
                    _sync_hf_part_fonts(sec.even_page_footer, spec)

            sec.different_first_page_header_footer = plan.different_first_page
            if plan.different_first_page:
                if plan.clear_first_page_header:
                    _clear_hf_part(_ensure_own_hf_part_docx(all_secs, sec, "first_page_header"))
                if plan.clear_first_page_footer:
                    _clear_hf_part(_ensure_own_hf_part_docx(all_secs, sec, "first_page_footer"))

            if plan.header_action == "clear":
                _clear_hf_part(_ensure_own_hf_part_docx(all_secs, sec, "header"))
                if not plan.different_first_page:
                    _clear_hf_part(_ensure_own_hf_part_docx(all_secs, sec, "first_page_header"))
                if even_and_odd or not sec.even_page_header.is_linked_to_previous:
                    _clear_hf_part(_ensure_own_hf_part_docx(all_secs, sec, "even_page_header"))
            elif plan.header_action == "write":
                target_attrs = ("header", "even_page_header") if even_and_odd else ("header",)
                for h_attr in target_attrs:
                    hdr_part = _ensure_own_hf_part_docx(all_secs, sec, h_attr)
                    _clear_hf_part(hdr_part)
                    hp_el = hdr_part.paragraphs[0]._p
                    _set_p_spacing_el(hp_el, before_pt=0.0, after_pt=4.0)
                    if eff_header_left or eff_header_right or plan.header_pn_slot is not None:
                        _populate_hf_line(
                            hp_el,
                            left_text=eff_header_left,
                            right_text=eff_header_right,
                            pn_slot=plan.header_pn_slot,
                            spec=spec,
                            printable_cm=sec_printable,
                            is_header=True,
                            use_section_pages=plan.use_section_pages,
                            show_total_pages=plan.show_total_pages,
                        )

            if plan.footer_action == "clear":
                _clear_hf_part(_ensure_own_hf_part_docx(all_secs, sec, "footer"))
                if not plan.different_first_page:
                    _clear_hf_part(_ensure_own_hf_part_docx(all_secs, sec, "first_page_footer"))
                if even_and_odd or not sec.even_page_footer.is_linked_to_previous:
                    _clear_hf_part(_ensure_own_hf_part_docx(all_secs, sec, "even_page_footer"))
            elif plan.footer_action == "write":
                target_attrs = ("footer", "even_page_footer") if even_and_odd else ("footer",)
                for f_attr in target_attrs:
                    ftr_part = _ensure_own_hf_part_docx(all_secs, sec, f_attr)
                    _clear_hf_part(ftr_part)
                    fp_el = ftr_part.paragraphs[0]._p
                    _set_p_spacing_el(fp_el, before_pt=4.0, after_pt=0.0)
                    if eff_footer_left or plan.footer_pn_slot is not None:
                        _populate_hf_line(
                            fp_el,
                            left_text=eff_footer_left,
                            right_text="",
                            pn_slot=plan.footer_pn_slot,
                            spec=spec,
                            printable_cm=sec_printable,
                            is_header=False,
                            use_section_pages=plan.use_section_pages,
                            show_total_pages=plan.show_total_pages,
                        )

    # Stage 7: Atomic Save + Unified Audit
    out_dir = os.path.dirname(os.path.abspath(output_path))
    os.makedirs(out_dir, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(prefix=".docx_fmt_", suffix=".tmp", dir=out_dir)
    os.close(fd)
    try:
        doc.save(tmp_path)
        os.replace(tmp_path, output_path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass

    stats["audit"] = audit_docx(output_path)
    return stats
