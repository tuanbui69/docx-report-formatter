"""
backend_stdlib.py
=================
Backend định dạng OOXML thuần Python (`zipfile` + `xml.etree.ElementTree`,
0 phụ thuộc ngoài) dành cho AI bản Web (Gemini Web, ChatGPT Web, Claude Web)
và các sandbox không cài đặt `python-docx`/`lxml`.

Thực thi chính xác cùng 7 bước quy trình, cùng quy chuẩn (`report_spec.py`),
cùng lõi phân tích (`doc_analyzer.py`) và cùng lõi kiểm định (`ooxml_audit.py`)
như `backend_docx.py` để bảo đảm đối xứng 100% (dual-engine parity).
"""

import copy
import io
import os
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as _xml_escape
from xml.sax.saxutils import unescape as _xml_unescape

from doc_analyzer import (
    CanonicalStyleRegistry,
    SectionSnapshot,
    compute_cover_section_margins_cm,
    compute_section_page_plans,
    detect_cover_section,
    detect_heading_level,
    detect_single_section_cover,
    extract_existing_col_widths_cm_el,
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
)
from ooxml_audit import audit_docx
from report_spec import (
    A_NS,
    CT_NS,
    FONT_REGION_ATTRS,
    FTR_CONTENT_TYPE,
    FTR_REL_TYPE,
    HDR_CONTENT_TYPE,
    HDR_REL_TYPE,
    MC_NS,
    PPR_ORDER,
    RELS_CONTENT_TYPE,
    REL_NS,
    RPR_ORDER,
    R_NS,
    ReportSpec,
    SECTPR_ORDER,
    SETTINGS_CONTENT_TYPE,
    SETTINGS_REL_TYPE,
    STYLES_CONTENT_TYPE,
    STYLES_REL_TYPE,
    TBLPR_ORDER,
    TCPR_ORDER,
    THEME_FONT_ATTRS,
    WP_NS,
    W_NS,
    XML_NS,
    cm_to_dxa,
    cm_to_emu,
    is_grayscale_hex,
    pt_to_half_pt,
    pt_to_twips,
    resolve_opc_target,
)

# Đăng ký đầy đủ namespace OOXML để ElementTree xuất XML sạch, đúng chuẩn Word
_KNOWN_NAMESPACES = {
    "w": W_NS,
    "r": R_NS,
    "wp": WP_NS,
    "a": A_NS,
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "w16": "http://schemas.microsoft.com/office/word/2018/wordml",
    "w16se": "http://schemas.microsoft.com/office/word/2015/wordml/symex",
    "w16cid": "http://schemas.microsoft.com/office/word/2016/wordml/cid",
    "w16cex": "http://schemas.microsoft.com/office/word/2018/wordml/cex",
    "w16sdtdh": "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash",
    "w16sdtfl": "http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock",
    "w16du": "http://schemas.microsoft.com/office/word/2023/wordml/wordml/datauniqueid",
    "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "wpc": "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
}
for _prefix, _uri in _KNOWN_NAMESPACES.items():
    ET.register_namespace(_prefix, _uri)


_URI_TO_KNOWN_PREFIX = {uri: pfx for pfx, uri in _KNOWN_NAMESPACES.items()}
_MC_CHOICE_TAG = f"{{{MC_NS}}}Choice"
_MC_IGNORABLE_ATTR = f"{{{MC_NS}}}Ignorable"
_MC_MUST_UNDERSTAND_ATTR = f"{{{MC_NS}}}MustUnderstand"
_MC_PROCESS_CONTENT_ATTR = f"{{{MC_NS}}}ProcessContent"
_MC_PRESERVE_ELEMENTS_ATTR = f"{{{MC_NS}}}PreserveElements"
_MC_PRESERVE_ATTRIBUTES_ATTR = f"{{{MC_NS}}}PreserveAttributes"
_MC_QNAME_LIST_ATTRS = (
    _MC_PROCESS_CONTENT_ATTR,
    _MC_PRESERVE_ELEMENTS_ATTR,
    _MC_PRESERVE_ATTRIBUTES_ATTR,
)


@dataclass
class _XmlNsContext:
    """Ngữ cảnh ánh xạ tiền tố namespace gốc dùng để bảo toàn các thuộc tính Markup Compatibility."""

    root_ns: Dict[str, str]
    elem_mc_ns: Dict[ET.Element, Dict[str, str]]
    fallback_ns: Dict[str, str]


def _w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def _qn(ns: str, local: str) -> str:
    return f"{{{ns}}}{local}"


def _xml_on_off(el: Optional[ET.Element]) -> bool:
    if el is None:
        return False
    val = (el.get(_w("val")) or "true").strip().lower()
    return val not in ("0", "false", "off")


def _parse_xml(raw: bytes) -> Tuple[ET.Element, _XmlNsContext]:
    """Phân tích XML đồng thời ghi lại ánh xạ tiền tố->URI cho các thuộc tính MC (Requires, Ignorable, ...)."""
    ns_stack: List[Tuple[str, Optional[str]]] = []
    current_ns: Dict[str, str] = {}
    root: Optional[ET.Element] = None
    root_ns: Dict[str, str] = {}
    elem_mc_ns: Dict[ET.Element, Dict[str, str]] = {}
    fallback_ns: Dict[str, str] = {}

    for event, obj in ET.iterparse(io.BytesIO(raw), events=("start", "end", "start-ns", "end-ns")):
        if event == "start-ns":
            pfx, uri = obj
            ns_stack.append((pfx, current_ns.get(pfx)))
            current_ns[pfx] = uri
        elif event == "end-ns":
            if ns_stack:
                pfx, prev = ns_stack.pop()
                if prev is None:
                    current_ns.pop(pfx, None)
                else:
                    current_ns[pfx] = prev
        elif event == "start":
            el = obj
            if root is None:
                root = el
                root_ns = dict(current_ns)
            prefixes: List[str] = []
            if _MC_IGNORABLE_ATTR in el.attrib:
                prefixes.extend(el.attrib[_MC_IGNORABLE_ATTR].split())
            if _MC_MUST_UNDERSTAND_ATTR in el.attrib:
                prefixes.extend(el.attrib[_MC_MUST_UNDERSTAND_ATTR].split())
            if el.tag == _MC_CHOICE_TAG and "Requires" in el.attrib:
                prefixes.extend(el.attrib["Requires"].split())
            for qattr in _MC_QNAME_LIST_ATTRS:
                if qattr in el.attrib:
                    for tok in el.attrib[qattr].split():
                        if ":" in tok:
                            prefixes.append(tok.split(":", 1)[0])
            if prefixes:
                scoped = {p: current_ns[p] for p in prefixes if p in current_ns}
                if scoped:
                    elem_mc_ns[el] = scoped
                    for p, u in scoped.items():
                        fallback_ns.setdefault(p, u)

    if root is None:
        root = ET.fromstring(raw)
    return root, _XmlNsContext(root_ns=root_ns, elem_mc_ns=elem_mc_ns, fallback_ns=fallback_ns)


def _extract_root_open_tag(xml_text: str) -> Tuple[int, int, str]:
    pos = 0
    while pos < len(xml_text):
        lt = xml_text.find("<", pos)
        if lt < 0:
            break
        if xml_text.startswith("<?", lt):
            end = xml_text.find("?>", lt + 2)
            pos = (end + 2) if end >= 0 else len(xml_text)
            continue
        if xml_text.startswith("<!--", lt):
            end = xml_text.find("-->", lt + 4)
            pos = (end + 3) if end >= 0 else len(xml_text)
            continue
        gt = xml_text.find(">", lt + 1)
        if gt < 0:
            break
        return lt, gt, xml_text[lt:gt + 1]
    return -1, -1, ""


def _serialize_xml(
    root: ET.Element,
    default_ns: Optional[str] = None,
    ns_ctx: Optional[_XmlNsContext] = None,
) -> bytes:
    """Xuất XML an toàn cho Word (bảo toàn tiền tố MC Requires/Ignorable/QName và chuẩn hóa default_ns)."""
    raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    txt = raw.decode("utf-8")
    tag_start, tag_end, open_tag = _extract_root_open_tag(txt)

    out_pfx_to_uri: Dict[str, str] = {}
    out_uri_to_pfx: Dict[str, str] = {}
    for pfx, raw_uri in re.findall(r'xmlns:([A-Za-z0-9_.\-]+)="([^"]+)"', open_tag):
        uri = _xml_unescape(raw_uri)
        out_pfx_to_uri[pfx] = uri
        out_uri_to_pfx.setdefault(uri, pfx)

    mc_elems: List[ET.Element] = []
    for el in root.iter():
        if (
            _MC_IGNORABLE_ATTR in el.attrib
            or _MC_MUST_UNDERSTAND_ATTR in el.attrib
            or (el.tag == _MC_CHOICE_TAG and "Requires" in el.attrib)
            or any(qa in el.attrib for qa in _MC_QNAME_LIST_ATTRS)
        ):
            mc_elems.append(el)

    extra_xmlns: Dict[str, str] = {}
    mutated = False

    def _lookup_uri(el: ET.Element, pfx: str) -> Optional[str]:
        if ns_ctx is not None:
            el_map = ns_ctx.elem_mc_ns.get(el)
            if el_map and pfx in el_map:
                return el_map[pfx]
            if pfx in ns_ctx.root_ns:
                return ns_ctx.root_ns[pfx]
            if pfx in ns_ctx.fallback_ns:
                return ns_ctx.fallback_ns[pfx]
        if pfx in out_pfx_to_uri:
            return out_pfx_to_uri[pfx]
        return _KNOWN_NAMESPACES.get(pfx)

    def _ensure_out_prefix(orig_pfx: str, uri: str) -> str:
        if uri in out_uri_to_pfx:
            return out_uri_to_pfx[uri]
        if orig_pfx and orig_pfx not in out_pfx_to_uri:
            cand = orig_pfx
        else:
            known = _URI_TO_KNOWN_PREFIX.get(uri)
            if known and known not in out_pfx_to_uri:
                cand = known
            else:
                idx = 0
                while f"mcns{idx}" in out_pfx_to_uri:
                    idx += 1
                cand = f"mcns{idx}"
        out_pfx_to_uri[cand] = uri
        out_uri_to_pfx[uri] = cand
        extra_xmlns[cand] = uri
        return cand

    # Bước 1: Ánh xạ lại các thuộc tính MC bắt buộc (Requires, MustUnderstand, ProcessContent, Preserve*)
    for el in mc_elems:
        for pfx_attr in (
            ("Requires",) if (el.tag == _MC_CHOICE_TAG and "Requires" in el.attrib) else ()
        ) + ((_MC_MUST_UNDERSTAND_ATTR,) if _MC_MUST_UNDERSTAND_ATTR in el.attrib else ()):
            old_val = el.attrib[pfx_attr]
            mapped: List[str] = []
            for pfx in old_val.split():
                uri = _lookup_uri(el, pfx)
                new_pfx = _ensure_out_prefix(pfx, uri) if uri else pfx
                if new_pfx not in mapped:
                    mapped.append(new_pfx)
            new_val = " ".join(mapped)
            if new_val != old_val:
                el.attrib[pfx_attr] = new_val
                mutated = True

        for qattr in _MC_QNAME_LIST_ATTRS:
            if qattr not in el.attrib:
                continue
            old_val = el.attrib[qattr]
            mapped_q: List[str] = []
            for tok in old_val.split():
                if ":" in tok:
                    pfx, local = tok.split(":", 1)
                    uri = _lookup_uri(el, pfx)
                    new_pfx = _ensure_out_prefix(pfx, uri) if uri else pfx
                    new_tok = f"{new_pfx}:{local}"
                else:
                    new_tok = tok
                if new_tok not in mapped_q:
                    mapped_q.append(new_tok)
            new_val = " ".join(mapped_q)
            if new_val != old_val:
                el.attrib[qattr] = new_val
                mutated = True

    # Bước 2: Ánh xạ lại và dọn mc:Ignorable trên root lẫn phần tử con
    for el in mc_elems:
        if _MC_IGNORABLE_ATTR not in el.attrib:
            continue
        old_val = el.attrib[_MC_IGNORABLE_ATTR]
        kept: List[str] = []
        for pfx in old_val.split():
            uri = _lookup_uri(el, pfx)
            if uri and uri in out_uri_to_pfx:
                cand = out_uri_to_pfx[uri]
            elif pfx in out_pfx_to_uri:
                cand = pfx
            else:
                continue
            if cand not in kept:
                kept.append(cand)
        if kept:
            new_val = " ".join(kept)
            if new_val != old_val:
                el.attrib[_MC_IGNORABLE_ATTR] = new_val
                mutated = True
        else:
            del el.attrib[_MC_IGNORABLE_ATTR]
            mutated = True

    if mutated:
        raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        txt = raw.decode("utf-8")
        tag_start, tag_end, open_tag = _extract_root_open_tag(txt)

    if extra_xmlns and tag_start >= 0 and tag_end > tag_start:
        ns_decl = "".join(
            f' xmlns:{pfx}="{_xml_escape(uri, {chr(34): "&quot;"})}"'
            for pfx, uri in extra_xmlns.items()
        )
        insert_at = tag_end - 1 if txt[tag_end - 1] == "/" else tag_end
        txt = txt[:insert_at] + ns_decl + txt[insert_at:]
        raw = txt.encode("utf-8")

    if default_ns:
        txt = raw.decode("utf-8")
        m = re.search(rf'xmlns:([A-Za-z0-9_.\-]+)="{re.escape(default_ns)}"', txt)
        if m:
            pfx = m.group(1)
            txt = txt.replace(f'xmlns:{pfx}="{default_ns}"', f'xmlns="{default_ns}"', 1)
            txt = txt.replace(f"<{pfx}:", "<").replace(f"</{pfx}:", "</")
            return txt.encode("utf-8")
    return raw


# =============================================================================
# Low-Level ElementTree OOXML Helpers
# =============================================================================


def _remove_children(parent: ET.Element, tag_local: str) -> None:
    target = _w(tag_local)
    for ch in list(parent.findall(target)):
        parent.remove(ch)


def _insert_ordered(parent: ET.Element, new_el: ET.Element, tag_local: str, order_list: Sequence[str]) -> None:
    if tag_local not in order_list:
        parent.append(new_el)
        return
    target_idx = order_list.index(tag_local)
    order_map = {_w(name): idx for idx, name in enumerate(order_list)}
    for idx, child in enumerate(list(parent)):
        if order_map.get(child.tag, len(order_list)) > target_idx:
            parent.insert(idx, new_el)
            return
    parent.append(new_el)


def _set_child_ordered(parent: ET.Element, new_el: ET.Element, tag_local: str, order_list: Sequence[str]) -> None:
    _remove_children(parent, tag_local)
    _insert_ordered(parent, new_el, tag_local, order_list)


def _get_or_add(parent: ET.Element, tag_local: str, order_list: Sequence[str]) -> ET.Element:
    found = parent.find(_w(tag_local))
    if found is not None:
        return found
    el = ET.Element(_w(tag_local))
    _insert_ordered(parent, el, tag_local, order_list)
    return el


def _get_or_add_first(parent: ET.Element, tag_local: str) -> ET.Element:
    """Đảm bảo phần tử mở đầu schema (pPr/rPr/tblPr/tcPr/trPr) luôn nằm ở vị trí đầu tiên (index 0)."""
    found = parent.find(_w(tag_local))
    if found is not None:
        return found
    el = ET.Element(_w(tag_local))
    parent.insert(0, el)
    return el


def _set_rpr_font(
    rPr: ET.Element,
    font_name: str,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_hex: Optional[str] = None,
    all_caps: Optional[bool] = None,
) -> None:
    rFonts = _get_or_add(rPr, "rFonts", RPR_ORDER)
    for attr in THEME_FONT_ATTRS:
        rFonts.attrib.pop(_w(attr), None)
    for attr in FONT_REGION_ATTRS:
        rFonts.set(_w(attr), font_name)

    if bold is not None:
        for tag in ("b", "bCs"):
            el = ET.Element(_w(tag))
            if not bold:
                el.set(_w("val"), "0")
            _set_child_ordered(rPr, el, tag, RPR_ORDER)

    if italic is not None:
        for tag in ("i", "iCs"):
            el = ET.Element(_w(tag))
            if not italic:
                el.set(_w("val"), "0")
            _set_child_ordered(rPr, el, tag, RPR_ORDER)

    if all_caps is not None:
        el = ET.Element(_w("caps"))
        if not all_caps:
            el.set(_w("val"), "0")
        _set_child_ordered(rPr, el, "caps", RPR_ORDER)

    if color_hex is not None:
        col = ET.Element(_w("color"))
        col.set(_w("val"), color_hex.lstrip("#").upper())
        _set_child_ordered(rPr, col, "color", RPR_ORDER)

    if size_pt is not None:
        hp = str(pt_to_half_pt(size_pt))
        for tag in ("sz", "szCs"):
            el = ET.Element(_w(tag))
            el.set(_w("val"), hp)
            _set_child_ordered(rPr, el, tag, RPR_ORDER)


def _set_run_font(
    r_el: ET.Element,
    font_name: str,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_hex: Optional[str] = None,
    all_caps: Optional[bool] = None,
) -> None:
    rPr = _get_or_add_first(r_el, "rPr")
    _set_rpr_font(
        rPr,
        font_name,
        size_pt=size_pt,
        bold=bold,
        italic=italic,
        color_hex=color_hex,
        all_caps=all_caps,
    )


def _set_p_jc(p_el: ET.Element, val: str) -> None:
    pPr = _get_or_add_first(p_el, "pPr")
    jc = ET.Element(_w("jc"))
    jc.set(_w("val"), val)
    _set_child_ordered(pPr, jc, "jc", PPR_ORDER)


def _set_p_indent(
    p_el: ET.Element,
    *,
    first_line_cm: Optional[float] = None,
    left_cm: Optional[float] = None,
) -> None:
    pPr = _get_or_add_first(p_el, "pPr")
    ind = _get_or_add(pPr, "ind", PPR_ORDER)
    if first_line_cm is not None:
        ind.attrib.pop(_w("hanging"), None)
        ind.set(_w("firstLine"), str(cm_to_dxa(first_line_cm)))
    if left_cm is not None:
        ind.attrib.pop(_w("start"), None)
        ind.set(_w("left"), str(cm_to_dxa(left_cm)))


def _set_p_spacing(
    p_el: ET.Element,
    *,
    line_mult: Optional[float] = None,
    before_pt: Optional[float] = None,
    after_pt: Optional[float] = None,
) -> None:
    pPr = _get_or_add_first(p_el, "pPr")
    sp = _get_or_add(pPr, "spacing", PPR_ORDER)
    if line_mult is not None:
        sp.set(_w("line"), str(int(round(line_mult * 240))))
        sp.set(_w("lineRule"), "auto")
    if before_pt is not None:
        sp.set(_w("before"), str(pt_to_twips(before_pt)))
    if after_pt is not None:
        sp.set(_w("after"), str(pt_to_twips(after_pt)))


def _set_p_keep_next(p_el: ET.Element, enabled: bool = True) -> None:
    if enabled:
        pPr = _get_or_add_first(p_el, "pPr")
        _set_child_ordered(pPr, ET.Element(_w("keepNext")), "keepNext", PPR_ORDER)
    else:
        pPr = p_el.find(_w("pPr"))
        if pPr is not None:
            _remove_children(pPr, "keepNext")


def _set_p_page_break_before(p_el: ET.Element, enabled: bool = True) -> None:
    if enabled:
        pPr = _get_or_add_first(p_el, "pPr")
        _set_child_ordered(pPr, ET.Element(_w("pageBreakBefore")), "pageBreakBefore", PPR_ORDER)
    else:
        pPr = p_el.find(_w("pPr"))
        if pPr is not None:
            _remove_children(pPr, "pageBreakBefore")


def _set_p_bottom_border(p_el: ET.Element, color_hex: str, sz: str = "6", space: str = "4") -> None:
    pPr = _get_or_add_first(p_el, "pPr")
    pBdr = ET.Element(_w("pBdr"))
    bot = ET.SubElement(pBdr, _w("bottom"))
    bot.set(_w("val"), "single")
    bot.set(_w("sz"), sz)
    bot.set(_w("space"), space)
    bot.set(_w("color"), color_hex.lstrip("#"))
    _set_child_ordered(pPr, pBdr, "pBdr", PPR_ORDER)


def _remove_p_bottom_border(p_el: ET.Element) -> None:
    pPr = p_el.find(_w("pPr"))
    if pPr is not None:
        _remove_children(pPr, "pBdr")


def _set_p_bottom_frame(p_el: ET.Element, width_cm: float, h_anchor: str = "page") -> None:
    _set_p_jc(p_el, "center")
    _set_p_spacing(p_el, line_mult=1.0, before_pt=0.0, after_pt=0.0)
    _set_p_indent(p_el, first_line_cm=0.0, left_cm=0.0)
    pPr = _get_or_add_first(p_el, "pPr")
    frame = ET.Element(_w("framePr"))
    frame.set(_w("w"), str(cm_to_dxa(max(4.0, width_cm))))
    frame.set(_w("hRule"), "auto")
    frame.set(_w("vSpace"), "0")
    frame.set(_w("hSpace"), "0")
    frame.set(_w("wrap"), "around")
    frame.set(_w("hAnchor"), h_anchor)
    frame.set(_w("xAlign"), "center")
    frame.set(_w("vAnchor"), "margin")
    frame.set(_w("yAlign"), "bottom")
    _set_child_ordered(pPr, frame, "framePr", PPR_ORDER)


def _collapse_empty_p(p_el: ET.Element) -> None:
    _set_p_spacing(p_el, line_mult=1.0, before_pt=0.0, after_pt=0.0)
    pPr = _get_or_add_first(p_el, "pPr")
    rPr = ET.Element(_w("rPr"))
    sz = ET.SubElement(rPr, _w("sz"))
    sz.set(_w("val"), "2")
    szCs = ET.SubElement(rPr, _w("szCs"))
    szCs.set(_w("val"), "2")
    _set_child_ordered(pPr, rPr, "rPr", PPR_ORDER)


def _neutralize_colors(el: ET.Element, border_hex: str = "808080", fill_hex: str = "F2F2F2") -> None:
    for tag in ("pgBorders", "pBdr", "tblBorders", "tcBorders"):
        targets = [el] if el.tag == _w(tag) else el.findall(f".//{_w(tag)}")
        for bdr in targets:
            for ch in list(bdr):
                col = ch.get(_w("color"))
                if col and not is_grayscale_hex(col):
                    ch.set(_w("color"), border_hex.lstrip("#"))
                for attr in ("themeColor", "themeShade", "themeTint"):
                    ch.attrib.pop(_w(attr), None)

    for shd in el.findall(f".//{_w('shd')}"):
        fill = shd.get(_w("fill"))
        if fill and not is_grayscale_hex(fill):
            shd.set(_w("fill"), fill_hex.lstrip("#"))
        for attr in ("themeFill", "themeFillShade", "themeFillTint"):
            shd.attrib.pop(_w(attr), None)


def _set_cover_double_border(sectPr: ET.Element, color_hex: str = "000000") -> None:
    pg_bdr = ET.Element(_w("pgBorders"))
    pg_bdr.set(_w("offsetFrom"), "page")
    pg_bdr.set(_w("zOrder"), "front")
    pg_bdr.set(_w("display"), "allPages")
    c = color_hex.lstrip("#")
    for side in ("top", "left", "bottom", "right"):
        s = ET.SubElement(pg_bdr, _w(side))
        s.set(_w("val"), "double")
        s.set(_w("sz"), "12")
        s.set(_w("space"), "24")
        s.set(_w("color"), c)
    _set_child_ordered(sectPr, pg_bdr, "pgBorders", SECTPR_ORDER)


def _enable_update_fields(entries: Dict[str, bytes]) -> None:
    raw = entries.get("word/settings.xml")
    if raw:
        root, ns_ctx = _parse_xml(raw)
    else:
        root, ns_ctx = ET.Element(_w("settings")), None
    _remove_children(root, "updateFields")
    uf = ET.SubElement(root, _w("updateFields"))
    uf.set(_w("val"), "true")
    entries["word/settings.xml"] = _serialize_xml(root, ns_ctx=ns_ctx)


# =============================================================================
# Stage 0: Safe Auto Section Splitting
# =============================================================================


def _strip_leading_page_breaks(p_el: ET.Element) -> None:
    _set_p_page_break_before(p_el, False)
    for r_el in list(p_el.findall(_w("r"))):
        removed_any = False
        stop = False
        for ch in list(r_el):
            if ch.tag == _w("rPr"):
                continue
            if ch.tag == _w("br") and (ch.get(_w("type")) or "").lower() == "page":
                r_el.remove(ch)
                removed_any = True
            elif ch.tag == _w("t") and not (ch.text or "").strip():
                continue
            else:
                stop = True
                break
        if removed_any and not [c for c in list(r_el) if c.tag != _w("rPr")]:
            p_el.remove(r_el)
        if stop:
            break


def _strip_trailing_page_breaks(p_el: ET.Element) -> None:
    for r_el in reversed(list(p_el.findall(_w("r")))):
        removed_any = False
        stop = False
        for ch in reversed(list(r_el)):
            if ch.tag == _w("rPr"):
                continue
            if ch.tag == _w("br") and (ch.get(_w("type")) or "").lower() == "page":
                r_el.remove(ch)
                removed_any = True
            elif ch.tag == _w("t") and not (ch.text or "").strip():
                continue
            else:
                stop = True
                break
        if removed_any and not [c for c in list(r_el) if c.tag != _w("rPr")]:
            p_el.remove(r_el)
        if stop:
            break


def _apply_auto_section_splits(
    body: ET.Element,
    style_reg: CanonicalStyleRegistry,
    detect_headings: bool,
) -> int:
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

        for tag in ("headerReference", "footerReference", "titlePg", "pgNumType"):
            _remove_children(host_sectPr, tag)
        if has_cover_split:
            _remove_children(host_sectPr, "pgBorders")
        type_el = ET.Element(_w("type"))
        type_el.set(_w("val"), "nextPage")
        _set_child_ordered(host_sectPr, type_el, "type", SECTPR_ORDER)

        for pos_in_sec in range(len(sec_splits) - 1, -1, -1):
            sp = sec_splits[pos_in_sec]
            target_el = children[sp.body_child_index]
            prev_el = children[sp.body_child_index - 1] if sp.body_child_index > 0 else None

            if target_el.tag == _w("p"):
                _strip_leading_page_breaks(target_el)
            if prev_el is not None and prev_el.tag == _w("p"):
                _strip_trailing_page_breaks(prev_el)

            ending_sectPr = copy.deepcopy(orig_sectPr)
            if pos_in_sec == 0:
                if sp.kind != "after_cover":
                    _remove_children(ending_sectPr, "pgBorders")
            else:
                for tag in ("headerReference", "footerReference", "titlePg", "pgNumType"):
                    _remove_children(ending_sectPr, tag)
                _remove_children(ending_sectPr, "pgBorders")
                mid_type = ET.Element(_w("type"))
                mid_type.set(_w("val"), "nextPage")
                _set_child_ordered(ending_sectPr, mid_type, "type", SECTPR_ORDER)

            prev_pPr = prev_el.find(_w("pPr")) if (prev_el is not None and prev_el.tag == _w("p")) else None
            can_attach_prev = (
                prev_el is not None
                and prev_el.tag == _w("p")
                and (prev_pPr is None or prev_pPr.find(_w("sectPr")) is None)
            )
            if can_attach_prev:
                pPr = _get_or_add_first(prev_el, "pPr")
                _set_child_ordered(pPr, ending_sectPr, "sectPr", PPR_ORDER)
            else:
                carrier = ET.Element(_w("p"))
                pPr = ET.SubElement(carrier, _w("pPr"))
                _collapse_empty_p(carrier)
                _set_child_ordered(pPr, ending_sectPr, "sectPr", PPR_ORDER)
                insert_pos = list(body).index(target_el)
                body.insert(insert_pos, carrier)

    return len(splits)


# =============================================================================
# Stage 1: Page Setup & Styles (Canonical Style Registry Aware)
# =============================================================================


def _configure_sect_page_setup(sectPr: ET.Element, spec: ReportSpec, preserve_orientation: bool) -> float:
    is_land = preserve_orientation and section_is_landscape_el(sectPr, W_NS)
    pgSz = ET.Element(_w("pgSz"))
    if is_land:
        pgSz.set(_w("w"), str(cm_to_dxa(spec.page_height_cm)))
        pgSz.set(_w("h"), str(cm_to_dxa(spec.page_width_cm)))
        pgSz.set(_w("orient"), "landscape")
    else:
        pgSz.set(_w("w"), str(cm_to_dxa(spec.page_width_cm)))
        pgSz.set(_w("h"), str(cm_to_dxa(spec.page_height_cm)))
    _set_child_ordered(sectPr, pgSz, "pgSz", SECTPR_ORDER)

    pgMar = ET.Element(_w("pgMar"))
    pgMar.set(_w("top"), str(cm_to_dxa(spec.margin_top_cm)))
    pgMar.set(_w("bottom"), str(cm_to_dxa(spec.margin_bottom_cm)))
    pgMar.set(_w("left"), str(cm_to_dxa(spec.margin_left_cm)))
    pgMar.set(_w("right"), str(cm_to_dxa(spec.margin_right_cm)))
    pgMar.set(_w("header"), str(cm_to_dxa(spec.header_distance_cm)))
    pgMar.set(_w("footer"), str(cm_to_dxa(spec.footer_distance_cm)))
    pgMar.set(_w("gutter"), "0")
    _set_child_ordered(sectPr, pgMar, "pgMar", SECTPR_ORDER)
    return spec.printable_width_for_section(is_landscape=is_land)


def _set_sect_margins_cm(sectPr: ET.Element, top: float, bottom: float, left: float, right: float) -> None:
    pgMar = _get_or_add(sectPr, "pgMar", SECTPR_ORDER)
    pgMar.set(_w("top"), str(cm_to_dxa(top)))
    pgMar.set(_w("bottom"), str(cm_to_dxa(bottom)))
    pgMar.set(_w("left"), str(cm_to_dxa(left)))
    pgMar.set(_w("right"), str(cm_to_dxa(right)))


def _ensure_style_el(
    styles_root: ET.Element,
    style_reg: CanonicalStyleRegistry,
    canonical_name: str,
    default_id: str,
    *,
    base_style_id: Optional[str] = None,
    outline_level: Optional[int] = None,
    builtin_no_custom: bool = False,
) -> ET.Element:
    existing_id = style_reg.style_id_for_canonical(canonical_name, "paragraph")
    style_el = None
    if existing_id:
        for s_el in styles_root.findall(_w("style")):
            if s_el.get(_w("styleId")) == existing_id:
                style_el = s_el
                break

    if style_el is None:
        style_el = ET.SubElement(styles_root, _w("style"))
        style_el.set(_w("type"), "paragraph")
        style_el.set(_w("styleId"), default_id)
        name_el = ET.SubElement(style_el, _w("name"))
        name_el.set(_w("val"), canonical_name)
        if base_style_id:
            bo = ET.SubElement(style_el, _w("basedOn"))
            bo.set(_w("val"), base_style_id)
        ET.SubElement(style_el, _w("qFormat"))
    elif builtin_no_custom:
        style_el.attrib.pop(_w("customStyle"), None)

    if outline_level is not None:
        pPr = style_el.find(_w("pPr"))
        if pPr is None:
            pPr = ET.SubElement(style_el, _w("pPr"))
        ol = ET.Element(_w("outlineLvl"))
        ol.set(_w("val"), str(outline_level))
        _set_child_ordered(pPr, ol, "outlineLvl", PPR_ORDER)

    return style_el


def _set_style_ppr(
    style_el: ET.Element,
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
    pPr = style_el.find(_w("pPr"))
    if pPr is None:
        pPr = ET.SubElement(style_el, _w("pPr"))

    if keep_next is not None:
        if keep_next:
            _set_child_ordered(pPr, ET.Element(_w("keepNext")), "keepNext", PPR_ORDER)
        else:
            _remove_children(pPr, "keepNext")
    if keep_lines is not None:
        if keep_lines:
            _set_child_ordered(pPr, ET.Element(_w("keepLines")), "keepLines", PPR_ORDER)
        else:
            _remove_children(pPr, "keepLines")
    if clear_page_break_before:
        _remove_children(pPr, "pageBreakBefore")

    if line_mult is not None or before_pt is not None or after_pt is not None:
        sp = _get_or_add(pPr, "spacing", PPR_ORDER)
        if line_mult is not None:
            sp.set(_w("line"), str(int(round(line_mult * 240))))
            sp.set(_w("lineRule"), "auto")
        if before_pt is not None:
            sp.set(_w("before"), str(pt_to_twips(before_pt)))
        if after_pt is not None:
            sp.set(_w("after"), str(pt_to_twips(after_pt)))

    if first_line_cm is not None or left_cm is not None:
        ind = _get_or_add(pPr, "ind", PPR_ORDER)
        if first_line_cm is not None:
            ind.attrib.pop(_w("hanging"), None)
            ind.set(_w("firstLine"), str(cm_to_dxa(first_line_cm)))
        if left_cm is not None:
            ind.attrib.pop(_w("start"), None)
            ind.set(_w("left"), str(cm_to_dxa(left_cm)))

    if jc is not None:
        jc_el = ET.Element(_w("jc"))
        jc_el.set(_w("val"), jc)
        _set_child_ordered(pPr, jc_el, "jc", PPR_ORDER)


def _set_style_rpr(
    style_el: ET.Element,
    font_name: str,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_hex: Optional[str] = None,
    all_caps: Optional[bool] = None,
) -> None:
    rPr = style_el.find(_w("rPr"))
    if rPr is None:
        rPr = ET.SubElement(style_el, _w("rPr"))
    _set_rpr_font(
        rPr,
        font_name,
        size_pt=size_pt,
        bold=bold,
        italic=italic,
        color_hex=color_hex,
        all_caps=all_caps,
    )


def _configure_styles(
    styles_root: ET.Element,
    body: ET.Element,
    spec: ReportSpec,
    style_reg: CanonicalStyleRegistry,
) -> CanonicalStyleRegistry:
    normal_el = _ensure_style_el(styles_root, style_reg, "Normal", "Normal")
    normal_id = normal_el.get(_w("styleId")) or "Normal"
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
        h_el = _ensure_style_el(
            styles_root,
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
    cap_el = _ensure_style_el(
        styles_root,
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

    toc_instrs: List[str] = []
    for p_el in body.findall(_w("p")):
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
            toc_el = _ensure_style_el(
                styles_root,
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
        tof_el = _ensure_style_el(
            styles_root,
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

    for s_el in styles_root.findall(_w("style")):
        if (s_el.get(_w("type")) or "") != "paragraph":
            continue
        sid = s_el.get(_w("styleId"))
        if style_reg.is_title_or_subtitle(sid):
            _set_style_rpr(s_el, spec.font_heading, color_hex=spec.colors.text)
            if style_reg.canonical_name_for_id(sid) in ("title", "tiêu đề"):
                pPr = s_el.find(_w("pPr"))
                if pPr is not None:
                    _remove_children(pPr, "pBdr")

    return CanonicalStyleRegistry(styles_root, W_NS)


# =============================================================================
# Stage 2 & Image Clamping Helpers
# =============================================================================


_ALLOWED_SPLIT_P_CHILDREN = frozenset({_w("pPr"), _w("r"), _w("proofErr")})
_UNSAFE_SPLIT_RUN_CHILDREN = frozenset({
    _w("fldChar"),
    _w("instrText"),
    _w("drawing"),
    _w("pict"),
    _w("object"),
})


def _split_soft_breaks_in_body(body: ET.Element, p_el: ET.Element) -> int:
    has_soft_br = any(
        br.get(_w("type")) in (None, "textWrapping")
        for br in p_el.findall(f".//{_w('br')}")
    )
    has_newline = any("\n" in (t.text or "") for t in p_el.findall(f".//{_w('t')}"))
    if not has_soft_br and not has_newline:
        return 0

    for ch in list(p_el):
        if ch.tag not in _ALLOWED_SPLIT_P_CHILDREN:
            return 0

    lines: List[List[Tuple[int, Optional[ET.Element], ET.Element]]] = [[]]
    w_rPr = _w("rPr")
    w_t = _w("t")
    w_br = _w("br")
    w_type = _w("type")
    w_lrpb = _w("lastRenderedPageBreak")

    for r_idx, r_el in enumerate(p_el.findall(_w("r"))):
        rPr = r_el.find(w_rPr)
        rPr_copy = copy.deepcopy(rPr) if rPr is not None else None
        for ch in list(r_el):
            if ch.tag == w_rPr:
                continue
            if ch.tag in _UNSAFE_SPLIT_RUN_CHILDREN:
                return 0
            if ch.tag == w_t:
                parts = (ch.text or "").split("\n")
                for idx, part in enumerate(parts):
                    if idx > 0:
                        lines.append([])
                    if part:
                        t_el = ET.Element(w_t)
                        t_el.set(_qn(XML_NS, "space"), "preserve")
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

    pPr_orig = p_el.find(_w("pPr"))
    orig_sectPr = None
    if pPr_orig is not None:
        sp = pPr_orig.find(_w("sectPr"))
        if sp is not None:
            orig_sectPr = copy.deepcopy(sp)
            pPr_orig.remove(sp)
    pPr_template = copy.deepcopy(pPr_orig) if pPr_orig is not None else None

    for ch in list(p_el):
        if ch.tag != _w("pPr"):
            p_el.remove(ch)

    def _populate(target_p: ET.Element, segs) -> None:
        cur_gid: Optional[int] = None
        cur_r: Optional[ET.Element] = None
        for gid, rPr_c, node in segs:
            if cur_r is None or gid != cur_gid:
                cur_r = ET.SubElement(target_p, _w("r"))
                if rPr_c is not None:
                    cur_r.append(copy.deepcopy(rPr_c))
                cur_gid = gid
            cur_r.append(copy.deepcopy(node))

    _populate(p_el, non_empty[0])
    insert_pos = list(body).index(p_el) + 1
    last_p = p_el
    created = 0
    for segs in non_empty[1:]:
        new_p = ET.Element(_w("p"))
        if pPr_template is not None:
            new_p.append(copy.deepcopy(pPr_template))
        _populate(new_p, segs)
        body.insert(insert_pos, new_p)
        insert_pos += 1
        last_p = new_p
        created += 1

    if orig_sectPr is not None:
        last_pPr = _get_or_add_first(last_p, "pPr")
        _set_child_ordered(last_pPr, orig_sectPr, "sectPr", PPR_ORDER)
    return created


def _clamp_images(p_el: ET.Element, max_width_cm: float) -> int:
    max_emu = cm_to_emu(max_width_cm)
    resized = 0
    wp_ext_tag = _qn(WP_NS, "extent")
    a_ext_tag = _qn(A_NS, "ext")
    for drawing in p_el.findall(f".//{_w('drawing')}"):
        for ext in drawing.findall(f".//{wp_ext_tag}"):
            try:
                cx = int(ext.get("cx") or "0")
                cy = int(ext.get("cy") or "0")
            except ValueError:
                continue
            if cx > max_emu and cx > 0:
                scale = max_emu / float(cx)
                new_cx = max_emu
                new_cy = int(round(cy * scale))
                ext.set("cx", str(new_cx))
                ext.set("cy", str(new_cy))
                for a_ext in drawing.findall(f".//{a_ext_tag}"):
                    try:
                        if int(a_ext.get("cx") or "0") == cx:
                            a_ext.set("cx", str(new_cx))
                            a_ext.set("cy", str(new_cy))
                    except ValueError:
                        pass
                resized += 1
    return resized


# =============================================================================
# Stage 5: Table Helpers (ElementTree)
# =============================================================================


def _set_table_fixed_widths(tbl_el: ET.Element, col_widths_cm: Sequence[float]) -> None:
    col_dxas = [cm_to_dxa(w) for w in col_widths_cm]
    total_dxa = sum(col_dxas)
    tblPr = _get_or_add_first(tbl_el, "tblPr")

    tblW = ET.Element(_w("tblW"))
    tblW.set(_w("w"), str(total_dxa))
    tblW.set(_w("type"), "dxa")
    _set_child_ordered(tblPr, tblW, "tblW", TBLPR_ORDER)

    jc = ET.Element(_w("jc"))
    jc.set(_w("val"), "center")
    _set_child_ordered(tblPr, jc, "jc", TBLPR_ORDER)

    tblLayout = ET.Element(_w("tblLayout"))
    tblLayout.set(_w("type"), "fixed")
    _set_child_ordered(tblPr, tblLayout, "tblLayout", TBLPR_ORDER)

    tblGrid = tbl_el.find(_w("tblGrid"))
    if tblGrid is None:
        tblGrid = ET.Element(_w("tblGrid"))
        tbl_el.insert(1, tblGrid)
    for ch in list(tblGrid):
        tblGrid.remove(ch)
    for dxa in col_dxas:
        gc = ET.SubElement(tblGrid, _w("gridCol"))
        gc.set(_w("w"), str(dxa))

    for tr in tbl_el.findall(_w("tr")):
        col_cursor = 0
        for tc in tr.findall(_w("tc")):
            tcPr = _get_or_add_first(tc, "tcPr")
            gs = tcPr.find(_w("gridSpan"))
            try:
                span = max(1, int(gs.get(_w("val")) or "1")) if gs is not None else 1
            except ValueError:
                span = 1
            if col_cursor < len(col_dxas):
                end_idx = min(len(col_dxas), col_cursor + span)
                tcW = ET.Element(_w("tcW"))
                tcW.set(_w("w"), str(sum(col_dxas[col_cursor:end_idx])))
                tcW.set(_w("type"), "dxa")
                _set_child_ordered(tcPr, tcW, "tcW", TCPR_ORDER)
            col_cursor += span


def _set_table_borders(tbl_el: ET.Element, color_hex: str, sz: str = "4") -> None:
    tblPr = _get_or_add_first(tbl_el, "tblPr")
    bdr = ET.Element(_w("tblBorders"))
    c = color_hex.lstrip("#")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        s = ET.SubElement(bdr, _w(side))
        s.set(_w("val"), "single")
        s.set(_w("sz"), sz)
        s.set(_w("space"), "0")
        s.set(_w("color"), c)
    _set_child_ordered(tblPr, bdr, "tblBorders", TBLPR_ORDER)


# =============================================================================
# Stage 6: Header / Footer Relationship & XML Helpers (ElementTree)
# =============================================================================


def _parse_rels_map(entries: Dict[str, bytes]) -> Dict[str, str]:
    rels_bytes = entries.get("word/_rels/document.xml.rels")
    if not rels_bytes:
        return {}
    rels_root = ET.fromstring(rels_bytes)
    out: Dict[str, str] = {}
    for rel in rels_root:
        if (rel.get("TargetMode") or "").strip().lower() == "external":
            continue
        rid = rel.get("Id") or ""
        norm = resolve_opc_target(rel.get("Target") or "", "word/document.xml")
        if rid and norm:
            out[rid] = norm
    return out


def _resolve_sections_hf_paths(
    sections: Sequence[ET.Element],
    rels_map: Dict[str, str],
) -> List[Dict[str, Optional[str]]]:
    resolved: List[Dict[str, Optional[str]]] = []
    prev: Dict[str, Optional[str]] = {
        "hdr_default": None,
        "hdr_first": None,
        "hdr_even": None,
        "ftr_default": None,
        "ftr_first": None,
        "ftr_even": None,
    }
    r_id = _qn(R_NS, "id")
    for sec in sections:
        cur = dict(prev)
        for href in sec.findall(_w("headerReference")):
            rtype = (href.get(_w("type")) or "default").lower()
            rid = href.get(r_id) or ""
            if rtype == "default" and rid in rels_map:
                cur["hdr_default"] = rels_map[rid]
            elif rtype == "first" and rid in rels_map:
                cur["hdr_first"] = rels_map[rid]
            elif rtype == "even" and rid in rels_map:
                cur["hdr_even"] = rels_map[rid]
        for fref in sec.findall(_w("footerReference")):
            rtype = (fref.get(_w("type")) or "default").lower()
            rid = fref.get(r_id) or ""
            if rtype == "default" and rid in rels_map:
                cur["ftr_default"] = rels_map[rid]
            elif rtype == "first" and rid in rels_map:
                cur["ftr_first"] = rels_map[rid]
            elif rtype == "even" and rid in rels_map:
                cur["ftr_even"] = rels_map[rid]
        resolved.append(cur)
        prev = cur
    return resolved


def _settings_has_even_and_odd_headers(entries: Dict[str, bytes]) -> bool:
    raw = entries.get("word/settings.xml")
    if not raw:
        return False
    return _xml_on_off(ET.fromstring(raw).find(_w("evenAndOddHeaders")))


def _paragraph_has_soft_break(p_el: ET.Element) -> bool:
    return any(
        br.get(_w("type")) in (None, "textWrapping")
        for br in p_el.findall(f".//{_w('br')}")
    ) or any("\n" in (t.text or "") for t in p_el.findall(f".//{_w('t')}"))


def _inspect_hf_path(part_path: Optional[str], entries: Dict[str, bytes]) -> Tuple[str, bool, str]:
    if not part_path or part_path not in entries:
        return "empty", False, ""
    return inspect_hf_element_stats(ET.fromstring(entries[part_path]), W_NS)


def _set_sect_hf_ref(sectPr: ET.Element, kind: str, ref_type: str, rid: str) -> None:
    local = "headerReference" if kind == "header" else "footerReference"
    tag = _w(local)
    for ex in list(sectPr.findall(tag)):
        if (ex.get(_w("type")) or "default").lower() == ref_type:
            sectPr.remove(ex)
    ref_el = ET.Element(tag)
    ref_el.set(_w("type"), ref_type)
    ref_el.set(_qn(R_NS, "id"), rid)
    _insert_ordered(sectPr, ref_el, local, SECTPR_ORDER)


def _ensure_own_hf_part(
    sec: ET.Element,
    sections: Sequence[ET.Element],
    kind: str,
    ref_type: str,
    entries: Dict[str, bytes],
    rels_root: ET.Element,
    ct_root: ET.Element,
) -> str:
    local = "headerReference" if kind == "header" else "footerReference"
    rel_type = HDR_REL_TYPE if kind == "header" else FTR_REL_TYPE
    content_type = HDR_CONTENT_TYPE if kind == "header" else FTR_CONTENT_TYPE
    prefix = "header" if kind == "header" else "footer"
    r_id = _qn(R_NS, "id")

    existing_rid = None
    for ref_el in sec.findall(_w(local)):
        if (ref_el.get(_w("type")) or "default").lower() == ref_type:
            existing_rid = ref_el.get(r_id)
            break

    rels_by_id: Dict[str, str] = {}
    max_rid_num = 0
    for rel in list(rels_root):
        rid_str = rel.get("Id") or ""
        m = re.match(r"^rId(\d+)$", rid_str)
        if m:
            max_rid_num = max(max_rid_num, int(m.group(1)))
        if (rel.get("TargetMode") or "").strip().lower() == "external":
            continue
        tgt = resolve_opc_target(rel.get("Target") or "", "word/document.xml")
        if rid_str and tgt:
            rels_by_id[rid_str] = tgt

    if existing_rid and existing_rid in rels_by_id:
        part_path = rels_by_id[existing_rid]
        ref_count = 0
        for s in sections:
            for ref_tag in (_w("headerReference"), _w("footerReference")):
                for r_el in s.findall(ref_tag):
                    rid_other = r_el.get(r_id) or ""
                    if rels_by_id.get(rid_other) == part_path:
                        ref_count += 1
        if ref_count <= 1 and part_path in entries:
            return part_path

    idx_num = 1
    while f"word/{prefix}{idx_num}.xml" in entries:
        idx_num += 1
    part_path = f"word/{prefix}{idx_num}.xml"
    target_rel = f"{prefix}{idx_num}.xml"

    max_rid_num += 1
    new_rid = f"rId{max_rid_num}"
    while new_rid in rels_by_id:
        max_rid_num += 1
        new_rid = f"rId{max_rid_num}"

    rel_el = ET.SubElement(rels_root, _qn(REL_NS, "Relationship"))
    rel_el.set("Id", new_rid)
    rel_el.set("Type", rel_type)
    rel_el.set("Target", target_rel)

    ct_part_name = "/" + part_path
    if not any((ov.get("PartName") or "") == ct_part_name for ov in ct_root.findall(_qn(CT_NS, "Override"))):
        ov_el = ET.SubElement(ct_root, _qn(CT_NS, "Override"))
        ov_el.set("PartName", ct_part_name)
        ov_el.set("ContentType", content_type)

    _set_sect_hf_ref(sec, kind, ref_type, new_rid)
    return part_path


def _sync_hf_part_bytes(part_path: Optional[str], entries: Dict[str, bytes], spec: ReportSpec) -> None:
    if not part_path or part_path not in entries:
        return
    root, ns_ctx = _parse_xml(entries[part_path])
    for r_el in root.findall(f".//{_w('r')}"):
        mono_hex = spec.colors.text if not is_grayscale_hex(run_color_hex_el(r_el, W_NS)) else None
        _set_run_font(r_el, spec.font_body, color_hex=mono_hex)
    _neutralize_colors(root, border_hex=spec.colors.border, fill_hex=spec.colors.surface)
    entries[part_path] = _serialize_xml(root, ns_ctx=ns_ctx)


def _has_explicit_hf_ref(sec: ET.Element, kind: str, ref_type: str) -> bool:
    local = "headerReference" if kind == "header" else "footerReference"
    return any(
        (ref.get(_w("type")) or "default").lower() == ref_type
        for ref in sec.findall(_w(local))
    )


def _register_doc_part_opc(
    rels_root: ET.Element,
    ct_root: ET.Element,
    *,
    part_path: str,
    target_rel: str,
    rel_type: str,
    content_type: str,
) -> None:
    """Đăng ký relationship từ word/document.xml và Override content type cho part mới tạo."""
    existing_ids = set()
    max_rid_num = 0
    has_rel = False
    for rel in list(rels_root):
        rid_str = rel.get("Id") or ""
        if rid_str:
            existing_ids.add(rid_str)
            m = re.match(r"^rId(\d+)$", rid_str)
            if m:
                max_rid_num = max(max_rid_num, int(m.group(1)))
        if (rel.get("TargetMode") or "").strip().lower() == "external":
            continue
        tgt = resolve_opc_target(rel.get("Target") or "", "word/document.xml")
        if (rel.get("Type") or "") == rel_type or tgt == part_path:
            has_rel = True

    if not has_rel:
        max_rid_num += 1
        new_rid = f"rId{max_rid_num}"
        while new_rid in existing_ids:
            max_rid_num += 1
            new_rid = f"rId{max_rid_num}"
        rel_el = ET.SubElement(rels_root, _qn(REL_NS, "Relationship"))
        rel_el.set("Id", new_rid)
        rel_el.set("Type", rel_type)
        rel_el.set("Target", target_rel)

    ct_part_name = "/" + part_path.lstrip("/")
    if not any(
        (ov.get("PartName") or "").lower() == ct_part_name.lower()
        for ov in ct_root.findall(_qn(CT_NS, "Override"))
    ):
        ov_el = ET.SubElement(ct_root, _qn(CT_NS, "Override"))
        ov_el.set("PartName", ct_part_name)
        ov_el.set("ContentType", content_type)


def _ensure_rels_default_ct(ct_root: ET.Element) -> None:
    if not any(
        (df.get("Extension") or "").lower() == "rels"
        for df in ct_root.findall(_qn(CT_NS, "Default"))
    ):
        df_el = ET.SubElement(ct_root, _qn(CT_NS, "Default"))
        df_el.set("Extension", "rels")
        df_el.set("ContentType", RELS_CONTENT_TYPE)


def _make_empty_hf_root(kind: str) -> ET.Element:
    root = ET.Element(_w("hdr" if kind == "header" else "ftr"))
    ET.SubElement(root, _w("p"))
    return root


def _add_hf_text(p_el: ET.Element, text: str, font_name: str, size_pt: float, italic: bool, color_hex: str) -> None:
    r = ET.SubElement(p_el, _w("r"))
    _set_run_font(r, font_name, size_pt=size_pt, italic=italic, color_hex=color_hex)
    if text == "\t":
        ET.SubElement(r, _w("tab"))
    else:
        t = ET.SubElement(r, _w("t"))
        if text != text.strip():
            t.set(_qn(XML_NS, "space"), "preserve")
        t.text = text


def _add_hf_field(p_el: ET.Element, field_name: str, font_name: str, size_pt: float, italic: bool, color_hex: str) -> None:
    def _mk_r() -> ET.Element:
        r = ET.SubElement(p_el, _w("r"))
        _set_run_font(r, font_name, size_pt=size_pt, italic=italic, color_hex=color_hex)
        return r

    rb = _mk_r()
    fc_b = ET.SubElement(rb, _w("fldChar"))
    fc_b.set(_w("fldCharType"), "begin")

    ri = _mk_r()
    ins = ET.SubElement(ri, _w("instrText"))
    ins.set(_qn(XML_NS, "space"), "preserve")
    ins.text = f" {field_name} "

    rs = _mk_r()
    fc_s = ET.SubElement(rs, _w("fldChar"))
    fc_s.set(_w("fldCharType"), "separate")

    rv = _mk_r()
    tv = ET.SubElement(rv, _w("t"))
    tv.text = "1"

    re_el = _mk_r()
    fc_e = ET.SubElement(re_el, _w("fldChar"))
    fc_e.set(_w("fldCharType"), "end")


def _append_page_number_runs(p_el: ET.Element, spec: ReportSpec, use_section_pages: bool, show_total_pages: bool) -> None:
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
    else:
        if label:
            _add_hf_text(p_el, f"{label} ", spec.font_body, sz, it, col)
        _add_hf_field(p_el, "PAGE", spec.font_body, sz, it, col)
        if show_total_pages:
            _add_hf_text(p_el, " / ", spec.font_body, sz, it, col)
            _add_hf_field(p_el, total_fld, spec.font_body, sz, it, col)


def _populate_hf_line(
    p_el: ET.Element,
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
        pPr = _get_or_add_first(p_el, "pPr")
        tabs = ET.Element(_w("tabs"))
        for pos in ("4680", "9360"):
            t = ET.SubElement(tabs, _w("tab"))
            t.set(_w("val"), "clear")
            t.set(_w("pos"), pos)
        if inc_center:
            tc = ET.SubElement(tabs, _w("tab"))
            tc.set(_w("val"), "center")
            tc.set(_w("pos"), str(cm_to_dxa(printable_cm / 2.0)))
        if inc_right:
            tr = ET.SubElement(tabs, _w("tab"))
            tr.set(_w("val"), "right")
            tr.set(_w("pos"), str(cm_to_dxa(printable_cm)))
        _set_child_ordered(pPr, tabs, "tabs", PPR_ORDER)

    if not has_left and not has_right and pn_slot is not None:
        _reset_tabs(False, False)
        _set_p_jc(p_el, pn_slot if pn_slot in ("left", "center", "right") else "right")
        _append_page_number_runs(p_el, spec, use_section_pages, show_total_pages)
    else:
        has_center = pn_slot == "center"
        has_right_slot = has_right or pn_slot == "right"
        _reset_tabs(has_center, has_right_slot)
        _set_p_jc(p_el, "left")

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
        _set_p_bottom_border(p_el, spec.colors.border, sz="4", space="3")


def _set_sect_pg_num_type(sectPr: ET.Element, fmt: Optional[str], start: Optional[int]) -> None:
    ex_fmt, ex_start = get_sect_pg_num_type_el(sectPr, W_NS)
    eff_fmt = fmt if fmt is not None else ex_fmt
    eff_start = start if start is not None else ex_start
    if eff_fmt is None and eff_start is None:
        _remove_children(sectPr, "pgNumType")
        return
    pg_el = ET.Element(_w("pgNumType"))
    if eff_fmt:
        pg_el.set(_w("fmt"), eff_fmt)
    if eff_start is not None:
        pg_el.set(_w("start"), str(eff_start))
    _set_child_ordered(sectPr, pg_el, "pgNumType", SECTPR_ORDER)


# =============================================================================
# Main Reformat Pipeline (Pure-Python Stdlib)
# =============================================================================


def reformat_docx_stdlib(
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
    """Chuẩn hóa toàn diện file .docx bằng Python thuần (0 phụ thuộc ngoài) đối xứng với backend_docx."""
    with zipfile.ZipFile(input_path, "r") as zf:
        entries: Dict[str, bytes] = {name: zf.read(name) for name in zf.namelist()}

    created_styles = "word/styles.xml" not in entries
    created_settings = "word/settings.xml" not in entries

    doc_root, doc_ns_ctx = _parse_xml(entries["word/document.xml"])
    body = doc_root.find(_w("body"))
    init_secs, init_p_map, init_tbl_map = get_body_sections_and_maps(body, W_NS)
    if body.find(_w("sectPr")) is None and (
        not init_secs
        or any(s >= len(init_secs) for s in init_p_map.values())
        or any(s >= len(init_secs) for s in init_tbl_map.values())
    ):
        body.append(ET.Element(_w("sectPr")))
    if not created_styles:
        styles_root, styles_ns_ctx = _parse_xml(entries["word/styles.xml"])
    else:
        styles_root, styles_ns_ctx = ET.Element(_w("styles")), None
    style_reg = CanonicalStyleRegistry(styles_root, W_NS)

    # Stage 0: Safe Auto Section Splitting
    auto_splits = 0
    if spec.auto_sections:
        auto_splits = _apply_auto_section_splits(body, style_reg, detect_headings=detect_headings)

    sections_els, _, _ = get_body_sections_and_maps(body, W_NS)
    if spec.page_start_section is not None and spec.page_start_section >= len(sections_els):
        raise ValueError(
            f"--page-start-section {spec.page_start_section} vượt quá số section hiện có (0..{len(sections_els) - 1})."
        )

    # Stage 1: Page Setup, Styles & updateFields
    sec_printable_widths: List[float] = []
    for sec in sections_els:
        sec_printable_widths.append(_configure_sect_page_setup(sec, spec, preserve_orientation=preserve_orientation))
        pg_bdr = sec.find(_w("pgBorders"))
        if pg_bdr is not None:
            _neutralize_colors(pg_bdr, border_hex=spec.colors.text)

    default_printable = sec_printable_widths[-1] if sec_printable_widths else spec.printable_width_cm
    style_reg = _configure_styles(styles_root, body, spec, style_reg)
    _enable_update_fields(entries)

    stats: Dict[str, Any] = {
        "input": input_path,
        "output": output_path,
        "engine": "stdlib",
        "preset": spec.name,
        "sections": len(sections_els),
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

    # Stage 2: Split soft breaks in JUSTIFY paragraphs (không tách đoạn danh sách để bảo toàn đánh số)
    for p_el in list(body.findall(_w("p"))):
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
                stats["justified_splits"] += _split_soft_breaks_in_body(body, p_el)

    sections_els, p_sec_map, tbl_sec_map = get_body_sections_and_maps(body, W_NS)

    single_section_has_cover = False
    if len(sections_els) == 1:
        has_pg_bdr0 = sections_els[0].find(_w("pgBorders")) is not None
        para_signals = []
        for p_el in body.findall(_w("p")):
            sid = get_p_style_id(p_el, W_NS)
            txt = extract_paragraph_text(p_el, W_NS)
            is_title = style_reg.is_title_or_subtitle(sid)
            is_centered = paragraph_effective_jc(p_el, style_reg, W_NS) == "center"
            max_pt = paragraph_max_size_pt(p_el, style_reg, W_NS)
            br_before = paragraph_has_page_break_before(p_el, W_NS)
            br_inside = any(
                (br.get(_w("type")) or "").lower() == "page"
                for br in p_el.findall(f".//{_w('br')}")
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

    rels_map_init = _parse_rels_map(entries)
    if cover_section_active:
        sec0_el = sections_els[0]
        if spec.cover_border and sec0_el.find(_w("pgBorders")) is None:
            _set_cover_double_border(sec0_el, spec.colors.text)
        has_pg_bdr0 = sec0_el.find(_w("pgBorders")) is not None
        offset_from, bdr_spaces = extract_pg_border_info_el(sec0_el, W_NS) if has_pg_bdr0 else ("text", {})
        if has_pg_bdr0:
            t_cm, b_cm, l_cm, r_cm = compute_cover_section_margins_cm(spec, offset_from, bdr_spaces)
            _set_sect_margins_cm(sec0_el, t_cm, b_cm, l_cm, r_cm)
            page_w_cm = spec.page_height_cm if section_is_landscape_el(sec0_el, W_NS) else spec.page_width_cm
            sec_printable_widths[0] = round(max(4.0, page_w_cm - l_cm - r_cm), 2)

        fp_ftr_path = None
        for fref in sec0_el.findall(_w("footerReference")):
            if (fref.get(_w("type")) or "").lower() == "first":
                fp_ftr_path = rels_map_init.get(fref.get(_qn(R_NS, "id")) or "")
        fp_ftr_state, _, _ = _inspect_hf_path(fp_ftr_path, entries)
        if fp_ftr_state == "empty":
            sec0_children = [
                ch for ch in list(body)
                if p_sec_map.get(ch) == 0 or tbl_sec_map.get(ch) == 0
            ]
            last_idx = -1
            for idx in range(len(sec0_children) - 1, -1, -1):
                ch = sec0_children[idx]
                if ch.tag == _w("tbl"):
                    if any((t.text or "").strip() for t in ch.findall(f".//{_w('t')}")):
                        last_idx = idx
                        break
                elif ch.tag == _w("p"):
                    if (
                        extract_paragraph_text(ch, W_NS).strip()
                        or paragraph_has_drawing(ch, W_NS)
                        or paragraph_has_field(ch, W_NS)
                    ):
                        last_idx = idx
                        break

            if last_idx >= 0 and sec0_children[last_idx].tag == _w("p"):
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
                        _set_p_bottom_frame(p_last, sec_printable_widths[0], h_anchor=h_anchor)
                        for tail_ch in sec0_children[last_idx + 1:]:
                            if tail_ch.tag == _w("p"):
                                _collapse_empty_p(tail_ch)

    # Stage 4: Paragraphs Pass
    section_h1s: List[List[str]] = [[] for _ in sections_els]
    section_has_toc: List[bool] = [False for _ in sections_els]
    sec0_has_title_style = False
    sec0_has_h1 = False
    sec0_non_empty_count = 0

    p_after_nonempty_tbl = set()
    saw_nonempty_tbl = False
    for ch in list(body):
        if ch.tag == _w("tbl"):
            if (
                any((t.text or "").strip() for t in ch.findall(f".//{_w('t')}"))
                or ch.find(f".//{_w('drawing')}") is not None
                or ch.find(f".//{_w('pict')}") is not None
            ):
                saw_nonempty_tbl = True
        elif ch.tag == _w("p") and saw_nonempty_tbl:
            p_after_nonempty_tbl.add(ch)
            saw_nonempty_tbl = False

    prev_sec_idx: Optional[int] = None
    seen_major_in_section = False
    pending_page_break = False

    def _format_cached_toc_or_tof(p_el: ET.Element, sid: Optional[str]) -> None:
        cname = style_reg.canonical_name_for_id(sid)
        if cname == "table of figures":
            _set_p_jc(p_el, "left")
            _set_p_indent(p_el, first_line_cm=0.0, left_cm=0.0)
            _set_p_spacing(p_el, line_mult=spec.line_spacing, before_pt=0.0, after_pt=spec.space_after_pt)
            for r_el in p_el.findall(f".//{_w('r')}"):
                _set_run_font(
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
            _set_p_jc(p_el, "left")
            _set_p_indent(p_el, first_line_cm=0.0, left_cm=ind_map.get(lvl, 0.0))
            _set_p_spacing(p_el, line_mult=1.25, before_pt=(2.0 if lvl == 1 else 0.0), after_pt=2.0)
            for r_el in p_el.findall(f".//{_w('r')}"):
                _set_run_font(
                    r_el,
                    spec.font_body,
                    size_pt=spec.body_size_pt,
                    bold=(spec.toc1_bold if lvl == 1 else False),
                    italic=False,
                    color_hex=spec.colors.text,
                    all_caps=(spec.h1_uppercase if lvl == 1 else False),
                )

    for p_el in body.findall(_w("p")):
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
            _set_p_jc(p_el, "center")
            if not paragraph_is_list(p_el, style_reg, W_NS):
                _set_p_indent(p_el, first_line_cm=0.0)
            stats["images_resized"] += _clamp_images(p_el, sec_printable)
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
                    for r_el in p_el.findall(f".//{_w('r')}"):
                        if not is_mono_run_el(r_el, W_NS):
                            _set_run_font(r_el, spec.font_body)
                if has_toc_instr or style_reg.is_toc_or_tof_style(sid):
                    seen_major_in_section = True
                pending_page_break = ends_br
                continue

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
            pPr = _get_or_add_first(p_el, "pPr")
            ps = ET.Element(_w("pStyle"))
            ps.set(_w("val"), target_sid)
            _set_child_ordered(pPr, ps, "pStyle", PPR_ORDER)

            sz, bold, italic, sb, sa, align, caps = spec.heading_params(h_level)
            _set_p_keep_next(p_el, True)
            _set_p_spacing(p_el, line_mult=1.15, before_pt=sb, after_pt=sa)
            if not paragraph_is_list(p_el, style_reg, W_NS):
                _set_p_indent(p_el, first_line_cm=0.0, left_cm=0.0)
            _set_p_jc(p_el, align)

            if h_level == 1:
                if seen_major_in_section:
                    if spec.section_page_break:
                        if not pending_page_break and not starts_br:
                            _set_p_page_break_before(p_el, True)
                            stats["section_page_breaks"] += 1
                    else:
                        _set_p_page_break_before(p_el, False)
                seen_major_in_section = True
                if spec.h1_bottom_border:
                    _set_p_bottom_border(p_el, spec.colors.text, sz="6", space="4")
                else:
                    _remove_p_bottom_border(p_el)

            for r_el in p_el.findall(f".//{_w('r')}"):
                _set_run_font(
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

        # Caption (gắn style Caption và xóa nghiêng trực tiếp trên run để TableofFigures luôn đứng)
        if is_caption_text(text) and not in_cover_sec:
            cap_sid = style_reg.style_id_for_canonical("caption", "paragraph") or "Caption"
            pPr = _get_or_add_first(p_el, "pPr")
            ps = ET.Element(_w("pStyle"))
            ps.set(_w("val"), cap_sid)
            _set_child_ordered(pPr, ps, "pStyle", PPR_ORDER)
            _set_p_jc(p_el, "center")
            _set_p_indent(p_el, first_line_cm=0.0, left_cm=0.0)
            if is_table_caption_text(text):
                _set_p_spacing(p_el, line_mult=1.15, before_pt=6.0, after_pt=3.0)
                _set_p_keep_next(p_el, True)
            else:
                _set_p_spacing(p_el, line_mult=1.15, before_pt=3.0, after_pt=8.0)
            for r_el in p_el.findall(f".//{_w('r')}"):
                _set_run_font(
                    r_el,
                    spec.font_body,
                    size_pt=spec.caption_size_pt,
                    color_hex=spec.colors.text,
                )
                rPr_c = r_el.find(_w("rPr"))
                if rPr_c is not None:
                    _remove_children(rPr_c, "i")
                    _remove_children(rPr_c, "iCs")
            stats["captions_formatted"] += 1
            pending_page_break = ends_br
            continue

        # Major unnumbered headings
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
                        _set_p_page_break_before(p_el, True)
                        stats["section_page_breaks"] += 1
                else:
                    _set_p_page_break_before(p_el, False)
            seen_major_in_section = True
            _set_p_keep_next(p_el, True)
            _set_p_indent(p_el, first_line_cm=0.0, left_cm=0.0)
            _set_p_jc(p_el, spec.h1_align)
            _set_p_spacing(p_el, line_mult=1.15, before_pt=spec.h1_space_before_pt, after_pt=spec.h1_space_after_pt)
            for r_el in p_el.findall(f".//{_w('r')}"):
                _set_run_font(
                    r_el,
                    spec.font_heading,
                    size_pt=spec.h1_size_pt,
                    bold=spec.h1_bold,
                    italic=False,
                    color_hex=spec.colors.text,
                    all_caps=spec.h1_uppercase,
                )
            _neutralize_colors(p_el, border_hex=spec.colors.border, fill_hex=spec.colors.surface)
            stats["paragraphs_formatted"] += 1
            pending_page_break = ends_br
            continue

        # Prose / Code / List / Cover
        if not is_centered_or_right and not in_cover_sec and not is_title_style:
            if paragraph_is_all_mono(p_el, W_NS):
                _set_p_jc(p_el, "left")
                _set_p_indent(p_el, first_line_cm=0.0)
            else:
                target_jc = (
                    "left"
                    if (is_list_p and _paragraph_has_soft_break(p_el))
                    else ("both" if spec.body_align == "justify" else "left")
                )
                _set_p_jc(p_el, target_jc)
                if not is_list_p and paragraph_left_indent_dxa(p_el, W_NS) == 0:
                    if is_non_indented_list_like(text):
                        _set_p_indent(p_el, first_line_cm=0.0)
                    else:
                        _set_p_indent(p_el, first_line_cm=spec.first_line_indent_cm)

        if not in_cover_sec and not is_title_style:
            _set_p_spacing(p_el, line_mult=spec.line_spacing, after_pt=spec.space_after_pt)

        for r_el in p_el.findall(f".//{_w('r')}"):
            if is_mono_run_el(r_el, W_NS):
                _set_run_font(
                    r_el,
                    spec.font_mono,
                    size_pt=max(9.0, spec.body_size_pt - 2.0),
                    color_hex=spec.colors.text,
                )
            elif is_title_style or in_cover_sec or (is_centered_or_right and (run_size_pt_el(r_el, W_NS) or 0.0) >= 14.0):
                mono_hex = spec.colors.text if not is_grayscale_hex(run_color_hex_el(r_el, W_NS)) else None
                _set_run_font(r_el, spec.font_heading, color_hex=mono_hex)
            else:
                _set_run_font(
                    r_el,
                    spec.font_body,
                    size_pt=spec.body_size_pt,
                    color_hex=spec.colors.text,
                )
        if is_title_style:
            _remove_p_bottom_border(p_el)
        _neutralize_colors(p_el, border_hex=spec.colors.border, fill_hex=spec.colors.surface)
        stats["paragraphs_formatted"] += 1
        pending_page_break = ends_br

    # Stage 5: Tables Pass
    for tbl_el in body.findall(_w("tbl")):
        sec_idx = tbl_sec_map.get(tbl_el, max(0, len(sec_printable_widths) - 1))
        sec_printable = sec_printable_widths[sec_idx] if sec_idx < len(sec_printable_widths) else default_printable

        if is_borderless_layout_table_el(tbl_el, style_reg, W_NS) or is_single_box_table_el(tbl_el, W_NS):
            orig_w = extract_existing_col_widths_cm_el(tbl_el, W_NS)
            if orig_w and sum(orig_w) > sec_printable:
                scale = sec_printable / sum(orig_w)
                _set_table_fixed_widths(tbl_el, [round(w * scale, 2) for w in orig_w])
            for r_el in tbl_el.findall(f".//{_w('r')}"):
                if is_mono_run_el(r_el, W_NS):
                    _set_run_font(
                        r_el,
                        spec.font_mono,
                        size_pt=max(9.0, spec.body_size_pt - 2.0),
                        color_hex=spec.colors.text,
                    )
                else:
                    mono_hex = spec.colors.text if not is_grayscale_hex(run_color_hex_el(r_el, W_NS)) else None
                    _set_run_font(r_el, spec.font_body, color_hex=mono_hex)
            _neutralize_colors(tbl_el, border_hex=spec.colors.border, fill_hex=spec.colors.surface)
            stats["layout_tables_preserved"] += 1
            continue

        col_widths = resolve_data_table_col_widths(tbl_el, sec_printable, W_NS)
        _set_table_fixed_widths(tbl_el, col_widths)
        _set_table_borders(tbl_el, color_hex=spec.colors.border, sz=spec.table_border_sz)

        for r_idx, tr_el in enumerate(tbl_el.findall(_w("tr"))):
            is_hdr = r_idx == 0
            trPr = _get_or_add_first(tr_el, "trPr")
            _remove_children(trPr, "tblHeader")
            if is_hdr:
                ET.SubElement(trPr, _w("tblHeader"))
            _remove_children(trPr, "cantSplit")
            ET.SubElement(trPr, _w("cantSplit"))

            for c_idx, tc_el in enumerate(tr_el.findall(_w("tc"))):
                tcPr = _get_or_add_first(tc_el, "tcPr")
                _remove_children(tcPr, "tcBorders")

                va = ET.Element(_w("vAlign"))
                va.set(_w("val"), "center")
                _set_child_ordered(tcPr, va, "vAlign", TCPR_ORDER)

                tcMar = ET.Element(_w("tcMar"))
                for side, val in (("top", "90"), ("bottom", "90"), ("left", "120"), ("right", "120")):
                    m = ET.SubElement(tcMar, _w(side))
                    m.set(_w("w"), val)
                    m.set(_w("type"), "dxa")
                _set_child_ordered(tcPr, tcMar, "tcMar", TCPR_ORDER)

                shd = ET.Element(_w("shd"))
                shd.set(_w("val"), "clear")
                shd.set(_w("color"), "auto")
                shd.set(_w("fill"), (spec.colors.surface if is_hdr else spec.colors.background).lstrip("#"))
                _set_child_ordered(tcPr, shd, "shd", TCPR_ORDER)

                cell_txt = " ".join(extract_paragraph_text(p, W_NS).strip() for p in tc_el.findall(_w("p"))).strip()
                short_idx = is_short_index_cell(c_idx, cell_txt)
                numeric = is_numeric_cell(c_idx, cell_txt, is_hdr)

                for cp_el in tc_el.findall(_w("p")):
                    if paragraph_has_drawing(cp_el, W_NS):
                        stats["images_resized"] += _clamp_images(cp_el, sec_printable * 0.9)
                    _set_p_spacing(cp_el, line_mult=1.15, before_pt=1.0, after_pt=1.0)
                    if not paragraph_has_numbering(cp_el, W_NS):
                        _set_p_indent(cp_el, first_line_cm=0.0)

                    if is_hdr or short_idx:
                        _set_p_jc(cp_el, "center")
                    elif numeric:
                        _set_p_jc(cp_el, "right")
                    else:
                        cur_jc = paragraph_direct_jc(cp_el, W_NS)
                        if cur_jc not in ("center", "right"):
                            _set_p_jc(cp_el, "both" if spec.table_text_align == "justify" else "left")

                    for r_el in cp_el.findall(f".//{_w('r')}"):
                        if is_mono_run_el(r_el, W_NS):
                            _set_run_font(
                                r_el,
                                spec.font_mono,
                                size_pt=max(8.5, spec.table_font_size_pt - 1.0),
                                color_hex=spec.colors.text,
                            )
                        else:
                            _set_run_font(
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
        if ch.tag != _w("p") or b_idx == 0 or body_children[b_idx - 1].tag != _w("tbl"):
            continue
        if (
            extract_paragraph_text(ch, W_NS).strip()
            or paragraph_has_drawing(ch, W_NS)
            or paragraph_has_field(ch, W_NS)
        ):
            continue
        pPr_ch = ch.find(_w("pPr"))
        ends_section = pPr_ch is not None and pPr_ch.find(_w("sectPr")) is not None
        is_last_block = all(nxt.tag == _w("sectPr") for nxt in body_children[b_idx + 1:])
        if ends_section or is_last_block:
            _collapse_empty_p(ch)

    non_sect_children = [ch for ch in list(body) if ch.tag != _w("sectPr")]
    if non_sect_children and non_sect_children[-1].tag == _w("tbl"):
        tail_p = ET.Element(_w("p"))
        _collapse_empty_p(tail_p)
        insert_idx = list(body).index(non_sect_children[-1]) + 1
        body.insert(insert_idx, tail_p)

    # Stage 6: Header, Footer & Page Numbering
    eff_header_mode = (header_mode or "auto").strip().lower()
    eff_header_left = (header_left or "")[:60]
    eff_header_right = header_right or ""
    eff_footer_left = footer_left or ""

    rels_bytes = entries.get("word/_rels/document.xml.rels")
    rels_root = (
        ET.fromstring(rels_bytes)
        if rels_bytes
        else ET.Element(_qn(REL_NS, "Relationships"))
    )
    ct_bytes = entries.get("[Content_Types].xml")
    ct_root = (
        ET.fromstring(ct_bytes)
        if ct_bytes
        else ET.Element(_qn(CT_NS, "Types"))
    )
    hf_paths = _resolve_sections_hf_paths(sections_els, _parse_rels_map(entries))
    even_and_odd = _settings_has_even_and_odd_headers(entries)

    if eff_header_mode == "keep":
        if spec.page_number_explicit or force_page_numbers:
            stats["warnings"].append(
                "Đang dùng --header-mode keep (--keep-hf): giữ nguyên Header/Footer gốc và bỏ qua cấu hình đánh số trang mới."
            )
        synced = set()
        for hp in hf_paths:
            for p_key in ("hdr_default", "hdr_first", "hdr_even", "ftr_default", "ftr_first", "ftr_even"):
                path = hp.get(p_key)
                if path and path not in synced:
                    _sync_hf_part_bytes(path, entries, spec)
                    synced.add(path)
    else:
        snapshots: List[SectionSnapshot] = []
        for idx, sec in enumerate(sections_els):
            h_st, _, _ = _inspect_hf_path(hf_paths[idx]["hdr_default"], entries)
            f_st, _, _ = _inspect_hf_path(hf_paths[idx]["ftr_default"], entries)
            diff_orig = _xml_on_off(sec.find(_w("titlePg")))
            fp_h_st = _inspect_hf_path(hf_paths[idx]["hdr_first"], entries)[0] if diff_orig else "empty"
            fp_f_st = _inspect_hf_path(hf_paths[idx]["ftr_first"], entries)[0] if diff_orig else "empty"
            ev_h_st = _inspect_hf_path(hf_paths[idx]["hdr_even"], entries)[0] if even_and_odd else "empty"
            ev_f_st = _inspect_hf_path(hf_paths[idx]["ftr_even"], entries)[0] if even_and_odd else "empty"
            pg_fmt, pg_start = get_sect_pg_num_type_el(sec, W_NS)
            snapshots.append(
                SectionSnapshot(
                    diff_first=diff_orig,
                    has_pg_borders=sec.find(_w("pgBorders")) is not None,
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
            ("header", "default", "hdr_default", "header_action"),
            ("footer", "default", "ftr_default", "footer_action"),
            ("header", "first", "hdr_first", "header_action"),
            ("footer", "first", "ftr_first", "footer_action"),
        ]
        if even_and_odd:
            hf_protect_specs.extend([
                ("header", "even", "hdr_even", "header_action"),
                ("footer", "even", "ftr_even", "footer_action"),
            ])
        for idx in range(len(sections_els) - 1, 0, -1):
            sec = sections_els[idx]
            plan = plans[idx]
            for kind, ref_type, path_key, action_key in hf_protect_specs:
                if _has_explicit_hf_ref(sec, kind, ref_type):
                    continue
                if ref_type == "first":
                    if not plan.different_first_page:
                        continue
                    cf = plan.clear_first_page_header if kind == "header" else plan.clear_first_page_footer
                    if cf:
                        continue
                elif getattr(plan, action_key) != "keep":
                    continue

                inherited_path = hf_paths[idx].get(path_key)
                if not inherited_path or inherited_path not in entries:
                    continue

                owner_idx: Optional[int] = None
                for prev_i in range(idx - 1, -1, -1):
                    if _has_explicit_hf_ref(sections_els[prev_i], kind, ref_type):
                        owner_idx = prev_i
                        break
                if owner_idx is None:
                    continue

                ancestors_mutate = False
                for j in range(owner_idx, idx):
                    p_j = plans[j]
                    if ref_type == "first":
                        cf_j = p_j.clear_first_page_header if kind == "header" else p_j.clear_first_page_footer
                        if cf_j or (not p_j.different_first_page and getattr(p_j, action_key) == "clear"):
                            ancestors_mutate = True
                            break
                    elif getattr(p_j, action_key) != "keep":
                        ancestors_mutate = True
                        break
                if ancestors_mutate:
                    new_path = _ensure_own_hf_part(sec, sections_els, kind, ref_type, entries, rels_root, ct_root)
                    entries[new_path] = entries[inherited_path]
                    src_rels = f"word/_rels/{os.path.basename(inherited_path)}.rels"
                    if src_rels in entries:
                        entries[f"word/_rels/{os.path.basename(new_path)}.rels"] = entries[src_rels]
                    hf_paths[idx][path_key] = new_path

        synced_parts = set()
        for idx, sec in enumerate(sections_els):
            plan = plans[idx]
            sec_printable = sec_printable_widths[idx] if idx < len(sec_printable_widths) else default_printable
            if plan.pg_num_fmt is not None or plan.pg_num_start is not None:
                _set_sect_pg_num_type(sec, fmt=plan.pg_num_fmt, start=plan.pg_num_start)

            if plan.header_action == "keep":
                hdr_keys = ("hdr_default", "hdr_first", "hdr_even") if even_and_odd else ("hdr_default", "hdr_first")
                for p_key in hdr_keys:
                    path = hf_paths[idx].get(p_key)
                    if path and path not in synced_parts:
                        _sync_hf_part_bytes(path, entries, spec)
                        synced_parts.add(path)
            if plan.footer_action == "keep":
                ftr_keys = ("ftr_default", "ftr_first", "ftr_even") if even_and_odd else ("ftr_default", "ftr_first")
                for p_key in ftr_keys:
                    path = hf_paths[idx].get(p_key)
                    if path and path not in synced_parts:
                        _sync_hf_part_bytes(path, entries, spec)
                        synced_parts.add(path)

            if plan.different_first_page:
                _set_child_ordered(sec, ET.Element(_w("titlePg")), "titlePg", SECTPR_ORDER)
                if plan.clear_first_page_header:
                    p_fp_h = _ensure_own_hf_part(sec, sections_els, "header", "first", entries, rels_root, ct_root)
                    entries[p_fp_h] = _serialize_xml(_make_empty_hf_root("header"))
                if plan.clear_first_page_footer:
                    p_fp_f = _ensure_own_hf_part(sec, sections_els, "footer", "first", entries, rels_root, ct_root)
                    entries[p_fp_f] = _serialize_xml(_make_empty_hf_root("footer"))
            else:
                _remove_children(sec, "titlePg")

            if plan.header_action == "clear":
                p_h = _ensure_own_hf_part(sec, sections_els, "header", "default", entries, rels_root, ct_root)
                entries[p_h] = _serialize_xml(_make_empty_hf_root("header"))
                if not plan.different_first_page and hf_paths[idx].get("hdr_first"):
                    p_fp_h = _ensure_own_hf_part(sec, sections_els, "header", "first", entries, rels_root, ct_root)
                    entries[p_fp_h] = _serialize_xml(_make_empty_hf_root("header"))
                if even_and_odd or hf_paths[idx].get("hdr_even"):
                    p_ev_h = _ensure_own_hf_part(sec, sections_els, "header", "even", entries, rels_root, ct_root)
                    entries[p_ev_h] = _serialize_xml(_make_empty_hf_root("header"))
            elif plan.header_action == "write":
                hdr_root = _make_empty_hf_root("header")
                hp_el = hdr_root.find(_w("p"))
                _set_p_spacing(hp_el, before_pt=0.0, after_pt=4.0)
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
                hdr_bytes = _serialize_xml(hdr_root)
                for ref_type in (("default", "even") if even_and_odd else ("default",)):
                    p_h = _ensure_own_hf_part(sec, sections_els, "header", ref_type, entries, rels_root, ct_root)
                    entries[p_h] = hdr_bytes

            if plan.footer_action == "clear":
                p_f = _ensure_own_hf_part(sec, sections_els, "footer", "default", entries, rels_root, ct_root)
                entries[p_f] = _serialize_xml(_make_empty_hf_root("footer"))
                if not plan.different_first_page and hf_paths[idx].get("ftr_first"):
                    p_fp_f = _ensure_own_hf_part(sec, sections_els, "footer", "first", entries, rels_root, ct_root)
                    entries[p_fp_f] = _serialize_xml(_make_empty_hf_root("footer"))
                if even_and_odd or hf_paths[idx].get("ftr_even"):
                    p_ev_f = _ensure_own_hf_part(sec, sections_els, "footer", "even", entries, rels_root, ct_root)
                    entries[p_ev_f] = _serialize_xml(_make_empty_hf_root("footer"))
            elif plan.footer_action == "write":
                ftr_root = _make_empty_hf_root("footer")
                fp_el = ftr_root.find(_w("p"))
                _set_p_spacing(fp_el, before_pt=4.0, after_pt=0.0)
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
                ftr_bytes = _serialize_xml(ftr_root)
                for ref_type in (("default", "even") if even_and_odd else ("default",)):
                    p_f = _ensure_own_hf_part(sec, sections_els, "footer", ref_type, entries, rels_root, ct_root)
                    entries[p_f] = ftr_bytes

    if created_styles:
        _register_doc_part_opc(
            rels_root,
            ct_root,
            part_path="word/styles.xml",
            target_rel="styles.xml",
            rel_type=STYLES_REL_TYPE,
            content_type=STYLES_CONTENT_TYPE,
        )
    if created_settings:
        _register_doc_part_opc(
            rels_root,
            ct_root,
            part_path="word/settings.xml",
            target_rel="settings.xml",
            rel_type=SETTINGS_REL_TYPE,
            content_type=SETTINGS_CONTENT_TYPE,
        )
    if rels_bytes is None and len(rels_root) > 0:
        _ensure_rels_default_ct(ct_root)

    entries["word/document.xml"] = _serialize_xml(doc_root, ns_ctx=doc_ns_ctx)
    entries["word/styles.xml"] = _serialize_xml(styles_root, ns_ctx=styles_ns_ctx)
    entries["word/_rels/document.xml.rels"] = _serialize_xml(rels_root, default_ns=REL_NS)
    entries["[Content_Types].xml"] = _serialize_xml(ct_root, default_ns=CT_NS)

    # Stage 7: Atomic Save + Unified Audit
    out_dir = os.path.dirname(os.path.abspath(output_path))
    os.makedirs(out_dir, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(prefix=".docx_fmt_", suffix=".tmp", dir=out_dir)
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for name, data in entries.items():
                zout.writestr(name, data)
        os.replace(tmp_path, output_path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass

    stats["audit"] = audit_docx(output_path)
    return stats
