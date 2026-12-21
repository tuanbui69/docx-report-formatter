"""
stdlib_fallback.py
==================
Động cơ dự phòng thuần Python (chỉ dùng zipfile + xml.etree.ElementTree),
không phụ thuộc thư viện bên thứ ba (python-docx / lxml).

Tự động được kích hoạt khi chạy trên sandbox (ví dụ Gemini Web / ChatGPT Web không có
sẵn python-docx và không có mạng để pip install). Hỗ trợ đầy đủ các thao tác định dạng lõi,
tạo Style thiếu (Heading 1–3, TOC, TableofFigures), chú thích SEQ, sang trang mục lớn
(<w:pageBreakBefore/>), tạo mới XML Header/Footer & quan hệ OOXML, đánh số trang đa section
(vn-footer, nd30, thesis, La Mã tiền nội dung) và kiểm tra cấu trúc (audit / inspect).
"""

import copy
import os
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET
from typing import Any, Dict, List, Optional, Sequence, Tuple

from report_presets import (
    ReportPreset,
    classify_hf_state,
    compute_cover_section_margins_cm,
    compute_section_page_plans,
    detect_single_section_cover,
    get_preset,
    inspect_hf_element_stats,
    is_cover_location_date,
    is_frontmatter_heading_text,
    is_grayscale_hex,
    is_major_unnumbered_heading,
    is_non_indented_list_like,
    paragraph_page_break_flags,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
XML_NS = "http://www.w3.org/XML/1998/namespace"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

HDR_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
FTR_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
HDR_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
FTR_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"

DEFAULT_NAMESPACES = {
    "w": W_NS,
    "r": R_NS,
    "wp": WP_NS,
    "a": A_NS,
    "pic": PIC_NS,
    "mc": MC_NS,
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "w16se": "http://schemas.microsoft.com/office/word/2015/wordml/symex",
    "w16cid": "http://schemas.microsoft.com/office/word/2016/wordml/cid",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wpi": "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
}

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
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof",
    "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
    "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd",
    "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath", "rPrChange",
]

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


def _qn(ns: str, local: str) -> str:
    return f"{{{ns}}}{local}"


def _w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def _wp(local: str) -> str:
    return f"{{{WP_NS}}}{local}"


def _a(local: str) -> str:
    return f"{{{A_NS}}}{local}"


def _cm_to_dxa(cm_val: float) -> int:
    return int(round(cm_val * 1440.0 / 2.54))


def _cm_to_emu(cm_val: float) -> int:
    return int(round(cm_val * 360000))


def _pt_to_half_pt(pt_val: float) -> int:
    return int(round(pt_val * 2))


def _pt_to_twips(pt_val: float) -> int:
    return int(round(pt_val * 20))


def _register_xml_namespaces(raw_bytes: bytes) -> None:
    for prefix, uri in DEFAULT_NAMESPACES.items():
        ET.register_namespace(prefix, uri)
    head = raw_bytes[:4096].decode("utf-8", errors="ignore")
    for prefix, uri in re.findall(r'xmlns:([A-Za-z0-9_.-]+)=["\']([^"\']+)["\']', head):
        if prefix and uri:
            ET.register_namespace(prefix, uri)


def _parse_xml_bytes(raw_bytes: bytes) -> ET.Element:
    _register_xml_namespaces(raw_bytes)
    return ET.fromstring(raw_bytes)


def _serialize_xml(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _get_or_add(parent: ET.Element, tag_qn: str, order_list: Optional[Sequence[str]] = None) -> ET.Element:
    el = parent.find(tag_qn)
    if el is not None:
        return el
    new_el = ET.Element(tag_qn)
    local = tag_qn.split("}", 1)[-1]
    if order_list and local in order_list:
        _insert_ordered(parent, new_el, local, order_list)
    else:
        parent.append(new_el)
    return new_el


def _insert_ordered(parent: ET.Element, new_el: ET.Element, local: str, order_list: Sequence[str]) -> None:
    if local not in order_list:
        parent.append(new_el)
        return
    target_idx = order_list.index(local)
    order_map = {_w(name): idx for idx, name in enumerate(order_list)}
    for idx, child in enumerate(list(parent)):
        if order_map.get(child.tag, len(order_list)) > target_idx:
            parent.insert(idx, new_el)
            return
    parent.append(new_el)


def _set_child_ordered(parent: ET.Element, new_el: ET.Element, local: str, order_list: Sequence[str]) -> None:
    target = _w(local)
    for existing in list(parent.findall(target)):
        parent.remove(existing)
    _insert_ordered(parent, new_el, local, order_list)


def _remove_children(parent: ET.Element, local: str) -> None:
    target = _w(local)
    for existing in list(parent.findall(target)):
        parent.remove(existing)


def _p_text(p_el: ET.Element) -> str:
    parts: List[str] = []
    for t_el in p_el.iter(_w("t")):
        if t_el.text:
            parts.append(t_el.text)
    return "".join(parts)


def _p_has_drawing(p_el: ET.Element) -> bool:
    return p_el.find(".//" + _w("drawing")) is not None or p_el.find(".//" + _w("pict")) is not None


def _p_has_field(p_el: ET.Element) -> bool:
    return p_el.find(".//" + _w("fldChar")) is not None or p_el.find(".//" + _w("fldSimple")) is not None


def _p_field_instrs(p_el: ET.Element) -> List[str]:
    instrs: List[str] = []
    for instr in p_el.findall(".//" + _w("instrText")):
        if instr.text:
            instrs.append(instr.text)
    for fld in p_el.findall(".//" + _w("fldSimple")):
        raw = fld.get(_w("instr"))
        if raw:
            instrs.append(raw)
    return instrs


def _p_has_hyperlink(p_el: ET.Element) -> bool:
    return p_el.find(_w("hyperlink")) is not None


def _p_has_num_pr(p_el: ET.Element) -> bool:
    pPr = p_el.find(_w("pPr"))
    return pPr is not None and pPr.find(_w("numPr")) is not None


def _get_p_style_id(p_el: ET.Element) -> str:
    pPr = p_el.find(_w("pPr"))
    if pPr is None:
        return ""
    pStyle = pPr.find(_w("pStyle"))
    if pStyle is None:
        return ""
    return (pStyle.get(_w("val")) or "").strip()


def _set_p_style_id(p_el: ET.Element, style_id: str) -> None:
    pPr = _get_or_add(p_el, _w("pPr"), PPR_ORDER)
    pStyle = ET.Element(_w("pStyle"))
    pStyle.set(_w("val"), style_id)
    _set_child_ordered(pPr, pStyle, "pStyle", PPR_ORDER)


def _get_p_jc(p_el: ET.Element) -> str:
    pPr = p_el.find(_w("pPr"))
    if pPr is None:
        return ""
    jc = pPr.find(_w("jc"))
    return (jc.get(_w("val")) or "").lower() if jc is not None else ""


def _set_p_jc(p_el: ET.Element, jc_val: str) -> None:
    pPr = _get_or_add(p_el, _w("pPr"), PPR_ORDER)
    jc = ET.Element(_w("jc"))
    jc.set(_w("val"), jc_val)
    _set_child_ordered(pPr, jc, "jc", PPR_ORDER)


def _is_mono_r(r_el: ET.Element) -> bool:
    rPr = r_el.find(_w("rPr"))
    if rPr is None:
        return False
    rFonts = rPr.find(_w("rFonts"))
    if rFonts is None:
        return False
    for attr in ("ascii", "hAnsi"):
        val = (rFonts.get(_w(attr)) or "").strip().lower()
        if val in MONOSPACE_FONTS:
            return True
    return False


def _run_size_pt(r_el: ET.Element) -> Optional[float]:
    rPr = r_el.find(_w("rPr"))
    if rPr is None:
        return None
    sz = rPr.find(_w("sz"))
    if sz is None:
        return None
    try:
        return int(sz.get(_w("val"), "0")) / 2.0
    except ValueError:
        return None


def _run_is_bold(r_el: ET.Element) -> bool:
    rPr = r_el.find(_w("rPr"))
    if rPr is None:
        return False
    b = rPr.find(_w("b"))
    if b is None:
        return False
    val = (b.get(_w("val")) or "1").lower()
    return val not in ("0", "false", "off")


def _p_is_all_bold(p_el: ET.Element) -> bool:
    has_text = False
    for r_el in p_el.findall(_w("r")):
        txt = "".join(t.text or "" for t in r_el.findall(_w("t")))
        if txt.strip():
            has_text = True
            if not _run_is_bold(r_el):
                return False
    return has_text


def _set_rpr_font(
    rPr: ET.Element,
    font_name: str,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_hex: Optional[str] = None,
    all_caps: Optional[bool] = None,
) -> None:
    rFonts = ET.Element(_w("rFonts"))
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(_w(attr), font_name)
    _set_child_ordered(rPr, rFonts, "rFonts", RPR_ORDER)

    if size_pt is not None:
        hp = str(_pt_to_half_pt(size_pt))
        sz = ET.Element(_w("sz"))
        sz.set(_w("val"), hp)
        _set_child_ordered(rPr, sz, "sz", RPR_ORDER)
        szCs = ET.Element(_w("szCs"))
        szCs.set(_w("val"), hp)
        _set_child_ordered(rPr, szCs, "szCs", RPR_ORDER)

    if bold is not None:
        b = ET.Element(_w("b"))
        b.set(_w("val"), "1" if bold else "0")
        _set_child_ordered(rPr, b, "b", RPR_ORDER)

    if italic is not None:
        i_el = ET.Element(_w("i"))
        i_el.set(_w("val"), "1" if italic else "0")
        _set_child_ordered(rPr, i_el, "i", RPR_ORDER)

    if all_caps is not None:
        caps_el = ET.Element(_w("caps"))
        caps_el.set(_w("val"), "1" if all_caps else "0")
        _set_child_ordered(rPr, caps_el, "caps", RPR_ORDER)

    if color_hex is not None:
        c = ET.Element(_w("color"))
        c.set(_w("val"), color_hex.lstrip("#"))
        _set_child_ordered(rPr, c, "color", RPR_ORDER)


def _set_p_spacing(
    p_el: ET.Element,
    line_mult: Optional[float] = None,
    before_pt: Optional[float] = None,
    after_pt: Optional[float] = None,
) -> None:
    pPr = _get_or_add(p_el, _w("pPr"), PPR_ORDER)
    spacing = pPr.find(_w("spacing"))
    if spacing is None:
        spacing = ET.Element(_w("spacing"))
        _set_child_ordered(pPr, spacing, "spacing", PPR_ORDER)
    if line_mult is not None:
        spacing.set(_w("line"), str(int(round(line_mult * 240))))
        spacing.set(_w("lineRule"), "auto")
    if before_pt is not None:
        spacing.set(_w("before"), str(_pt_to_twips(before_pt)))
    if after_pt is not None:
        spacing.set(_w("after"), str(_pt_to_twips(after_pt)))


def _set_p_first_line_indent(p_el: ET.Element, cm_val: float) -> None:
    pPr = _get_or_add(p_el, _w("pPr"), PPR_ORDER)
    ind = pPr.find(_w("ind"))
    if ind is None:
        ind = ET.Element(_w("ind"))
        _set_child_ordered(pPr, ind, "ind", PPR_ORDER)
    ind.set(_w("firstLine"), str(_cm_to_dxa(cm_val)))


def _set_p_keep_next(p_el: ET.Element, enabled: bool = True) -> None:
    pPr = _get_or_add(p_el, _w("pPr"), PPR_ORDER)
    if enabled:
        _set_child_ordered(pPr, ET.Element(_w("keepNext")), "keepNext", PPR_ORDER)
    else:
        _remove_children(pPr, "keepNext")


def _set_p_page_break_before(p_el: ET.Element, enabled: bool = True) -> None:
    if enabled:
        pPr = _get_or_add(p_el, _w("pPr"), PPR_ORDER)
        _set_child_ordered(pPr, ET.Element(_w("pageBreakBefore")), "pageBreakBefore", PPR_ORDER)
    else:
        pPr = p_el.find(_w("pPr"))
        if pPr is not None:
            _remove_children(pPr, "pageBreakBefore")


def _r_color_hex(r_el: ET.Element) -> Optional[str]:
    rPr = r_el.find(_w("rPr"))
    if rPr is None:
        return None
    c = rPr.find(_w("color"))
    return c.get(_w("val")) if c is not None else None


def _neutralize_el_colors_to_mono(el: ET.Element, border_hex: str = "1F1F1F", fill_hex: str = "F7F7F7") -> None:
    for tag in ("pgBorders", "pBdr", "tblBorders", "tcBorders"):
        targets = [el] if el.tag == _w(tag) else el.findall(".//" + _w(tag))
        for bdr in targets:
            for child in list(bdr):
                col = child.get(_w("color"))
                if col and not is_grayscale_hex(col):
                    child.set(_w("color"), border_hex.lstrip("#"))
                for attr in ("themeColor", "themeShade", "themeTint"):
                    qn_attr = _w(attr)
                    if qn_attr in child.attrib:
                        del child.attrib[qn_attr]

    for shd in el.findall(".//" + _w("shd")):
        fill = shd.get(_w("fill"))
        if fill and not is_grayscale_hex(fill):
            shd.set(_w("fill"), fill_hex.lstrip("#"))
        for attr in ("themeFill", "themeFillShade", "themeFillTint"):
            qn_attr = _w(attr)
            if qn_attr in shd.attrib:
                del shd.attrib[qn_attr]


def _set_p_bottom_border(p_el: ET.Element, color_hex: str, sz: str = "6", space: str = "4") -> None:
    pPr = _get_or_add(p_el, _w("pPr"), PPR_ORDER)
    pBdr = ET.Element(_w("pBdr"))
    bot = ET.SubElement(pBdr, _w("bottom"))
    bot.set(_w("val"), "single")
    bot.set(_w("sz"), sz)
    bot.set(_w("space"), space)
    bot.set(_w("color"), color_hex.lstrip("#"))
    _set_child_ordered(pPr, pBdr, "pBdr", PPR_ORDER)


def _extract_pg_border_info(sectPr: ET.Element) -> Tuple[str, Dict[str, Optional[float]]]:
    pg_borders = sectPr.find(_w("pgBorders"))
    if pg_borders is None:
        return ("text", {})
    offset_from = (pg_borders.get(_w("offsetFrom")) or "text").strip().lower()
    spaces: Dict[str, Optional[float]] = {}
    for side in ("top", "bottom", "left", "right"):
        side_el = pg_borders.find(_w(side))
        if side_el is not None and (side_el.get(_w("val")) or "").lower() not in ("", "none", "nil"):
            sp_raw = side_el.get(_w("space"))
            try:
                spaces[side] = float(sp_raw) if sp_raw is not None else 0.0
            except ValueError:
                spaces[side] = 0.0
    return (offset_from, spaces)


def _set_p_bottom_frame(p_el: ET.Element, width_cm: float, h_anchor: str = "page") -> None:
    _set_p_jc(p_el, "center")
    _set_p_spacing(p_el, 1.0, 0.0, 0.0)
    _set_p_first_line_indent(p_el, 0.0)
    pPr = _get_or_add(p_el, _w("pPr"), PPR_ORDER)
    frame_el = ET.Element(_w("framePr"))
    frame_el.set(_w("w"), str(_cm_to_dxa(max(4.0, width_cm))))
    frame_el.set(_w("hRule"), "auto")
    frame_el.set(_w("vSpace"), "0")
    frame_el.set(_w("hSpace"), "0")
    frame_el.set(_w("wrap"), "around")
    frame_el.set(_w("hAnchor"), h_anchor)
    frame_el.set(_w("xAlign"), "center")
    frame_el.set(_w("vAnchor"), "margin")
    frame_el.set(_w("yAlign"), "bottom")
    _set_child_ordered(pPr, frame_el, "framePr", PPR_ORDER)


def _collapse_empty_p(p_el: ET.Element) -> None:
    _set_p_spacing(p_el, 1.0, 0.0, 0.0)
    pPr = _get_or_add(p_el, _w("pPr"), PPR_ORDER)
    rPr = ET.Element(_w("rPr"))
    sz = ET.SubElement(rPr, _w("sz"))
    sz.set(_w("val"), "2")
    szCs = ET.SubElement(rPr, _w("szCs"))
    szCs.set(_w("val"), "2")
    _set_child_ordered(pPr, rPr, "rPr", PPR_ORDER)


def _parse_rels_map(entries: Dict[str, bytes]) -> Dict[str, str]:
    """Ánh xạ rId -> đường dẫn file trong gói zip (vd 'word/footer1.xml')."""
    rels_bytes = entries.get("word/_rels/document.xml.rels")
    if not rels_bytes:
        return {}
    rels_root = ET.fromstring(rels_bytes)
    out: Dict[str, str] = {}
    for rel in rels_root:
        rid = rel.get("Id") or ""
        target = (rel.get("Target") or "").strip()
        if not rid or not target:
            continue
        norm = target.lstrip("/")
        if not norm.startswith("word/") and not norm.startswith(".."):
            norm = "word/" + norm
        out[rid] = norm
    return out


def _get_sect_pg_num_type(sectPr: ET.Element) -> Tuple[Optional[str], Optional[int]]:
    pg_nt = sectPr.find(_w("pgNumType"))
    if pg_nt is None:
        return None, None
    fmt = pg_nt.get(_w("fmt"))
    raw_start = pg_nt.get(_w("start"))
    start_val: Optional[int] = None
    if raw_start is not None:
        try:
            start_val = int(raw_start)
        except ValueError:
            start_val = None
    return fmt, start_val


def _set_sect_pg_num_type(sectPr: ET.Element, fmt: Optional[str] = None, start: Optional[int] = None) -> None:
    existing_fmt, existing_start = _get_sect_pg_num_type(sectPr)
    eff_fmt = fmt if fmt is not None else existing_fmt
    eff_start = start if start is not None else existing_start
    if eff_fmt is None and eff_start is None:
        _remove_children(sectPr, "pgNumType")
        return
    pg_el = ET.Element(_w("pgNumType"))
    if eff_fmt:
        pg_el.set(_w("fmt"), eff_fmt)
    if eff_start is not None:
        pg_el.set(_w("start"), str(eff_start))
    _set_child_ordered(sectPr, pg_el, "pgNumType", SECTPR_ORDER)


def _resolve_sections_hf_paths(
    sections: Sequence[ET.Element],
    rels_map: Dict[str, str],
) -> List[Dict[str, Optional[str]]]:
    """Giải quyết đường dẫn header/footer hiệu lực cho từng section (kể cả kế thừa link_to_previous)."""
    resolved: List[Dict[str, Optional[str]]] = []
    prev: Dict[str, Optional[str]] = {
        "hdr_default": None,
        "hdr_first": None,
        "ftr_default": None,
        "ftr_first": None,
    }
    for sec in sections:
        cur = dict(prev)
        for href in sec.findall(_w("headerReference")):
            rtype = (href.get(_w("type")) or "default").lower()
            rid = href.get(_qn(R_NS, "id")) or ""
            if rtype == "default" and rid in rels_map:
                cur["hdr_default"] = rels_map[rid]
            elif rtype == "first" and rid in rels_map:
                cur["hdr_first"] = rels_map[rid]
        for fref in sec.findall(_w("footerReference")):
            rtype = (fref.get(_w("type")) or "default").lower()
            rid = fref.get(_qn(R_NS, "id")) or ""
            if rtype == "default" and rid in rels_map:
                cur["ftr_default"] = rels_map[rid]
            elif rtype == "first" and rid in rels_map:
                cur["ftr_first"] = rels_map[rid]
        resolved.append(cur)
        prev = cur
    return resolved


def _inspect_hf_path_xml(part_path: Optional[str], entries: Dict[str, bytes]) -> Tuple[str, bool, str]:
    if not part_path or part_path not in entries:
        return "empty", False, ""
    root = _parse_xml_bytes(entries[part_path])
    return inspect_hf_element_stats(root, W_NS)


def _first_page_footer_has_text(sectPr: ET.Element, entries: Dict[str, bytes]) -> bool:
    rels_map = _parse_rels_map(entries)
    for fref in sectPr.findall(_w("footerReference")):
        if (fref.get(_w("type")) or "").lower() == "first":
            rid = fref.get(_qn(R_NS, "id")) or ""
            state, _, _ = _inspect_hf_path_xml(rels_map.get(rid), entries)
            return state != "empty"
    return False


def _set_sect_hf_ref(sectPr: ET.Element, kind: str, ref_type: str, rid: str) -> None:
    """Cập nhật <w:headerReference>/<w:footerReference> theo đúng w:type và thứ tự schema."""
    local = "headerReference" if kind == "header" else "footerReference"
    tag_qn = _w(local)
    for existing in list(sectPr.findall(tag_qn)):
        if (existing.get(_w("type")) or "default").lower() == ref_type:
            sectPr.remove(existing)
    ref_el = ET.Element(tag_qn)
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
    """Đảm bảo section có part XML Header/Footer riêng (không dùng chung với section khác)."""
    local = "headerReference" if kind == "header" else "footerReference"
    rel_type = HDR_REL_TYPE if kind == "header" else FTR_REL_TYPE
    content_type = HDR_CONTENT_TYPE if kind == "header" else FTR_CONTENT_TYPE
    prefix = "header" if kind == "header" else "footer"

    existing_rid = None
    for ref_el in sec.findall(_w(local)):
        if (ref_el.get(_w("type")) or "default").lower() == ref_type:
            existing_rid = ref_el.get(_qn(R_NS, "id"))
            break

    rels_by_id: Dict[str, str] = {}
    max_rid_num = 0
    for rel in list(rels_root):
        rid_str = rel.get("Id") or ""
        m = re.match(r"^rId(\d+)$", rid_str)
        if m:
            max_rid_num = max(max_rid_num, int(m.group(1)))
        tgt = (rel.get("Target") or "").lstrip("/")
        if tgt and not tgt.startswith("word/") and not tgt.startswith(".."):
            tgt = "word/" + tgt
        if rid_str and tgt:
            rels_by_id[rid_str] = tgt

    if existing_rid and existing_rid in rels_by_id:
        ref_count = sum(
            1
            for s in sections
            for r in s.findall(_w(local))
            if r.get(_qn(R_NS, "id")) == existing_rid
        )
        part_path = rels_by_id[existing_rid]
        if ref_count <= 1 and part_path in entries:
            return part_path

    # Cấp phát part XML & rId mới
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

    rel_el = ET.SubElement(rels_root, f"{{{REL_NS}}}Relationship")
    rel_el.set("Id", new_rid)
    rel_el.set("Type", rel_type)
    rel_el.set("Target", target_rel)

    ct_part_name = "/" + part_path
    has_override = any(
        (ov.get("PartName") or "") == ct_part_name
        for ov in ct_root.findall(f"{{{CT_NS}}}Override")
    )
    if not has_override:
        ov_el = ET.SubElement(ct_root, f"{{{CT_NS}}}Override")
        ov_el.set("PartName", ct_part_name)
        ov_el.set("ContentType", content_type)

    _set_sect_hf_ref(sec, kind, ref_type, new_rid)
    return part_path


def _make_empty_hf_root(kind: str) -> ET.Element:
    root = ET.Element(_w("hdr" if kind == "header" else "ftr"))
    ET.SubElement(root, _w("p"))
    return root


def _make_hf_text_run(
    text: str,
    font_name: str,
    size_pt: float,
    italic: bool,
    color_hex: str,
) -> ET.Element:
    r = ET.Element(_w("r"))
    rPr = ET.SubElement(r, _w("rPr"))
    _set_rpr_font(rPr, font_name, size_pt=size_pt, italic=italic, color_hex=color_hex)
    if text == "\t":
        ET.SubElement(r, _w("tab"))
    else:
        t = ET.SubElement(r, _w("t"))
        if text != text.strip():
            t.set(_qn(XML_NS, "space"), "preserve")
        t.text = text
    return r


def _append_hf_field(
    p_el: ET.Element,
    field_name: str,
    font_name: str,
    size_pt: float,
    italic: bool,
    color_hex: str,
    placeholder: str = "1",
) -> None:
    def _mk_r() -> ET.Element:
        r = ET.Element(_w("r"))
        rPr = ET.SubElement(r, _w("rPr"))
        _set_rpr_font(rPr, font_name, size_pt=size_pt, italic=italic, color_hex=color_hex)
        return r

    r_b = _mk_r()
    fc_b = ET.SubElement(r_b, _w("fldChar"))
    fc_b.set(_w("fldCharType"), "begin")
    p_el.append(r_b)

    r_i = _mk_r()
    instr = ET.SubElement(r_i, _w("instrText"))
    instr.set(_qn(XML_NS, "space"), "preserve")
    instr.text = f" {field_name} "
    p_el.append(r_i)

    r_s = _mk_r()
    fc_s = ET.SubElement(r_s, _w("fldChar"))
    fc_s.set(_w("fldCharType"), "separate")
    p_el.append(r_s)

    r_v = _mk_r()
    t_v = ET.SubElement(r_v, _w("t"))
    t_v.text = placeholder
    p_el.append(r_v)

    r_e = _mk_r()
    fc_e = ET.SubElement(r_e, _w("fldChar"))
    fc_e.set(_w("fldCharType"), "end")
    p_el.append(r_e)


def _reset_hf_tabs_stdlib(
    p_el: ET.Element,
    printable_cm: float,
    include_center: bool = False,
    include_right: bool = True,
) -> None:
    pPr = _get_or_add(p_el, _w("pPr"), PPR_ORDER)
    tabs = ET.Element(_w("tabs"))
    for pos in ("4680", "9360"):
        t_clr = ET.SubElement(tabs, _w("tab"))
        t_clr.set(_w("val"), "clear")
        t_clr.set(_w("pos"), pos)
    if include_center:
        t_ctr = ET.SubElement(tabs, _w("tab"))
        t_ctr.set(_w("val"), "center")
        t_ctr.set(_w("pos"), str(_cm_to_dxa(printable_cm / 2.0)))
    if include_right:
        t_rgt = ET.SubElement(tabs, _w("tab"))
        t_rgt.set(_w("val"), "right")
        t_rgt.set(_w("pos"), str(_cm_to_dxa(printable_cm)))
    _set_child_ordered(pPr, tabs, "tabs", PPR_ORDER)


def _append_page_number_runs_stdlib(
    p_el: ET.Element,
    preset: ReportPreset,
    use_section_pages: bool = False,
    show_total_pages: bool = True,
) -> None:
    sz = preset.page_number_size_pt
    it = preset.page_number_italic
    col = preset.resolved_page_number_color()
    fmt = preset.page_number_format
    label = preset.page_number_label
    total_field = "SECTIONPAGES" if use_section_pages else "NUMPAGES"

    def _add_t(val: str) -> None:
        p_el.append(_make_hf_text_run(val, preset.font_body, sz, it, col))

    def _add_f(name: str) -> None:
        _append_hf_field(p_el, name, preset.font_body, sz, it, col)

    if fmt == "number":
        _add_f("PAGE")
    elif fmt == "dash":
        _add_t("- ")
        _add_f("PAGE")
        _add_t(" -")
    elif fmt == "page":
        if label:
            _add_t(f"{label} ")
        _add_f("PAGE")
    elif fmt == "x-of-y":
        _add_f("PAGE")
        if show_total_pages:
            _add_t(" / ")
            _add_f(total_field)
    else:  # "page-of-total"
        if label:
            _add_t(f"{label} ")
        _add_f("PAGE")
        if show_total_pages:
            _add_t(" / ")
            _add_f(total_field)


def _populate_hf_root_stdlib(
    kind: str,
    left_text: str,
    right_text: str,
    pn_slot: Optional[str],
    preset: ReportPreset,
    printable_cm: float,
    use_section_pages: bool,
    show_total_pages: bool,
) -> ET.Element:
    root = _make_empty_hf_root(kind)
    p_el = root.find(_w("p"))
    is_header = kind == "header"
    if is_header:
        _set_p_spacing(p_el, before_pt=0.0, after_pt=4.0)
    else:
        _set_p_spacing(p_el, before_pt=4.0, after_pt=0.0)

    has_left_txt = bool(left_text)
    has_right_txt = bool(right_text)
    if not has_left_txt and not has_right_txt and pn_slot is None:
        return root

    color_muted = preset.colors.muted

    def _add_lbl(val: str) -> None:
        p_el.append(_make_hf_text_run(val, preset.font_body, preset.hf_size_pt, True, color_muted))

    if not has_left_txt and not has_right_txt and pn_slot is not None:
        _reset_hf_tabs_stdlib(p_el, printable_cm, include_center=False, include_right=False)
        _set_p_jc(p_el, pn_slot)
        _append_page_number_runs_stdlib(
            p_el,
            preset,
            use_section_pages=use_section_pages,
            show_total_pages=show_total_pages,
        )
    else:
        has_center_slot = pn_slot == "center"
        has_right_slot = has_right_txt or pn_slot == "right"
        _reset_hf_tabs_stdlib(
            p_el,
            printable_cm,
            include_center=has_center_slot,
            include_right=has_right_slot,
        )
        _set_p_jc(p_el, "left")

        if has_left_txt:
            _add_lbl(left_text)
        if pn_slot == "left":
            if has_left_txt:
                _add_lbl(" · ")
            _append_page_number_runs_stdlib(
                p_el,
                preset,
                use_section_pages=use_section_pages,
                show_total_pages=show_total_pages,
            )

        if has_center_slot:
            _add_lbl("\t")
            _append_page_number_runs_stdlib(
                p_el,
                preset,
                use_section_pages=use_section_pages,
                show_total_pages=show_total_pages,
            )

        if has_right_slot:
            _add_lbl("\t")
            if has_right_txt:
                _add_lbl(right_text)
            if pn_slot == "right":
                if has_right_txt:
                    _add_lbl(" · ")
                _append_page_number_runs_stdlib(
                    p_el,
                    preset,
                    use_section_pages=use_section_pages,
                    show_total_pages=show_total_pages,
                )

    if is_header and (has_left_txt or has_right_txt):
        _set_p_bottom_border(p_el, preset.colors.border, sz="4", space="3")
    return root


def _sync_hf_part_fonts_stdlib(part_path: Optional[str], entries: Dict[str, bytes], preset: ReportPreset) -> None:
    if not part_path or part_path not in entries:
        return
    hf_root = _parse_xml_bytes(entries[part_path])
    for r in hf_root.findall(".//" + _w("r")):
        mono_hex = (
            preset.colors.muted
            if (preset.monochrome and not is_grayscale_hex(_r_color_hex(r)))
            else None
        )
        _set_rpr_font(_get_or_add(r, _w("rPr")), preset.font_body, color_hex=mono_hex)
    if preset.monochrome:
        _neutralize_el_colors_to_mono(hf_root, border_hex=preset.colors.border, fill_hex=preset.colors.code_bg)
    entries[part_path] = _serialize_xml(hf_root)


def _build_style_map(styles_root: Optional[ET.Element]) -> Dict[str, str]:
    """Ánh xạ styleId -> normalized style name (ví dụ 'Heading1' -> 'heading 1')."""
    mapping: Dict[str, str] = {}
    if styles_root is None:
        return mapping
    for st in styles_root.findall(_w("style")):
        sid = (st.get(_w("styleId")) or "").strip()
        name_el = st.find(_w("name"))
        sname = (name_el.get(_w("val")) if name_el is not None else sid) or ""
        if sid:
            mapping[sid] = sname.strip().lower()
    return mapping


def _find_style_id_for_role(style_map: Dict[str, str], role_name: str) -> Optional[str]:
    target = role_name.lower()
    compact = target.replace(" ", "")
    for sid, sname in style_map.items():
        if sname == target or sid.lower() == compact:
            return sid
    return None


def _collect_sections_and_element_map(
    body: ET.Element,
) -> Tuple[List[ET.Element], Dict[ET.Element, int], Dict[ET.Element, int]]:
    """Thu thập tất cả w:sectPr theo đúng thứ tự và ánh xạ từng w:p / w:tbl về section."""
    sections: List[ET.Element] = []
    elem_sec_map: Dict[ET.Element, int] = {}
    cur_idx = 0
    for child in list(body):
        if child.tag == _w("sectPr"):
            sections.append(child)
            continue
        elem_sec_map[child] = cur_idx
        if child.tag == _w("p"):
            pPr = child.find(_w("pPr"))
            sectPr = pPr.find(_w("sectPr")) if pPr is not None else None
            if sectPr is not None:
                sections.append(sectPr)
                cur_idx += 1
    return sections, elem_sec_map, elem_sec_map


def _sect_is_landscape(sectPr: ET.Element) -> bool:
    pgSz = sectPr.find(_w("pgSz"))
    if pgSz is None:
        return False
    if (pgSz.get(_w("orient")) or "").lower() == "landscape":
        return True
    try:
        w_val = int(pgSz.get(_w("w"), "0"))
        h_val = int(pgSz.get(_w("h"), "0"))
        return w_val > h_val > 0
    except ValueError:
        return False


def _configure_sect_page_setup(sectPr: ET.Element, preset: ReportPreset) -> float:
    is_land = _sect_is_landscape(sectPr)
    pw_cm = preset.page_height_cm if is_land else preset.page_width_cm
    ph_cm = preset.page_width_cm if is_land else preset.page_height_cm

    pgSz = ET.Element(_w("pgSz"))
    pgSz.set(_w("w"), str(_cm_to_dxa(pw_cm)))
    pgSz.set(_w("h"), str(_cm_to_dxa(ph_cm)))
    if is_land:
        pgSz.set(_w("orient"), "landscape")
    _set_child_ordered(sectPr, pgSz, "pgSz", SECTPR_ORDER)

    pgMar = ET.Element(_w("pgMar"))
    pgMar.set(_w("top"), str(_cm_to_dxa(preset.margin_top_cm)))
    pgMar.set(_w("bottom"), str(_cm_to_dxa(preset.margin_bottom_cm)))
    pgMar.set(_w("left"), str(_cm_to_dxa(preset.margin_left_cm)))
    pgMar.set(_w("right"), str(_cm_to_dxa(preset.margin_right_cm)))
    pgMar.set(_w("header"), str(_cm_to_dxa(preset.header_distance_cm)))
    pgMar.set(_w("footer"), str(_cm_to_dxa(preset.footer_distance_cm)))
    pgMar.set(_w("gutter"), "0")
    _set_child_ordered(sectPr, pgMar, "pgMar", SECTPR_ORDER)
    return preset.printable_width_for_section(is_landscape=is_land)


def _doc_toc_flags(doc_root: ET.Element) -> Tuple[bool, bool]:
    instrs: List[str] = []
    for instr in doc_root.findall(".//" + _w("instrText")):
        if instr.text:
            instrs.append(instr.text.upper())
    for fld in doc_root.findall(".//" + _w("fldSimple")):
        raw = fld.get(_w("instr"))
        if raw:
            instrs.append(raw.upper())
    has_toc = any("TOC" in ins for ins in instrs)
    has_tof = any("TOC" in ins and "\\C" in ins for ins in instrs)
    return has_toc, has_tof


def _doc_has_toc_field(doc_root: ET.Element) -> bool:
    return _doc_toc_flags(doc_root)[0]


def _update_styles_xml(
    styles_root: ET.Element,
    preset: ReportPreset,
    has_toc_field: bool = False,
    has_tof_field: bool = False,
) -> Dict[str, str]:
    style_map = _build_style_map(styles_root)

    def _ensure_style(style_id_default: str, style_name: str, outline_lvl: Optional[int] = None) -> ET.Element:
        existing_sid = _find_style_id_for_role(style_map, style_name)
        if existing_sid:
            for st in styles_root.findall(_w("style")):
                if st.get(_w("styleId")) == existing_sid:
                    return st
        st = ET.Element(_w("style"))
        st.set(_w("type"), "paragraph")
        st.set(_w("styleId"), style_id_default)
        name_el = ET.SubElement(st, _w("name"))
        name_el.set(_w("val"), style_name)
        ET.SubElement(st, _w("qFormat"))
        if outline_lvl is not None:
            pPr = ET.SubElement(st, _w("pPr"))
            ol = ET.SubElement(pPr, _w("outlineLvl"))
            ol.set(_w("val"), str(outline_lvl))
        styles_root.append(st)
        style_map[style_id_default] = style_name.lower()
        return st

    # Normal
    normal_st = _ensure_style("Normal", "Normal")
    n_pPr = _get_or_add(normal_st, _w("pPr"), PPR_ORDER)
    _set_p_spacing(normal_st, preset.line_spacing, preset.space_before_pt, preset.space_after_pt)
    jc = ET.Element(_w("jc"))
    jc.set(_w("val"), "both" if preset.body_align == "justify" else "left")
    _set_child_ordered(n_pPr, jc, "jc", PPR_ORDER)
    n_rPr = _get_or_add(normal_st, _w("rPr"))
    _set_rpr_font(n_rPr, preset.font_body, preset.body_size_pt, bold=False, italic=False, color_hex=preset.colors.text)

    # Headings
    h_specs = [
        ("Heading1", "Heading 1", 0, preset.h1_size_pt, preset.h1_bold, False, preset.colors.primary, preset.h1_space_before_pt, preset.h1_space_after_pt),
        ("Heading2", "Heading 2", 1, preset.h2_size_pt, preset.h2_bold, False, preset.colors.secondary, preset.h2_space_before_pt, preset.h2_space_after_pt),
        ("Heading3", "Heading 3", 2, preset.h3_size_pt, preset.h3_bold, preset.h3_italic, preset.colors.tertiary, preset.h3_space_before_pt, preset.h3_space_after_pt),
    ]
    resolved_ids: Dict[str, str] = {"Normal": _find_style_id_for_role(style_map, "Normal") or "Normal"}
    for sid_def, sname, ol_lvl, sz_pt, b_val, i_val, col_hex, sp_b, sp_a in h_specs:
        st = _ensure_style(sid_def, sname, outline_lvl=ol_lvl)
        resolved_ids[sname] = st.get(_w("styleId")) or sid_def
        pPr = _get_or_add(st, _w("pPr"), PPR_ORDER)
        _set_child_ordered(pPr, ET.Element(_w("keepNext")), "keepNext", PPR_ORDER)
        ol_el = ET.Element(_w("outlineLvl"))
        ol_el.set(_w("val"), str(ol_lvl))
        _set_child_ordered(pPr, ol_el, "outlineLvl", PPR_ORDER)
        _set_p_spacing(st, 1.15, sp_b, sp_a)
        if ol_lvl == 0:
            _remove_children(pPr, "pageBreakBefore")
        rPr = _get_or_add(st, _w("rPr"))
        _set_rpr_font(
            rPr,
            preset.font_heading,
            sz_pt,
            bold=b_val,
            italic=i_val,
            color_hex=col_hex,
            all_caps=preset.h1_uppercase if ol_lvl == 0 else None,
        )

    if has_toc_field:
        toc_specs = [
            ("TOC1", "toc 1", preset.h1_uppercase),
            ("TOC2", "toc 2", None),
            ("TOC3", "toc 3", None),
        ]
        for toc_id_def, toc_name, toc_caps in toc_specs:
            toc_st = _ensure_style(toc_id_def, toc_name)
            _set_rpr_font(
                _get_or_add(toc_st, _w("rPr")),
                preset.font_body,
                preset.body_size_pt,
                color_hex=preset.colors.text,
                all_caps=toc_caps,
            )

    if has_tof_field:
        tof_st = _ensure_style("TableofFigures", "table of figures")
        _set_p_spacing(tof_st, preset.line_spacing, 0.0, preset.space_after_pt)
        _set_p_first_line_indent(tof_st, 0.0)
        _set_rpr_font(
            _get_or_add(tof_st, _w("rPr")),
            preset.font_body,
            preset.body_size_pt,
            color_hex=preset.colors.text,
        )

    if preset.monochrome:
        for st in styles_root.findall(_w("style")):
            sid = (st.get(_w("styleId")) or "").strip()
            sname = style_map.get(sid, sid.lower())
            if sname in ("title", "subtitle", "tiêu đề", "phụ đề"):
                _set_rpr_font(_get_or_add(st, _w("rPr")), preset.font_heading, color_hex=preset.colors.primary)
                if sname in ("title", "tiêu đề"):
                    st_pPr = st.find(_w("pPr"))
                    if st_pPr is not None:
                        _remove_children(st_pPr, "pBdr")

    return resolved_ids


def _detect_heading_level(p_el: ET.Element, style_map: Dict[str, str]) -> Optional[int]:
    sid = _get_p_style_id(p_el)
    sname = style_map.get(sid, sid.lower())
    if sname in ("heading 1", "tiêu đề 1") or sid.lower() == "heading1":
        return 1
    if sname in ("heading 2", "tiêu đề 2") or sid.lower() == "heading2":
        return 2
    if sname in ("heading 3", "tiêu đề 3") or sid.lower() == "heading3":
        return 3
    if sname in ("title", "subtitle"):
        return None

    text = _p_text(p_el).strip()
    if not text or len(text) > 140 or "\n" in text:
        return None
    if _p_has_drawing(p_el) or _p_has_field(p_el) or _p_has_num_pr(p_el):
        return None
    if "list" in sname or "bullet" in sname:
        return None
    if EXCLUDE_HEADING_RE.match(text):
        return None
    if text.endswith((":", ";", ",")):
        return None
    if text[0] in ("•", "-", "*", "–", "+"):
        return None

    is_bold = _p_is_all_bold(p_el)
    if H3_TEXT_RE.match(text) and is_bold:
        return 3
    if H2_TEXT_RE.match(text) and is_bold:
        return 2
    if H1_TEXT_RE.match(text) and is_bold:
        if re.match(r"^\d+\.\s+", text) and not text.isupper() and len(text) > 70:
            return None
        return 1
    return None


def _split_soft_breaks_in_p(p_el: ET.Element, body: ET.Element) -> int:
    has_soft_br = False
    for br in p_el.findall(".//" + _w("br")):
        if br.get(_w("type")) in (None, "textWrapping"):
            has_soft_br = True
            break
    has_nl = any("\n" in (t.text or "") for t in p_el.findall(".//" + _w("t")))
    if not has_soft_br and not has_nl:
        return 0

    lines: List[List[Tuple[Optional[ET.Element], str]]] = [[]]
    for child in list(p_el):
        if child.tag != _w("r"):
            continue
        rPr = child.find(_w("rPr"))
        rPr_copy = copy.deepcopy(rPr) if rPr is not None else None
        for r_child in list(child):
            if r_child.tag == _w("t"):
                txt = r_child.text or ""
                parts = txt.split("\n")
                for idx, part in enumerate(parts):
                    if idx > 0:
                        lines.append([])
                    if part:
                        lines[-1].append((rPr_copy, part))
            elif r_child.tag == _w("br") and r_child.get(_w("type")) in (None, "textWrapping"):
                lines.append([])
            elif r_child.tag == _w("tab"):
                lines[-1].append((rPr_copy, "\t"))

    non_empty = [ln for ln in lines if any(seg[1].strip() for seg in ln)]
    if len(non_empty) <= 1:
        return 0

    pPr_orig = p_el.find(_w("pPr"))
    pPr_tpl = copy.deepcopy(pPr_orig) if pPr_orig is not None else None
    if pPr_tpl is not None:
        _remove_children(pPr_tpl, "sectPr")

    for r_el in list(p_el.findall(_w("r"))):
        p_el.remove(r_el)

    def _fill_p(target_p: ET.Element, segs: List[Tuple[Optional[ET.Element], str]]) -> None:
        for rPr_c, txt_val in segs:
            r_el = ET.Element(_w("r"))
            if rPr_c is not None:
                r_el.append(copy.deepcopy(rPr_c))
            t_el = ET.SubElement(r_el, _w("t"))
            t_el.set(_qn(XML_NS, "space"), "preserve")
            t_el.text = txt_val
            target_p.append(r_el)

    _fill_p(p_el, non_empty[0])

    body_children = list(body)
    insert_pos = body_children.index(p_el) + 1
    created = 0
    for segs in non_empty[1:]:
        new_p = ET.Element(_w("p"))
        if pPr_tpl is not None:
            new_p.append(copy.deepcopy(pPr_tpl))
        _fill_p(new_p, segs)
        body.insert(insert_pos + created, new_p)
        created += 1
    return created


def _clamp_p_images(p_el: ET.Element, max_width_cm: float) -> int:
    max_emu = _cm_to_emu(max_width_cm)
    resized = 0
    for drawing in p_el.findall(".//" + _w("drawing")):
        for extent in drawing.findall(".//" + _wp("extent")):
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
                for a_ext in drawing.findall(".//" + _a("ext")):
                    try:
                        if int(a_ext.get("cx", "0")) == cx:
                            a_ext.set("cx", str(new_cx))
                            a_ext.set("cy", str(new_cy))
                    except ValueError:
                        pass
                resized += 1
    return resized


def _is_borderless_tbl(tbl_el: ET.Element, styles_root: Optional[ET.Element]) -> bool:
    tblPr = tbl_el.find(_w("tblPr"))
    tblBorders = tblPr.find(_w("tblBorders")) if tblPr is not None else None
    if tblBorders is not None:
        vals = [c.get(_w("val")) for c in list(tblBorders)]
        if vals and all(v in ("none", "nil") for v in vals):
            return True
        if any(v not in (None, "none", "nil") for v in vals):
            return False

    style_has_borders = False
    tblStyle = tblPr.find(_w("tblStyle")) if tblPr is not None else None
    sid = tblStyle.get(_w("val")) if tblStyle is not None else None
    if sid and "grid" in sid.lower():
        style_has_borders = True
    elif sid and styles_root is not None:
        for st in styles_root.findall(_w("style")):
            if st.get(_w("styleId")) == sid:
                st_b = st.find("./" + _w("tblPr") + "/" + _w("tblBorders"))
                if st_b is not None and any(c.get(_w("val")) not in (None, "none", "nil") for c in st_b):
                    style_has_borders = True
                break

    has_cell_border = False
    explicit_none = False
    rows = tbl_el.findall(_w("tr"))
    max_cols = 0
    for tr in rows:
        tcs = tr.findall(_w("tc"))
        max_cols = max(max_cols, len(tcs))
        for tc in tcs:
            tcPr = tc.find(_w("tcPr"))
            tcB = tcPr.find(_w("tcBorders")) if tcPr is not None else None
            if tcB is not None:
                bvals = [c.get(_w("val")) for c in list(tcB)]
                if bvals and all(v in ("none", "nil") for v in bvals):
                    explicit_none = True
                elif any(v not in ("none", "nil", None) for v in bvals):
                    has_cell_border = True

    if explicit_none and not has_cell_border:
        return True
    if not style_has_borders and not has_cell_border and len(rows) <= 2 and max_cols <= 2:
        return True
    return False


def _extract_tbl_col_widths_cm(tbl_el: ET.Element) -> Optional[List[float]]:
    tblGrid = tbl_el.find(_w("tblGrid"))
    if tblGrid is None:
        return None
    gridCols = tblGrid.findall(_w("gridCol"))
    if not gridCols:
        return None
    widths = []
    for gc in gridCols:
        try:
            w_val = int(gc.get(_w("w"), "0"))
            if w_val <= 0:
                return None
            widths.append(w_val * 2.54 / 1440.0)
        except ValueError:
            return None
    return widths


def _compute_smart_widths_tbl(tbl_el: ET.Element, total_width_cm: float) -> List[float]:
    rows = tbl_el.findall(_w("tr"))
    num_cols = max((len(r.findall(_w("tc"))) for r in rows), default=1)
    if num_cols <= 0:
        return [total_width_cm]

    max_lens = [4.0] * num_cols
    for r_idx, tr in enumerate(rows):
        tcs = tr.findall(_w("tc"))
        if len(tcs) != num_cols:
            continue
        for c_idx, tc in enumerate(tcs):
            txt = "\n".join(_p_text(p) for p in tc.findall(_w("p")))
            text_len = max((len(ln.strip()) for ln in txt.splitlines()), default=0)
            if r_idx == 0 and txt.strip().upper() in ("STT", "#"):
                max_lens[c_idx] = min(max_lens[c_idx], 4.0)
            else:
                weight = min(max(text_len, 4), 48)
                if weight > max_lens[c_idx]:
                    max_lens[c_idx] = float(weight)

    if rows and len(rows[0].findall(_w("tc"))) == num_cols:
        first_txt = "".join(_p_text(p) for p in rows[0].findall(_w("tc"))[0].findall(_w("p"))).strip().upper()
        if first_txt in ("STT", "#"):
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


def _set_tbl_fixed_widths(tbl_el: ET.Element, col_widths_cm: Sequence[float]) -> None:
    col_dxas = [_cm_to_dxa(w) for w in col_widths_cm]
    total_dxa = sum(col_dxas)
    tblPr = _get_or_add(tbl_el, _w("tblPr"), [])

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
    for child in list(tblGrid):
        tblGrid.remove(child)
    for dxa in col_dxas:
        gc = ET.SubElement(tblGrid, _w("gridCol"))
        gc.set(_w("w"), str(dxa))

    for tr in tbl_el.findall(_w("tr")):
        col_cursor = 0
        for tc in tr.findall(_w("tc")):
            tcPr = _get_or_add(tc, _w("tcPr"))
            gs_el = tcPr.find(_w("gridSpan"))
            try:
                span = int(gs_el.get(_w("val"), "1")) if gs_el is not None else 1
            except ValueError:
                span = 1
            span = max(1, span)
            if col_cursor < len(col_dxas):
                end_idx = min(len(col_dxas), col_cursor + span)
                span_dxa = sum(col_dxas[col_cursor:end_idx])
                tcW = ET.Element(_w("tcW"))
                tcW.set(_w("w"), str(span_dxa))
                tcW.set(_w("type"), "dxa")
                _set_child_ordered(tcPr, tcW, "tcW", TCPR_ORDER)
            col_cursor += span


def _format_data_tbl(tbl_el: ET.Element, preset: ReportPreset, printable_cm: float) -> None:
    rows = tbl_el.findall(_w("tr"))
    num_cols = max((len(r.findall(_w("tc"))) for r in rows), default=1)
    orig_w = _extract_tbl_col_widths_cm(tbl_el)
    if orig_w and len(orig_w) == num_cols:
        if max(orig_w) - min(orig_w) < 0.15 and num_cols >= 2:
            target_widths = _compute_smart_widths_tbl(tbl_el, printable_cm)
        else:
            scale = printable_cm / sum(orig_w)
            target_widths = [round(w * scale, 2) for w in orig_w]
    else:
        target_widths = _compute_smart_widths_tbl(tbl_el, printable_cm)

    _set_tbl_fixed_widths(tbl_el, target_widths)

    tblPr = _get_or_add(tbl_el, _w("tblPr"))
    tblBorders = ET.Element(_w("tblBorders"))
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = ET.SubElement(tblBorders, _w(side))
        b.set(_w("val"), "single")
        b.set(_w("sz"), "4")
        b.set(_w("space"), "0")
        b.set(_w("color"), preset.colors.border.lstrip("#"))
    _set_child_ordered(tblPr, tblBorders, "tblBorders", TBLPR_ORDER)

    num_pattern = re.compile(r"^[\+\-]?[\d\s.,]+%?$|^(STT|#)$", re.IGNORECASE)

    for r_idx, tr in enumerate(rows):
        is_hdr = r_idx == 0
        trPr = _get_or_add(tr, _w("trPr"))
        _remove_children(trPr, "tblHeader")
        if is_hdr:
            trPr.append(ET.Element(_w("tblHeader")))
        _remove_children(trPr, "cantSplit")
        trPr.append(ET.Element(_w("cantSplit")))

        for c_idx, tc in enumerate(tr.findall(_w("tc"))):
            tcPr = _get_or_add(tc, _w("tcPr"))
            vAlign = ET.Element(_w("vAlign"))
            vAlign.set(_w("val"), "center")
            _set_child_ordered(tcPr, vAlign, "vAlign", TCPR_ORDER)

            tcMar = ET.Element(_w("tcMar"))
            for side, val in (("top", "90"), ("bottom", "90"), ("left", "120"), ("right", "120")):
                m = ET.SubElement(tcMar, _w(side))
                m.set(_w("w"), val)
                m.set(_w("type"), "dxa")
            _set_child_ordered(tcPr, tcMar, "tcMar", TCPR_ORDER)

            fill = preset.colors.table_header_bg if is_hdr else (
                preset.colors.table_stripe_bg if preset.table_stripe and r_idx % 2 == 1 else "FFFFFF"
            )
            shd = ET.Element(_w("shd"))
            shd.set(_w("val"), "clear")
            shd.set(_w("color"), "auto")
            shd.set(_w("fill"), fill.lstrip("#"))
            _set_child_ordered(tcPr, shd, "shd", TCPR_ORDER)

            ps = tc.findall(_w("p"))
            cell_text = "\n".join(_p_text(p) for p in ps).strip()
            is_short_idx = c_idx == 0 and len(cell_text) <= 6 and (
                cell_text.isdigit() or cell_text.upper() in ("STT", "#")
            )
            is_numeric = not is_hdr and bool(num_pattern.match(cell_text)) and not is_short_idx

            for p in ps:
                _set_p_spacing(p, 1.15, 1.0, 1.0)
                if not _p_has_num_pr(p):
                    _set_p_first_line_indent(p, 0.0)
                if is_hdr or is_short_idx:
                    _set_p_jc(p, "center")
                elif is_numeric:
                    _set_p_jc(p, "right")
                elif _get_p_jc(p) == "both":
                    _set_p_jc(p, "left")

                for r_el in p.findall(_w("r")):
                    rPr = _get_or_add(r_el, _w("rPr"))
                    if _is_mono_r(r_el):
                        _set_rpr_font(rPr, preset.font_mono, max(8.5, preset.table_font_size_pt - 1.0), color_hex=preset.colors.secondary)
                        continue
                    fg = preset.colors.table_header_fg if is_hdr else preset.colors.text
                    b_val = preset.table_header_bold if is_hdr else None
                    _set_rpr_font(rPr, preset.font_body, preset.table_font_size_pt, bold=b_val, color_hex=fg)


def audit_docx_stdlib(docx_path: str) -> Dict[str, Any]:
    """Kiểm tra cấu trúc .docx thuần Python (không phụ thuộc python-docx)."""
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_root = _parse_xml_bytes(zf.read("word/document.xml"))
        styles_root = _parse_xml_bytes(zf.read("word/styles.xml")) if "word/styles.xml" in zf.namelist() else None

    style_map = _build_style_map(styles_root)
    body = doc_root.find(_w("body"))
    sections, p_sec_map, tbl_sec_map = _collect_sections_and_element_map(body)

    sections_info = []
    section_printables: List[float] = []
    for idx, sec in enumerate(sections):
        pgSz = sec.find(_w("pgSz"))
        pgMar = sec.find(_w("pgMar"))
        pw_cm = round(int(pgSz.get(_w("w"), "11906")) * 2.54 / 1440.0, 2) if pgSz is not None else 21.0
        ph_cm = round(int(pgSz.get(_w("h"), "16838")) * 2.54 / 1440.0, 2) if pgSz is not None else 29.7
        ml_cm = round(int(pgMar.get(_w("left"), "1701")) * 2.54 / 1440.0, 2) if pgMar is not None else 3.0
        mr_cm = round(int(pgMar.get(_w("right"), "1134")) * 2.54 / 1440.0, 2) if pgMar is not None else 2.0
        printable_cm = round(pw_cm - ml_cm - mr_cm, 2)
        section_printables.append(printable_cm)
        sections_info.append({
            "section": idx,
            "orientation": "landscape" if pw_cm > ph_cm else "portrait",
            "page_cm": f"{pw_cm}x{ph_cm}",
            "printable_cm": printable_cm,
        })

    justify_newlines = 0
    oversized_images = 0
    heading_counts = {"Heading 1": 0, "Heading 2": 0, "Heading 3": 0}
    for p in body.findall(_w("p")):
        sid = _get_p_style_id(p)
        sname = style_map.get(sid, sid.lower())
        if sname == "heading 1" or sid.lower() == "heading1":
            heading_counts["Heading 1"] += 1
        elif sname == "heading 2" or sid.lower() == "heading2":
            heading_counts["Heading 2"] += 1
        elif sname == "heading 3" or sid.lower() == "heading3":
            heading_counts["Heading 3"] += 1

        if _get_p_jc(p) == "both":
            has_br = any(
                br.get(_w("type")) in (None, "textWrapping")
                for br in p.findall(".//" + _w("br"))
            )
            if "\n" in _p_text(p) or has_br:
                justify_newlines += 1

        sec_idx = p_sec_map.get(p, max(0, len(section_printables) - 1))
        sec_p_cm = section_printables[sec_idx] if sec_idx < len(section_printables) else 16.0
        max_emu = _cm_to_emu(sec_p_cm) + 18000
        for ext in p.findall(".//" + _wp("extent")):
            try:
                if int(ext.get("cx", "0")) > max_emu:
                    oversized_images += 1
            except ValueError:
                pass

    overflow_tables = 0
    tables = body.findall(_w("tbl"))
    for tbl in tables:
        sec_idx = tbl_sec_map.get(tbl, max(0, len(section_printables) - 1))
        sec_p_cm = section_printables[sec_idx] if sec_idx < len(section_printables) else 16.0
        sec_dxa = _cm_to_dxa(sec_p_cm)
        tblPr = tbl.find(_w("tblPr"))
        tblW = tblPr.find(_w("tblW")) if tblPr is not None else None
        if tblW is not None and tblW.get(_w("type")) == "dxa":
            try:
                if int(tblW.get(_w("w"), "0")) > sec_dxa + 60:
                    overflow_tables += 1
            except ValueError:
                pass

    issues: List[str] = []
    if justify_newlines > 0:
        issues.append(f"Có {justify_newlines} đoạn văn căn đều (JUSTIFY) chứa ngắt dòng mềm (\\n hoặc <w:br/>).")
    if oversized_images > 0:
        issues.append(f"Có {oversized_images} hình ảnh vượt quá bề rộng vùng in.")
    if overflow_tables > 0:
        issues.append(f"Có {overflow_tables} bảng có bề rộng vượt quá vùng in khả dụng.")

    return {
        "sections": sections_info,
        "headings": heading_counts,
        "tables_total": len(tables),
        "issues": issues,
        "passed": len(issues) == 0,
    }


def inspect_docx_stdlib(docx_path: str) -> Dict[str, Any]:
    """Phân tích cấu trúc nhanh của file .docx ở chế độ thuần Python."""
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        entries = {name: zf.read(name) for name in names}
        doc_root = _parse_xml_bytes(entries["word/document.xml"])
        styles_root = _parse_xml_bytes(entries["word/styles.xml"]) if "word/styles.xml" in entries else None

    style_map = _build_style_map(styles_root)
    body = doc_root.find(_w("body"))
    sections, p_sec_map, _ = _collect_sections_and_element_map(body)

    fonts_used = set()
    sample_headings: List[str] = []
    non_empty = 0
    detected_headings = 0
    title_subtitle = 0
    list_paragraphs = 0
    all_texts: List[str] = []

    for p in body.findall(_w("p")):
        txt = _p_text(p).strip()
        if txt:
            non_empty += 1
            if len(all_texts) < 40:
                all_texts.append(txt)
        sid = _get_p_style_id(p)
        sname = style_map.get(sid, sid.lower())
        if sname in ("title", "subtitle", "tiêu đề", "phụ đề"):
            title_subtitle += 1
        if _p_has_num_pr(p) or "list" in sname or "bullet" in sname:
            list_paragraphs += 1
        hl = _detect_heading_level(p, style_map)
        if hl:
            detected_headings += 1
            if len(sample_headings) < 8:
                sample_headings.append(f"H{hl}: {txt[:80]}")
        for r in p.findall(_w("r")):
            rPr = r.find(_w("rPr"))
            rFonts = rPr.find(_w("rFonts")) if rPr is not None else None
            if rFonts is not None:
                val = rFonts.get(_w("ascii")) or rFonts.get(_w("hAnsi"))
                if val:
                    fonts_used.add(val)

    audit = audit_docx_stdlib(docx_path)
    rels_map = _parse_rels_map(entries)
    resolved_hf = _resolve_sections_hf_paths(sections, rels_map)
    sec_details: List[Dict[str, Any]] = []
    has_any_header = False
    has_any_footer = False
    for idx, sec in enumerate(sections):
        base_info = audit["sections"][idx] if idx < len(audit["sections"]) else {}
        hdr_state, hdr_has_pn, h_txt = _inspect_hf_path_xml(resolved_hf[idx]["hdr_default"], entries)
        ftr_state, ftr_has_pn, f_txt = _inspect_hf_path_xml(resolved_hf[idx]["ftr_default"], entries)
        if hdr_state != "empty":
            has_any_header = True
        if ftr_state != "empty":
            has_any_footer = True
        pg_fmt, pg_start = _get_sect_pg_num_type(sec)
        pgMar = sec.find(_w("pgMar"))
        margins_cm = {
            "top": round(int(pgMar.get(_w("top"), "1134")) * 2.54 / 1440.0, 2) if pgMar is not None else 2.0,
            "bottom": round(int(pgMar.get(_w("bottom"), "1134")) * 2.54 / 1440.0, 2) if pgMar is not None else 2.0,
            "left": round(int(pgMar.get(_w("left"), "1701")) * 2.54 / 1440.0, 2) if pgMar is not None else 3.0,
            "right": round(int(pgMar.get(_w("right"), "1134")) * 2.54 / 1440.0, 2) if pgMar is not None else 2.0,
        }
        sec_details.append({
            **base_info,
            "margins_cm": margins_cm,
            "has_pg_borders": sec.find(_w("pgBorders")) is not None,
            "different_first_page": sec.find(_w("titlePg")) is not None,
            "pg_num_type": {"fmt": pg_fmt, "start": pg_start} if (pg_fmt or pg_start is not None) else None,
            "header_state": hdr_state,
            "footer_state": ftr_state,
            "has_page_number_field": bool(hdr_has_pn or ftr_has_pn),
            "header_preview": h_txt[:80],
            "footer_preview": f_txt[:80],
        })

    return {
        "file": os.path.abspath(docx_path),
        "engine": "stdlib",
        "sections": sec_details,
        "fonts_used": sorted(fonts_used),
        "paragraph_stats": {
            "total": len(body.findall(_w("p"))),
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
        "has_existing_header_parts": any(n.startswith("word/header") for n in names),
        "has_existing_footer_parts": any(n.startswith("word/footer") for n in names),
        "suggested_preset": "vn-standard",
        "issues": audit["issues"],
    }


def reformat_docx_stdlib(
    input_path: str,
    output_path: str,
    preset: ReportPreset,
    detect_headings: bool = True,
    header_mode: str = "auto",
    no_header: bool = False,
    no_footer: bool = False,
    header_left: Optional[str] = None,
    header_right: Optional[str] = None,
    footer_left: Optional[str] = None,
    skip_first_page_hf: str = "auto",
    force_page_numbers: bool = False,
) -> Dict[str, Any]:
    """Chuẩn hóa file .docx bằng Python thuần (zipfile + ElementTree)."""
    in_abs = os.path.abspath(input_path)
    out_abs = os.path.abspath(output_path)

    with zipfile.ZipFile(in_abs, "r") as zf_in:
        entries = {name: zf_in.read(name) for name in zf_in.namelist()}

    doc_root = _parse_xml_bytes(entries["word/document.xml"])
    styles_root = _parse_xml_bytes(entries["word/styles.xml"]) if "word/styles.xml" in entries else None
    style_map = _build_style_map(styles_root)

    resolved_style_ids = {"Heading 1": "Heading1", "Heading 2": "Heading2", "Heading 3": "Heading3"}
    if styles_root is not None:
        has_toc_fld, has_tof_fld = _doc_toc_flags(doc_root)
        resolved_style_ids = _update_styles_xml(
            styles_root,
            preset,
            has_toc_field=has_toc_fld,
            has_tof_field=has_tof_fld,
        )
        style_map = _build_style_map(styles_root)

    if "word/settings.xml" in entries:
        settings_root = _parse_xml_bytes(entries["word/settings.xml"])
        _remove_children(settings_root, "updateFields")
        uf = ET.SubElement(settings_root, _w("updateFields"))
        uf.set(_w("val"), "true")
        entries["word/settings.xml"] = _serialize_xml(settings_root)

    body = doc_root.find(_w("body"))
    sections, p_sec_map, tbl_sec_map = _collect_sections_and_element_map(body)
    if preset.page_start_section is not None and preset.page_start_section >= len(sections):
        raise ValueError(
            f"--page-start-section {preset.page_start_section} vượt quá số section hiện có (0..{len(sections) - 1})."
        )
    sec_printables = [_configure_sect_page_setup(sec, preset) for sec in sections]
    if preset.monochrome:
        for sec in sections:
            pg_bdr_el = sec.find(_w("pgBorders"))
            if pg_bdr_el is not None:
                _neutralize_el_colors_to_mono(pg_bdr_el, border_hex=preset.colors.primary)
    default_printable = sec_printables[-1] if sec_printables else preset.printable_width_cm

    stats: Dict[str, Any] = {
        "input": in_abs,
        "output": out_abs,
        "engine": "stdlib",
        "preset": preset.name,
        "sections": len(sections),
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

    # 1. Tách ngắt dòng mềm trong đoạn JUSTIFY
    for p in list(body.findall(_w("p"))):
        if _p_has_drawing(p) or _p_has_field(p) or _p_has_hyperlink(p):
            continue
        pPr_chk = p.find(_w("pPr"))
        if pPr_chk is not None and pPr_chk.find(_w("framePr")) is not None:
            continue
        jc = _get_p_jc(p)
        if jc == "both" or (jc in ("", "left") and preset.body_align == "justify"):
            created = _split_soft_breaks_in_p(p, body)
            stats["justified_splits"] += created

    # Cập nhật lại mapping sau khi chèn đoạn tách mới
    _, p_sec_map, tbl_sec_map = _collect_sections_and_element_map(body)

    # Thu thập tín hiệu trang bìa 1 section (trước khi chỉnh run font)
    single_section_has_cover = False
    if len(sections) == 1:
        has_pg_bdr0 = sections[0].find(_w("pgBorders")) is not None
        para_signals = []
        for p in body.findall(_w("p")):
            sid_p = _get_p_style_id(p)
            sname_p = style_map.get(sid_p, sid_p.lower())
            is_title_p = sname_p in ("title", "subtitle", "tiêu đề", "phụ đề")
            is_centered_p = _get_p_jc(p) == "center"
            sizes = [sz for sz in (_run_size_pt(r) for r in p.findall(_w("r"))) if sz is not None]
            max_pt_p = max(sizes) if sizes else None
            pPr_p = p.find(_w("pPr"))
            pbb_p = pPr_p.find(_w("pageBreakBefore")) if pPr_p is not None else None
            br_before_p = pbb_p is not None and (pbb_p.get(_w("val")) or "1").lower() not in ("0", "false", "off")
            br_inside_p = any(
                br.get(_w("type")) == "page"
                for br in p.findall(".//" + _w("br"))
            )
            para_signals.append((_p_text(p), is_title_p, is_centered_p, max_pt_p, br_before_p, br_inside_p))
        single_section_has_cover = detect_single_section_cover(has_pg_bdr0, para_signals)

    section_h1s: List[List[str]] = [[] for _ in sections]
    section_has_toc: List[bool] = [False for _ in sections]
    sec0_has_title_style = False
    sec0_has_h1 = False
    sec0_non_empty_count = 0

    # Xác định section 0 có phải trang bìa riêng không
    cover_section_active = False
    if len(sections) > 1:
        has_pg_bdr = sections[0].find(_w("pgBorders")) is not None
        sec0_ps = [
            p for p in body.findall(_w("p"))
            if p_sec_map.get(p) == 0 and (_p_text(p).strip() or _p_has_field(p))
        ]
        sec0_has_title = any(
            style_map.get(_get_p_style_id(p), _get_p_style_id(p).lower()) in ("title", "subtitle", "tiêu đề", "phụ đề")
            for p in sec0_ps
        )
        sec0_looks_frontmatter = any(
            (
                _p_has_field(p)
                and any("TOC" in ins.upper() for ins in _p_field_instrs(p))
            )
            or is_frontmatter_heading_text(_p_text(p))
            for p in sec0_ps
        )
        cover_section_active = (
            has_pg_bdr
            or sec0_has_title
            or (len(sec0_ps) <= 25 and not sec0_looks_frontmatter)
        )

    if cover_section_active:
        sec0 = sections[0]
        has_pg_bdr = sec0.find(_w("pgBorders")) is not None
        offset_from, bdr_spaces = _extract_pg_border_info(sec0) if has_pg_bdr else ("text", {})
        if has_pg_bdr:
            t_cm, b_cm, l_cm, r_cm = compute_cover_section_margins_cm(preset, offset_from, bdr_spaces)
            pgMar = ET.Element(_w("pgMar"))
            pgMar.set(_w("top"), str(_cm_to_dxa(t_cm)))
            pgMar.set(_w("bottom"), str(_cm_to_dxa(b_cm)))
            pgMar.set(_w("left"), str(_cm_to_dxa(l_cm)))
            pgMar.set(_w("right"), str(_cm_to_dxa(r_cm)))
            pgMar.set(_w("header"), str(_cm_to_dxa(preset.header_distance_cm)))
            pgMar.set(_w("footer"), str(_cm_to_dxa(preset.footer_distance_cm)))
            pgMar.set(_w("gutter"), "0")
            _set_child_ordered(sec0, pgMar, "pgMar", SECTPR_ORDER)
            pw_cm = preset.page_height_cm if _sect_is_landscape(sec0) else preset.page_width_cm
            sec_printables[0] = round(max(4.0, pw_cm - l_cm - r_cm), 2)

        if not _first_page_footer_has_text(sec0, entries):
            sec0_children = [
                ch for ch in list(body)
                if p_sec_map.get(ch) == 0 or tbl_sec_map.get(ch) == 0
            ]
            last_idx = -1
            for idx in range(len(sec0_children) - 1, -1, -1):
                ch = sec0_children[idx]
                if ch.tag == _w("tbl"):
                    if any((t.text or "").strip() for t in ch.findall(".//" + _w("t"))):
                        last_idx = idx
                        break
                elif ch.tag == _w("p"):
                    if _p_text(ch).strip() or _p_has_drawing(ch) or _p_has_field(ch):
                        last_idx = idx
                        break

            if last_idx >= 0 and sec0_children[last_idx].tag == _w("p"):
                p_last = sec0_children[last_idx]
                sid_last = _get_p_style_id(p_last)
                sname_last = style_map.get(sid_last, sid_last.lower())
                is_list_last = _p_has_num_pr(p_last) or ("list" in sname_last) or ("bullet" in sname_last)
                if (
                    not _p_has_drawing(p_last)
                    and not _p_has_field(p_last)
                    and not _p_has_hyperlink(p_last)
                    and not is_list_last
                ):
                    pPr_last = p_last.find(_w("pPr"))
                    has_frame = pPr_last is not None and pPr_last.find(_w("framePr")) is not None
                    txt_last = _p_text(p_last)
                    if has_frame or ("\n" not in txt_last and is_cover_location_date(txt_last)):
                        h_anchor = "page" if (has_pg_bdr and offset_from == "page") else "margin"
                        _set_p_bottom_frame(p_last, sec_printables[0], h_anchor=h_anchor)
                        for tail_ch in sec0_children[last_idx + 1:]:
                            if tail_ch.tag == _w("p"):
                                _collapse_empty_p(tail_ch)

    # 2. Duyệt từng đoạn văn bản
    p_after_nonempty_tbl = set()
    saw_nonempty_tbl = False
    for ch in list(body):
        if ch.tag == _w("tbl"):
            if (
                any((t.text or "").strip() for t in ch.findall(".//" + _w("t")))
                or ch.find(".//" + _w("drawing")) is not None
                or ch.find(".//" + _w("pict")) is not None
            ):
                saw_nonempty_tbl = True
        elif ch.tag == _w("p") and saw_nonempty_tbl:
            p_after_nonempty_tbl.add(ch)
            saw_nonempty_tbl = False

    prev_sec_idx: Optional[int] = None
    seen_major_in_section = False
    pending_page_break = False

    for p in body.findall(_w("p")):
        sec_idx = p_sec_map.get(p, max(0, len(sec_printables) - 1))
        if sec_idx != prev_sec_idx:
            prev_sec_idx = sec_idx
            seen_major_in_section = False
            pending_page_break = False
        elif p in p_after_nonempty_tbl:
            pending_page_break = False

        sec_printable = sec_printables[sec_idx] if sec_idx < len(sec_printables) else default_printable
        has_p_content, starts_br, ends_br = paragraph_page_break_flags(p, w_ns=W_NS)

        if _p_has_drawing(p):
            _set_p_jc(p, "center")
            _set_p_first_line_indent(p, 0.0)
            stats["images_resized"] += _clamp_p_images(p, sec_printable)
            pending_page_break = ends_br
            continue

        if _p_has_field(p):
            instrs = _p_field_instrs(p)
            has_toc_instr = any("TOC" in ins.upper() for ins in instrs)
            if has_toc_instr and 0 <= sec_idx < len(section_has_toc):
                section_has_toc[sec_idx] = True
            has_seq_instr = any("SEQ" in ins.upper() for ins in instrs)
            cand_txt = _p_text(p).strip()
            is_seq_caption = (
                not has_toc_instr
                and has_seq_instr
                and not (cover_section_active and sec_idx == 0)
                and bool(CAPTION_RE.match(cand_txt))
                and len(cand_txt) <= 220
            )
            if not is_seq_caption:
                for r in p.findall(_w("r")):
                    if not _is_mono_r(r):
                        _set_rpr_font(_get_or_add(r, _w("rPr")), preset.font_body)
                if has_toc_instr:
                    seen_major_in_section = True
                pending_page_break = ends_br
                continue

        txt = _p_text(p).strip()
        if not txt:
            if ends_br:
                pending_page_break = True
            elif has_p_content:
                pending_page_break = False
            continue

        sid = _get_p_style_id(p)
        sname = style_map.get(sid, sid.lower())
        is_title_style = sname in ("title", "subtitle", "tiêu đề", "phụ đề")
        if sec_idx == 0:
            sec0_non_empty_count += 1
            if is_title_style:
                sec0_has_title_style = True
            elif sname == "heading 1" or sid.lower() == "heading1" or (
                detect_headings and _detect_heading_level(p, style_map) == 1
            ):
                sec0_has_h1 = True
        in_cover_sec = cover_section_active and sec_idx == 0

        h_level: Optional[int] = None
        if not is_title_style and not in_cover_sec:
            if detect_headings:
                h_level = _detect_heading_level(p, style_map)
            else:
                if sname == "heading 1" or sid.lower() == "heading1":
                    h_level = 1
                elif sname == "heading 2" or sid.lower() == "heading2":
                    h_level = 2
                elif sname == "heading 3" or sid.lower() == "heading3":
                    h_level = 3

        if h_level in (1, 2, 3):
            if h_level == 1 and 0 <= sec_idx < len(section_h1s):
                section_h1s[sec_idx].append(txt)
            target_key = f"Heading {h_level}"
            target_sid = resolved_style_ids.get(target_key, f"Heading{h_level}")
            if sid != target_sid:
                stats["headings_promoted"] += 1
            _set_p_style_id(p, target_sid)
            _set_p_keep_next(p, True)
            if not _p_has_num_pr(p):
                _set_p_first_line_indent(p, 0.0)
            if _get_p_jc(p) != "center":
                _set_p_jc(p, "left")

            if h_level == 1:
                if seen_major_in_section:
                    if preset.section_page_break:
                        if not pending_page_break and not starts_br:
                            _set_p_page_break_before(p, True)
                            stats["section_page_breaks"] += 1
                    else:
                        _set_p_page_break_before(p, False)
                seen_major_in_section = True
                for r in p.findall(_w("r")):
                    _set_rpr_font(
                        _get_or_add(r, _w("rPr")),
                        preset.font_heading,
                        preset.h1_size_pt,
                        bold=preset.h1_bold,
                        color_hex=preset.colors.primary,
                        all_caps=preset.h1_uppercase,
                    )
                if preset.h1_bottom_border and _get_p_jc(p) != "center":
                    _set_p_bottom_border(p, preset.colors.secondary, sz="6", space="4")
                else:
                    pPr_h1 = p.find(_w("pPr"))
                    if pPr_h1 is not None:
                        _remove_children(pPr_h1, "pBdr")
            elif h_level == 2:
                for r in p.findall(_w("r")):
                    _set_rpr_font(_get_or_add(r, _w("rPr")), preset.font_heading, preset.h2_size_pt, bold=preset.h2_bold, color_hex=preset.colors.secondary)
            else:
                for r in p.findall(_w("r")):
                    _set_rpr_font(_get_or_add(r, _w("rPr")), preset.font_heading, preset.h3_size_pt, bold=preset.h3_bold, italic=preset.h3_italic, color_hex=preset.colors.tertiary)
            stats["headings_formatted"] += 1
            pending_page_break = ends_br
            continue

        if CAPTION_RE.match(txt) and len(txt) <= 220 and not in_cover_sec:
            _set_p_jc(p, "center")
            _set_p_first_line_indent(p, 0.0)
            is_tbl_cap = txt.lower().startswith(("bảng", "table"))
            _set_p_spacing(p, 1.15, 6.0 if is_tbl_cap else 3.0, 3.0 if is_tbl_cap else 8.0)
            if is_tbl_cap:
                _set_p_keep_next(p, True)
            for r in p.findall(_w("r")):
                _set_rpr_font(
                    _get_or_add(r, _w("rPr")),
                    preset.font_body,
                    preset.caption_size_pt,
                    italic=preset.caption_italic,
                    color_hex=preset.colors.muted,
                )
            stats["captions_formatted"] += 1
            pending_page_break = ends_br
            continue

        jc = _get_p_jc(p)
        is_centered_or_right = jc in ("center", "right")
        has_list = _p_has_num_pr(p) or ("list" in sname) or ("bullet" in sname)
        run_sizes = [sz for sz in (_run_size_pt(r) for r in p.findall(_w("r"))) if sz is not None]
        max_run_pt = max(run_sizes) if run_sizes else None
        is_major_unnumbered = (
            not in_cover_sec
            and not is_title_style
            and not has_list
            and is_major_unnumbered_heading(
                txt,
                is_all_bold=_p_is_all_bold(p),
                is_centered=(jc == "center"),
                max_pt=max_run_pt,
                style_name=sname,
            )
        )

        if is_major_unnumbered:
            if 0 <= sec_idx < len(section_h1s):
                section_h1s[sec_idx].append(txt)
            if seen_major_in_section:
                if preset.section_page_break:
                    if not pending_page_break and not starts_br:
                        _set_p_page_break_before(p, True)
                        stats["section_page_breaks"] += 1
                else:
                    _set_p_page_break_before(p, False)
            seen_major_in_section = True
            _set_p_keep_next(p, True)
            _set_p_first_line_indent(p, 0.0)
            if not is_centered_or_right:
                _set_p_jc(p, "left")
        elif not is_centered_or_right and not in_cover_sec and not is_title_style:
            _set_p_jc(p, "both" if preset.body_align == "justify" else "left")
            if not has_list:
                pPr = p.find(_w("pPr"))
                ind = pPr.find(_w("ind")) if pPr is not None else None
                has_left_ind = ind is not None and int(ind.get(_w("left"), "0") or "0") > 0
                if not has_left_ind:
                    target_indent = 0.0 if is_non_indented_list_like(txt) else preset.first_line_indent_cm
                    _set_p_first_line_indent(p, target_indent)

        if not in_cover_sec:
            _set_p_spacing(p, preset.line_spacing, after_pt=preset.space_after_pt)

        for r in p.findall(_w("r")):
            rPr = _get_or_add(r, _w("rPr"))
            if _is_mono_r(r):
                _set_rpr_font(rPr, preset.font_mono, max(9.0, preset.body_size_pt - 2.0), color_hex=preset.colors.secondary)
            else:
                rsz = _run_size_pt(r)
                if is_title_style or in_cover_sec or (is_centered_or_right and rsz is not None and rsz >= 14.0):
                    mono_hex = (
                        preset.colors.primary
                        if (preset.monochrome and not is_grayscale_hex(_r_color_hex(r)))
                        else None
                    )
                    _set_rpr_font(rPr, preset.font_heading, color_hex=mono_hex)
                else:
                    _set_rpr_font(rPr, preset.font_body, preset.body_size_pt, color_hex=preset.colors.text)
        if preset.monochrome:
            if is_title_style:
                pPr_t = p.find(_w("pPr"))
                if pPr_t is not None:
                    _remove_children(pPr_t, "pBdr")
            _neutralize_el_colors_to_mono(p, border_hex=preset.colors.code_border, fill_hex=preset.colors.code_bg)
        stats["paragraphs_formatted"] += 1
        pending_page_break = ends_br

    # 3. Chuẩn hóa bảng
    for tbl in body.findall(_w("tbl")):
        sec_idx = tbl_sec_map.get(tbl, max(0, len(sec_printables) - 1))
        sec_printable = sec_printables[sec_idx] if sec_idx < len(sec_printables) else default_printable
        rows = tbl.findall(_w("tr"))
        is_single_box = len(rows) == 1 and len(rows[0].findall(_w("tc"))) == 1
        if _is_borderless_tbl(tbl, styles_root) or is_single_box:
            orig_w = _extract_tbl_col_widths_cm(tbl)
            if orig_w and sum(orig_w) > sec_printable:
                scale = sec_printable / sum(orig_w)
                _set_tbl_fixed_widths(tbl, [round(w * scale, 2) for w in orig_w])
            for r in tbl.findall(".//" + _w("r")):
                if not _is_mono_r(r):
                    mono_hex = (
                        preset.colors.text
                        if (preset.monochrome and not is_grayscale_hex(_r_color_hex(r)))
                        else None
                    )
                    _set_rpr_font(_get_or_add(r, _w("rPr")), preset.font_body, color_hex=mono_hex)
            if preset.monochrome:
                _neutralize_el_colors_to_mono(tbl, border_hex=preset.colors.border, fill_hex=preset.colors.code_bg)
            stats["layout_tables_preserved"] += 1
            continue

        _format_data_tbl(tbl, preset, sec_printable)
        for p in tbl.findall(".//" + _w("p")):
            if _p_has_drawing(p):
                stats["images_resized"] += _clamp_p_images(p, sec_printable * 0.9)
        stats["tables_formatted"] += 1

    # 4. Thiết lập Header, Footer & Đánh số trang (hỗ trợ tạo mới part XML & quan hệ chuẩn OOXML)
    _register_xml_namespaces(entries["word/document.xml"])
    rels_bytes = entries.get("word/_rels/document.xml.rels")
    rels_root = ET.fromstring(rels_bytes) if rels_bytes else ET.Element(f"{{{REL_NS}}}Relationships")
    ct_bytes = entries.get("[Content_Types].xml")
    ct_root = ET.fromstring(ct_bytes) if ct_bytes else ET.Element(f"{{{CT_NS}}}Types")

    eff_header_mode = (header_mode or "auto").strip().lower()
    eff_header_left = (header_left or "")[:60]
    eff_header_right = header_right or ""
    eff_footer_left = footer_left or ""

    rels_map = _parse_rels_map(entries)
    resolved_hf = _resolve_sections_hf_paths(sections, rels_map)
    synced_parts = set()

    if eff_header_mode == "keep":
        if preset.page_number_explicit or force_page_numbers:
            stats["warnings"].append(
                "Đang dùng --header-mode keep (--keep-hf): giữ nguyên Header/Footer gốc và bỏ qua cấu hình đánh số trang mới."
            )
        for idx in range(len(sections)):
            for key in ("hdr_default", "hdr_first", "ftr_default", "ftr_first"):
                path = resolved_hf[idx][key]
                if path and path not in synced_parts:
                    _sync_hf_part_fonts_stdlib(path, entries, preset)
                    synced_parts.add(path)
    else:
        orig_hdr_states: List[str] = []
        orig_ftr_states: List[str] = []
        orig_fp_hdr_states: List[str] = []
        orig_fp_ftr_states: List[str] = []
        orig_sec_diff_first: List[bool] = []
        orig_sec_has_pg_borders: List[bool] = []
        orig_pg_fmts: List[Optional[str]] = []
        orig_pg_starts: List[Optional[int]] = []

        for idx, sec in enumerate(sections):
            h_st, _, _ = _inspect_hf_path_xml(resolved_hf[idx]["hdr_default"], entries)
            f_st, _, _ = _inspect_hf_path_xml(resolved_hf[idx]["ftr_default"], entries)
            diff_orig = sec.find(_w("titlePg")) is not None
            fp_h_st = _inspect_hf_path_xml(resolved_hf[idx]["hdr_first"], entries)[0] if diff_orig else "empty"
            fp_f_st = _inspect_hf_path_xml(resolved_hf[idx]["ftr_first"], entries)[0] if diff_orig else "empty"
            pg_fmt, pg_start = _get_sect_pg_num_type(sec)
            orig_hdr_states.append(h_st)
            orig_ftr_states.append(f_st)
            orig_fp_hdr_states.append(fp_h_st)
            orig_fp_ftr_states.append(fp_f_st)
            orig_sec_diff_first.append(diff_orig)
            orig_sec_has_pg_borders.append(sec.find(_w("pgBorders")) is not None)
            orig_pg_fmts.append(pg_fmt)
            orig_pg_starts.append(pg_start)

        plans, plan_warnings = compute_section_page_plans(
            num_sections=len(sections),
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

        for idx, sec in enumerate(sections):
            plan = plans[idx]
            sec_printable = sec_printables[idx] if idx < len(sec_printables) else default_printable
            if plan.pg_num_fmt is not None or plan.pg_num_start is not None:
                _set_sect_pg_num_type(sec, fmt=plan.pg_num_fmt, start=plan.pg_num_start)

            if plan.different_first_page:
                _set_child_ordered(sec, ET.Element(_w("titlePg")), "titlePg", SECTPR_ORDER)
                if plan.clear_first_page_header:
                    fp_h_path = _ensure_own_hf_part(sec, sections, "header", "first", entries, rels_root, ct_root)
                    entries[fp_h_path] = _serialize_xml(_make_empty_hf_root("header"))
                else:
                    p_path = resolved_hf[idx]["hdr_first"]
                    if p_path and p_path not in synced_parts:
                        _sync_hf_part_fonts_stdlib(p_path, entries, preset)
                        synced_parts.add(p_path)
                if plan.clear_first_page_footer:
                    fp_f_path = _ensure_own_hf_part(sec, sections, "footer", "first", entries, rels_root, ct_root)
                    entries[fp_f_path] = _serialize_xml(_make_empty_hf_root("footer"))
                else:
                    p_path = resolved_hf[idx]["ftr_first"]
                    if p_path and p_path not in synced_parts:
                        _sync_hf_part_fonts_stdlib(p_path, entries, preset)
                        synced_parts.add(p_path)
            else:
                _remove_children(sec, "titlePg")

            # Header default
            if plan.header_action == "keep":
                p_path = resolved_hf[idx]["hdr_default"]
                if p_path and p_path not in synced_parts:
                    _sync_hf_part_fonts_stdlib(p_path, entries, preset)
                    synced_parts.add(p_path)
            elif plan.header_action == "clear":
                h_path = _ensure_own_hf_part(sec, sections, "header", "default", entries, rels_root, ct_root)
                entries[h_path] = _serialize_xml(_make_empty_hf_root("header"))
                if not plan.different_first_page:
                    fp_h_path = resolved_hf[idx]["hdr_first"]
                    if fp_h_path:
                        fp_own = _ensure_own_hf_part(sec, sections, "header", "first", entries, rels_root, ct_root)
                        entries[fp_own] = _serialize_xml(_make_empty_hf_root("header"))
            else:  # "write"
                h_path = _ensure_own_hf_part(sec, sections, "header", "default", entries, rels_root, ct_root)
                h_root = _populate_hf_root_stdlib(
                    kind="header",
                    left_text=eff_header_left,
                    right_text=eff_header_right,
                    pn_slot=plan.header_pn_slot,
                    preset=preset,
                    printable_cm=sec_printable,
                    use_section_pages=plan.use_section_pages,
                    show_total_pages=plan.show_total_pages,
                )
                entries[h_path] = _serialize_xml(h_root)

            # Footer default
            if plan.footer_action == "keep":
                p_path = resolved_hf[idx]["ftr_default"]
                if p_path and p_path not in synced_parts:
                    _sync_hf_part_fonts_stdlib(p_path, entries, preset)
                    synced_parts.add(p_path)
            elif plan.footer_action == "clear":
                f_path = _ensure_own_hf_part(sec, sections, "footer", "default", entries, rels_root, ct_root)
                entries[f_path] = _serialize_xml(_make_empty_hf_root("footer"))
                if not plan.different_first_page:
                    fp_f_path = resolved_hf[idx]["ftr_first"]
                    if fp_f_path:
                        fp_own = _ensure_own_hf_part(sec, sections, "footer", "first", entries, rels_root, ct_root)
                        entries[fp_own] = _serialize_xml(_make_empty_hf_root("footer"))
            else:  # "write"
                f_path = _ensure_own_hf_part(sec, sections, "footer", "default", entries, rels_root, ct_root)
                f_root = _populate_hf_root_stdlib(
                    kind="footer",
                    left_text=eff_footer_left,
                    right_text="",
                    pn_slot=plan.footer_pn_slot,
                    preset=preset,
                    printable_cm=sec_printable,
                    use_section_pages=plan.use_section_pages,
                    show_total_pages=plan.show_total_pages,
                )
                entries[f_path] = _serialize_xml(f_root)

    entries["word/document.xml"] = _serialize_xml(doc_root)
    if styles_root is not None:
        entries["word/styles.xml"] = _serialize_xml(styles_root)

    ET.register_namespace("", REL_NS)
    entries["word/_rels/document.xml.rels"] = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)
    ET.register_namespace("", CT_NS)
    entries["[Content_Types].xml"] = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

    os.makedirs(os.path.dirname(out_abs), exist_ok=True)
    tmp_out = out_abs + ".tmp"
    with zipfile.ZipFile(tmp_out, "w", compression=zipfile.ZIP_DEFLATED) as zf_out:
        for name, data in entries.items():
            zf_out.writestr(name, data)
    shutil.move(tmp_out, out_abs)

    stats["audit"] = audit_docx_stdlib(out_abs)
    return stats
