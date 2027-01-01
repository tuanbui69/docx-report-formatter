"""
ooxml_audit.py
==============
Lõi phân tích cấu trúc (`inspect_docx`) và kiểm định chất lượng (`audit_docx`)
thuần Python (0 phụ thuộc ngoài, đọc trực tiếp ZIP/OOXML).

Dùng chung duy nhất cho cả hai backend (`python-docx` và `stdlib`) để đảm bảo
schema JSON và bộ luật kiểm định đồng nhất 100% ở mọi môi trường (AI Agent & AI Web).
"""

import os
import xml.etree.ElementTree as ET
import zipfile
from typing import Any, Dict, List, Optional, Sequence, Tuple

from doc_analyzer import (
    CanonicalStyleRegistry,
    detect_heading_level,
    extract_paragraph_text,
    get_body_sections_and_maps,
    get_p_style_id,
    get_sect_pg_num_type_el,
    inspect_hf_element_stats,
    paragraph_effective_jc,
    paragraph_is_list,
    plan_auto_section_splits,
    section_is_landscape_el,
)
from report_spec import (
    R_NS,
    W_NS,
    WP_NS,
    cm_to_dxa,
    cm_to_emu,
    dxa_to_cm,
    resolve_opc_target,
)


def _w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def _read_docx_zip(docx_path: str) -> Dict[str, bytes]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        return {name: zf.read(name) for name in zf.namelist()}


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
    """Giải quyết đường dẫn Header/Footer hiệu lực (gồm cả kế thừa link_to_previous và trang chẵn)."""
    resolved: List[Dict[str, Optional[str]]] = []
    prev: Dict[str, Optional[str]] = {
        "hdr_default": None,
        "hdr_first": None,
        "hdr_even": None,
        "ftr_default": None,
        "ftr_first": None,
        "ftr_even": None,
    }
    r_id_attr = f"{{{R_NS}}}id"
    for sec in sections:
        cur = dict(prev)
        for href in sec.findall(_w("headerReference")):
            rtype = (href.get(_w("type")) or "default").lower()
            rid = href.get(r_id_attr) or ""
            if rtype == "default" and rid in rels_map:
                cur["hdr_default"] = rels_map[rid]
            elif rtype == "first" and rid in rels_map:
                cur["hdr_first"] = rels_map[rid]
            elif rtype == "even" and rid in rels_map:
                cur["hdr_even"] = rels_map[rid]
        for fref in sec.findall(_w("footerReference")):
            rtype = (fref.get(_w("type")) or "default").lower()
            rid = fref.get(r_id_attr) or ""
            if rtype == "default" and rid in rels_map:
                cur["ftr_default"] = rels_map[rid]
            elif rtype == "first" and rid in rels_map:
                cur["ftr_first"] = rels_map[rid]
            elif rtype == "even" and rid in rels_map:
                cur["ftr_even"] = rels_map[rid]
        resolved.append(cur)
        prev = cur
    return resolved


def _xml_on_off(el: Optional[ET.Element]) -> bool:
    if el is None:
        return False
    val = (el.get(_w("val")) or "true").strip().lower()
    return val not in ("0", "false", "off")


def _merge_hf_states(primary: str, secondary: str) -> str:
    if "custom" in (primary, secondary):
        return "custom"
    if "page_number_only" in (primary, secondary):
        return "page_number_only"
    return "empty"


def _inspect_hf_part_bytes(part_path: Optional[str], entries: Dict[str, bytes]) -> Tuple[str, bool, str]:
    if not part_path or part_path not in entries:
        return "empty", False, ""
    root = ET.fromstring(entries[part_path])
    return inspect_hf_element_stats(root, W_NS)


def _section_dimensions_cm(sectPr: ET.Element) -> Tuple[float, float, float, float, float, float]:
    """Trả về (page_w_cm, page_h_cm, top_cm, bottom_cm, left_cm, right_cm)."""
    pgSz = sectPr.find(_w("pgSz"))
    pgMar = sectPr.find(_w("pgMar"))
    pw_cm = round(dxa_to_cm(float(pgSz.get(_w("w")) or "0")), 2) if pgSz is not None else 0.0
    ph_cm = round(dxa_to_cm(float(pgSz.get(_w("h")) or "0")), 2) if pgSz is not None else 0.0
    mt_cm = round(dxa_to_cm(float(pgMar.get(_w("top")) or "0")), 2) if pgMar is not None else 0.0
    mb_cm = round(dxa_to_cm(float(pgMar.get(_w("bottom")) or "0")), 2) if pgMar is not None else 0.0
    ml_cm = round(dxa_to_cm(float(pgMar.get(_w("left")) or "0")), 2) if pgMar is not None else 0.0
    mr_cm = round(dxa_to_cm(float(pgMar.get(_w("right")) or "0")), 2) if pgMar is not None else 0.0
    return pw_cm, ph_cm, mt_cm, mb_cm, ml_cm, mr_cm


def _settings_has_update_fields(entries: Dict[str, bytes]) -> bool:
    raw = entries.get("word/settings.xml")
    if not raw:
        return False
    settings_root = ET.fromstring(raw)
    return _xml_on_off(settings_root.find(_w("updateFields")))


def _settings_has_even_and_odd_headers(entries: Dict[str, bytes]) -> bool:
    raw = entries.get("word/settings.xml")
    if not raw:
        return False
    settings_root = ET.fromstring(raw)
    return _xml_on_off(settings_root.find(_w("evenAndOddHeaders")))


def audit_docx(docx_path: str) -> Dict[str, Any]:
    """Kiểm tra lỗi cấu trúc file .docx (tràn bảng/ảnh, giãn chữ JUSTIFY, Heading 1–4, updateFields)."""
    abs_path = os.path.abspath(docx_path)
    entries = _read_docx_zip(abs_path)
    doc_root = ET.fromstring(entries["word/document.xml"])
    styles_root = ET.fromstring(entries["word/styles.xml"]) if "word/styles.xml" in entries else None
    style_reg = CanonicalStyleRegistry(styles_root, W_NS)

    body = doc_root.find(_w("body"))
    sections, p_sec_map, tbl_sec_map = get_body_sections_and_maps(body, W_NS)

    sections_info: List[Dict[str, Any]] = []
    sec_printable_cms: List[float] = []
    sec_printable_dxas: List[int] = []
    for idx, sec in enumerate(sections):
        pw_cm, ph_cm, _, _, ml_cm, mr_cm = _section_dimensions_cm(sec)
        printable_cm = round(pw_cm - ml_cm - mr_cm, 2)
        sec_printable_cms.append(printable_cm)
        sec_printable_dxas.append(cm_to_dxa(printable_cm))
        sections_info.append({
            "section": idx,
            "orientation": "landscape" if section_is_landscape_el(sec, W_NS) else "portrait",
            "page_cm": f"{pw_cm}x{ph_cm}",
            "printable_cm": printable_cm,
        })

    justify_newlines = 0
    heading_counts = {"Heading 1": 0, "Heading 2": 0, "Heading 3": 0, "Heading 4": 0}
    oversized_images = 0
    wp_extent_tag = f"{{{WP_NS}}}extent"

    for p_el in body.findall(_w("p")):
        sid = get_p_style_id(p_el, W_NS)
        hlvl = style_reg.heading_level_for_style(sid)
        if hlvl in (1, 2, 3, 4):
            heading_counts[f"Heading {hlvl}"] += 1

        jc = paragraph_effective_jc(p_el, style_reg, W_NS)
        if jc == "both":
            has_br = any(
                (br.get(_w("type")) or "textWrapping") in ("textWrapping", "")
                for br in p_el.findall(f".//{_w('br')}")
            )
            txt = extract_paragraph_text(p_el, W_NS)
            if "\n" in txt or has_br:
                justify_newlines += 1

        sec_idx = p_sec_map.get(p_el, max(0, len(sec_printable_cms) - 1))
        sec_p_cm = sec_printable_cms[sec_idx] if sec_idx < len(sec_printable_cms) else 16.0
        max_emu = cm_to_emu(sec_p_cm)
        for ext in p_el.findall(f".//{wp_extent_tag}"):
            try:
                if int(ext.get("cx") or "0") > max_emu + 18000:
                    oversized_images += 1
            except ValueError:
                pass

    overflow_tables = 0
    tables = body.findall(_w("tbl"))
    for tbl in tables:
        sec_idx = tbl_sec_map.get(tbl, max(0, len(sec_printable_dxas) - 1))
        sec_dxa = sec_printable_dxas[sec_idx] if sec_idx < len(sec_printable_dxas) else 0
        tblPr = tbl.find(_w("tblPr"))
        tblW = tblPr.find(_w("tblW")) if tblPr is not None else None
        if tblW is not None and tblW.get(_w("type")) == "dxa" and sec_dxa > 0:
            try:
                if int(tblW.get(_w("w")) or "0") > sec_dxa + 60:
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
        "update_fields_enabled": _settings_has_update_fields(entries),
        "issues": issues,
        "passed": len(issues) == 0,
    }


def inspect_docx(docx_path: str, engine_label: str = "ooxml") -> Dict[str, Any]:
    """Phân tích cấu trúc tổng thể của file .docx (không sửa file), trả JSON đồng nhất 100%."""
    abs_path = os.path.abspath(docx_path)
    entries = _read_docx_zip(abs_path)
    doc_root = ET.fromstring(entries["word/document.xml"])
    styles_root = ET.fromstring(entries["word/styles.xml"]) if "word/styles.xml" in entries else None
    style_reg = CanonicalStyleRegistry(styles_root, W_NS)
    rels_map = _parse_rels_map(entries)

    body = doc_root.find(_w("body"))
    sections, _, _ = get_body_sections_and_maps(body, W_NS)
    hf_paths = _resolve_sections_hf_paths(sections, rels_map)
    even_and_odd = _settings_has_even_and_odd_headers(entries)

    sections_detail: List[Dict[str, Any]] = []
    has_existing_headers = False
    has_existing_footers = False
    for idx, sec in enumerate(sections):
        pw_cm, ph_cm, mt_cm, mb_cm, ml_cm, mr_cm = _section_dimensions_cm(sec)
        diff_first = _xml_on_off(sec.find(_w("titlePg")))
        pg_fmt, pg_start = get_sect_pg_num_type_el(sec, W_NS)
        pg_num_info = {"fmt": pg_fmt, "start": pg_start} if (pg_fmt is not None or pg_start is not None) else None

        h_state, h_has_pg, h_preview = _inspect_hf_part_bytes(hf_paths[idx]["hdr_default"], entries)
        f_state, f_has_pg, f_preview = _inspect_hf_part_bytes(hf_paths[idx]["ftr_default"], entries)
        if even_and_odd:
            eh_state, eh_has_pg, eh_preview = _inspect_hf_part_bytes(hf_paths[idx]["hdr_even"], entries)
            ef_state, ef_has_pg, ef_preview = _inspect_hf_part_bytes(hf_paths[idx]["ftr_even"], entries)
            h_state = _merge_hf_states(h_state, eh_state)
            f_state = _merge_hf_states(f_state, ef_state)
            h_has_pg = bool(h_has_pg or eh_has_pg)
            f_has_pg = bool(f_has_pg or ef_has_pg)
            h_preview = h_preview or eh_preview
            f_preview = f_preview or ef_preview
        if h_state != "empty":
            has_existing_headers = True
        if f_state != "empty":
            has_existing_footers = True

        sections_detail.append({
            "section": idx,
            "orientation": "landscape" if section_is_landscape_el(sec, W_NS) else "portrait",
            "page_cm": f"{pw_cm}x{ph_cm}",
            "printable_cm": round(pw_cm - ml_cm - mr_cm, 2),
            "margins_cm": {"top": mt_cm, "bottom": mb_cm, "left": ml_cm, "right": mr_cm},
            "has_pg_borders": sec.find(_w("pgBorders")) is not None,
            "different_first_page": diff_first,
            "pg_num_type": pg_num_info,
            "header_state": h_state,
            "footer_state": f_state,
            "has_page_number_field": bool(h_has_pg or f_has_pg),
            "header_preview": h_preview,
            "footer_preview": f_preview,
        })

    fonts_used = set()
    heading_styles = {"Heading 1": 0, "Heading 2": 0, "Heading 3": 0, "Heading 4": 0}
    detected_headings = 0
    sample_headings: List[str] = []
    title_count = 0
    list_count = 0
    non_empty_paras = 0

    body_paras = body.findall(_w("p"))
    for p_el in body_paras:
        txt = extract_paragraph_text(p_el, W_NS).strip()
        sid = get_p_style_id(p_el, W_NS)
        if txt:
            non_empty_paras += 1
        if style_reg.is_title_or_subtitle(sid):
            title_count += 1
        if paragraph_is_list(p_el, style_reg, W_NS):
            list_count += 1

        hlvl_style = style_reg.heading_level_for_style(sid)
        if hlvl_style in (1, 2, 3, 4):
            heading_styles[f"Heading {hlvl_style}"] += 1

        hlvl = detect_heading_level(p_el, style_reg, detect_headings=True, w_ns=W_NS)
        if hlvl in (1, 2, 3, 4):
            detected_headings += 1
            if len(sample_headings) < 8:
                sample_headings.append(f"H{hlvl}: {txt[:70]}")

        for r in p_el.findall(f".//{_w('r')}"):
            rPr = r.find(_w("rPr"))
            rFonts = rPr.find(_w("rFonts")) if rPr is not None else None
            if rFonts is not None:
                fname = rFonts.get(_w("ascii")) or rFonts.get(_w("hAnsi"))
                if fname:
                    fonts_used.add(fname)

    splits = plan_auto_section_splits(body, style_reg, detect_headings=True, w_ns=W_NS)
    audit = audit_docx(abs_path)

    return {
        "file": abs_path,
        "engine": engine_label,
        "sections": sections_detail,
        "fonts_used": sorted(fonts_used),
        "paragraph_stats": {
            "total": len(body_paras),
            "non_empty": non_empty_paras,
            "heading_styles": heading_styles,
            "detected_headings": detected_headings,
            "title_subtitle": title_count,
            "list_paragraphs": list_count,
        },
        "sample_headings": sample_headings,
        "tables_total": audit["tables_total"],
        "has_existing_headers": has_existing_headers,
        "has_existing_footers": has_existing_footers,
        "update_fields_enabled": audit["update_fields_enabled"],
        "planned_auto_splits": [
            {"kind": sp.kind, "source_section": sp.source_section, "body_index": sp.body_child_index}
            for sp in splits
        ],
        "suggested_preset": "vn-standard",
        "issues": audit["issues"],
    }
