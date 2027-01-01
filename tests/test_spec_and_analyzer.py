"""
test_spec_and_analyzer.py
=========================
Kiểm thử `report_spec.py`, `doc_analyzer.py` và `ooxml_audit.py`:
- Quy chuẩn mặc định vn-standard v1.0.0 & các cờ override
- CanonicalStyleRegistry với file lưu từ Microsoft Word tiếng Việt (u1, Mucluc1, Banghinhminhhoa, LiBang, Tiu...)
- Bộ nhận diện Heading 1–4, mục lớn không đánh số, chú thích, trang bìa và danh sách
"""

import os
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from doc_analyzer import (
    CanonicalStyleRegistry,
    compute_cover_section_margins_cm,
    detect_heading_level,
    is_caption_text,
    is_cover_location_date,
    is_frontmatter_heading_text,
    is_major_unnumbered_heading,
    is_non_indented_list_like,
)
from report_spec import (
    BASIC_COLORS,
    W_NS,
    apply_spec_overrides,
    get_preset,
    is_grayscale_hex,
    parse_margins,
)


def _w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def _make_p(text: str, *, bold: bool = False, style_id: str = None, is_list: bool = False) -> ET.Element:
    p = ET.Element(_w("p"))
    pPr = ET.SubElement(p, _w("pPr"))
    if style_id:
        ps = ET.SubElement(pPr, _w("pStyle"))
        ps.set(_w("val"), style_id)
    if is_list:
        ET.SubElement(pPr, _w("numPr"))
    r = ET.SubElement(p, _w("r"))
    if bold:
        rPr = ET.SubElement(r, _w("rPr"))
        ET.SubElement(rPr, _w("b"))
    t = ET.SubElement(r, _w("t"))
    t.text = text
    return p


class TestSpecAndAnalyzer(unittest.TestCase):
    def test_default_vn_standard_spec_v1(self):
        spec = get_preset("vn-standard")
        self.assertEqual(spec.name, "vn-standard")
        self.assertEqual(spec.printable_width_cm, 16.0)
        self.assertEqual(spec.printable_width_for_section(is_landscape=True), 24.7)
        self.assertEqual(spec.h1_align, "center")
        self.assertTrue(spec.h1_uppercase)
        self.assertFalse(spec.h1_bottom_border)
        self.assertTrue(spec.section_page_break)
        self.assertTrue(spec.auto_sections)
        self.assertFalse(spec.cover_border)
        self.assertEqual(spec.h4_size_pt, 13.0)
        self.assertFalse(spec.h4_bold)
        self.assertTrue(spec.h4_italic)
        self.assertTrue(spec.toc1_bold)
        self.assertEqual(spec.toc2_indent_cm, 0.5)
        self.assertEqual(spec.toc3_indent_cm, 1.0)
        self.assertFalse(spec.tof_italic)
        self.assertEqual(spec.table_text_align, "justify")
        self.assertEqual(spec.colors, BASIC_COLORS)

    def test_preset_aliases_and_reject_removed_legacy_presets(self):
        self.assertEqual(get_preset("vn").name, "vn-standard")
        self.assertEqual(get_preset("thesis").name, "vn-standard")
        for legacy in ("minimal", "modern", "vn-admin", "unknown"):
            with self.assertRaises(ValueError):
                get_preset(legacy)

    def test_spec_overrides_and_validation(self):
        base = get_preset()
        eff = apply_spec_overrides(
            base,
            font="Arial",
            size=12.0,
            line_spacing=1.5,
            margins=parse_margins("2,2,2.5,2"),
            h1_align="left",
            h1_border=True,
            auto_sections=False,
            cover_border=True,
            page_number_style="nd30",
        )
        self.assertEqual(eff.font_body, "Arial")
        self.assertEqual(eff.font_heading, "Arial")
        self.assertEqual(eff.body_size_pt, 12.0)
        self.assertEqual(eff.h1_size_pt, 14.0)
        self.assertEqual(eff.h4_size_pt, 12.0)
        self.assertEqual(eff.h1_align, "left")
        self.assertTrue(eff.h1_bottom_border)
        self.assertFalse(eff.auto_sections)
        self.assertTrue(eff.cover_border)
        self.assertEqual(eff.page_number_pos, "header-center")
        self.assertEqual(eff.page_number_size_pt, 13.0)
        self.assertFalse(eff.page_number_italic)

        with self.assertRaises(ValueError):
            apply_spec_overrides(base, h1_align="right")
        with self.assertRaises(ValueError):
            parse_margins("2,2")
        with self.assertRaises(ValueError):
            apply_spec_overrides(base, size=4.0)

    def test_canonical_style_registry_vietnamese_word_ids(self):
        styles_xml = f"""
        <w:styles xmlns:w="{W_NS}">
          <w:style w:type="paragraph" w:default="1" w:styleId="Binhthng"><w:name w:val="Normal"/></w:style>
          <w:style w:type="paragraph" w:styleId="u1"><w:name w:val="heading 1"/></w:style>
          <w:style w:type="paragraph" w:styleId="u2"><w:name w:val="heading 2"/></w:style>
          <w:style w:type="paragraph" w:styleId="u3"><w:name w:val="heading 3"/></w:style>
          <w:style w:type="paragraph" w:styleId="u4"><w:name w:val="heading 4"/></w:style>
          <w:style w:type="paragraph" w:styleId="Tiu"><w:name w:val="Title"/></w:style>
          <w:style w:type="paragraph" w:styleId="Tiuphu"><w:name w:val="Subtitle"/></w:style>
          <w:style w:type="paragraph" w:styleId="Mucluc1"><w:name w:val="toc 1"/></w:style>
          <w:style w:type="paragraph" w:styleId="Banghinhminhhoa"><w:name w:val="table of figures"/></w:style>
          <w:style w:type="paragraph" w:styleId="Duudong"><w:name w:val="List Bullet"/></w:style>
          <w:style w:type="table" w:styleId="LiBang"><w:name w:val="Table Grid"/></w:style>
        </w:styles>
        """
        reg = CanonicalStyleRegistry(ET.fromstring(styles_xml), W_NS)
        self.assertEqual(reg.style_id_for_canonical("heading 1"), "u1")
        self.assertEqual(reg.style_id_for_canonical("heading 4"), "u4")
        self.assertEqual(reg.style_id_for_canonical("toc 1"), "Mucluc1")
        self.assertEqual(reg.style_id_for_canonical("table of figures"), "Banghinhminhhoa")
        self.assertEqual(reg.heading_level_for_style("u1"), 1)
        self.assertEqual(reg.heading_level_for_style("u4"), 4)
        self.assertTrue(reg.is_title_or_subtitle("Tiu"))
        self.assertTrue(reg.is_title_or_subtitle("Tiuphu"))
        self.assertTrue(reg.is_list_style("Duudong"))
        self.assertTrue(reg.is_table_of_figures_style("Banghinhminhhoa"))
        self.assertTrue(reg.table_style_has_borders("LiBang"))

    def test_heading_1_to_4_detection_and_guards(self):
        reg = CanonicalStyleRegistry()
        self.assertEqual(detect_heading_level(_make_p("CHƯƠNG 1: TỔNG QUAN", bold=True), reg), 1)
        self.assertEqual(detect_heading_level(_make_p("PHẦN II. PHƯƠNG PHÁP", bold=True), reg), 1)
        self.assertEqual(detect_heading_level(_make_p("I. Đặt vấn đề", bold=True), reg), 1)
        self.assertEqual(detect_heading_level(_make_p("A. Khung phân tích", bold=True), reg), 1)
        self.assertEqual(detect_heading_level(_make_p("1. Tổng quan hệ thống", bold=True), reg), 1)
        self.assertEqual(detect_heading_level(_make_p("1.1. Mục tiêu nghiên cứu", bold=True), reg), 2)
        self.assertEqual(detect_heading_level(_make_p("1.1.1. Khung pháp lý", bold=True), reg), 3)
        self.assertEqual(detect_heading_level(_make_p("1.1.1.1. Quy định chi tiết", bold=True), reg), 4)

        # Guards: không nhận nhầm văn xuôi, chú thích, danh sách, hoặc không in đậm
        self.assertIsNone(detect_heading_level(_make_p("1. Tổng quan hệ thống", bold=False), reg))
        self.assertIsNone(detect_heading_level(_make_p("Bảng 1. Số liệu thống kê", bold=True), reg))
        self.assertIsNone(detect_heading_level(_make_p("Hình 2. Sơ đồ khối", bold=True), reg))
        self.assertIsNone(detect_heading_level(_make_p("1. Nội dung danh sách", bold=True, is_list=True), reg))
        self.assertIsNone(detect_heading_level(_make_p("1. Kết thúc bằng dấu hai chấm:", bold=True), reg))
        self.assertIsNone(
            detect_heading_level(
                _make_p(
                    "1. Đây là một đoạn văn xuôi rất dài mô tả chi tiết bối cảnh thực hiện dự án và không phải là tiêu đề mục lớn.",
                    bold=True,
                ),
                reg,
            )
        )

    def test_text_heuristics_and_cover_margins(self):
        self.assertTrue(is_cover_location_date("Hà Nội, tháng 12 năm 2026"))
        self.assertTrue(is_cover_location_date("TP. Hồ Chí Minh, ngày 05/03/2026"))
        self.assertFalse(is_cover_location_date("Ngày hoàn thành: 11/12/2026"))
        self.assertTrue(is_non_indented_list_like("[1] Chính phủ (2020)"))
        self.assertTrue(is_non_indented_list_like("- Mục gạch đầu dòng"))
        self.assertFalse(is_non_indented_list_like("Đây là văn xuôi bình thường."))
        self.assertTrue(is_caption_text("Bảng 1. Thông số kỹ thuật"))
        self.assertTrue(is_caption_text("Hình 2.1: Kiến trúc hệ thống"))
        self.assertFalse(is_caption_text("Bảng số liệu dưới đây tóm tắt các giá trị chuẩn."))
        self.assertTrue(is_frontmatter_heading_text("DANH MỤC BẢNG BIỂU"))
        self.assertFalse(is_frontmatter_heading_text("1. Mục lục hệ thống"))
        self.assertTrue(is_major_unnumbered_heading("TÀI LIỆU THAM KHẢO", is_all_bold=True))
        self.assertTrue(is_grayscale_hex("808080"))
        self.assertFalse(is_grayscale_hex("1F4E79"))

        spec = get_preset()
        t, b, l, r = compute_cover_section_margins_cm(
            spec, "page", {"top": 24.0, "bottom": 24.0, "left": 24.0, "right": 24.0}
        )
        self.assertEqual(l, r)
        self.assertEqual(l, 2.5)
        self.assertLess(b, spec.margin_bottom_cm)
        self.assertLess(t, spec.margin_top_cm)


if __name__ == "__main__":
    unittest.main(verbosity=2)
