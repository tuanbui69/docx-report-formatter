"""
test_auto_sections_and_paging.py
================================
Kiểm thử tính năng tự động tách Section an toàn (`--auto-sections`), tính idempotent,
đánh số trang La Mã/Ả Rập, mẫu `vn-footer` / `nd30` / `thesis`, 6 vị trí, 5 định dạng,
bảo toàn Header/Footer tùy chỉnh và lưu nguyên tử (`--in-place`) trên cả 2 engine.
"""

import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import docx
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Pt

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from doc_analyzer import extract_paragraph_text
from format_docx import inspect_docx, reformat_docx
from report_spec import SECTPR_ORDER, W_NS, apply_spec_overrides, get_preset
from backend_docx import set_xml_child_ordered


def _w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def _all_nonempty_texts(docx_path: Path):
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    body = root.find(_w("body"))
    out = []
    for p in body.findall(_w("p")):
        t = extract_paragraph_text(p, W_NS).strip()
        if t:
            out.append(t)
    return out


class TestAutoSectionsAndPaging(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix="docx_fmt_sec_")
        self.tmp_dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _build_single_section_real_report(self, path: Path, with_page_breaks: bool = True, with_border: bool = True) -> Path:
        """Tạo báo cáo thực tế phổ biến: toàn bộ Bìa + Mục lục + Nội dung dồn chung vào 1 section."""
        doc = docx.Document()
        if with_border:
            set_xml_child_ordered(
                doc.sections[0]._sectPr,
                parse_xml(
                    f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
                    f'<w:top w:val="double" w:sz="12" w:space="24" w:color="1F4E79"/>'
                    f'<w:left w:val="double" w:sz="12" w:space="24" w:color="1F4E79"/>'
                    f'<w:bottom w:val="double" w:sz="12" w:space="24" w:color="1F4E79"/>'
                    f'<w:right w:val="double" w:sz="12" w:space="24" w:color="1F4E79"/>'
                    f'</w:pgBorders>'
                ),
                "pgBorders",
                SECTPR_ORDER,
            )

        p1 = doc.add_paragraph(style="Title")
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.add_run("BÁO CÁO ĐỒ ÁN MÔN HỌC")
        p2 = doc.add_paragraph("Hà Nội, tháng 12 năm 2026")
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if with_page_breaks:
            p2.add_run().add_break(docx.enum.text.WD_BREAK.PAGE)

        p_ml = doc.add_paragraph()
        p_ml.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ml.add_run("MỤC LỤC").bold = True
        doc.add_paragraph("1. Giới thiệu ...... 1")

        p_dm = doc.add_paragraph()
        p_dm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_dm.add_run("DANH MỤC BẢNG BIỂU").bold = True
        p_dm_item = doc.add_paragraph("Bảng 1. Số liệu ...... 2")
        if with_page_breaks:
            p_dm_item.add_run().add_break(docx.enum.text.WD_BREAK.PAGE)

        p_h1 = doc.add_paragraph()
        p_h1.add_run("1. Tổng quan đề tài").bold = True
        doc.add_paragraph("Nội dung chương 1 trình bày chi tiết mục tiêu và phạm vi nghiên cứu.")

        p_h1_2 = doc.add_paragraph()
        p_h1_2.add_run("2. Kết quả thực nghiệm").bold = True
        doc.add_paragraph("Nội dung chương 2 phân tích số liệu thu thập được.")

        doc.save(str(path))
        return path

    def test_auto_split_1_section_cover_frontmatter_main_and_idempotent(self):
        for with_pb in (True, False):
            raw = self._build_single_section_real_report(
                self.tmp_dir / f"one_sec_pb{with_pb}.docx", with_page_breaks=with_pb, with_border=True
            )
            orig_texts = _all_nonempty_texts(raw)

            for engine in ("python-docx", "stdlib"):
                with self.subTest(with_pb=with_pb, engine=engine):
                    out = self.tmp_dir / f"split_pb{with_pb}_{engine}.docx"
                    stats = reformat_docx(str(raw), str(out), engine=engine)

                    self.assertEqual(stats["auto_section_splits"], 2)
                    self.assertEqual(stats["sections"], 3)
                    self.assertTrue(stats["audit"]["passed"])
                    # Bảo toàn 100% văn bản gốc
                    self.assertEqual(_all_nonempty_texts(out), orig_texts)

                    info = inspect_docx(str(out), engine=engine)
                    self.assertEqual(len(info["sections"]), 3)
                    # Sec 0: Cover có viền, ẩn số trang
                    self.assertTrue(info["sections"][0]["has_pg_borders"])
                    self.assertEqual(info["sections"][0]["footer_state"], "empty")
                    # Sec 1: Tiền nội dung không viền bìa, đánh số La Mã từ i
                    self.assertFalse(info["sections"][1]["has_pg_borders"])
                    self.assertEqual(info["sections"][1]["pg_num_type"], {"fmt": "lowerRoman", "start": 1})
                    self.assertEqual(info["sections"][1]["footer_state"], "page_number_only")
                    # Sec 2: Nội dung chính không viền bìa, đánh số Ả Rập từ 1
                    self.assertFalse(info["sections"][2]["has_pg_borders"])
                    self.assertEqual(info["sections"][2]["pg_num_type"], {"fmt": "decimal", "start": 1})
                    self.assertEqual(info["sections"][2]["footer_state"], "page_number_only")

                    # Chạy lại lần 2 phải idempotent tuyệt đối (0 split mới)
                    out2 = self.tmp_dir / f"split_pb{with_pb}_{engine}_run2.docx"
                    stats2 = reformat_docx(str(out), str(out2), engine=engine)
                    self.assertEqual(stats2["auto_section_splits"], 0)
                    self.assertEqual(stats2["sections"], 3)
                    self.assertEqual(_all_nonempty_texts(out2), orig_texts)

    def test_no_auto_sections_preserves_single_section(self):
        raw = self._build_single_section_real_report(self.tmp_dir / "no_split.docx", with_page_breaks=True)
        spec = apply_spec_overrides(get_preset(), auto_sections=False)
        for engine in ("python-docx", "stdlib"):
            with self.subTest(engine=engine):
                out = self.tmp_dir / f"no_split_{engine}.docx"
                stats = reformat_docx(str(raw), str(out), preset_obj=spec, engine=engine)
                self.assertEqual(stats["auto_section_splits"], 0)
                self.assertEqual(stats["sections"], 1)
                info = inspect_docx(str(out), engine=engine)
                self.assertTrue(info["sections"][0]["different_first_page"])

    def test_page_number_styles_nd30_thesis_and_custom_hf_preservation(self):
        raw = self.tmp_dir / "paging.docx"
        doc = docx.Document()
        doc.sections[0].header.paragraphs[0].text = "Tài liệu nội bộ — Công ty ABC"
        p = doc.add_paragraph()
        p.add_run("1. Nội dung chính").bold = True
        doc.add_paragraph("Đoạn văn mẫu phục vụ kiểm thử đánh số trang và bảo toàn Header.")
        doc.save(str(raw))

        for engine in ("python-docx", "stdlib"):
            with self.subTest(mode="nd30_conflict", engine=engine):
                out = self.tmp_dir / f"nd30_warn_{engine}.docx"
                spec = apply_spec_overrides(get_preset(), page_number_style="nd30")
                stats = reformat_docx(str(raw), str(out), preset_obj=spec, engine=engine)
                # Không ghi đè Header tùy chỉnh nếu chưa bật --force-page-numbers
                self.assertTrue(any("Header tùy chỉnh" in w for w in stats["warnings"]))
                info = inspect_docx(str(out), engine=engine)
                self.assertEqual(info["sections"][0]["header_state"], "custom")
                self.assertIn("Tài liệu nội bộ", info["sections"][0]["header_preview"])

            with self.subTest(mode="nd30_force", engine=engine):
                out = self.tmp_dir / f"nd30_force_{engine}.docx"
                spec = apply_spec_overrides(get_preset(), page_number_style="nd30")
                reformat_docx(str(raw), str(out), preset_obj=spec, engine=engine, force_page_numbers=True)
                info = inspect_docx(str(out), engine=engine)
                self.assertEqual(info["sections"][0]["header_state"], "page_number_only")
                self.assertTrue(info["sections"][0]["different_first_page"])

            with self.subTest(mode="thesis_dash_in_place", engine=engine):
                copy_raw = self.tmp_dir / f"in_place_{engine}.docx"
                copy_raw.write_bytes(raw.read_bytes())
                spec = apply_spec_overrides(
                    get_preset(),
                    page_number_style="thesis",
                    page_number_format="dash",
                )
                stats = reformat_docx(str(copy_raw), preset_obj=spec, engine=engine, in_place=True)
                self.assertEqual(Path(stats["output"]).resolve(), copy_raw.resolve())
                info = inspect_docx(str(copy_raw), engine=engine)
                self.assertEqual(info["sections"][0]["footer_state"], "page_number_only")
                self.assertEqual(info["sections"][0]["header_state"], "custom")

    def test_page_start_section_out_of_range_raises(self):
        raw = self.tmp_dir / "small.docx"
        doc = docx.Document()
        doc.add_paragraph("Một đoạn ngắn.")
        doc.save(str(raw))
        spec = apply_spec_overrides(get_preset(), page_start_section=5)
        for engine in ("python-docx", "stdlib"):
            with self.assertRaises(ValueError):
                reformat_docx(str(raw), str(self.tmp_dir / f"err_{engine}.docx"), preset_obj=spec, engine=engine)

    def test_multi_section_chapter1_not_misclassified_as_cover(self):
        """Section 0 chứa Chương 1 (<=25 đoạn, không có tín hiệu bìa) không được coi là trang bìa."""
        raw = self.tmp_dir / "two_chapters.docx"
        doc = docx.Document()
        p1 = doc.add_paragraph()
        p1.add_run("Chương 1: Giới thiệu tổng quan").bold = True
        doc.add_paragraph("Đoạn mở đầu của chương 1 trình bày mục tiêu hệ thống.")
        doc.add_paragraph("Đoạn tiếp theo của chương 1 mô tả phạm vi triển khai.")

        doc.add_section(WD_SECTION.NEW_PAGE)
        p2 = doc.add_paragraph()
        p2.add_run("Chương 2: Thiết kế chi tiết").bold = True
        doc.add_paragraph("Nội dung chương 2 trình bày kiến trúc phân tầng.")
        doc.save(str(raw))

        for engine in ("python-docx", "stdlib"):
            with self.subTest(engine=engine):
                out = self.tmp_dir / f"two_chapters_{engine}.docx"
                stats = reformat_docx(str(raw), str(out), engine=engine)
                self.assertTrue(stats["audit"]["passed"], stats["audit"]["issues"])
                self.assertEqual(stats["audit"]["headings"]["Heading 1"], 2)
                info = inspect_docx(str(out), engine=engine)
                self.assertEqual(len(info["sections"]), 2)
                self.assertEqual(info["sections"][0]["footer_state"], "page_number_only")
                self.assertEqual(info["sections"][0]["pg_num_type"], {"fmt": "decimal", "start": 1})
                self.assertEqual(info["sections"][1]["footer_state"], "page_number_only")

    def test_auto_split_preserves_custom_hf_in_keep_and_auto_modes(self):
        """Tách section tự động phải giữ Header/Footer tùy chỉnh và titlePg cho các section mới."""
        raw = self._build_single_section_real_report(self.tmp_dir / "keep_hf_split.docx", with_page_breaks=True)
        doc = docx.Document(str(raw))
        sec0 = doc.sections[0]
        sec0.different_first_page_header_footer = True
        sec0.header.paragraphs[0].text = "Tài liệu nội bộ ABC"
        sec0.first_page_header.paragraphs[0].text = "Tiêu đề bìa riêng"
        doc.save(str(raw))

        for engine in ("python-docx", "stdlib"):
            with self.subTest(mode="keep", engine=engine):
                out_keep = self.tmp_dir / f"keep_hf_split_{engine}.docx"
                stats_k = reformat_docx(str(raw), str(out_keep), engine=engine, header_mode="keep")
                self.assertEqual(stats_k["auto_section_splits"], 2)
                self.assertEqual(stats_k["sections"], 3)
                info_k = inspect_docx(str(out_keep), engine=engine)
                self.assertTrue(info_k["sections"][0]["different_first_page"])
                self.assertFalse(info_k["sections"][1]["different_first_page"])
                self.assertFalse(info_k["sections"][2]["different_first_page"])
                for s_idx in range(3):
                    self.assertEqual(info_k["sections"][s_idx]["header_state"], "custom")
                    self.assertIn("Tài liệu nội bộ ABC", info_k["sections"][s_idx]["header_preview"])

            with self.subTest(mode="auto", engine=engine):
                out_auto = self.tmp_dir / f"auto_hf_split_{engine}.docx"
                stats_a = reformat_docx(str(raw), str(out_auto), engine=engine, header_mode="auto")
                self.assertEqual(stats_a["auto_section_splits"], 2)
                info_a = inspect_docx(str(out_auto), engine=engine)
                self.assertTrue(info_a["sections"][0]["different_first_page"])
                self.assertFalse(info_a["sections"][1]["different_first_page"])
                self.assertFalse(info_a["sections"][2]["different_first_page"])
                for s_idx in (1, 2):
                    self.assertEqual(info_a["sections"][s_idx]["header_state"], "custom")
                    self.assertIn("Tài liệu nội bộ ABC", info_a["sections"][s_idx]["header_preview"])

    def test_subsequent_section_different_first_page_preserved_in_auto_mode(self):
        """Section sau có titlePg=True và Header trang đầu tùy chỉnh phải được bảo toàn ở chế độ auto."""
        raw = self.tmp_dir / "sec1_titlepg.docx"
        doc = docx.Document()
        p1 = doc.add_paragraph()
        p1.add_run("Chương 1: Mở đầu").bold = True
        doc.add_paragraph("Nội dung chương 1.")

        sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
        sec1.different_first_page_header_footer = True
        sec1.first_page_header.is_linked_to_previous = False
        sec1.first_page_header.paragraphs[0].text = "Header trang đầu Chương 2"
        sec1.header.is_linked_to_previous = False
        sec1.header.paragraphs[0].text = "Header mặc định Chương 2"
        p2 = doc.add_paragraph()
        p2.add_run("Chương 2: Triển khai").bold = True
        doc.add_paragraph("Nội dung chương 2.")
        doc.save(str(raw))

        for engine in ("python-docx", "stdlib"):
            with self.subTest(skip_mode="auto", engine=engine):
                out = self.tmp_dir / f"sec1_titlepg_auto_{engine}.docx"
                reformat_docx(str(raw), str(out), engine=engine)
                info = inspect_docx(str(out), engine=engine)
                self.assertTrue(info["sections"][1]["different_first_page"])
                out_doc = docx.Document(str(out))
                self.assertIn("Header trang đầu Chương 2", out_doc.sections[1].first_page_header.paragraphs[0].text)

            with self.subTest(skip_mode="never", engine=engine):
                out_never = self.tmp_dir / f"sec1_titlepg_never_{engine}.docx"
                reformat_docx(str(raw), str(out_never), engine=engine, skip_first_page_hf="never")
                info_n = inspect_docx(str(out_never), engine=engine)
                self.assertFalse(info_n["sections"][1]["different_first_page"])

    def test_even_and_odd_headers_clear_and_write_both_engines(self):
        """Khi bật evenAndOddHeaders, xóa hoặc ghi số trang phải áp dụng cho cả part trang chẵn."""
        raw = self.tmp_dir / "even_odd.docx"
        doc = docx.Document()
        doc.settings.odd_and_even_pages_header_footer = True
        sec = doc.sections[0]
        sec.header.is_linked_to_previous = False
        sec.header.paragraphs[0].text = "Header trang lẻ"
        sec.even_page_header.is_linked_to_previous = False
        sec.even_page_header.paragraphs[0].text = "Header trang chẵn"
        sec.footer.is_linked_to_previous = False
        sec.footer.paragraphs[0].text = ""
        sec.even_page_footer.is_linked_to_previous = False
        sec.even_page_footer.paragraphs[0].text = ""
        doc.add_paragraph("Đoạn văn kiểm thử Header/Footer trang chẵn và lẻ.")
        doc.save(str(raw))

        for engine in ("python-docx", "stdlib"):
            with self.subTest(mode="no_header_write_footer", engine=engine):
                out = self.tmp_dir / f"even_odd_no_hdr_{engine}.docx"
                reformat_docx(str(raw), str(out), engine=engine, no_header=True)
                info = inspect_docx(str(out), engine=engine)
                self.assertEqual(info["sections"][0]["header_state"], "empty")
                self.assertEqual(info["sections"][0]["footer_state"], "page_number_only")

                out_doc = docx.Document(str(out))
                # Vẫn giữ bật evenAndOddHeaders, chỉ xóa Header và ghi Footer cho cả lẻ & chẵn
                self.assertTrue(out_doc.settings.odd_and_even_pages_header_footer)
                self.assertEqual(out_doc.sections[0].header.paragraphs[0].text.strip(), "")
                self.assertEqual(out_doc.sections[0].even_page_header.paragraphs[0].text.strip(), "")
                # Cả Footer lẻ và Footer chẵn đều có field PAGE
                self.assertIn("PAGE", out_doc.sections[0].footer._element.xml)
                self.assertIn("PAGE", out_doc.sections[0].even_page_footer._element.xml)

            with self.subTest(mode="header_mode_none", engine=engine):
                out_none = self.tmp_dir / f"even_odd_none_{engine}.docx"
                reformat_docx(str(raw), str(out_none), engine=engine, header_mode="none")
                info_n = inspect_docx(str(out_none), engine=engine)
                self.assertEqual(info_n["sections"][0]["header_state"], "empty")
                self.assertEqual(info_n["sections"][0]["footer_state"], "empty")
                out_doc_n = docx.Document(str(out_none))
                self.assertEqual(out_doc_n.sections[0].even_page_header.paragraphs[0].text.strip(), "")
                self.assertEqual(out_doc_n.sections[0].even_page_footer.paragraphs[0].text.strip(), "")

    def test_auto_split_recognizes_toc_inside_sdt_content_control(self):
        """Mục lục nằm trong Content Control (<w:sdt>) phải được nhận diện để tách đúng 3 section."""
        raw = self.tmp_dir / "sdt_toc.docx"
        doc = docx.Document()
        p1 = doc.add_paragraph(style="Title")
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.add_run("BÁO CÁO ĐỒ ÁN")
        p2 = doc.add_paragraph("Hà Nội, tháng 12 năm 2026")
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER

        sdt_el = parse_xml(
            f'<w:sdt {nsdecls("w")}>'
            '<w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>MỤC LỤC</w:t></w:r></w:p></w:sdtContent>'
            '</w:sdt>'
        )
        doc.element.body.insert(len(list(doc.element.body)) - 1, sdt_el)

        p_h1 = doc.add_paragraph()
        p_h1.add_run("1. Mở đầu").bold = True
        doc.add_paragraph("Nội dung chương 1.")
        doc.save(str(raw))

        for engine in ("python-docx", "stdlib"):
            with self.subTest(engine=engine):
                out = self.tmp_dir / f"sdt_toc_{engine}.docx"
                stats = reformat_docx(str(raw), str(out), engine=engine)
                self.assertEqual(stats["auto_section_splits"], 2)
                self.assertEqual(stats["sections"], 3)
                info = inspect_docx(str(out), engine=engine)
                self.assertEqual(info["sections"][1]["pg_num_type"], {"fmt": "lowerRoman", "start": 1})
                self.assertEqual(info["sections"][2]["pg_num_type"], {"fmt": "decimal", "start": 1})

    def test_pg_borders_with_content_heading_not_misclassified_as_cover(self):
        """Section 0 có pgBorders nhưng chứa Heading 1 nội dung chính không được coi là trang bìa."""
        raw = self.tmp_dir / "border_chapter1.docx"
        doc = docx.Document()
        set_xml_child_ordered(
            doc.sections[0]._sectPr,
            parse_xml(
                f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
                '<w:top w:val="single" w:sz="4" w:space="24" w:color="000000"/>'
                '</w:pgBorders>'
            ),
            "pgBorders",
            SECTPR_ORDER,
        )
        p1 = doc.add_paragraph()
        p1.add_run("Chương 1: Tổng quan").bold = True
        doc.add_paragraph("Nội dung chương 1.")
        doc.add_section(WD_SECTION.NEW_PAGE)
        p2 = doc.add_paragraph()
        p2.add_run("Chương 2: Phương pháp").bold = True
        doc.add_paragraph("Nội dung chương 2.")
        doc.save(str(raw))

        for engine in ("python-docx", "stdlib"):
            with self.subTest(engine=engine):
                out = self.tmp_dir / f"border_ch1_{engine}.docx"
                stats = reformat_docx(str(raw), str(out), engine=engine)
                self.assertEqual(stats["audit"]["headings"]["Heading 1"], 2)
                info = inspect_docx(str(out), engine=engine)
                self.assertEqual(info["sections"][0]["pg_num_type"], {"fmt": "decimal", "start": 1})
                self.assertEqual(info["sections"][0]["footer_state"], "page_number_only")

    def test_shared_footer_part_detached_before_overwrite_both_engines(self):
        """Nếu default và first footer dùng 2 rId trỏ cùng word/footer1.xml, ghi default không được xóa first."""
        raw = self.tmp_dir / "shared_footer_part.docx"
        doc = docx.Document()
        doc.add_paragraph("Nội dung kiểm thử tách part dùng chung.")
        doc.save(str(raw))

        # Sửa trực tiếp ZIP để gắn rId100 (default) và rId101 (first) cùng trỏ tới ./footer1.xml
        with zipfile.ZipFile(raw, "r") as zin:
            entries = {n: zin.read(n) for n in zin.namelist()}

        ftr_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:ftr xmlns:w="{W_NS}"><w:p><w:r><w:t>Footer trang đầu gốc</w:t></w:r></w:p></w:ftr>'
        ).encode("utf-8")
        entries["word/footer1.xml"] = ftr_xml

        doc_root = ET.fromstring(entries["word/document.xml"])
        sectPr = doc_root.find(_w("body")).find(_w("sectPr"))
        r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        f_def = ET.Element(_w("footerReference"))
        f_def.set(_w("type"), "default")
        f_def.set(f"{{{r_ns}}}id", "rId100")
        f_fp = ET.Element(_w("footerReference"))
        f_fp.set(_w("type"), "first")
        f_fp.set(f"{{{r_ns}}}id", "rId101")
        sectPr.insert(0, f_fp)
        sectPr.insert(0, f_def)
        sectPr.append(ET.Element(_w("titlePg")))
        entries["word/document.xml"] = ET.tostring(doc_root, encoding="utf-8", xml_declaration=True)

        rels_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
        ftr_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
        rels_root = ET.fromstring(entries["word/_rels/document.xml.rels"])
        for rid in ("rId100", "rId101"):
            rel = ET.SubElement(rels_root, f"{{{rels_ns}}}Relationship")
            rel.set("Id", rid)
            rel.set("Type", ftr_rel)
            rel.set("Target", "./footer1.xml")
        entries["word/_rels/document.xml.rels"] = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)

        ct_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
        ct_root = ET.fromstring(entries["[Content_Types].xml"])
        ov = ET.SubElement(ct_root, f"{{{ct_ns}}}Override")
        ov.set("PartName", "/word/footer1.xml")
        ov.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml")
        entries["[Content_Types].xml"] = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

        with zipfile.ZipFile(raw, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for k, v in entries.items():
                zout.writestr(k, v)

        # Kiểm tra inspect_docx đọc đúng Target="./footer1.xml"
        pre_info = inspect_docx(str(raw))
        self.assertEqual(pre_info["sections"][0]["footer_state"], "custom")
        self.assertIn("Footer trang đầu gốc", pre_info["sections"][0]["footer_preview"])

        for engine in ("python-docx", "stdlib"):
            with self.subTest(engine=engine):
                out = self.tmp_dir / f"shared_footer_{engine}.docx"
                reformat_docx(str(raw), str(out), engine=engine, footer_left="Footer mặc định mới")
                out_doc = docx.Document(str(out))
                self.assertIn("Footer trang đầu gốc", out_doc.sections[0].first_page_footer.paragraphs[0].text)
                self.assertIn("Footer mặc định mới", out_doc.sections[0].footer.paragraphs[0].text)


if __name__ == "__main__":
    unittest.main(verbosity=2)
