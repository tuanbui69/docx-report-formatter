"""
test_formatter.py
=================
Kiểm thử toàn diện luồng tạo báo cáo mới (Markdown/JSON), chuẩn hóa file .docx lộn xộn,
kiểm tra bất biến cấu trúc OOXML và xuất PDF qua Microsoft Word COM.
"""

import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "scripts"
EXAMPLES_DIR = ROOT / "examples"
RESOURCES_DIR = ROOT / "resources"
sys.path.insert(0, str(SCRIPTS_DIR))

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt
from PIL import Image, ImageDraw

from build_report import build_report_from_dict, build_report_from_markdown
from docx_helpers import set_table_borders, set_table_fixed_widths
from export_and_verify import audit_docx, export_pdf_via_word_com, inspect_pdf_summary
from reformat_report import reformat_docx


class DocxReportFormatterTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = Path(tempfile.mkdtemp(prefix="docx_fmt_test_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def _create_wide_image(self, filename: str = "chart.png", width: int = 1600, height: int = 600) -> Path:
        img_path = self.tmp_dir / filename
        img = Image.new("RGB", (width, height), color=(240, 245, 252))
        draw = ImageDraw.Draw(img)
        draw.rectangle([40, 40, width - 40, height - 40], outline=(0, 32, 96), width=8)
        draw.line([(80, height - 100), (500, 220), (950, 320), (1450, 120)], fill=(15, 76, 129), width=10)
        img.save(img_path, dpi=(96, 96))
        return img_path

    def test_build_vn_standard_from_markdown_with_image(self) -> None:
        img_path = self._create_wide_image("system_chart.png")
        sample_md = (EXAMPLES_DIR / "sample_technical_report.md").read_text(encoding="utf-8")
        sample_md += f"\n\n![Biểu đồ hiệu năng thử nghiệm thực tế]({img_path.name})\n"
        md_file = self.tmp_dir / "report_with_img.md"
        md_file.write_text(sample_md, encoding="utf-8")

        out_docx = self.tmp_dir / "vn_standard_report.docx"
        build_report_from_markdown(str(md_file), str(out_docx), preset_name="vn-standard")
        self.assertTrue(out_docx.exists())

        audit = audit_docx(str(out_docx))
        self.assertTrue(audit["passed"], f"Audit failed: {audit['issues']}")
        self.assertEqual(audit["headings"]["Heading 1"], 4)
        self.assertGreaterEqual(audit["headings"]["Heading 2"], 5)
        self.assertGreaterEqual(audit["tables_total"], 6)

        # Kiểm tra trang bìa có viền kép và section 1 sạch viền
        doc = docx.Document(str(out_docx))
        self.assertEqual(len(doc.sections), 2)
        self.assertIsNotNone(doc.sections[0]._sectPr.find(qn("w:pgBorders")))
        self.assertIsNone(doc.sections[1]._sectPr.find(qn("w:pgBorders")))

        # Kiểm tra xuất PDF bằng Word COM và đọc tóm tắt PDF
        if sys.platform == "win32":
            out_pdf = self.tmp_dir / "vn_standard_report.pdf"
            ok = export_pdf_via_word_com(str(out_docx), str(out_pdf), update_docx=True)
            self.assertTrue(ok, "Word COM PDF export failed")
            summary = inspect_pdf_summary(str(out_pdf))
            self.assertIsNotNone(summary)
            self.assertGreaterEqual(summary["page_count"], 4)
            self.assertEqual(summary["blank_pages"], [], f"Phát hiện trang trắng: {summary['blank_pages']}")
            from pypdf import PdfReader
            reader = PdfReader(str(out_pdf))
            page1_text = (reader.pages[0].extract_text() or "").upper()
            page2_text = (reader.pages[1].extract_text() or "").upper()
            last_page_text = (reader.pages[-1].extract_text() or "").upper()
            self.assertIn("BÁO CÁO", page1_text)
            self.assertIn("MỤC LỤC", page2_text)
            # Xác nhận TOC đã được Word cập nhật số trang thật
            self.assertIn("TỔNG QUAN HỆ THỐNG", page2_text)
            # Xác nhận trang cuối hiển thị Trang X / X nhất quán
            content_pages = summary["page_count"] - 1
            self.assertIn(f"TRANG {content_pages} / {content_pages}", last_page_text)

    def test_build_modern_from_json(self) -> None:
        import json

        data = json.loads((EXAMPLES_DIR / "sample_report_config.json").read_text(encoding="utf-8"))
        out_docx = self.tmp_dir / "modern_report.docx"
        build_report_from_dict(data, str(out_docx), preset_name="modern")
        self.assertTrue(out_docx.exists())

        audit = audit_docx(str(out_docx))
        self.assertTrue(audit["passed"], f"Audit failed: {audit['issues']}")
        self.assertEqual(audit["sections"][-1]["printable_cm"], 16.6)
        self.assertEqual(audit["headings"]["Heading 1"], 3)

    def test_build_vn_admin_from_markdown(self) -> None:
        md_content = """---
title: "BÁO CÁO TỔNG KẾT CÔNG TÁC QUÝ IV NĂM 2026"
subtitle: "Về việc triển khai hệ thống quản lý chất lượng nội bộ"
organization: "TỔNG CÔNG TY CÔNG NGHỆ SỐ"
department: "PHÒNG KỸ THUẬT VÀ CHẤT LƯỢNG"
report_code: "Số: 128/BC-KTCL"
location: "Hà Nội"
date: "ngày 11 tháng 12 năm 2026"
preset: "vn-admin"
signature_left_title: "Người lập báo cáo"
signature_left_name: "Nguyễn Văn An"
signature_right_title: "Trưởng phòng"
signature_right_name: "Trần Thị Bình"
---

# Tình hình thực hiện nhiệm vụ

Trong quý IV, đơn vị đã hoàn thành toàn bộ các chỉ tiêu rà soát quy trình vận hành theo kế hoạch đề ra.

- Hoàn thiện bộ quy chuẩn định dạng tài liệu kỹ thuật.
- Đào tạo nội bộ cho 45 kỹ sư vận hành hệ thống.

# Kiến nghị và đề xuất

Đề nghị ban lãnh đạo phê duyệt mở rộng áp dụng quy chuẩn mới cho toàn bộ các dự án trong năm 2027.
"""
        md_file = self.tmp_dir / "admin.md"
        md_file.write_text(md_content, encoding="utf-8")
        out_docx = self.tmp_dir / "admin_report.docx"
        build_report_from_markdown(str(md_file), str(out_docx), preset_name="vn-admin")

        audit = audit_docx(str(out_docx))
        self.assertTrue(audit["passed"], f"Audit failed: {audit['issues']}")

    def test_reformat_messy_existing_docx(self) -> None:
        raw_path = self.tmp_dir / "messy_raw.docx"
        img_path = self._create_wide_image("wide_diagram.png", width=2000, height=800)

        doc = docx.Document()
        # Thiết lập sai khổ giấy Letter và lề lệch
        sec = doc.sections[0]
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Cm(1.0)
        sec.right_margin = Cm(1.0)

        # Tiêu đề trang bìa căn giữa cỡ lớn 18pt (cần bảo toàn cỡ chữ lớn)
        p_cov = doc.add_paragraph()
        p_cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_cov = p_cov.add_run("BÁO CÁO THỬ NGHIỆM HỆ THỐNG")
        r_cov.font.name = "Arial"
        r_cov.font.size = Pt(18)
        r_cov.font.bold = True

        # Tiêu đề gõ tay (in đậm, style Normal) -> cần được promote thành Heading 1 / Heading 2
        p_h1 = doc.add_paragraph()
        r_h1 = p_h1.add_run("1. GIỚI THIỆU TỔNG QUAN")
        r_h1.font.name = "Tahoma"
        r_h1.font.bold = True

        p_h2 = doc.add_paragraph()
        r_h2 = p_h2.add_run("1.1. Mục tiêu khảo sát")
        r_h2.font.name = "Arial"
        r_h2.font.bold = True

        # Đoạn JUSTIFY chứa \n (lỗi kéo dãn chữ kinh điển)
        p_bad = doc.add_paragraph()
        p_bad.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r_bad = p_bad.add_run("Dòng thứ nhất bị ngắt mềm gây giãn chữ.\nDòng thứ hai thuộc cùng đoạn văn.")
        r_bad.font.name = "Arial"
        r_bad.font.size = Pt(11)

        # Đoạn văn bắt đầu bằng "Bảng..." nhưng là văn xuôi (không phải caption Bảng 1.)
        p_prose_tbl = doc.add_paragraph("Bảng số liệu dưới đây tổng hợp kết quả đo đạc thực tế tại hiện trường.")

        # Ảnh quá khổ (21 cm > 16 cm) + Caption
        p_img = doc.add_paragraph()
        p_img.add_run().add_picture(str(img_path), width=Cm(21.0))
        p_cap = doc.add_paragraph("Hình 1. Sơ đồ tràn lề cần thu nhỏ")

        # Bảng dữ liệu tràn lề (21 cm)
        tbl = doc.add_table(rows=2, cols=3)
        set_table_fixed_widths(tbl, [3.0, 9.0, 9.0])
        tbl.cell(0, 0).text = "STT"
        tbl.cell(0, 1).text = "Hạng mục"
        tbl.cell(0, 2).text = "Giá trị"
        tbl.cell(1, 0).text = "1"
        tbl.cell(1, 1).text = "Tốc độ xử lý"
        tbl.cell(1, 2).text = "1250"

        # Bảng chữ ký không viền (phải giữ nguyên không viền)
        sig_tbl = doc.add_table(rows=1, cols=2)
        set_table_fixed_widths(sig_tbl, [8.0, 8.0])
        set_table_borders(sig_tbl, color_hex="FFFFFF", sz="0", val="none", inside_v=False)
        sig_tbl.cell(0, 0).text = "Người lập"
        sig_tbl.cell(0, 1).text = "Phê duyệt"

        doc.save(str(raw_path))

        out_path = self.tmp_dir / "messy_formatted.docx"
        stats = reformat_docx(str(raw_path), str(out_path), preset_name="vn-standard")

        self.assertGreaterEqual(stats["headings_promoted"], 2)
        self.assertEqual(stats["justified_splits"], 1)
        self.assertEqual(stats["captions_formatted"], 1)
        self.assertEqual(stats["images_resized"], 1)
        self.assertEqual(stats["tables_formatted"], 1)
        self.assertEqual(stats["layout_tables_preserved"], 1)

        audit = audit_docx(str(out_path))
        self.assertTrue(audit["passed"], f"Audit failed after reformat: {audit['issues']}")
        self.assertEqual(audit["sections"][0]["page_cm"], "21.0x29.7")
        self.assertEqual(audit["sections"][0]["printable_cm"], 16.0)

        reformatted_doc = docx.Document(str(out_path))
        # Kiểm tra cỡ chữ lớn trên trang bìa không bị thu nhỏ về 13pt
        self.assertEqual(reformatted_doc.paragraphs[0].runs[0].font.size, Pt(18))
        # Kiểm tra câu văn xuôi "Bảng số liệu..." vẫn căn đều chứ không bị biến thành caption căn giữa
        prose_p = next(p for p in reformatted_doc.paragraphs if "Bảng số liệu dưới đây" in p.text)
        self.assertEqual(prose_p.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
        # Kiểm tra bảng chữ ký vẫn không có viền
        sig_borders = reformatted_doc.tables[1]._tbl.tblPr.find(qn("w:tblBorders"))
        self.assertIsNotNone(sig_borders)
        self.assertEqual(sig_borders.find(qn("w:top")).get(qn("w:val")), "none")

    def test_resource_templates_build_cleanly(self) -> None:
        import json

        md_tpl = RESOURCES_DIR / "report_frontmatter_template.md"
        out_md_docx = self.tmp_dir / "tpl_md.docx"
        build_report_from_markdown(str(md_tpl), str(out_md_docx))
        self.assertTrue(audit_docx(str(out_md_docx))["passed"])

        json_tpl = RESOURCES_DIR / "report_json_template.json"
        data = json.loads(json_tpl.read_text(encoding="utf-8"))
        out_json_docx = self.tmp_dir / "tpl_json.docx"
        build_report_from_dict(data, str(out_json_docx))
        self.assertTrue(audit_docx(str(out_json_docx))["passed"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
