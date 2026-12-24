"""
test_formatter.py
=================
Kiểm thử toàn diện bộ định dạng tài liệu .docx (format_docx.py),
động cơ dự phòng thuần Python (stdlib_fallback.py), bảng màu cơ bản 4 màu & trung hòa màu nổi,
ngắt trang mục lớn (<w:pageBreakBefore/>), chú thích SEQ & TableofFigures, đánh số trang & Header/Footer
đa section (vn-footer, nd30, thesis, La Mã tiền nội dung cả khi không có trang bìa), bộ tạo file mẫu
(examples/create_sample_report.py), cơ chế đóng gói & cài đặt đa nền tảng (package_skill.py, install_skill.py, package_gemini_web.py).
"""

from dataclasses import fields
import json
import os
import shutil
import struct
import subprocess
import sys
import tempfile
import unittest
import zipfile
import zlib
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import docx
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

import reformat_report
from docx_helpers import SECTPR_ORDER, remove_xml_child, set_table_borders, set_table_fixed_widths, set_xml_child_ordered
from format_docx import audit_docx, inspect_docx, reformat_docx
from install_skill import resolve_target_roots, sync_skill_to_root
from package_gemini_web import BUNDLE_FILES, build_gemini_web_bundle
from package_skill import AGENT_BUNDLE_FILES, WEB_BUNDLE_FILES, build_agent_bundle, build_web_bundle
from report_presets import apply_preset_overrides, get_preset, is_cover_location_date, is_grayscale_hex, parse_margins


def _make_png_bytes(width: int = 1600, height: int = 600) -> bytes:
    """Tạo ảnh PNG RGB hợp lệ bằng Python thuần (không cần Pillow)."""
    def _chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    raw_row = b"\x00" + (b"\xf0\xf5\xfc" * width)
    # Nén nhẹ toàn bộ ảnh màu đồng nhất
    raw_data = raw_row * height
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    # 96 DPI ~ 3780 pixels/meter
    phys = struct.pack(">IIB", 3780, 3780, 1)
    return (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"pHYs", phys)
        + _chunk(b"IDAT", zlib.compress(raw_data, level=6))
        + _chunk(b"IEND", b"")
    )


class DocxFormatterTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = Path(tempfile.mkdtemp(prefix="docx_fmt_test_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def _create_wide_image(self, filename: str = "chart.png", width: int = 1600, height: int = 600) -> Path:
        img_path = self.tmp_dir / filename
        img_path.write_bytes(_make_png_bytes(width=width, height=height))
        return img_path

    def _build_messy_docx(self, filename: str = "messy_raw.docx") -> Path:
        raw_path = self.tmp_dir / filename
        img_path = self._create_wide_image("wide_diagram.png", width=2000, height=800)

        doc = docx.Document()
        sec = doc.sections[0]
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Cm(1.0)
        sec.right_margin = Cm(1.0)

        # Tiêu đề trang bìa căn giữa cỡ lớn 18pt
        p_cov = doc.add_paragraph()
        p_cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_cov = p_cov.add_run("BÁO CÁO THỬ NGHIỆM HỆ THỐNG")
        r_cov.font.name = "Arial"
        r_cov.font.size = Pt(18)
        r_cov.font.bold = True

        # Tiêu đề gõ tay in đậm (cần được promote thành Heading 1 / Heading 2)
        p_h1 = doc.add_paragraph()
        r_h1 = p_h1.add_run("1. GIỚI THIỆU TỔNG QUAN")
        r_h1.font.name = "Tahoma"
        r_h1.font.bold = True

        p_h2 = doc.add_paragraph()
        r_h2 = p_h2.add_run("1.1. Mục tiêu khảo sát")
        r_h2.font.name = "Arial"
        r_h2.font.bold = True

        # Đoạn JUSTIFY chứa \n (lỗi kéo dãn chữ)
        p_bad = doc.add_paragraph()
        p_bad.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r_bad = p_bad.add_run("Dòng thứ nhất bị ngắt mềm gây giãn chữ.\nDòng thứ hai thuộc cùng đoạn văn.")
        r_bad.font.name = "Arial"
        r_bad.font.size = Pt(11)

        # Đoạn văn bắt đầu bằng "Bảng..." nhưng là văn xuôi (không phải caption Bảng 1.)
        doc.add_paragraph("Bảng số liệu dưới đây tổng hợp kết quả đo đạc thực tế tại hiện trường.")

        # Ảnh quá khổ (21 cm > 16 cm) + Caption
        p_img = doc.add_paragraph()
        p_img.add_run().add_picture(str(img_path), width=Cm(21.0))
        doc.add_paragraph("Hình 1. Sơ đồ tràn lề cần thu nhỏ")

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
        return raw_path

    def test_reformat_messy_existing_docx(self) -> None:
        raw_path = self._build_messy_docx()
        out_path = self.tmp_dir / "messy_formatted.docx"
        stats = reformat_docx(str(raw_path), str(out_path), preset_name="vn-standard")

        self.assertEqual(stats["engine"], "python-docx")
        self.assertGreaterEqual(stats["headings_promoted"], 2)
        self.assertEqual(stats["justified_splits"], 1)
        self.assertEqual(stats["captions_formatted"], 1)
        self.assertEqual(stats["images_resized"], 1)
        self.assertEqual(stats["tables_formatted"], 1)
        self.assertEqual(stats["layout_tables_preserved"], 1)
        self.assertTrue(stats["audit"]["passed"], f"Audit failed: {stats['audit']['issues']}")

        audit = audit_docx(str(out_path))
        self.assertTrue(audit["passed"], f"Audit failed after reformat: {audit['issues']}")
        self.assertEqual(audit["sections"][0]["page_cm"], "21.0x29.7")
        self.assertEqual(audit["sections"][0]["printable_cm"], 16.0)

        reformatted_doc = docx.Document(str(out_path))
        self.assertEqual(reformatted_doc.paragraphs[0].runs[0].font.size, Pt(18))
        prose_p = next(p for p in reformatted_doc.paragraphs if "Bảng số liệu dưới đây" in p.text)
        self.assertEqual(prose_p.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
        self.assertAlmostEqual(prose_p.paragraph_format.first_line_indent.cm, 1.0, delta=0.05)
        sig_borders = reformatted_doc.tables[1]._tbl.tblPr.find(qn("w:tblBorders"))
        self.assertIsNotNone(sig_borders)
        self.assertEqual(sig_borders.find(qn("w:top")).get(qn("w:val")), "none")

    def test_missing_heading_styles_and_theme_fonts(self) -> None:
        """File tối giản thiếu Heading 1/2/3 trong styles.xml và dính theme font ẩn."""
        raw_path = self.tmp_dir / "minimal_no_headings.docx"
        doc = docx.Document()
        # Xóa Heading 1..3 khỏi styles.xml để mô phỏng file Google Docs / WPS / PDF->Word
        styles_el = doc.styles.element
        for st in list(styles_el.findall(qn("w:style"))):
            sid = (st.get(qn("w:styleId")) or "").lower()
            if sid in ("heading1", "heading2", "heading3"):
                styles_el.remove(st)

        p1 = doc.add_paragraph()
        r1 = p1.add_run("1. CHƯƠNG MỞ ĐẦU")
        r1.bold = True

        p2 = doc.add_paragraph()
        r2 = p2.add_run("Đoạn văn bản tiếng Việt có dấu dính theme font.")
        rPr = r2._r.get_or_add_rPr()
        rPr.append(
            parse_xml(
                f'<w:rFonts {nsdecls("w")} w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" '
                f'w:ascii="Calibri" w:hAnsi="Calibri"/>'
            )
        )
        doc.save(str(raw_path))

        out_path = self.tmp_dir / "minimal_formatted.docx"
        stats = reformat_docx(str(raw_path), str(out_path), preset_name="vn-standard")
        self.assertEqual(stats["headings_promoted"], 1)
        self.assertTrue(stats["audit"]["passed"])

        out_doc = docx.Document(str(out_path))
        self.assertEqual(out_doc.paragraphs[0].style.name, "Heading 1")
        body_rFonts = out_doc.paragraphs[1].runs[0]._r.rPr.find(qn("w:rFonts"))
        self.assertIsNotNone(body_rFonts)
        self.assertIsNone(body_rFonts.get(qn("w:asciiTheme")))
        self.assertEqual(body_rFonts.get(qn("w:ascii")), "Times New Roman")
        self.assertEqual(body_rFonts.get(qn("w:eastAsia")), "Times New Roman")

    def test_protect_title_subtitle_cover_landscape_and_lists(self) -> None:
        raw_path = self.tmp_dir / "complex_layout.docx"
        img_path = self._create_wide_image("land_chart.png", width=2200, height=800)

        doc = docx.Document()
        # Section 0: Trang bìa dùng Title & Subtitle + viền trang
        p_title = doc.add_paragraph("LUẬN VĂN TỐT NGHIỆP", style="Title")
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub = doc.add_paragraph("Hệ thống tự động hóa công nghiệp", style="Subtitle")
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.sections[0]._sectPr.append(
            parse_xml(f'<w:pgBorders {nsdecls("w")}><w:top w:val="double" w:sz="12" w:space="24" w:color="002060"/></w:pgBorders>')
        )

        # Section 1: Nội dung Dọc có danh sách w:numPr
        doc.add_section(WD_SECTION.NEW_PAGE)
        p_h1 = doc.add_paragraph()
        r_h1 = p_h1.add_run("1. TỔNG QUAN")
        r_h1.bold = True

        p_list = doc.add_paragraph("Mục danh sách đánh số tự động của Word.")
        pPr = p_list._p.get_or_add_pPr()
        numPr = OxmlElement("w:numPr")
        numPr.append(parse_xml(f'<w:ilvl {nsdecls("w")} w:val="0"/>'))
        numPr.append(parse_xml(f'<w:numId {nsdecls("w")} w:val="1"/>'))
        pPr.append(numPr)

        # Section 2: Khổ Ngang chứa bảng rộng 22cm và ảnh rộng 24cm
        sec_land = doc.add_section(WD_SECTION.NEW_PAGE)
        sec_land.orientation = WD_ORIENT.LANDSCAPE
        sec_land.page_width = Cm(29.7)
        sec_land.page_height = Cm(21.0)

        p_land_h1 = doc.add_paragraph()
        r_lh1 = p_land_h1.add_run("2. PHỤ LỤC KHỔ NGANG")
        r_lh1.bold = True

        land_tbl = doc.add_table(rows=2, cols=3)
        set_table_fixed_widths(land_tbl, [4.0, 10.0, 8.0])
        land_tbl.cell(0, 0).text = "STT"
        land_tbl.cell(0, 1).text = "Thiết bị"
        land_tbl.cell(0, 2).text = "Thông số"
        land_tbl.cell(1, 0).text = "1"
        land_tbl.cell(1, 1).text = "PLC S7-1500"
        land_tbl.cell(1, 2).text = "24VDC"

        p_land_img = doc.add_paragraph()
        p_land_img.add_run().add_picture(str(img_path), width=Cm(26.0))

        doc.save(str(raw_path))

        out_path = self.tmp_dir / "complex_formatted.docx"
        indented_preset = apply_preset_overrides(get_preset("vn-standard"), indent=1.0)
        stats = reformat_docx(str(raw_path), str(out_path), preset_obj=indented_preset)
        self.assertTrue(stats["audit"]["passed"], f"Audit failed: {stats['audit']['issues']}")

        out_doc = docx.Document(str(out_path))
        # Title & Subtitle không bị đổi thành Heading 1/2
        self.assertEqual(out_doc.paragraphs[0].style.name, "Title")
        self.assertEqual(out_doc.paragraphs[1].style.name, "Subtitle")

        # List numPr không bị ép first_line_indent = 1.0cm
        list_p = next(p for p in out_doc.paragraphs if "Mục danh sách" in p.text)
        self.assertNotEqual(list_p.paragraph_format.first_line_indent, Cm(1.0))

        # Section 2 giữ nguyên hướng Ngang và bảng dùng trọn vùng in Ngang (24.7 cm)
        self.assertEqual(out_doc.sections[2].orientation, WD_ORIENT.LANDSCAPE)
        self.assertEqual(stats["audit"]["sections"][2]["orientation"], "landscape")
        self.assertEqual(stats["audit"]["sections"][2]["printable_cm"], 24.7)
        tblW = out_doc.tables[0]._tbl.tblPr.find(qn("w:tblW"))
        w_cm = round(int(tblW.get(qn("w:w"))) * 2.54 / 1440.0, 1)
        self.assertAlmostEqual(w_cm, 24.7, delta=0.2)

    def test_preset_overrides_and_header_footer_modes(self) -> None:
        raw_path = self._build_messy_docx("override_raw.docx")
        doc = docx.Document(str(raw_path))
        for p in doc.paragraphs:
            if "GIỚI THIỆU TỔNG QUAN" in p.text:
                p.runs[0].text = "1. Giới thiệu tổng quan"
                break
        doc.sections[0].header.paragraphs[0].text = "Header Gốc Cần Giữ"
        doc.sections[0].footer.paragraphs[0].text = "Footer Gốc"
        doc.save(str(raw_path))

        base = get_preset("vn-standard")
        custom = apply_preset_overrides(
            base,
            font="Arial",
            size=12.0,
            line_spacing=1.5,
            margins=parse_margins("2.0"),
            align="left",
            h1_uppercase=False,
            h1_border=True,
        )
        out_path = self.tmp_dir / "override_formatted.docx"
        stats = reformat_docx(
            str(raw_path),
            str(out_path),
            preset_obj=custom,
            header_mode="keep",
        )
        self.assertTrue(stats["audit"]["passed"])
        self.assertEqual(stats["audit"]["sections"][0]["printable_cm"], 17.0)

        out_doc = docx.Document(str(out_path))
        self.assertEqual(out_doc.sections[0].header.paragraphs[0].text, "Header Gốc Cần Giữ")
        h1_p = next(p for p in out_doc.paragraphs if p.style and p.style.name == "Heading 1")
        self.assertFalse(h1_p.text.isupper())
        h1_bdr = h1_p._p.pPr.find(qn("w:pBdr"))
        self.assertIsNotNone(h1_bdr)
        self.assertEqual(h1_bdr.find(qn("w:bottom")).get(qn("w:color")).upper(), "000000")
        self.assertEqual(h1_p.runs[0].font.name, "Arial")

        # Kiểm tra --no-header xóa sạch header
        out_no_hdr = self.tmp_dir / "no_header.docx"
        reformat_docx(str(raw_path), str(out_no_hdr), preset_name="vn-standard", no_header=True)
        doc_no_hdr = docx.Document(str(out_no_hdr))
        self.assertEqual("".join(p.text.strip() for p in doc_no_hdr.sections[0].header.paragraphs), "")

    def test_inspect_docx_detects_presets_and_issues(self) -> None:
        sample_path = self.tmp_dir / "inspect_sample.docx"
        doc = docx.Document()
        doc.add_paragraph("Báo cáo phân tích kỹ thuật.")
        p_bad = doc.add_paragraph()
        p_bad.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_bad.add_run("Dòng 1\nDòng 2")
        doc.save(str(sample_path))

        info = inspect_docx(str(sample_path))
        self.assertEqual(info["suggested_preset"], "vn-standard")
        self.assertNotIn("available_presets", info)
        self.assertTrue(any("JUSTIFY" in issue for issue in info["issues"]))
        for unsupported in ("minimal", "min", "modern", "vn-admin"):
            with self.assertRaises(ValueError):
                get_preset(unsupported)

    def test_stdlib_fallback_engine_full_core(self) -> None:
        raw_path = self._build_messy_docx("stdlib_raw.docx")
        out_path = self.tmp_dir / "stdlib_formatted.docx"

        stats = reformat_docx(str(raw_path), str(out_path), preset_name="vn-standard", engine="stdlib")
        self.assertEqual(stats["engine"], "stdlib")
        self.assertGreaterEqual(stats["headings_promoted"], 2)
        self.assertEqual(stats["justified_splits"], 1)
        self.assertEqual(stats["images_resized"], 1)
        self.assertEqual(stats["tables_formatted"], 1)
        self.assertEqual(stats["layout_tables_preserved"], 1)
        self.assertTrue(stats["audit"]["passed"], f"Stdlib audit failed: {stats['audit']['issues']}")

        # Xác minh file xuất từ stdlib mở được sạch bằng python-docx và đạt audit
        pd_audit = audit_docx(str(out_path), engine="python-docx")
        self.assertTrue(pd_audit["passed"], f"python-docx audit on stdlib output failed: {pd_audit['issues']}")
        out_doc = docx.Document(str(out_path))
        self.assertEqual(out_doc.paragraphs[0].runs[0].font.size, Pt(18))

    def test_gemini_web_bundle_flat_execution_with_and_without_python_docx(self) -> None:
        dist_root = self.tmp_dir / "dist"
        bundle_dir, zip_path = build_gemini_web_bundle(str(ROOT), str(dist_root))

        expected_files = sorted(dst for _, dst in BUNDLE_FILES)
        actual_files = sorted(p.name for p in bundle_dir.iterdir())
        self.assertEqual(actual_files, expected_files)
        self.assertEqual(len(actual_files), 5)
        self.assertTrue(zip_path.exists())
        with zipfile.ZipFile(zip_path, "r") as zf:
            self.assertEqual(sorted(zf.namelist()), sorted(f"docx-report-formatter/{f}" for f in expected_files))

        # Mô phỏng sandbox Gemini Web (/mnt/data) nơi toàn bộ file phẳng nằm cùng thư mục với file .docx
        sandbox_dir = self.tmp_dir / "gemini_sandbox"
        shutil.copytree(bundle_dir, sandbox_dir)
        sample_docx = self._build_messy_docx("uploaded_user_doc.docx")
        sandbox_input = sandbox_dir / "uploaded_user_doc.docx"
        shutil.copy2(sample_docx, sandbox_input)

        # 1. Chạy --inspect trong sandbox phẳng
        inspect_proc = subprocess.run(
            [sys.executable, "format_docx.py", "uploaded_user_doc.docx", "--inspect"],
            cwd=str(sandbox_dir),
            capture_output=True,
            text=True,
            check=True,
        )
        inspect_json = json.loads(inspect_proc.stdout)
        self.assertEqual(inspect_json["suggested_preset"], "vn-standard")

        # 2. Chạy định dạng kèm cờ tùy biến trong sandbox phẳng
        out1 = sandbox_dir / "out_primary.docx"
        subprocess.run(
            [
                sys.executable, "format_docx.py", "uploaded_user_doc.docx",
                "-o", str(out1), "--preset", "vn-standard", "--font", "Arial", "--size", "12", "--align", "left",
            ],
            cwd=str(sandbox_dir),
            capture_output=True,
            text=True,
            check=True,
        )
        self.assertTrue(out1.exists())
        self.assertTrue(audit_docx(str(out1))["passed"])

        # 3. Giả lập sandbox Gemini Web KHÔNG có python-docx (chặn import docx)
        runner_code = (
            "import sys, runpy; "
            "sys.modules['docx'] = None; "
            "sys.argv = ['format_docx.py', 'uploaded_user_doc.docx', '-o', 'out_fallback.docx', '--preset', 'vn-standard']; "
            "runpy.run_path('format_docx.py', run_name='__main__')"
        )
        fb_proc = subprocess.run(
            [sys.executable, "-c", runner_code],
            cwd=str(sandbox_dir),
            capture_output=True,
            text=True,
            check=True,
        )
        self.assertIn("engine: stdlib", fb_proc.stdout)
        out2 = sandbox_dir / "out_fallback.docx"
        self.assertTrue(out2.exists())
        self.assertTrue(audit_docx(str(out2))["passed"])

    def test_backward_compat_reformat_report_wrapper(self) -> None:
        raw_path = self._build_messy_docx("compat_raw.docx")
        out_path = self.tmp_dir / "compat_out.docx"
        stats = reformat_report.reformat_docx(str(raw_path), str(out_path))
        self.assertTrue(out_path.exists())
        self.assertTrue(stats["audit"]["passed"])

    def test_agent_bundle_and_install_skill_across_cwd(self) -> None:
        dist_root = self.tmp_dir / "dist_all"
        web_dir, web_zip = build_web_bundle(str(ROOT), str(dist_root))
        agent_dir, agent_zip = build_agent_bundle(str(ROOT), str(dist_root))

        self.assertEqual(sorted(p.name for p in web_dir.iterdir()), sorted(dst for _, dst in WEB_BUNDLE_FILES))
        self.assertTrue(web_zip.exists())
        self.assertTrue(agent_zip.exists())
        agent_files = sorted(p.relative_to(agent_dir).as_posix() for p in agent_dir.rglob("*") if p.is_file())
        self.assertEqual(agent_files, sorted(dst for _, dst in AGENT_BUNDLE_FILES))

        # Giả lập thư mục cài đặt AI Agent có file cũ (examples/, build_report.py) cần dọn sạch
        fake_home = self.tmp_dir / "fake_home"
        ag_root = fake_home / ".gemini" / "config" / "skills"
        stale_dir = ag_root / "docx-report-formatter"
        (stale_dir / "examples").mkdir(parents=True)
        (stale_dir / "examples" / "old.md").write_text("old", encoding="utf-8")
        (stale_dir / "build_report.py").write_text("old", encoding="utf-8")

        detected = resolve_target_roots("detected", home_dir=fake_home)
        self.assertEqual(detected, [ag_root])
        (fake_home / ".claude").mkdir(parents=True)
        self.assertEqual(
            resolve_target_roots("detected", home_dir=fake_home),
            [ag_root, fake_home / ".claude" / "skills"],
        )
        synced_dir = sync_skill_to_root(str(ROOT), ag_root)
        self.assertFalse((synced_dir / "examples").exists())
        self.assertFalse((synced_dir / "build_report.py").exists())
        self.assertTrue((synced_dir / "SKILL.md").exists())
        self.assertTrue((synced_dir / "scripts" / "format_docx.py").exists())

        # Chạy skill từ một workspace hoàn toàn khác (giống AI Agent gọi global skill)
        user_workspace = self.tmp_dir / "user_project"
        user_workspace.mkdir()
        raw_in_ws = self._build_messy_docx("ws_report.docx")
        ws_input = user_workspace / "ws_report.docx"
        shutil.copy2(raw_in_ws, ws_input)

        agent_script = synced_dir / "scripts" / "format_docx.py"
        subprocess.run(
            [sys.executable, str(agent_script), "ws_report.docx"],
            cwd=str(user_workspace),
            capture_output=True,
            text=True,
            check=True,
        )
        ws_output = user_workspace / "ws_report_formatted.docx"
        self.assertTrue(ws_output.exists())
        self.assertTrue(audit_docx(str(ws_output))["passed"])

    def _build_cover_with_location(
        self,
        filename: str,
        closing_text: str,
        offset_from: str = "page",
        extra_spacers: int = 8,
    ) -> Path:
        raw_path = self.tmp_dir / filename
        doc = docx.Document()
        sec0 = doc.sections[0]
        sec0.page_width = Inches(8.5)
        sec0.page_height = Inches(11.0)
        sec0.left_margin = Cm(1.5)
        sec0.right_margin = Cm(1.5)
        sec0._sectPr.append(
            parse_xml(
                f'<w:pgBorders {nsdecls("w")} w:offsetFrom="{offset_from}">'
                f'<w:top w:val="double" w:sz="12" w:space="24" w:color="002060"/>'
                f'<w:left w:val="double" w:sz="12" w:space="24" w:color="002060"/>'
                f'<w:bottom w:val="double" w:sz="12" w:space="24" w:color="002060"/>'
                f'<w:right w:val="double" w:sz="12" w:space="24" w:color="002060"/>'
                f'</w:pgBorders>'
            )
        )
        p_t = doc.add_paragraph("BÁO CÁO KỸ THUẬT", style="Title")
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for _ in range(extra_spacers):
            doc.add_paragraph("")
        p_loc = doc.add_paragraph()
        p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_loc = p_loc.add_run(closing_text)
        r_loc.font.name = "Calibri"
        r_loc.font.size = Pt(13)
        r_loc.font.bold = True

        doc.add_section(WD_SECTION.NEW_PAGE)
        doc.add_paragraph("1. MỞ ĐẦU").runs[0].bold = True
        doc.add_paragraph("Nội dung chính của báo cáo.")
        doc.save(str(raw_path))
        return raw_path

    def test_cover_location_date_detection_and_bottom_center_anchoring(self) -> None:
        self.assertTrue(is_cover_location_date("Hà Nội, tháng 12 năm 2026"))
        self.assertTrue(is_cover_location_date("TP. Hồ Chí Minh, ngày 05 tháng 10 năm 2026"))
        self.assertTrue(is_cover_location_date("Đà Nẵng, năm 2026"))
        self.assertTrue(is_cover_location_date("Tháng 12 năm 2026"))
        self.assertFalse(is_cover_location_date("BÁO CÁO KỸ THUẬT"))
        self.assertFalse(is_cover_location_date("Ngày hoàn thành: 11/12/2026"))
        self.assertFalse(is_cover_location_date("Khoa Công nghệ thông tin"))

        for eng in ("python-docx", "stdlib"):
            raw_path = self._build_cover_with_location(
                f"cover_{eng}.docx",
                "Hà Nội, tháng 12 năm 2026",
                offset_from="page",
                extra_spacers=8,
            )
            out_path = self.tmp_dir / f"cover_{eng}_fmt.docx"
            stats = reformat_docx(str(raw_path), str(out_path), engine=eng)
            self.assertTrue(stats["audit"]["passed"], f"{eng} audit failed: {stats['audit']['issues']}")

            out_doc = docx.Document(str(out_path))
            sec0, sec1 = out_doc.sections[0], out_doc.sections[1]
            self.assertAlmostEqual(sec0.left_margin.cm, 2.5, delta=0.05)
            self.assertAlmostEqual(sec0.right_margin.cm, 2.5, delta=0.05)
            self.assertAlmostEqual(sec0.bottom_margin.cm, 1.4, delta=0.05)
            self.assertAlmostEqual(sec1.left_margin.cm, 3.0, delta=0.05)
            self.assertAlmostEqual(sec1.right_margin.cm, 2.0, delta=0.05)
            self.assertAlmostEqual(sec1.bottom_margin.cm, 2.0, delta=0.05)

            p_loc = next(p for p in out_doc.paragraphs if "Hà Nội, tháng 12 năm 2026" in p.text)
            self.assertEqual(p_loc.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            frame_pr = p_loc._p.pPr.find(qn("w:framePr"))
            self.assertIsNotNone(frame_pr, f"{eng} did not attach w:framePr")
            self.assertEqual(frame_pr.get(qn("w:hAnchor")), "page")
            self.assertEqual(frame_pr.get(qn("w:xAlign")), "center")
            self.assertEqual(frame_pr.get(qn("w:vAnchor")), "margin")
            self.assertEqual(frame_pr.get(qn("w:yAlign")), "bottom")

            # Bảo toàn nguyên vẹn toàn bộ đoạn trống của người dùng (không tự ý xóa đoạn)
            loc_idx = next(i for i, p in enumerate(out_doc.paragraphs) if p._p is p_loc._p)
            empty_before = sum(1 for p in out_doc.paragraphs[1:loc_idx] if not p.text.strip())
            self.assertEqual(empty_before, 8)

        # Kiểm tra ca offsetFrom="text" giữ lề 3-2 và dùng hAnchor="margin"
        raw_txt_bdr = self._build_cover_with_location(
            "cover_offset_text.docx",
            "TP. Hồ Chí Minh, ngày 05 tháng 10 năm 2026",
            offset_from="text",
            extra_spacers=2,
        )
        out_txt_bdr = self.tmp_dir / "cover_offset_text_fmt.docx"
        reformat_docx(str(raw_txt_bdr), str(out_txt_bdr), engine="python-docx")
        doc_tb = docx.Document(str(out_txt_bdr))
        self.assertAlmostEqual(doc_tb.sections[0].left_margin.cm, 3.0, delta=0.05)
        self.assertAlmostEqual(doc_tb.sections[0].right_margin.cm, 2.0, delta=0.05)
        p_loc_tb = next(p for p in doc_tb.paragraphs if "TP. Hồ Chí Minh" in p.text)
        self.assertEqual(p_loc_tb._p.pPr.find(qn("w:framePr")).get(qn("w:hAnchor")), "margin")

        # Kiểm tra ca âm tính: đoạn cuối trang bìa không phải thời gian/địa điểm thì không gắn framePr
        raw_neg = self._build_cover_with_location(
            "cover_neg.docx",
            "Khoa Công nghệ thông tin",
            offset_from="page",
            extra_spacers=2,
        )
        out_neg = self.tmp_dir / "cover_neg_fmt.docx"
        reformat_docx(str(raw_neg), str(out_neg), engine="python-docx")
        doc_neg = docx.Document(str(out_neg))
        p_neg = next(p for p in doc_neg.paragraphs if "Khoa Công nghệ thông tin" in p.text)
        self.assertIsNone(p_neg._p.pPr.find(qn("w:framePr")))

    def test_default_monochrome_removes_flashy_colors_both_engines(self) -> None:
        raw_path = self.tmp_dir / "colorful_raw.docx"
        doc = docx.Document()
        sec0 = doc.sections[0]
        sec0._sectPr.append(
            parse_xml(
                f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
                f'<w:top w:val="double" w:sz="12" w:space="24" w:color="002060"/>'
                f'<w:left w:val="double" w:sz="12" w:space="24" w:color="002060"/>'
                f'<w:bottom w:val="double" w:sz="12" w:space="24" w:color="002060"/>'
                f'<w:right w:val="double" w:sz="12" w:space="24" w:color="002060"/>'
                f'</w:pgBorders>'
            )
        )
        p_t = doc.add_paragraph(style="Title")
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_t = p_t.add_run("BÁO CÁO MẪU")
        r_t.font.size = Pt(20)
        r_t.font.bold = True
        r_t.font.color.rgb = RGBColor(0x00, 0x20, 0x60)

        p_loc = doc.add_paragraph()
        p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_loc = p_loc.add_run("Hà Nội, tháng 12 năm 2026")
        r_loc.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

        doc.add_section(WD_SECTION.NEW_PAGE)
        p_h1 = doc.add_paragraph()
        r_h1 = p_h1.add_run("1. TỔNG QUAN")
        r_h1.font.bold = True
        r_h1.font.color.rgb = RGBColor(0x00, 0x20, 0x60)

        p_code = doc.add_paragraph()
        p_code._p.get_or_add_pPr().append(
            parse_xml(
                f'<w:pBdr {nsdecls("w")}><w:left w:val="single" w:sz="18" w:space="6" w:color="1F497D"/></w:pBdr>'
            )
        )
        p_code._p.get_or_add_pPr().append(
            parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="EFF6FF"/>')
        )
        r_code = p_code.add_run("py -3 format_docx.py")
        r_code.font.name = "Consolas"

        tbl = doc.add_table(rows=3, cols=2, style="Table Grid")
        tbl.cell(0, 0).text = "STT"
        tbl.cell(0, 1).text = "Mục"
        tbl.cell(1, 0).text = "1"
        tbl.cell(1, 1).text = "Dòng 1"
        tbl.cell(2, 0).text = "2"
        tbl.cell(2, 1).text = "Dòng 2"

        sig_tbl = doc.add_table(rows=1, cols=2)
        set_table_borders(sig_tbl, color_hex="FFFFFF", sz="0", val="none", inside_v=False)
        r_sig = sig_tbl.cell(0, 0).paragraphs[0].add_run("NGƯỜI LẬP")
        r_sig.font.color.rgb = RGBColor(0x00, 0x20, 0x60)

        doc.save(str(raw_path))

        default_preset = get_preset("vn-standard")
        self.assertFalse(default_preset.h1_bottom_border)
        self.assertFalse(hasattr(default_preset, "table_stripe"))
        self.assertEqual(
            {f.name: getattr(default_preset.colors, f.name) for f in fields(default_preset.colors)},
            {
                "text": "000000",
                "border": "808080",
                "surface": "F2F2F2",
                "background": "FFFFFF",
            },
        )
        self.assertEqual(default_preset.resolved_page_number_color(), "000000")

        for eng in ("python-docx", "stdlib"):
            out_path = self.tmp_dir / f"mono_{eng}.docx"
            stats = reformat_docx(str(raw_path), str(out_path), preset_name="vn-standard", engine=eng)
            self.assertTrue(stats["audit"]["passed"], f"{eng} audit failed: {stats['audit']['issues']}")

            out_doc = docx.Document(str(out_path))
            # Kiểm tra toàn bộ mã màu w:color và w:fill trong document.xml đều thuộc bảng màu cơ bản
            body_xml = out_doc.element.body
            for c_el in body_xml.findall(".//" + qn("w:color")):
                self.assertTrue(is_grayscale_hex(c_el.get(qn("w:val"))), f"{eng} chromatic w:color={c_el.get(qn('w:val'))}")
            for shd_el in body_xml.findall(".//" + qn("w:shd")):
                self.assertTrue(is_grayscale_hex(shd_el.get(qn("w:fill"))), f"{eng} chromatic w:fill={shd_el.get(qn('w:fill'))}")
            for bdr_el in list(body_xml.findall(".//" + qn("w:pgBorders"))) + list(body_xml.findall(".//" + qn("w:pBdr"))) + list(body_xml.findall(".//" + qn("w:tblBorders"))):
                for side in bdr_el:
                    self.assertTrue(is_grayscale_hex(side.get(qn("w:color"))), f"{eng} chromatic border={side.get(qn('w:color'))}")

            # Kiểm tra chuẩn hóa đúng từng vai trò màu cơ bản (000000 / 808080 / F2F2F2 / FFFFFF)
            pg_top = out_doc.sections[0]._sectPr.find(qn("w:pgBorders")).find(qn("w:top"))
            self.assertEqual(pg_top.get(qn("w:color")).upper(), "000000")
            p_code_out = next(p for p in out_doc.paragraphs if "py -3 format_docx.py" in p.text)
            self.assertEqual(p_code_out._p.pPr.find(qn("w:pBdr")).find(qn("w:left")).get(qn("w:color")).upper(), "808080")
            self.assertEqual(p_code_out._p.pPr.find(qn("w:shd")).get(qn("w:fill")).upper(), "F2F2F2")

            # Heading 1 mặc định không có kẻ dưới, chữ #000000; bảng viền #808080, nền tiêu đề #F2F2F2 và dòng dữ liệu #FFFFFF
            h1_p = next(p for p in out_doc.paragraphs if "TỔNG QUAN" in p.text)
            self.assertIsNone(h1_p._p.pPr.find(qn("w:pBdr")))
            self.assertEqual(h1_p.runs[0]._r.rPr.find(qn("w:color")).get(qn("w:val")).upper(), "000000")
            tbl_top = out_doc.tables[0]._tbl.tblPr.find(qn("w:tblBorders")).find(qn("w:top"))
            self.assertEqual(tbl_top.get(qn("w:color")).upper(), "808080")
            hdr_shd = out_doc.tables[0].cell(0, 0)._tc.tcPr.find(qn("w:shd"))
            row1_shd = out_doc.tables[0].cell(1, 0)._tc.tcPr.find(qn("w:shd"))
            self.assertEqual(hdr_shd.get(qn("w:fill")).upper(), "F2F2F2")
            self.assertEqual(row1_shd.get(qn("w:fill")).upper(), "FFFFFF")

        # Kiểm tra CLI mặc định dùng bảng màu cơ bản và cờ --h1-border vẽ đường kẻ màu #000000
        cli_out = self.tmp_dir / "mono_cli.docx"
        subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "format_docx.py"), str(raw_path), "-o", str(cli_out), "--h1-border"],
            capture_output=True,
            text=True,
            check=True,
        )
        cli_doc = docx.Document(str(cli_out))
        for c_el in cli_doc.element.body.findall(".//" + qn("w:color")):
            self.assertTrue(is_grayscale_hex(c_el.get(qn("w:val"))))
        cli_h1 = next(p for p in cli_doc.paragraphs if "TỔNG QUAN" in p.text)
        cli_h1_bdr = cli_h1._p.pPr.find(qn("w:pBdr"))
        self.assertIsNotNone(cli_h1_bdr)
        self.assertEqual(cli_h1_bdr.find(qn("w:bottom")).get(qn("w:color")).upper(), "000000")

    def test_page_numbering_starts_from_content_section_without_header_footer_labels(self) -> None:
        raw_path = self.tmp_dir / "frontmatter_content.docx"
        doc = docx.Document()
        # Section 0: Cover
        doc.sections[0]._sectPr.append(
            parse_xml(f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page"><w:top w:val="double" w:sz="12" w:space="24" w:color="1F1F1F"/></w:pgBorders>')
        )
        doc.add_paragraph("BÁO CÁO KỸ THUẬT", style="Title")

        # Section 1: TOC (no page numbering)
        sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec1._sectPr, "pgBorders")
        doc.add_paragraph("MỤC LỤC")

        # Section 2: Content (start=1)
        sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec2._sectPr, "pgBorders")
        set_xml_child_ordered(
            sec2._sectPr,
            parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="1"/>'),
            "pgNumType",
            SECTPR_ORDER,
        )
        doc.add_paragraph("1. NỘI DUNG CHÍNH").runs[0].bold = True

        # Section 3: Landscape Appendix (continues numbering)
        sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec3._sectPr, "pgBorders")
        remove_xml_child(sec3._sectPr, "pgNumType")
        sec3.orientation = WD_ORIENT.LANDSCAPE
        sec3.page_width = Cm(29.7)
        sec3.page_height = Cm(21.0)
        doc.add_paragraph("2. PHỤ LỤC").runs[0].bold = True
        doc.save(str(raw_path))

        out_path = self.tmp_dir / "frontmatter_content_fmt.docx"
        stats = reformat_docx(
            str(raw_path),
            str(out_path),
            preset_name="vn-standard",
            no_header=True,
            footer_left="",
        )
        self.assertTrue(stats["audit"]["passed"])

        out_doc = docx.Document(str(out_path))
        self.assertEqual(len(out_doc.sections), 4)
        # Cover (sec0) không có header hay footer
        self.assertEqual("".join(p.text.strip() for p in out_doc.sections[0].header.paragraphs), "")
        self.assertEqual("".join(p.text.strip() for p in out_doc.sections[0].footer.paragraphs), "")
        self.assertFalse(out_doc.sections[0].footer.is_linked_to_previous)

        # Tiền nội dung (sec1 - Mục lục): không header, footer đánh số La Mã thường (i, ii, iii) căn giữa
        self.assertEqual("".join(p.text.strip() for p in out_doc.sections[1].header.paragraphs), "")
        pg_nt1 = out_doc.sections[1]._sectPr.find(qn("w:pgNumType"))
        self.assertIsNotNone(pg_nt1)
        self.assertEqual(pg_nt1.get(qn("w:fmt")), "lowerRoman")
        self.assertEqual(pg_nt1.get(qn("w:start")), "1")

        # Tiền nội dung (sec1), Nội dung (sec2) và Phụ lục (sec3): không header, chân trang chỉ có "<PAGE>" căn giữa
        for idx in (1, 2, 3):
            sec = out_doc.sections[idx]
            self.assertEqual("".join(p.text.strip() for p in sec.header.paragraphs), "")
            fp = sec.footer.paragraphs[0]
            self.assertEqual(fp.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertNotIn("Trang", fp.text)
            self.assertNotIn("/", fp.text)
            instrs = [el.text or "" for el in fp._p.findall(".//" + qn("w:instrText"))]
            self.assertTrue(any("PAGE" in t for t in instrs))
            self.assertFalse(any("NUMPAGES" in t or "SECTIONPAGES" in t for t in instrs))

        # Khi truyền --no-frontmatter-roman (kể cả định dạng lại file đã có La Mã), tiền nội dung (sec1) phải trống
        out_no_fm = self.tmp_dir / "frontmatter_content_noroman.docx"
        reformat_docx(
            str(out_path),
            str(out_no_fm),
            preset_obj=apply_preset_overrides(get_preset("vn-standard"), frontmatter_roman=False),
            no_header=True,
            footer_left="",
        )
        doc_no_fm = docx.Document(str(out_no_fm))
        self.assertEqual("".join(p.text.strip() for p in doc_no_fm.sections[1].footer.paragraphs), "")
        self.assertTrue(
            any("PAGE" in (el.text or "") for el in doc_no_fm.sections[2].footer.paragraphs[0]._p.findall(".//" + qn("w:instrText")))
        )

    def test_first_line_indent_for_new_prose_paragraphs_both_engines(self) -> None:
        raw_path = self.tmp_dir / "prose_indent_raw.docx"
        doc = docx.Document()
        doc.add_paragraph("BÁO CÁO KỸ THUẬT", style="Title").alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_section(WD_SECTION.NEW_PAGE)
        doc.add_paragraph("1. MỞ ĐẦU").runs[0].bold = True
        doc.add_paragraph("Khổ văn bản thứ nhất ngay sau tiêu đề cần thụt đầu dòng.")
        p_split = doc.add_paragraph()
        p_split.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_split.add_run("Khổ văn bản thứ hai trước ngắt dòng.\nKhổ văn bản thứ ba sau ngắt dòng.")
        doc.add_paragraph("- Mục liệt kê gõ tay không thụt đầu dòng.")
        doc.add_paragraph("[1] Tài liệu tham khảo chuẩn không thụt đầu dòng.")
        doc.save(str(raw_path))

        for eng in ("python-docx", "stdlib"):
            out_path = self.tmp_dir / f"prose_indent_{eng}.docx"
            stats = reformat_docx(str(raw_path), str(out_path), engine=eng)
            self.assertTrue(stats["audit"]["passed"])
            out_doc = docx.Document(str(out_path))

            # Normal style giữ first_line_indent = 0 để không ảnh hưởng bảng/tiêu đề
            normal_ind = out_doc.styles["Normal"].paragraph_format.first_line_indent
            self.assertTrue(normal_ind is None or abs(normal_ind.cm) < 0.01)

            p_title = next(p for p in out_doc.paragraphs if "BÁO CÁO KỸ THUẬT" in p.text)
            self.assertTrue(p_title.paragraph_format.first_line_indent is None or abs(p_title.paragraph_format.first_line_indent.cm) < 0.01)

            for substr in ("Khổ văn bản thứ nhất", "Khổ văn bản thứ hai", "Khổ văn bản thứ ba"):
                p_prose = next(p for p in out_doc.paragraphs if substr in p.text)
                self.assertIsNotNone(p_prose.paragraph_format.first_line_indent, f"{eng} missing indent on {substr}")
                self.assertAlmostEqual(p_prose.paragraph_format.first_line_indent.cm, 1.0, delta=0.05)

            for substr in ("- Mục liệt kê", "[1] Tài liệu tham khảo"):
                p_non = next(p for p in out_doc.paragraphs if substr in p.text)
                ind_val = p_non.paragraph_format.first_line_indent
                self.assertTrue(ind_val is None or abs(ind_val.cm) < 0.01, f"{eng} indented {substr}: {ind_val}")

        # Kiểm tra chế độ --align left vẫn áp dụng thụt đầu dòng mặc định 1.0 cm, và --indent 0 tắt thụt đầu dòng
        left_preset = apply_preset_overrides(get_preset("vn-standard"), align="left")
        out_left = self.tmp_dir / "prose_left.docx"
        reformat_docx(str(raw_path), str(out_left), preset_obj=left_preset)
        doc_left = docx.Document(str(out_left))
        p_left = next(p for p in doc_left.paragraphs if "Khổ văn bản thứ nhất" in p.text)
        self.assertAlmostEqual(p_left.paragraph_format.first_line_indent.cm, 1.0, delta=0.05)

        zero_preset = apply_preset_overrides(get_preset("vn-standard"), indent=0.0)
        out_zero = self.tmp_dir / "prose_zero.docx"
        reformat_docx(str(raw_path), str(out_zero), preset_obj=zero_preset)
        doc_zero = docx.Document(str(out_zero))
        p_zero = next(p for p in doc_zero.paragraphs if "Khổ văn bản thứ nhất" in p.text)
        self.assertTrue(p_zero.paragraph_format.first_line_indent is None or abs(p_zero.paragraph_format.first_line_indent.cm) < 0.01)

    def test_content_preservation_strict_no_text_or_hf_mutation_both_engines(self) -> None:
        # 1. File có sẵn tiêu đề H1 hỗn hợp hoa/thường, TOC field, nhiều dòng trống bìa và Header/Footer tùy chỉnh
        raw_with_hf = self.tmp_dir / "preserve_with_hf.docx"
        doc1 = docx.Document()
        p_cov = doc1.add_paragraph("BỘ KHOA HỌC VÀ CÔNG NGHỆ")
        p_cov.style = doc1.styles["Title"]
        p_cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for _ in range(6):
            doc1.add_paragraph("")
        p_cov_loc = doc1.add_paragraph("Hà Nội, tháng 12 năm 2026")
        p_cov_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER

        sec1 = doc1.add_section(WD_SECTION.NEW_PAGE)
        sec1.header.is_linked_to_previous = False
        sec1.footer.is_linked_to_previous = False
        custom_hdr_text = "Tài liệu nội bộ — Phòng Kỹ thuật"
        custom_ftr_text = "Bảo mật cấp 2 — Không sao chép"
        hr = sec1.header.paragraphs[0].add_run(custom_hdr_text)
        hr.font.color.rgb = RGBColor(0x00, 0x70, 0xC0)
        fr = sec1.footer.paragraphs[0].add_run(custom_ftr_text)
        fr.font.color.rgb = RGBColor(0x00, 0x70, 0xC0)

        # Chèn field TOC để kiểm tra đồng bộ <w:caps/> lên style TOC 1
        p_toc = doc1.add_paragraph()
        fld_b = OxmlElement("w:fldChar")
        fld_b.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = ' TOC \\o "1-3" \\h \\z \\u '
        fld_s = OxmlElement("w:fldChar")
        fld_s.set(qn("w:fldCharType"), "separate")
        fld_e = OxmlElement("w:fldChar")
        fld_e.set(qn("w:fldCharType"), "end")
        p_toc.add_run()._r.append(fld_b)
        p_toc.add_run()._r.append(instr)
        p_toc.add_run()._r.append(fld_s)
        p_toc.add_run("Mục lục chờ cập nhật")
        p_toc.add_run()._r.append(fld_e)

        h1_orig = "1. Tổng quan hệ thống & Phân tích kiến trúc"
        p_h1 = doc1.add_paragraph()
        p_h1.style = doc1.styles["Heading 1"]
        p_h1.add_run(h1_orig)

        h2_orig = "1.1. Thành phần xử lý dữ liệu"
        p_h2 = doc1.add_paragraph()
        p_h2.style = doc1.styles["Heading 2"]
        p_h2.add_run(h2_orig)

        prose_orig = "Đây là đoạn văn bản gốc có Tiếng Việt và Thuật ngữ API cần bảo toàn nguyên vẹn từng ký tự."
        doc1.add_paragraph(prose_orig)
        doc1.save(str(raw_with_hf))
        orig_para_count = len(doc1.paragraphs)

        # 2. File Header trống để chắc chắn header_mode="auto" KHÔNG tự bịa nội dung Heading 1 vào Header
        raw_empty_hf = self.tmp_dir / "preserve_empty_hf.docx"
        doc2 = docx.Document()
        p_h1_2 = doc2.add_paragraph()
        p_h1_2.style = doc2.styles["Heading 1"]
        p_h1_2.add_run(h1_orig)
        doc2.add_paragraph(prose_orig)
        doc2.save(str(raw_empty_hf))

        def _caps_enabled(rpr) -> bool:
            if rpr is None:
                return False
            caps_el = rpr.find(qn("w:caps"))
            if caps_el is None:
                return False
            val = (caps_el.get(qn("w:val")) or "1").lower()
            return val in ("1", "true", "on")

        for eng in ("python-docx", "stdlib"):
            out1 = self.tmp_dir / f"preserved_{eng}.docx"
            reformat_docx(str(raw_with_hf), str(out1), preset_name="vn-standard", engine=eng)
            d1 = docx.Document(str(out1))

            # Không xóa đoạn nào của người dùng
            self.assertEqual(len(d1.paragraphs), orig_para_count, f"{eng}: paragraph count changed")

            # Heading 1 và văn xuôi giữ nguyên 100% ký tự gốc (không .upper())
            out_h1 = next(p for p in d1.paragraphs if p.text == h1_orig)
            self.assertFalse(out_h1.text.isupper())
            self.assertTrue(out_h1.runs and all(_caps_enabled(r._r.rPr) for r in out_h1.runs), f"{eng}: H1 runs missing <w:caps/>")

            h1_style = next(s for s in d1.styles if s.name.lower() == "heading 1")
            self.assertTrue(_caps_enabled(h1_style.element.rPr), f"{eng}: Heading 1 style missing <w:caps/>")
            toc1_style = next(s for s in d1.styles if s.name.lower() == "toc 1")
            self.assertTrue(_caps_enabled(toc1_style.element.rPr), f"{eng}: TOC 1 style missing <w:caps/>")

            out_h2 = next((p for p in d1.paragraphs if p.text == h2_orig), None)
            self.assertIsNotNone(out_h2, f"{eng}: H2 text altered")
            out_prose = next((p for p in d1.paragraphs if p.text == prose_orig), None)
            self.assertIsNotNone(out_prose, f"{eng}: prose text altered")

            # Header/Footer có sẵn giữ nguyên chữ gốc ở header_mode="auto" và trung hòa màu nổi sang thang xám
            hdr_txt = "".join(p.text for p in d1.sections[1].header.paragraphs)
            ftr_txt = "".join(p.text for p in d1.sections[1].footer.paragraphs)
            self.assertEqual(hdr_txt, custom_hdr_text, f"{eng}: existing header modified")
            self.assertEqual(ftr_txt, custom_ftr_text, f"{eng}: existing footer modified")
            for part_el in (d1.sections[1].header._element, d1.sections[1].footer._element):
                for c_el in part_el.findall(".//" + qn("w:color")):
                    self.assertEqual(
                        c_el.get(qn("w:val")).upper(),
                        "000000",
                        f"{eng}: custom HF color should neutralize to 000000, got {c_el.get(qn('w:val'))}",
                    )

            # File Header trống không bị chèn Heading 1 vào Header
            out2 = self.tmp_dir / f"preserved_empty_hf_{eng}.docx"
            reformat_docx(str(raw_empty_hf), str(out2), preset_name="vn-standard", engine=eng)
            d2 = docx.Document(str(out2))
            self.assertTrue(any(p.text == h1_orig for p in d2.paragraphs))
            hdr2_txt = "".join(p.text for p in d2.sections[0].header.paragraphs).strip()
            self.assertEqual(hdr2_txt, "", f"{eng}: empty header unexpectedly populated with {hdr2_txt!r}")

    def test_multi_section_linked_header_footer_preservation_and_page_numbers(self) -> None:
        # 1. File đa section (Bìa + Mục lục + Nội dung start=1 + Phụ lục Ngang) chưa có Footer:
        #    chạy mặc định (footer_left=None) phải đánh số trang đầy đủ cho cả Nội dung lẫn Phụ lục Ngang.
        raw_no_hf = self.tmp_dir / "multisec_no_hf.docx"
        doc = docx.Document()
        doc.sections[0]._sectPr.append(
            parse_xml(f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page"><w:top w:val="double" w:sz="12" w:space="24" w:color="1F1F1F"/></w:pgBorders>')
        )
        doc.add_paragraph("BÁO CÁO MẪU", style="Title")
        sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec1._sectPr, "pgBorders")
        doc.add_paragraph("MỤC LỤC")
        sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec2._sectPr, "pgBorders")
        set_xml_child_ordered(
            sec2._sectPr,
            parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="1"/>'),
            "pgNumType",
            SECTPR_ORDER,
        )
        doc.add_paragraph("1. Nội dung chính").runs[0].bold = True
        sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec3._sectPr, "pgBorders")
        remove_xml_child(sec3._sectPr, "pgNumType")
        sec3.orientation = WD_ORIENT.LANDSCAPE
        sec3.page_width = Cm(29.7)
        sec3.page_height = Cm(21.0)
        doc.add_paragraph("2. Phụ lục khổ ngang").runs[0].bold = True
        doc.save(str(raw_no_hf))

        out_no_hf = self.tmp_dir / "multisec_no_hf_vn.docx"
        stats = reformat_docx(str(raw_no_hf), str(out_no_hf), preset_name="vn-standard")
        self.assertTrue(stats["audit"]["passed"])
        out_doc = docx.Document(str(out_no_hf))
        self.assertEqual("".join(p.text.strip() for p in out_doc.sections[0].footer.paragraphs), "")
        pg_nt1 = out_doc.sections[1]._sectPr.find(qn("w:pgNumType"))
        self.assertIsNotNone(pg_nt1)
        self.assertEqual(pg_nt1.get(qn("w:fmt")), "lowerRoman")
        self.assertEqual(pg_nt1.get(qn("w:start")), "1")
        for idx in (1, 2, 3):
            fp = out_doc.sections[idx].footer.paragraphs[0]
            self.assertEqual(fp.alignment, WD_ALIGN_PARAGRAPH.CENTER, f"section {idx} should center page number")
            self.assertNotIn("Trang", fp.text, f"section {idx} should not include 'Trang'")
            instrs = [el.text or "" for el in fp._p.findall(".//" + qn("w:instrText"))]
            self.assertTrue(any("PAGE" in t for t in instrs), f"section {idx} missing PAGE field")

        # 2. File đa section có sẵn Header/Footer ở section đầu và section sau kế thừa (link_to_previous=True):
        #    header_mode="auto" phải giữ nguyên Header/Footer kế thừa trên cả hai section.
        raw_linked_hf = self.tmp_dir / "multisec_linked_hf.docx"
        doc_linked = docx.Document()
        doc_linked.sections[0].header.paragraphs[0].text = "Header Kế Thừa Đa Section"
        doc_linked.sections[0].footer.paragraphs[0].text = "Footer Kế Thừa Đa Section"
        doc_linked.add_paragraph("1. Phần thứ nhất").runs[0].bold = True
        doc_linked.add_section(WD_SECTION.NEW_PAGE)
        doc_linked.add_paragraph("2. Phần thứ hai").runs[0].bold = True
        doc_linked.save(str(raw_linked_hf))

        out_linked = self.tmp_dir / "multisec_linked_hf_out.docx"
        reformat_docx(str(raw_linked_hf), str(out_linked), preset_name="vn-standard")
        doc_linked_out = docx.Document(str(out_linked))
        for idx in (0, 1):
            self.assertEqual(doc_linked_out.sections[idx].header.paragraphs[0].text, "Header Kế Thừa Đa Section")
            self.assertEqual(doc_linked_out.sections[idx].footer.paragraphs[0].text, "Footer Kế Thừa Đa Section")

    def test_sample_report_generator_and_fallback_diagram(self) -> None:
        examples_dir = ROOT / "examples"
        if str(examples_dir) not in sys.path:
            sys.path.insert(0, str(examples_dir))
        import create_sample_report

        # Kiểm chứng bộ tạo sơ đồ fallback không cần Pillow
        fallback_png = self.tmp_dir / "fallback_diagram.png"
        create_sample_report.create_pipeline_diagram(fallback_png, use_pillow=False)
        self.assertTrue(fallback_png.exists())
        self.assertTrue(fallback_png.read_bytes().startswith(b"\x89PNG\r\n\x1a\n"))

        # Sinh bộ file mẫu vào thư mục tạm
        sample_out = self.tmp_dir / "generated_examples"
        gen = create_sample_report.generate_sample_reports(
            sample_out,
            export_pdf=False,
            verbose=False,
        )
        raw_docx = gen["raw_docx"]
        fmt_docx = gen["fmt_docx"]
        self.assertTrue(raw_docx.exists())
        self.assertTrue(fmt_docx.exists())
        self.assertEqual(gen["stats"]["captions_formatted"], 4)

        # File mẫu thô phải phản ánh đúng các lỗi cố ý để test --inspect
        raw_audit = audit_docx(str(raw_docx))
        self.assertFalse(raw_audit["passed"])
        self.assertGreaterEqual(len(raw_audit["issues"]), 3)

        # Kiểm tra bản vừa sinh lẫn bản lưu sẵn trong examples/
        samples_to_check = [fmt_docx]
        committed_vn = examples_dir / "bao_cao_mau_chuan.docx"
        if committed_vn.exists():
            samples_to_check.append(committed_vn)

        for chuan_path in samples_to_check:
            vn_audit = audit_docx(str(chuan_path))
            self.assertTrue(vn_audit["passed"], f"vn-standard sample audit failed: {vn_audit['issues']}")
            self.assertEqual(vn_audit["sections"][2]["printable_cm"], 16.0)
            self.assertEqual(vn_audit["sections"][3]["printable_cm"], 24.7)
            self.assertEqual(vn_audit["sections"][3]["orientation"], "landscape")

            d_vn = docx.Document(str(chuan_path))
            h1_vn = next(p for p in d_vn.paragraphs if p.style and p.style.name == "Heading 1")
            self.assertIsNone(h1_vn._p.pPr.find(qn("w:pBdr")))
            eff_ascii = None
            cur_st = h1_vn.style
            while cur_st is not None:
                st_rpr = cur_st.element.rPr
                if st_rpr is not None:
                    rf = st_rpr.find(qn("w:rFonts"))
                    if rf is not None and rf.get(qn("w:ascii")):
                        eff_ascii = rf.get(qn("w:ascii"))
                        break
                cur_st = cur_st.base_style
            self.assertEqual(eff_ascii, "Times New Roman")

            # Bảng chữ ký cuối báo cáo vẫn giữ nguyên không viền
            sig_tbl = d_vn.tables[-1]
            self.assertEqual(sig_tbl._tbl.tblPr.find(qn("w:tblBorders")).find(qn("w:top")).get(qn("w:val")), "none")

            # Cover (sec0) giữ trống; tiền nội dung (sec1) dùng La Mã thường i, ii, iii; nội dung (2, 3) dùng số Ả Rập
            self.assertEqual("".join(p.text.strip() for p in d_vn.sections[0].footer.paragraphs), "")
            pg_nt_fm = d_vn.sections[1]._sectPr.find(qn("w:pgNumType"))
            self.assertIsNotNone(pg_nt_fm)
            self.assertEqual(pg_nt_fm.get(qn("w:fmt")), "lowerRoman")
            self.assertEqual(pg_nt_fm.get(qn("w:start")), "1")
            for idx in (1, 2, 3):
                fp_vn = d_vn.sections[idx].footer.paragraphs[0]
                self.assertEqual(fp_vn.alignment, WD_ALIGN_PARAGRAPH.CENTER)
                self.assertNotIn("Trang", fp_vn.text)
                self.assertTrue(
                    any("PAGE" in (el.text or "") for el in fp_vn._p.findall(".//" + qn("w:instrText")))
                )

            # Danh mục bảng biểu và hình ảnh tự động tồn tại cùng trường SEQ và style table of figures chuẩn
            body_texts = [p.text for p in d_vn.paragraphs]
            self.assertIn("DANH MỤC BẢNG BIỂU", body_texts)
            self.assertIn("DANH MỤC HÌNH ẢNH", body_texts)
            p_map = {p.text: p for p in d_vn.paragraphs if p.text.strip()}
            self.assertIsNone(p_map["MỤC LỤC"]._p.pPr.find(qn("w:pageBreakBefore")))
            self.assertIsNotNone(p_map["DANH MỤC BẢNG BIỂU"]._p.pPr.find(qn("w:pageBreakBefore")))
            self.assertIsNotNone(p_map["DANH MỤC HÌNH ẢNH"]._p.pPr.find(qn("w:pageBreakBefore")))
            self.assertIsNone(p_map["1. Tổng quan về chuẩn định dạng báo cáo"]._p.pPr.find(qn("w:pageBreakBefore")))
            self.assertIsNotNone(p_map["2. Quy trình xử lý và thông số kỹ thuật"]._p.pPr.find(qn("w:pageBreakBefore")))
            self.assertIsNotNone(p_map["3. Kết quả kiểm định và tài liệu trích dẫn"]._p.pPr.find(qn("w:pageBreakBefore")))
            self.assertIsNone(p_map["4. Phụ lục: Ma trận đối chiếu tiêu chuẩn mở rộng"]._p.pPr.find(qn("w:pageBreakBefore")))
            all_instrs = [el.text or "" for p in d_vn.paragraphs for el in p._p.findall(".//" + qn("w:instrText"))]
            self.assertTrue(any('TOC \\h \\z \\c "Bảng"' in ins for ins in all_instrs))
            self.assertTrue(any('TOC \\h \\z \\c "Hình"' in ins for ins in all_instrs))
            self.assertTrue(any("SEQ Bảng" in ins for ins in all_instrs))
            self.assertTrue(any("SEQ Hình" in ins for ins in all_instrs))

            tof_style = next((s for s in d_vn.styles if (s.name or "").lower() == "table of figures"), None)
            self.assertIsNotNone(tof_style)
            eff_tof_ascii = None
            cur_st = tof_style
            while cur_st is not None:
                st_rpr = cur_st.element.rPr
                if st_rpr is not None:
                    rf = st_rpr.find(qn("w:rFonts"))
                    if rf is not None and rf.get(qn("w:ascii")):
                        eff_tof_ascii = rf.get(qn("w:ascii"))
                        break
                cur_st = cur_st.base_style
            self.assertEqual(eff_tof_ascii, "Times New Roman")

            # Toàn bộ màu sắc sau chuẩn hóa theo bảng màu cơ bản đều thuộc thang xám
            for c_el in d_vn.element.body.findall(".//" + qn("w:color")):
                self.assertTrue(is_grayscale_hex(c_el.get(qn("w:val"))))
            for shd_el in d_vn.element.body.findall(".//" + qn("w:shd")):
                self.assertTrue(is_grayscale_hex(shd_el.get(qn("w:fill"))))

        # Kiểm chứng CLI --engine stdlib
        cli_dir = self.tmp_dir / "cli_examples_vn"
        subprocess.run(
            [
                sys.executable,
                str(examples_dir / "create_sample_report.py"),
                "--out-dir",
                str(cli_dir),
                "--engine",
                "stdlib",
            ],
            capture_output=True,
            text=True,
            check=True,
        )
        self.assertTrue((cli_dir / "bao_cao_mau_goc.docx").exists())
        self.assertTrue((cli_dir / "bao_cao_mau_chuan.docx").exists())
        self.assertTrue(audit_docx(str(cli_dir / "bao_cao_mau_chuan.docx"))["passed"])
        d_cli_stdlib = docx.Document(str(cli_dir / "bao_cao_mau_chuan.docx"))
        self.assertIn("DANH MỤC BẢNG BIỂU", [p.text for p in d_cli_stdlib.paragraphs])
        self.assertIn("DANH MỤC HÌNH ẢNH", [p.text for p in d_cli_stdlib.paragraphs])
        self.assertEqual("".join(p.text.strip() for p in d_cli_stdlib.sections[0].footer.paragraphs), "")
        self.assertEqual(d_cli_stdlib.sections[1]._sectPr.find(qn("w:pgNumType")).get(qn("w:fmt")), "lowerRoman")
        for idx in (1, 2, 3):
            fp_cli_std = d_cli_stdlib.sections[idx].footer.paragraphs[0]
            self.assertEqual(fp_cli_std.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertNotIn("Trang", fp_cli_std.text)
            self.assertTrue(
                any("PAGE" in (el.text or "") for el in fp_cli_std._p.findall(".//" + qn("w:instrText")))
            )

        if committed_vn.exists():
            d_committed = docx.Document(str(committed_vn))
            tof_entries = [
                p.text
                for p in d_committed.paragraphs
                if p.style and (p.style.name or "").lower() == "table of figures"
            ]
            self.assertTrue(any(t.startswith("Bảng 1.") for t in tof_entries))
            self.assertTrue(any(t.startswith("Bảng 2.") for t in tof_entries))
            self.assertTrue(any(t.startswith("Bảng 3.") for t in tof_entries))
            self.assertTrue(any(t.startswith("Hình 1.") for t in tof_entries))

    def test_page_number_style_nd30_both_engines(self) -> None:
        # 1. Tài liệu 1 section không có Header/Footer XML gốc: nd30 tự ẩn trang 1, đánh số 13pt đứng ở Header giữa
        raw_1sec = self.tmp_dir / "nd30_1sec.docx"
        doc1 = docx.Document()
        doc1.add_paragraph("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM").alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc1.add_paragraph("1. NỘI DUNG BÁO CÁO").runs[0].bold = True
        doc1.add_paragraph("Đoạn văn bản hành chính theo Nghị định 30/2020/NĐ-CP.")
        doc1.save(str(raw_1sec))

        # Kiểm tra file thô chưa có header/footer XML parts
        with zipfile.ZipFile(str(raw_1sec), "r") as zf:
            self.assertFalse(any(n.startswith("word/header") or n.startswith("word/footer") for n in zf.namelist()))

        nd30_preset = apply_preset_overrides(get_preset("vn-standard"), page_number_style="nd30")
        for eng in ("python-docx", "stdlib"):
            out1 = self.tmp_dir / f"nd30_1sec_{eng}.docx"
            stats = reformat_docx(str(raw_1sec), str(out1), preset_obj=nd30_preset, engine=eng)
            self.assertTrue(stats["audit"]["passed"])
            d_out = docx.Document(str(out1))
            sec0 = d_out.sections[0]
            self.assertTrue(sec0.different_first_page_header_footer, f"{eng}: nd30 must hide page 1")
            self.assertEqual("".join(p.text.strip() for p in sec0.first_page_header.paragraphs), "")
            self.assertEqual("".join(p.text.strip() for p in sec0.footer.paragraphs), "")
            hp = sec0.header.paragraphs[0]
            self.assertEqual(hp.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertIsNone(hp._p.pPr.find(qn("w:pBdr")), f"{eng}: nd30 header must not draw bottom border")
            instrs = [el.text or "" for el in hp._p.findall(".//" + qn("w:instrText"))]
            self.assertTrue(any("PAGE" in t for t in instrs), f"{eng}: missing PAGE field")
            self.assertNotIn("Trang", hp.text)
            self.assertNotIn("/", hp.text)
            val_runs = [r for r in hp.runs if r.text.strip()]
            self.assertTrue(val_runs and val_runs[0].font.size == Pt(13))
            self.assertFalse(bool(val_runs[0].font.italic))

            # Cho phép tắt ẩn trang 1 khi truyền --skip-first-page-hf never
            out_never = self.tmp_dir / f"nd30_1sec_never_{eng}.docx"
            reformat_docx(
                str(raw_1sec),
                str(out_never),
                preset_obj=nd30_preset,
                skip_first_page_hf="never",
                engine=eng,
            )
            self.assertFalse(docx.Document(str(out_never)).sections[0].different_first_page_header_footer)

        # 2. Chuyển từ file đã có Footer số trang mặc định (page_number_only) sang nd30:
        #    số trang chuyển lên Header giữa và xóa sạch số trang cũ ở Footer
        pre_vn = self.tmp_dir / "pre_vn_footer.docx"
        reformat_docx(str(raw_1sec), str(pre_vn), preset_name="vn-standard", engine="python-docx")
        for eng in ("python-docx", "stdlib"):
            out_migrated = self.tmp_dir / f"migrated_nd30_{eng}.docx"
            reformat_docx(str(pre_vn), str(out_migrated), preset_obj=nd30_preset, engine=eng)
            d_mig = docx.Document(str(out_migrated))
            self.assertEqual("".join(p.text.strip() for p in d_mig.sections[0].footer.paragraphs), "")
            self.assertTrue(
                any("PAGE" in (el.text or "") for el in d_mig.sections[0].header.paragraphs[0]._p.findall(".//" + qn("w:instrText")))
            )

    def test_page_number_style_thesis_and_frontmatter_roman_both_engines(self) -> None:
        raw_thesis = self.tmp_dir / "thesis_raw.docx"
        doc = docx.Document()
        # Section 0: Trang bìa có viền trang
        doc.sections[0]._sectPr.append(
            parse_xml(f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page"><w:top w:val="double" w:sz="12" w:space="24" w:color="1F1F1F"/></w:pgBorders>')
        )
        doc.add_paragraph("ĐỒ ÁN TỐT NGHIỆP", style="Title").alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph("Hà Nội, tháng 12 năm 2026").alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Section 1: Mục lục (chưa cài đặt pgNumType từ trước)
        sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec1._sectPr, "pgBorders")
        doc.add_paragraph("MỤC LỤC").runs[0].bold = True

        # Section 2: Nội dung chính (chưa cài đặt pgNumType start=1 từ trước)
        sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec2._sectPr, "pgBorders")
        doc.add_paragraph("1. MỞ ĐẦU").runs[0].bold = True
        doc.add_paragraph("Nội dung chương 1 của đồ án tốt nghiệp.")

        # Section 3: Phụ lục khổ ngang
        sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec3._sectPr, "pgBorders")
        sec3.orientation = WD_ORIENT.LANDSCAPE
        sec3.page_width = Cm(29.7)
        sec3.page_height = Cm(21.0)
        doc.add_paragraph("2. PHỤ LỤC").runs[0].bold = True
        doc.save(str(raw_thesis))

        thesis_preset = apply_preset_overrides(get_preset("vn-standard"), page_number_style="thesis")
        for eng in ("python-docx", "stdlib"):
            out_path = self.tmp_dir / f"thesis_{eng}.docx"
            stats = reformat_docx(str(raw_thesis), str(out_path), preset_obj=thesis_preset, engine=eng)
            self.assertTrue(stats["audit"]["passed"])
            d_out = docx.Document(str(out_path))
            self.assertEqual(len(d_out.sections), 4)

            # Sec 0 (Bìa): trống hoàn toàn
            self.assertEqual("".join(p.text.strip() for p in d_out.sections[0].footer.paragraphs), "")
            self.assertEqual("".join(p.text.strip() for p in d_out.sections[0].header.paragraphs), "")

            # Sec 1 (Mục lục): La Mã thường bắt đầu từ i, Footer giữa 12pt đứng
            pg_nt1 = d_out.sections[1]._sectPr.find(qn("w:pgNumType"))
            self.assertIsNotNone(pg_nt1, f"{eng}: sec1 missing pgNumType")
            self.assertEqual(pg_nt1.get(qn("w:fmt")), "lowerRoman")
            self.assertEqual(pg_nt1.get(qn("w:start")), "1")
            fp1 = d_out.sections[1].footer.paragraphs[0]
            self.assertEqual(fp1.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertTrue(any("PAGE" in (el.text or "") for el in fp1._p.findall(".//" + qn("w:instrText"))))

            # Sec 2 (Nội dung): Ả Rập bắt đầu lại từ 1
            pg_nt2 = d_out.sections[2]._sectPr.find(qn("w:pgNumType"))
            self.assertIsNotNone(pg_nt2, f"{eng}: sec2 missing pgNumType")
            self.assertEqual(pg_nt2.get(qn("w:fmt")), "decimal")
            self.assertEqual(pg_nt2.get(qn("w:start")), "1")

            # Sec 3 (Phụ lục Ngang): tiếp tục đánh số (không reset start=1), Footer giữa 12pt đứng
            pg_nt3 = d_out.sections[3]._sectPr.find(qn("w:pgNumType"))
            self.assertTrue(pg_nt3 is None or pg_nt3.get(qn("w:start")) != "1")
            fp3 = d_out.sections[3].footer.paragraphs[0]
            self.assertEqual(fp3.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            val_runs3 = [r for r in fp3.runs if r.text.strip()]
            self.assertTrue(val_runs3 and val_runs3[0].font.size == Pt(12))
            self.assertFalse(bool(val_runs3[0].font.italic))

            # Kiểm tra --inspect đọc đúng metadata pg_num_type và trạng thái footer
            insp = inspect_docx(str(out_path), engine=eng)
            self.assertEqual(insp["sections"][1]["pg_num_type"], {"fmt": "lowerRoman", "start": 1})
            self.assertEqual(insp["sections"][2]["pg_num_type"], {"fmt": "decimal", "start": 1})
            self.assertEqual(insp["sections"][1]["footer_state"], "page_number_only")
            self.assertTrue(insp["sections"][2]["has_page_number_field"])

        # Kiểm tra báo lỗi khi --page-start-section vượt phạm vi
        bad_preset = apply_preset_overrides(get_preset("vn-standard"), page_start_section=9)
        for eng in ("python-docx", "stdlib"):
            with self.assertRaises(ValueError):
                reformat_docx(str(raw_thesis), str(self.tmp_dir / f"bad_{eng}.docx"), preset_obj=bad_preset, engine=eng)

    def test_page_number_formats_tabs_sdt_conflicts_and_single_cover_both_engines(self) -> None:
        # 1. File có sẵn <w:sdt> số trang kiểu Word và Footer tùy chỉnh ở file khác
        raw_sdt = self.tmp_dir / "word_sdt_footer.docx"
        doc_sdt = docx.Document()
        doc_sdt.add_paragraph("1. NỘI DUNG").runs[0].bold = True
        doc_sdt.add_paragraph("Đoạn văn kiểm tra thay thế SDT và định dạng tab.")
        ftr_el = doc_sdt.sections[0].footer._element
        for ch in list(ftr_el):
            ftr_el.remove(ch)
        ftr_el.append(
            parse_xml(
                f'<w:sdt {nsdecls("w")}><w:sdtContent><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                f'<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
                f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r>'
                f'<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
            )
        )
        doc_sdt.save(str(raw_sdt))

        for eng in ("python-docx", "stdlib"):
            insp = inspect_docx(str(raw_sdt), engine=eng)
            self.assertEqual(insp["sections"][0]["footer_state"], "page_number_only", f"{eng}: sdt not recognized")

            # Đổi sang định dạng dash ("- X -") + kết hợp header-left + header-center page number + header-right
            combo_preset = apply_preset_overrides(
                get_preset("vn-standard"),
                page_number_pos="header-center",
                page_number_format="dash",
                page_number_size=11.0,
                page_number_italic=False,
            )
            out_combo = self.tmp_dir / f"combo_{eng}.docx"
            reformat_docx(
                str(raw_sdt),
                str(out_combo),
                preset_obj=combo_preset,
                header_left="Báo cáo 2026",
                header_right="BM-01",
                engine=eng,
            )
            d_combo = docx.Document(str(out_combo))
            # SDT cũ ở footer phải được dọn sạch
            self.assertIsNone(d_combo.sections[0].footer._element.find(qn("w:sdt")))
            self.assertEqual("".join(p.text.strip() for p in d_combo.sections[0].footer.paragraphs), "")
            hp = d_combo.sections[0].header.paragraphs[0]
            self.assertIn("Báo cáo 2026", hp.text)
            self.assertIn("BM-01", hp.text)
            self.assertIn("- ", hp.text)
            self.assertIn(" -", hp.text)
            self.assertIsNotNone(hp._p.pPr.find(qn("w:pBdr")))
            tabs = hp._p.pPr.find(qn("w:tabs")).findall(qn("w:tab"))
            tab_vals = {t.get(qn("w:val")): int(t.get(qn("w:pos"))) for t in tabs if t.get(qn("w:val")) in ("center", "right")}
            self.assertIn("center", tab_vals)
            self.assertIn("right", tab_vals)
            self.assertAlmostEqual(tab_vals["center"] * 2.54 / 1440.0, 8.0, delta=0.1)
            self.assertAlmostEqual(tab_vals["right"] * 2.54 / 1440.0, 16.0, delta=0.1)

        # 2. Kiểm tra bảo vệ Footer tùy chỉnh vs --force-page-numbers và --no-page-numbers
        raw_custom = self.tmp_dir / "custom_ftr.docx"
        doc_c = docx.Document()
        doc_c.sections[0].footer.paragraphs[0].text = "Bản quyền Công ty X"
        doc_c.add_paragraph("1. MỞ ĐẦU").runs[0].bold = True
        doc_c.add_paragraph("Nội dung chính.")
        doc_c.save(str(raw_custom))

        center_num = apply_preset_overrides(
            get_preset("vn-standard"),
            page_number_pos="footer-center",
            page_number_format="x-of-y",
        )
        for eng in ("python-docx", "stdlib"):
            out_kept = self.tmp_dir / f"kept_{eng}.docx"
            st_kept = reformat_docx(str(raw_custom), str(out_kept), preset_obj=center_num, engine=eng)
            self.assertTrue(any("Footer tùy chỉnh" in w for w in st_kept["warnings"]), f"{eng}: missing conflict warning")
            self.assertEqual(docx.Document(str(out_kept)).sections[0].footer.paragraphs[0].text, "Bản quyền Công ty X")

            out_forced = self.tmp_dir / f"forced_{eng}.docx"
            reformat_docx(str(raw_custom), str(out_forced), preset_obj=center_num, force_page_numbers=True, engine=eng)
            fp_f = docx.Document(str(out_forced)).sections[0].footer.paragraphs[0]
            self.assertEqual(fp_f.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertIn("/", fp_f.text)

            # --footer-left kèm --no-page-numbers chỉ chèn chữ trái, không chèn PAGE
            no_pn_preset = apply_preset_overrides(get_preset("vn-standard"), no_page_numbers=True)
            out_nopn = self.tmp_dir / f"nopn_{eng}.docx"
            reformat_docx(str(raw_custom), str(out_nopn), preset_obj=no_pn_preset, footer_left="Đơn vị A", engine=eng)
            fp_n = docx.Document(str(out_nopn)).sections[0].footer.paragraphs[0]
            self.assertEqual(fp_n.text, "Đơn vị A")
            self.assertEqual(len(fp_n._p.findall(".//" + qn("w:instrText"))), 0)

        # 3. Tài liệu 1 section có trang bìa (Title + Page Break) tự ẩn trang 1 ở chế độ auto
        raw_1cover = self.tmp_dir / "single_sec_cover.docx"
        doc_sc = docx.Document()
        p_t = doc_sc.add_paragraph("BÁO CÁO KỸ THUẬT", style="Title")
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_br = doc_sc.add_paragraph("Hà Nội, tháng 12 năm 2026")
        p_br.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_br.add_run().add_break(docx.enum.text.WD_BREAK.PAGE)
        doc_sc.add_paragraph("1. MỞ ĐẦU").runs[0].bold = True
        doc_sc.add_paragraph("Nội dung trang 2.")
        doc_sc.save(str(raw_1cover))

        for eng in ("python-docx", "stdlib"):
            out_sc = self.tmp_dir / f"single_sec_cover_{eng}.docx"
            reformat_docx(str(raw_1cover), str(out_sc), preset_name="vn-standard", engine=eng)
            d_sc = docx.Document(str(out_sc))
            self.assertTrue(d_sc.sections[0].different_first_page_header_footer, f"{eng}: 1-sec cover should hide page 1")

        # 4. Kiểm tra CLI truyền đầy đủ cờ đánh số trang mới (và kiểm chứng page-of-total ở footer-right)
        cli_out = self.tmp_dir / "cli_pn_out.docx"
        subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "format_docx.py"),
                str(raw_sdt),
                "-o",
                str(cli_out),
                "--page-number-pos",
                "footer-left",
                "--page-number-format",
                "page",
                "--page-number-label",
                "Page",
                "--page-number-size",
                "11",
                "--no-page-number-italic",
                "--force-page-numbers",
            ],
            capture_output=True,
            text=True,
            check=True,
        )
        d_cli = docx.Document(str(cli_out))
        fp_cli = d_cli.sections[0].footer.paragraphs[0]
        self.assertEqual(fp_cli.alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertIn("Page", fp_cli.text)
        self.assertNotIn("/", fp_cli.text)

        cli_pot_out = self.tmp_dir / "cli_pot_out.docx"
        subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "format_docx.py"),
                str(raw_sdt),
                "-o",
                str(cli_pot_out),
                "--page-number-pos",
                "footer-right",
                "--page-number-format",
                "page-of-total",
            ],
            capture_output=True,
            text=True,
            check=True,
        )
        fp_pot = docx.Document(str(cli_pot_out)).sections[0].footer.paragraphs[0]
        self.assertEqual(fp_pot.alignment, WD_ALIGN_PARAGRAPH.RIGHT)
        self.assertIn("Trang", fp_pot.text)
        self.assertIn("/", fp_pot.text)

    def test_seq_captions_and_table_of_figures_both_engines(self) -> None:
        raw_path = self.tmp_dir / "seq_tof_raw.docx"
        doc = docx.Document()
        doc.add_paragraph("DANH MỤC BẢNG BIỂU").alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_tof = doc.add_paragraph()
        for ftype, instr in (("begin", None), (None, ' TOC \\h \\z \\c "Bảng" '), ("separate", None)):
            r = p_tof.add_run()
            if ftype:
                r._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="{ftype}"/>'))
            else:
                r._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve">{instr}</w:instrText>'))
        p_tof.add_run("(Danh mục bảng)")
        p_tof.add_run()._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))

        p_cap = doc.add_paragraph()
        r0 = p_cap.add_run("Bảng ")
        r0.font.name = "Arial"
        p_cap.add_run()._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
        p_cap.add_run()._r.append(
            parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> SEQ Bảng \\* ARABIC </w:instrText>')
        )
        p_cap.add_run()._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))
        p_cap.add_run("1")
        p_cap.add_run()._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))
        r_tail = p_cap.add_run(". Kết quả đo lường hệ thống.")
        r_tail.font.name = "Arial"

        tbl = doc.add_table(rows=2, cols=2, style="Table Grid")
        tbl.cell(0, 0).text = "STT"
        tbl.cell(0, 1).text = "Giá trị"
        tbl.cell(1, 0).text = "1"
        tbl.cell(1, 1).text = "100"
        doc.save(str(raw_path))

        for eng in ("python-docx", "stdlib"):
            out_path = self.tmp_dir / f"seq_tof_{eng}.docx"
            stats = reformat_docx(str(raw_path), str(out_path), preset_name="vn-standard", engine=eng)
            self.assertTrue(stats["audit"]["passed"])
            self.assertEqual(stats["captions_formatted"], 1, f"{eng}: SEQ caption not formatted")

            d_out = docx.Document(str(out_path))
            cap_p = next(p for p in d_out.paragraphs if "Kết quả đo lường hệ thống" in p.text)
            self.assertEqual(cap_p.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertTrue(cap_p.paragraph_format.keep_with_next)
            for r in cap_p.runs:
                self.assertEqual(r.font.name, "Times New Roman")
                self.assertEqual(r.font.size, Pt(11.5))
                self.assertTrue(r.font.italic)

            tof_style = next(s for s in d_out.styles if (s.name or "").lower() == "table of figures")
            rf = tof_style.element.rPr.find(qn("w:rFonts"))
            self.assertIsNotNone(rf)
            self.assertEqual(rf.get(qn("w:ascii")), "Times New Roman")
            self.assertEqual(rf.get(qn("w:eastAsia")), "Times New Roman")

    def test_major_section_page_break_before_and_override_both_engines(self) -> None:
        raw_path = self.tmp_dir / "major_sections_raw.docx"
        doc = docx.Document()

        # Section 0: Bìa
        doc.sections[0]._sectPr.append(
            parse_xml(f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page"><w:top w:val="single" w:sz="8" w:space="24" w:color="1F1F1F"/></w:pgBorders>')
        )
        doc.add_paragraph("BÁO CÁO NGHIÊN CỨU", style="Title").alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Section 1: Tiền nội dung (MỤC LỤC + DANH MỤC BẢNG BIỂU + DANH MỤC HÌNH ẢNH)
        sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec1._sectPr, "pgBorders")
        doc.add_paragraph("MỤC LỤC").alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph("(Nội dung mục lục)")
        doc.add_paragraph("DANH MỤC BẢNG BIỂU").alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph("(Danh mục bảng)")
        doc.add_paragraph("DANH MỤC HÌNH ẢNH").alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph("(Danh mục hình)")

        # Section 2: Nội dung chính (1., 2., 3. sau page break thủ công, bảng rồi 4., và TÀI LIỆU THAM KHẢO)
        sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec2._sectPr, "pgBorders")
        doc.add_paragraph("1. Giới thiệu chung").runs[0].bold = True
        doc.add_paragraph("1.1. Phạm vi nghiên cứu").runs[0].bold = True
        doc.add_paragraph("Phụ lục này trình bày chi tiết cấu trúc mẫu.")
        doc.add_paragraph("Kết luận cho thấy tốc độ xử lý ổn định.")

        doc.add_paragraph("2. Phương pháp thực hiện").runs[0].bold = True
        p_manual_br = doc.add_paragraph("Đoạn kết thúc mục 2 kèm ngắt trang thủ công.")
        p_manual_br.add_run().add_break(docx.enum.text.WD_BREAK.PAGE)

        # Mục 3 ngay sau ngắt trang thủ công: không được gán thêm pageBreakBefore để tránh trang trắng
        doc.add_paragraph("3. Kết quả thực nghiệm").runs[0].bold = True
        p_br_before_tbl = doc.add_paragraph()
        p_br_before_tbl.add_run().add_break(docx.enum.text.WD_BREAK.PAGE)
        tbl = doc.add_table(rows=2, cols=2, style="Table Grid")
        tbl.cell(0, 0).text = "STT"
        tbl.cell(0, 1).text = "Chỉ số"
        tbl.cell(1, 0).text = "1"
        tbl.cell(1, 1).text = "99"

        # Mục 4 sau bảng: bảng đã tiêu thụ ngắt trang trước đó nên Mục 4 phải sang trang mới
        doc.add_paragraph("4. Thảo luận mở rộng").runs[0].bold = True
        doc.add_paragraph("Nội dung thảo luận.")
        p_refs = doc.add_paragraph("TÀI LIỆU THAM KHẢO")
        p_refs.runs[0].bold = True
        doc.add_paragraph("[1] Nghị định số 30/2020/NĐ-CP.")

        # Section 3: Phụ lục riêng section (mục đầu tiên trong section mới không cần pageBreakBefore)
        sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
        remove_xml_child(sec3._sectPr, "pgBorders")
        doc.add_paragraph("PHỤ LỤC A: BẢNG SỐ LIỆU").runs[0].bold = True
        doc.save(str(raw_path))

        def _has_pbb(p) -> bool:
            pPr = p._p.pPr
            if pPr is None:
                return False
            el = pPr.find(qn("w:pageBreakBefore"))
            if el is None:
                return False
            return (el.get(qn("w:val")) or "1").lower() not in ("0", "false", "off")

        for eng in ("python-docx", "stdlib"):
            out_path = self.tmp_dir / f"major_pb_{eng}.docx"
            stats = reformat_docx(str(raw_path), str(out_path), preset_name="vn-standard", engine=eng)
            self.assertTrue(stats["audit"]["passed"], f"{eng}: {stats['audit']['issues']}")
            self.assertEqual(stats["section_page_breaks"], 5, f"{eng}: unexpected break count")

            d_out = docx.Document(str(out_path))
            by_txt = {p.text: p for p in d_out.paragraphs if p.text.strip()}

            # Mục đầu tiên mỗi section không gán pageBreakBefore
            self.assertFalse(_has_pbb(by_txt["MỤC LỤC"]), eng)
            self.assertFalse(_has_pbb(by_txt["1. Giới thiệu chung"]), eng)
            self.assertFalse(_has_pbb(by_txt["PHỤ LỤC A: BẢNG SỐ LIỆU"]), eng)

            # Các mục lớn kế tiếp trong cùng section phải sang trang mới
            for title_txt in (
                "DANH MỤC BẢNG BIỂU",
                "DANH MỤC HÌNH ẢNH",
                "2. Phương pháp thực hiện",
                "4. Thảo luận mở rộng",
                "TÀI LIỆU THAM KHẢO",
            ):
                self.assertTrue(_has_pbb(by_txt[title_txt]), f"{eng}: missing pageBreakBefore on {title_txt}")
                self.assertTrue(by_txt[title_txt].paragraph_format.keep_with_next, eng)

            # Mục 3 ngay sau <w:br w:type="page"/> không bị chèn trùng pageBreakBefore
            self.assertFalse(_has_pbb(by_txt["3. Kết quả thực nghiệm"]), f"{eng}: duplicate break before 3.")

            # Heading 2 và câu văn xuôi không bị ngắt trang
            self.assertFalse(_has_pbb(by_txt["1.1. Phạm vi nghiên cứu"]), eng)
            self.assertFalse(_has_pbb(by_txt["Phụ lục này trình bày chi tiết cấu trúc mẫu."]), eng)
            self.assertFalse(_has_pbb(by_txt["Kết luận cho thấy tốc độ xử lý ổn định."]), eng)

            # Tắt với --no-section-page-break / section_page_break=False (kể cả khi format lại file đã có pageBreakBefore)
            no_pb_preset = apply_preset_overrides(get_preset("vn-standard"), section_page_break=False)
            out_nopb = self.tmp_dir / f"major_nopb_{eng}.docx"
            stats_nopb = reformat_docx(str(out_path), str(out_nopb), preset_obj=no_pb_preset, engine=eng)
            self.assertEqual(stats_nopb["section_page_breaks"], 0)
            d_nopb = docx.Document(str(out_nopb))
            for p in d_nopb.paragraphs:
                self.assertFalse(_has_pbb(p), f"{eng}: lingering pageBreakBefore on {p.text!r}")

        # Kiểm chứng CLI --no-section-page-break
        cli_nopb = self.tmp_dir / "cli_major_nopb.docx"
        subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "format_docx.py"),
                str(raw_path),
                "-o",
                str(cli_nopb),
                "--no-section-page-break",
            ],
            capture_output=True,
            text=True,
            check=True,
        )
        for p in docx.Document(str(cli_nopb)).paragraphs:
            self.assertFalse(_has_pbb(p))

    def test_coverless_frontmatter_roman_and_no_frontmatter_cli_both_engines(self) -> None:
        raw_coverless = self.tmp_dir / "coverless_frontmatter.docx"
        doc = docx.Document()
        doc.add_paragraph("MỤC LỤC").alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph("(Danh mục nội dung)")
        doc.add_paragraph("DANH MỤC BẢNG BIỂU").alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph("(Danh mục bảng)")
        doc.add_section(WD_SECTION.NEW_PAGE)
        doc.add_paragraph("1. MỞ ĐẦU").runs[0].bold = True
        doc.add_paragraph("Nội dung chính của báo cáo không trang bìa.")
        doc.save(str(raw_coverless))

        for eng in ("python-docx", "stdlib"):
            out_path = self.tmp_dir / f"coverless_fm_{eng}.docx"
            stats = reformat_docx(str(raw_coverless), str(out_path), preset_name="vn-standard", engine=eng)
            self.assertTrue(stats["audit"]["passed"])
            d_out = docx.Document(str(out_path))
            pg0 = d_out.sections[0]._sectPr.find(qn("w:pgNumType"))
            pg1 = d_out.sections[1]._sectPr.find(qn("w:pgNumType"))
            self.assertIsNotNone(pg0, f"{eng}: sec0 frontmatter should get pgNumType")
            self.assertEqual(pg0.get(qn("w:fmt")), "lowerRoman")
            self.assertEqual(pg0.get(qn("w:start")), "1")
            self.assertIsNotNone(pg1, f"{eng}: sec1 content should restart at 1")
            self.assertEqual(pg1.get(qn("w:fmt")), "decimal")
            self.assertEqual(pg1.get(qn("w:start")), "1")
            for idx in (0, 1):
                fp = d_out.sections[idx].footer.paragraphs[0]
                self.assertEqual(fp.alignment, WD_ALIGN_PARAGRAPH.CENTER)
                self.assertTrue(any("PAGE" in (el.text or "") for el in fp._p.findall(".//" + qn("w:instrText"))))

        # Kiểm chứng CLI --no-frontmatter-roman tắt số La Mã ở sec0
        cli_nofm = self.tmp_dir / "cli_coverless_nofm.docx"
        subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "format_docx.py"),
                str(raw_coverless),
                "-o",
                str(cli_nofm),
                "--no-frontmatter-roman",
            ],
            capture_output=True,
            text=True,
            check=True,
        )
        d_cli = docx.Document(str(cli_nofm))
        self.assertEqual("".join(p.text.strip() for p in d_cli.sections[0].footer.paragraphs), "")
        self.assertTrue(
            any("PAGE" in (el.text or "") for el in d_cli.sections[1].footer.paragraphs[0]._p.findall(".//" + qn("w:instrText")))
        )



if __name__ == "__main__":
    unittest.main(verbosity=2)
