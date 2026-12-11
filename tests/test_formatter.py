"""
test_formatter.py
=================
Kiểm thử toàn diện bộ định dạng tài liệu .docx (format_docx.py),
động cơ dự phòng thuần Python (stdlib_fallback.py), cơ chế đóng gói
cho Gemini Web (package_gemini_web.py) và các ca biên thực tế.
"""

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
from docx.shared import Cm, Inches, Pt

import reformat_report
from docx_helpers import set_table_borders, set_table_fixed_widths
from format_docx import audit_docx, inspect_docx, reformat_docx
from install_skill import resolve_target_roots, sync_skill_to_root
from package_gemini_web import BUNDLE_FILES, build_gemini_web_bundle
from package_skill import AGENT_BUNDLE_FILES, WEB_BUNDLE_FILES, build_agent_bundle, build_web_bundle
from report_presets import apply_preset_overrides, get_preset, parse_margins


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
            h1_border=False,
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
        self.assertIsNone(h1_p._p.pPr.find(qn("w:pBdr")))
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
        self.assertTrue(any("JUSTIFY" in issue for issue in info["issues"]))
        with self.assertRaises(ValueError):
            get_preset("modern")
        with self.assertRaises(ValueError):
            get_preset("vn-admin")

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


if __name__ == "__main__":
    unittest.main(verbosity=2)
