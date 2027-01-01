"""
test_formatting_rules.py
========================
Kiểm thử đầy đủ các quy tắc định dạng cốt lõi của vn-standard v1.0.0 trên cả hai
backend (`python-docx` và `stdlib`):
- Khổ giấy A4, lề chuẩn, bảo toàn trang Ngang (kể cả trên stdlib)
- Heading 1–4 (Heading 1 căn giữa IN HOA <w:caps/>, --h1-align left, --h1-border, sang trang mục lớn)
- TOC 1–4 phân cấp (TOC 1 đậm 0cm, TOC 2 0.5cm, TOC 3 1.0cm), TableofFigures chữ đứng, Caption style, <w:updateFields/>
- Bảng màu cơ bản 4 màu & trung hòa màu nổi
- Bảng dữ liệu (JUSTIFY chữ, STT giữa, số phải, xóa tcBorders xung đột, 4 cạnh #808080, thu gọn đoạn trống sau bảng cuối)
- Tách \n trong JUSTIFY, co giãn ảnh, bảo vệ trang bìa & cờ tùy chọn --cover-border
- Hỗ trợ Word tiếng Việt (styleId bản địa hóa) & bảo toàn 100% văn bản gốc
"""

import os
import struct
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
import zlib
from pathlib import Path

import docx
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from backend_docx import set_table_borders, set_table_fixed_widths, set_xml_child_ordered
from doc_analyzer import CanonicalStyleRegistry, extract_paragraph_text
from format_docx import audit_docx, inspect_docx, reformat_docx
from report_spec import (
    CT_NS,
    MC_NS,
    REL_NS,
    SECTPR_ORDER,
    SETTINGS_CONTENT_TYPE,
    SETTINGS_REL_TYPE,
    STYLES_CONTENT_TYPE,
    STYLES_REL_TYPE,
    W_NS,
    apply_spec_overrides,
    get_preset,
    resolve_opc_target,
)


def _w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def _make_tiny_png(path: Path, width: int = 800, height: int = 200) -> Path:
    def _chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    row = b"\x00" + (b"\xee\xee\xee" * width)
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    png = (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"IDAT", zlib.compress(row * height, level=1))
        + _chunk(b"IEND", b"")
    )
    path.write_bytes(png)
    return path


def _read_xml_from_docx(path: Path, member: str) -> ET.Element:
    with zipfile.ZipFile(path, "r") as zf:
        return ET.fromstring(zf.read(member))


class TestFormattingRulesBothEngines(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix="docx_fmt_rules_")
        self.tmp_dir = Path(self.tmp.name)
        self.png_path = _make_tiny_png(self.tmp_dir / "img.png")

    def tearDown(self):
        self.tmp.cleanup()

    def _build_comprehensive_messy_doc(self, path: Path) -> Path:
        doc = docx.Document()
        # Sec 0: Cover (Letter, no border initially)
        sec0 = doc.sections[0]
        sec0.page_width = Inches(8.5)
        sec0.page_height = Inches(11.0)
        sec0.left_margin = Cm(1.5)
        p_t = doc.add_paragraph(style="Title")
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rt = p_t.add_run("BÁO CÁO THỬ NGHIỆM")
        rt.font.name = "Arial"
        rt.font.size = Pt(22)
        rt.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
        p_loc = doc.add_paragraph("Hà Nội, tháng 12 năm 2026")
        p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Sec 1: Frontmatter (TOC + TOF + cached TOC/TOF paragraphs)
        sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
        sec1.page_width = Inches(8.5)
        sec1.page_height = Inches(11.0)
        p_ml = doc.add_paragraph()
        p_ml.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rml = p_ml.add_run("MỤC LỤC")
        rml.font.name = "Arial"
        rml.font.bold = True

        # TOC field (1-4) + cached TOC1/TOC2/TOC3
        p_toc = doc.add_paragraph()
        for kind, val in (("begin", None), (None, ' TOC \\o "1-4" \\h \\z \\u '), ("separate", None), ("end", None)):
            r = p_toc.add_run()
            if kind:
                r._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="{kind}"/>'))
            else:
                r._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve">{val}</w:instrText>'))

        p_dm = doc.add_paragraph()
        rdm = p_dm.add_run("DANH MỤC BẢNG BIỂU")
        rdm.font.bold = True
        p_tof = doc.add_paragraph()
        for kind, val in (("begin", None), (None, ' TOC \\h \\z \\c "Bảng" '), ("separate", None), ("end", None)):
            r = p_tof.add_run()
            if kind:
                r._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="{kind}"/>'))
            else:
                r._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve">{val}</w:instrText>'))

        # Sec 2: Main Content (H1-H4, JUSTIFY \n, color, image, SEQ caption, table with conflicting tcBorders)
        sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
        sec2.page_width = Inches(8.5)
        sec2.page_height = Inches(11.0)

        for txt in (
            "1. Tổng quan hệ thống",
            "1.1. Kiến trúc lõi",
            "1.1.1. Phân tầng xử lý",
            "1.1.1.1. Chi tiết vận hành",
        ):
            p = doc.add_paragraph()
            r = p.add_run(txt)
            r.font.name = "Tahoma"
            r.font.bold = True
            r.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)

        p_soft = doc.add_paragraph()
        p_soft.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        rs = p_soft.add_run("Đoạn văn thứ nhất cần tách.\nĐoạn văn thứ hai sau ngắt dòng mềm.")
        rs.font.name = "Calibri"
        rs.font.color.rgb = RGBColor(0x00, 0x70, 0xC0)

        p_ref = doc.add_paragraph("[1] Tài liệu trích dẫn mẫu không thụt đầu dòng.")
        p_ref.runs[0].font.name = "Arial"

        p_code = doc.add_paragraph()
        rc = p_code.add_run("py -3 scripts/format_docx.py input.docx")
        rc.font.name = "Courier New"

        p_img = doc.add_paragraph()
        p_img.add_run().add_picture(str(self.png_path), width=Cm(21.0))

        # SEQ caption (direct italic + blue color)
        p_cap = doc.add_paragraph()
        r_c1 = p_cap.add_run("Bảng ")
        r_c1.font.italic = True
        r_c1.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
        for kind, val in (("begin", None), (None, " SEQ Bảng \\* ARABIC "), ("separate", None)):
            r = p_cap.add_run()
            if kind:
                r._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="{kind}"/>'))
            else:
                r._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve">{val}</w:instrText>'))
        r_num = p_cap.add_run("1")
        r_num.font.italic = True
        r_end = p_cap.add_run()
        r_end._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))
        r_c2 = p_cap.add_run(". Thông số đo kiểm hệ thống.")
        r_c2.font.italic = True

        # Data table (oversized 20cm + conflicting top tcBorders=none + flashy shading)
        tbl = doc.add_table(rows=3, cols=4, style="Table Grid")
        set_table_fixed_widths(tbl, [5.0, 5.0, 5.0, 5.0])
        rows_data = [
            ("STT", "Hạng mục", "Mô tả chi tiết", "Giá trị"),
            ("1", "Tốc độ", "Xử lý chuẩn hóa tệp lớn", "98.5%"),
            ("2", "Độ phủ", "Đối xứng giữa hai động cơ", "100"),
        ]
        for r_i, vals in enumerate(rows_data):
            for c_i, val in enumerate(vals):
                cell = tbl.cell(r_i, c_i)
                cell.text = val
                tcPr = cell._tc.get_or_add_tcPr()
                tcPr.append(
                    parse_xml(f'<w:tcBorders {nsdecls("w")}><w:top w:val="none" w:sz="0" w:color="auto"/></w:tcBorders>')
                )
                tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:fill="FFCC00"/>'))

        # Second H1 in same section -> should trigger pageBreakBefore
        p_h1b = doc.add_paragraph()
        r_h1b = p_h1b.add_run("2. Kết luận và đề xuất")
        r_h1b.font.bold = True

        # Sec 3: Landscape with trailing table
        sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
        sec3.orientation = WD_ORIENT.LANDSCAPE
        sec3.page_width = Inches(11.0)
        sec3.page_height = Inches(8.5)
        p_app = doc.add_paragraph()
        r_app = p_app.add_run("3. Phụ lục ma trận ngang")
        r_app.font.bold = True
        ltbl = doc.add_table(rows=2, cols=3, style="Table Grid")
        set_table_fixed_widths(ltbl, [10.0, 10.0, 10.0])
        for r_i, vals in enumerate([("STT", "Cột A", "Cột B"), ("1", "Nội dung dài", "123")]):
            for c_i, val in enumerate(vals):
                ltbl.cell(r_i, c_i).text = val

        doc.save(str(path))
        return path

    def test_core_rules_h1_to_h4_toc_caption_tables_landscape_both_engines(self):
        raw = self._build_comprehensive_messy_doc(self.tmp_dir / "messy.docx")

        for engine in ("python-docx", "stdlib"):
            with self.subTest(engine=engine):
                out = self.tmp_dir / f"out_{engine}.docx"
                spec = apply_spec_overrides(get_preset(), cover_border=True)
                stats = reformat_docx(str(raw), str(out), preset_obj=spec, engine=engine)

                self.assertTrue(stats["audit"]["passed"], stats["audit"]["issues"])
                self.assertTrue(stats["audit"]["update_fields_enabled"])
                self.assertEqual(stats["justified_splits"], 1)
                self.assertEqual(stats["images_resized"], 1)
                self.assertEqual(stats["headings_formatted"], 6)

                doc_xml = _read_xml_from_docx(out, "word/document.xml")
                styles_xml = _read_xml_from_docx(out, "word/styles.xml")
                settings_xml = _read_xml_from_docx(out, "word/settings.xml")
                reg = CanonicalStyleRegistry(styles_xml, W_NS)

                # updateFields bật
                uf = settings_xml.find(_w("updateFields"))
                self.assertIsNotNone(uf)
                self.assertEqual(uf.get(_w("val")), "true")

                # Kiểm tra 4 cấp Heading & H1 căn giữa IN HOA (không đổi ký tự gốc)
                body = doc_xml.find(_w("body"))
                h1_paras = []
                h4_paras = []
                cap_paras = []
                for p in body.findall(_w("p")):
                    txt = extract_paragraph_text(p, W_NS).strip()
                    pPr = p.find(_w("pPr"))
                    ps = pPr.find(_w("pStyle")) if pPr is not None else None
                    sid = ps.get(_w("val")) if ps is not None else None
                    lvl = reg.heading_level_for_style(sid)
                    if lvl == 1:
                        h1_paras.append((txt, p))
                    elif lvl == 4:
                        h4_paras.append((txt, p))
                    if txt.startswith("Bảng 1."):
                        cap_paras.append(p)

                self.assertEqual(len(h1_paras), 3)
                self.assertEqual(h1_paras[0][0], "1. Tổng quan hệ thống")  # bảo toàn chữ gốc
                self.assertEqual(h1_paras[0][1].find(_w("pPr")).find(_w("jc")).get(_w("val")), "center")
                self.assertIsNotNone(h1_paras[1][1].find(_w("pPr")).find(_w("pageBreakBefore")))
                self.assertEqual(len(h4_paras), 1)
                self.assertEqual(h4_paras[0][1].find(_w("pPr")).find(_w("jc")).get(_w("val")), "left")

                # Caption dùng style Caption & KHÔNG có <w:i/> trực tiếp trên run
                self.assertEqual(len(cap_paras), 1)
                self.assertEqual(
                    reg.canonical_name_for_id(cap_paras[0].find(_w("pPr")).find(_w("pStyle")).get(_w("val"))),
                    "caption",
                )
                for r in cap_paras[0].findall(f".//{_w('r')}"):
                    rPr = r.find(_w("rPr"))
                    if rPr is not None:
                        self.assertIsNone(rPr.find(_w("i")))

                # TOC 1..4 & TableofFigures style chuẩn
                toc1_id = reg.style_id_for_canonical("toc 1")
                toc2_id = reg.style_id_for_canonical("toc 2")
                toc3_id = reg.style_id_for_canonical("toc 3")
                toc4_id = reg.style_id_for_canonical("toc 4")
                tof_id = reg.style_id_for_canonical("table of figures")
                self.assertIsNotNone(toc1_id)
                self.assertIsNotNone(toc4_id)
                self.assertIsNotNone(tof_id)
                styles_by_id = {s.get(_w("styleId")): s for s in styles_xml.findall(_w("style"))}
                self.assertIsNotNone(styles_by_id[toc1_id].find(_w("rPr")).find(_w("b")))
                self.assertIsNotNone(styles_by_id[toc1_id].find(_w("rPr")).find(_w("caps")))
                self.assertEqual(styles_by_id[toc2_id].find(_w("pPr")).find(_w("ind")).get(_w("left")), "283")
                self.assertEqual(styles_by_id[toc3_id].find(_w("pPr")).find(_w("ind")).get(_w("left")), "567")
                self.assertEqual(styles_by_id[tof_id].find(_w("rPr")).find(_w("i")).get(_w("val")), "0")

                # Bảng dữ liệu: xóa tcBorders, viền #808080 đủ 4 cạnh, JUSTIFY chữ, STT giữa, số phải, Landscape 24.7cm
                tbls = body.findall(_w("tbl"))
                self.assertEqual(len(tbls), 2)
                for tbl in tbls:
                    # tblPr nằm ở vị trí đầu tiên (sửa lỗi stdlib v0.4.0)
                    self.assertEqual(list(tbl)[0].tag, _w("tblPr"))
                    bdr = tbl.find(_w("tblPr")).find(_w("tblBorders"))
                    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                        self.assertEqual(bdr.find(_w(side)).get(_w("color")), "808080")
                        self.assertEqual(bdr.find(_w(side)).get(_w("val")), "single")
                    for tc in tbl.findall(f".//{_w('tc')}"):
                        self.assertIsNone(tc.find(_w("tcPr")).find(_w("tcBorders")))

                # Kiểm tra căn lề ô bảng 1
                row1_tcs = tbls[0].findall(_w("tr"))[1].findall(_w("tc"))
                self.assertEqual(row1_tcs[0].find(_w("p")).find(_w("pPr")).find(_w("jc")).get(_w("val")), "center")
                self.assertEqual(row1_tcs[2].find(_w("p")).find(_w("pPr")).find(_w("jc")).get(_w("val")), "both")
                self.assertEqual(row1_tcs[3].find(_w("p")).find(_w("pPr")).find(_w("jc")).get(_w("val")), "right")

                # Kiểm tra Landscape được bảo toàn ở cả 2 engine (sửa lỗi stdlib v0.4.0)
                info = inspect_docx(str(out), engine=engine)
                self.assertEqual(info["sections"][3]["orientation"], "landscape")
                self.assertEqual(info["sections"][3]["printable_cm"], 24.7)
                # Kiểm tra --cover-border đã vẽ khung đôi #000000 ở section 0
                self.assertTrue(info["sections"][0]["has_pg_borders"])
                # Kiểm tra đoạn trống sau bảng cuối đã được thu gọn (sz=2)
                non_sect = [c for c in list(body) if c.tag != _w("sectPr")]
                self.assertEqual(non_sect[-1].tag, _w("p"))
                self.assertEqual(non_sect[-1].find(_w("pPr")).find(_w("rPr")).find(_w("sz")).get(_w("val")), "2")

    def test_h1_align_left_and_h1_border_overrides_both_engines(self):
        raw = self.tmp_dir / "h1_opt.docx"
        doc = docx.Document()
        p = doc.add_paragraph()
        p.add_run("1. Tổng quan").bold = True
        doc.add_paragraph("Nội dung văn bản bình thường.")
        doc.save(str(raw))

        spec = apply_spec_overrides(get_preset(), h1_align="left", h1_border=True, h1_uppercase=False)
        for engine in ("python-docx", "stdlib"):
            with self.subTest(engine=engine):
                out = self.tmp_dir / f"h1_opt_{engine}.docx"
                reformat_docx(str(raw), str(out), preset_obj=spec, engine=engine)
                doc_xml = _read_xml_from_docx(out, "word/document.xml")
                p0 = doc_xml.find(_w("body")).findall(_w("p"))[0]
                pPr = p0.find(_w("pPr"))
                self.assertEqual(pPr.find(_w("jc")).get(_w("val")), "left")
                self.assertIsNotNone(pPr.find(_w("pBdr")))
                caps = p0.find(_w("r")).find(_w("rPr")).find(_w("caps"))
                self.assertTrue(caps is None or caps.get(_w("val")) == "0")

    def test_vietnamese_localized_word_style_ids_both_engines(self):
        """File lưu từ Microsoft Word tiếng Việt (u1, Mucluc1, Banghinhminhhoa, Tiu, LiBang) phải được xử lý chuẩn."""
        src = ROOT / "examples" / "bao_cao_mau_chuan.docx"
        self.assertTrue(src.exists())

        for engine in ("python-docx", "stdlib"):
            with self.subTest(engine=engine):
                out = self.tmp_dir / f"vn_word_{engine}.docx"
                stats = reformat_docx(str(src), str(out), engine=engine)
                self.assertTrue(stats["audit"]["passed"])
                self.assertEqual(stats["auto_section_splits"], 0)
                self.assertEqual(stats["audit"]["headings"]["Heading 1"], 4)
                self.assertEqual(stats["audit"]["headings"]["Heading 2"], 7)
                self.assertEqual(stats["audit"]["headings"]["Heading 3"], 2)

    def test_soft_break_split_preserves_footnote_and_special_run_nodes(self):
        """Tách ngắt dòng mềm trong đoạn JUSTIFY không được xóa footnoteReference/sym/noBreakHyphen."""
        raw = self.tmp_dir / "soft_special.docx"
        doc = docx.Document()
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r = p.add_run()
        r._r.append(parse_xml(f'<w:t {nsdecls("w")} xml:space="preserve">Đoạn A</w:t>'))
        r._r.append(parse_xml(f'<w:footnoteReference {nsdecls("w")} w:id="1"/>'))
        r._r.append(parse_xml(f'<w:noBreakHyphen {nsdecls("w")}/>'))
        r._r.append(parse_xml(f'<w:sym {nsdecls("w")} w:font="Symbol" w:char="F0B7"/>'))
        r._r.append(parse_xml(f'<w:br {nsdecls("w")}/>'))
        r._r.append(parse_xml(f'<w:t {nsdecls("w")} xml:space="preserve">Đoạn B</w:t>'))
        doc.save(str(raw))

        for engine in ("python-docx", "stdlib"):
            with self.subTest(engine=engine):
                out = self.tmp_dir / f"soft_special_{engine}.docx"
                stats = reformat_docx(str(raw), str(out), engine=engine)
                self.assertTrue(stats["audit"]["passed"], stats["audit"]["issues"])
                self.assertEqual(stats["justified_splits"], 1)
                doc_xml = _read_xml_from_docx(out, "word/document.xml")
                ps = doc_xml.find(_w("body")).findall(_w("p"))
                self.assertEqual(len(ps), 2)
                self.assertEqual(extract_paragraph_text(ps[0], W_NS), "Đoạn A")
                self.assertEqual(extract_paragraph_text(ps[1], W_NS), "Đoạn B")
                fn_ref = ps[0].find(f".//{_w('footnoteReference')}")
                self.assertIsNotNone(fn_ref)
                self.assertEqual(fn_ref.get(_w("id")), "1")
                self.assertIsNotNone(ps[0].find(f".//{_w('noBreakHyphen')}"))
                self.assertIsNotNone(ps[0].find(f".//{_w('sym')}"))

    def test_list_paragraph_with_soft_break_is_not_split_both_engines(self):
        """Mục danh sách chứa ngắt dòng mềm không được tách thành 2 mục đánh số riêng."""
        raw = self.tmp_dir / "list_soft_break.docx"
        doc = docx.Document()
        p1 = doc.add_paragraph(style="List Number")
        p1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r1 = p1.add_run("Mục một dòng 1")
        r1.add_break()
        p1.add_run("Mục một dòng 2")
        p2 = doc.add_paragraph("Mục hai bình thường", style="List Number")
        p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        doc.save(str(raw))

        for engine in ("python-docx", "stdlib"):
            with self.subTest(engine=engine):
                out = self.tmp_dir / f"list_soft_break_{engine}.docx"
                stats = reformat_docx(str(raw), str(out), engine=engine)
                self.assertTrue(stats["audit"]["passed"], stats["audit"]["issues"])
                self.assertEqual(stats["justified_splits"], 0)
                doc_xml = _read_xml_from_docx(out, "word/document.xml")
                ps = doc_xml.find(_w("body")).findall(_w("p"))
                self.assertEqual(len(ps), 2)
                self.assertEqual(extract_paragraph_text(ps[0], W_NS), "Mục một dòng 1\nMục một dòng 2")
                self.assertEqual(extract_paragraph_text(ps[1], W_NS), "Mục hai bình thường")

    def test_stdlib_preserves_mc_requires_and_qname_namespace_prefixes(self):
        """Stdlib phải ánh xạ/khai báo đầy đủ tiền tố namespace cho mc:Choice/@Requires và thuộc tính MC."""
        import re as _re

        raw = self.tmp_dir / "mc_prefix.docx"
        wps_ns = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        ext_ns = "urn:example:custom-mc-ext"
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:document xmlns:w="{W_NS}" xmlns:mc="{MC_NS}" '
            f'xmlns:x="{wps_ns}" xmlns:ext="{ext_ns}" '
            'mc:Ignorable="x ext" mc:ProcessContent="ext:node">'
            "<w:body>"
            "<w:p><w:r>"
            "<mc:AlternateContent>"
            '<mc:Choice Requires="x"><x:wsp/></mc:Choice>'
            '<mc:Choice Requires="ext"/>'
            "<mc:Fallback><w:t>Fallback</w:t></mc:Fallback>"
            "</mc:AlternateContent>"
            "</w:r></w:p>"
            "<w:sectPr/>"
            "</w:body>"
            "</w:document>"
        ).encode("utf-8")
        ct_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Types xmlns="{CT_NS}">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>"
        ).encode("utf-8")
        root_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{REL_NS}">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="word/document.xml"/>'
            "</Relationships>"
        ).encode("utf-8")
        with zipfile.ZipFile(raw, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", ct_xml)
            zf.writestr("_rels/.rels", root_rels)
            zf.writestr("word/document.xml", doc_xml)

        out = self.tmp_dir / "mc_prefix_out.docx"
        stats = reformat_docx(str(raw), str(out), engine="stdlib")
        self.assertTrue(stats["audit"]["passed"], stats["audit"]["issues"])

        with zipfile.ZipFile(out, "r") as zf:
            out_bytes = zf.read("word/document.xml")
        out_txt = out_bytes.decode("utf-8")
        declared = dict(_re.findall(r'xmlns:([A-Za-z0-9_.\-]+)="([^"]+)"', out_txt))
        out_root = ET.fromstring(out_bytes)

        choices = out_root.findall(f".//{{{MC_NS}}}Choice")
        self.assertEqual(len(choices), 2)
        req_uris = set()
        for ch in choices:
            req = ch.get("Requires") or ""
            self.assertTrue(req)
            for pfx in req.split():
                self.assertIn(pfx, declared, f"Tiền tố Requires='{pfx}' chưa được khai báo xmlns")
                req_uris.add(declared[pfx])
        self.assertIn(wps_ns, req_uris)
        self.assertIn(ext_ns, req_uris)

        proc_attr = out_root.get(f"{{{MC_NS}}}ProcessContent") or ""
        self.assertIn(":node", proc_attr)
        proc_pfx = proc_attr.split(":", 1)[0]
        self.assertIn(proc_pfx, declared)
        self.assertEqual(declared[proc_pfx], ext_ns)

    def test_stdlib_registers_opc_rels_and_content_types_for_missing_styles_and_settings(self):
        """Stdlib khi tự tạo styles.xml và settings.xml phải đăng ký relationship và ContentType OPC."""
        raw = self.tmp_dir / "minimal_no_styles_settings.docx"
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:document xmlns:w="{W_NS}">'
            "<w:body><w:p><w:r><w:t>Nội dung tối giản.</w:t></w:r></w:p><w:sectPr/></w:body>"
            "</w:document>"
        ).encode("utf-8")
        ct_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Types xmlns="{CT_NS}">'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>"
        ).encode("utf-8")
        root_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{REL_NS}">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="word/document.xml"/>'
            "</Relationships>"
        ).encode("utf-8")
        with zipfile.ZipFile(raw, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", ct_xml)
            zf.writestr("_rels/.rels", root_rels)
            zf.writestr("word/document.xml", doc_xml)

        out = self.tmp_dir / "minimal_out.docx"
        stats = reformat_docx(str(raw), str(out), engine="stdlib")
        self.assertTrue(stats["audit"]["passed"], stats["audit"]["issues"])
        self.assertTrue(stats["audit"]["update_fields_enabled"])

        with zipfile.ZipFile(out, "r") as zf:
            names = set(zf.namelist())
            self.assertIn("word/styles.xml", names)
            self.assertIn("word/settings.xml", names)
            self.assertIn("word/_rels/document.xml.rels", names)

            rels_root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
            rel_types = {(r.get("Type"), r.get("Target")) for r in list(rels_root)}
            self.assertIn((STYLES_REL_TYPE, "styles.xml"), rel_types)
            self.assertIn((SETTINGS_REL_TYPE, "settings.xml"), rel_types)

            ct_root = ET.fromstring(zf.read("[Content_Types].xml"))
            overrides = {
                (ov.get("PartName"), ov.get("ContentType"))
                for ov in ct_root.findall(f"{{{CT_NS}}}Override")
            }
            self.assertIn(("/word/styles.xml", STYLES_CONTENT_TYPE), overrides)
            self.assertIn(("/word/settings.xml", SETTINGS_CONTENT_TYPE), overrides)
            defaults = {(d.get("Extension") or "").lower() for d in ct_root.findall(f"{{{CT_NS}}}Default")}
            self.assertIn("rels", defaults)

    def test_soft_break_preserves_whitespace_only_line_and_missing_sectpr_handled(self):
        """Tách soft break giữ nguyên dòng chỉ chứa khoảng trắng; DOCX không có sectPr không bị lỗi."""
        self.assertEqual(resolve_opc_target("./footer1.xml"), "word/footer1.xml")
        self.assertEqual(resolve_opc_target("../parts/footer.xml"), "parts/footer.xml")
        self.assertEqual(resolve_opc_target("/parts/footer.xml"), "parts/footer.xml")

        # 1. Dòng chỉ chứa 3 khoảng trắng giữa 2 soft break phải được giữ nguyên
        raw_ws = self.tmp_dir / "ws_line.docx"
        doc = docx.Document()
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r = p.add_run()
        r._r.append(parse_xml(f'<w:t {nsdecls("w")} xml:space="preserve">A</w:t>'))
        r._r.append(parse_xml(f'<w:br {nsdecls("w")}/>'))
        r._r.append(parse_xml(f'<w:t {nsdecls("w")} xml:space="preserve">   </w:t>'))
        r._r.append(parse_xml(f'<w:br {nsdecls("w")}/>'))
        r._r.append(parse_xml(f'<w:t {nsdecls("w")} xml:space="preserve">B</w:t>'))
        doc.save(str(raw_ws))

        for engine in ("python-docx", "stdlib"):
            with self.subTest(case="ws_line", engine=engine):
                out_ws = self.tmp_dir / f"ws_line_{engine}.docx"
                stats = reformat_docx(str(raw_ws), str(out_ws), engine=engine)
                self.assertTrue(stats["audit"]["passed"], stats["audit"]["issues"])
                ps = _read_xml_from_docx(out_ws, "word/document.xml").find(_w("body")).findall(_w("p"))
                self.assertEqual([extract_paragraph_text(x, W_NS) for x in ps], ["A", "   ", "B"])

        # 2. DOCX hợp lệ không có <w:sectPr> trong <w:body> vẫn định dạng chuẩn trên cả 2 engine
        raw_no_sect = self.tmp_dir / "no_sectpr.docx"
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:document xmlns:w="{W_NS}">'
            "<w:body><w:p><w:r><w:t>Đoạn không có sectPr.</w:t></w:r></w:p></w:body>"
            "</w:document>"
        ).encode("utf-8")
        ct_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Types xmlns="{CT_NS}">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>"
        ).encode("utf-8")
        root_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{REL_NS}">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="word/document.xml"/>'
            "</Relationships>"
        ).encode("utf-8")
        with zipfile.ZipFile(raw_no_sect, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", ct_xml)
            zf.writestr("_rels/.rels", root_rels)
            zf.writestr("word/document.xml", doc_xml)

        for engine in ("python-docx", "stdlib"):
            with self.subTest(case="no_sectpr", engine=engine):
                out_ns = self.tmp_dir / f"no_sectpr_{engine}.docx"
                stats = reformat_docx(str(raw_no_sect), str(out_ns), engine=engine)
                self.assertEqual(stats["sections"], 1)
                self.assertTrue(stats["audit"]["passed"], stats["audit"]["issues"])
                info = inspect_docx(str(out_ns), engine=engine)
                self.assertEqual(len(info["sections"]), 1)
                self.assertEqual(info["sections"][0]["page_cm"], "21.0x29.7")


if __name__ == "__main__":
    unittest.main(verbosity=2)
