"""
create_sample_report.py
=======================
Tạo bộ file báo cáo mẫu cho dự án `docx-report-formatter`:
1. `examples/bao_cao_mau_goc.docx`     : Báo cáo mẫu thô chứa các lỗi định dạng thực tế
                                          (lệch khổ Letter/lề hẹp, lẫn font Arial/Calibri/Tahoma,
                                          tiêu đề gõ tay chưa gắn Style, đoạn JUSTIFY có \\n,
                                          ảnh và bảng tràn lề, thiếu Header/Footer chuẩn)
                                          để người dùng kiểm thử `--inspect` và `format_docx.py`.
2. `examples/bao_cao_mau_chuan.docx`   : Bản báo cáo mẫu đã chuẩn hóa theo preset `vn-standard`
                                          (chế độ đơn sắc `--monochrome --no-h1-border`, tùy chọn
                                          cập nhật Mục lục và xuất `bao_cao_mau_chuan.pdf`).
3. `examples/bao_cao_mau_minimal.docx` : Bản báo cáo mẫu đã chuẩn hóa theo preset tối giản `minimal`
                                          (Arial 11.5pt, lề đều 2.2cm, căn trái không thụt đầu dòng,
                                          H1 giữ hoa/thường tự nhiên, bảng kẻ ngang booktabs; tùy chọn
                                          cập nhật Mục lục và xuất `bao_cao_mau_minimal.pdf`).

Cách dùng:
    py -3 examples/create_sample_report.py
    py -3 examples/create_sample_report.py --pdf
    py -3 examples/create_sample_report.py --preset minimal --pdf
"""

import argparse
import os
import struct
import sys
import tempfile
import zlib
from pathlib import Path
from typing import Any, Dict, List

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import docx
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

try:
    from PIL import Image, ImageDraw, ImageFont
    HAS_PILLOW = True
except ImportError:
    HAS_PILLOW = False

from docx_helpers import (
    SECTPR_ORDER,
    collapse_empty_paragraph,
    remove_xml_child,
    set_cell_margins,
    set_paragraph_bottom_frame,
    set_row_cant_split,
    set_table_borders,
    set_table_fixed_widths,
    set_xml_child_ordered,
)
from report_presets import apply_preset_overrides, get_preset
from format_docx import (
    audit_docx,
    export_pdf_via_libreoffice,
    export_pdf_via_word_com,
    inspect_pdf_summary,
    reformat_docx,
)


def _load_ttf_font(candidates, size: int):
    fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    for fname in candidates:
        fpath = fonts_dir / fname
        if fpath.exists():
            return ImageFont.truetype(str(fpath), size=size)
    return ImageFont.load_default()


def _make_fallback_diagram_png_bytes(width: int = 1800, height: int = 490) -> bytes:
    """Sinh ảnh PNG đơn sắc hợp lệ bằng Python thuần khi môi trường chưa cài Pillow."""
    def _chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    white_row = b"\x00" + (b"\xff\xff\xff" * width)
    border_row = b"\x00" + (b"\xff\xff\xff" * 20) + (b"\xbf\xbf\xbf" * (width - 40)) + (b"\xff\xff\xff" * 20)
    side_row = (
        b"\x00"
        + (b"\xff\xff\xff" * 20)
        + (b"\xbf\xbf\xbf" * 2)
        + (b"\xf7\xf7\xf7" * (width - 44))
        + (b"\xbf\xbf\xbf" * 2)
        + (b"\xff\xff\xff" * 20)
    )
    rows: List[bytes] = []
    for y in range(height):
        if y < 12 or y >= height - 12:
            rows.append(white_row)
        elif y in (12, 13, height - 14, height - 13):
            rows.append(border_row)
        else:
            rows.append(side_row)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    phys = struct.pack(">IIB", 3780, 3780, 1)  # ~96 DPI
    return (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"pHYs", phys)
        + _chunk(b"IDAT", zlib.compress(b"".join(rows), level=6))
        + _chunk(b"IEND", b"")
    )


def create_pipeline_diagram(out_png: Path, *, use_pillow: bool = True) -> Path:
    """Vẽ sơ đồ quy trình chuẩn hóa 3 bước của docx-report-formatter theo phong cách đơn sắc, trang nhã."""
    w, h = 1800, 490
    if not HAS_PILLOW or not use_pillow:
        out_png.write_bytes(_make_fallback_diagram_png_bytes(width=w, height=h))
        return out_png

    img = Image.new("RGB", (w, h), "#FFFFFF")
    draw = ImageDraw.Draw(img)

    f_title = _load_ttf_font(["segoeuib.ttf", "arialbd.ttf", "timesbd.ttf"], 28)
    f_sub = _load_ttf_font(["segoeui.ttf", "arial.ttf", "times.ttf"], 18)
    f_box_title = _load_ttf_font(["segoeuib.ttf", "arialbd.ttf", "timesbd.ttf"], 22)
    f_box_body = _load_ttf_font(["segoeui.ttf", "arial.ttf", "times.ttf"], 17)
    f_badge = _load_ttf_font(["segoeuib.ttf", "arialbd.ttf", "timesbd.ttf"], 17)

    # Khung ngoài thanh mảnh đơn sắc
    draw.rectangle([20, 12, w - 20, h - 12], outline="#BFBFBF", width=2, fill="#FFFFFF")

    # Tiêu đề sơ đồ
    title_txt = "QUY TRÌNH CHUẨN HÓA TÀI LIỆU WORD (.DOCX) — VN-STANDARD & MINIMAL"
    sub_txt = "Phân tích cấu trúc · Chuẩn hóa toàn diện XML/OOXML · Kiểm định tự động"
    draw.text((w // 2, 42), title_txt, fill="#111111", font=f_title, anchor="mm")
    draw.text((w // 2, 74), sub_txt, fill="#4A4A4A", font=f_sub, anchor="mm")

    steps = [
        {
            "badge": "BƯỚC 1 · --inspect",
            "title": "Phân tích hiện trạng",
            "lines": [
                "• Đọc số section & hướng trang",
                "• Thống kê font chữ, theme font",
                "• Nhận diện Heading gõ tay",
                "• Phát hiện tràn lề bảng/ảnh",
                "• Phát hiện lỗi giãn chữ (\\n)",
            ],
        },
        {
            "badge": "BƯỚC 2 · reformat_docx",
            "title": "Chuẩn hóa theo Preset",
            "lines": [
                "• Khổ A4, lề chuẩn (vn / minimal)",
                "• Đồng bộ Unicode 4 vùng (TNR / Arial)",
                "• Tạo/gắn Style Heading 1–3",
                "• Bảng lưới / booktabs & co giãn ảnh",
                "• Bảo vệ trang bìa & trang Ngang",
            ],
        },
        {
            "badge": "BƯỚC 3 · audit_docx",
            "title": "Kiểm định & Xuất bản",
            "lines": [
                "• Kiểm tra bề rộng bảng/ảnh",
                "• Rà soát đoạn JUSTIFY sạch \\n",
                "• Cập nhật Mục lục & Trang X / Y",
                "• Lưu <ten>_formatted.docx",
                "• Tùy chọn xuất PDF kiểm chứng",
            ],
        },
    ]

    card_w = 480
    card_h = 310
    gap = 90
    start_x = (w - (3 * card_w + 2 * gap)) // 2
    top_y = 104

    for idx, st in enumerate(steps):
        x0 = start_x + idx * (card_w + gap)
        y0 = top_y
        x1 = x0 + card_w
        y1 = y0 + card_h

        draw.rectangle([x0, y0, x1, y1], fill="#FFFFFF", outline="#262626", width=2)
        draw.rectangle([x0 + 1, y0 + 1, x1 - 1, y0 + 44], fill="#F2F2F2")
        draw.line([(x0, y0 + 44), (x1, y0 + 44)], fill="#CCCCCC", width=1)
        draw.text((x0 + 22, y0 + 22), st["badge"], fill="#111111", font=f_badge, anchor="lm")
        draw.text((x0 + 22, y0 + 74), st["title"], fill="#111111", font=f_box_title, anchor="lm")
        draw.line([(x0 + 22, y0 + 98), (x1 - 22, y0 + 98)], fill="#8C8C8C", width=1)

        ly = y0 + 126
        for line in st["lines"]:
            draw.text((x0 + 24, ly), line, fill="#1F1F1F", font=f_box_body, anchor="lm")
            ly += 36

        if idx < len(steps) - 1:
            ax0 = x1 + 14
            ax1 = x1 + gap - 14
            ay = y0 + card_h // 2
            draw.line([(ax0, ay), (ax1 - 14, ay)], fill="#262626", width=4)
            draw.polygon([(ax1, ay), (ax1 - 18, ay - 10), (ax1 - 18, ay + 10)], fill="#262626")

    draw.text(
        (w // 2, h - 36),
        "Hỗ trợ song song python-docx (OOXML) và động cơ dự phòng thuần Python (stdlib_fallback.py)",
        fill="#4A4A4A",
        font=f_sub,
        anchor="mm",
    )
    img.save(str(out_png), format="PNG")
    return out_png


def _add_toc_field(doc: docx.Document) -> None:
    """Chèn trường Mục lục tự động chuẩn Word (TOC \\o '1-3' \\h \\z \\u)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    runs_spec = [
        ("begin", None),
        (None, ' TOC \\o "1-3" \\h \\z \\u '),
        ("separate", None),
    ]
    for ftype, instr in runs_spec:
        r = p.add_run()
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        if ftype:
            r._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="{ftype}"/>'))
        else:
            r._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve">{instr}</w:instrText>'))

    r_hint = p.add_run("(Mục lục tự động — nhấn F9 trong Microsoft Word hoặc mở file để cập nhật số trang)")
    r_hint.font.name = "Times New Roman"
    r_hint.font.size = Pt(12)
    r_hint.font.italic = True
    r_hint.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    r_end = p.add_run()
    r_end.font.name = "Times New Roman"
    r_end.font.size = Pt(13)
    r_end._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))


def _add_styled_paragraph(
    doc: docx.Document,
    text: str,
    *,
    font_name: str = "Arial",
    size_pt: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    color_rgb: RGBColor = RGBColor(0x1F, 0x1F, 0x1F),
    align=None,
    space_before_pt: float = 0.0,
    space_after_pt: float = 6.0,
) -> docx.text.paragraph.Paragraph:
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_before = Pt(space_before_pt)
    p.paragraph_format.space_after = Pt(space_after_pt)
    r = p.add_run(text)
    r.font.name = font_name
    r.font.size = Pt(size_pt)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color_rgb
    return p


def _add_shaded_code_paragraph(doc: docx.Document, command_text: str) -> None:
    """Thêm khối mã lệnh dùng font monospace để minh họa bảo toàn font Consolas."""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.right_indent = Cm(0.5)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    pPr = p._p.get_or_add_pPr()
    pPr.append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>'
            f'<w:left w:val="single" w:sz="4" w:space="6" w:color="CCCCCC"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>'
            f'<w:right w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>'
            f'</w:pBdr>'
        )
    )
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="F7F7F7"/>'))
    r = p.add_run(command_text)
    r.font.name = "Courier New"
    r.font.size = Pt(10.5)


def build_raw_sample_docx(raw_path: Path, diagram_png: Path) -> Path:
    """Tạo file báo cáo mẫu thô (chứa các lỗi thực tế để test chuẩn hóa)."""
    doc = docx.Document()

    # =========================================================================
    # SECTION 0: TRANG BÌA (Cố tình dùng khổ Letter + lề hẹp + font Arial/Calibri)
    # =========================================================================
    sec0 = doc.sections[0]
    sec0.page_width = Inches(8.5)
    sec0.page_height = Inches(11.0)
    sec0.top_margin = Cm(1.5)
    sec0.bottom_margin = Cm(1.5)
    sec0.left_margin = Cm(1.5)
    sec0.right_margin = Cm(1.5)
    sec0._sectPr.append(
        parse_xml(
            f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
            f'<w:top w:val="double" w:sz="12" w:space="24" w:color="1F1F1F"/>'
            f'<w:left w:val="double" w:sz="12" w:space="24" w:color="1F1F1F"/>'
            f'<w:bottom w:val="double" w:sz="12" w:space="24" w:color="1F1F1F"/>'
            f'<w:right w:val="double" w:sz="12" w:space="24" w:color="1F1F1F"/>'
            f'</w:pgBorders>'
        )
    )

    # Bảng cơ quan ban hành & Quốc hiệu (không viền)
    hdr_tbl = doc.add_table(rows=1, cols=2)
    set_table_fixed_widths(hdr_tbl, [7.5, 8.5])
    set_table_borders(hdr_tbl, color_hex="FFFFFF", sz="0", val="none", inside_v=False)

    p_org = hdr_tbl.cell(0, 0).paragraphs[0]
    p_org.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_o1 = p_org.add_run("PHÒNG KỸ THUẬT & HỆ THỐNG\n")
    r_o1.font.name = "Calibri"
    r_o1.font.size = Pt(11)
    r_o1.font.bold = True
    r_o1.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)
    r_o2 = p_org.add_run("NHÓM CHUẨN HÓA TÀI LIỆU")
    r_o2.font.name = "Calibri"
    r_o2.font.size = Pt(11)
    r_o2.font.bold = True
    r_o2.font.underline = True

    p_nat = hdr_tbl.cell(0, 1).paragraphs[0]
    p_nat.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_n1 = p_nat.add_run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\n")
    r_n1.font.name = "Calibri"
    r_n1.font.size = Pt(11)
    r_n1.font.bold = True
    r_n2 = p_nat.add_run("Độc lập - Tự do - Hạnh phúc\n")
    r_n2.font.name = "Calibri"
    r_n2.font.size = Pt(11.5)
    r_n2.font.bold = True
    r_n3 = p_nat.add_run("—————")
    r_n3.font.name = "Calibri"
    r_n3.font.size = Pt(10)

    # Khoảng đệm trang bìa
    for _ in range(4):
        _add_styled_paragraph(doc, "", font_name="Arial", size_pt=12, space_after_pt=12)

    p_type = doc.add_paragraph(style="Title")
    p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_type.paragraph_format.space_after = Pt(10)
    p_type._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:pBdr>'))
    r_type = p_type.add_run("BÁO CÁO KỸ THUẬT")
    r_type.font.name = "Arial"
    r_type.font.size = Pt(24)
    r_type.font.bold = True
    r_type.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)

    p_title = doc.add_paragraph(style="Title")
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(6)
    p_title.paragraph_format.space_after = Pt(12)
    p_title._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:pBdr>'))
    r_title = p_title.add_run("CHUẨN HÓA ĐỊNH DẠNG TÀI LIỆU WORD (.DOCX) THEO QUY CHUẨN VIỆT NAM")
    r_title.font.name = "Arial"
    r_title.font.size = Pt(17)
    r_title.font.bold = True
    r_title.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)

    p_sub = doc.add_paragraph(style="Subtitle")
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(24)
    r_sub = p_sub.add_run(
        "Tổng hợp căn cứ pháp lý, tiêu chuẩn kỹ thuật (Nghị định 30/2020/NĐ-CP, TCVN 7320:2003) "
        "và đối chiếu trực quan hai bộ quy chuẩn vn-standard & minimal"
    )
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(13)
    r_sub.font.italic = True
    r_sub.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

    for _ in range(3):
        _add_styled_paragraph(doc, "", font_name="Arial", size_pt=12, space_after_pt=12)

    # Bảng thông tin hồ sơ báo cáo (không viền)
    meta_tbl = doc.add_table(rows=5, cols=2)
    set_table_fixed_widths(meta_tbl, [5.0, 9.0])
    set_table_borders(meta_tbl, color_hex="FFFFFF", sz="0", val="none", inside_v=False)
    meta_rows = [
        ("Mã tài liệu:", "BCKT-2026-01"),
        ("Quy chuẩn đối chiếu:", "vn-standard & minimal (docx-report-formatter v0.2.0)"),
        ("Đơn vị thực hiện:", "Nhóm Chuẩn hóa Tài liệu Kỹ thuật"),
        ("Người lập báo cáo:", "Nguyễn Văn An"),
        ("Ngày hoàn thành:", "11/12/2026"),
    ]
    for idx, (label, val) in enumerate(meta_rows):
        c0, c1 = meta_tbl.cell(idx, 0), meta_tbl.cell(idx, 1)
        set_cell_margins(c0, top=60, bottom=60, left=100, right=100)
        set_cell_margins(c1, top=60, bottom=60, left=100, right=100)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(2)
        r0 = p0.add_run(label)
        r0.font.name = "Calibri"
        r0.font.size = Pt(12.5)
        r0.font.bold = True
        r0.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)

        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(2)
        r1 = p1.add_run(val)
        r1.font.name = "Calibri"
        r1.font.size = Pt(12.5)
        r1.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)

    for _ in range(2):
        _add_styled_paragraph(doc, "", font_name="Arial", size_pt=12, space_after_pt=10)

    p_loc = _add_styled_paragraph(
        doc,
        "Hà Nội, tháng 12 năm 2026",
        font_name="Calibri",
        size_pt=13,
        bold=True,
        color_rgb=RGBColor(0x1F, 0x1F, 0x1F),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_after_pt=0,
    )
    set_paragraph_bottom_frame(p_loc, width_cm=16.0, h_anchor="page")

    # =========================================================================
    # SECTION 1: NỘI DUNG CHÍNH (Khổ dọc)
    # =========================================================================
    sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
    collapse_empty_paragraph(doc.paragraphs[-1])
    remove_xml_child(sec1._sectPr, "pgBorders")
    sec1.page_width = Inches(8.5)
    sec1.page_height = Inches(11.0)
    sec1.top_margin = Cm(1.5)
    sec1.bottom_margin = Cm(1.5)
    sec1.left_margin = Cm(1.8)
    sec1.right_margin = Cm(1.5)

    # Mục lục tự động
    _add_styled_paragraph(
        doc,
        "MỤC LỤC",
        font_name="Arial",
        size_pt=15,
        bold=True,
        color_rgb=RGBColor(0x1F, 0x1F, 0x1F),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before_pt=6,
        space_after_pt=10,
    )
    _add_toc_field(doc)

    # =========================================================================
    # SECTION 2: NỘI DUNG CHÍNH (Khổ dọc, bắt đầu đánh số trang từ 1)
    # =========================================================================
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    collapse_empty_paragraph(doc.paragraphs[-1])
    remove_xml_child(sec2._sectPr, "pgBorders")
    sec2.page_width = Inches(8.5)
    sec2.page_height = Inches(11.0)
    sec2.top_margin = Cm(1.5)
    sec2.bottom_margin = Cm(1.5)
    sec2.left_margin = Cm(1.8)
    sec2.right_margin = Cm(1.5)
    set_xml_child_ordered(
        sec2._sectPr,
        parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="1"/>'),
        "pgNumType",
        SECTPR_ORDER,
    )

    # 1. TỔNG QUAN (Gõ tay in đậm font Tahoma -> test promote thành Heading 1)
    _add_styled_paragraph(doc, "1. Tổng quan về chuẩn định dạng báo cáo", font_name="Tahoma", size_pt=13, bold=True)
    _add_styled_paragraph(doc, "1.1. Bối cảnh và mục tiêu chuẩn hóa", font_name="Arial", size_pt=12, bold=True)

    _add_styled_paragraph(
        doc,
        "Trong quá trình trao đổi tài liệu kỹ thuật và báo cáo tổng hợp giữa các nền tảng soạn thảo như "
        "Microsoft Word, Google Docs, WPS Office hay chuyển đổi từ PDF sang Word, tệp đầu ra thường phát sinh "
        "nhiều sai lệch về hình thức. Các lỗi phổ biến gồm sử dụng phông chữ không đồng nhất, tồn tại thuộc tính "
        "theme font ẩn gây lỗi hiển thị tiếng Việt có dấu, căn lề thiếu nhất quán, bảng biểu bị tràn khỏi vùng in "
        "hoặc tiêu đề chỉ được định dạng thủ công bằng chữ in đậm thay vì sử dụng Style phân cấp chuẩn.",
        font_name="Calibri",
        size_pt=11.5,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    )

    # Đoạn văn cố tình có \n trong JUSTIFY để kiểm chứng tính năng tách dòng lỗi giãn chữ
    _add_styled_paragraph(
        doc,
        "Bộ công cụ docx-report-formatter được xây dựng nhằm tự động hóa việc chuẩn hóa toàn diện tệp .docx có sẵn "
        "theo hai bộ quy chuẩn vn-standard và minimal.\n"
        "Tài liệu mẫu này minh họa đồng thời nội dung quy chuẩn trình bày báo cáo tại Việt Nam và khả năng xử lý "
        "các thành phần phức tạp như trang bìa có khung viền, mục lục tự động, danh sách phân cấp, bảng dữ liệu, "
        "hình ảnh kỹ thuật và phụ lục khổ giấy ngang.",
        font_name="Arial",
        size_pt=11,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    )

    _add_styled_paragraph(doc, "1.2. Các căn cứ pháp lý và tiêu chuẩn áp dụng", font_name="Arial", size_pt=12, bold=True)
    _add_styled_paragraph(doc, "1.2.1. Khung pháp lý và tiêu chuẩn Việt Nam", font_name="Arial", size_pt=11.5, bold=True)

    vn_bullets = [
        ("Nghị định số 30/2020/NĐ-CP: ", "Ban hành ngày 05/3/2020 của Chính phủ về công tác văn thư (Phụ lục I quy định khổ giấy A4, định lề 20–25 mm trên/dưới, 30–35 mm trái, 15–20 mm phải và phông chữ Times New Roman Unicode)."),
        ("TCVN 6909:2001: ", "Tiêu chuẩn quốc gia về bộ mã ký tự tiếng Việt 16-bit (tương thích Unicode 3.0 và ISO/IEC 10646-1:2000), bảo đảm hiển thị tiếng Việt có dấu đồng nhất đa nền tảng."),
        ("TCVN 7320:2003: ", "Tiêu chuẩn quốc gia về cách trình bày báo cáo khoa học và kỹ thuật (bố cục trang bìa, tóm tắt, mục lục, nội dung chính, tài liệu tham khảo và phụ lục)."),
        ("TCVN 10256:2013 (ISO 690:2010): ", "Hướng dẫn tham chiếu và trích dẫn thư mục thống nhất đối với các nguồn tin khoa học, pháp lý và điện tử."),
        ("Thông tư số 53/2026/TT-BGDĐT: ", "Quy chế tuyển sinh và đào tạo sau đại học của Bộ GD&ĐT (hợp nhất quy chế thạc sĩ, tiến sĩ; giao cơ sở đào tạo quy định mẫu trình bày cụ thể)."),
    ]
    for prefix, desc in vn_bullets:
        p = doc.add_paragraph(style="List Number")
        r1 = p.add_run(prefix)
        r1.font.name = "Calibri"
        r1.font.bold = True
        r2 = p.add_run(desc)
        r2.font.name = "Calibri"

    _add_styled_paragraph(doc, "1.2.2. Tiêu chuẩn quốc tế tham chiếu", font_name="Arial", size_pt=11.5, bold=True)
    intl_bullets = [
        ("ISO 216:2007: ", "Chuẩn quốc tế quy định hệ thống khổ giấy dãy A và B (khổ A4 kích thước 210 × 297 mm, tỷ lệ 1:√2)."),
        ("ISO 7144:1986 & ANSI/NISO Z39.18-2005 (R2010): ", "Chuẩn quốc tế và Hoa Kỳ về tổ chức cấu trúc, trình bày luận văn và báo cáo khoa học kỹ thuật."),
        ("ISO 690:2021, IEEE & APA 7th Edition: ", "Các hệ thống trích dẫn tài liệu tham khảo chuẩn mực trong xuất bản kỹ thuật và nghiên cứu học thuật."),
        ("ISO/IEC 29500 (ECMA-376): ", "Tiêu chuẩn Office Open XML (OOXML) quy định cấu trúc gói ZIP và lược đồ XML của tệp .docx."),
    ]
    for prefix, desc in intl_bullets:
        p = doc.add_paragraph(style="List Bullet")
        r1 = p.add_run(prefix)
        r1.font.name = "Arial"
        r1.font.bold = True
        r2 = p.add_run(desc)
        r2.font.name = "Arial"

    # 2. QUY TRÌNH XỬ LÝ VÀ THÔNG SỐ KỸ THUẬT
    _add_styled_paragraph(doc, "2. Quy trình xử lý và thông số kỹ thuật", font_name="Arial", size_pt=13, bold=True)
    _add_styled_paragraph(doc, "2.1. Kiến trúc quy trình chuẩn hóa 3 bước", font_name="Arial", size_pt=12, bold=True)

    _add_styled_paragraph(
        doc,
        "Quy trình vận hành của bộ công cụ gồm ba giai đoạn nối tiếp: phân tích cấu trúc đầu vào (--inspect), "
        "áp dụng đồng bộ bộ quy chuẩn đã chọn (vn-standard hoặc minimal) trên cây phần tử OOXML, và tự động kiểm định "
        "chất lượng đầu ra (audit_docx). Hình 1 dưới đây minh họa luồng xử lý khép kín từ tài liệu thô đến bản báo cáo đạt chuẩn.",
        font_name="Calibri",
        size_pt=12,
    )

    # Ảnh quá khổ 20 cm để kiểm chứng tự động thu nhỏ về vùng in (16.0 cm / 16.6 cm)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.add_run().add_picture(str(diagram_png), width=Cm(20.0))

    _add_styled_paragraph(
        doc,
        "Hình 1. Sơ đồ quy trình phân tích, chuẩn hóa và kiểm định cấu trúc tệp .docx.",
        font_name="Arial",
        size_pt=11,
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )

    _add_styled_paragraph(doc, "2.2. Lệnh thực thi mẫu qua dòng lệnh", font_name="Arial", size_pt=12, bold=True)
    _add_styled_paragraph(
        doc,
        "Người dùng có thể xuất bản chuẩn hóa truyền thống (vn-standard đơn sắc) hoặc phong cách tối giản hiện đại "
        "(minimal) kèm tệp PDF đối chứng thông qua giao diện dòng lệnh như hai ví dụ sau:",
        font_name="Arial",
        size_pt=12,
    )
    _add_shaded_code_paragraph(
        doc,
        'py -3 "scripts/format_docx.py" "examples/bao_cao_mau_goc.docx" -o "examples/bao_cao_mau_chuan.docx" --monochrome --no-h1-border --pdf',
    )
    _add_shaded_code_paragraph(
        doc,
        'py -3 "scripts/format_docx.py" "examples/bao_cao_mau_goc.docx" --preset minimal -o "examples/bao_cao_mau_minimal.docx" --pdf',
    )

    _add_styled_paragraph(
        doc,
        "2.3. Bảng đối chiếu thông số kỹ thuật vn-standard và minimal",
        font_name="Arial",
        size_pt=12,
        bold=True,
    )
    _add_styled_paragraph(
        doc,
        "Bảng số liệu dưới đây đối chiếu trực tiếp các thông số định dạng giữa quy chuẩn truyền thống vn-standard "
        "(chế độ đơn sắc) và phong cách tối giản hiện đại minimal.",
        font_name="Calibri",
        size_pt=12,
    )
    _add_styled_paragraph(
        doc,
        "Bảng 1. Đối chiếu thông số kỹ thuật định dạng giữa hai preset vn-standard và minimal.",
        font_name="Arial",
        size_pt=11,
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )

    # Bảng 1 cố tình đặt rộng 20 cm và cột đều nhau 5 cm để kiểm chứng tự co khớp vùng in + căn chỉnh cột
    tbl1_rows = [
        ("STT", "Thành phần định dạng", "Preset vn-standard (Đơn sắc)", "Preset minimal (Tối giản)"),
        ("1", "Khổ giấy & Hướng trang", "A4 (21.0 × 29.7 cm), giữ trang Ngang", "A4 (21.0 × 29.7 cm), giữ trang Ngang"),
        ("2", "Lề trang (Trên / Dưới / Trái / Phải)", "2.0 / 2.0 / 3.0 / 2.0 cm (vùng in 16.0 cm)", "2.2 / 2.2 / 2.2 / 2.2 cm (vùng in 16.6 cm)"),
        ("3", "Phông chữ & Mã nguồn", "Times New Roman (4 vùng Unicode); Consolas", "Arial (4 vùng Unicode); Consolas"),
        ("4", "Văn xuôi nội dung", "13.0 pt, giãn dòng 1.3, thụt 1.0 cm, JUSTIFY", "11.5 pt, giãn dòng 1.3, thụt 0.0 cm, LEFT"),
        ("5", "Phân cấp Heading 1 / 2 / 3", "H1 15 pt HOA; H2 13.5 pt đậm; H3 13 pt nghiêng", "H1 15 pt tự nhiên; H2 13 pt đậm; H3 12 pt đậm"),
        ("6", "Bảng biểu & Chú thích", "Khung lưới grid 11.5 pt (header #F2F2F2); Caption 11.5 pt", "Kẻ ngang booktabs 10.5 pt (nền #FFFFFF); Caption 10.5 pt"),
        ("7", "Đầu trang / Chân trang", "Ẩn trên bìa & Mục lục; Trang 1, 2... (10.0 pt)", "Ẩn trên bìa & Mục lục; Trang 1, 2... (9.5 pt)"),
    ]
    tbl1 = doc.add_table(rows=len(tbl1_rows), cols=4, style="Table Grid")
    set_table_fixed_widths(tbl1, [5.0, 5.0, 5.0, 5.0])
    for r_i, row_vals in enumerate(tbl1_rows):
        for c_i, val in enumerate(row_vals):
            cell = tbl1.cell(r_i, c_i)
            cell.text = ""
            r_cell = cell.paragraphs[0].add_run(val)
            r_cell.font.name = "Arial"
            r_cell.font.size = Pt(11)

    # 3. KẾT QUẢ KIỂM ĐỊNH VÀ TÀI LIỆU TRÍCH DẪN
    _add_styled_paragraph(doc, "3. Kết quả kiểm định và tài liệu trích dẫn", font_name="Arial", size_pt=13, bold=True)
    _add_styled_paragraph(doc, "3.1. Đối chiếu chỉ tiêu trước và sau chuẩn hóa", font_name="Arial", size_pt=12, bold=True)
    _add_styled_paragraph(
        doc,
        "Bảng 2. Kết quả đối chiếu chỉ tiêu kỹ thuật của tài liệu mẫu trước và sau khi chuẩn hóa.",
        font_name="Arial",
        size_pt=11,
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )

    tbl2_rows = [
        ("STT", "Chỉ tiêu kiểm tra", "Số lỗi trước xử lý", "Số lỗi sau xử lý", "Tỷ lệ đạt (%)"),
        ("1", "Sai lệch khổ giấy A4 và lề trang chuẩn", "2", "0", "100.0"),
        ("2", "Lẫn phông chữ ngoài hệ Unicode 4 vùng", "18", "0", "100.0"),
        ("3", "Đoạn văn JUSTIFY chứa ngắt dòng mềm (\\n)", "1", "0", "100.0"),
        ("4", "Hình ảnh và bảng biểu vượt vùng in khả dụng", "3", "0", "100.0"),
        ("5", "Đề mục gõ tay thiếu Style Heading & outlineLvl", "9", "0", "100.0"),
    ]
    tbl2 = doc.add_table(rows=len(tbl2_rows), cols=5, style="Table Grid")
    set_table_fixed_widths(tbl2, [3.8, 3.8, 3.8, 3.8, 3.8])
    for r_i, row_vals in enumerate(tbl2_rows):
        for c_i, val in enumerate(row_vals):
            cell = tbl2.cell(r_i, c_i)
            cell.text = ""
            r_cell = cell.paragraphs[0].add_run(val)
            r_cell.font.name = "Calibri"
            r_cell.font.size = Pt(11)

    _add_styled_paragraph(doc, "3.2. Tài liệu trích dẫn", font_name="Arial", size_pt=12, bold=True)
    citations = [
        "[1] Chính phủ (2020), Nghị định số 30/2020/NĐ-CP ngày 05 tháng 3 năm 2020 về công tác văn thư (Phụ lục I: Thể thức và kỹ thuật trình bày văn bản hành chính).",
        "[2] Bộ Khoa học, Công nghệ và Môi trường (2001), TCVN 6909:2001 — Công nghệ thông tin – Bộ mã kí tự tiếng Việt 16-bit.",
        "[3] Bộ Khoa học và Công nghệ (2003), TCVN 7320:2003 — Thông tin và tư liệu – Cách trình bày báo cáo khoa học và kỹ thuật.",
        "[4] Bộ Khoa học và Công nghệ (2013), TCVN 10256:2013 (ISO 690:2010) — Thông tin và tư liệu – Hướng dẫn cho các tham chiếu và trích dẫn thư mục đối với các nguồn tin.",
        "[5] Bộ Giáo dục và Đào tạo (2026), Thông tư số 53/2026/TT-BGDĐT ngày 30 tháng 6 năm 2026 ban hành Quy chế tuyển sinh và đào tạo sau đại học.",
        "[6] International Organization for Standardization (2007), ISO 216:2007 — Writing paper and certain classes of printed matter – Trimmed sizes – A and B series, and indication of machine direction.",
        "[7] International Organization for Standardization (1986), ISO 7144:1986 — Documentation – Presentation of theses and similar documents.",
        "[8] International Organization for Standardization (2021), ISO 690:2021 — Information and documentation – Guidelines for bibliographic references and citations to information resources.",
        "[9] National Information Standards Organization (2010), ANSI/NISO Z39.18-2005 (R2010) — Scientific and Technical Reports – Preparation, Presentation, and Preservation.",
        "[10] Ecma International / ISO/IEC (2008), ISO/IEC 29500 (ECMA-376) — Information technology – Document description and processing languages – Office Open XML File Formats.",
    ]
    for ref_line in citations:
        _add_styled_paragraph(doc, ref_line, font_name="Calibri", size_pt=12, space_after_pt=4)

    # =========================================================================
    # SECTION 3: PHỤ LỤC KHỔ NGANG (Landscape 29.7 x 21.0 cm, vùng in 24.7 cm)
    # =========================================================================
    sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
    remove_xml_child(sec3._sectPr, "pgBorders")
    remove_xml_child(sec3._sectPr, "pgNumType")
    sec3.orientation = WD_ORIENT.LANDSCAPE
    sec3.page_width = Inches(11.0)
    sec3.page_height = Inches(8.5)
    sec3.top_margin = Cm(1.5)
    sec3.bottom_margin = Cm(1.5)
    sec3.left_margin = Cm(1.5)
    sec3.right_margin = Cm(1.5)

    _add_styled_paragraph(doc, "4. Phụ lục: Ma trận đối chiếu tiêu chuẩn mở rộng", font_name="Arial", size_pt=13, bold=True)
    _add_styled_paragraph(
        doc,
        "Phù hợp với Mục 2 Phần I Phụ lục I Nghị định 30/2020/NĐ-CP, các bảng tổng hợp nhiều cột được bố trí trên "
        "trang khổ Ngang (29.7 × 21.0 cm, vùng in 24.7–25.3 cm tùy preset) để bảo đảm tính trực quan và không bị cắt chữ.",
        font_name="Calibri",
        size_pt=12,
    )
    _add_styled_paragraph(
        doc,
        "Bảng 3. Ma trận đối chiếu chi tiết giữa vn-standard, Nghị định 30/2020/NĐ-CP và TCVN 7320:2003.",
        font_name="Arial",
        size_pt=11,
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )

    # Bảng 6 cột cố tình đặt 27.6 cm (> 24.7 cm) để test tự co về đúng 24.7 cm trong Section Ngang
    tbl3_rows = [
        ("STT", "Nhóm thông số", "Chuẩn vn-standard", "Nghị định 30/2020/NĐ-CP", "TCVN 7320:2003", "Ghi chú kỹ thuật"),
        ("1", "Khổ giấy & hướng", "A4 (210 × 297 mm), giữ trang Ngang", "A4 dọc; cho phép xoay ngang với bảng biểu", "Giấy trắng khổ A4 (210 × 297 mm)", "Khớp chuẩn ISO 216:2007"),
        ("2", "Lề trang (cm)", "Trên 2.0; Dưới 2.0; Trái 3.0; Phải 2.0", "Trên/Dưới 2.0–2.5; Trái 3.0–3.5; Phải 1.5–2.0", "Trái/Trên ≥ 2.5; Phải/Dưới ≥ 2.0", "Đủ khoảng trống đóng gáy"),
        ("3", "Phông & bộ mã", "Times New Roman (4 vùng Unicode)", "Times New Roman Unicode (TCVN 6909:2001)", "Phông tiếng Việt Unicode thông dụng", "Xóa w:*Theme tránh nhảy font"),
        ("4", "Cỡ chữ & giãn dòng", "13.0 pt; giãn dòng 1.3; cách sau 6.0 pt", "Cỡ 13–14 pt; giãn đơn đến 1.5; cách ≥ 6 pt", "Cỡ chữ rõ ràng; giãn dòng 1.5 lines", "Tối ưu đọc màn hình và bản in"),
        ("5", "Đánh số trang", "Footer: Trang X (10.0 pt), bắt đầu từ nội dung", "Header giữa trang: số Ả Rập 13–14 pt, ẩn trang 1", "Đánh số liên tục bằng chữ số Ả Rập", "Ẩn trên trang bìa và Mục lục"),
    ]
    tbl3 = doc.add_table(rows=len(tbl3_rows), cols=6, style="Table Grid")
    set_table_fixed_widths(tbl3, [4.6, 4.6, 4.6, 4.6, 4.6, 4.6])
    for r_i, row_vals in enumerate(tbl3_rows):
        for c_i, val in enumerate(row_vals):
            cell = tbl3.cell(r_i, c_i)
            cell.text = ""
            r_cell = cell.paragraphs[0].add_run(val)
            r_cell.font.name = "Arial"
            r_cell.font.size = Pt(11)

    # Khối chữ ký không viền cuối báo cáo (giữ nguyên hàng không tách qua trang)
    sig_tbl = doc.add_table(rows=1, cols=2)
    sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_fixed_widths(sig_tbl, [11.0, 11.0])
    set_table_borders(sig_tbl, color_hex="FFFFFF", sz="0", val="none", inside_v=False)
    set_row_cant_split(sig_tbl.rows[0], enabled=True)

    sig_specs = [
        ("NGƯỜI LẬP BÁO CÁO\n", "(Ký và ghi rõ họ tên)\n\n\n", "Nguyễn Văn An"),
        ("XÁC NHẬN PHÊ DUYỆT\n", "(Ký, ghi rõ họ tên và đóng dấu)\n\n\n", "Trần Minh Tuấn"),
    ]
    for col_idx, (role_txt, note_txt, name_txt) in enumerate(sig_specs):
        cell = sig_tbl.cell(0, col_idx)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(14)
        r_role = p.add_run(role_txt)
        r_role.font.name = "Calibri"
        r_role.font.size = Pt(12)
        r_role.font.bold = True
        r_role.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)

        r_note = p.add_run(note_txt)
        r_note.font.name = "Calibri"
        r_note.font.size = Pt(11)
        r_note.font.italic = True
        r_note.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

        r_name = p.add_run(name_txt)
        r_name.font.name = "Calibri"
        r_name.font.size = Pt(12)
        r_name.font.bold = True

    raw_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(raw_path))
    return raw_path


def resolve_sample_targets(preset_filter: str = "all") -> List[str]:
    """Chuẩn hóa tham số --preset thành danh sách preset cần xuất file mẫu."""
    norm = (preset_filter or "all").strip().lower()
    if norm in ("all", "*"):
        return ["vn-standard", "minimal"]
    resolved = get_preset(preset_filter).name
    return [resolved]


def _export_and_verify_pdf(docx_path: Path, pdf_path: Path, *, label: str, engine: str = "auto") -> Dict[str, Any]:
    """Cập nhật Mục lục/Fields, xuất PDF đối chứng và kiểm tra lại cấu trúc file .docx."""
    ok = export_pdf_via_word_com(str(docx_path), str(pdf_path), update_docx=True)
    engine_used = "Microsoft Word COM"
    if not ok:
        ok = export_pdf_via_libreoffice(str(docx_path), str(pdf_path))
        engine_used = "LibreOffice"

    result: Dict[str, Any] = {
        "exported": ok,
        "pdf_path": str(pdf_path) if ok else None,
        "pdf_engine": engine_used if ok else None,
        "pdf_summary": None,
        "post_audit": None,
    }
    if ok:
        print(f"OK [PDF {label} ({engine_used})]: {pdf_path}")
        pdf_info = inspect_pdf_summary(str(pdf_path))
        result["pdf_summary"] = pdf_info
        if pdf_info:
            print(f"   - Số trang PDF     : {pdf_info['page_count']}, trang trắng: {pdf_info['blank_pages']}")
            for pg in pdf_info["pages"]:
                print(f"     * Trang {pg['page']}: {pg['preview']}")
        post_audit = audit_docx(str(docx_path), engine=engine)
        result["post_audit"] = post_audit
        print(f"   - Audit sau Word   : passed={post_audit['passed']}, issues={post_audit['issues']}")
    else:
        print(f"[!] Không thể xuất PDF cho {label} (thiếu Word COM / LibreOffice).")
    return result


def _print_variant_stats(label: str, docx_path: Path, stats: Dict[str, Any]) -> None:
    print(f"OK [{label:<17}]: {docx_path}")
    print(
        f"   - Preset / Engine  : {stats['preset']} / {stats['engine']}"
    )
    print(
        f"   - Headings promoted: {stats['headings_promoted']}, formatted: {stats['headings_formatted']}"
    )
    print(
        f"   - Splits JUSTIFY   : {stats['justified_splits']}, Captions: {stats['captions_formatted']}, "
        f"Images resized: {stats['images_resized']}"
    )
    print(
        f"   - Tables formatted : {stats['tables_formatted']}, Layout tables preserved: {stats['layout_tables_preserved']}"
    )
    print(f"   - Audit initial    : passed={stats['audit']['passed']}, issues={stats['audit']['issues']}")


def generate_sample_reports(
    out_dir: Path,
    *,
    export_pdf: bool = False,
    preset_filter: str = "all",
    engine: str = "auto",
    verbose: bool = True,
) -> Dict[str, Any]:
    """Sinh file báo cáo mẫu thô và các bản chuẩn hóa theo vn-standard / minimal."""
    targets = resolve_sample_targets(preset_filter)
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    raw_docx = out_dir / "bao_cao_mau_goc.docx"

    with tempfile.TemporaryDirectory(prefix="sample_report_assets_") as tmp_dir:
        diagram_png = create_pipeline_diagram(Path(tmp_dir) / "pipeline_diagram.png")
        build_raw_sample_docx(raw_docx, diagram_png)

    if verbose:
        print(f"OK [{'Bản gốc thô':<17}]: {raw_docx}")

    variants: Dict[str, Dict[str, Any]] = {}

    if "vn-standard" in targets:
        vn_docx = out_dir / "bao_cao_mau_chuan.docx"
        vn_pdf = out_dir / "bao_cao_mau_chuan.pdf"
        mono_vn_preset = apply_preset_overrides(
            get_preset("vn-standard"),
            monochrome=True,
            h1_border=False,
        )
        vn_stats = reformat_docx(
            input_path=str(raw_docx),
            output_path=str(vn_docx),
            preset_name="vn-standard",
            preset_obj=mono_vn_preset,
            no_header=True,
            footer_left="",
            skip_first_page_hf="auto",
            engine=engine,
        )
        if verbose:
            _print_variant_stats("Bản vn-standard", vn_docx, vn_stats)
        vn_pdf_res = (
            _export_and_verify_pdf(vn_docx, vn_pdf, label="vn-standard", engine=engine)
            if export_pdf
            else None
        )
        variants["vn-standard"] = {
            "docx": vn_docx,
            "pdf": vn_pdf if (vn_pdf_res and vn_pdf_res["exported"]) else None,
            "stats": vn_stats,
            "pdf_result": vn_pdf_res,
        }

    if "minimal" in targets:
        min_docx = out_dir / "bao_cao_mau_minimal.docx"
        min_pdf = out_dir / "bao_cao_mau_minimal.pdf"
        min_stats = reformat_docx(
            input_path=str(raw_docx),
            output_path=str(min_docx),
            preset_name="minimal",
            skip_first_page_hf="auto",
            engine=engine,
        )
        if verbose:
            _print_variant_stats("Bản minimal", min_docx, min_stats)
        min_pdf_res = (
            _export_and_verify_pdf(min_docx, min_pdf, label="minimal", engine=engine)
            if export_pdf
            else None
        )
        variants["minimal"] = {
            "docx": min_docx,
            "pdf": min_pdf if (min_pdf_res and min_pdf_res["exported"]) else None,
            "stats": min_stats,
            "pdf_result": min_pdf_res,
        }

    return {
        "raw_docx": raw_docx,
        "variants": variants,
    }


def main(argv: List[str] = None) -> None:
    parser = argparse.ArgumentParser(
        description="Tạo bộ file báo cáo mẫu gốc và các bản chuẩn hóa (vn-standard & minimal)."
    )
    parser.add_argument(
        "--out-dir",
        default=str(ROOT / "examples"),
        help="Thư mục lưu file mẫu (mặc định: examples/)",
    )
    parser.add_argument(
        "--preset",
        default="all",
        help="Preset mẫu cần xuất: all (mặc định, cả 2 preset), vn-standard hoặc minimal (hỗ trợ alias)",
    )
    parser.add_argument(
        "--engine",
        choices=["auto", "python-docx", "stdlib"],
        default="auto",
        help="Động cơ định dạng dùng khi tạo bản chuẩn hóa (mặc định: auto)",
    )
    parser.add_argument(
        "--pdf",
        action="store_true",
        help="Cập nhật Mục lục/Field qua Word COM (hoặc LibreOffice) và xuất kèm PDF kiểm chứng.",
    )
    args = parser.parse_args(argv)

    try:
        resolve_sample_targets(args.preset)
    except ValueError as exc:
        parser.error(str(exc))

    generate_sample_reports(
        Path(args.out_dir),
        export_pdf=args.pdf,
        preset_filter=args.preset,
        engine=args.engine,
        verbose=True,
    )


if __name__ == "__main__":
    main()
