"""
report_spec.py
==============
Định nghĩa quy chuẩn định dạng `vn-standard` (v1.0.0) bám sát báo cáo mẫu chuẩn,
bảng màu cơ bản 4 màu (#000000, #808080, #F2F2F2, #FFFFFF), hằng số thứ tự
schema OOXML và bộ ghi đè tùy biến từ CLI.

Module hoàn toàn thuần Python (0 phụ thuộc ngoài), dùng chung cho cả
`backend_docx.py`, `backend_stdlib.py`, `doc_analyzer.py` và `ooxml_audit.py`.
"""

from dataclasses import dataclass, field, replace
import posixpath
from typing import Dict, Optional, Tuple

VERSION = "1.0.0"

# =============================================================================
# OOXML Namespaces & Schema Element Orders
# =============================================================================

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

HDR_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
FTR_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
STYLES_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
SETTINGS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings"
HDR_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
FTR_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"
STYLES_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"
SETTINGS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"
RELS_CONTENT_TYPE = "application/vnd.openxmlformats-package.relationships+xml"

SECTPR_ORDER: Tuple[str, ...] = (
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
    "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
    "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
)

TBLPR_ORDER: Tuple[str, ...] = (
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
    "tblDescription", "tblPrChange",
)

TCPR_ORDER: Tuple[str, ...] = (
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
    "headers", "tcPrChange",
)

PPR_ORDER: Tuple[str, ...] = (
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct",
    "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid",
    "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap",
    "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
    "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
)

RPR_ORDER: Tuple[str, ...] = (
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
    "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
    "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
    "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
    "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath",
    "rPrChange",
)

THEME_FONT_ATTRS: Tuple[str, ...] = (
    "asciiTheme",
    "hAnsiTheme",
    "cstheme",
    "eastAsiaTheme",
)

FONT_REGION_ATTRS: Tuple[str, ...] = ("ascii", "hAnsi", "cs", "eastAsia")

MONOSPACE_FONTS = frozenset({
    "consolas",
    "courier new",
    "courier",
    "cascadia code",
    "cascadia mono",
    "fira code",
    "jetbrains mono",
    "source code pro",
    "menlo",
    "monaco",
    "dejavu sans mono",
    "liberation mono",
    "ubuntu mono",
})

# =============================================================================
# Unit Conversion Helpers
# =============================================================================


def cm_to_dxa(cm_val: float) -> int:
    """Chuyển đổi cm sang twips/dxa (1 inch = 1440 dxa = 2.54 cm)."""
    return int(round(cm_val * 1440.0 / 2.54))


def dxa_to_cm(dxa_val: float) -> float:
    """Chuyển đổi twips/dxa sang cm."""
    return dxa_val * 2.54 / 1440.0


def cm_to_emu(cm_val: float) -> int:
    """Chuyển đổi cm sang EMU (1 cm = 360000 EMU)."""
    return int(round(cm_val * 360000.0))


def pt_to_half_pt(pt_val: float) -> int:
    """Chuyển đổi pt sang half-point dùng trong w:sz / w:szCs."""
    return int(round(pt_val * 2.0))


def half_pt_to_pt(half_pt: float) -> float:
    """Chuyển đổi half-point sang pt."""
    return half_pt / 2.0


def pt_to_twips(pt_val: float) -> int:
    """Chuyển đổi pt sang twips (1 pt = 20 twips) dùng trong w:spacing."""
    return int(round(pt_val * 20.0))


def resolve_opc_target(target: str, source_part: str = "word/document.xml") -> str:
    """Phân giải URI Target trong file .rels theo chuẩn OPC (xử lý '/', './', '../')."""
    raw = (target or "").strip().replace("\\", "/")
    if not raw:
        return ""
    if raw.startswith("/"):
        joined = raw.lstrip("/")
    else:
        base_dir = posixpath.dirname(source_part.lstrip("/"))
        joined = posixpath.join(base_dir, raw) if base_dir else raw
    norm = posixpath.normpath(joined).lstrip("/")
    return "" if norm in ("", ".") else norm


# =============================================================================
# Color Palette & Page Number Constants
# =============================================================================

PAGE_NUMBER_STYLES: Tuple[str, ...] = ("vn-footer", "nd30", "thesis")
PAGE_NUMBER_POSITIONS: Tuple[str, ...] = (
    "footer-right",
    "footer-center",
    "footer-left",
    "header-center",
    "header-right",
    "header-left",
    "none",
)
PAGE_NUMBER_FORMATS: Tuple[str, ...] = (
    "page-of-total",
    "page",
    "number",
    "x-of-y",
    "dash",
)
H1_ALIGNMENTS: Tuple[str, ...] = ("center", "left")

# (pos, format, size_pt, italic, frontmatter_roman)
PAGE_NUMBER_STYLE_DEFAULTS: Dict[str, Tuple[str, str, float, bool, bool]] = {
    "vn-footer": ("footer-center", "number", 10.0, True, True),
    "nd30": ("header-center", "number", 13.0, False, False),
    "thesis": ("footer-center", "number", 12.0, False, True),
}


@dataclass(frozen=True)
class ColorPalette:
    """Bảng màu cơ bản 4 màu cho toàn bộ tài liệu."""

    text: str        # Chữ, kẻ dưới H1, khung viền trang bìa (#000000)
    border: str      # Viền bảng, kẻ dưới Header, viền trung hòa (#808080)
    surface: str     # Nền hàng tiêu đề bảng và nền shading trung hòa (#F2F2F2)
    background: str  # Nền dòng dữ liệu bảng (#FFFFFF)


BASIC_COLORS = ColorPalette(
    text="000000",
    border="808080",
    surface="F2F2F2",
    background="FFFFFF",
)


def is_grayscale_hex(hex_color: Optional[str]) -> bool:
    """Kiểm tra mã màu hex có thuộc thang xám/đen trắng (R == G == B) hoặc auto/rỗng."""
    if not hex_color:
        return True
    clean = hex_color.strip().lstrip("#").lower()
    if clean in ("auto", ""):
        return True
    if len(clean) != 6:
        return False
    return clean[0:2] == clean[2:4] == clean[4:6]


# =============================================================================
# Report Specification (vn-standard v1.0.0)
# =============================================================================


@dataclass(frozen=True)
class ReportSpec:
    """Bộ thông số kỹ thuật chuẩn cho định dạng báo cáo Word (.docx)."""

    name: str = "vn-standard"
    display_name: str = "Chuẩn Việt Nam (Báo cáo kỹ thuật / Đồ án / Học thuật)"

    # Kích thước trang & lề (cm)
    page_width_cm: float = 21.0
    page_height_cm: float = 29.7
    margin_top_cm: float = 2.0
    margin_bottom_cm: float = 2.0
    margin_left_cm: float = 3.0
    margin_right_cm: float = 2.0
    header_distance_cm: float = 1.25
    footer_distance_cm: float = 1.25

    # Phông chữ
    font_body: str = "Times New Roman"
    font_heading: str = "Times New Roman"
    font_mono: str = "Consolas"

    # Văn xuôi nội dung chính
    body_size_pt: float = 13.0
    line_spacing: float = 1.3
    space_before_pt: float = 0.0
    space_after_pt: float = 6.0
    body_align: str = "justify"  # "justify" | "left"
    first_line_indent_cm: float = 1.0

    # Phân cấp Heading 1–4
    h1_size_pt: float = 15.0
    h1_bold: bool = True
    h1_uppercase: bool = True
    h1_align: str = "center"  # "center" | "left"
    h1_bottom_border: bool = False
    h1_space_before_pt: float = 14.0
    h1_space_after_pt: float = 6.0
    section_page_break: bool = True

    h2_size_pt: float = 13.5
    h2_bold: bool = True
    h2_space_before_pt: float = 11.0
    h2_space_after_pt: float = 4.0

    h3_size_pt: float = 13.0
    h3_bold: bool = True
    h3_italic: bool = True
    h3_space_before_pt: float = 8.0
    h3_space_after_pt: float = 3.0

    h4_size_pt: float = 13.0
    h4_bold: bool = False
    h4_italic: bool = True
    h4_space_before_pt: float = 6.0
    h4_space_after_pt: float = 3.0

    # Mục lục (TOC 1–4) & Danh mục bảng/hình (TableofFigures)
    toc1_indent_cm: float = 0.0
    toc1_bold: bool = True
    toc2_indent_cm: float = 0.5
    toc3_indent_cm: float = 1.0
    toc4_indent_cm: float = 1.5
    tof_italic: bool = False

    # Bảng & Chú thích
    table_font_size_pt: float = 11.5
    table_header_bold: bool = True
    table_text_align: str = "justify"  # Giữ căn đều cột chữ như báo cáo mẫu
    table_border_sz: str = "4"
    caption_size_pt: float = 11.5
    caption_italic: bool = True

    # Chuẩn hóa cấu trúc an toàn & Trang bìa
    auto_sections: bool = True
    cover_border: bool = False

    # Header / Footer & Đánh số trang
    hf_size_pt: float = 10.0
    page_number_style: str = "vn-footer"
    page_number_pos: str = "footer-center"
    page_number_format: str = "number"
    page_number_label: str = "Trang"
    page_number_size_pt: float = 10.0
    page_number_italic: bool = True
    frontmatter_roman: bool = True
    page_start_section: Optional[int] = None
    page_number_explicit: bool = False

    colors: ColorPalette = field(default_factory=lambda: BASIC_COLORS)

    @property
    def printable_width_cm(self) -> float:
        """Bề rộng vùng in khả dụng cho trang Dọc (cm)."""
        return self.printable_width_for_section(is_landscape=False)

    def printable_width_for_section(self, is_landscape: bool = False) -> float:
        """Bề rộng vùng in khả dụng (cm) theo hướng trang của từng section."""
        page_w = self.page_height_cm if is_landscape else self.page_width_cm
        return round(max(4.0, page_w - self.margin_left_cm - self.margin_right_cm), 2)

    def resolved_page_number_color(self) -> str:
        """Mã màu chuẩn cho số trang."""
        return self.colors.text

    def heading_params(self, level: int) -> Tuple[float, bool, bool, float, float, str, bool]:
        """Trả về (size_pt, bold, italic, space_before, space_after, align, all_caps) cho Heading 1..4."""
        if level == 1:
            return (
                self.h1_size_pt,
                self.h1_bold,
                False,
                self.h1_space_before_pt,
                self.h1_space_after_pt,
                self.h1_align,
                self.h1_uppercase,
            )
        if level == 2:
            return (
                self.h2_size_pt,
                self.h2_bold,
                False,
                self.h2_space_before_pt,
                self.h2_space_after_pt,
                "left",
                False,
            )
        if level == 3:
            return (
                self.h3_size_pt,
                self.h3_bold,
                self.h3_italic,
                self.h3_space_before_pt,
                self.h3_space_after_pt,
                "left",
                False,
            )
        return (
            self.h4_size_pt,
            self.h4_bold,
            self.h4_italic,
            self.h4_space_before_pt,
            self.h4_space_after_pt,
            "left",
            False,
        )


PRESETS: Dict[str, ReportSpec] = {
    "vn-standard": ReportSpec(),
}

_PRESET_ALIASES: Dict[str, str] = {
    "vn": "vn-standard",
    "standard": "vn-standard",
    "academic": "vn-standard",
    "thesis": "vn-standard",
    "report": "vn-standard",
    "default": "vn-standard",
}


def get_preset(name: str = "vn-standard") -> ReportSpec:
    """Lấy quy chuẩn chuẩn duy nhất (vn-standard), hỗ trợ các bí danh ngắn gọn."""
    key = _PRESET_ALIASES.get(name.strip().lower(), name.strip().lower())
    if key not in PRESETS:
        available = ", ".join(PRESETS.keys())
        raise ValueError(f"Preset không hợp lệ: '{name}'. Skill chỉ hỗ trợ preset: {available}")
    return PRESETS[key]


def parse_margins(margins_str: str) -> Tuple[float, float, float, float]:
    """
    Phân tích chuỗi lề trang (cm):
    - 1 giá trị: '2.0' -> (2.0, 2.0, 2.0, 2.0)
    - 4 giá trị theo thứ tự Top,Bottom,Left,Right: '2.0,2.0,3.0,2.0'
    """
    raw = [part.strip() for part in margins_str.replace(";", ",").split(",") if part.strip()]
    if len(raw) == 1:
        vals = [float(raw[0])] * 4
    elif len(raw) == 4:
        vals = [float(x) for x in raw]
    else:
        raise ValueError(
            f"Chuỗi lề không hợp lệ '{margins_str}'. Dùng '2.0' hoặc 'Top,Bottom,Left,Right' (VD '2,2,3,2')."
        )

    for v in vals:
        if v < 0.3 or v > 8.0:
            raise ValueError(f"Giá trị lề {v} cm nằm ngoài khoảng hợp lý (0.3 - 8.0 cm).")
    return (vals[0], vals[1], vals[2], vals[3])


def apply_spec_overrides(
    spec: ReportSpec,
    *,
    font: Optional[str] = None,
    font_body: Optional[str] = None,
    font_heading: Optional[str] = None,
    font_mono: Optional[str] = None,
    size: Optional[float] = None,
    line_spacing: Optional[float] = None,
    space_after: Optional[float] = None,
    margins: Optional[Tuple[float, float, float, float]] = None,
    align: Optional[str] = None,
    indent: Optional[float] = None,
    h1_uppercase: Optional[bool] = None,
    h1_align: Optional[str] = None,
    h1_border: Optional[bool] = None,
    section_page_break: Optional[bool] = None,
    auto_sections: Optional[bool] = None,
    cover_border: Optional[bool] = None,
    page_number_style: Optional[str] = None,
    page_number_pos: Optional[str] = None,
    page_number_format: Optional[str] = None,
    page_number_label: Optional[str] = None,
    page_number_size: Optional[float] = None,
    page_number_italic: Optional[bool] = None,
    frontmatter_roman: Optional[bool] = None,
    page_start_section: Optional[int] = None,
    no_page_numbers: bool = False,
) -> ReportSpec:
    """Tạo bản sao ReportSpec với các tùy biến từ người dùng."""
    updates: Dict[str, object] = {}

    if font:
        updates["font_body"] = font.strip()
        updates["font_heading"] = font.strip()
    if font_body:
        updates["font_body"] = font_body.strip()
    if font_heading:
        updates["font_heading"] = font_heading.strip()
    if font_mono:
        updates["font_mono"] = font_mono.strip()

    if size is not None:
        if size < 7.0 or size > 36.0:
            raise ValueError(f"Cỡ chữ không hợp lệ: {size} pt (phải từ 7 đến 36 pt).")
        delta = size - spec.body_size_pt
        updates["body_size_pt"] = size
        updates["h1_size_pt"] = round(max(size + 1.0, spec.h1_size_pt + delta), 1)
        updates["h2_size_pt"] = round(max(size + 0.5, spec.h2_size_pt + delta), 1)
        updates["h3_size_pt"] = round(max(size, spec.h3_size_pt + delta), 1)
        updates["h4_size_pt"] = round(max(size, spec.h4_size_pt + delta), 1)
        updates["table_font_size_pt"] = round(max(8.0, min(size, spec.table_font_size_pt + delta)), 1)
        updates["caption_size_pt"] = round(max(8.0, min(size, spec.caption_size_pt + delta)), 1)

    if line_spacing is not None:
        if line_spacing < 0.8 or line_spacing > 3.0:
            raise ValueError(f"Giãn dòng không hợp lệ: {line_spacing} (phải từ 0.8 đến 3.0).")
        updates["line_spacing"] = line_spacing

    if space_after is not None:
        if space_after < 0.0 or space_after > 48.0:
            raise ValueError(f"Khoảng cách sau đoạn không hợp lệ: {space_after} pt.")
        updates["space_after_pt"] = space_after

    if margins is not None:
        top, bottom, left, right = margins
        updates["margin_top_cm"] = top
        updates["margin_bottom_cm"] = bottom
        updates["margin_left_cm"] = left
        updates["margin_right_cm"] = right

    if align is not None:
        norm_align = align.strip().lower()
        if norm_align not in ("justify", "left"):
            raise ValueError(f"Kiểu căn lề không hợp lệ: '{align}'. Chỉ hỗ trợ 'justify' hoặc 'left'.")
        updates["body_align"] = norm_align

    if indent is not None:
        if indent < 0.0 or indent > 5.0:
            raise ValueError(f"Thụt đầu dòng không hợp lệ: {indent} cm.")
        updates["first_line_indent_cm"] = indent

    if h1_uppercase is not None:
        updates["h1_uppercase"] = h1_uppercase

    if h1_align is not None:
        norm_h1_align = h1_align.strip().lower()
        if norm_h1_align not in H1_ALIGNMENTS:
            raise ValueError(f"Căn lề Heading 1 không hợp lệ: '{h1_align}'. Chọn: center | left")
        updates["h1_align"] = norm_h1_align

    if h1_border is not None:
        updates["h1_bottom_border"] = h1_border

    if section_page_break is not None:
        updates["section_page_break"] = section_page_break

    if auto_sections is not None:
        updates["auto_sections"] = auto_sections

    if cover_border is not None:
        updates["cover_border"] = cover_border

    pn_explicit = False
    if page_number_style is not None:
        norm_style = page_number_style.strip().lower()
        if norm_style not in PAGE_NUMBER_STYLE_DEFAULTS:
            valid = ", ".join(PAGE_NUMBER_STYLES)
            raise ValueError(f"Style đánh số trang không hợp lệ: '{page_number_style}'. Chọn: {valid}")
        s_pos, s_fmt, s_size, s_italic, s_roman = PAGE_NUMBER_STYLE_DEFAULTS[norm_style]
        updates["page_number_style"] = norm_style
        updates["page_number_pos"] = s_pos
        updates["page_number_format"] = s_fmt
        updates["page_number_size_pt"] = s_size
        updates["page_number_italic"] = s_italic
        updates["frontmatter_roman"] = s_roman
        pn_explicit = True

    if no_page_numbers:
        updates["page_number_pos"] = "none"
        pn_explicit = True
    elif page_number_pos is not None:
        norm_pos = page_number_pos.strip().lower()
        if norm_pos not in PAGE_NUMBER_POSITIONS:
            valid = ", ".join(PAGE_NUMBER_POSITIONS)
            raise ValueError(f"Vị trí đánh số trang không hợp lệ: '{page_number_pos}'. Chọn: {valid}")
        updates["page_number_pos"] = norm_pos
        pn_explicit = True

    if page_number_format is not None:
        norm_fmt = page_number_format.strip().lower()
        if norm_fmt not in PAGE_NUMBER_FORMATS:
            valid = ", ".join(PAGE_NUMBER_FORMATS)
            raise ValueError(f"Định dạng số trang không hợp lệ: '{page_number_format}'. Chọn: {valid}")
        updates["page_number_format"] = norm_fmt
        pn_explicit = True

    if page_number_label is not None:
        updates["page_number_label"] = page_number_label.strip()
        pn_explicit = True

    if page_number_size is not None:
        if page_number_size < 7.0 or page_number_size > 24.0:
            raise ValueError(f"Cỡ chữ số trang không hợp lệ: {page_number_size} pt (phải từ 7 đến 24 pt).")
        updates["page_number_size_pt"] = page_number_size
        pn_explicit = True

    if page_number_italic is not None:
        updates["page_number_italic"] = page_number_italic
        pn_explicit = True

    if frontmatter_roman is not None:
        updates["frontmatter_roman"] = frontmatter_roman
        pn_explicit = True

    if page_start_section is not None:
        if page_start_section < 0:
            raise ValueError(f"Chỉ số section bắt đầu đánh số không hợp lệ: {page_start_section} (phải >= 0).")
        updates["page_start_section"] = page_start_section
        pn_explicit = True

    if pn_explicit:
        updates["page_number_explicit"] = True

    return replace(spec, **updates) if updates else spec
