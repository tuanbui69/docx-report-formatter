"""
report_presets.py
=================
Định nghĩa bộ quy chuẩn duy nhất (vn-standard) định dạng báo cáo Microsoft Word (.docx),
bảng màu Navy / đơn sắc (--monochrome), mẫu đánh số trang (vn-footer, nd30, thesis),
nhận diện trang bìa/mục lớn/ngắt trang (<w:pageBreakBefore/>) và lập kế hoạch Header/Footer
đa section (compute_section_page_plans).

Quy chuẩn mặc định:
- vn-standard : Chuẩn báo cáo kỹ thuật / đồ án / chuyên đề tại Việt Nam
                (A4, lề 2-2-3-2 cm, Times New Roman 13pt, thụt đầu dòng 1.0 cm, bảng màu Navy #002060).
"""

import re
from dataclasses import dataclass, field, replace
from typing import Dict, List, Optional, Sequence, Tuple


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

# (pos, format, size_pt, italic, use_muted, frontmatter_roman)
PAGE_NUMBER_STYLE_DEFAULTS: Dict[str, Tuple[str, str, float, bool, bool, bool]] = {
    "vn-footer": ("footer-center", "number", 10.0, True, True, True),
    "nd30": ("header-center", "number", 13.0, False, False, False),
    "thesis": ("footer-center", "number", 12.0, False, False, True),
}


@dataclass(frozen=True)
class ColorPalette:
    """Bảng màu dùng cho tiêu đề, nội dung và bảng biểu."""

    primary: str      # Màu chủ đạo (tiêu đề chính)
    secondary: str    # Màu phụ (Heading 2, đường kẻ)
    tertiary: str     # Màu Heading 3
    text: str         # Màu chữ nội dung chính
    muted: str        # Màu ghi chú, header/footer, caption phụ
    border: str       # Màu viền bảng
    table_header_bg: str
    table_header_fg: str
    table_stripe_bg: str
    code_bg: str
    code_border: str
    callout_note_bg: str
    callout_note_border: str
    callout_warn_bg: str
    callout_warn_border: str
    callout_tip_bg: str
    callout_tip_border: str


@dataclass(frozen=True)
class ReportPreset:
    """Thông số định dạng toàn diện cho một loại tài liệu."""

    name: str
    display_name: str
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

    # Cỡ chữ & giãn cách nội dung chính
    body_size_pt: float = 13.0
    line_spacing: float = 1.3
    space_before_pt: float = 0.0
    space_after_pt: float = 6.0
    body_align: str = "justify"  # "justify" | "left"
    first_line_indent_cm: float = 0.0

    # Headings
    h1_size_pt: float = 15.0
    h1_bold: bool = True
    h1_uppercase: bool = True
    h1_bottom_border: bool = True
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

    # Bảng & Chú thích
    table_font_size_pt: float = 11.5
    table_header_bold: bool = True
    table_stripe: bool = True
    caption_size_pt: float = 11.5
    caption_italic: bool = True

    # Header / Footer & Đánh số trang
    hf_size_pt: float = 10.0
    cover_style: str = "classic_border"
    page_number_style: str = "vn-footer"
    page_number_pos: str = "footer-center"
    page_number_format: str = "number"
    page_number_label: str = "Trang"
    page_number_size_pt: float = 10.0
    page_number_italic: bool = True
    page_number_use_muted: bool = True
    frontmatter_roman: bool = True
    page_start_section: Optional[int] = None
    page_number_explicit: bool = False
    monochrome: bool = False

    colors: ColorPalette = field(default_factory=lambda: VN_COLORS)

    @property
    def printable_width_cm(self) -> float:
        """Bề rộng vùng in khả dụng cho trang Dọc (cm)."""
        return self.printable_width_for_section(is_landscape=False)

    def printable_width_for_section(self, is_landscape: bool = False) -> float:
        """Bề rộng vùng in khả dụng (cm) theo hướng trang của từng section."""
        page_w = self.page_height_cm if is_landscape else self.page_width_cm
        return round(max(4.0, page_w - self.margin_left_cm - self.margin_right_cm), 2)

    def resolved_page_number_color(self) -> str:
        """Trả về mã màu chuẩn cho số trang dựa trên style và chế độ monochrome."""
        return self.colors.muted if self.page_number_use_muted else self.colors.text


VN_COLORS = ColorPalette(
    primary="002060",       # Xanh Navy đậm
    secondary="1F497D",     # Xanh lam trầm
    tertiary="2E5A88",      # Xanh lam vừa
    text="1F1F1F",          # Đen than tự nhiên
    muted="595959",         # Xám trầm
    border="A6B1C2",        # Xám xanh thanh mảnh
    table_header_bg="E8EEF5",
    table_header_fg="002060",
    table_stripe_bg="F8FAFC",
    code_bg="F5F7FA",
    code_border="D0D7DE",
    callout_note_bg="EFF6FF",
    callout_note_border="1F497D",
    callout_warn_bg="FFF7ED",
    callout_warn_border="C2410C",
    callout_tip_bg="F0FDF4",
    callout_tip_border="15803D",
)

MONO_COLORS = ColorPalette(
    primary="1F1F1F",       # Đen than chuẩn mực (không màu mè)
    secondary="1F1F1F",
    tertiary="1F1F1F",
    text="1F1F1F",
    muted="595959",
    border="8C8C8C",
    table_header_bg="F2F2F2",
    table_header_fg="1F1F1F",
    table_stripe_bg="FFFFFF",
    code_bg="F7F7F7",
    code_border="CCCCCC",
    callout_note_bg="F7F7F7",
    callout_note_border="8C8C8C",
    callout_warn_bg="F7F7F7",
    callout_warn_border="8C8C8C",
    callout_tip_bg="F7F7F7",
    callout_tip_border="8C8C8C",
)

PRESETS: Dict[str, ReportPreset] = {
    "vn-standard": ReportPreset(
        name="vn-standard",
        display_name="Chuẩn Việt Nam (Báo cáo kỹ thuật / Đồ án / Học thuật)",
        page_width_cm=21.0,
        page_height_cm=29.7,
        margin_top_cm=2.0,
        margin_bottom_cm=2.0,
        margin_left_cm=3.0,
        margin_right_cm=2.0,
        font_body="Times New Roman",
        font_heading="Times New Roman",
        font_mono="Consolas",
        body_size_pt=13.0,
        line_spacing=1.3,
        space_before_pt=0.0,
        space_after_pt=6.0,
        body_align="justify",
        first_line_indent_cm=1.0,
        h1_size_pt=15.0,
        h1_bold=True,
        h1_uppercase=True,
        h1_bottom_border=True,
        h2_size_pt=13.5,
        h3_size_pt=13.0,
        table_font_size_pt=11.5,
        caption_size_pt=11.5,
        cover_style="classic_border",
        page_number_label="Trang",
        colors=VN_COLORS,
    ),
}


def get_preset(name: str = "vn-standard") -> ReportPreset:
    """Lấy preset chuẩn duy nhất (vn-standard), hỗ trợ các alias ngắn gọn."""
    aliases = {
        "vn": "vn-standard",
        "standard": "vn-standard",
        "academic": "vn-standard",
        "thesis": "vn-standard",
        "report": "vn-standard",
        "default": "vn-standard",
    }
    key = aliases.get(name.strip().lower(), name.strip().lower())
    if key not in PRESETS:
        available = ", ".join(PRESETS.keys())
        raise ValueError(f"Preset không hợp lệ: '{name}'. Skill hiện chỉ hỗ trợ preset: {available}")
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


def apply_preset_overrides(
    preset: ReportPreset,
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
    h1_border: Optional[bool] = None,
    section_page_break: Optional[bool] = None,
    monochrome: Optional[bool] = None,
    page_number_style: Optional[str] = None,
    page_number_pos: Optional[str] = None,
    page_number_format: Optional[str] = None,
    page_number_label: Optional[str] = None,
    page_number_size: Optional[float] = None,
    page_number_italic: Optional[bool] = None,
    frontmatter_roman: Optional[bool] = None,
    page_start_section: Optional[int] = None,
    no_page_numbers: bool = False,
) -> ReportPreset:
    """Tạo bản sao ReportPreset với các tùy chỉnh người dùng ghi đè lên preset gốc."""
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
        delta = size - preset.body_size_pt
        updates["body_size_pt"] = size
        updates["h1_size_pt"] = round(max(size + 1.0, preset.h1_size_pt + delta), 1)
        updates["h2_size_pt"] = round(max(size + 0.5, preset.h2_size_pt + delta), 1)
        updates["h3_size_pt"] = round(max(size, preset.h3_size_pt + delta), 1)
        updates["table_font_size_pt"] = round(max(8.0, min(size, preset.table_font_size_pt + delta)), 1)
        updates["caption_size_pt"] = round(max(8.0, min(size, preset.caption_size_pt + delta)), 1)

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

    if monochrome is True:
        updates["monochrome"] = True
        updates["colors"] = MONO_COLORS
        updates["table_stripe"] = False
        if h1_border is None:
            updates["h1_bottom_border"] = False
    elif monochrome is False:
        updates["monochrome"] = False
        updates["colors"] = VN_COLORS
        updates["table_stripe"] = True

    if h1_border is not None:
        updates["h1_bottom_border"] = h1_border

    if section_page_break is not None:
        updates["section_page_break"] = section_page_break

    pn_explicit = False
    if page_number_style is not None:
        norm_style = page_number_style.strip().lower()
        if norm_style not in PAGE_NUMBER_STYLE_DEFAULTS:
            valid = ", ".join(PAGE_NUMBER_STYLES)
            raise ValueError(f"Style đánh số trang không hợp lệ: '{page_number_style}'. Chọn: {valid}")
        s_pos, s_fmt, s_size, s_italic, s_muted, s_roman = PAGE_NUMBER_STYLE_DEFAULTS[norm_style]
        updates["page_number_style"] = norm_style
        updates["page_number_pos"] = s_pos
        updates["page_number_format"] = s_fmt
        updates["page_number_size_pt"] = s_size
        updates["page_number_italic"] = s_italic
        updates["page_number_use_muted"] = s_muted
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

    return replace(preset, **updates) if updates else preset


def is_grayscale_hex(hex_color: Optional[str]) -> bool:
    """Kiểm tra mã màu hex có phải thang xám/đen trắng (R == G == B) hoặc auto/rỗng."""
    if not hex_color:
        return True
    clean = hex_color.strip().lstrip("#").lower()
    if clean in ("auto", ""):
        return True
    if len(clean) != 6:
        return False
    return clean[0:2] == clean[2:4] == clean[4:6]


COVER_LOCATION_DATE_RE = re.compile(
    r"^(?:"
    r"(?P<loc>[A-ZĐÀ-Ỹ][A-Za-zÀ-ỹĐđ.\s]{1,42}?)\s*[,–\-]\s*"
    r"(?:(?:ngày\s+\d{1,2}\s+)?(?:tháng\s+\d{1,2}(?:\s*[-–/]\s*\d{1,2})?,?\s+)?năm\s+(?:19|20)\d{2}"
    r"|(?:ngày\s+)?\d{1,2}\s*[/\-]\s*\d{1,2}\s*[/\-]\s*(?:19|20)\d{2}"
    r"|tháng\s+\d{1,2}\s*[/\-]\s*(?:19|20)\d{2}"
    r"|\d{1,2}\s*[/\-]\s*(?:19|20)\d{2}"
    r"|(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|"
    r"Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)"
    r"(?:\s+\d{1,2},?)?\s+(?:19|20)\d{2}"
    r"|(?:19|20)\d{2})"
    r"|(?:ngày\s+\d{1,2}\s+)?(?:tháng\s+\d{1,2}(?:\s*[-–/]\s*\d{1,2})?,?\s+)?năm\s+(?:19|20)\d{2}"
    r")\s*\.?$",
    re.IGNORECASE,
)


def is_cover_location_date(text: str) -> bool:
    """Kiểm tra đoạn văn cuối trang bìa có phải dòng địa điểm & thời gian (VD 'Hà Nội, tháng 12 năm 2026')."""
    clean = " ".join((text or "").strip().split())
    if not clean or len(clean) > 90 or ":" in clean or "\n" in text:
        return False
    return bool(COVER_LOCATION_DATE_RE.match(clean))


NON_INDENTED_ITEM_RE = re.compile(r"^(?:\[\d+\]\s+\S|[•●◦▪▸►\-–—\*+]\s+\S)")


def is_non_indented_list_like(text: str) -> bool:
    """Nhận diện đoạn dạng danh mục trích dẫn ([1] ...) hoặc gạch đầu dòng gõ tay không nên thụt đầu dòng."""
    clean = (text or "").strip()
    return bool(clean and NON_INDENTED_ITEM_RE.match(clean))


def compute_cover_section_margins_cm(
    preset: ReportPreset,
    offset_from: str,
    border_spaces_pt: Dict[str, Optional[float]],
) -> Tuple[float, float, float, float]:
    """
    Tính lề (Top, Bottom, Left, Right) cho section trang bìa có khung viền trang (w:pgBorders).
    Khi khung viền căn theo mép giấy (offsetFrom='page'), cân đối lề trái/phải đối xứng để giữ
    bề rộng vùng in (16.0 cm) và đảm bảo toàn bộ nội dung trang bìa nằm chính giữa khung viền,
    đồng thời thu gọn lề dưới sát viền để phần thời gian/địa điểm bám sát cạnh dưới bìa.
    """
    top_cm = preset.margin_top_cm
    bottom_cm = preset.margin_bottom_cm
    left_cm = preset.margin_left_cm
    right_cm = preset.margin_right_cm

    if (offset_from or "text").strip().lower() != "page":
        return (top_cm, bottom_cm, left_cm, right_cm)

    left_sp = border_spaces_pt.get("left")
    right_sp = border_spaces_pt.get("right")
    if left_sp is not None and right_sp is not None and abs(left_sp - right_sp) <= 2.0:
        sym_lr = round((left_cm + right_cm) / 2.0, 2)
        left_cm = sym_lr
        right_cm = sym_lr

    bot_sp = border_spaces_pt.get("bottom")
    if bot_sp is not None:
        bot_space_cm = bot_sp * 2.54 / 72.0
        bottom_cm = min(bottom_cm, max(1.25, round(bot_space_cm + 0.55, 2)))

    top_sp = border_spaces_pt.get("top")
    if top_sp is not None:
        top_space_cm = top_sp * 2.54 / 72.0
        top_cm = min(top_cm, max(1.5, round(top_space_cm + 0.95, 2)))

    return (top_cm, bottom_cm, left_cm, right_cm)


_NUMBERED_CONTENT_H1_RE = re.compile(
    r"^\s*(?:(?:CHƯƠNG|PHẦN|CHAPTER|PART)\s+[\dIVXLCDM]+\b|(?:[IVXLCDM]+|\d+)\.\s+\S)",
    re.IGNORECASE,
)

_FRONTMATTER_H1_RE = re.compile(
    r"^\s*(?:"
    r"mục\s+lục|table\s+of\s+contents|contents|"
    r"danh\s+mục\s+(?:các\s+)?(?:"
    r"bảng(?:\s+(?:biểu|số\s+liệu))?(?:\s*(?:,|và|&)\s*hình(?:\s+(?:ảnh|vẽ|minh\s+họa))?)?|"
    r"hình(?:\s+(?:ảnh|vẽ|minh\s+họa))?(?:\s*(?:,|và|&)\s*bảng(?:\s+biểu)?)?|"
    r"ảnh|sơ\s+đồ|biểu\s+đồ|đồ\s+thị|"
    r"(?:từ\s+viết\s+tắt|chữ\s+viết\s+tắt|ký\s+hiệu|thuật\s+ngữ)"
    r"(?:\s*(?:,|và|&)\s*(?:từ\s+viết\s+tắt|chữ\s+viết\s+tắt|ký\s+hiệu|thuật\s+ngữ))*"
    r")|"
    r"list\s+of\s+(?:figures|tables|illustrations|charts|abbreviations|acronyms|symbols)|"
    r"lời\s+(?:cảm\s+ơn|nói\s+đầu|mở\s+đầu|giới\s+thiệu|cam\s+đoan)|"
    r"cảm\s+ơn|cam\s+đoan|nhận\s+xét(?:\s+của\s+.*)?|phiếu\s+nhận\s+xét|"
    r"tóm\s+tắt(?:\s+(?:báo\s+cáo|luận\s+văn|đồ\s+án|khóa\s+luận|nội\s+dung))?|"
    r"abstract|acknowledg(?:e)?ments?|preface|foreword|executive\s+summary|declaration"
    r")\s*[:.]?\s*$",
    re.IGNORECASE,
)

_MAJOR_STANDALONE_H1_RE = re.compile(
    r"^\s*(?:"
    r"mở\s+đầu|đặt\s+vấn\s+đề|introduction|"
    r"(?:danh\s+mục\s+|nguồn\s+)?tài\s+liệu\s+(?:tham\s+khảo|trích\s+dẫn)|"
    r"references|bibliography|works\s+cited|"
    r"kết\s+luận(?:\s+(?:và|&)\s+(?:kiến\s+nghị|đề\s+xuất|hướng\s+phát\s+triển))?|"
    r"conclusions?(?:\s+and\s+(?:recommendations|future\s+work))?|"
    r"phụ\s+lục(?:\s*[:.\-–]\s*\S.*|\s+(?:[A-Z0-9IVXLCDM]+|\d+)(?:\s*[:.\-–]\s*\S.*)?)?|"
    r"appendix(?:\s*[:.\-–]\s*\S.*|\s+(?:[A-Z0-9IVXLCDM]+|\d+)(?:\s*[:.\-–]\s*\S.*)?)?"
    r")\s*\.?\s*$",
    re.IGNORECASE,
)

_PAGE_FIELD_NAMES = frozenset({"PAGE", "NUMPAGES", "SECTIONPAGES"})


def is_page_number_only_part(
    non_field_text: str,
    field_names: Sequence[str],
    has_non_text_media: bool = False,
) -> bool:
    """Kiểm tra vùng Header/Footer có phải chỉ chứa số trang động (không có chữ tùy chỉnh) hay không."""
    if has_non_text_media:
        return False
    upper_fields = [f.strip().upper() for f in field_names if f and f.strip()]
    if "PAGE" not in upper_fields:
        return False
    if any(f not in _PAGE_FIELD_NAMES for f in upper_fields):
        return False

    cleaned = re.sub(r"(?i)\b(?:trang|page|of)\b", " ", non_field_text or "")
    cleaned = re.sub(r"[\s/\-–—|()\[\]:.,]+", "", cleaned)
    return cleaned == ""


def classify_hf_state(
    has_content: bool,
    non_field_text: str,
    field_names: Sequence[str],
    has_non_text_media: bool = False,
) -> str:
    """Phân loại trạng thái Header/Footer: 'empty', 'page_number_only', hoặc 'custom'."""
    if not has_content:
        return "empty"
    if is_page_number_only_part(non_field_text, field_names, has_non_text_media=has_non_text_media):
        return "page_number_only"
    return "custom"


def inspect_hf_element_stats(
    root_el,
    w_ns: str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
) -> Tuple[str, bool, str]:
    """Phân tích trực tiếp XML <w:hdr>/<w:ftr> (dùng chung cho lxml và ElementTree)."""
    if root_el is None:
        return "empty", False, ""

    def _wn(local: str) -> str:
        return f"{{{w_ns}}}{local}"

    w_p = _wn("p")
    w_tbl = _wn("tbl")
    w_drawing = _wn("drawing")
    w_pict = _wn("pict")
    w_hyperlink = _wn("hyperlink")
    w_fld_simple = _wn("fldSimple")
    w_fld_char = _wn("fldChar")
    w_fld_char_type = _wn("fldCharType")
    w_instr = _wn("instr")
    w_instr_text = _wn("instrText")
    w_t = _wn("t")
    w_tab = _wn("tab")

    has_tbl_content = any(
        any((t.text or "").strip() for t in tbl.iter(w_t))
        or tbl.find(f".//{w_fld_char}") is not None
        or tbl.find(f".//{w_fld_simple}") is not None
        for tbl in root_el.iter(w_tbl)
    )
    has_non_text_media = (
        has_tbl_content
        or root_el.find(f".//{w_drawing}") is not None
        or root_el.find(f".//{w_pict}") is not None
        or root_el.find(f".//{w_hyperlink}") is not None
    )

    field_names: List[str] = []
    non_field_parts: List[str] = []
    full_text_parts: List[str] = []

    for p_el in root_el.iter(w_p):
        fld_stack: List[bool] = []

        def _walk(node, in_simple: bool = False) -> None:
            tag = node.tag
            if tag == w_fld_simple:
                instr_val = (node.attrib.get(w_instr) or "").strip()
                if instr_val:
                    field_names.append(instr_val.split()[0].upper())
                for ch in list(node):
                    _walk(ch, in_simple=True)
            elif tag == w_fld_char:
                ftype = (node.attrib.get(w_fld_char_type) or "").strip().lower()
                if ftype == "begin":
                    fld_stack.append(False)
                elif ftype == "separate" and fld_stack:
                    fld_stack[-1] = True
                elif ftype == "end" and fld_stack:
                    fld_stack.pop()
            elif tag == w_instr_text:
                txt = (node.text or "").strip()
                if txt:
                    field_names.append(txt.split()[0].upper())
            elif tag == w_t:
                txt = node.text or ""
                full_text_parts.append(txt)
                if not in_simple and not fld_stack:
                    non_field_parts.append(txt)
            elif tag == w_tab:
                full_text_parts.append(" ")
                if not in_simple and not fld_stack:
                    non_field_parts.append(" ")
            else:
                for ch in list(node):
                    _walk(ch, in_simple=in_simple)

        for child in list(p_el):
            _walk(child, in_simple=False)

    preview = " ".join("".join(full_text_parts).split())[:80]
    has_page_field = any(fn == "PAGE" for fn in field_names)
    has_content = bool(preview or field_names or has_non_text_media)
    state = classify_hf_state(
        has_content=has_content,
        non_field_text="".join(non_field_parts),
        field_names=field_names,
        has_non_text_media=has_non_text_media,
    )
    return state, has_page_field, preview


def is_frontmatter_heading_text(text: str) -> bool:
    """Nhận diện tiêu đề thuộc phần tiền nội dung (Mục lục, Danh mục, Lời cảm ơn, Tóm tắt...)."""
    clean = " ".join((text or "").strip().split())
    if not clean:
        return False
    if _NUMBERED_CONTENT_H1_RE.match(clean):
        return False
    return bool(_FRONTMATTER_H1_RE.match(clean))


def is_major_unnumbered_heading(
    text: str,
    *,
    is_all_bold: bool = False,
    is_centered: bool = False,
    max_pt: Optional[float] = None,
    style_name: str = "",
) -> bool:
    """
    Nhận diện tiêu đề mục lớn không đánh số (Mục lục, Danh mục bảng biểu/hình ảnh,
    Lời cảm ơn, Tóm tắt, Kết luận, Tài liệu tham khảo, Phụ lục...) để sang trang mới.
    """
    clean = " ".join((text or "").strip().split())
    if not clean or len(clean) > 120 or "\n" in (text or ""):
        return False
    if clean.endswith((":", ";", ",")):
        return False
    if not (is_frontmatter_heading_text(clean) or _MAJOR_STANDALONE_H1_RE.match(clean)):
        return False
    sname = (style_name or "").strip().lower()
    has_heading_cue = (
        is_all_bold
        or clean.isupper()
        or is_centered
        or (max_pt is not None and max_pt >= 14.0)
        or sname.startswith(("heading", "tiêu đề", "toc heading"))
    )
    return bool(has_heading_cue)


def paragraph_page_break_flags(
    p_el,
    w_ns: str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
) -> Tuple[bool, bool, bool]:
    """
    Phân tích ngắt trang cứng (<w:br w:type="page"/>) bên trong một <w:p> (dùng chung lxml & ElementTree).
    Trả về (has_visible_content, starts_with_page_break, ends_with_page_break).
    """
    if p_el is None:
        return False, False, False

    w_br = f"{{{w_ns}}}br"
    w_type = f"{{{w_ns}}}type"
    w_t = f"{{{w_ns}}}t"
    w_drawing = f"{{{w_ns}}}drawing"
    w_pict = f"{{{w_ns}}}pict"
    w_fld_simple = f"{{{w_ns}}}fldSimple"
    w_fld_char = f"{{{w_ns}}}fldChar"
    w_fld_char_type = f"{{{w_ns}}}fldCharType"
    w_ppr = f"{{{w_ns}}}pPr"

    saw_content = False
    starts_with_break = False
    last_was_break = False

    def _walk(node) -> None:
        nonlocal saw_content, starts_with_break, last_was_break
        tag = node.tag
        if tag == w_ppr:
            return
        if tag == w_br:
            if (node.attrib.get(w_type) or "").strip().lower() == "page":
                if not saw_content:
                    starts_with_break = True
                last_was_break = True
            return
        if tag == w_t:
            if (node.text or "").strip():
                saw_content = True
                last_was_break = False
            return
        if tag in (w_drawing, w_pict, w_fld_simple):
            saw_content = True
            last_was_break = False
            return
        if tag == w_fld_char:
            if (node.attrib.get(w_fld_char_type) or "").strip().lower() == "begin":
                saw_content = True
                last_was_break = False
            return
        for ch in list(node):
            _walk(ch)

    for child in list(p_el):
        _walk(child)

    return saw_content, starts_with_break, last_was_break


def detect_content_start_section(
    section_h1s: Sequence[Sequence[str]],
    section_has_toc: Sequence[bool],
    existing_pg_starts: Sequence[Optional[int]],
    cover_section_active: bool,
) -> int:
    """Xác định chỉ số section (0-based) bắt đầu phần nội dung chính."""
    num_sections = len(section_h1s)
    if num_sections <= 1:
        return 0

    for idx in range(1, num_sections):
        if existing_pg_starts[idx] == 1:
            return idx

    start_search = 1 if cover_section_active else 0
    for idx in range(start_search, num_sections):
        for h1_txt in section_h1s[idx]:
            if not is_frontmatter_heading_text(h1_txt):
                return idx

    if cover_section_active:
        if num_sections >= 3 and (
            section_has_toc[1]
            or any(is_frontmatter_heading_text(h) for h in section_h1s[1])
        ):
            return 2
        return 1
    return 0


def detect_single_section_cover(
    has_pg_borders: bool,
    para_signals: Sequence[Tuple[str, bool, bool, Optional[float], bool, bool]],
) -> bool:
    """
    Kiểm tra tài liệu 1 section có mở đầu bằng trang bìa + ngắt trang hay không.
    Mỗi phần tử trong para_signals:
      (text, is_title_style, is_centered, max_size_pt, page_break_before, has_page_break_inside)
    """
    non_empty = 0
    saw_signal = bool(has_pg_borders)
    break_idx: Optional[int] = None

    for idx, (text, is_title, is_centered, max_pt, br_before, br_inside) in enumerate(para_signals):
        clean = (text or "").strip()
        if br_before and non_empty > 0:
            break_idx = idx
            break
        if clean:
            non_empty += 1
            if (
                is_title
                or (is_centered and (max_pt is None or max_pt >= 14.0))
                or is_cover_location_date(clean)
            ):
                saw_signal = True
            if non_empty > 25:
                return False
        if br_inside and non_empty > 0:
            break_idx = idx + 1
            break

    if break_idx is None or not saw_signal:
        return False
    return any((p[0] or "").strip() for p in para_signals[break_idx:])


@dataclass(frozen=True)
class SectionPagePlan:
    """Kế hoạch xử lý Header, Footer và đánh số trang cho một section."""

    different_first_page: bool = False
    clear_first_page_header: bool = False
    clear_first_page_footer: bool = False
    role: str = "arabic"  # "skip" | "roman" | "arabic"
    pg_num_fmt: Optional[str] = None
    pg_num_start: Optional[int] = None
    header_action: str = "keep"  # "keep" | "clear" | "write"
    footer_action: str = "keep"  # "keep" | "clear" | "write"
    header_pn_slot: Optional[str] = None  # "left" | "center" | "right" | None
    footer_pn_slot: Optional[str] = None  # "left" | "center" | "right" | None
    use_section_pages: bool = False
    show_total_pages: bool = True


def compute_section_page_plans(
    num_sections: int,
    preset: ReportPreset,
    header_mode: str = "auto",
    no_header: bool = False,
    no_footer: bool = False,
    header_left: Optional[str] = None,
    header_right: Optional[str] = None,
    footer_left: Optional[str] = None,
    skip_first_page_hf: str = "auto",
    force_page_numbers: bool = False,
    cover_section_active: bool = False,
    single_section_has_cover: bool = False,
    sec0_has_title_style: bool = False,
    sec0_has_h1: bool = False,
    sec0_has_frontmatter: bool = False,
    sec0_non_empty_count: int = 0,
    orig_sec_diff_first: Sequence[bool] = (),
    orig_sec_has_pg_borders: Sequence[bool] = (),
    orig_hdr_states: Sequence[str] = (),
    orig_ftr_states: Sequence[str] = (),
    orig_fp_hdr_states: Sequence[str] = (),
    orig_fp_ftr_states: Sequence[str] = (),
    orig_pg_starts: Sequence[Optional[int]] = (),
    orig_pg_fmts: Sequence[Optional[str]] = (),
    section_h1s: Sequence[Sequence[str]] = (),
    section_has_toc: Sequence[bool] = (),
) -> Tuple[List[SectionPagePlan], List[str]]:
    """Tính kế hoạch thống nhất cho cả python-docx và stdlib để xử lý Header/Footer & đánh số trang."""
    if num_sections <= 0:
        return [], []

    warnings: List[str] = []
    eff_mode = (header_mode or "auto").strip().lower()
    if eff_mode == "keep":
        if preset.page_number_explicit or force_page_numbers:
            warnings.append(
                "Đang dùng --header-mode keep (--keep-hf): giữ nguyên Header/Footer gốc và bỏ qua cấu hình đánh số trang mới."
            )
        return [SectionPagePlan(header_action="keep", footer_action="keep") for _ in range(num_sections)], warnings

    if eff_mode == "none":
        return [
            SectionPagePlan(
                different_first_page=False,
                clear_first_page_header=True,
                clear_first_page_footer=True,
                role="skip",
                header_action="clear",
                footer_action="clear",
            )
            for _ in range(num_sections)
        ], warnings

    pn_pos = preset.page_number_pos
    pn_zone = "header" if pn_pos.startswith("header-") else ("footer" if pn_pos.startswith("footer-") else "none")
    pn_slot = pn_pos.split("-", 1)[1] if "-" in pn_pos else None

    if pn_zone == "header" and no_header:
        if preset.page_number_explicit:
            warnings.append("Đã truyền --no-header nên không thể chèn số trang lên Header.")
        pn_zone = "none"
        pn_slot = None
    elif pn_zone == "footer" and no_footer:
        if preset.page_number_explicit:
            warnings.append("Đã truyền --no-footer nên không thể chèn số trang xuống Footer.")
        pn_zone = "none"
        pn_slot = None

    explicit_hdr_flag = (header_left is not None) or (header_right is not None)
    explicit_ftr_flag = footer_left is not None
    pn_explicit = preset.page_number_explicit or force_page_numbers

    # Xác định section bắt đầu đánh số Ả Rập từ 1 (nếu có)
    arabic_start_idx: Optional[int] = None
    explicit_restart = False
    if preset.page_start_section is not None:
        if preset.page_start_section >= num_sections:
            raise ValueError(
                f"--page-start-section {preset.page_start_section} vượt quá số section hiện có (0..{num_sections - 1})."
            )
        arabic_start_idx = preset.page_start_section
        explicit_restart = True
    else:
        for i in range(1, num_sections):
            if orig_pg_starts[i] == 1 and orig_pg_fmts[i] in (None, "decimal"):
                arabic_start_idx = i
                break
        has_frontmatter_signal = (
            sec0_has_frontmatter
            or any(section_has_toc)
            or any(is_frontmatter_heading_text(h) for hs in section_h1s for h in hs)
        )
        if arabic_start_idx is None and (preset.frontmatter_roman or has_frontmatter_signal):
            arabic_start_idx = detect_content_start_section(
                section_h1s,
                section_has_toc,
                orig_pg_starts,
                cover_section_active=cover_section_active,
            )
            explicit_restart = True

    sec0_is_real_cover = (num_sections > 1) and (
        bool(orig_sec_has_pg_borders[0])
        or sec0_has_title_style
        or (sec0_non_empty_count <= 25 and not sec0_has_h1 and not sec0_has_frontmatter)
    )
    legacy_skip_sec0 = (
        (not pn_explicit)
        and num_sections > 1
        and (
            bool(orig_sec_has_pg_borders[0])
            or (orig_hdr_states[0] == "empty" and orig_ftr_states[0] == "empty")
        )
    )

    # Xác định vai trò từng section trước để biết tổng số section La Mã nếu có
    roles: List[str] = []
    for idx in range(num_sections):
        if arabic_start_idx is not None and idx < arabic_start_idx:
            if idx == 0 and sec0_is_real_cover:
                roles.append("skip")
            elif preset.frontmatter_roman:
                roles.append("roman")
            else:
                roles.append("skip")
        elif (
            arabic_start_idx is None
            and idx == 0
            and (sec0_is_real_cover or legacy_skip_sec0)
            and (skip_first_page_hf != "never" or bool(orig_sec_has_pg_borders[0]) or sec0_has_title_style)
        ):
            roles.append("skip")
        else:
            roles.append("arabic")

    roman_count = sum(1 for r in roles if r == "roman")
    first_roman_assigned = False
    warned_custom_hdr = False
    warned_custom_ftr = False
    warned_total_omitted = False

    plans: List[SectionPagePlan] = []
    for idx in range(num_sections):
        role = roles[idx]

        # Ẩn trang đầu tiên
        if skip_first_page_hf == "always":
            diff_first = idx == 0
        elif skip_first_page_hf == "never":
            diff_first = False
        else:
            if idx == 0:
                if num_sections > 1:
                    diff_first = bool(
                        orig_sec_diff_first[0]
                        or sec0_is_real_cover
                        or preset.page_number_style == "nd30"
                    )
                else:
                    diff_first = bool(
                        orig_sec_diff_first[0]
                        or preset.page_number_style == "nd30"
                        or single_section_has_cover
                    )
            else:
                diff_first = False

        clear_fp_hdr = diff_first and (
            no_header or orig_fp_hdr_states[idx] in ("empty", "page_number_only") or force_page_numbers
        )
        clear_fp_ftr = diff_first and (
            no_footer or orig_fp_ftr_states[idx] in ("empty", "page_number_only") or force_page_numbers
        )

        # Quy tắc pgNumType cho section
        pg_num_fmt: Optional[str] = None
        pg_num_start: Optional[int] = None
        if role == "roman":
            pg_num_fmt = "lowerRoman"
            if not first_roman_assigned:
                pg_num_start = 1
                first_roman_assigned = True
        elif role == "arabic":
            if arabic_start_idx is not None and idx == arabic_start_idx:
                if explicit_restart:
                    pg_num_fmt = "decimal"
                    pg_num_start = orig_pg_starts[idx] if orig_pg_starts[idx] is not None else 1
                elif orig_pg_fmts[idx] and orig_pg_fmts[idx] != "decimal":
                    pg_num_fmt = "decimal"
                    pg_num_start = orig_pg_starts[idx]
            elif arabic_start_idx is not None and idx > arabic_start_idx:
                if orig_pg_fmts[idx] and orig_pg_fmts[idx] != "decimal":
                    pg_num_fmt = "decimal"
                    pg_num_start = orig_pg_starts[idx]
            elif pn_explicit and orig_pg_fmts[idx] and orig_pg_fmts[idx] != "decimal":
                pg_num_fmt = "decimal"
                pg_num_start = orig_pg_starts[idx]

        # Quy tắc Header / Footer
        header_action = "keep"
        footer_action = "keep"
        header_pn_slot: Optional[str] = None
        footer_pn_slot: Optional[str] = None
        use_sec_pages = False
        show_total = True

        if role == "skip":
            if no_header or (
                orig_hdr_states[idx] == "empty" and orig_fp_hdr_states[idx] == "empty"
            ) or (pn_explicit and orig_hdr_states[idx] == "page_number_only"):
                header_action = "clear"
            if no_footer or (
                orig_ftr_states[idx] == "empty" and orig_fp_ftr_states[idx] == "empty"
            ) or (pn_explicit and orig_ftr_states[idx] == "page_number_only"):
                footer_action = "clear"
            plans.append(
                SectionPagePlan(
                    different_first_page=diff_first,
                    clear_first_page_header=clear_fp_hdr,
                    clear_first_page_footer=clear_fp_ftr,
                    role=role,
                    pg_num_fmt=pg_num_fmt,
                    pg_num_start=pg_num_start,
                    header_action=header_action,
                    footer_action=footer_action,
                )
            )
            continue

        # Header
        want_pn_in_hdr = pn_zone == "header"
        if no_header:
            header_action = "clear"
        elif explicit_hdr_flag:
            if (header_left or "") or (header_right or "") or want_pn_in_hdr:
                header_action = "write"
                header_pn_slot = pn_slot if want_pn_in_hdr else None
            else:
                header_action = "clear"
        elif want_pn_in_hdr:
            if orig_hdr_states[idx] in ("empty", "page_number_only") or force_page_numbers:
                header_action = "write"
                header_pn_slot = pn_slot
            else:
                header_action = "keep"
                if not warned_custom_hdr:
                    warnings.append(
                        f"Section {idx} đã có Header tùy chỉnh nên không ghi đè số trang (dùng --force-page-numbers để thay thế)."
                    )
                    warned_custom_hdr = True
        elif pn_explicit and orig_hdr_states[idx] == "page_number_only":
            header_action = "clear"
        else:
            header_action = "keep"

        # Footer
        want_pn_in_ftr = pn_zone == "footer"
        if no_footer:
            footer_action = "clear"
        elif explicit_ftr_flag:
            if (footer_left or "") or want_pn_in_ftr:
                footer_action = "write"
                footer_pn_slot = pn_slot if want_pn_in_ftr else None
            else:
                footer_action = "clear"
        elif want_pn_in_ftr:
            if orig_ftr_states[idx] == "empty":
                footer_action = "write"
                footer_pn_slot = pn_slot
            elif orig_ftr_states[idx] == "page_number_only":
                if pn_explicit:
                    footer_action = "write"
                    footer_pn_slot = pn_slot
                else:
                    footer_action = "keep"
            elif force_page_numbers:
                footer_action = "write"
                footer_pn_slot = pn_slot
            else:
                footer_action = "keep"
                if pn_explicit and not warned_custom_ftr:
                    warnings.append(
                        f"Section {idx} đã có Footer tùy chỉnh nên không ghi đè số trang (dùng --force-page-numbers để thay thế)."
                    )
                    warned_custom_ftr = True
        elif pn_explicit and orig_ftr_states[idx] == "page_number_only":
            footer_action = "clear"
        else:
            footer_action = "keep"

        # Tính toán tổng số trang (/ Y)
        if role == "roman":
            use_sec_pages = True
            show_total = roman_count == 1
            if (
                not show_total
                and preset.page_number_format in ("page-of-total", "x-of-y")
                and not warned_total_omitted
            ):
                warnings.append(
                    "Phần tiền nội dung La Mã có nhiều section nên bỏ qua '/ Y' để tránh lệch tổng số trang."
                )
                warned_total_omitted = True
        else:
            if arabic_start_idx is not None and arabic_start_idx > 0:
                has_later = any(
                    j > arabic_start_idx and orig_pg_starts[j] != 1
                    for j in range(num_sections)
                )
                use_sec_pages = (idx == arabic_start_idx) and not has_later
                show_total = not has_later
                if (
                    has_later
                    and pn_explicit
                    and preset.page_number_format in ("page-of-total", "x-of-y")
                    and not warned_total_omitted
                ):
                    warnings.append(
                        "Nội dung bắt đầu lại từ trang 1 và kéo dài qua nhiều section nên bỏ '/ Y' để tránh hiển thị tổng trang sai."
                    )
                    warned_total_omitted = True
            else:
                use_sec_pages = False
                show_total = True

        plans.append(
            SectionPagePlan(
                different_first_page=diff_first,
                clear_first_page_header=clear_fp_hdr,
                clear_first_page_footer=clear_fp_ftr,
                role=role,
                pg_num_fmt=pg_num_fmt,
                pg_num_start=pg_num_start,
                header_action=header_action,
                footer_action=footer_action,
                header_pn_slot=header_pn_slot,
                footer_pn_slot=footer_pn_slot,
                use_section_pages=use_sec_pages,
                show_total_pages=show_total,
            )
        )

    return plans, warnings
