"""
report_presets.py
=================
Định nghĩa bộ quy chuẩn (presets) định dạng báo cáo Microsoft Word (.docx),
bảng màu Navy / đơn sắc (--monochrome) và bộ hàm áp dụng tùy biến linh hoạt + trợ giúp trang bìa.

Các preset hỗ trợ:
- vn-standard : (Mặc định) Chuẩn báo cáo kỹ thuật / đồ án / chuyên đề tại Việt Nam
                (A4, lề 2-2-3-2 cm, Times New Roman 13pt, thụt đầu dòng 1.0 cm, bảng màu Navy #002060).
- minimal     : Phong cách tối giản hiện đại
                (A4, lề đều 2.2 cm, Arial 11.5pt, căn trái không thụt đầu dòng, đơn sắc đen-xám,
                không ép H1 IN HOA, không kẻ dưới H1, bảng thoáng chỉ kẻ ngang kiểu booktabs).
"""

import re
from dataclasses import dataclass, field, replace
from typing import Dict, Optional, Tuple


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
    table_border_style: str = "grid"  # "grid" | "horizontal"
    caption_size_pt: float = 11.5
    caption_italic: bool = True

    # Header / Footer
    hf_size_pt: float = 10.0
    cover_style: str = "classic_border"
    page_number_label: str = "Trang"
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

MINIMAL_COLORS = ColorPalette(
    primary="111111",       # Đen dịu tối giản cho Heading 1
    secondary="1F1F1F",     # Đen than cho Heading 2 & mã nguồn
    tertiary="333333",      # Xám đậm cho Heading 3
    text="1F1F1F",          # Đen than tự nhiên cho văn xuôi
    muted="666666",         # Xám trung tính cho chú thích & Header/Footer
    border="D9D9D9",        # Xám nhạt thanh mảnh cho đường kẻ ngang bảng
    table_header_bg="FFFFFF",
    table_header_fg="111111",
    table_stripe_bg="FFFFFF",
    code_bg="F7F7F7",
    code_border="E0E0E0",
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
        table_border_style="grid",
        caption_size_pt=11.5,
        cover_style="classic_border",
        page_number_label="Trang",
        colors=VN_COLORS,
    ),
    "minimal": ReportPreset(
        name="minimal",
        display_name="Tối giản hiện đại (Đơn sắc / Không chân / Bảng kẻ ngang)",
        page_width_cm=21.0,
        page_height_cm=29.7,
        margin_top_cm=2.2,
        margin_bottom_cm=2.2,
        margin_left_cm=2.2,
        margin_right_cm=2.2,
        font_body="Arial",
        font_heading="Arial",
        font_mono="Consolas",
        body_size_pt=11.5,
        line_spacing=1.3,
        space_before_pt=0.0,
        space_after_pt=6.0,
        body_align="left",
        first_line_indent_cm=0.0,
        h1_size_pt=15.0,
        h1_bold=True,
        h1_uppercase=False,
        h1_bottom_border=False,
        h1_space_before_pt=16.0,
        h1_space_after_pt=6.0,
        h2_size_pt=13.0,
        h2_bold=True,
        h2_space_before_pt=12.0,
        h2_space_after_pt=4.0,
        h3_size_pt=12.0,
        h3_bold=True,
        h3_italic=False,
        h3_space_before_pt=8.0,
        h3_space_after_pt=2.0,
        table_font_size_pt=10.5,
        table_header_bold=True,
        table_stripe=False,
        table_border_style="horizontal",
        caption_size_pt=10.5,
        caption_italic=True,
        hf_size_pt=9.5,
        cover_style="minimal_clean",
        page_number_label="Trang",
        monochrome=True,
        colors=MINIMAL_COLORS,
    ),
}


def get_preset(name: str = "vn-standard") -> ReportPreset:
    """Lấy preset theo tên (vn-standard, minimal), hỗ trợ các alias ngắn gọn."""
    aliases = {
        "vn": "vn-standard",
        "standard": "vn-standard",
        "academic": "vn-standard",
        "thesis": "vn-standard",
        "report": "vn-standard",
        "default": "vn-standard",
        "min": "minimal",
        "minimalist": "minimal",
        "clean": "minimal",
        "simple": "minimal",
    }
    key = aliases.get(name.strip().lower(), name.strip().lower())
    if key not in PRESETS:
        available = ", ".join(PRESETS.keys())
        raise ValueError(f"Preset không hợp lệ: '{name}'. Các preset hỗ trợ: {available}")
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
    monochrome: Optional[bool] = None,
    table_borders: Optional[str] = None,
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

    if table_borders is not None:
        norm_tb = table_borders.strip().lower()
        if norm_tb not in ("grid", "horizontal"):
            raise ValueError(
                f"Kiểu viền bảng không hợp lệ: '{table_borders}'. Chỉ hỗ trợ 'grid' hoặc 'horizontal'."
            )
        updates["table_border_style"] = norm_tb

    if monochrome is True:
        updates["monochrome"] = True
        if not preset.monochrome:
            updates["colors"] = MONO_COLORS
        updates["table_stripe"] = False
        if h1_border is None:
            updates["h1_bottom_border"] = False
    elif monochrome is False:
        updates["monochrome"] = False
        updates["colors"] = VN_COLORS
        eff_tb = updates.get("table_border_style", preset.table_border_style)
        updates["table_stripe"] = eff_tb == "grid"

    if h1_border is not None:
        updates["h1_bottom_border"] = h1_border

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
