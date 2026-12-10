"""
report_presets.py
=================
Định nghĩa các bộ quy chuẩn (presets) định dạng báo cáo Microsoft Word (.docx).

Hỗ trợ 3 preset chính:
- vn-standard : Chuẩn báo cáo kỹ thuật / đồ án / chuyên đề tại Việt Nam
                (A4, lề 2-2-3-2 cm, Times New Roman 13pt, bảng màu Navy #002060).
- modern      : Chuẩn báo cáo kỹ thuật / doanh nghiệp hiện đại
                (A4, lề 2.2 cm đều, Calibri/Segoe UI 11pt, bảng màu Slate & Classic Blue).
- vn-admin    : Chuẩn văn bản hành chính theo Nghị định 30/2020/NĐ-CP
                (A4, lề 2-2-3-2 cm, Times New Roman 13-14pt, Quốc hiệu & Tiêu ngữ).
"""

from dataclasses import dataclass, field
from typing import Dict


@dataclass(frozen=True)
class ColorPalette:
    """Bảng màu dùng cho tiêu đề, nội dung, bảng biểu và callout."""

    primary: str      # Màu chủ đạo (tiêu đề chính, accent cover)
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
    """Thông số định dạng toàn diện cho một loại báo cáo."""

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
    caption_size_pt: float = 11.5
    caption_italic: bool = True

    # Header / Footer / Cover
    hf_size_pt: float = 10.0
    cover_style: str = "classic_border"  # "classic_border" | "modern_band" | "admin_header"
    page_number_label: str = "Trang"

    colors: ColorPalette = field(default_factory=lambda: VN_COLORS)

    @property
    def printable_width_cm(self) -> float:
        """Bề rộng vùng in khả dụng (cm)."""
        return round(self.page_width_cm - self.margin_left_cm - self.margin_right_cm, 2)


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

MODERN_COLORS = ColorPalette(
    primary="0F4C81",       # Classic Blue
    secondary="1E3A5F",     # Deep Slate Blue
    tertiary="0D9488",      # Teal Accent
    text="2D3748",          # Slate Dark
    muted="64748B",         # Slate Muted
    border="CBD5E1",        # Cool Gray Border
    table_header_bg="0F4C81",
    table_header_fg="FFFFFF",
    table_stripe_bg="F8FAFC",
    code_bg="F1F5F9",
    code_border="CBD5E1",
    callout_note_bg="F0F9FF",
    callout_note_border="0284C7",
    callout_warn_bg="FEF3C7",
    callout_warn_border="D97706",
    callout_tip_bg="ECFDF5",
    callout_tip_border="059669",
)


PRESETS: Dict[str, ReportPreset] = {
    "vn-standard": ReportPreset(
        name="vn-standard",
        display_name="Chuẩn Việt Nam (Nghị định 30 & Học thuật/Kỹ thuật)",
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
    "modern": ReportPreset(
        name="modern",
        display_name="Hiện đại / Doanh nghiệp (Modern Technical & Business)",
        page_width_cm=21.0,
        page_height_cm=29.7,
        margin_top_cm=2.2,
        margin_bottom_cm=2.2,
        margin_left_cm=2.2,
        margin_right_cm=2.2,
        font_body="Calibri",
        font_heading="Calibri",
        font_mono="Consolas",
        body_size_pt=11.0,
        line_spacing=1.25,
        space_before_pt=0.0,
        space_after_pt=6.0,
        body_align="left",
        h1_size_pt=16.0,
        h1_bold=True,
        h1_uppercase=False,
        h1_bottom_border=True,
        h1_space_before_pt=16.0,
        h1_space_after_pt=6.0,
        h2_size_pt=13.0,
        h2_space_before_pt=12.0,
        h2_space_after_pt=4.0,
        h3_size_pt=11.5,
        h3_italic=False,
        table_font_size_pt=10.0,
        caption_size_pt=10.0,
        hf_size_pt=9.0,
        cover_style="modern_band",
        page_number_label="Page",
        colors=MODERN_COLORS,
    ),
    "vn-admin": ReportPreset(
        name="vn-admin",
        display_name="Hành chính Việt Nam (Nghị định 30/2020/NĐ-CP)",
        page_width_cm=21.0,
        page_height_cm=29.7,
        margin_top_cm=2.0,
        margin_bottom_cm=2.0,
        margin_left_cm=3.0,
        margin_right_cm=2.0,
        font_body="Times New Roman",
        font_heading="Times New Roman",
        font_mono="Consolas",
        body_size_pt=13.5,
        line_spacing=1.3,
        space_before_pt=0.0,
        space_after_pt=6.0,
        body_align="justify",
        first_line_indent_cm=1.0,
        h1_size_pt=14.0,
        h1_bold=True,
        h1_uppercase=True,
        h1_bottom_border=False,
        h2_size_pt=13.5,
        h3_size_pt=13.5,
        table_font_size_pt=12.0,
        caption_size_pt=12.0,
        cover_style="admin_header",
        page_number_label="Trang",
        colors=VN_COLORS,
    ),
}


def get_preset(name: str) -> ReportPreset:
    """Lấy preset theo tên, hỗ trợ tên alias ngắn gọn."""
    aliases = {
        "vn": "vn-standard",
        "standard": "vn-standard",
        "academic": "vn-standard",
        "nd30": "vn-admin",
        "admin": "vn-admin",
        "business": "modern",
        "enterprise": "modern",
    }
    key = aliases.get(name.strip().lower(), name.strip().lower())
    if key not in PRESETS:
        available = ", ".join(PRESETS.keys())
        raise ValueError(f"Preset không hợp lệ: '{name}'. Các preset hỗ trợ: {available}")
    return PRESETS[key]
