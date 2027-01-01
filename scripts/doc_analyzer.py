"""
doc_analyzer.py
===============
Lõi phân tích cấu trúc & lập kế hoạch định dạng dùng chung 100% cho cả
`backend_docx.py` (lxml / python-docx), `backend_stdlib.py` (ElementTree thuần)
và `ooxml_audit.py`.

Các thành phần chính:
- CanonicalStyleRegistry : ánh xạ `styleId` bản địa hóa (VD Word tiếng Việt `u1`,
  `Mucluc1`, `Banghinhminhhoa`, `LiBang`, `Tiu`, `Tiuphu`) về tên chuẩn OOXML.
- Bộ nhận diện dùng chung: Heading 1–4, mục lớn không đánh số, tiền nội dung,
  chú thích Bảng/Hình, trang bìa, danh sách, bảng dàn trang và độ rộng cột bảng.
- SectionSplitPlan       : lập kế hoạch tự động chèn Section Break (nextPage)
  an toàn & idempotent tách Bìa / Tiền nội dung / Nội dung chính.
- SectionPagePlan        : lập kế hoạch Header/Footer và đánh số trang đa section.
"""

import re
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Tuple

from report_spec import (
    MONOSPACE_FONTS,
    ReportSpec,
    W_NS,
    dxa_to_cm,
    half_pt_to_pt,
)


def _w(local: str, w_ns: str = W_NS) -> str:
    return f"{{{w_ns}}}{local}"


# =============================================================================
# Regular Expressions (Shared Across All Engines)
# =============================================================================

CAPTION_RE = re.compile(
    r"^(?:Hình|Figure|Bảng|Table)(?:\s+\d+(?:\.\d+)*\s*(?:[:.\-–]\s*|\s+)|(?:\s*[:.]))\S.+",
    re.IGNORECASE,
)

EXCLUDE_HEADING_RE = re.compile(
    r"^(?:Hình|Figure|Bảng|Table|Ghi chú|Lưu ý|Chú thích|Nguồn|Source|Ví dụ|Example)\b",
    re.IGNORECASE,
)

# Heading 1–4 typed-text patterns
H4_TEXT_RE = re.compile(r"^\d+\.\d+\.\d+\.\d+\.?\s+\S+.*$")
H3_TEXT_RE = re.compile(r"^\d+\.\d+\.\d+\.?\s+\S+.*$")
H2_TEXT_RE = re.compile(r"^\d+\.\d+\.?\s+\S+.*$")
H1_CHAPTER_RE = re.compile(
    r"^(?:CHƯƠNG|PHẦN|CHAPTER|PART)\s+[\dIVXLCDM]+(?:[:.\-–\s].*)?$",
    re.IGNORECASE,
)
H1_ROMAN_RE = re.compile(r"^[IVXLCDM]+\.\s+\S+.*$")
H1_NUM_RE = re.compile(r"^\d+\.\s+\S+.*$")
H1_ALPHA_RE = re.compile(r"^[A-ZĐ]\.\s+\S+.*$")

_ROMAN_SINGLE_LETTERS = frozenset({"I", "V", "X", "L", "C", "D", "M"})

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

COVER_SIGNAL_TEXT_RE = re.compile(
    r"(?:cộng\s+hòa\s+xã\s+hội\s+chủ\s+nghĩa\s+việt\s+nam|"
    r"độc\s+lập\s*[-–]\s*tự\s+do\s*[-–]\s*hạnh\s+phúc|"
    r"báo\s+cáo\s+(?:kỹ\s+thuật|thực\s+tập|tổng\s+kết|đồ\s+án|môn\s+học|nghiên\s+cứu|khoa\s+học)?|"
    r"đồ\s+án\s+(?:tốt\s+nghiệp|môn\s+học|chuyên\s+ngành)?|"
    r"luận\s+(?:văn|án)|khóa\s+luận|tiểu\s+luận|chuyên\s+đề)",
    re.IGNORECASE,
)

NON_INDENTED_ITEM_RE = re.compile(r"^(?:\[\d+\]\s+\S|[•●◦▪▸►\-–—\*+]\s+\S)")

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

_NUMERIC_CELL_RE = re.compile(r"^[\+\-]?[\d\s.,]+%?$|^(STT|#)$", re.IGNORECASE)
_PAGE_FIELD_NAMES = frozenset({"PAGE", "NUMPAGES", "SECTIONPAGES"})


# =============================================================================
# Canonical Style Registry (Handles English & Localized Word styleIds)
# =============================================================================


@dataclass(frozen=True)
class StyleMeta:
    """Thông tin rút gọn về một style trong word/styles.xml."""

    style_id: str
    style_type: str
    canonical_name: str  # lowercase <w:name w:val="..."/>
    based_on: Optional[str] = None
    bold: Optional[bool] = None
    size_pt: Optional[float] = None
    jc: Optional[str] = None
    has_table_borders: bool = False


class CanonicalStyleRegistry:
    """
    Ánh xạ hai chiều giữa `w:styleId` (có thể bị Word tiếng Việt bản địa hóa
    như `u1`, `Mucluc1`, `Banghinhminhhoa`, `LiBang`, `Tiu`, `Binhthng`) và
    tên chuẩn OOXML `<w:name w:val="..."/>` (`heading 1`, `toc 1`, `table of figures`, ...).
    """

    def __init__(self, styles_root=None, w_ns: str = W_NS) -> None:
        self.w_ns = w_ns
        self.by_id: Dict[str, StyleMeta] = {}
        self.by_canonical: Dict[Tuple[str, str], StyleMeta] = {}
        self.default_para_id: Optional[str] = None
        if styles_root is not None:
            self._load(styles_root)

    def _load(self, styles_root) -> None:
        w = lambda local: _w(local, self.w_ns)
        for s_el in styles_root.findall(w("style")):
            sid = (s_el.get(w("styleId")) or "").strip()
            stype = (s_el.get(w("type")) or "paragraph").strip().lower()
            if not sid:
                continue
            name_el = s_el.find(w("name"))
            cname = (name_el.get(w("val")) if name_el is not None else sid) or sid
            cname_low = cname.strip().lower()

            based_el = s_el.find(w("basedOn"))
            based_on = based_el.get(w("val")) if based_el is not None else None

            bold_val: Optional[bool] = None
            size_pt: Optional[float] = None
            rPr = s_el.find(w("rPr"))
            if rPr is not None:
                b_el = rPr.find(w("b"))
                if b_el is not None:
                    raw_b = (b_el.get(w("val")) or "true").strip().lower()
                    bold_val = raw_b not in ("0", "false", "off")
                sz_el = rPr.find(w("sz"))
                if sz_el is not None and sz_el.get(w("val")):
                    try:
                        size_pt = half_pt_to_pt(float(sz_el.get(w("val"))))
                    except ValueError:
                        pass

            jc_val: Optional[str] = None
            pPr = s_el.find(w("pPr"))
            if pPr is not None:
                jc_el = pPr.find(w("jc"))
                if jc_el is not None:
                    jc_val = (jc_el.get(w("val")) or "").strip().lower() or None

            has_tbl_bdr = False
            if stype == "table":
                if "grid" in cname_low:
                    has_tbl_bdr = True
                else:
                    tblPr = s_el.find(w("tblPr"))
                    tblB = tblPr.find(w("tblBorders")) if tblPr is not None else None
                    if tblB is not None:
                        for child in list(tblB):
                            if (child.get(w("val")) or "").strip().lower() not in ("", "none", "nil"):
                                has_tbl_bdr = True
                                break

            meta = StyleMeta(
                style_id=sid,
                style_type=stype,
                canonical_name=cname_low,
                based_on=based_on,
                bold=bold_val,
                size_pt=size_pt,
                jc=jc_val,
                has_table_borders=has_tbl_bdr,
            )
            self.by_id[sid] = meta
            self.by_canonical[(stype, cname_low)] = meta
            if stype == "paragraph" and s_el.get(w("default")) in ("1", "true"):
                self.default_para_id = sid

    def canonical_name_for_id(self, style_id: Optional[str]) -> str:
        if not style_id:
            if self.default_para_id and self.default_para_id in self.by_id:
                return self.by_id[self.default_para_id].canonical_name
            return "normal"
        meta = self.by_id.get(style_id)
        if meta is not None:
            return meta.canonical_name
        return style_id.strip().lower()

    def style_id_for_canonical(self, canonical_name: str, style_type: str = "paragraph") -> Optional[str]:
        low = canonical_name.strip().lower()
        meta = self.by_canonical.get((style_type, low))
        if meta is not None:
            return meta.style_id
        compact = low.replace(" ", "")
        for sid, m in self.by_id.items():
            if m.style_type == style_type and (m.canonical_name == low or sid.lower() == compact):
                return sid
        return None

    def heading_level_for_style(self, style_id: Optional[str]) -> Optional[int]:
        cname = self.canonical_name_for_id(style_id)
        raw = (style_id or "").strip().lower()
        for lvl in (1, 2, 3, 4):
            if cname in (f"heading {lvl}", f"tiêu đề {lvl}", f"đầu đề {lvl}") or raw == f"heading{lvl}":
                return lvl
        return None

    def is_title_or_subtitle(self, style_id: Optional[str]) -> bool:
        cname = self.canonical_name_for_id(style_id)
        return cname in ("title", "subtitle", "tiêu đề", "phụ đề")

    def is_list_style(self, style_id: Optional[str]) -> bool:
        cname = self.canonical_name_for_id(style_id)
        return any(tok in cname for tok in ("list", "bullet", "danh sách"))

    def is_toc_or_tof_style(self, style_id: Optional[str]) -> bool:
        cname = self.canonical_name_for_id(style_id)
        return cname.startswith("toc ") or cname in ("table of figures", "table of authorities")

    def is_table_of_figures_style(self, style_id: Optional[str]) -> bool:
        return self.canonical_name_for_id(style_id) == "table of figures"

    def table_style_has_borders(self, style_id: Optional[str]) -> bool:
        if not style_id:
            return False
        meta = self.by_id.get(style_id)
        if meta is not None:
            return meta.has_table_borders
        return "grid" in style_id.strip().lower()

    def style_effective_bold(self, style_id: Optional[str]) -> bool:
        visited = set()
        cur = style_id
        while cur and cur not in visited:
            visited.add(cur)
            meta = self.by_id.get(cur)
            if meta is None:
                break
            if meta.bold is not None:
                return meta.bold
            cur = meta.based_on
        return False

    def style_effective_size_pt(self, style_id: Optional[str]) -> Optional[float]:
        visited = set()
        cur = style_id
        while cur and cur not in visited:
            visited.add(cur)
            meta = self.by_id.get(cur)
            if meta is None:
                break
            if meta.size_pt is not None:
                return meta.size_pt
            cur = meta.based_on
        return None

    def style_effective_jc(self, style_id: Optional[str]) -> Optional[str]:
        visited = set()
        cur = style_id
        while cur and cur not in visited:
            visited.add(cur)
            meta = self.by_id.get(cur)
            if meta is None:
                break
            if meta.jc is not None:
                return meta.jc
            cur = meta.based_on
        return None


# =============================================================================
# XML-Agnostic Paragraph & Element Predicates
# =============================================================================


def get_p_style_id(p_el, w_ns: str = W_NS) -> Optional[str]:
    pPr = p_el.find(_w("pPr", w_ns))
    if pPr is None:
        return None
    ps = pPr.find(_w("pStyle", w_ns))
    return ps.get(_w("val", w_ns)) if ps is not None else None


def extract_paragraph_text(p_el, w_ns: str = W_NS) -> str:
    """Trích xuất văn bản đầy đủ của đoạn (kể cả ký tự \\n từ soft break để phát hiện lỗi giãn chữ)."""
    w_t = _w("t", w_ns)
    w_br = _w("br", w_ns)
    w_tab = _w("tab", w_ns)
    w_type = _w("type", w_ns)
    w_pPr = _w("pPr", w_ns)
    parts: List[str] = []

    def _walk(node) -> None:
        tag = node.tag
        if tag == w_pPr:
            return
        if tag == w_t:
            parts.append(node.text or "")
        elif tag == w_br:
            if (node.get(w_type) or "textWrapping") in ("textWrapping", ""):
                parts.append("\n")
        elif tag == w_tab:
            parts.append("\t")
        else:
            for ch in list(node):
                _walk(ch)

    for child in list(p_el):
        _walk(child)
    return "".join(parts)


def paragraph_has_drawing(p_el, w_ns: str = W_NS) -> bool:
    return (
        p_el.find(f".//{_w('drawing', w_ns)}") is not None
        or p_el.find(f".//{_w('pict', w_ns)}") is not None
    )


def paragraph_has_field(p_el, w_ns: str = W_NS) -> bool:
    return (
        p_el.find(f".//{_w('fldChar', w_ns)}") is not None
        or p_el.find(f".//{_w('fldSimple', w_ns)}") is not None
    )


def paragraph_field_instrs(p_el, w_ns: str = W_NS) -> List[str]:
    instrs: List[str] = []
    for instr in p_el.findall(f".//{_w('instrText', w_ns)}"):
        if instr.text:
            instrs.append(instr.text)
    for fld in p_el.findall(f".//{_w('fldSimple', w_ns)}"):
        raw = fld.get(_w("instr", w_ns))
        if raw:
            instrs.append(raw)
    return instrs


def paragraph_has_hyperlink(p_el, w_ns: str = W_NS) -> bool:
    return p_el.find(_w("hyperlink", w_ns)) is not None


def paragraph_has_numbering(p_el, w_ns: str = W_NS) -> bool:
    pPr = p_el.find(_w("pPr", w_ns))
    return pPr is not None and pPr.find(_w("numPr", w_ns)) is not None


def paragraph_has_frame(p_el, w_ns: str = W_NS) -> bool:
    pPr = p_el.find(_w("pPr", w_ns))
    return pPr is not None and pPr.find(_w("framePr", w_ns)) is not None


def paragraph_has_page_break_before(p_el, w_ns: str = W_NS) -> bool:
    pPr = p_el.find(_w("pPr", w_ns))
    if pPr is None:
        return False
    pbb = pPr.find(_w("pageBreakBefore", w_ns))
    if pbb is None:
        return False
    val = (pbb.get(_w("val", w_ns)) or "true").strip().lower()
    return val not in ("0", "false", "off")


def paragraph_is_list(p_el, style_reg: CanonicalStyleRegistry, w_ns: str = W_NS) -> bool:
    if paragraph_has_numbering(p_el, w_ns):
        return True
    return style_reg.is_list_style(get_p_style_id(p_el, w_ns))


def paragraph_direct_jc(p_el, w_ns: str = W_NS) -> Optional[str]:
    pPr = p_el.find(_w("pPr", w_ns))
    if pPr is None:
        return None
    jc = pPr.find(_w("jc", w_ns))
    return (jc.get(_w("val", w_ns)) or "").strip().lower() or None if jc is not None else None


def paragraph_effective_jc(p_el, style_reg: CanonicalStyleRegistry, w_ns: str = W_NS) -> Optional[str]:
    direct = paragraph_direct_jc(p_el, w_ns)
    if direct is not None:
        return direct
    return style_reg.style_effective_jc(get_p_style_id(p_el, w_ns))


def paragraph_left_indent_dxa(p_el, w_ns: str = W_NS) -> int:
    pPr = p_el.find(_w("pPr", w_ns))
    if pPr is None:
        return 0
    ind = pPr.find(_w("ind", w_ns))
    if ind is None:
        return 0
    raw = ind.get(_w("left", w_ns)) or ind.get(_w("start", w_ns))
    try:
        return int(raw) if raw is not None else 0
    except ValueError:
        return 0


def is_mono_run_el(r_el, w_ns: str = W_NS) -> bool:
    rPr = r_el.find(_w("rPr", w_ns))
    if rPr is None:
        return False
    rFonts = rPr.find(_w("rFonts", w_ns))
    if rFonts is None:
        return False
    for attr in ("ascii", "hAnsi"):
        val = (rFonts.get(_w(attr, w_ns)) or "").strip().lower()
        if val in MONOSPACE_FONTS:
            return True
    return False


def run_color_hex_el(r_el, w_ns: str = W_NS) -> Optional[str]:
    rPr = r_el.find(_w("rPr", w_ns))
    if rPr is None:
        return None
    col = rPr.find(_w("color", w_ns))
    return col.get(_w("val", w_ns)) if col is not None else None


def run_size_pt_el(r_el, w_ns: str = W_NS) -> Optional[float]:
    rPr = r_el.find(_w("rPr", w_ns))
    if rPr is None:
        return None
    sz = rPr.find(_w("sz", w_ns))
    if sz is not None and sz.get(_w("val", w_ns)):
        try:
            return half_pt_to_pt(float(sz.get(_w("val", w_ns))))
        except ValueError:
            return None
    return None


def paragraph_max_size_pt(p_el, style_reg: CanonicalStyleRegistry, w_ns: str = W_NS) -> Optional[float]:
    sizes: List[float] = []
    for r in p_el.findall(f".//{_w('r', w_ns)}"):
        pt = run_size_pt_el(r, w_ns)
        if pt is not None:
            sizes.append(pt)
    if sizes:
        return max(sizes)
    return style_reg.style_effective_size_pt(get_p_style_id(p_el, w_ns))


def paragraph_is_all_bold(p_el, style_reg: CanonicalStyleRegistry, w_ns: str = W_NS) -> bool:
    style_bold = style_reg.style_effective_bold(get_p_style_id(p_el, w_ns))
    has_text = False
    w_t = _w("t", w_ns)
    w_rPr = _w("rPr", w_ns)
    w_b = _w("b", w_ns)
    w_val = _w("val", w_ns)
    for r in p_el.findall(_w("r", w_ns)):
        txt = "".join(t.text or "" for t in r.findall(w_t))
        if not txt.strip():
            continue
        has_text = True
        rPr = r.find(w_rPr)
        b_el = rPr.find(w_b) if rPr is not None else None
        if b_el is None:
            if not style_bold:
                return False
        else:
            raw = (b_el.get(w_val) or "true").strip().lower()
            if raw in ("0", "false", "off"):
                return False
    return has_text


def paragraph_is_all_mono(p_el, w_ns: str = W_NS) -> bool:
    w_t = _w("t", w_ns)
    runs_with_text = [
        r for r in p_el.findall(_w("r", w_ns))
        if "".join(t.text or "" for t in r.findall(w_t)).strip()
    ]
    return bool(runs_with_text) and all(is_mono_run_el(r, w_ns) for r in runs_with_text)


def paragraph_page_break_flags(p_el, w_ns: str = W_NS) -> Tuple[bool, bool, bool]:
    """
    Phân tích ngắt trang cứng (<w:br w:type="page"/>) bên trong một <w:p>.
    Trả về (has_visible_content, starts_with_page_break, ends_with_page_break).
    """
    if p_el is None:
        return False, False, False

    w_br = _w("br", w_ns)
    w_type = _w("type", w_ns)
    w_t = _w("t", w_ns)
    w_drawing = _w("drawing", w_ns)
    w_pict = _w("pict", w_ns)
    w_fld_simple = _w("fldSimple", w_ns)
    w_fld_char = _w("fldChar", w_ns)
    w_fld_char_type = _w("fldCharType", w_ns)
    w_ppr = _w("pPr", w_ns)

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


# =============================================================================
# Text & Heading Classification
# =============================================================================


def is_caption_text(text: str) -> bool:
    clean = (text or "").strip()
    return bool(clean) and len(clean) <= 220 and bool(CAPTION_RE.match(clean))


def is_table_caption_text(text: str) -> bool:
    return (text or "").strip().lower().startswith(("bảng", "table"))


def is_cover_location_date(text: str) -> bool:
    clean = " ".join((text or "").strip().split())
    if not clean or len(clean) > 90 or ":" in clean or "\n" in (text or ""):
        return False
    return bool(COVER_LOCATION_DATE_RE.match(clean))


def is_non_indented_list_like(text: str) -> bool:
    clean = (text or "").strip()
    return bool(clean and NON_INDENTED_ITEM_RE.match(clean))


def is_frontmatter_heading_text(text: str) -> bool:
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
    canonical_style: str = "",
) -> bool:
    """Nhận diện tiêu đề mục lớn không đánh số (Mục lục, Danh mục, Lời cảm ơn, Tài liệu tham khảo, Phụ lục...)."""
    clean = " ".join((text or "").strip().split())
    if not clean or len(clean) > 120 or "\n" in (text or ""):
        return False
    if clean.endswith((":", ";", ",")):
        return False
    if not (is_frontmatter_heading_text(clean) or _MAJOR_STANDALONE_H1_RE.match(clean)):
        return False
    sname = (canonical_style or "").strip().lower()
    has_cue = (
        is_all_bold
        or clean.isupper()
        or is_centered
        or (max_pt is not None and max_pt >= 14.0)
        or sname.startswith(("heading", "tiêu đề", "toc heading"))
    )
    return bool(has_cue)


def detect_heading_level(
    p_el,
    style_reg: CanonicalStyleRegistry,
    *,
    detect_headings: bool = True,
    w_ns: str = W_NS,
) -> Optional[int]:
    """
    Nhận diện cấp Heading 1–4 từ style gốc (kể cả Word tiếng Việt) hoặc mẫu tiêu đề in đậm.
    Tuyệt đối bảo vệ Title/Subtitle, danh sách, ảnh, field và các đoạn văn xuôi/chú thích.
    """
    sid = get_p_style_id(p_el, w_ns)
    if style_reg.is_title_or_subtitle(sid) or style_reg.is_toc_or_tof_style(sid):
        return None
    style_lvl = style_reg.heading_level_for_style(sid)
    if style_lvl in (1, 2, 3, 4):
        return style_lvl
    if not detect_headings:
        return None

    text = extract_paragraph_text(p_el, w_ns).strip()
    if not text or len(text) > 140 or "\n" in text:
        return None
    if paragraph_has_drawing(p_el, w_ns) or paragraph_has_field(p_el, w_ns) or paragraph_is_list(p_el, style_reg, w_ns):
        return None
    if EXCLUDE_HEADING_RE.match(text):
        return None
    if text.endswith((":", ";", ",")):
        return None
    if text[0] in ("•", "-", "*", "–", "—", "+", "["):
        return None

    is_bold = paragraph_is_all_bold(p_el, style_reg, w_ns)
    if not is_bold:
        return None

    if H4_TEXT_RE.match(text):
        return 4
    if H3_TEXT_RE.match(text):
        return 3
    if H2_TEXT_RE.match(text):
        return 2
    if H1_CHAPTER_RE.match(text):
        return 1
    if H1_ROMAN_RE.match(text):
        return 1
    if H1_NUM_RE.match(text):
        if not text.isupper() and (len(text) > 75 or (text.endswith(".") and len(text) > 45)):
            return None
        return 1
    if H1_ALPHA_RE.match(text):
        first_ch = text[0]
        if first_ch not in _ROMAN_SINGLE_LETTERS and len(text) <= 90 and not text.endswith("."):
            return 1
    return None


# =============================================================================
# Cover Margins & Table Analysis (XML-Agnostic)
# =============================================================================


def extract_pg_border_info_el(sectPr, w_ns: str = W_NS) -> Tuple[str, Dict[str, Optional[float]]]:
    """Đọc offsetFrom và khoảng đệm (pt) từng cạnh của <w:pgBorders>."""
    pg_borders = sectPr.find(_w("pgBorders", w_ns))
    if pg_borders is None:
        return ("text", {})
    offset_from = (pg_borders.get(_w("offsetFrom", w_ns)) or "text").strip().lower()
    spaces: Dict[str, Optional[float]] = {}
    for side in ("top", "bottom", "left", "right"):
        side_el = pg_borders.find(_w(side, w_ns))
        if side_el is not None and (side_el.get(_w("val", w_ns)) or "").lower() not in ("", "none", "nil"):
            sp_raw = side_el.get(_w("space", w_ns))
            try:
                spaces[side] = float(sp_raw) if sp_raw is not None else 0.0
            except ValueError:
                spaces[side] = 0.0
    return (offset_from, spaces)


def compute_cover_section_margins_cm(
    spec: ReportSpec,
    offset_from: str,
    border_spaces_pt: Dict[str, Optional[float]],
) -> Tuple[float, float, float, float]:
    """Tính lề (Top, Bottom, Left, Right) cân đối cho section trang bìa có khung viền."""
    top_cm = spec.margin_top_cm
    bottom_cm = spec.margin_bottom_cm
    left_cm = spec.margin_left_cm
    right_cm = spec.margin_right_cm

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


def section_is_landscape_el(sectPr, w_ns: str = W_NS) -> bool:
    pgSz = sectPr.find(_w("pgSz", w_ns))
    if pgSz is None:
        return False
    if (pgSz.get(_w("orient", w_ns)) or "").strip().lower() == "landscape":
        return True
    try:
        w = int(pgSz.get(_w("w", w_ns)) or "0")
        h = int(pgSz.get(_w("h", w_ns)) or "0")
        return w > h and h > 0
    except ValueError:
        return False


def get_sect_pg_num_type_el(sectPr, w_ns: str = W_NS) -> Tuple[Optional[str], Optional[int]]:
    pg_nt = sectPr.find(_w("pgNumType", w_ns))
    if pg_nt is None:
        return None, None
    fmt = pg_nt.get(_w("fmt", w_ns))
    raw_start = pg_nt.get(_w("start", w_ns))
    start_val: Optional[int] = None
    if raw_start is not None:
        try:
            start_val = int(raw_start)
        except ValueError:
            start_val = None
    return fmt, start_val


def get_body_sections_and_maps(body_el, w_ns: str = W_NS):
    """
    Quét <w:body> trả về:
    - sections: List[sectPr] theo đúng thứ tự section
    - p_sec_map: Dict[p_el, sec_idx]
    - tbl_sec_map: Dict[tbl_el, sec_idx]
    """
    sections = []
    p_sec_map: Dict[object, int] = {}
    tbl_sec_map: Dict[object, int] = {}
    w_p = _w("p", w_ns)
    w_tbl = _w("tbl", w_ns)
    w_pPr = _w("pPr", w_ns)
    w_sectPr = _w("sectPr", w_ns)
    cur_sec = 0

    for child in list(body_el):
        if child.tag == w_p:
            p_sec_map[child] = cur_sec
            pPr = child.find(w_pPr)
            sp = pPr.find(w_sectPr) if pPr is not None else None
            if sp is not None:
                sections.append(sp)
                cur_sec += 1
        elif child.tag == w_tbl:
            tbl_sec_map[child] = cur_sec
        elif child.tag == w_sectPr:
            sections.append(child)

    return sections, p_sec_map, tbl_sec_map


def is_single_box_table_el(tbl_el, w_ns: str = W_NS) -> bool:
    rows = tbl_el.findall(_w("tr", w_ns))
    if len(rows) != 1:
        return False
    return len(rows[0].findall(_w("tc", w_ns))) == 1


def is_borderless_layout_table_el(tbl_el, style_reg: CanonicalStyleRegistry, w_ns: str = W_NS) -> bool:
    """Nhận diện bảng dàn trang không viền (Quốc hiệu, thông tin bìa, chữ ký 2 cột)."""
    tblPr = tbl_el.find(_w("tblPr", w_ns))
    tblBorders = tblPr.find(_w("tblBorders", w_ns)) if tblPr is not None else None
    if tblBorders is not None:
        vals = [c.get(_w("val", w_ns)) for c in list(tblBorders)]
        if vals and all(v in ("none", "nil") for v in vals):
            return True
        if any(v not in (None, "none", "nil") for v in vals):
            return False

    style_has_borders = False
    if tblPr is not None:
        ts = tblPr.find(_w("tblStyle", w_ns))
        if ts is not None:
            style_has_borders = style_reg.table_style_has_borders(ts.get(_w("val", w_ns)))

    rows = tbl_el.findall(_w("tr", w_ns))
    has_cell_border = False
    explicit_none = False
    max_cols = 0
    for tr in rows:
        tcs = tr.findall(_w("tc", w_ns))
        max_cols = max(max_cols, len(tcs))
        for tc in tcs:
            tcPr = tc.find(_w("tcPr", w_ns))
            tcB = tcPr.find(_w("tcBorders", w_ns)) if tcPr is not None else None
            if tcB is not None:
                side_vals = {
                    c.tag.split("}")[-1]: (c.get(_w("val", w_ns)) or "").strip().lower()
                    for c in list(tcB)
                }
                if any(v not in ("", "none", "nil") for v in side_vals.values()):
                    has_cell_border = True
                elif side_vals:
                    all_four_none = all(
                        side_vals.get(s) in ("none", "nil")
                        for s in ("top", "bottom", "left", "right")
                    )
                    if all_four_none or not style_has_borders:
                        explicit_none = True

    if explicit_none and not has_cell_border:
        return True
    if not style_has_borders and not has_cell_border and len(rows) <= 2 and max_cols <= 2:
        return True
    return False


def extract_existing_col_widths_cm_el(tbl_el, w_ns: str = W_NS) -> Optional[List[float]]:
    tblGrid = tbl_el.find(_w("tblGrid", w_ns))
    if tblGrid is None:
        return None
    gridCols = tblGrid.findall(_w("gridCol", w_ns))
    if not gridCols:
        return None
    widths: List[float] = []
    for gc in gridCols:
        raw = gc.get(_w("w", w_ns))
        if not raw:
            return None
        try:
            widths.append(dxa_to_cm(float(raw)))
        except ValueError:
            return None
    if not widths or any(w <= 0 for w in widths):
        return None
    return widths


def table_num_grid_cols(tbl_el, w_ns: str = W_NS) -> int:
    tblGrid = tbl_el.find(_w("tblGrid", w_ns))
    if tblGrid is not None:
        cols = tblGrid.findall(_w("gridCol", w_ns))
        if cols:
            return len(cols)
    max_cols = 1
    for tr in tbl_el.findall(_w("tr", w_ns)):
        cnt = 0
        for tc in tr.findall(_w("tc", w_ns)):
            tcPr = tc.find(_w("tcPr", w_ns))
            gs = tcPr.find(_w("gridSpan", w_ns)) if tcPr is not None else None
            try:
                cnt += max(1, int(gs.get(_w("val", w_ns)) or "1")) if gs is not None else 1
            except ValueError:
                cnt += 1
        max_cols = max(max_cols, cnt)
    return max_cols


def compute_smart_col_widths_el(tbl_el, total_width_cm: float, w_ns: str = W_NS) -> List[float]:
    """Ước lượng độ rộng cột thông minh theo nội dung (dùng chung 100% cho 2 backend)."""
    rows = tbl_el.findall(_w("tr", w_ns))
    num_cols = table_num_grid_cols(tbl_el, w_ns)
    if num_cols <= 0:
        return []
    max_lens = [4.0] * num_cols
    w_t = _w("t", w_ns)

    for r_idx, tr in enumerate(rows):
        tcs = tr.findall(_w("tc", w_ns))
        if len(tcs) != num_cols:
            continue
        for c_idx, tc in enumerate(tcs):
            p_texts = [
                "".join(t.text or "" for t in p.findall(f".//{w_t}")).strip()
                for p in tc.findall(_w("p", w_ns))
            ]
            full = "\n".join(p_texts).strip()
            text_len = max((len(ln.strip()) for ln in full.splitlines()), default=0)
            if r_idx == 0 and full.upper() in ("STT", "#"):
                max_lens[c_idx] = min(max_lens[c_idx], 4.0)
            else:
                weight = min(max(text_len, 4), 48)
                if weight > max_lens[c_idx]:
                    max_lens[c_idx] = float(weight)

    if rows:
        tcs0 = rows[0].findall(_w("tc", w_ns))
        if len(tcs0) == num_cols:
            first_hdr = "".join(t.text or "" for t in tcs0[0].findall(f".//{w_t}")).strip().upper()
            if first_hdr in ("STT", "#"):
                max_lens[0] = 3.2

    total_weight = sum(max_lens) or float(num_cols)
    min_col = min(1.4, total_width_cm / (num_cols * 1.5))
    raw_widths = [max(min_col, total_width_cm * (w / total_weight)) for w in max_lens]
    scale = total_width_cm / sum(raw_widths)
    widths = [round(w * scale, 2) for w in raw_widths]
    diff = round(total_width_cm - sum(widths), 2)
    if diff != 0 and widths:
        max_idx = max(range(len(widths)), key=lambda i: widths[i])
        widths[max_idx] = round(widths[max_idx] + diff, 2)
    return widths


def resolve_data_table_col_widths(tbl_el, sec_printable_cm: float, w_ns: str = W_NS) -> List[float]:
    """Quyết định độ rộng cuối cùng của bảng dữ liệu vừa khít vùng in của section."""
    orig_widths = extract_existing_col_widths_cm_el(tbl_el, w_ns)
    num_cols = table_num_grid_cols(tbl_el, w_ns)
    if orig_widths and len(orig_widths) == num_cols:
        if max(orig_widths) - min(orig_widths) < 0.15 and num_cols >= 2:
            widths = compute_smart_col_widths_el(tbl_el, sec_printable_cm, w_ns)
        else:
            scale = sec_printable_cm / sum(orig_widths)
            widths = [round(w * scale, 2) for w in orig_widths]
            diff = round(sec_printable_cm - sum(widths), 2)
            if diff != 0 and widths:
                max_idx = max(range(len(widths)), key=lambda i: widths[i])
                widths[max_idx] = round(widths[max_idx] + diff, 2)
        return widths
    return compute_smart_col_widths_el(tbl_el, sec_printable_cm, w_ns)


def is_short_index_cell(c_idx: int, cell_text: str) -> bool:
    clean = (cell_text or "").strip()
    return c_idx == 0 and len(clean) <= 6 and (clean.isdigit() or clean.upper() in ("STT", "#"))


def is_numeric_cell(c_idx: int, cell_text: str, is_header: bool) -> bool:
    clean = (cell_text or "").strip()
    if is_header or not clean or is_short_index_cell(c_idx, clean):
        return False
    return bool(_NUMERIC_CELL_RE.match(clean))


# =============================================================================
# Safe Auto Section-Split Planner (Cover / Frontmatter / Main Content)
# =============================================================================


@dataclass(frozen=True)
class SectionSplitPoint:
    """Điểm chèn Section Break (nextPage) ngay trước một phần tử con của <w:body>."""

    body_child_index: int  # Chỉ số phần tử trong list(body) bắt đầu section mới
    kind: str              # "after_cover" | "after_frontmatter"
    source_section: int    # Chỉ số section gốc chứa phần tử này


def _element_text(el, w_ns: str = W_NS) -> str:
    if el.tag == _w("p", w_ns):
        return extract_paragraph_text(el, w_ns).strip()
    if el.tag in (_w("tbl", w_ns), _w("sdt", w_ns)):
        return " ".join(t.text or "" for t in el.findall(f".//{_w('t', w_ns)}")).strip()
    return ""


def _element_is_nonempty(el, w_ns: str = W_NS) -> bool:
    if el.tag == _w("p", w_ns):
        return bool(
            extract_paragraph_text(el, w_ns).strip()
            or paragraph_has_drawing(el, w_ns)
            or paragraph_has_field(el, w_ns)
        )
    if el.tag in (_w("tbl", w_ns), _w("sdt", w_ns)):
        return bool(
            _element_text(el, w_ns)
            or el.find(f".//{_w('drawing', w_ns)}") is not None
            or el.find(f".//{_w('pict', w_ns)}") is not None
            or el.find(f".//{_w('fldChar', w_ns)}") is not None
            or el.find(f".//{_w('fldSimple', w_ns)}") is not None
        )
    return False


def _iter_block_paragraphs(el, w_ns: str = W_NS):
    """Duyệt các đoạn văn trong block cấp body (hỗ trợ cả <w:p> và <w:sdt>/<w:sdtContent>)."""
    w_p = _w("p", w_ns)
    w_sdt = _w("sdt", w_ns)
    if el.tag == w_p:
        yield el
        return
    if el.tag == w_sdt:
        content = el.find(_w("sdtContent", w_ns))
        if content is None:
            return
        for ch in list(content):
            if ch.tag == w_p:
                yield ch
            elif ch.tag == w_sdt:
                yield from _iter_block_paragraphs(ch, w_ns)


def _sdt_is_toc_gallery(el, w_ns: str = W_NS) -> bool:
    if el.tag != _w("sdt", w_ns):
        return False
    sdtPr = el.find(_w("sdtPr", w_ns))
    if sdtPr is None:
        return False
    for gal in sdtPr.findall(f".//{_w('docPartGallery', w_ns)}"):
        val = (gal.get(_w("val", w_ns)) or "").strip().lower()
        if "table of contents" in val or "table of figures" in val or "mục lục" in val:
            return True
    return False


def _block_is_frontmatter_start(el, style_reg: CanonicalStyleRegistry, w_ns: str = W_NS) -> bool:
    if el.tag == _w("p", w_ns):
        return _element_is_frontmatter_start(el, style_reg, w_ns)
    if el.tag == _w("sdt", w_ns):
        if _sdt_is_toc_gallery(el, w_ns):
            return True
        for p_el in _iter_block_paragraphs(el, w_ns):
            if _element_is_frontmatter_start(p_el, style_reg, w_ns):
                return True
            if style_reg.is_toc_or_tof_style(get_p_style_id(p_el, w_ns)):
                return True
    return False


def _block_is_main_content_start(
    el,
    style_reg: CanonicalStyleRegistry,
    detect_headings: bool,
    w_ns: str = W_NS,
) -> bool:
    if el.tag == _w("p", w_ns):
        return _element_is_main_content_start(el, style_reg, detect_headings, w_ns)
    if el.tag == _w("sdt", w_ns):
        if _block_is_frontmatter_start(el, style_reg, w_ns):
            return False
        for p_el in _iter_block_paragraphs(el, w_ns):
            if _element_is_main_content_start(p_el, style_reg, detect_headings, w_ns):
                return True
    return False


def _element_is_frontmatter_start(p_el, style_reg: CanonicalStyleRegistry, w_ns: str = W_NS) -> bool:
    if p_el.tag != _w("p", w_ns):
        return False
    if paragraph_has_field(p_el, w_ns):
        if any("TOC" in ins.upper() for ins in paragraph_field_instrs(p_el, w_ns)):
            return True
    txt = extract_paragraph_text(p_el, w_ns).strip()
    if not txt:
        return False
    if is_frontmatter_heading_text(txt):
        cname = style_reg.canonical_name_for_id(get_p_style_id(p_el, w_ns))
        jc = paragraph_effective_jc(p_el, style_reg, w_ns)
        max_pt = paragraph_max_size_pt(p_el, style_reg, w_ns)
        return is_major_unnumbered_heading(
            txt,
            is_all_bold=paragraph_is_all_bold(p_el, style_reg, w_ns),
            is_centered=(jc == "center"),
            max_pt=max_pt,
            canonical_style=cname,
        )
    return False


def _element_is_main_content_start(
    p_el,
    style_reg: CanonicalStyleRegistry,
    detect_headings: bool,
    w_ns: str = W_NS,
) -> bool:
    if p_el.tag != _w("p", w_ns):
        return False
    txt = extract_paragraph_text(p_el, w_ns).strip()
    if not txt:
        return False
    if is_frontmatter_heading_text(txt):
        return False
    lvl = detect_heading_level(p_el, style_reg, detect_headings=detect_headings, w_ns=w_ns)
    if lvl == 1:
        return True
    cname = style_reg.canonical_name_for_id(get_p_style_id(p_el, w_ns))
    if style_reg.is_title_or_subtitle(get_p_style_id(p_el, w_ns)):
        return False
    if _MAJOR_STANDALONE_H1_RE.match(txt):
        jc = paragraph_effective_jc(p_el, style_reg, w_ns)
        max_pt = paragraph_max_size_pt(p_el, style_reg, w_ns)
        return is_major_unnumbered_heading(
            txt,
            is_all_bold=paragraph_is_all_bold(p_el, style_reg, w_ns),
            is_centered=(jc == "center"),
            max_pt=max_pt,
            canonical_style=cname,
        )
    return False


def _prefix_looks_like_cover(
    prefix_els: Sequence[object],
    has_pg_borders: bool,
    style_reg: CanonicalStyleRegistry,
    w_ns: str = W_NS,
) -> bool:
    """Kiểm tra khối mở đầu trước ranh giới đầu tiên có đủ tín hiệu của Trang bìa hay không."""
    non_empty = [el for el in prefix_els if _element_is_nonempty(el, w_ns)]
    if not non_empty or len(non_empty) > 30:
        return False

    saw_signal = bool(has_pg_borders)
    saw_long_prose = False
    w_p = _w("p", w_ns)
    w_tbl = _w("tbl", w_ns)

    for el in non_empty:
        txt = _element_text(el, w_ns)
        if el.tag == w_p:
            sid = get_p_style_id(el, w_ns)
            if style_reg.is_title_or_subtitle(sid):
                saw_signal = True
            jc = paragraph_effective_jc(el, style_reg, w_ns)
            max_pt = paragraph_max_size_pt(el, style_reg, w_ns)
            if is_cover_location_date(txt):
                saw_signal = True
            elif COVER_SIGNAL_TEXT_RE.search(txt) and len(txt) <= 180:
                saw_signal = True
            elif jc == "center" and (
                (max_pt is not None and max_pt >= 15.0)
                or (txt.isupper() and paragraph_is_all_bold(el, style_reg, w_ns) and len(txt) >= 8)
            ):
                saw_signal = True
            if len(txt) > 280 and jc != "center":
                saw_long_prose = True
        elif el.tag == w_tbl:
            if is_borderless_layout_table_el(el, style_reg, w_ns) and COVER_SIGNAL_TEXT_RE.search(txt):
                saw_signal = True

    return saw_signal and not saw_long_prose


def detect_cover_section(
    body_el,
    sections_els: Sequence[object],
    p_sec_map: Dict[object, int],
    tbl_sec_map: Dict[object, int],
    style_reg: CanonicalStyleRegistry,
    *,
    detect_headings: bool = True,
    w_ns: str = W_NS,
) -> bool:
    """
    Nhận diện Section 0 có thực sự là trang bìa trong tài liệu nhiều section hay không.
    Yêu cầu tín hiệu bìa thực tế (viền trang bìa, style Title/Subtitle hoặc tín hiệu nội dung
    bìa cụ thể) và loại trừ section chứa tiền nội dung hoặc Heading nội dung.
    """
    if len(sections_els) <= 1:
        return False

    sec0_el = sections_els[0]
    has_pg_bdr0 = sec0_el.find(_w("pgBorders", w_ns)) is not None

    sec0_children = [
        ch for ch in list(body_el)
        if p_sec_map.get(ch) == 0 or tbl_sec_map.get(ch) == 0
    ]
    w_p = _w("p", w_ns)
    sec0_non_empty_ps = [
        el for el in sec0_children
        if el.tag == w_p
        and (extract_paragraph_text(el, w_ns).strip() or paragraph_has_field(el, w_ns))
    ]
    sec0_has_title = any(
        style_reg.is_title_or_subtitle(get_p_style_id(p, w_ns))
        for p in sec0_non_empty_ps
    )
    sec0_has_content_heading = any(
        (not style_reg.is_title_or_subtitle(get_p_style_id(p, w_ns)))
        and (not is_frontmatter_heading_text(extract_paragraph_text(p, w_ns)))
        and detect_heading_level(p, style_reg, detect_headings=detect_headings, w_ns=w_ns) is not None
        for p in sec0_non_empty_ps
    )
    if sec0_has_content_heading:
        return False

    sec0_looks_fm = any(
        (paragraph_has_field(p, w_ns) and any("TOC" in ins.upper() for ins in paragraph_field_instrs(p, w_ns)))
        or style_reg.is_toc_or_tof_style(get_p_style_id(p, w_ns))
        or is_frontmatter_heading_text(extract_paragraph_text(p, w_ns))
        for p in sec0_non_empty_ps
    )
    if sec0_looks_fm:
        return False

    if has_pg_bdr0 or sec0_has_title:
        return True

    if not sec0_non_empty_ps or len(sec0_non_empty_ps) > 25:
        return False

    return _prefix_looks_like_cover(sec0_children, has_pg_bdr0, style_reg, w_ns)


def plan_auto_section_splits(
    body_el,
    style_reg: CanonicalStyleRegistry,
    *,
    detect_headings: bool = True,
    w_ns: str = W_NS,
) -> List[SectionSplitPoint]:
    """
    Lập kế hoạch chèn Section Break (nextPage) thông minh & idempotent cho các tài liệu
    gộp chung Bìa / Tiền nội dung / Nội dung chính trong cùng một section.
    - Không chạm tới section đã tách sẵn hoặc section khổ Ngang.
    - Không thay đổi bất kỳ ký tự văn bản nào.
    """
    children = list(body_el)
    sections, p_sec_map, tbl_sec_map = get_body_sections_and_maps(body_el, w_ns)
    if not sections:
        return []

    w_p = _w("p", w_ns)
    w_tbl = _w("tbl", w_ns)
    w_sdt = _w("sdt", w_ns)
    w_pPr = _w("pPr", w_ns)
    w_sectPr = _w("sectPr", w_ns)

    # Nhóm chỉ số phần tử body theo từng section (gồm cả <w:sdt> như TOC Content Control)
    sec_child_indices: List[List[int]] = [[] for _ in sections]
    cur_sec = 0
    for idx, ch in enumerate(children):
        if ch.tag == w_p:
            if cur_sec < len(sections):
                sec_child_indices[cur_sec].append(idx)
            pPr = ch.find(w_pPr)
            if pPr is not None and pPr.find(w_sectPr) is not None:
                cur_sec += 1
        elif ch.tag in (w_tbl, w_sdt):
            if cur_sec < len(sections):
                sec_child_indices[cur_sec].append(idx)

    splits: List[SectionSplitPoint] = []
    # Chỉ xét tách trong tối đa 2 section đầu (nơi có thể chứa Bìa hoặc Tiền nội dung gộp chung)
    for sec_idx in range(min(2, len(sections))):
        sectPr = sections[sec_idx]
        if section_is_landscape_el(sectPr, w_ns):
            continue
        idxs = sec_child_indices[sec_idx]
        if not idxs:
            continue

        has_pg_bdr = sectPr.find(_w("pgBorders", w_ns)) is not None

        # Tìm vị trí bắt đầu tiền nội dung & nội dung chính đầu tiên trong section này
        first_fm_pos: Optional[int] = None
        first_main_pos: Optional[int] = None
        for pos, body_idx in enumerate(idxs):
            el = children[body_idx]
            if el.tag not in (w_p, w_sdt):
                continue
            if first_fm_pos is None and _block_is_frontmatter_start(el, style_reg, w_ns):
                first_fm_pos = pos
            if first_main_pos is None and _block_is_main_content_start(el, style_reg, detect_headings, w_ns):
                first_main_pos = pos

        # 1. Tách Trang bìa -> (Tiền nội dung hoặc Nội dung chính) nếu đang ở Section 0
        cover_split_pos: Optional[int] = None
        if sec_idx == 0:
            candidate_pos: Optional[int] = None
            if first_fm_pos is not None and first_main_pos is not None:
                candidate_pos = min(first_fm_pos, first_main_pos)
            elif first_fm_pos is not None:
                candidate_pos = first_fm_pos
            elif first_main_pos is not None:
                candidate_pos = first_main_pos

            if candidate_pos is not None and candidate_pos > 0:
                prefix_els = [children[idxs[k]] for k in range(candidate_pos)]
                if _prefix_looks_like_cover(prefix_els, has_pg_bdr, style_reg, w_ns):
                    cover_split_pos = candidate_pos
                    splits.append(
                        SectionSplitPoint(
                            body_child_index=idxs[candidate_pos],
                            kind="after_cover",
                            source_section=sec_idx,
                        )
                    )

        # 2. Tách Tiền nội dung -> Nội dung chính nếu cả hai cùng nằm trong section này
        search_from = cover_split_pos if cover_split_pos is not None else 0
        fm_in_tail = None
        main_after_fm = None
        for pos in range(search_from, len(idxs)):
            el = children[idxs[pos]]
            if el.tag not in (w_p, w_sdt):
                continue
            if fm_in_tail is None and _block_is_frontmatter_start(el, style_reg, w_ns):
                fm_in_tail = pos
            elif fm_in_tail is not None and main_after_fm is None:
                if _block_is_main_content_start(el, style_reg, detect_headings, w_ns):
                    main_after_fm = pos
                    break

        if fm_in_tail is not None and main_after_fm is not None and main_after_fm > fm_in_tail:
            splits.append(
                SectionSplitPoint(
                    body_child_index=idxs[main_after_fm],
                    kind="after_frontmatter",
                    source_section=sec_idx,
                )
            )

    splits.sort(key=lambda sp: sp.body_child_index)
    return splits


# =============================================================================
# Header / Footer & Page-Number Analysis and Planning
# =============================================================================


def is_page_number_only_part(
    non_field_text: str,
    field_names: Sequence[str],
    has_non_text_media: bool = False,
) -> bool:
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
    if not has_content:
        return "empty"
    if is_page_number_only_part(non_field_text, field_names, has_non_text_media=has_non_text_media):
        return "page_number_only"
    return "custom"


def inspect_hf_element_stats(root_el, w_ns: str = W_NS) -> Tuple[str, bool, str]:
    """Phân tích trực tiếp XML <w:hdr>/<w:ftr> (dùng chung cho lxml và ElementTree)."""
    if root_el is None:
        return "empty", False, ""

    w_p = _w("p", w_ns)
    w_tbl = _w("tbl", w_ns)
    w_drawing = _w("drawing", w_ns)
    w_pict = _w("pict", w_ns)
    w_hyperlink = _w("hyperlink", w_ns)
    w_fld_simple = _w("fldSimple", w_ns)
    w_fld_char = _w("fldChar", w_ns)
    w_fld_char_type = _w("fldCharType", w_ns)
    w_instr = _w("instr", w_ns)
    w_instr_text = _w("instrText", w_ns)
    w_t = _w("t", w_ns)
    w_tab = _w("tab", w_ns)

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


def detect_content_start_section(
    section_h1s: Sequence[Sequence[str]],
    section_has_toc: Sequence[bool],
    existing_pg_starts: Sequence[Optional[int]],
    cover_section_active: bool,
) -> int:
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
class SectionSnapshot:
    """Ảnh chụp trạng thái ban đầu của một section phục vụ lập kế hoạch Header/Footer."""

    diff_first: bool = False
    has_pg_borders: bool = False
    hdr_state: str = "empty"
    ftr_state: str = "empty"
    fp_hdr_state: str = "empty"
    fp_ftr_state: str = "empty"
    even_hdr_state: str = "empty"
    even_ftr_state: str = "empty"
    pg_fmt: Optional[str] = None
    pg_start: Optional[int] = None
    h1_texts: Tuple[str, ...] = ()
    has_toc: bool = False


def _merge_hf_states(primary: str, secondary: str) -> str:
    if "custom" in (primary, secondary):
        return "custom"
    if "page_number_only" in (primary, secondary):
        return "page_number_only"
    return "empty"


@dataclass(frozen=True)
class SectionPagePlan:
    """Kế hoạch thống nhất xử lý Header, Footer và đánh số trang cho một section."""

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
    snapshots: Sequence[SectionSnapshot],
    spec: ReportSpec,
    *,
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
    even_and_odd_headers: bool = False,
) -> Tuple[List[SectionPagePlan], List[str]]:
    """Tính kế hoạch đồng nhất tuyệt đối giữa python-docx và stdlib cho Header/Footer & số trang."""
    num_sections = len(snapshots)
    if num_sections <= 0:
        return [], []

    warnings: List[str] = []
    eff_mode = (header_mode or "auto").strip().lower()
    if eff_mode == "keep":
        if spec.page_number_explicit or force_page_numbers:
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

    pn_pos = spec.page_number_pos
    pn_zone = "header" if pn_pos.startswith("header-") else ("footer" if pn_pos.startswith("footer-") else "none")
    pn_slot = pn_pos.split("-", 1)[1] if "-" in pn_pos else None

    if pn_zone == "header" and no_header:
        if spec.page_number_explicit:
            warnings.append("Đã truyền --no-header nên không thể chèn số trang lên Header.")
        pn_zone = "none"
        pn_slot = None
    elif pn_zone == "footer" and no_footer:
        if spec.page_number_explicit:
            warnings.append("Đã truyền --no-footer nên không thể chèn số trang xuống Footer.")
        pn_zone = "none"
        pn_slot = None

    explicit_hdr_flag = (header_left is not None) or (header_right is not None)
    explicit_ftr_flag = footer_left is not None
    pn_explicit = spec.page_number_explicit or force_page_numbers

    orig_pg_starts = [s.pg_start for s in snapshots]
    orig_pg_fmts = [s.pg_fmt for s in snapshots]
    section_h1s = [s.h1_texts for s in snapshots]
    section_has_toc = [s.has_toc for s in snapshots]

    arabic_start_idx: Optional[int] = None
    explicit_restart = False
    if spec.page_start_section is not None:
        if spec.page_start_section >= num_sections:
            raise ValueError(
                f"--page-start-section {spec.page_start_section} vượt quá số section hiện có (0..{num_sections - 1})."
            )
        arabic_start_idx = spec.page_start_section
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
        if arabic_start_idx is None and (spec.frontmatter_roman or has_frontmatter_signal):
            arabic_start_idx = detect_content_start_section(
                section_h1s,
                section_has_toc,
                orig_pg_starts,
                cover_section_active=cover_section_active,
            )
            explicit_restart = True

    sec0 = snapshots[0]
    sec0_is_real_cover = (num_sections > 1) and (
        cover_section_active
        or (sec0_has_title_style and not sec0_has_h1)
    )
    sec0_hdr_eff = _merge_hf_states(sec0.hdr_state, sec0.even_hdr_state) if even_and_odd_headers else sec0.hdr_state
    sec0_ftr_eff = _merge_hf_states(sec0.ftr_state, sec0.even_ftr_state) if even_and_odd_headers else sec0.ftr_state
    legacy_skip_sec0 = (
        (not pn_explicit)
        and num_sections > 1
        and not sec0_has_h1
        and (sec0.has_pg_borders or (sec0_hdr_eff == "empty" and sec0_ftr_eff == "empty"))
    )

    roles: List[str] = []
    for idx in range(num_sections):
        if arabic_start_idx is not None and idx < arabic_start_idx:
            if idx == 0 and sec0_is_real_cover:
                roles.append("skip")
            elif spec.frontmatter_roman:
                roles.append("roman")
            else:
                roles.append("skip")
        elif (
            arabic_start_idx is None
            and idx == 0
            and (sec0_is_real_cover or legacy_skip_sec0)
            and (skip_first_page_hf != "never" or sec0_is_real_cover)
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
    for idx, snap in enumerate(snapshots):
        role = roles[idx]

        if skip_first_page_hf == "always":
            diff_first = idx == 0
        elif skip_first_page_hf == "never":
            diff_first = False
        else:
            if idx == 0:
                if num_sections > 1:
                    diff_first = bool(snap.diff_first or sec0_is_real_cover or spec.page_number_style == "nd30")
                else:
                    diff_first = bool(snap.diff_first or spec.page_number_style == "nd30" or single_section_has_cover)
            else:
                diff_first = bool(snap.diff_first)

        clear_fp_hdr = diff_first and (
            no_header or snap.fp_hdr_state in ("empty", "page_number_only") or force_page_numbers
        )
        clear_fp_ftr = diff_first and (
            no_footer or snap.fp_ftr_state in ("empty", "page_number_only") or force_page_numbers
        )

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
                    pg_num_start = snap.pg_start if snap.pg_start is not None else 1
                elif snap.pg_fmt and snap.pg_fmt != "decimal":
                    pg_num_fmt = "decimal"
                    pg_num_start = snap.pg_start
            elif arabic_start_idx is not None and idx > arabic_start_idx:
                if snap.pg_fmt and snap.pg_fmt != "decimal":
                    pg_num_fmt = "decimal"
                    pg_num_start = snap.pg_start
            elif pn_explicit and snap.pg_fmt and snap.pg_fmt != "decimal":
                pg_num_fmt = "decimal"
                pg_num_start = snap.pg_start

        header_action = "keep"
        footer_action = "keep"
        header_pn_slot: Optional[str] = None
        footer_pn_slot: Optional[str] = None
        use_sec_pages = False
        show_total = True

        eff_hdr_state = _merge_hf_states(snap.hdr_state, snap.even_hdr_state) if even_and_odd_headers else snap.hdr_state
        eff_ftr_state = _merge_hf_states(snap.ftr_state, snap.even_ftr_state) if even_and_odd_headers else snap.ftr_state

        if role == "skip":
            if (
                no_header
                or (eff_hdr_state == "empty" and snap.fp_hdr_state == "empty")
                or (pn_explicit and eff_hdr_state == "page_number_only")
            ):
                header_action = "clear"
            if (
                no_footer
                or (eff_ftr_state == "empty" and snap.fp_ftr_state == "empty")
                or (pn_explicit and eff_ftr_state == "page_number_only")
            ):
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
            if eff_hdr_state in ("empty", "page_number_only") or force_page_numbers:
                header_action = "write"
                header_pn_slot = pn_slot
            else:
                header_action = "keep"
                if not warned_custom_hdr:
                    warnings.append(
                        f"Section {idx} đã có Header tùy chỉnh nên không ghi đè số trang (dùng --force-page-numbers để thay thế)."
                    )
                    warned_custom_hdr = True
        elif pn_explicit and eff_hdr_state == "page_number_only":
            header_action = "clear"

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
            if eff_ftr_state == "empty":
                footer_action = "write"
                footer_pn_slot = pn_slot
            elif eff_ftr_state == "page_number_only":
                if pn_explicit:
                    footer_action = "write"
                    footer_pn_slot = pn_slot
            elif force_page_numbers:
                footer_action = "write"
                footer_pn_slot = pn_slot
            else:
                if pn_explicit and not warned_custom_ftr:
                    warnings.append(
                        f"Section {idx} đã có Footer tùy chỉnh nên không ghi đè số trang (dùng --force-page-numbers để thay thế)."
                    )
                    warned_custom_ftr = True
        elif pn_explicit and eff_ftr_state == "page_number_only":
            footer_action = "clear"

        if role == "roman":
            use_sec_pages = True
            show_total = roman_count == 1
            if (
                not show_total
                and spec.page_number_format in ("page-of-total", "x-of-y")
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
                    and spec.page_number_format in ("page-of-total", "x-of-y")
                    and not warned_total_omitted
                ):
                    warnings.append(
                        "Nội dung bắt đầu lại từ trang 1 và kéo dài qua nhiều section nên bỏ '/ Y' để tránh hiển thị tổng trang sai."
                    )
                    warned_total_omitted = True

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
