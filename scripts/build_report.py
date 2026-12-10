"""
build_report.py
===============
Tạo báo cáo Microsoft Word (.docx) hoàn chỉnh từ file Markdown (kèm frontmatter)
hoặc file JSON cấu trúc, hỗ trợ đa preset (vn-standard, modern, vn-admin).

Cách dùng:
    py build_report.py input.md -o report.docx --preset vn-standard
    py build_report.py input.json -o report.docx --preset modern
"""

import argparse
import json
import os
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from docx_helpers import (
    add_callout_box,
    add_caption,
    add_code_block,
    add_cover_page,
    add_image_with_caption,
    add_signature_block,
    add_toc_section,
    configure_document_styles,
    configure_page_setup,
    enable_update_fields_on_open,
    format_data_table,
    set_paragraph_bottom_border,
    set_run_font,
    setup_header_footer,
)
from report_presets import ReportPreset, get_preset

# Nhận diện tiêu đề đã có sẵn số thứ tự để không đánh số trùng
EXISTING_NUM_RE = re.compile(
    r"^(?:CHƯƠNG|PHẦN|MỤC|CHAPTER|PART)\s+[\dIVX]+|"
    r"^(?:[IVXLCDM]+|\d+(?:\.\d+)*)[.):]\s+",
    re.IGNORECASE,
)
INLINE_TOKEN_RE = re.compile(
    r"(\*\*\*[^*]+?\*\*\*|\*\*[^*]+?\*\*|\*[^*]+?\*|`[^`]+?`|\[[^\]]+\]\([^)]+\))"
)


def parse_bool(val: Any, default: bool = False) -> bool:
    """Chuyển đổi giá trị string/bool sang boolean an toàn."""
    if isinstance(val, bool):
        return val
    if isinstance(val, str):
        low = val.strip().lower()
        if low in ("true", "1", "yes", "on", "có"):
            return True
        if low in ("false", "0", "no", "off", "không"):
            return False
    return default


def parse_markdown_frontmatter(raw_text: str) -> Tuple[Dict[str, Any], str]:
    """Tách YAML frontmatter đơn giản ở đầu file Markdown (không cần PyYAML)."""
    text = raw_text.lstrip("\ufeff")
    lines = text.splitlines()
    if not lines or lines[0].strip() != "---":
        return {}, text

    end_idx = None
    for idx in range(1, len(lines)):
        if lines[idx].strip() == "---":
            end_idx = idx
            break
    if end_idx is None:
        return {}, text

    meta: Dict[str, Any] = {}
    for line in lines[1:end_idx]:
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or ":" not in stripped:
            continue
        key, val = stripped.split(":", 1)
        key = key.strip()
        val = val.strip()
        if (val.startswith('"') and val.endswith('"')) or (val.startswith("'") and val.endswith("'")):
            val = val[1:-1]
        meta[key] = val

    body = "\n".join(lines[end_idx + 1 :])
    return meta, body


def add_inline_formatted_runs(paragraph, text: str, preset: ReportPreset,
                              base_size_pt: Optional[float] = None,
                              base_color: Optional[str] = None,
                              base_bold: bool = False,
                              base_italic: bool = False) -> None:
    """Phân tích và render định dạng nội dòng Markdown (**bold**, *italic*, `code`, [text](url))."""
    size = base_size_pt or preset.body_size_pt
    color = base_color or preset.colors.text
    pos = 0
    for match in INLINE_TOKEN_RE.finditer(text):
        if match.start() > pos:
            plain = text[pos:match.start()]
            r = paragraph.add_run(plain)
            set_run_font(r, preset.font_body, size, bold=base_bold, italic=base_italic, color_hex=color)

        token = match.group(0)
        if token.startswith("***") and token.endswith("***"):
            r = paragraph.add_run(token[3:-3])
            set_run_font(r, preset.font_body, size, bold=True, italic=True, color_hex=color)
        elif token.startswith("**") and token.endswith("**"):
            r = paragraph.add_run(token[2:-2])
            set_run_font(r, preset.font_body, size, bold=True, italic=base_italic, color_hex=color)
        elif token.startswith("*") and token.endswith("*"):
            r = paragraph.add_run(token[1:-1])
            set_run_font(r, preset.font_body, size, bold=base_bold, italic=True, color_hex=color)
        elif token.startswith("`") and token.endswith("`"):
            r = paragraph.add_run(token[1:-1])
            set_run_font(r, preset.font_mono, max(9.0, size - 1.5), bold=base_bold, color_hex=preset.colors.secondary)
        elif token.startswith("[") and "](" in token and token.endswith(")"):
            label, url = token[1:-1].split("](", 1)
            r_lbl = paragraph.add_run(label)
            set_run_font(r_lbl, preset.font_body, size, bold=base_bold, italic=base_italic,
                         color_hex=preset.colors.secondary, underline=True)
            if url and not url.startswith("#"):
                r_url = paragraph.add_run(f" ({url})")
                set_run_font(r_url, preset.font_body, max(9.5, size - 1.5), italic=True, color_hex=preset.colors.muted)
        pos = match.end()

    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        set_run_font(r, preset.font_body, size, bold=base_bold, italic=base_italic, color_hex=color)


def _is_table_sep_line(line: str) -> bool:
    s = line.strip()
    if "|" not in s:
        return False
    parts = [p.strip() for p in s.strip("|").split("|")]
    return bool(parts) and all(re.match(r"^:?-{2,}:?$", p) for p in parts if p != "")


def _parse_pipe_row(line: str) -> List[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [cell.strip() for cell in s.split("|")]


def _parse_table_alignments(sep_line: str) -> List[Optional[WD_ALIGN_PARAGRAPH]]:
    aligns: List[Optional[WD_ALIGN_PARAGRAPH]] = []
    for p in _parse_pipe_row(sep_line):
        if p.startswith(":") and p.endswith(":"):
            aligns.append(WD_ALIGN_PARAGRAPH.CENTER)
        elif p.endswith(":"):
            aligns.append(WD_ALIGN_PARAGRAPH.RIGHT)
        elif p.startswith(":"):
            aligns.append(WD_ALIGN_PARAGRAPH.LEFT)
        else:
            aligns.append(None)
    return aligns


class ReportBuilder:
    """Bộ dựng tài liệu báo cáo Word (.docx) có trạng thái đánh số chương/hình/bảng."""

    def __init__(self, preset: ReportPreset, meta: Optional[Dict[str, Any]] = None,
                 base_dir: Optional[str] = None) -> None:
        self.preset = preset
        self.meta: Dict[str, str] = {k: str(v) for k, v in (meta or {}).items() if v is not None}
        self.base_dir = base_dir or os.getcwd()
        self.auto_number = parse_bool(self.meta.get("auto_number", True), True)

        self.h1_count = 0
        self.h2_count = 0
        self.h3_count = 0
        self.fig_count = 0
        self.tbl_count = 0

        self.doc = docx.Document()
        configure_page_setup(self.doc.sections[0], self.preset)
        configure_document_styles(self.doc, self.preset)
        enable_update_fields_on_open(self.doc)

        has_cover = parse_bool(self.meta.get("cover", True), True)
        if has_cover and (self.meta.get("title") or self.preset.cover_style == "admin_header"):
            add_cover_page(self.doc, self.preset, self.meta)

        content_sec = self.doc.sections[-1]
        header_left = self.meta.get("header_left", self.meta.get("title", "")).strip()
        if len(header_left) > 60:
            header_left = header_left[:57].rstrip() + "..."
        header_right = self.meta.get("header_right", self.meta.get("report_code", "")).strip()
        footer_left = self.meta.get("footer_left", self.meta.get("organization", "")).strip()

        diff_first = self.preset.cover_style == "admin_header" and not has_cover
        use_sec_pages = len(self.doc.sections) > 1
        setup_header_footer(
            content_sec,
            self.preset,
            header_left=header_left,
            header_right=header_right,
            footer_left=footer_left,
            different_first_page=diff_first,
            use_section_pages=use_sec_pages,
        )

        # Mục lục tự động nếu bật toc=true và không phải văn bản hành chính ngắn
        default_toc = self.preset.cover_style != "admin_header" and has_cover
        if parse_bool(self.meta.get("toc", default_toc), default_toc):
            toc_title = "MỤC LỤC" if self.preset.name.startswith("vn") else "TABLE OF CONTENTS"
            add_toc_section(self.doc, self.preset, toc_title=toc_title)

    def add_heading(self, text: str, level: int) -> None:
        raw = text.strip()
        has_existing_num = bool(EXISTING_NUM_RE.match(raw))

        if level == 1:
            self.h1_count += 1
            self.h2_count = 0
            self.h3_count = 0
            display = f"{self.h1_count}. {raw}" if (self.auto_number and not has_existing_num) else raw
            if self.preset.h1_uppercase:
                display = display.upper()
            p = self.doc.add_heading(level=1)
            r = p.add_run(display)
            set_run_font(
                r,
                self.preset.font_heading,
                self.preset.h1_size_pt,
                bold=self.preset.h1_bold,
                color_hex=self.preset.colors.primary,
            )
            if self.preset.h1_bottom_border:
                set_paragraph_bottom_border(p, self.preset.colors.secondary, sz="6", space="4")
        elif level == 2:
            if self.h1_count == 0:
                self.h1_count = 1
            self.h2_count += 1
            self.h3_count = 0
            display = (
                f"{self.h1_count}.{self.h2_count}. {raw}"
                if (self.auto_number and not has_existing_num)
                else raw
            )
            p = self.doc.add_heading(level=2)
            r = p.add_run(display)
            set_run_font(
                r,
                self.preset.font_heading,
                self.preset.h2_size_pt,
                bold=self.preset.h2_bold,
                color_hex=self.preset.colors.secondary,
            )
        elif level == 3:
            if self.h1_count == 0:
                self.h1_count = 1
            if self.h2_count == 0:
                self.h2_count = 1
            self.h3_count += 1
            display = (
                f"{self.h1_count}.{self.h2_count}.{self.h3_count}. {raw}"
                if (self.auto_number and not has_existing_num)
                else raw
            )
            p = self.doc.add_heading(level=3)
            r = p.add_run(display)
            set_run_font(
                r,
                self.preset.font_heading,
                self.preset.h3_size_pt,
                bold=self.preset.h3_bold,
                italic=self.preset.h3_italic,
                color_hex=self.preset.colors.tertiary,
            )
        else:
            p = self.doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.first_line_indent = Cm(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(raw)
            set_run_font(
                r,
                self.preset.font_heading,
                self.preset.body_size_pt,
                bold=True,
                color_hex=self.preset.colors.text,
            )

    def add_paragraph_text(self, text: str) -> None:
        # Không bao giờ để \n trong đoạn căn đều (Justification Invariant)
        for sub_line in text.splitlines():
            clean = sub_line.strip()
            if not clean:
                continue
            p = self.doc.add_paragraph()
            p.alignment = (
                WD_ALIGN_PARAGRAPH.JUSTIFY
                if self.preset.body_align == "justify"
                else WD_ALIGN_PARAGRAPH.LEFT
            )
            add_inline_formatted_runs(p, clean, self.preset)

    def add_list_item(self, text: str, marker: str, indent_level: int = 0) -> None:
        p = self.doc.add_paragraph()
        p.alignment = (
            WD_ALIGN_PARAGRAPH.JUSTIFY
            if self.preset.body_align == "justify"
            else WD_ALIGN_PARAGRAPH.LEFT
        )
        base_indent = 0.7 + indent_level * 0.65
        p.paragraph_format.left_indent = Cm(base_indent)
        p.paragraph_format.first_line_indent = Cm(-0.45)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = self.preset.line_spacing

        r_m = p.add_run(marker + " ")
        set_run_font(r_m, self.preset.font_body, self.preset.body_size_pt, bold=True, color_hex=self.preset.colors.secondary)
        add_inline_formatted_runs(p, text.strip(), self.preset)

    def add_table(self, headers: Sequence[str], rows: Sequence[Sequence[str]],
                  caption: str = "", col_widths_cm: Optional[Sequence[float]] = None,
                  col_aligns: Optional[Sequence[Optional[WD_ALIGN_PARAGRAPH]]] = None) -> None:
        if caption:
            self.tbl_count += 1
            clean_cap = re.sub(r"^(Bảng|Table)\s*\d*[:.]?\s*", "", caption.strip(), flags=re.IGNORECASE)
            lbl = f"Bảng {self.tbl_count}." if self.preset.name.startswith("vn") else f"Table {self.tbl_count}."
            add_caption(self.doc, self.preset, lbl, clean_cap, above_object=True)

        num_cols = max(len(headers), max((len(r) for r in rows), default=0), 1)
        tbl = self.doc.add_table(rows=1 + len(rows), cols=num_cols)

        # Điền header
        for c_idx in range(num_cols):
            cell = tbl.cell(0, c_idx)
            cell.paragraphs[0].text = ""
            txt = headers[c_idx] if c_idx < len(headers) else ""
            add_inline_formatted_runs(
                cell.paragraphs[0],
                txt,
                self.preset,
                base_size_pt=self.preset.table_font_size_pt,
                base_color=self.preset.colors.table_header_fg,
                base_bold=self.preset.table_header_bold,
            )

        # Điền các dòng dữ liệu
        for r_idx, row_vals in enumerate(rows):
            for c_idx in range(num_cols):
                cell = tbl.cell(r_idx + 1, c_idx)
                p = cell.paragraphs[0]
                p.text = ""
                txt = row_vals[c_idx] if c_idx < len(row_vals) else ""
                if col_aligns and c_idx < len(col_aligns) and col_aligns[c_idx] is not None:
                    p.alignment = col_aligns[c_idx]
                add_inline_formatted_runs(
                    p,
                    txt,
                    self.preset,
                    base_size_pt=self.preset.table_font_size_pt,
                    base_color=self.preset.colors.text,
                )

        format_data_table(tbl, self.preset, col_widths_cm=col_widths_cm, has_header=True)

        sp = self.doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
        sp.paragraph_format.line_spacing = 1.0

    def add_image(self, image_path: str, caption: str = "", max_width_cm: Optional[float] = None) -> None:
        resolved = image_path
        if not os.path.isabs(resolved):
            resolved = os.path.join(self.base_dir, image_path)
        self.fig_count += 1
        add_image_with_caption(
            self.doc,
            self.preset,
            resolved,
            caption_text=caption,
            figure_num=self.fig_count,
            max_width_cm=max_width_cm,
        )

    def add_markdown_body(self, md_text: str) -> None:
        lines = md_text.splitlines()
        i = 0
        pending_table_caption = ""

        while i < len(lines):
            line = lines[i]
            stripped = line.strip()

            if not stripped:
                i += 1
                continue

            # Page break marker
            if stripped in ("<!-- pagebreak -->", "\\pagebreak", "[[pagebreak]]"):
                self.doc.add_page_break()
                i += 1
                continue

            # Horizontal rule
            if re.match(r"^(?:-{3,}|\*{3,}|_{3,})$", stripped):
                p_hr = self.doc.add_paragraph()
                p_hr.paragraph_format.space_before = Pt(4)
                p_hr.paragraph_format.space_after = Pt(6)
                set_paragraph_bottom_border(p_hr, self.preset.colors.border, sz="4", space="1")
                i += 1
                continue

            # Code block ```lang
            if stripped.startswith("```"):
                lang = stripped[3:].strip()
                code_lines: List[str] = []
                i += 1
                while i < len(lines) and not lines[i].strip().startswith("```"):
                    code_lines.append(lines[i])
                    i += 1
                add_code_block(self.doc, self.preset, code_lines, language=lang)
                i += 1
                continue

            # Headings # .. ####
            h_match = re.match(r"^(#{1,4})\s+(.+)$", stripped)
            if h_match:
                pending_table_caption = ""
                level = len(h_match.group(1))
                self.add_heading(h_match.group(2).strip(), level=level)
                i += 1
                continue

            # Callout / Blockquote (> ...)
            if stripped.startswith(">"):
                quote_lines: List[str] = []
                while i < len(lines) and lines[i].strip().startswith(">"):
                    q_line = lines[i].strip()[1:].lstrip()
                    quote_lines.append(q_line)
                    i += 1
                kind = "NOTE"
                title = ""
                if quote_lines:
                    alert_m = re.match(r"^\[!(NOTE|TIP|WARNING|CAUTION|IMPORTANT)\]\s*(.*)$", quote_lines[0], re.IGNORECASE)
                    if alert_m:
                        kind = alert_m.group(1).upper()
                        title = alert_m.group(2).strip()
                        quote_lines = quote_lines[1:]
                add_callout_box(self.doc, self.preset, kind=kind, title=title, lines=[l for l in quote_lines if l])
                continue

            # Caption bảng ngay trước bảng (VD: "Bảng: Thống kê..." hoặc "**Bảng 1: ...**")
            cap_m = re.match(r"^(?:\*\*)?(?:Bảng|Table)(?:\s+\d+)?[:.]\s*(.+?)(?:\*\*)?$", stripped, re.IGNORECASE)
            if cap_m and i + 2 < len(lines) and "|" in lines[i + 1] and _is_table_sep_line(lines[i + 2]):
                pending_table_caption = cap_m.group(1).strip()
                i += 1
                continue

            # Markdown Table
            if "|" in stripped and i + 1 < len(lines) and _is_table_sep_line(lines[i + 1]):
                headers = _parse_pipe_row(stripped)
                aligns = _parse_table_alignments(lines[i + 1])
                i += 2
                rows: List[List[str]] = []
                while i < len(lines) and "|" in lines[i].strip() and lines[i].strip():
                    rows.append(_parse_pipe_row(lines[i]))
                    i += 1
                self.add_table(headers, rows, caption=pending_table_caption, col_aligns=aligns)
                pending_table_caption = ""
                continue

            # Standalone Image: ![caption](path)
            img_m = re.match(r"^!\[(.*?)\]\((.+?)\)$", stripped)
            if img_m:
                self.add_image(img_m.group(2).strip(), caption=img_m.group(1).strip())
                i += 1
                continue

            # Bullet list (-, *, +)
            b_match = re.match(r"^(\s*)([-*+])\s+(.+)$", line)
            if b_match:
                indent_spaces = len(b_match.group(1).replace("\t", "    "))
                indent_level = min(2, indent_spaces // 2)
                marker = "•" if indent_level == 0 else "–"
                self.add_list_item(b_match.group(3), marker=marker, indent_level=indent_level)
                i += 1
                continue

            # Numbered list (1. or 1))
            n_match = re.match(r"^(\s*)(\d+[.)])\s+(.+)$", line)
            if n_match:
                indent_spaces = len(n_match.group(1).replace("\t", "    "))
                indent_level = min(2, indent_spaces // 2)
                self.add_list_item(n_match.group(3), marker=n_match.group(2), indent_level=indent_level)
                i += 1
                continue

            # Normal paragraph (gom các dòng văn xuôi liên tiếp không phải block đặc biệt)
            para_parts = [stripped]
            i += 1
            while i < len(lines):
                nxt = lines[i]
                nxt_s = nxt.strip()
                if (
                    not nxt_s
                    or nxt_s.startswith(("#", ">", "```", "!["))
                    or re.match(r"^(?:-{3,}|\*{3,}|_{3,})$", nxt_s)
                    or re.match(r"^(\s*)([-*+]|\d+[.)])\s+", nxt)
                    or ("|" in nxt_s and i + 1 < len(lines) and _is_table_sep_line(lines[i + 1]))
                ):
                    break
                para_parts.append(nxt_s)
                i += 1
            self.add_paragraph_text(" ".join(para_parts))

    def finalize_signatures(self) -> None:
        """Thêm khối chữ ký cuối báo cáo nếu được khai báo trong metadata."""
        l_title = self.meta.get("signature_left_title", "").strip()
        r_title = self.meta.get("signature_right_title", "").strip()
        if l_title or r_title:
            add_signature_block(
                self.doc,
                self.preset,
                left_title=l_title or "Người lập báo cáo",
                left_name=self.meta.get("signature_left_name", ""),
                right_title=r_title or "Phê duyệt",
                right_name=self.meta.get("signature_right_name", ""),
            )

    def save(self, output_path: str) -> str:
        out_abs = os.path.abspath(output_path)
        os.makedirs(os.path.dirname(out_abs), exist_ok=True)
        self.doc.save(out_abs)
        return out_abs


def _render_json_blocks(builder: ReportBuilder, blocks: Sequence[Dict[str, Any]]) -> None:
    for block in blocks:
        btype = block.get("type", "paragraph").lower()
        if btype == "heading":
            builder.add_heading(block.get("text", ""), level=int(block.get("level", 1)))
        elif btype == "paragraph":
            builder.add_paragraph_text(block.get("text", ""))
        elif btype == "list":
            items = block.get("items", [])
            ordered = bool(block.get("ordered", False))
            for idx, item in enumerate(items, start=1):
                marker = f"{idx}." if ordered else "•"
                builder.add_list_item(str(item), marker=marker, indent_level=int(block.get("indent", 0)))
        elif btype == "table":
            builder.add_table(
                headers=block.get("headers", []),
                rows=block.get("rows", []),
                caption=block.get("caption", ""),
                col_widths_cm=block.get("col_widths_cm"),
            )
        elif btype == "image":
            builder.add_image(
                image_path=block.get("path", ""),
                caption=block.get("caption", ""),
                max_width_cm=block.get("max_width_cm"),
            )
        elif btype == "callout":
            content = block.get("lines") or [block.get("text", "")]
            add_callout_box(
                builder.doc,
                builder.preset,
                kind=block.get("kind", "NOTE"),
                title=block.get("title", ""),
                lines=[str(x) for x in content if x],
            )
        elif btype == "code":
            code = block.get("code", "")
            code_lines = code.splitlines() if isinstance(code, str) else [str(x) for x in code]
            add_code_block(builder.doc, builder.preset, code_lines, language=block.get("language", ""))
        elif btype == "pagebreak":
            builder.doc.add_page_break()


def build_report_from_markdown(md_path: str, output_path: str, preset_name: Optional[str] = None,
                               extra_meta: Optional[Dict[str, Any]] = None) -> str:
    """Tạo file .docx từ file Markdown kèm frontmatter."""
    raw = Path(md_path).read_text(encoding="utf-8")
    meta, body = parse_markdown_frontmatter(raw)
    if extra_meta:
        meta.update({k: v for k, v in extra_meta.items() if v is not None})
    chosen_preset = preset_name or str(meta.get("preset", "vn-standard"))
    preset = get_preset(chosen_preset)
    builder = ReportBuilder(preset, meta=meta, base_dir=os.path.dirname(os.path.abspath(md_path)))
    builder.add_markdown_body(body)
    builder.finalize_signatures()
    return builder.save(output_path)


def build_report_from_dict(data: Dict[str, Any], output_path: str, preset_name: Optional[str] = None,
                           base_dir: Optional[str] = None) -> str:
    """Tạo file .docx từ dictionary/JSON cấu trúc."""
    meta = dict(data.get("meta", {}))
    chosen_preset = preset_name or str(meta.get("preset", data.get("preset", "vn-standard")))
    preset = get_preset(chosen_preset)
    builder = ReportBuilder(preset, meta=meta, base_dir=base_dir)

    if "sections" in data:
        for sec in data["sections"]:
            if sec.get("title"):
                builder.add_heading(sec["title"], level=int(sec.get("level", 1)))
            if sec.get("blocks"):
                _render_json_blocks(builder, sec["blocks"])
            if sec.get("markdown"):
                builder.add_markdown_body(sec["markdown"])
    elif "blocks" in data:
        _render_json_blocks(builder, data["blocks"])
    elif "markdown" in data:
        builder.add_markdown_body(data["markdown"])

    builder.finalize_signatures()
    return builder.save(output_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Tạo báo cáo .docx chuẩn hóa từ Markdown hoặc JSON.")
    parser.add_argument("input", help="Đường dẫn file đầu vào (.md hoặc .json)")
    parser.add_argument("-o", "--output", required=True, help="Đường dẫn file .docx đầu ra")
    parser.add_argument("--preset", default=None, help="Preset định dạng: vn-standard | modern | vn-admin")
    parser.add_argument("--no-cover", action="store_true", help="Không tạo trang bìa")
    parser.add_argument("--no-toc", action="store_true", help="Không chèn mục lục tự động")
    parser.add_argument("--no-auto-number", action="store_true", help="Không tự đánh số tiêu đề H1/H2/H3")
    args = parser.parse_args()

    in_path = os.path.abspath(args.input)
    if not os.path.exists(in_path):
        raise FileNotFoundError(f"Không tìm thấy file đầu vào: {in_path}")

    extra_meta: Dict[str, Any] = {}
    if args.no_cover:
        extra_meta["cover"] = False
    if args.no_toc:
        extra_meta["toc"] = False
    if args.no_auto_number:
        extra_meta["auto_number"] = False

    if in_path.lower().endswith(".json"):
        data = json.loads(Path(in_path).read_text(encoding="utf-8"))
        data.setdefault("meta", {}).update(extra_meta)
        out = build_report_from_dict(data, args.output, preset_name=args.preset, base_dir=os.path.dirname(in_path))
    else:
        out = build_report_from_markdown(in_path, args.output, preset_name=args.preset, extra_meta=extra_meta)

    print(f"OK: Đã tạo báo cáo tại {out}")


if __name__ == "__main__":
    main()
