"""
format_docx.py
==============
Entrypoint CLI & API thống nhất của `docx-report-formatter` (v1.0.0) — chuẩn hóa
định dạng tài liệu Microsoft Word (.docx) có sẵn theo quy chuẩn Việt Nam (`vn-standard`)
dựa trên báo cáo mẫu chuẩn:

- Tự động tách Section an toàn (Bìa / Tiền nội dung i, ii, iii / Nội dung chính 1, 2, 3)
  mà tuyệt đối không thay đổi ký tự văn bản gốc (--no-auto-sections để tắt).
- Khổ giấy A4, lề 2.0-2.0-3.0-2.0 cm (bảo toàn trang Ngang 29.7 x 21.0 cm).
- Đồng bộ font Unicode 4 vùng (Times New Roman / Consolas), xóa theme font, đồng bộ sz/szCs.
- Bảng màu cơ bản 4 màu (#000000, #808080, #F2F2F2, #FFFFFF) và trung hòa màu nổi.
- Hỗ trợ Heading 1–4 (Heading 1 & mục lớn không đánh số căn giữa, IN HOA <w:caps/>,
  tự sang trang mới <w:pageBreakBefore/>; Heading 2–4 căn trái), tương thích Word tiếng Việt.
- Chuẩn hóa Mục lục phân cấp (TOC 1 đậm IN HOA 0cm, TOC 2 0.5cm, TOC 3 1.0cm),
  Danh mục bảng/hình chữ đứng (TableofFigures), bật <w:updateFields w:val="true"/>.
- Bảng dữ liệu vừa vùng in, viền #808080 đủ 4 cạnh, lặp tiêu đề, chống cắt hàng,
  co giãn ảnh, tách \\n trong JUSTIFY, bảo vệ bìa & danh sách.
- 2 backend đối xứng hoàn toàn: `python-docx` (`backend_docx.py`) và thuần Python
  (`backend_stdlib.py`), dùng chung 1 lõi phân tích & kiểm định (`ooxml_audit.py`).

Cách dùng:
    py -3 scripts/format_docx.py tai_lieu.docx --inspect
    py -3 scripts/format_docx.py tai_lieu.docx -o tai_lieu_formatted.docx
    py -3 scripts/format_docx.py tai_lieu.docx --pdf
"""

import argparse
import json
import os
import shutil
import subprocess
import sys
from typing import Any, Dict, List, Optional

_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
if _THIS_DIR not in sys.path:
    sys.path.insert(0, _THIS_DIR)

from ooxml_audit import audit_docx as _audit_docx_ooxml
from ooxml_audit import inspect_docx as _inspect_docx_ooxml
from report_spec import (
    H1_ALIGNMENTS,
    PAGE_NUMBER_FORMATS,
    PAGE_NUMBER_POSITIONS,
    PAGE_NUMBER_STYLES,
    ReportSpec,
    VERSION,
    apply_spec_overrides,
    get_preset,
    parse_margins,
)

try:
    import docx  # noqa: F401
    HAS_PYTHON_DOCX = True
except ImportError:
    HAS_PYTHON_DOCX = False

WEB_SANDBOX_UPLOAD_DIRS = ("/mnt/data", "/mnt/user-data/uploads")
WEB_SANDBOX_OUTPUT_DIRS = ("/mnt/user-data/outputs",)


def _resolve_input_path(input_path: str) -> str:
    """Tìm file .docx đầu vào (hỗ trợ cả đường dẫn trực tiếp lẫn thư mục upload của AI Web)."""
    direct = os.path.abspath(input_path)
    if os.path.exists(direct):
        return direct
    if not os.path.isabs(input_path):
        basename = os.path.basename(input_path)
        for candidate_dir in WEB_SANDBOX_UPLOAD_DIRS:
            for candidate in (os.path.join(candidate_dir, input_path), os.path.join(candidate_dir, basename)):
                if os.path.exists(candidate):
                    return candidate
    raise FileNotFoundError(f"Không tìm thấy file: {direct}")


def _resolve_default_output_path(in_abs: str) -> str:
    """Chọn đường dẫn xuất mặc định an toàn (tự chuyển sang thư mục outputs hoặc cwd nếu gốc chỉ đọc)."""
    in_dir = os.path.dirname(in_abs)
    stem_name, ext = os.path.splitext(os.path.basename(in_abs))
    out_filename = f"{stem_name}_formatted{ext or '.docx'}"

    norm_in_dir = in_dir.replace("\\", "/").rstrip("/")
    if norm_in_dir.startswith("/mnt/user-data/uploads"):
        for out_dir in WEB_SANDBOX_OUTPUT_DIRS:
            if os.path.isdir(out_dir) and os.access(out_dir, os.W_OK):
                return os.path.join(out_dir, out_filename)

    if os.access(in_dir, os.W_OK):
        return os.path.join(in_dir, out_filename)

    for out_dir in WEB_SANDBOX_OUTPUT_DIRS:
        if os.path.isdir(out_dir) and os.access(out_dir, os.W_OK):
            return os.path.join(out_dir, out_filename)

    return os.path.join(os.getcwd(), out_filename)


def _resolve_engine(engine: str) -> str:
    norm = (engine or "auto").strip().lower()
    if norm not in ("auto", "python-docx", "stdlib"):
        raise ValueError(f"Engine không hợp lệ: '{engine}'. Chọn: auto | python-docx | stdlib")
    if norm == "python-docx" and not HAS_PYTHON_DOCX:
        raise RuntimeError("Đã yêu cầu --engine python-docx nhưng môi trường chưa cài đặt python-docx.")
    if norm == "stdlib" or not HAS_PYTHON_DOCX:
        return "stdlib"
    return "python-docx"


def audit_docx(docx_path: str, engine: str = "auto") -> Dict[str, Any]:
    """Kiểm tra cấu trúc file .docx bằng lõi thuần XML thống nhất (`ooxml_audit.py`)."""
    _resolve_engine(engine)
    return _audit_docx_ooxml(_resolve_input_path(docx_path))


def inspect_docx(docx_path: str, engine: str = "auto") -> Dict[str, Any]:
    """Phân tích cấu trúc tổng thể file .docx (không sửa file), JSON đồng nhất giữa 2 engine."""
    chosen = _resolve_engine(engine)
    return _inspect_docx_ooxml(_resolve_input_path(docx_path), engine_label=chosen)


def reformat_docx(
    input_path: str,
    output_path: Optional[str] = None,
    preset_name: str = "vn-standard",
    *,
    preset_obj: Optional[ReportSpec] = None,
    detect_headings: bool = True,
    header_mode: str = "auto",
    no_header: bool = False,
    no_footer: bool = False,
    header_left: Optional[str] = None,
    header_right: Optional[str] = None,
    footer_left: Optional[str] = None,
    skip_first_page_hf: str = "auto",
    in_place: bool = False,
    preserve_orientation: bool = True,
    engine: str = "auto",
    force_page_numbers: bool = False,
) -> Dict[str, Any]:
    """Chuẩn hóa định dạng cho một file .docx có sẵn bằng backend được chọn."""
    in_abs = _resolve_input_path(input_path)
    if in_place:
        out_abs = in_abs
    elif output_path:
        out_abs = os.path.abspath(output_path)
    else:
        out_abs = _resolve_default_output_path(in_abs)

    spec: ReportSpec = preset_obj if preset_obj is not None else get_preset(preset_name)
    chosen = _resolve_engine(engine)

    kwargs = dict(
        detect_headings=detect_headings,
        header_mode=header_mode,
        no_header=no_header,
        no_footer=no_footer,
        header_left=header_left,
        header_right=header_right,
        footer_left=footer_left,
        skip_first_page_hf=skip_first_page_hf,
        preserve_orientation=preserve_orientation,
        force_page_numbers=force_page_numbers,
    )
    if chosen == "stdlib":
        from backend_stdlib import reformat_docx_stdlib
        return reformat_docx_stdlib(in_abs, out_abs, spec, **kwargs)

    from backend_docx import reformat_docx_python
    return reformat_docx_python(in_abs, out_abs, spec, **kwargs)


def _ps_escape(path: str) -> str:
    return path.replace("'", "''")


def export_pdf_via_word_com(docx_path: str, pdf_path: str, update_docx: bool = True) -> bool:
    """Dùng Microsoft Word COM (Windows) cập nhật TOC/TOF/Fields và xuất PDF vector chuẩn."""
    if sys.platform != "win32":
        return False

    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)
    os.makedirs(os.path.dirname(abs_pdf), exist_ok=True)

    save_docx_cmd = "$doc.Save()" if update_docx else ""
    ps_script = f"""
$ErrorActionPreference = 'Stop'
$word = $null
$doc = $null
try {{
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open('{_ps_escape(abs_docx)}')
    foreach ($toc in $doc.TablesOfContents) {{
        $toc.Update()
    }}
    foreach ($tof in $doc.TablesOfFigures) {{
        $tof.Update()
    }}
    $doc.Fields.Update() | Out-Null
    {save_docx_cmd}
    $doc.SaveAs([ref]'{_ps_escape(abs_pdf)}', [ref]17)
}} finally {{
    if ($doc -ne $null) {{ $doc.Close([ref]$false) }}
    if ($word -ne $null) {{ $word.Quit() }}
}}
"""
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps_script],
        capture_output=True,
        text=True,
        timeout=120,
    )
    if proc.returncode != 0:
        sys.stderr.write(f"[Word COM stderr]: {proc.stderr.strip()}\n")
        return False
    return os.path.exists(abs_pdf)


def export_pdf_via_libreoffice(docx_path: str, pdf_path: str) -> bool:
    """Fallback xuất PDF bằng LibreOffice headless khi không có Word COM."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return False
    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)
    out_dir = os.path.dirname(abs_pdf)
    os.makedirs(out_dir, exist_ok=True)

    proc = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir, abs_docx],
        capture_output=True,
        text=True,
        timeout=120,
    )
    if proc.returncode != 0:
        return False
    default_pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(abs_docx))[0] + ".pdf")
    if os.path.exists(default_pdf) and os.path.abspath(default_pdf) != abs_pdf:
        shutil.move(default_pdf, abs_pdf)
    return os.path.exists(abs_pdf)


def inspect_pdf_summary(pdf_path: str) -> Optional[Dict[str, Any]]:
    """Đọc số trang và tóm tắt đầu mỗi trang PDF (nếu cài pypdf)."""
    try:
        from pypdf import PdfReader
    except ImportError:
        return None

    reader = PdfReader(pdf_path)
    pages_summary = []
    blank_pages = []
    for idx, page in enumerate(reader.pages, start=1):
        txt = (page.extract_text() or "").strip()
        lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
        preview = " | ".join(lines[:2])[:120]
        if not lines:
            blank_pages.append(idx)
        pages_summary.append({"page": idx, "preview": preview})

    return {
        "page_count": len(reader.pages),
        "blank_pages": blank_pages,
        "pages": pages_summary,
    }


def _build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            f"docx-report-formatter v{VERSION}: Phân tích cấu trúc, chuẩn hóa định dạng "
            "tài liệu Word (.docx) theo quy chuẩn Việt Nam (vn-standard) và kiểm định tự động."
        )
    )
    parser.add_argument("input", help="Đường dẫn file .docx cần kiểm tra hoặc định dạng")
    parser.add_argument("-o", "--output", default=None, help="Đường dẫn file .docx đầu ra (mặc định <ten>_formatted.docx)")
    parser.add_argument("--preset", default="vn-standard", help="Preset chuẩn mặc định: vn-standard")
    parser.add_argument("--inspect", action="store_true", help="Chỉ phân tích cấu trúc tài liệu (không sửa file)")
    parser.add_argument("--engine", choices=["auto", "python-docx", "stdlib"], default="auto", help="Động cơ xử lý XML")
    parser.add_argument("--in-place", action="store_true", help="Ghi đè trực tiếp lên file đầu vào (lưu nguyên tử)")
    parser.add_argument("--no-detect-headings", action="store_true", help="Không tự nhận diện Heading từ văn bản in đậm")

    # Tùy biến Typography & Lề
    parser.add_argument("--font", default=None, help="Ghi đè cả font nội dung và font tiêu đề (VD: Arial)")
    parser.add_argument("--font-body", default=None, help="Ghi đè font nội dung chính")
    parser.add_argument("--font-heading", default=None, help="Ghi đè font tiêu đề")
    parser.add_argument("--font-mono", default=None, help="Ghi đè font mã nguồn")
    parser.add_argument("--size", type=float, default=None, help="Ghi đè cỡ chữ nội dung (pt)")
    parser.add_argument("--line-spacing", type=float, default=None, help="Ghi đè giãn dòng (VD: 1.3, 1.5)")
    parser.add_argument("--space-after", type=float, default=None, help="Ghi đè khoảng cách sau đoạn (pt)")
    parser.add_argument("--margins", default=None, help="Ghi đè lề trang cm: '2.0' hoặc 'Top,Bottom,Left,Right'")
    parser.add_argument("--align", choices=["justify", "left"], default=None, help="Ghi đè căn lề văn xuôi")
    parser.add_argument("--indent", type=float, default=None, help="Ghi đè thụt đầu dòng đoạn văn (cm)")

    # Heading, Ngắt trang & Cấu trúc an toàn
    parser.add_argument(
        "--h1-align",
        choices=list(H1_ALIGNMENTS),
        default=None,
        help="Căn lề Heading 1 & mục lớn không đánh số (mặc định: center)",
    )
    h1_case_grp = parser.add_mutually_exclusive_group()
    h1_case_grp.add_argument("--h1-uppercase", dest="h1_uppercase", action="store_true", default=None, help="Hiển thị Heading 1 IN HOA (<w:caps/>)")
    h1_case_grp.add_argument("--no-h1-uppercase", dest="h1_uppercase", action="store_false", help="Không ép Heading 1 IN HOA")

    h1_bdr_grp = parser.add_mutually_exclusive_group()
    h1_bdr_grp.add_argument("--h1-border", dest="h1_border", action="store_true", default=None, help="Bật đường kẻ dưới Heading 1 (mặc định tắt)")
    h1_bdr_grp.add_argument("--no-h1-border", dest="h1_border", action="store_false", help="Tắt đường kẻ dưới Heading 1")

    sec_pb_grp = parser.add_mutually_exclusive_group()
    sec_pb_grp.add_argument("--section-page-break", dest="section_page_break", action="store_true", default=None, help="Bắt đầu mỗi mục lớn tiếp theo ở trang mới (mặc định bật)")
    sec_pb_grp.add_argument("--no-section-page-break", dest="section_page_break", action="store_false", help="Không tự ngắt trang trước mục lớn tiếp theo")

    auto_sec_grp = parser.add_mutually_exclusive_group()
    auto_sec_grp.add_argument("--auto-sections", dest="auto_sections", action="store_true", default=None, help="Tự động chèn Section Break tách Bìa / Tiền nội dung / Nội dung chính (mặc định bật)")
    auto_sec_grp.add_argument("--no-auto-sections", dest="auto_sections", action="store_false", help="Tắt tự động tách Section Break")

    cov_bdr_grp = parser.add_mutually_exclusive_group()
    cov_bdr_grp.add_argument("--cover-border", dest="cover_border", action="store_true", default=None, help="Vẽ khung viền đôi #000000 cho trang bìa nếu file gốc chưa có")
    cov_bdr_grp.add_argument("--no-cover-border", dest="cover_border", action="store_false", help="Không tự vẽ khung viền trang bìa (mặc định)")

    # Header / Footer
    parser.add_argument("--header-mode", choices=["auto", "keep", "none"], default="auto", help="Chế độ xử lý Header/Footer")
    parser.add_argument("--keep-hf", action="store_true", help="Giữ nguyên nội dung Header/Footer gốc (--header-mode keep)")
    parser.add_argument("--no-header", action="store_true", help="Xóa / không tạo Header")
    parser.add_argument("--no-footer", action="store_true", help="Xóa / không tạo Footer")
    parser.add_argument("--header-left", default=None, help="Chuỗi tiêu đề bên trái Header")
    parser.add_argument("--header-right", default=None, help="Chuỗi phụ bên phải Header")
    parser.add_argument("--footer-left", default=None, help="Chuỗi bên trái Footer")
    parser.add_argument("--skip-first-page-hf", choices=["auto", "always", "never"], default="auto", help="Ẩn Header/Footer trên trang đầu tiên")

    # Đánh số trang
    parser.add_argument(
        "--page-number-style",
        choices=list(PAGE_NUMBER_STYLES),
        default=None,
        help="Mẫu đánh số trang: vn-footer (mặc định), nd30 (Nghị định 30), thesis (luận văn)",
    )
    parser.add_argument("--page-number-pos", choices=list(PAGE_NUMBER_POSITIONS), default=None, help="Vị trí đặt số trang")
    parser.add_argument("--page-number-format", choices=list(PAGE_NUMBER_FORMATS), default=None, help="Định dạng hiển thị số trang")
    parser.add_argument("--page-number-label", default=None, help="Nhãn đứng trước số trang (mặc định 'Trang')")
    parser.add_argument("--page-number-size", type=float, default=None, help="Cỡ chữ số trang (pt)")

    pn_italic_grp = parser.add_mutually_exclusive_group()
    pn_italic_grp.add_argument("--page-number-italic", dest="page_number_italic", action="store_true", default=None, help="In nghiêng số trang")
    pn_italic_grp.add_argument("--no-page-number-italic", dest="page_number_italic", action="store_false", help="Số trang chữ đứng")

    fm_roman_grp = parser.add_mutually_exclusive_group()
    fm_roman_grp.add_argument("--frontmatter-roman", dest="frontmatter_roman", action="store_true", default=None, help="Đánh số La Mã (i, ii, iii) cho phần tiền nội dung")
    fm_roman_grp.add_argument("--no-frontmatter-roman", dest="frontmatter_roman", action="store_false", help="Giữ trống phần tiền nội dung")

    parser.add_argument("--page-start-section", type=int, default=None, help="Chỉ số section (0-based) bắt đầu đánh số Ả Rập từ 1")
    parser.add_argument("--no-page-numbers", action="store_true", help="Tắt đánh số trang (--page-number-pos none)")
    parser.add_argument("--force-page-numbers", action="store_true", help="Ép ghi số trang vào vùng đích ngay cả khi có chữ tùy chỉnh")

    # Xuất PDF kiểm chứng
    parser.add_argument("--pdf", nargs="?", const="", default=None, help="Xuất thêm PDF kiểm chứng qua Word COM hoặc LibreOffice")
    parser.add_argument("--no-update-docx", action="store_true", help="Không lưu lại .docx sau khi Word COM cập nhật TOC/TOF")
    return parser


def main(argv: Optional[List[str]] = None) -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass

    parser = _build_arg_parser()
    args = parser.parse_args(argv)

    if args.inspect:
        info = inspect_docx(args.input, engine=args.engine)
        print(json.dumps(info, ensure_ascii=False, indent=2))
        return

    base_spec = get_preset(args.preset)
    margins_tuple = parse_margins(args.margins) if args.margins else None
    eff_spec = apply_spec_overrides(
        base_spec,
        font=args.font,
        font_body=args.font_body,
        font_heading=args.font_heading,
        font_mono=args.font_mono,
        size=args.size,
        line_spacing=args.line_spacing,
        space_after=args.space_after,
        margins=margins_tuple,
        align=args.align,
        indent=args.indent,
        h1_uppercase=args.h1_uppercase,
        h1_align=args.h1_align,
        h1_border=args.h1_border,
        section_page_break=args.section_page_break,
        auto_sections=args.auto_sections,
        cover_border=args.cover_border,
        page_number_style=args.page_number_style,
        page_number_pos=args.page_number_pos,
        page_number_format=args.page_number_format,
        page_number_label=args.page_number_label,
        page_number_size=args.page_number_size,
        page_number_italic=args.page_number_italic,
        frontmatter_roman=args.frontmatter_roman,
        page_start_section=args.page_start_section,
        no_page_numbers=args.no_page_numbers,
    )
    eff_header_mode = "keep" if args.keep_hf else args.header_mode

    res = reformat_docx(
        input_path=args.input,
        output_path=args.output,
        preset_name=eff_spec.name,
        preset_obj=eff_spec,
        detect_headings=not args.no_detect_headings,
        header_mode=eff_header_mode,
        no_header=args.no_header,
        no_footer=args.no_footer,
        header_left=args.header_left,
        header_right=args.header_right,
        footer_left=args.footer_left,
        skip_first_page_hf=args.skip_first_page_hf,
        in_place=args.in_place,
        engine=args.engine,
        force_page_numbers=args.force_page_numbers,
    )

    print("OK: Định dạng tài liệu hoàn tất:")
    for k, v in res.items():
        if k in ("audit", "warnings"):
            continue
        print(f"  - {k}: {v}")

    for warn in res.get("warnings") or []:
        print(f"  [!] Cảnh báo: {warn}")

    audit = res.get("audit", {})
    print("=== KIỂM TRA CẤU TRÚC DOCX ===")
    print(f"  - Sections: {audit.get('sections')}")
    print(f"  - Headings: {audit.get('headings')}, Tables: {audit.get('tables_total')}, updateFields: {audit.get('update_fields_enabled')}")
    if audit.get("issues"):
        for issue in audit["issues"]:
            print(f"  [!] {issue}")
    else:
        print("  - Trạng thái: ĐẠT (không phát hiện lỗi tràn lề / giãn chữ / tràn bảng).")

    if args.pdf is not None:
        out_docx = str(res["output"])
        pdf_path = args.pdf if args.pdf else (os.path.splitext(out_docx)[0] + ".pdf")
        ok = export_pdf_via_word_com(out_docx, pdf_path, update_docx=not args.no_update_docx)
        pdf_engine = "Microsoft Word COM"
        if not ok:
            ok = export_pdf_via_libreoffice(out_docx, pdf_path)
            pdf_engine = "LibreOffice Headless"
        if ok:
            print(f"OK: Đã xuất PDF bằng {pdf_engine} tại {os.path.abspath(pdf_path)}")
            pdf_info = inspect_pdf_summary(pdf_path)
            if pdf_info:
                print(f"  - Tổng số trang PDF: {pdf_info['page_count']}")
                if pdf_info["blank_pages"]:
                    print(f"  [!] Cảnh báo trang trắng: {pdf_info['blank_pages']}")
        else:
            print("[!] Không tìm thấy Microsoft Word COM hoặc LibreOffice để xuất PDF; file .docx vẫn đã xuất hoàn tất.")


if __name__ == "__main__":
    main()
