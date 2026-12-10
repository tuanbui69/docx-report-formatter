"""
export_and_verify.py
====================
Kiểm tra cấu trúc kỹ thuật của file báo cáo .docx, cập nhật Mục lục & trường động
qua Microsoft Word COM (Windows) hoặc LibreOffice, xuất sang PDF và kiểm tra kết quả.

Cách dùng:
    py export_and_verify.py report.docx
    py export_and_verify.py report.docx --pdf out/report.pdf --no-update-docx
"""

import argparse
import os
import shutil
import subprocess
import sys
from typing import Any, Dict, List, Optional

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


def audit_docx(docx_path: str) -> Dict[str, Any]:
    """Kiểm tra các lỗi kỹ thuật thường gặp trong file .docx."""
    doc = docx.Document(docx_path)
    issues: List[str] = []

    sections_info = []
    min_printable_dxa = None
    for idx, sec in enumerate(doc.sections):
        pw_cm = round((sec.page_width or 0) * 2.54 / 914400.0, 2)
        ph_cm = round((sec.page_height or 0) * 2.54 / 914400.0, 2)
        ml_cm = round((sec.left_margin or 0) * 2.54 / 914400.0, 2)
        mr_cm = round((sec.right_margin or 0) * 2.54 / 914400.0, 2)
        printable_cm = round(pw_cm - ml_cm - mr_cm, 2)
        printable_dxa = int(round(printable_cm * 1440.0 / 2.54))
        if min_printable_dxa is None or printable_dxa < min_printable_dxa:
            min_printable_dxa = printable_dxa
        sections_info.append({
            "section": idx,
            "page_cm": f"{pw_cm}x{ph_cm}",
            "printable_cm": printable_cm,
        })

    # Kiểm tra Justification Invariant
    justify_newlines = 0
    heading_counts = {"Heading 1": 0, "Heading 2": 0, "Heading 3": 0}
    oversized_images = 0

    max_emu = int(round((sections_info[-1]["printable_cm"] if sections_info else 16.0) * 360000))
    for p in doc.paragraphs:
        sname = p.style.name if p.style else ""
        if sname in heading_counts:
            heading_counts[sname] += 1
        if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
            has_br = any(
                br.get(qn("w:type")) in (None, "textWrapping")
                for br in p._p.findall(".//" + qn("w:br"))
            )
            if "\n" in p.text or has_br:
                justify_newlines += 1
        for ext in p._p.findall(".//" + qn("wp:extent")):
            try:
                cx = int(ext.get("cx", "0"))
                if cx > max_emu + 18000:  # dung sai 0.05 cm
                    oversized_images += 1
            except ValueError:
                pass

    if justify_newlines > 0:
        issues.append(f"Có {justify_newlines} đoạn văn căn đều (JUSTIFY) chứa ngắt dòng mềm (\\n hoặc <w:br/>).")
    if oversized_images > 0:
        issues.append(f"Có {oversized_images} hình ảnh vượt quá bề rộng vùng in.")

    # Kiểm tra tràn bảng
    overflow_tables = 0
    for tbl in doc.tables:
        tblPr = tbl._tbl.tblPr
        tblW = tblPr.find(qn("w:tblW")) if tblPr is not None else None
        if tblW is not None and tblW.get(qn("w:type")) == "dxa" and min_printable_dxa:
            try:
                w_dxa = int(tblW.get(qn("w:w"), "0"))
                if w_dxa > min_printable_dxa + 60:
                    overflow_tables += 1
            except ValueError:
                pass
    if overflow_tables > 0:
        issues.append(f"Có {overflow_tables} bảng có bề rộng vượt quá vùng in khả dụng.")

    return {
        "sections": sections_info,
        "headings": heading_counts,
        "tables_total": len(doc.tables),
        "issues": issues,
        "passed": len(issues) == 0,
    }


def _ps_escape(path: str) -> str:
    return path.replace("'", "''")


def export_pdf_via_word_com(docx_path: str, pdf_path: str, update_docx: bool = True) -> bool:
    """Dùng Microsoft Word COM (Windows) để cập nhật TOC/Fields và xuất PDF vector chuẩn."""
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
    """Fallback xuất PDF bằng LibreOffice headless nếu không có Word COM."""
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
    """Đọc số trang và tóm tắt đầu mỗi trang PDF (nếu có pypdf)."""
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


def main() -> None:
    parser = argparse.ArgumentParser(description="Kiểm tra file .docx, cập nhật TOC/Fields và xuất PDF.")
    parser.add_argument("input", help="Đường dẫn file .docx cần kiểm tra và xuất PDF")
    parser.add_argument("--pdf", default=None, help="Đường dẫn file .pdf đầu ra (mặc định cùng thư mục)")
    parser.add_argument("--no-pdf", action="store_true", help="Chỉ kiểm tra cấu trúc .docx, không xuất PDF")
    parser.add_argument("--no-update-docx", action="store_true", help="Không lưu lại bản .docx sau khi Word cập nhật TOC")
    args = parser.parse_args()

    in_abs = os.path.abspath(args.input)
    if not os.path.exists(in_abs):
        raise FileNotFoundError(f"Không tìm thấy file: {in_abs}")

    audit = audit_docx(in_abs)
    print("=== KIỂM TRA CẤU TRÚC DOCX ===")
    print(f"File: {in_abs}")
    print(f"Sections: {audit['sections']}")
    print(f"Headings: {audit['headings']}, Tables: {audit['tables_total']}")
    if audit["issues"]:
        print("Cảnh báo:")
        for issue in audit["issues"]:
            print(f"  [!] {issue}")
    else:
        print("Cấu trúc DOCX: ĐẠT (không phát hiện lỗi tràn lề / giãn chữ / tràn bảng).")

    if args.no_pdf:
        return

    pdf_path = args.pdf or (os.path.splitext(in_abs)[0] + ".pdf")
    ok = export_pdf_via_word_com(in_abs, pdf_path, update_docx=not args.no_update_docx)
    engine = "Microsoft Word COM"
    if not ok:
        ok = export_pdf_via_libreoffice(in_abs, pdf_path)
        engine = "LibreOffice Headless"

    if not ok:
        print("[!] Không thể xuất PDF (không tìm thấy Microsoft Word COM hoặc LibreOffice).")
        sys.exit(2)

    print(f"OK: Đã xuất PDF bằng {engine} tại {os.path.abspath(pdf_path)}")
    pdf_info = inspect_pdf_summary(pdf_path)
    if pdf_info:
        print(f"Tổng số trang PDF: {pdf_info['page_count']}")
        if pdf_info["blank_pages"]:
            print(f"  [!] Cảnh báo trang trắng phát hiện tại trang: {pdf_info['blank_pages']}")
        for p in pdf_info["pages"]:
            print(f"  Trang {p['page']}: {p['preview']}")


if __name__ == "__main__":
    main()
