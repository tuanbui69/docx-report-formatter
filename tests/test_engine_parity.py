"""
test_engine_parity.py
=====================
Hợp đồng kiểm thử đối xứng (Dual-Engine Parity Contract) giữa `backend_docx.py`
(`python-docx`/`lxml`) và `backend_stdlib.py` (thuần Python 0 phụ thuộc).

Mọi bộ dữ liệu kiểm thử đều chạy qua cả 2 engine và so sánh trực tiếp cấu trúc OOXML:
- JSON `inspect_docx` & `audit_docx` khớp nhau 100%
- Văn bản từng đoạn khớp ký tự-theo-ký tự 100%
- Số section, hướng trang, lề, khung bìa, `titlePg`, `pgNumType` khớp 100%
- Heading 1–4, căn lề, `pageBreakBefore`, TOC/TableofFigures/Caption styles khớp 100%
- Bảng dữ liệu (độ rộng, viền, căn lề ô, màu nền) và Header/Footer khớp 100%
"""

import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from doc_analyzer import CanonicalStyleRegistry, extract_paragraph_text, get_p_style_id
from format_docx import audit_docx, inspect_docx, reformat_docx
from report_spec import W_NS, apply_spec_overrides, get_preset


def _w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def _extract_parity_fingerprint(docx_path: Path) -> Dict[str, Any]:
    """Trích xuất dấu vân tay OOXML chuẩn hóa để so sánh 2 file đầu ra từ 2 engine."""
    info = inspect_docx(str(docx_path))
    audit = audit_docx(str(docx_path))
    info_cmp = {k: v for k, v in info.items() if k not in ("file", "engine")}

    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_root = ET.fromstring(zf.read("word/document.xml"))
        styles_root = ET.fromstring(zf.read("word/styles.xml"))
    reg = CanonicalStyleRegistry(styles_root, W_NS)
    body = doc_root.find(_w("body"))

    para_fp: List[Dict[str, Any]] = []
    for p in body.findall(_w("p")):
        pPr = p.find(_w("pPr"))
        jc_el = pPr.find(_w("jc")) if pPr is not None else None
        pbb = pPr.find(_w("pageBreakBefore")) is not None if pPr is not None else False
        sid = get_p_style_id(p, W_NS)
        para_fp.append({
            "text": extract_paragraph_text(p, W_NS),
            "canonical_style": reg.canonical_name_for_id(sid),
            "jc": jc_el.get(_w("val")) if jc_el is not None else None,
            "pbb": pbb,
        })

    tbl_fp: List[Dict[str, Any]] = []
    for tbl in body.findall(_w("tbl")):
        tblPr = tbl.find(_w("tblPr"))
        tblW = tblPr.find(_w("tblW")) if tblPr is not None else None
        bdr = tblPr.find(_w("tblBorders")) if tblPr is not None else None
        bdr_colors = (
            {side: bdr.find(_w(side)).get(_w("color")) for side in ("top", "left", "bottom", "right", "insideH", "insideV") if bdr.find(_w(side)) is not None}
            if bdr is not None
            else {}
        )
        grid_cols = [
            gc.get(_w("w"))
            for gc in (tbl.find(_w("tblGrid")).findall(_w("gridCol")) if tbl.find(_w("tblGrid")) is not None else [])
        ]
        tbl_fp.append({
            "tblW": tblW.get(_w("w")) if tblW is not None else None,
            "grid_cols": grid_cols,
            "bdr_colors": bdr_colors,
        })

    return {
        "inspect": info_cmp,
        "audit": audit,
        "paragraphs": para_fp,
        "tables": tbl_fp,
    }


class TestDualEngineParity(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix="docx_fmt_parity_")
        self.tmp_dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _assert_parity(self, input_path: Path, label: str, **reformat_kwargs):
        out_docx = self.tmp_dir / f"{label}_docx.docx"
        out_stdlib = self.tmp_dir / f"{label}_stdlib.docx"

        res_docx = reformat_docx(str(input_path), str(out_docx), engine="python-docx", **reformat_kwargs)
        res_stdlib = reformat_docx(str(input_path), str(out_stdlib), engine="stdlib", **reformat_kwargs)

        self.assertTrue(res_docx["audit"]["passed"], res_docx["audit"]["issues"])
        self.assertTrue(res_stdlib["audit"]["passed"], res_stdlib["audit"]["issues"])
        for stat_key in (
            "sections",
            "auto_section_splits",
            "headings_formatted",
            "headings_promoted",
            "section_page_breaks",
            "justified_splits",
            "captions_formatted",
            "images_resized",
            "tables_formatted",
            "layout_tables_preserved",
            "warnings",
        ):
            self.assertEqual(res_docx[stat_key], res_stdlib[stat_key], f"[{label}] lệch thống kê '{stat_key}'")

        fp_docx = _extract_parity_fingerprint(out_docx)
        fp_stdlib = _extract_parity_fingerprint(out_stdlib)
        self.assertEqual(fp_docx, fp_stdlib, f"[{label}] lệch dấu vân tay OOXML giữa 2 engine")

    def test_parity_on_raw_sample_report(self):
        raw_sample = ROOT / "examples" / "bao_cao_mau_goc.docx"
        self.assertTrue(raw_sample.exists())
        self._assert_parity(raw_sample, "sample_default")
        self._assert_parity(
            raw_sample,
            "sample_nd30",
            preset_obj=apply_spec_overrides(get_preset(), page_number_style="nd30", h1_align="left"),
        )
        self._assert_parity(
            raw_sample,
            "sample_thesis_no_break",
            preset_obj=apply_spec_overrides(get_preset(), page_number_style="thesis", section_page_break=False),
        )

    def test_parity_on_vietnamese_word_saved_sample(self):
        vn_sample = ROOT / "examples" / "bao_cao_mau_chuan.docx"
        self.assertTrue(vn_sample.exists())
        self._assert_parity(vn_sample, "vn_word_resaved")

    def test_parity_on_single_section_auto_split_with_cover_border(self):
        raw = self.tmp_dir / "real_1sec.docx"
        doc = docx.Document()
        p_t = doc.add_paragraph(style="Title")
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t.add_run("BÁO CÁO KỸ THUẬT DỰ ÁN")
        p_loc = doc.add_paragraph("Đà Nẵng, tháng 12 năm 2026")
        p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER

        p_ml = doc.add_paragraph()
        p_ml.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ml.add_run("MỤC LỤC").bold = True
        doc.add_paragraph("1. Giới thiệu .... 1")

        p_h1 = doc.add_paragraph()
        p_h1.add_run("1. Giới thiệu chung").bold = True
        doc.add_paragraph("Đoạn một.\nĐoạn hai cần tách.")
        p_h2 = doc.add_paragraph()
        p_h2.add_run("1.1. Phạm vi").bold = True
        p_h3 = doc.add_paragraph()
        p_h3.add_run("1.1.1. Chi tiết").bold = True
        p_h4 = doc.add_paragraph()
        p_h4.add_run("1.1.1.1. Tiểu mục").bold = True
        doc.add_paragraph("Bảng 1. Dữ liệu thử nghiệm.")
        tbl = doc.add_table(rows=2, cols=3, style="Table Grid")
        for r_i, row in enumerate([("STT", "Tên", "Điểm"), ("1", "Mẫu thử A", "9.5")]):
            for c_i, val in enumerate(row):
                tbl.cell(r_i, c_i).text = val
        doc.save(str(raw))

        spec = apply_spec_overrides(get_preset(), cover_border=True)
        self._assert_parity(raw, "real_1sec_autosplit", preset_obj=spec)


if __name__ == "__main__":
    unittest.main(verbosity=2)
