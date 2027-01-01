"""
test_packaging_and_examples.py
==============================
Kiểm thử đóng gói phân phối (AI Web 7 file phẳng + AI Agent 8 file chuẩn),
chạy thực tế gói phẳng trong môi trường ép thiếu `python-docx`, cài đặt skill
bằng `install_skill.py`, và kiểm chứng bộ báo cáo mẫu trong `examples/`.
"""

import os
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "scripts"
EXAMPLES_DIR = ROOT / "examples"
for _p in (str(SCRIPTS_DIR), str(EXAMPLES_DIR)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from create_sample_report import create_pipeline_diagram, generate_sample_reports
from doc_analyzer import CanonicalStyleRegistry
from format_docx import audit_docx, inspect_docx
from install_skill import resolve_target_roots, sync_skill_to_root
from package_skill import AGENT_BUNDLE_FILES, WEB_BUNDLE_FILES, build_agent_bundle, build_web_bundle
from report_spec import W_NS


def _w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


class TestPackagingAndExamples(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix="docx_fmt_pkg_")
        self.tmp_dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_web_and_agent_bundles_and_flat_stdlib_execution(self):
        web_dir, web_zip = build_web_bundle(str(ROOT), str(self.tmp_dir / "dist"))
        agent_dir, agent_zip = build_agent_bundle(str(ROOT), str(self.tmp_dir / "dist"))

        self.assertEqual(len(list(web_dir.iterdir())), len(WEB_BUNDLE_FILES))
        self.assertTrue(web_zip.exists() and web_zip.stat().st_size > 1000)
        self.assertTrue(agent_zip.exists() and agent_zip.stat().st_size > 1000)

        with zipfile.ZipFile(agent_zip, "r") as zf:
            names = set(zf.namelist())
            for _, dst_rel in AGENT_BUNDLE_FILES:
                self.assertIn(f"docx-report-formatter/{dst_rel}", names)

        # Chạy gói phẳng AI Web với sys.modules['docx'] = None (mô phỏng sandbox không có python-docx)
        sample_raw = EXAMPLES_DIR / "bao_cao_mau_goc.docx"
        out_flat = self.tmp_dir / "flat_out.docx"
        py_code = (
            "import sys; sys.modules['docx'] = None; "
            f"sys.path.insert(0, {str(web_dir)!r}); "
            "import format_docx; "
            f"res = format_docx.reformat_docx({str(sample_raw)!r}, {str(out_flat)!r}, engine='auto'); "
            "assert res['engine'] == 'stdlib', res['engine']; "
            "assert res['audit']['passed'], res['audit']['issues']; "
            "assert res['audit']['update_fields_enabled']"
        )
        proc = subprocess.run([sys.executable, "-c", py_code], capture_output=True, text=True, check=False)
        self.assertEqual(proc.returncode, 0, f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")
        self.assertTrue(out_flat.exists())

    def test_install_skill_sync_and_stale_cleanup(self):
        fake_home = self.tmp_dir / "home"
        (fake_home / ".gemini" / "config").mkdir(parents=True)
        detected = resolve_target_roots("detected", home_dir=fake_home)
        self.assertEqual(len(detected), 1)

        stale_file = detected[0] / "docx-report-formatter" / "scripts" / "stdlib_fallback.py"
        stale_file.parent.mkdir(parents=True)
        stale_file.write_text("# stale v0.4.0", encoding="utf-8")

        dest = sync_skill_to_root(str(ROOT), detected[0])
        self.assertFalse(stale_file.exists())
        self.assertTrue((dest / "SKILL.md").exists())
        self.assertTrue((dest / "scripts" / "format_docx.py").exists())
        self.assertTrue((dest / "scripts" / "backend_stdlib.py").exists())
        self.assertTrue((dest / "references" / "vietnam-report-standards.md").exists())

        # Thực thi từ thư mục bên ngoài
        ext_out = self.tmp_dir / "ext_out.docx"
        proc = subprocess.run(
            [
                sys.executable,
                str(dest / "scripts" / "format_docx.py"),
                str(EXAMPLES_DIR / "bao_cao_mau_goc.docx"),
                "-o",
                str(ext_out),
            ],
            cwd=str(self.tmp_dir),
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(proc.returncode, 0, f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")
        self.assertTrue(audit_docx(str(ext_out))["passed"])

    def test_sample_report_generator_and_committed_golden_sample(self):
        # Ảnh dự phòng thuần Python không cần Pillow
        fb_png = create_pipeline_diagram(self.tmp_dir / "fb.png", use_pillow=False)
        self.assertTrue(fb_png.read_bytes().startswith(b"\x89PNG\r\n\x1a\n"))

        # Sinh lại mẫu trong thư mục tạm (trước Word COM -> update_fields_enabled phải True)
        res = generate_sample_reports(self.tmp_dir / "sample_out", export_pdf=False, verbose=False)
        self.assertTrue(res["stats"]["audit"]["passed"])
        self.assertTrue(res["stats"]["audit"]["update_fields_enabled"])
        self.assertEqual(res["stats"]["headings_promoted"], 13)

        # Kiểm chứng bộ file mẫu đang commit trong examples/ (đã được Word COM cập nhật TOC/TOF & xuất PDF)
        golden_docx = EXAMPLES_DIR / "bao_cao_mau_chuan.docx"
        golden_pdf = EXAMPLES_DIR / "bao_cao_mau_chuan.pdf"
        self.assertTrue(golden_docx.exists())
        self.assertTrue(golden_pdf.exists())

        audit = audit_docx(str(golden_docx))
        self.assertTrue(audit["passed"], audit["issues"])
        self.assertEqual(audit["headings"]["Heading 1"], 4)
        self.assertEqual(audit["headings"]["Heading 2"], 7)
        self.assertEqual(audit["headings"]["Heading 3"], 2)

        info = inspect_docx(str(golden_docx))
        self.assertEqual(len(info["sections"]), 4)
        self.assertEqual(info["sections"][1]["pg_num_type"], {"fmt": "lowerRoman", "start": 1})
        sec2_pg = info["sections"][2]["pg_num_type"]
        self.assertIsNotNone(sec2_pg)
        self.assertEqual(sec2_pg["start"], 1)
        self.assertIn(sec2_pg["fmt"], (None, "decimal"))
        self.assertEqual(info["sections"][3]["orientation"], "landscape")

        # Xác minh Heading 1 căn giữa, TOC phân cấp và TableofFigures chữ đứng
        with zipfile.ZipFile(golden_docx, "r") as zf:
            styles_xml = ET.fromstring(zf.read("word/styles.xml"))
            doc_xml = ET.fromstring(zf.read("word/document.xml"))
        reg = CanonicalStyleRegistry(styles_xml, W_NS)
        styles_by_id = {s.get(_w("styleId")): s for s in styles_xml.findall(_w("style"))}
        h1_st = styles_by_id[reg.style_id_for_canonical("heading 1")]
        self.assertEqual(h1_st.find(_w("pPr")).find(_w("jc")).get(_w("val")), "center")
        toc1_st = styles_by_id[reg.style_id_for_canonical("toc 1")]
        toc2_st = styles_by_id[reg.style_id_for_canonical("toc 2")]
        toc3_st = styles_by_id[reg.style_id_for_canonical("toc 3")]
        tof_st = styles_by_id[reg.style_id_for_canonical("table of figures")]
        self.assertIsNotNone(toc1_st.find(_w("rPr")).find(_w("b")))
        self.assertEqual(toc2_st.find(_w("pPr")).find(_w("ind")).get(_w("left")), "283")
        self.assertEqual(toc3_st.find(_w("pPr")).find(_w("ind")).get(_w("left")), "567")
        tof_rpr = tof_st.find(_w("rPr"))
        tof_i = tof_rpr.find(_w("i")) if tof_rpr is not None else None
        self.assertTrue(tof_i is None or tof_i.get(_w("val")) in ("0", "false"))

        # Kiểm tra PDF không có trang trắng (nếu có pypdf)
        try:
            from format_docx import inspect_pdf_summary
            pdf_info = inspect_pdf_summary(str(golden_pdf))
            if pdf_info:
                self.assertEqual(pdf_info["page_count"], 11)
                self.assertEqual(pdf_info["blank_pages"], [])
        except ImportError:
            pass


if __name__ == "__main__":
    unittest.main(verbosity=2)
