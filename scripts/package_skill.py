"""
package_skill.py
================
Đóng gói skill `docx-report-formatter` thành hai bản phân phối sạch (không chứa
.git, __pycache__, tests/):
1. Gói AI Web (5 file phẳng + .zip): tối ưu cho Gemini Web, ChatGPT Web, Claude Web.
2. Gói AI Agent (cấu trúc chuẩn SKILL.md + scripts/ + references/ + .zip):
   phù hợp cho Claude.ai Custom Skill, Antigravity, Claude Code, Codex, Cursor.

Cách dùng:
    py -3 scripts/package_skill.py
    python3 scripts/package_skill.py --mode web --out-dir dist
"""

import argparse
import os
import shutil
import zipfile
from pathlib import Path
from typing import Sequence, Tuple

SKILL_NAME = "docx-report-formatter"

WEB_BUNDLE_FILES: Tuple[Tuple[str, str], ...] = (
    ("SKILL.md", "SKILL.md"),
    ("scripts/format_docx.py", "format_docx.py"),
    ("scripts/docx_helpers.py", "docx_helpers.py"),
    ("scripts/report_presets.py", "report_presets.py"),
    ("scripts/stdlib_fallback.py", "stdlib_fallback.py"),
)

AGENT_BUNDLE_FILES: Tuple[Tuple[str, str], ...] = (
    ("SKILL.md", "SKILL.md"),
    ("scripts/format_docx.py", "scripts/format_docx.py"),
    ("scripts/docx_helpers.py", "scripts/docx_helpers.py"),
    ("scripts/report_presets.py", "scripts/report_presets.py"),
    ("scripts/stdlib_fallback.py", "scripts/stdlib_fallback.py"),
    ("scripts/reformat_report.py", "scripts/reformat_report.py"),
    ("references/vietnam-report-standards.md", "references/vietnam-report-standards.md"),
)


def _write_bundle(
    repo_root: Path,
    bundle_dir: Path,
    zip_path: Path,
    file_specs: Sequence[Tuple[str, str]],
) -> Tuple[Path, Path]:
    if bundle_dir.exists():
        shutil.rmtree(bundle_dir)
    bundle_dir.mkdir(parents=True, exist_ok=True)

    for src_rel, dst_rel in file_specs:
        src = repo_root / src_rel
        if not src.exists():
            raise FileNotFoundError(f"Thiếu file nguồn cần đóng gói: {src}")
        dst = bundle_dir / dst_rel
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)

    zip_path.parent.mkdir(parents=True, exist_ok=True)
    if zip_path.exists():
        zip_path.unlink()
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for _, dst_rel in file_specs:
            zf.write(bundle_dir / dst_rel, arcname=f"{SKILL_NAME}/{dst_rel}")

    return bundle_dir, zip_path


def build_web_bundle(repo_root: str, out_root: str) -> Tuple[Path, Path]:
    """Tạo gói 5 file phẳng cho các AI bản web (Gemini Web, ChatGPT Web, Claude Web)."""
    root = Path(repo_root).resolve()
    out_dir = Path(out_root).resolve()
    return _write_bundle(
        root,
        out_dir / "web" / SKILL_NAME,
        out_dir / f"{SKILL_NAME}-web.zip",
        WEB_BUNDLE_FILES,
    )


def build_agent_bundle(repo_root: str, out_root: str) -> Tuple[Path, Path]:
    """Tạo gói chuẩn Agent Skills (SKILL.md + scripts/ + references/) cho AI Agent & Claude Skill."""
    root = Path(repo_root).resolve()
    out_dir = Path(out_root).resolve()
    return _write_bundle(
        root,
        out_dir / "agent" / SKILL_NAME,
        out_dir / f"{SKILL_NAME}-agent.zip",
        AGENT_BUNDLE_FILES,
    )


def main() -> None:
    repo_root = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(description="Đóng gói skill cho AI Web và AI Agent.")
    parser.add_argument(
        "--mode",
        choices=["all", "web", "agent"],
        default="all",
        help="Loại gói cần xuất (mặc định: all)",
    )
    parser.add_argument(
        "--out-dir",
        default=str(repo_root / "dist"),
        help="Thư mục đích chứa gói xuất (mặc định: dist/)",
    )
    args = parser.parse_args()

    if args.mode in ("all", "web"):
        web_dir, web_zip = build_web_bundle(str(repo_root), args.out_dir)
        web_files = sorted(p.name for p in web_dir.iterdir())
        print(f"OK [AI Web - {len(web_files)} file phẳng]: {web_dir}")
        for fname in web_files:
            print(f"  - {fname}")
        print(f"OK [AI Web ZIP]: {web_zip} ({os.path.getsize(web_zip)} bytes)")

    if args.mode in ("all", "agent"):
        agent_dir, agent_zip = build_agent_bundle(str(repo_root), args.out_dir)
        agent_files = sorted(
            p.relative_to(agent_dir).as_posix() for p in agent_dir.rglob("*") if p.is_file()
        )
        print(f"OK [AI Agent - {len(agent_files)} file chuẩn]: {agent_dir}")
        for rel in agent_files:
            print(f"  - {rel}")
        print(f"OK [AI Agent ZIP]: {agent_zip} ({os.path.getsize(agent_zip)} bytes)")


if __name__ == "__main__":
    main()
