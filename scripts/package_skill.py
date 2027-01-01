"""
package_skill.py
================
Đóng gói skill `docx-report-formatter` (v1.0.0) thành hai bản phân phối sạch
(không chứa .git, __pycache__, tests/):
1. Gói AI Web (7 file phẳng + .zip): 6 module Python + SKILL.md cho Gemini Web,
   ChatGPT Web, Claude Web.
2. Gói AI Agent (8 file chuẩn + .zip): SKILL.md + scripts/ (6 module) + references/
   cho Antigravity, Claude Code, Codex, Cursor, Claude.ai Custom Skill.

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

RUNTIME_MODULES: Tuple[str, ...] = (
    "report_spec.py",
    "doc_analyzer.py",
    "ooxml_audit.py",
    "backend_docx.py",
    "backend_stdlib.py",
    "format_docx.py",
)

WEB_BUNDLE_FILES: Tuple[Tuple[str, str], ...] = (
    ("SKILL.md", "SKILL.md"),
) + tuple((f"scripts/{mod}", mod) for mod in RUNTIME_MODULES)

AGENT_BUNDLE_FILES: Tuple[Tuple[str, str], ...] = (
    ("SKILL.md", "SKILL.md"),
) + tuple((f"scripts/{mod}", f"scripts/{mod}") for mod in RUNTIME_MODULES) + (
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
    """Tạo gói phẳng cho các AI bản web (Gemini Web, ChatGPT Web, Claude Web)."""
    root = Path(repo_root).resolve()
    out_dir = Path(out_root).resolve()
    return _write_bundle(
        root,
        out_dir / "web" / SKILL_NAME,
        out_dir / f"{SKILL_NAME}-web.zip",
        WEB_BUNDLE_FILES,
    )


def build_agent_bundle(repo_root: str, out_root: str) -> Tuple[Path, Path]:
    """Tạo gói chuẩn Agent Skills (SKILL.md + scripts/ + references/) cho AI Agent."""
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
