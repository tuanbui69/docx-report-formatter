"""
install_skill.py
================
Cài đặt hoặc đồng bộ skill `docx-report-formatter` (phiên bản chuẩn sạch không chứa
file test/dev) vào thư mục kỹ năng của các AI Agent trên máy hoặc vào một dự án cụ thể.

Hỗ trợ:
- antigravity : ~/.gemini/config/skills/docx-report-formatter
- claude      : ~/.claude/skills/docx-report-formatter
- codex       : ~/.codex/skills/docx-report-formatter
- cursor      : ~/.cursor/skills/docx-report-formatter
- agents      : ~/.agents/skills/docx-report-formatter

Cách dùng:
    py -3 scripts/install_skill.py --target antigravity
    py -3 scripts/install_skill.py --target detected
    py -3 scripts/install_skill.py --project D:\\DuAnCuaToi
"""

import argparse
import os
import shutil
import sys
from pathlib import Path
from typing import Dict, List, Optional

_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
if _THIS_DIR not in sys.path:
    sys.path.insert(0, _THIS_DIR)

from package_skill import AGENT_BUNDLE_FILES, SKILL_NAME


def get_global_agent_roots(home_dir: Optional[Path] = None) -> Dict[str, Path]:
    """Trả về đường dẫn thư mục skill toàn cục của các AI Agent phổ biến."""
    home = (home_dir or Path.home()).resolve()
    return {
        "antigravity": home / ".gemini" / "config" / "skills",
        "claude": home / ".claude" / "skills",
        "codex": home / ".codex" / "skills",
        "cursor": home / ".cursor" / "skills",
        "agents": home / ".agents" / "skills",
    }


def sync_skill_to_root(repo_root: str, skills_root: Path, dry_run: bool = False) -> Path:
    """Đồng bộ sạch bản skill chuẩn Agent vào <skills_root>/docx-report-formatter."""
    src_root = Path(repo_root).resolve()
    target_dir = skills_root.resolve() / SKILL_NAME

    if dry_run:
        return target_dir

    if target_dir.exists():
        shutil.rmtree(target_dir)
    target_dir.mkdir(parents=True, exist_ok=True)

    for src_rel, dst_rel in AGENT_BUNDLE_FILES:
        src = src_root / src_rel
        if not src.exists():
            raise FileNotFoundError(f"Thiếu file nguồn để cài đặt: {src}")
        dst = target_dir / dst_rel
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)

    return target_dir


def resolve_target_roots(
    target: str,
    project_dir: Optional[str] = None,
    custom_dir: Optional[str] = None,
    home_dir: Optional[Path] = None,
) -> List[Path]:
    """Xác định danh sách thư mục gốc cần cài đặt/đồng bộ."""
    if custom_dir:
        return [Path(custom_dir).resolve()]

    if project_dir:
        proj = Path(project_dir).resolve()
        if target == "claude":
            return [proj / ".claude" / "skills"]
        if target == "cursor":
            return [proj / ".cursor" / "skills"]
        return [proj / ".agents" / "skills"]

    roots = get_global_agent_roots(home_dir)
    if target == "all":
        return list(roots.values())
    if target == "detected":
        found = [p for p in roots.values() if p.exists() or p.parent.exists()]
        return found if found else [roots["agents"]]
    if target in roots:
        return [roots[target]]
    raise ValueError(f"Mục tiêu cài đặt không hợp lệ: '{target}'")


def main() -> None:
    repo_root = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(description="Cài đặt / đồng bộ skill cho các AI Agent.")
    parser.add_argument(
        "--target",
        choices=["detected", "antigravity", "claude", "codex", "cursor", "agents", "all"],
        default="detected",
        help="AI Agent đích (mặc định: detected — mọi thư mục skill đã có trên máy)",
    )
    parser.add_argument("--project", default=None, help="Cài đặt ở phạm vi dự án vào <project>/.agents/skills")
    parser.add_argument("--custom-dir", default=None, help="Đường dẫn thư mục skills tùy chọn")
    parser.add_argument("--dry-run", action="store_true", help="Chỉ liệt kê đường dẫn đích, không ghi file")
    args = parser.parse_args()

    roots = resolve_target_roots(
        target=args.target,
        project_dir=args.project,
        custom_dir=args.custom_dir,
    )
    for root in roots:
        dest = sync_skill_to_root(str(repo_root), root, dry_run=args.dry_run)
        prefix = "[DRY-RUN]" if args.dry_run else "OK"
        print(f"{prefix}: Đã đồng bộ skill tại {dest}")


if __name__ == "__main__":
    main()
