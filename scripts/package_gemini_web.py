"""
package_gemini_web.py
=====================
Wrapper tương thích ngược gọi sang package_skill.py để xuất gói phẳng cho AI Web.
"""

from pathlib import Path
from typing import Tuple

from package_skill import AGENT_BUNDLE_FILES, SKILL_NAME, WEB_BUNDLE_FILES, build_web_bundle, main

BUNDLE_NAME = SKILL_NAME
BUNDLE_FILES = WEB_BUNDLE_FILES


def build_gemini_web_bundle(repo_root: str, out_root: str) -> Tuple[Path, Path]:
    """Tạo gói 5 file phẳng cho Gemini Web / AI Web."""
    return build_web_bundle(repo_root, out_root)


__all__ = [
    "AGENT_BUNDLE_FILES",
    "BUNDLE_FILES",
    "BUNDLE_NAME",
    "WEB_BUNDLE_FILES",
    "build_gemini_web_bundle",
    "build_web_bundle",
    "main",
]

if __name__ == "__main__":
    main()
