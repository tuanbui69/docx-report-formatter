"""
reformat_report.py
==================
Wrapper tương thích ngược trỏ sang format_docx.py.
Sử dụng trực tiếp format_docx.py cho đầy đủ các tùy chọn mới (--inspect,
--font, --size, --margins, --indent, --section-page-break, --no-section-page-break,
--monochrome, --keep-hf, --no-header, --no-footer, --page-number-style,
--page-number-pos, --page-number-format, --frontmatter-roman, --no-frontmatter-roman,
--page-start-section, --force-page-numbers, --engine, --pdf).
"""

import os
import sys

_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
if _THIS_DIR not in sys.path:
    sys.path.insert(0, _THIS_DIR)

from format_docx import audit_docx, inspect_docx, main, reformat_docx

__all__ = ["audit_docx", "inspect_docx", "reformat_docx", "main"]

if __name__ == "__main__":
    main()
