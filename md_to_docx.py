#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
md_to_docx — Quick launcher
============================
Double-click to convert all .md files in this folder to .docx.

If the ``markdown-to-docx`` package is not installed, this script
auto-installs it first, then runs the conversion.
"""

import sys
import subprocess
from pathlib import Path

# ── Auto-install if missing ──────────────────────────────────
try:
    from markdown_to_docx.cli import main
except ImportError:
    print("正在安装 markdown-to-docx 包...")
    subprocess.check_call(
        [sys.executable, '-m', 'pip', 'install', '--upgrade', 'markdown-to-docx']
    )
    print("安装完成！\n")
    from markdown_to_docx.cli import main

if __name__ == '__main__':
    sys.exit(main())
