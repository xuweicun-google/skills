#!/usr/bin/env python3
"""Run installed tender_docx, or a complete adjacent source checkout."""

import importlib.util
import sys
from pathlib import Path

if importlib.util.find_spec("tender_docx") is None:
    root = Path(__file__).resolve().parents[3]
    if not (root / "tender_docx" / "cli.py").is_file():
        sys.stderr.write("请先在当前 Python 环境安装 tender-docx-tools。\n")
        raise SystemExit(2)
    sys.path.insert(0, str(root))

from tender_docx.cli import main

raise SystemExit(main())
