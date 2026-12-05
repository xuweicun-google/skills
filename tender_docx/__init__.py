"""Reusable local DOCX checks and revisions. No network or model calls."""

from .core import TenderError, check_docx, inspect_docx, modify_docx
from .generate import generate_docx

__version__ = "0.2.0"
__all__ = ["TenderError", "check_docx", "inspect_docx", "modify_docx", "generate_docx"]
