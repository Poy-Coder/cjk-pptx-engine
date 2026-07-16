"""
cjk-pptx-engine — CJK-aware text measurement for python-pptx.

Exact rendering measurement for Chinese text in PowerPoint presentations,
using real font files (PIL FreeType) to measure glyph widths and line
heights with font-metric precision.

Key exports:
    measure_h, wrap_lines, fit_size, clip_to_box  — measurement functions
    resolve_font, registry_report                 — font resolution
    safe_textbox                                  — drop-in overflow-proof textbox
    lint                                          — aesthetic checks
    audit                                         — overflow/bounds audit
"""

from .measure_engine import (
    measure_h, wrap_lines, fit_size, clip_to_box,
    resolve_font, registry_report,
)
from .aesthetic_lint import lint as aesthetic_lint
from .audit_pptx import audit as audit_pptx
from .helpers import safe_textbox

__version__ = "0.1.0"
