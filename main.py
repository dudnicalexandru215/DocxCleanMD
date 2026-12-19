#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DocxClean MD — Curățare documente Word generate cu AI sau python-docx.

- Interfață minimalistă (customtkinter, Dark Mode, 420x520 fix)
- Drag & Drop (tkinterdnd2) + click pentru selectare
- Protecție totală pentru imagini (w:drawing / w:pict)
- Curățare "AI slop" + XML
- Scanare AI fără modificări (scan_ai_traces) + curățare profundă: invizibile
  Unicode, text ascuns XML (vanish/alb/font mic), revizii acceptate, citări
  oaicite/turn, parametri utm AI în linkuri, proprietăți custom AI
- Standard academic Republica Moldova (A4, TNR 12pt, interlat 1.5,
  preseturi de margini — implicit Colegiul Tehnic Feroviar 30/10/20/20 mm,
  titluri H1/H2/H3, TOC, numerotare pagini, cod Courier New 10pt, limba ro-RO,
  generator de foaie de titlu)

Codul stă în pachetul docxclean/ (vezi README, „Structura proiectului”).
Acest fișier e punctul de intrare (python main.py, PyInstaller) și păstrează
numele vechi „main.<funcție>” folosite de scripturile din tests/.
"""

from docxclean.check.ai_traces import (  # noqa: F401
    _strip_ai_tracking_from_url,
    format_ai_scan_report,
    scan_ai_traces,
)
from docxclean.clean.pipeline import (  # noqa: F401
    _output_candidates,
    process_document,
    process_document_with_stats,
    save_document,
)
from docxclean.clean.rm_standard import _add_page_numbers, _run_font_name  # noqa: F401
from docxclean.clean.title_page import apply_title_page, doc_has_title_page  # noqa: F401
from docxclean.core.config import MARGIN_PRESETS, __version__, load_config  # noqa: F401
from docxclean.core.text_clean import clean_text  # noqa: F401
from docxclean.core.xml_utils import _run_has_image, iter_all_paragraphs  # noqa: F401
from docxclean.gui import DocxCleanApp, main

__all__ = ["DocxCleanApp", "main"]

if __name__ == "__main__":
    main()
