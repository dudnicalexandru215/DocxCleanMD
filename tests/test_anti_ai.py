"""Teste pentru urmele AI din lista „Признаки AI slop” v3 (My Identity,
secțiunea 1.4): fragmente de citare, linkuri marcate de asistent,
resturi de chat și șabloane necompletate."""
from docx import Document

import main as m
from docxclean.check.ai_traces import scan_ai_traces


def test_removes_glued_citeturn_markers():
    out = m.clean_text("Rezultatul a crescut citeturn0search1turn0news3 în 2024.", deep=True)
    assert "cite" not in out and "turn0" not in out
    assert out.startswith("Rezultatul a crescut") and out.endswith("în 2024.")


def test_removes_full_content_reference_form():
    out = m.clean_text("Text :contentReference[oaicite:0]{index=0} final.", deep=True)
    assert "contentReference" not in out and "index=0" not in out


def test_removes_attached_file_marker():
    assert "attached_file" not in m.clean_text("Vezi [attached_file:1] mai jos.", deep=True)


def test_strips_grok_referrer_from_link():
    new, removed = m._strip_ai_tracking_from_url("https://exemplu.md/a?id=3&referrer=grok.com")
    assert removed == 1 and new == "https://exemplu.md/a?id=3"


def test_keeps_normal_referrer():
    url = "https://exemplu.md/a?ref=facebook"
    assert m._strip_ai_tracking_from_url(url) == (url, 0)


def test_scan_reports_chat_residue_and_placeholders(tmp_path):
    path = tmp_path / "chat.docx"
    doc = Document()
    doc.add_paragraph("Introducere în tema lucrării.")
    doc.add_paragraph("Autor: [Numele tău], grupa [Your Group]")
    doc.add_paragraph("Sper că te ajută această structură.")
    doc.add_paragraph("Data predării: 2025-xx-xx")
    doc.save(path)
    rep = scan_ai_traces(str(path))
    found = rep["chat_residue"]["by_pattern"]
    assert rep["chat_residue"]["total"] >= 3
    assert any("șablon" in label for label in found)
    assert any("final de răspuns" in label for label in found)
    assert "RESTURI DE CHAT" in m.format_ai_scan_report(rep)


def test_scan_clean_document_has_no_chat_residue(tmp_path):
    path = tmp_path / "curat.docx"
    doc = Document()
    doc.add_paragraph("Bibliografia [1] și tabelul [2] sunt citate corect.")
    doc.save(path)
    assert scan_ai_traces(str(path))["chat_residue"]["total"] == 0
