"""Teste pentru completările standardului RM: diacritice ș/ț, verificarea
conformității și exportul PDF."""
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

import main as m


def _lang(run, value):
    rpr = run._r.get_or_add_rPr()
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), value)
    rpr.append(lang)


def test_cedilla_replaced_with_comma_everywhere(tmp_path):
    src = tmp_path / "sedila.docx"
    doc = Document()
    doc.add_paragraph("Introducere", style="Heading 1")
    doc.add_paragraph("Ştiinţa şi tehnica în ţară")
    doc.sections[0].header.paragraphs[0].add_run("Colegiul din Bălţi")
    doc.save(src)
    stats = {}
    out = m.process_document(str(src), do_ai=False, do_rm=True, add_toc=False,
                             preset="ctf", stats=stats)
    res = Document(out)
    body = "\n".join(p.text for p in res.paragraphs)
    assert "Știința și tehnica în țară" in body
    assert "Bălți" in res.sections[0].header.paragraphs[0].text
    assert not any(ch in body for ch in "şţŞŢ")
    assert stats["rm"]["diacritics"] == 5


def test_turkish_text_keeps_cedilla(tmp_path):
    src = tmp_path / "turca.docx"
    doc = Document()
    para = doc.add_paragraph("Orașul ")
    _lang(para.add_run("Kuşadası"), "tr-TR")
    doc.save(src)
    out = m.process_document(str(src), do_ai=False, do_rm=True, add_toc=False, preset="ctf")
    assert "Kuşadası" in "\n".join(p.text for p in Document(out).paragraphs)
