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


def test_pdf_export_without_word_gives_clear_message(tmp_path, monkeypatch):
    from docxclean import pdf_export
    monkeypatch.setattr(pdf_export, "word_available", lambda: False)
    src = tmp_path / "doc.docx"
    Document().save(src)
    try:
        pdf_export.export_pdf(str(src))
    except ValueError as e:
        assert "Microsoft Word" in str(e)
    else:
        raise AssertionError("fără Word exportul trebuie să dea o eroare clară")


def test_pdf_path_with_quotes_goes_through_environment(tmp_path, monkeypatch):
    """Numele fișierului nu ajunge în textul comenzii PowerShell."""
    import subprocess

    from docxclean import pdf_export
    src = tmp_path / "Raport 'final'.docx"
    Document().save(src)
    calls = {}

    def fake_run(args, env, **_kw):
        calls["args"], calls["env"] = args, env
        open(env["DCX_PDF"], "wb").close()   # Word ar crea PDF-ul
        return subprocess.CompletedProcess(args, 0, "", "")

    monkeypatch.setattr(pdf_export, "word_available", lambda: True)
    monkeypatch.setattr(pdf_export.subprocess, "run", fake_run)
    pdf = pdf_export.export_pdf(str(src))
    assert pdf.endswith("Raport 'final'.pdf")
    assert calls["env"]["DCX_SRC"].endswith("Raport 'final'.docx")
    assert not any("final" in a for a in calls["args"])


def test_external_fields_are_locked_before_word(tmp_path):
    from docxclean import pdf_export
    src = tmp_path / "campuri.docx"
    doc = Document()
    para = doc.add_paragraph()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), r' INCLUDEPICTURE "\\server\share\x.png" ')
    para._p.append(fld)
    toc = OxmlElement("w:fldSimple")
    toc.set(qn("w:instr"), ' TOC \\o "1-3" ')
    doc.add_paragraph()._p.append(toc)
    doc.save(src)
    assert pdf_export._prepare_for_word(str(src)) == 1
    fields = list(Document(src).element.body.iter(qn("w:fldSimple")))
    assert fields[0].get(qn("w:fldLock")) == "1"
    assert fields[1].get(qn("w:fldLock")) is None
