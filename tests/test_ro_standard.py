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
    from docxclean.clean import pdf_export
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

    from docxclean.clean import pdf_export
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
    assert not any("Raport" in a for a in calls["args"])


def test_external_fields_are_locked_before_word(tmp_path):
    from docxclean.clean import pdf_export
    src = tmp_path / "campuri.docx"
    doc = Document()
    para = doc.add_paragraph()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), r' INCLUDEPICTURE "\\server\share\x.png" ')
    para._p.append(fld)
    toc = OxmlElement("w:fldSimple")
    toc.set(qn("w:instr"), ' TOC \\o "1-3" ')
    doc.add_paragraph()._p.append(toc)
    para3 = doc.add_paragraph()
    for xml_tag, attr in (("w:fldChar", "begin"), ("w:instrText", " LI"),
                          ("w:instrText", 'NK Excel.Sheet "C:\\a.xlsx" '),
                          ("w:fldChar", "end")):
        run = para3.add_run()
        el = OxmlElement(xml_tag)
        if xml_tag == "w:fldChar":
            el.set(qn("w:fldCharType"), attr)
        else:
            el.text = attr
        run._r.append(el)
    doc.save(src)
    # LINK împărțit în două instrText tot e recunoscut și blocat
    assert pdf_export._prepare_for_word(str(src)) == 2
    fields = list(Document(src).element.body.iter(qn("w:fldSimple")))
    assert fields[0].get(qn("w:fldLock")) == "1"
    assert fields[1].get(qn("w:fldLock")) is None


# --- verificarea conformității (de verificat manual) -------------------------

def _codes(issues):
    return [i["code"] for i in issues]


def test_compliance_finds_content_problems():
    import os

    from docx.shared import Mm

    from docxclean.clean.compliance import check_compliance
    icon = os.path.join(os.path.dirname(os.path.dirname(__file__)), "assets", "icon.png")
    doc = Document()
    doc.add_paragraph("Introducere", style="Heading 1")
    doc.add_paragraph("Tema e studiată în [1] și în [5].")
    doc.add_paragraph("Analiza", style="Heading 1")
    doc.add_paragraph("Detalii", style="Heading 3")             # sare peste nivelul 2
    doc.add_paragraph().add_run().add_picture(icon, width=Mm(20))
    doc.add_paragraph("Text după imagine, fără legendă.")
    doc.add_table(rows=1, cols=1)                              # fără „Tabelul N” deasupra
    doc.add_paragraph("Secțiune goală", style="Heading 2")
    doc.add_paragraph("Bibliografie", style="Heading 1")
    for source in ("Autor A. Carte.", "Autor B. Articol.", "Autor C. Site."):
        doc.add_paragraph(source)
    issues = check_compliance(doc)
    codes = _codes(issues)
    assert "heading_skip" in codes
    assert "figure_no_caption" in codes
    assert "table_no_title" in codes
    assert "empty_section" in codes
    uncited = next(i for i in issues if i["code"] == "uncited_sources")
    assert "[2], [3]" in uncited["message"]
    assert "[5]" in next(i for i in issues if i["code"] == "citation_without_source")["message"]
    assert any(i["code"] == "missing_part" and "Concluzii" in i["message"] for i in issues)


def test_compliance_clean_report_has_no_issues():
    from docxclean.clean.compliance import check_compliance
    doc = Document()
    doc.add_paragraph("Introducere", style="Heading 1")
    doc.add_paragraph("Conform surselor [1-2], tema e actuală (tabelul 1).")
    doc.add_paragraph("Tabelul 1. Date de test")
    doc.add_table(rows=1, cols=1)
    doc.add_paragraph("Concluzii", style="Heading 1")
    doc.add_paragraph("Rezultatele confirmă ipoteza.")
    doc.add_paragraph("Bibliografie", style="Heading 1")
    doc.add_paragraph("Autor A. Carte.")
    doc.add_paragraph("Autor B. Articol.")
    assert check_compliance(doc) == []


def test_external_linked_image_blocks_pdf_export(tmp_path):
    import pytest
    from docx.opc.constants import RELATIONSHIP_TYPE as RT

    from docxclean.clean import pdf_export
    src = tmp_path / "legat.docx"
    doc = Document()
    doc.part.relate_to(r"file://server/share/logo.png", RT.IMAGE, is_external=True)
    doc.save(src)
    with pytest.raises(ValueError, match="legate din afara"):
        pdf_export._prepare_for_word(str(src))


def test_captions_must_be_numbered_in_order_and_referenced():
    from docxclean.clean.compliance import check_compliance
    doc = Document()
    doc.add_paragraph("Rezultatele sunt în figura 1.1 și în tabelul 1.")
    doc.add_paragraph("Figura 1.1. Schema")
    doc.add_paragraph("Figura 1.3. Graficul")          # lipsește 1.2 și nu e pomenită
    doc.add_paragraph("Figura 2.1. Altă schemă")       # capitolul 2 începe de la 1: corect
    doc.add_paragraph("Tabelul 1. Date")
    doc.add_table(rows=1, cols=1)
    doc.add_paragraph("Figura 1.1 arată mai departe cum se leagă blocurile între ele, "
                      "iar textul acesta e un paragraf obișnuit, nu o legendă, pentru că e lung "
                      "și continuă cu explicații despre schemă și despre fiecare bloc al ei.")
    issues = {i["code"]: i["message"] for i in check_compliance(doc)}
    assert "după Figura 1.1 vine Figura 1.3" in issues["fig_numbering"]
    assert "1.3, 2.1" in issues["fig_not_referenced"]
    assert "tab_numbering" not in issues and "tab_not_referenced" not in issues


def test_long_quote_without_source_is_marked():
    from docxclean.check.finder import find_mistakes
    doc = Document()
    doc.add_paragraph("Autorul scrie: „educația este cheia dezvoltării oricărei societăți moderne "
                      "și a economiei ei” și trece mai departe.")
    doc.add_paragraph("Altul scrie: „educația este cheia dezvoltării oricărei societăți moderne "
                      "și a economiei ei” [3].")
    doc.add_paragraph("Scurt: „doar trei cuvinte aici”.")
    report = find_mistakes(doc, kinds=["copy"], fingerprint=False)
    quotes = [[m for m in p["marks"] if "citat" in m["message"]] for p in report["paragraphs"]]
    assert [len(q) for q in quotes] == [1, 0, 0]


def test_russian_work_needs_russian_parts_and_references():
    from docxclean.clean.compliance import check_compliance
    doc = Document()
    doc.add_heading("Введение", level=1)
    doc.add_paragraph("Схема показана на рис. 1.1, данные в таблице 1.")
    doc.add_heading("Глава 1. Анализ", level=1)
    doc.add_paragraph("Рисунок 1.1 – Схема")
    doc.add_paragraph("Рисунок 1.2 – График")
    doc.add_paragraph("Таблица 1 – Данные")
    doc.add_table(rows=1, cols=1)
    found = check_compliance(doc, "ru")
    issues = {i["code"]: i["message"] for i in found}
    missing = [i["message"] for i in found if i["code"] == "missing_part"]
    assert missing == ["Lipsește partea „Заключение”.", "Lipsește partea „Список литературы”."]
    assert "см. рис. 1.2" in issues["fig_not_referenced"]
    assert "tab_not_referenced" not in issues and "table_no_title" not in issues
