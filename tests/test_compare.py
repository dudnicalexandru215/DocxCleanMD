"""Comparare (lucrările grupei, două versiuni) și citirea .pdf / .pptx."""

import os

import pytest
from docx import Document
from docx.oxml.ns import qn

from docxclean.check.report import check_file, verdict_line
from docxclean.compare.similarity import (
    compare_group,
    compare_versions,
    render_group_html,
)
from docxclean.core.readers import _join_pdf_lines, open_document

TITLE = ("Colegiul Tehnic Feroviar din Bălți, lucrare de laborator numărul trei "
         "la disciplina baze de date, grupa BD-001")
COPIED = ("Normalizarea bazei de date reduce redundanța datelor și previne anomaliile "
          "de inserare, actualizare și ștergere din tabelele prost proiectate.")


def _docx(path, paragraphs):
    doc = Document()
    for text in paragraphs:
        doc.add_paragraph(text)
    doc.save(path)
    return str(path)


def _group(tmp_path):
    return [
        _docx(tmp_path / "ion.docx", [TITLE, COPIED, "Am ales forma normală trei pentru "
              "tabelul de comenzi cu dependențe tranzitive între client și oraș."]),
        # aceeași frază, dar cu majuscule și fără diacritice: tot copiere
        _docx(tmp_path / "ana.docx", [TITLE, COPIED.upper().replace("Ș", "S"),
              "Am pus indexuri pe cheile străine și am măsurat timpul interogărilor mele."]),
        _docx(tmp_path / "dan.docx", [TITLE, "Lucrarea descrie modelul entitate relație "
              "pentru o bibliotecă cu cititori, cărți și împrumuturi pe termen scurt."]),
        _docx(tmp_path / "eva.docx", [TITLE, "Tranzacțiile asigură atomicitatea operațiilor, "
              "iar nivelul de izolare influențează blocările din server."]),
    ]


def test_copied_paragraph_is_found_despite_case_and_diacritics(tmp_path):
    result = compare_group(_group(tmp_path))
    top = result["pairs"][0]
    names = {os.path.basename(top["a"]["path"]), os.path.basename(top["b"]["path"])}
    assert names == {"ion.docx", "ana.docx"}
    assert top["share"] >= 50


def test_text_shared_by_the_whole_group_is_not_counted(tmp_path):
    # foaia de titlu e la fel la toți: perechile fără alt text comun rămân la 0%
    result = compare_group(_group(tmp_path))
    assert result["ignored"] > 0
    others = [p for p in result["pairs"]
              if {os.path.basename(p["a"]["path"]), os.path.basename(p["b"]["path"])}
              != {"ion.docx", "ana.docx"}]
    assert all(p["share"] == 0 for p in others)


def test_group_report_highlights_common_text(tmp_path):
    page = render_group_html(compare_group(_group(tmp_path)))
    assert "<mark>" in page
    assert "nu cu internetul" in page


def test_unreadable_file_is_listed_not_fatal(tmp_path):
    paths = _group(tmp_path)[:2] + [str(tmp_path / "lipsa.docx")]
    result = compare_group(paths)
    assert len(result["docs"]) == 2
    assert result["errors"][0][0].endswith("lipsa.docx")


def _visible_text(doc):
    """Textul după „Acceptă toate modificările”: fără w:delText."""
    return "\n".join("".join(t.text for t in p.iter(qn("w:t")))
                     for p in doc.element.body.iter(qn("w:p")))


def _deleted_text(doc):
    return " ".join(t.text for t in doc.element.body.iter(qn("w:delText")))


def test_versions_become_word_revisions(tmp_path):
    old = _docx(tmp_path / "v1.docx", ["Introducere", "Baza are trei tabele: clienți și comenzi.",
                                       "Paragraf scos din versiunea nouă.", "Concluzie."])
    new = _docx(tmp_path / "v2.docx", ["Introducere", "Baza are patru tabele: clienți și comenzi.",
                                       "Concluzie.", "Paragraf adăugat."])
    result = compare_versions(old, new)
    doc = Document(result["path"])
    assert result["path"].endswith("v2_Comparare.docx")
    # acceptând reviziile se obține exact versiunea nouă
    assert _visible_text(doc).split("\n") == [
        "Introducere", "Baza are patru tabele: clienți și comenzi.", "", "Concluzie.",
        "Paragraf adăugat."]
    assert "trei" in _deleted_text(doc)
    assert "Paragraf scos din versiunea nouă." in _deleted_text(doc)
    ins = [el for el in doc.element.body.iter(qn("w:ins")) if el.getparent().tag == qn("w:p")]
    assert any("patru" in "".join(t.text for t in el.iter(qn("w:t"))) for el in ins)


def test_identical_versions_have_no_revisions(tmp_path):
    old = _docx(tmp_path / "a.docx", ["Unu.", "Doi."])
    new = _docx(tmp_path / "b.docx", ["Unu.", "Doi."])
    result = compare_versions(old, new)
    assert result["paragraphs"] == 0
    assert not list(Document(result["path"]).element.body.iter(qn("w:ins")))


def test_pdf_lines_are_joined_into_paragraphs():
    text = "Primul rând al unui\nparagraf lung cu cuvânt des-\npărțit.\nAl doilea paragraf.\n\nTitlu"
    assert _join_pdf_lines(text).split("\n\n") == [
        "Primul rând al unui paragraf lung cu cuvânt despărțit.", "Al doilea paragraf.", "Titlu"]


def _minimal_pdf(path, line):
    """PDF de o pagină cu un rând de text (fără Word, merge și în CI)."""
    stream = f"BT /F1 12 Tf 72 720 Td ({line}) Tj ET".encode()
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>",
            b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            b"/Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
            b"<< /Length %d >>stream\n" % len(stream) + stream + b"\nendstream",
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    out, offsets = b"%PDF-1.4\n", []
    for i, body in enumerate(objs, 1):
        offsets.append(len(out))
        out += b"%d 0 obj\n" % i + body + b"\nendobj\n"
    xref = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1)
    out += b"".join(b"%010d 00000 n \n" % o for o in offsets)
    out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objs) + 1, xref)
    path.write_bytes(out)
    return str(path)


def test_pdf_text_is_read_for_checking_only(tmp_path):
    pdf = _minimal_pdf(tmp_path / "lucrare.pdf", "In concluzie, baza de date are trei tabele.")
    doc = open_document(pdf, text_only=True)
    assert "baza de date are trei tabele" in doc.paragraphs[0].text
    with pytest.raises(ValueError, match="nu e suportat"):
        open_document(pdf)   # Curățarea nu primește pdf: formatarea s-ar pierde


def test_pptx_text_and_notes_are_checked(tmp_path):
    from pptx import Presentation
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Baze de date"
    slide.placeholders[1].text = "Normalizarea reduce redundanța."
    slide.notes_slide.notes_text_frame.text = "Notițe pentru vorbitor."
    path = tmp_path / "prez.pptx"
    prs.save(path)
    report = check_file(str(path))
    texts = [p["text"] for p in report["paragraphs"]]
    assert texts == ["Baze de date", "Normalizarea reduce redundanța.", "Notițe pentru vorbitor."]
    # amprenta .docx-ului nu are sens: documentul l-a făcut programul din prezentare
    assert report["verdict_code"] == "na"


def test_verdict_line_has_no_score():
    line = verdict_line({"verdict_code": "likely_programmatic", "total": 12})
    assert line == "Risc ridicat de text generat, 12 locuri marcate"
    assert verdict_line({"verdict_code": "none", "total": 1}).endswith("1 loc marcat")
    assert verdict_line({"verdict_code": "none", "total": 21}).endswith("21 de locuri marcate")
