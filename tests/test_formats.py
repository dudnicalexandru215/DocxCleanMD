"""Formatele noi pentru Verificare și Comparare: din fiecare iese textul, cu titluri și cod."""

import json
import os
import zipfile

import pytest

from docxclean.clean.rm_standard import _para_is_code, heading_level
from docxclean.core import formats, ocr
from docxclean.core.readers import CHECK_EXTS, open_document

ODF_TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
ODF_OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"


def _texts(doc):
    return [p.text for p in doc.paragraphs if p.text.strip()]


def _zip(path, members):
    with zipfile.ZipFile(path, "w") as z:
        for name, data in members.items():
            z.writestr(name, data)
    return str(path)


def _odf(path, body):
    content = (f'<office:document-content xmlns:office="{ODF_OFFICE}" xmlns:text="{ODF_TEXT}">'
               f"<office:body><office:text>{body}</office:text></office:body>"
               "</office:document-content>")
    return _zip(path, {"mimetype": "application/vnd.oasis.opendocument.text",
                       "content.xml": content})


def test_odt_is_read_without_word(tmp_path):
    path = _odf(tmp_path / "w.odt", '<text:h text:outline-level="1">Introducere</text:h>'
                '<text:p>Rețelele<text:s text:c="2"/>de calculatoare.</text:p>'
                "<text:list><text:list-item><text:p>primul punct</text:p></text:list-item></text:list>")
    doc = open_document(path, text_only=True)
    assert _texts(doc) == ["Introducere", "Rețelele de calculatoare.", "primul punct"]
    assert heading_level(doc.paragraphs[0]) == 1


def test_html_keeps_headings_and_code_and_drops_scripts(tmp_path):
    page = tmp_path / "w.html"
    page.write_text("<html><head><title>x</title><script>var a=1;</script></head><body>"
                    "<h2>Capitolul 1</h2><p>Un paragraf <b>cu</b> text.</p>"
                    "<pre>print('salut')\nx = 2</pre><ul><li>unu</li><li>doi</li></ul></body></html>",
                    encoding="utf-8")
    doc = open_document(str(page), text_only=True)
    assert _texts(doc) == ["Capitolul 1", "Un paragraf cu text.", "print('salut')", "x = 2",
                           "unu", "doi"]
    assert _para_is_code(doc.paragraphs[2]) and not _para_is_code(doc.paragraphs[1])


def test_epub_follows_the_spine(tmp_path):
    container = ('<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles>'
                 '<rootfile full-path="OEBPS/book.opf"/></rootfiles></container>')
    opf = ('<package xmlns="http://www.idpf.org/2007/opf"><manifest>'
           '<item id="b" href="b.xhtml"/><item id="a" href="a.xhtml"/></manifest>'
           '<spine><itemref idref="a"/><itemref idref="b"/></spine></package>')
    path = _zip(tmp_path / "c.epub", {"META-INF/container.xml": container, "OEBPS/book.opf": opf,
                                      "OEBPS/a.xhtml": "<p>Primul capitol.</p>",
                                      "OEBPS/b.xhtml": "<p>Al doilea capitol.</p>"})
    assert _texts(open_document(path, text_only=True)) == ["Primul capitol.", "Al doilea capitol."]


def test_notebook_markdown_is_text_and_code_is_code(tmp_path):
    nb = {"cells": [{"cell_type": "markdown", "source": ["# Analiza datelor\n", "Text despre date."]},
                    {"cell_type": "code", "source": "import pandas as pd", "outputs": [{"text": "x"}]}]}
    path = tmp_path / "lab.ipynb"
    path.write_text(json.dumps(nb), encoding="utf-8")
    doc = open_document(str(path), text_only=True)
    assert _texts(doc) == ["Analiza datelor", "Text despre date.", "import pandas as pd"]
    assert _para_is_code(doc.paragraphs[-1])


def test_latex_loses_commands_but_keeps_sections(tmp_path):
    path = tmp_path / "w.tex"
    path.write_text("\\documentclass{article}\\begin{document}\n\\section{Introducere}\n"
                    "Text cu \\textbf{bold} și \\cite{knuth} % comentariu\n\n"
                    "\\begin{verbatim}\nint x = 1;\n\\end{verbatim}\n\\end{document}",
                    encoding="utf-8")
    assert _texts(open_document(str(path), text_only=True)) == [
        "Introducere", "Text cu bold și", "int x = 1;"]


def test_project_zip_skips_libraries_and_keeps_file_names(tmp_path):
    path = _zip(tmp_path / "proiect.zip", {
        "app/main.py": "def main():\n    return 1\n",
        "app/node_modules/lib/index.js": "module.exports = 1",
        "app/README.md": "Proiectul meu de laborator.",
        "app/logo.png": b"\x89PNG"})
    texts = _texts(open_document(path, text_only=True))
    assert texts == ["app/README.md", "Proiectul meu de laborator.", "app/main.py",
                     "def main():", "    return 1"]


def test_source_file_is_a_code_block(tmp_path):
    path = tmp_path / "Program.cs"
    path.write_text("class Program { static void Main() {} }", encoding="utf-8")
    doc = open_document(str(path), text_only=True)
    assert _texts(doc) == ["Program.cs", "class Program { static void Main() {} }"]
    assert ".cs" in CHECK_EXTS and ".zip" in CHECK_EXTS


def test_archive_limits_stop_zip_bombs(tmp_path, monkeypatch):
    monkeypatch.setattr(formats, "MAX_UNPACKED", 100)
    path = _zip(tmp_path / "mare.zip", {"a.py": "x" * 500})
    with pytest.raises(ValueError, match="prea mare"):
        open_document(path, text_only=True)


def test_pptx_text_without_python_pptx(tmp_path):
    from pptx import Presentation
    prs = Presentation()
    for title in ("Primul diapozitiv", "Al doilea"):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = title
    path = str(tmp_path / "p.pptx")
    prs.save(path)
    assert formats.pptx_text_from_zip(path) == "Primul diapozitiv\n\nAl doilea"


def test_images_without_tesseract_say_what_to_install(tmp_path, monkeypatch):
    monkeypatch.setattr(ocr, "tesseract_exe", lambda: None)
    path = tmp_path / "scan.png"
    path.write_bytes(b"\x89PNG\r\n")
    with pytest.raises(ValueError, match="Tesseract"):
        open_document(str(path), text_only=True)


def test_own_reports_are_not_student_works(tmp_path):
    from docxclean.workspace.groups import documents
    for name in ("lucrare.html", "lucrare_Verificare.html", "Comparare_grup_2.html",
                 "lucrare_Curat.docx", "lucrare.docx"):
        (tmp_path / name).write_bytes(b"x")
    names = sorted(os.path.basename(p) for p in documents(str(tmp_path)))
    assert names == ["lucrare.docx", "lucrare.html"]


def test_ocr_uses_only_installed_languages(tmp_path, monkeypatch):
    calls = []

    def fake_run(args, timeout=0):
        calls.append(args)
        return "List of languages:\neng\nron\n" if "--list-langs" in args else "Text recunoscut"

    monkeypatch.setattr(ocr, "tesseract_exe", lambda: "tesseract")
    monkeypatch.setattr(ocr, "_run", fake_run)
    assert ocr.image_text([str(tmp_path / "a.png")]) == "Text recunoscut"
    assert calls[-1][-2:] == ["-l", "ron+eng"]


def test_scanned_pdf_without_tesseract_explains(tmp_path, monkeypatch):
    from pypdf import PdfWriter
    monkeypatch.setattr(ocr, "tesseract_exe", lambda: None)
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=200)
    path = str(tmp_path / "scan.pdf")
    with open(path, "wb") as f:
        writer.write(f)
    with pytest.raises(ValueError, match="scanat ca imagine.*Tesseract"):
        open_document(path, text_only=True)


def test_odt_space_count_from_file_is_not_trusted(tmp_path):
    path = _odf(tmp_path / "s.odt", '<text:p>a<text:s text:c="999999999"/>b</text:p>')
    assert _texts(open_document(path, text_only=True)) == ["a b"]


def test_epub_repeating_one_chapter_is_read_once(tmp_path):
    container = ('<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles>'
                 '<rootfile full-path="book.opf"/></rootfiles></container>')
    opf = ('<package xmlns="http://www.idpf.org/2007/opf"><manifest><item id="a" href="a.xhtml"/>'
           "</manifest><spine>" + '<itemref idref="a"/>' * 5000 + "</spine></package>")
    path = _zip(tmp_path / "r.epub", {"META-INF/container.xml": container, "book.opf": opf,
                                      "a.xhtml": "<p>Un capitol.</p>"})
    assert _texts(open_document(path, text_only=True)) == ["Un capitol."]


def test_latex_without_end_is_plain_text_and_fast(tmp_path):
    path = tmp_path / "rupt.tex"
    path.write_text("Început.\n\n" + "\\begin{verbatim} x\n" * 20000, encoding="utf-8")
    texts = _texts(open_document(str(path), text_only=True))
    assert texts[0] == "Început."


def test_huge_html_is_refused(tmp_path, monkeypatch):
    monkeypatch.setattr(formats, "MAX_TEXT_FILE", 50)
    path = tmp_path / "mare.html"
    path.write_text("<p>" + "x" * 100 + "</p>", encoding="utf-8")
    with pytest.raises(ValueError, match="prea mare"):
        open_document(str(path), text_only=True)


def test_latex_many_code_blocks_are_all_code(tmp_path):
    path = tmp_path / "multe.tex"
    path.write_text("\n".join(f"\\begin{{verbatim}}\nx{i}\n\\end{{verbatim}}" for i in range(3000)),
                    encoding="utf-8")
    texts = _texts(open_document(str(path), text_only=True))
    assert len(texts) == 3000 and texts[-1] == "x2999"
