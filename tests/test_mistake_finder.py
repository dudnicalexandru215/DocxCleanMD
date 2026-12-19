"""Mistake-Finder, procesarea unui folder și verificarea versiunii noi."""
import os
import shutil
import urllib.error

from docx import Document
from docx.shared import Pt

from docxclean.check.finder import find_mistakes
from docxclean.check.report import annotate_docx, check_file, render_html
from docxclean.clean.pipeline import expand_docx_paths
from docxclean.updates import newer_release, version_tuple

INPUTS = os.path.join(os.path.dirname(__file__), "01_intrari")


def _marks(report):
    return [(p["text"][m["start"]:m["end"]], m["kind"], m["message"])
            for p in report["paragraphs"] for m in p["marks"]]


def _doc(*texts):
    doc = Document()
    for t in texts:
        doc.add_paragraph(t)
    return doc


def test_finds_ai_traces_typos_and_copy_signs_in_ai_sample():
    report = find_mistakes(Document(os.path.join(INPUTS, "01_referat_ai.docx")))
    kinds = {kind for _t, kind, _m in _marks(report)}
    assert {"ai", "typo", "copy"} <= kinds
    assert any(t == "​" for t, kind, _m in _marks(report) if kind == "ai")
    assert any("sedilă" in m for _t, _k, m in _marks(report))
    assert report["total"] == len(_marks(report))


def test_missing_diacritics_only_for_unambiguous_words():
    marks = _marks(find_mistakes(_doc("Si eu am venit, dar nu sa intamplat nimic si gata.")))
    found = {(t, m) for t, _k, m in marks}
    assert ("Si", "fără diacritice: „Și”") in found
    assert ("si", "fără diacritice: „și”") in found
    assert not any(t == "sa" for t, _m in found)     # „sa” poate fi corect


def test_code_paragraphs_are_not_checked_for_spacing():
    doc = Document()
    doc.add_paragraph("Text obișnuit al lucrării, scris normal.")
    run = doc.add_paragraph().add_run('x  =  "abc"  # cod cu spații')
    run.font.name = "Consolas"
    run.font.size = Pt(10)
    assert _marks(find_mistakes(doc)) == []


def test_annotated_copy_keeps_text_and_has_one_comment_per_mark(tmp_path):
    src = tmp_path / "a.docx"
    shutil.copy(os.path.join(INPUTS, "01_referat_ai.docx"), src)
    before = [p.text for p in Document(str(src)).paragraphs]
    report = check_file(str(src))
    out = Document(report["docx_path"])
    texts = [p.text for p in out.paragraphs]
    assert texts[:len(before)] == before                 # textul lucrării neschimbat
    assert texts[len(before)].startswith("Verificat pe ")   # apoi notele: proprietăți, arhivă
    assert len(list(out.comments)) == report["total"]
    assert os.path.isfile(report["html_path"])
    assert Document(str(src)).paragraphs[0].text == before[0]   # originalul neatins


def test_html_marks_every_finding_and_escapes_text():
    doc = _doc("Titlu cu <b>tag</b> si  spații duble.")
    report = find_mistakes(doc)
    page = render_html(report, "<test>.docx")
    assert "<b>tag</b>" not in page and "&lt;b&gt;tag&lt;/b&gt;" in page
    assert "&lt;test&gt;.docx" in page
    for n in range(1, report["total"] + 1):
        assert f">{n}</sup>" in page
    assert annotate_docx(doc, report) == report["total"]


def test_folder_expansion_skips_temp_files_and_own_outputs(tmp_path):
    for name in ("a.docx", "~$a.docx", "a_Curat.docx", "a_Verificare_2.docx", "note.txt"):
        (tmp_path / name).write_bytes(b"x")
    (tmp_path / "sub").mkdir()
    (tmp_path / "sub" / "b.docx").write_bytes(b"x")
    found, skipped = expand_docx_paths([str(tmp_path), str(tmp_path / "note.txt")])
    assert [os.path.relpath(p, tmp_path) for p in found] == ["a.docx", os.path.join("sub", "b.docx")]
    assert skipped == 1


def test_update_check_compares_versions_as_numbers():
    assert version_tuple("v1.10.0") > version_tuple("1.9.3")
    release = {"tag_name": "v1.10.0", "html_url": "https://github.com/o/r/releases/tag/v1.10.0"}
    assert newer_release("1.9.3", fetch=lambda url: release) == ("1.10.0", release["html_url"])
    assert newer_release("1.10.0", fetch=lambda url: release) is None


def test_update_check_is_quiet_without_internet_or_with_odd_answer():
    def offline(url):
        raise urllib.error.URLError("no network")
    assert newer_release("1.0.0", fetch=offline) is None
    fake = {"tag_name": "v9.0.0", "html_url": "https://example.com/download.exe"}
    assert newer_release("1.0.0", fetch=lambda url: fake) is None


def test_spelling_marks_unknown_words_but_not_names_or_acronyms():
    from docxclean.check.spelling import Checker
    marks = Checker().marks("Ion Popescu a scris un exmplu în Python, cu SQL și www.site.md. "
                            "Studentul s-a dus într-un oraș. Greseală la început.")
    words = [m["message"] for m in marks]
    assert len(words) == 2
    assert "„exmplu”; poate „exemplu”" in words[0]
    assert "„Greseală”" in words[1]


def test_spelling_does_not_mark_a_word_twice():
    from docx import Document

    from docxclean.check.finder import find_mistakes
    doc = Document()
    doc.add_paragraph("Lucrarea a fost scrisa fara diacritice.")
    marks = find_mistakes(doc, kinds=["typo"], fingerprint=False)["paragraphs"][0]["marks"]
    spans = [(m["start"], m["end"]) for m in marks]
    assert len(spans) == len(set(spans))
    assert any("fără diacritice" in m["message"] for m in marks)


def test_spelling_can_be_turned_off_without_turning_off_typos():
    from docx import Document

    from docxclean.check.finder import find_mistakes
    doc = Document()
    doc.add_paragraph("Un exmplu scris fara diacritice.")
    on = find_mistakes(doc, kinds=["typo"], fingerprint=False)["paragraphs"][0]["marks"]
    off = find_mistakes(doc, kinds=["typo"], fingerprint=False,
                        spelling=False)["paragraphs"][0]["marks"]
    assert any("exmplu" in m["message"] for m in on)
    assert not any("dicționar" in m["message"] for m in off)
    assert any("fără diacritice" in m["message"] for m in off)


def test_spelling_knows_it_terms_and_romanian_endings_after_a_hyphen():
    from docxclean.check.spelling import Checker
    marks = Checker().marks("Am scris documentația în markdown, codul e pe github, iar "
                            "middleware-ul verifică commit-urile din frontend-ului. "
                            "Un framwork-ul greșit rămâne marcat.")
    assert [m["message"].split("„")[1].split("”")[0] for m in marks] == ["framwork-ul"]


def _ru_doc():
    from docx import Document
    doc = Document()
    doc.add_paragraph("Студенты написали курсовую работу — это нормально, ошибкка здесь одна.")
    doc.add_paragraph("Важно отметить, что база данных играет ключевую роль.")
    doc.add_paragraph("Мы si fara diacritice не проверяем в русском тексте.")
    return doc


def test_russian_work_uses_russian_rules():
    from docxclean.check.finder import find_mistakes
    report = find_mistakes(_ru_doc(), fingerprint=False)
    assert report["lang"] == "ru"
    messages = [m["message"] for p in report["paragraphs"] for m in p["marks"]]
    assert any("„ошибкка”; poate „ошибка”" in m for m in messages)
    assert not any("linie lungă" in m for m in messages)          # в русском тире правильное
    assert not any("fără diacritice" in m for m in messages)
    assert any("(RU)" in m for m in messages)                       # „важно отметить”


def test_group_language_overrides_detection():
    from docxclean.check.finder import find_mistakes
    report = find_mistakes(_ru_doc(), fingerprint=False, lang="ro", kinds=["ai_style"])
    assert report["lang"] == "ro"
    assert any("linie lungă" in m["message"] for p in report["paragraphs"] for m in p["marks"])


def test_words_with_letters_from_another_alphabet_are_marked():
    from docx import Document

    from docxclean.check.finder import find_mistakes
    doc = Document()
    doc.add_paragraph("Rеțelele de cаlculatoare sunt importante.")     # „е” și „а” chirilice
    doc.add_paragraph("Rețelele de calculatoare sunt importante.")
    report = find_mistakes(doc, kinds=["copy"], fingerprint=False)
    marked = [[p["text"][m["start"]:m["end"]] for m in p["marks"]] for p in report["paragraphs"]]
    assert marked == [["Rеțelele", "cаlculatoare"], []]


def test_hidden_text_is_marked():
    from docx import Document
    from docx.shared import Pt, RGBColor

    from docxclean.check.finder import find_mistakes
    doc = Document()
    p = doc.add_paragraph("Text vizibil. ")
    p.add_run("cuvinte albe").font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p.add_run(" și ")
    p.add_run("minuscule").font.size = Pt(1)
    report = find_mistakes(doc, kinds=["copy"], fingerprint=False)
    messages = [m["message"] for m in report["paragraphs"][0]["marks"]]
    assert any("text alb" in m for m in messages)
    assert any("2 pt" in m for m in messages)


def test_report_says_when_and_how_it_was_checked(tmp_path):
    from docx import Document

    from docxclean.check.report import check_file
    path = tmp_path / "w.docx"
    doc = Document()
    doc.add_paragraph("Un text scurt.")
    doc.save(path)
    report = check_file(str(path), kinds=["typo"], spelling=False, lang="ru")
    with open(report["html_path"], encoding="utf-8") as f:
        page = f.read()
    assert "Verificat pe " in page and "limba rusă" in page and "ortografia oprită" in page
    texts = [p.text for p in Document(report["docx_path"]).paragraphs]
    assert any(t.startswith("Verificat pe ") for t in texts)


_WIKI = ("O rețea de calculatoare leagă o mulțime mai mică sau mai mare de calculatoare, astfel "
         "încât un calculator poate accesa datele altui calculator.")


def test_internet_check_marks_phrases_found_in_wikipedia(tmp_path, monkeypatch):
    from docx import Document

    from docxclean.check import web_check
    from docxclean.check.report import check_file
    asked = []

    def fake_search(phrase, lang="ro"):            # fără internet în teste
        asked.append((phrase, lang))
        return "Rețea de calculatoare" if phrase in _WIKI else ""

    monkeypatch.setattr(web_check, "search_wikipedia", fake_search)
    path = tmp_path / "w.docx"
    doc = Document()
    doc.add_heading("Introducere", level=1)
    doc.add_paragraph(_WIKI)
    doc.add_paragraph("Am scris eu această propoziție lungă despre proiectul meu de la colegiu, "
                      "cu exemple din laborator.")
    doc.add_heading("Bibliografie", level=1)
    doc.add_paragraph("Popescu Ion, Rețele de calculatoare pentru începători, editura Tehnica, "
                      "Chișinău, anul 2020, pagina 15.")
    doc.save(path)
    report = check_file(str(path), kinds=["copy"], spelling=False, web=True)
    assert len(asked) == 2 and all(lang == "ro" for _p, lang in asked)   # fără bibliografie
    marks = [m for p in report["paragraphs"] for m in p["marks"]]
    assert any("Wikipedia" in m["message"] for m in marks)
    with open(report["html_path"], encoding="utf-8") as f:
        page = f.read()
    assert "Caută în Google" in page and "google.com/search?q=%22" in page
    assert "ro.wikipedia.org/wiki/Re%C8%9Bea_de_calculatoare" in page


def test_internet_check_without_network_keeps_google_links(tmp_path, monkeypatch):
    import urllib.error

    from docx import Document

    from docxclean.check import web_check

    def offline(phrase, lang="ro"):
        raise urllib.error.URLError("fără rețea")

    monkeypatch.setattr(web_check, "search_wikipedia", offline)
    doc = Document()
    doc.add_paragraph(_WIKI)
    from docxclean.check.finder import find_mistakes
    report = find_mistakes(doc, kinds=["copy"], fingerprint=False, spelling=False)
    web = web_check.check_online(report["paragraphs"], "ro")
    assert web["error"] and web["checked"] == 1 and not web["found"]
    assert web["samples"][0]["google"].startswith("https://www.google.com/search?q=")


def test_own_words_are_not_marked_by_spelling():
    from docx import Document

    from docxclean.check.finder import find_mistakes
    from docxclean.workspace.settings import clean_words
    doc = Document()
    doc.add_paragraph("Sistemul folosește modulul docxclean și biblioteca zorbix.")
    def typos(words):
        report = find_mistakes(doc, kinds=["typo"], fingerprint=False, words=words)
        return [p["text"][m["start"]:m["end"]] for p in report["paragraphs"] for m in p["marks"]]
    assert "zorbix" in typos(())
    words = clean_words("Zorbix, docxclean\nzorbix")
    assert words == ["Zorbix", "docxclean"]
    assert typos(words) == []
