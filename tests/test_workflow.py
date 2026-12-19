"""Logica paginilor noi, fără ferestre: înainte/după, grupele și folderul
studentului, istoricul, expresiile proprii, integrarea cu Windows, coada."""
import os
import sys
import threading

import pytest
from docx import Document

from docxclean import integration
from docxclean.check.finder import _phrase_marks
from docxclean.clean import batch
from docxclean.compare import review
from docxclean.workspace import groups, history
from docxclean.workspace.settings import Settings, clean_phrases


def _doc(path, paragraphs):
    doc = Document()
    for text in paragraphs:
        doc.add_paragraph(text)
    doc.save(path)
    return str(path)


def _texts(path):
    return [p.text for p in Document(path).paragraphs]


# --- înainte și după -----------------------------------------------------------

def test_review_pairs_a_changed_paragraph_inside_a_longer_block(tmp_path):
    old = _doc(tmp_path / "a.docx", ["Titlu", "Text cu **bold** aici.", "Final"])
    new = _doc(tmp_path / "b.docx", ["Titlu", "CUPRINS", "Text cu bold aici.", "Final"])
    kinds = [(c["kind"], c["old"], c["new"]) for c in review.diff_documents(old, new)]
    assert ("added", "", "CUPRINS") in kinds
    assert ("changed", "Text cu **bold** aici.", "Text cu bold aici.") in kinds
    assert not any(k == "removed" for k, _o, _n in kinds)


def test_rejecting_every_change_restores_the_original_text(tmp_path):
    original = ["Unu", "Doi **x**", "Trei", "Patru"]
    old = _doc(tmp_path / "a.docx", original)
    new = _doc(tmp_path / "b.docx", ["CUPRINS", "Unu", "Doi x", "Patru", "Cinci"])
    changes = review.diff_documents(old, new)
    review.apply_review(new, changes, [c["id"] for c in changes])
    assert _texts(new) == original


def test_review_without_rejections_keeps_the_file(tmp_path):
    old = _doc(tmp_path / "a.docx", ["Unu"])
    new = _doc(tmp_path / "b.docx", ["Doi"])
    before = os.path.getmtime(new)
    assert review.apply_review(new, review.diff_documents(old, new), []) == 0
    assert os.path.getmtime(new) == before


# --- grupe și studenți -------------------------------------------------------------

def test_each_student_has_a_folder_with_his_documents(tmp_path):
    root = str(tmp_path)
    groups.create_group(root, "TI-2241")
    folder = groups.create_student(root, "TI-2241", "Popescu Ion")
    src = _doc(tmp_path / "referat.docx", ["Text"])
    first = groups.add_documents(folder, [src])
    second = groups.add_documents(folder, [src])
    assert groups.list_groups(root) == ["TI-2241"]
    assert groups.list_students(root, "TI-2241") == ["Popescu Ion"]
    assert os.path.basename(first[0]) == "referat.docx"
    assert os.path.basename(second[0]) == "referat_2.docx"
    assert len(groups.documents(folder)) == 2


def test_names_with_forbidden_characters_are_refused_or_cleaned(tmp_path):
    with pytest.raises(ValueError):
        groups.create_group(str(tmp_path), "  ")
    path = groups.create_group(str(tmp_path), 'A/B:"C"')
    assert os.path.isdir(path)
    assert not any(ch in os.path.basename(path) for ch in '/:"')


def test_saved_result_is_forgotten_when_the_file_changes(tmp_path):
    folder = str(tmp_path)
    path = _doc(tmp_path / "a.docx", ["Text"])
    groups.save_result(folder, path, {"verdict_code": "none", "total": 2})
    assert groups.result_for(folder, path)["total"] == 2
    os.utime(path, (os.path.getatime(path), os.path.getmtime(path) + 60))
    assert groups.result_for(folder, path) is None


def test_saved_report_path_outside_the_folder_is_dropped(tmp_path):
    folder = tmp_path / "student"
    folder.mkdir()
    path = _doc(folder / "a.docx", ["Text"])
    groups.save_result(str(folder), path, {"html_path": "C:/Windows/System32/calc.exe"})
    assert groups.result_for(str(folder), path)["html_path"] == ""
    good = str(folder / "a_Verificare.html")
    groups.save_result(str(folder), path, {"html_path": good})
    assert groups.result_for(str(folder), path)["html_path"] == good


def test_style_outlier_is_the_work_written_differently():
    usual = {"sentence": 18.0, "word": 5.6, "variety": 0.55}
    works = {"a": usual, "b": dict(usual, sentence=19.0), "c": dict(usual, word=5.8),
             "d": {"sentence": 31.0, "word": 7.9, "variety": 0.56}}
    assert groups.style_outliers(works) == {"d"}
    assert groups.style_outliers({"a": usual, "b": usual}) == set()   # prea puține lucrări


def test_matrix_maps_paths_to_students():
    students = {"Ana": "C:/g/Ana/a.docx", "Ion": "C:/g/Ion/b.docx"}
    pairs = [{"a": {"path": "C:/g/Ana/a.docx"}, "b": {"path": "C:/g/Ion/b.docx"}, "share": 42}]
    assert groups.matrix(pairs, students) == {("Ana", "Ion"): 42, ("Ion", "Ana"): 42}


# --- istoric ---------------------------------------------------------------------

def test_history_keeps_newest_first_and_a_limit(tmp_path, monkeypatch):
    path = str(tmp_path / "h.json")
    monkeypatch.setattr(history, "MAX_ENTRIES", 3)
    for i in range(5):
        history.add("clean", [f"{i}.docx"], [], f"run {i}", path=path)
    entries = history.load(path)
    assert [e["summary"] for e in entries] == ["run 4", "run 3", "run 2"]
    history.clear(path)
    assert history.load(path) == []


# --- expresiile proprii ------------------------------------------------------------

def test_phrases_are_cleaned_and_deduplicated():
    items = [{"text": "  în   concluzie "}, {"text": "În concluzie"}, {"text": ""}, "x",
             {"text": "joacă un rol", "kind": "copy"}, {"text": "y", "kind": "necunoscut"}]
    assert clean_phrases(items) == [{"text": "în concluzie", "kind": "ai_style"},
                                    {"text": "joacă un rol", "kind": "copy"},
                                    {"text": "y", "kind": "ai_style"}]


def test_phrase_marks_ignore_letter_case():
    marks = _phrase_marks("În concluzie, iar în concluzie.", [{"text": "în concluzie",
                                                                "kind": "ai_style"}])
    assert [(m["start"], m["end"]) for m in marks] == [(0, 12), (18, 30)]


def test_settings_from_an_older_version_skip_the_first_run_wizard():
    assert Settings({"appearance": "dark"}, persist=False).get("setup_done") is True
    assert Settings({}, persist=False).get("setup_done") is False


# --- coada: pauza -------------------------------------------------------------------

def test_paused_batch_waits_until_resumed():
    import queue
    q, cancel, pause = queue.Queue(), threading.Event(), threading.Event()
    pause.set()
    batch.start_batch(["a"], lambda p, progress: (progress("x"), p)[1], q, cancel, pause)
    with pytest.raises(queue.Empty):
        q.get(timeout=0.5)
    pause.clear()
    kinds = []
    while not kinds or kinds[-1] != "finished":
        kinds.append(q.get(timeout=5)[0])
    assert "done" in kinds


# --- integrarea cu Windows ---------------------------------------------------------

@pytest.fixture
def test_root():
    """O cheie de test sub HKCU: nimic nu ajunge în meniul real din Explorer."""
    if sys.platform != "win32":
        pytest.skip("doar pe Windows")
    import winreg
    path = r"Software\DocxCleanMD_Test"
    key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, path)
    yield key
    key.Close()
    integration._delete_tree(winreg.HKEY_CURRENT_USER, path)


def test_context_menu_can_be_turned_on_and_off(test_root):
    integration.set_context_menu(True, root=test_root)
    assert integration.context_menu_enabled(root=test_root)
    integration.set_context_menu(False, root=test_root)
    assert not integration.context_menu_enabled(root=test_root)


def test_open_with_and_autostart_round_trip(test_root):
    integration.set_open_with(True, root=test_root)
    integration.set_autostart(True, root=test_root)
    assert integration.open_with_enabled(root=test_root)
    assert integration.autostart_enabled(root=test_root)
    integration.set_open_with(False, root=test_root)
    integration.set_autostart(False, root=test_root)
    assert not integration.open_with_enabled(root=test_root)
    assert not integration.autostart_enabled(root=test_root)


# --- un singur program deschis -----------------------------------------------------

def test_second_launch_hands_its_files_to_the_first(monkeypatch):
    if sys.platform != "win32":
        pytest.skip("doar pe Windows")
    import time

    from docxclean import single_instance
    monkeypatch.setattr(single_instance, "_address",
                        lambda: rf"\\.\pipe\DocxCleanMD-test-{os.getpid()}")
    assert not single_instance.send_to_running(["--clean", "a.docx"])   # nimeni nu ascultă
    server = single_instance.InstanceServer()
    assert single_instance.send_to_running(["--clean", "a.docx"])
    for _ in range(50):
        got = server.poll()
        if got:
            break
        time.sleep(0.05)
    assert got == [["--clean", "a.docx"]]


def test_command_line_actions_are_parsed(tmp_path):
    from docxclean.gui import parse_args
    doc = _doc(tmp_path / "a.docx", ["x"])
    assert parse_args(["--check", doc, "lipsă.docx"]) == ("check", False, False, [doc])
    assert parse_args(["--tray"])[1] is True


# --- arhiva lucrărilor ---------------------------------------------------------------

_SHARED = ("Rețelele de calculatoare permit schimbul de date între dispozitive aflate la "
           "distanță și stau la baza internetului modern folosit de toată lumea astăzi.")


def test_archive_finds_last_years_work_but_not_the_students_own(tmp_path):
    from docxclean.compare import archive
    root = tmp_path / "DocxClean MD" / "Grupe"
    own = groups.create_student(str(root), "AA-01", "Ion")
    other = groups.create_student(str(root), "AA-01", "Ana")
    old = tmp_path / "DocxClean MD" / "Arhiva"
    old.mkdir()
    work = _doc(os.path.join(own, "referat.docx"), [_SHARED, "Concluzia mea proprie despre subiect."])
    _doc(os.path.join(own, "referat_v1.docx"), [_SHARED])
    _doc(str(old / "2025_referat.docx"), [_SHARED])
    _doc(os.path.join(other, "eseu.docx"), ["Un text complet diferit despre altă temă, "
                                            "scris de altcineva cu alte cuvinte și idei."])
    summary = archive.archive_summary(work, str(root), skip_folder=own)
    assert summary["checked"] == 2
    assert [m["name"] for m in summary["matches"]] == ["Arhiva/2025_referat.docx"]
    assert summary["total"] >= 50
    assert archive.summary_lines(summary)[1].endswith("Arhiva/2025_referat.docx")


def test_phone_archive_reports_positions_in_the_archive(tmp_path):
    import json

    from docxclean.web_api import compare_archive
    work = _doc(tmp_path / "w.docx", [_SHARED])
    same = _doc(tmp_path / "a.docx", [_SHARED])
    other = _doc(tmp_path / "b.docx", ["Cu totul alt subiect, alte fraze și alte idei aici scrise."])
    result = json.loads(compare_archive(json.dumps([work, other, same])))
    assert result["matches"] == [{"index": 1, "share": 100, "fuzzy": 100}]


def test_archive_result_goes_into_the_html_report_and_docx_copy(tmp_path):
    from docxclean.check.finder import check_file
    work = _doc(tmp_path / "w.docx", [_SHARED])
    summary = {"total": 100, "checked": 3,
               "matches": [{"name": "Arhiva/2025_referat.docx", "share": 100}]}
    report = check_file(work, out_dir=str(tmp_path / "out"), archive=lambda _p: summary)
    with open(report["html_path"], encoding="utf-8") as f:
        page = f.read()
    line = "100% (reformulat 100%): Arhiva/2025_referat.docx"
    assert "Arhiva lucrărilor" in page and line in page
    texts = _texts(report["docx_path"])
    assert "Arhiva lucrărilor" in texts
    assert line in texts


def test_phone_check_puts_the_archive_in_its_report(tmp_path):
    import json

    from docxclean.web_api import check
    work = _doc(tmp_path / "w.docx", [_SHARED])
    found = {"total": 40, "checked": 2, "matches": [{"name": "AA-01/Ana/eseu.docx", "share": 40}]}
    result = json.loads(check(work, json.dumps({"archive": found})))
    assert "40% (reformulat 40%): AA-01/Ana/eseu.docx" in result["html"]


def test_spelling_setting_defaults_on_and_survives_reload():
    import json

    from docxclean.workspace.settings import Settings
    s = Settings({}, persist=False)
    assert s.get("finder", "spelling") is True
    s.set("finder", "spelling", False)
    again = Settings(json.loads(json.dumps(s.data)), persist=False)
    assert again.get("finder", "spelling") is False
    assert Settings({"finder": {"spelling": "da"}}, persist=False).get("finder", "spelling") is True


def test_group_language_is_kept_in_the_group_folder(tmp_path):
    root = str(tmp_path / "Grupe")
    groups.create_group(root, "РУ-2241", lang="ru")
    groups.create_group(root, "TI-2241")
    assert groups.group_lang(root, "РУ-2241") == "ru"
    assert groups.group_lang(root, "TI-2241") == "ro"
    assert groups.list_groups(root) == ["TI-2241", "РУ-2241"]
    groups.set_group_lang(root, "TI-2241", "ru")
    assert groups.group_lang(root, "TI-2241") == "ru"


def test_phone_check_follows_the_group_language(tmp_path):
    import json

    from docxclean.web_api import check
    work = _doc(tmp_path / "w.docx", ["Это курсовая работа — тире здесь правильное."])
    assert json.loads(check(work, json.dumps({"lang": "ru"})))["lang"] == "ru"
    assert json.loads(check(work, json.dumps({"lang": "ro"})))["lang"] == "ro"


_LONG = ("Bazele de date relaționale păstrează informația în tabele legate prin chei, iar "
         "limbajul SQL permite interogarea rapidă a datelor stocate de aplicațiile moderne.")


def test_group_compare_ignores_bibliography_and_cited_quotes(tmp_path):
    from docxclean.compare.similarity import compare_group
    quote = "„" + _LONG + "” [1]."
    a = _doc(tmp_path / "a.docx", ["Lucrarea mea despre altceva complet.", quote,
                                   "Bibliografie", "Popescu I. Baze de date. Chișinău, 2020."])
    b = _doc(tmp_path / "b.docx", ["Alt text scris de alt student, fără legătură.", quote,
                                   "Bibliografie", "Popescu I. Baze de date. Chișinău, 2020."])
    assert compare_group([a, b])["pairs"][0]["share"] == 0


def test_homoglyphs_do_not_hide_copied_text(tmp_path):
    from docxclean.compare.similarity import compare_group
    a = _doc(tmp_path / "a.docx", [_LONG])
    b = _doc(tmp_path / "b.docx", [_LONG.replace("a", "а")])   # toate „a” chirilice
    assert compare_group([a, b])["pairs"][0]["share"] == 100


def test_paraphrase_with_other_endings_and_order_is_found(tmp_path):
    from docxclean.compare.similarity import compare_group
    a = _doc(tmp_path / "a.docx", [_LONG])
    b = _doc(tmp_path / "b.docx", ["Limbajul SQL permite interogarea rapidă a datelor stocate de "
                                   "aplicații moderne, iar baza de date relațională păstrează "
                                   "informațiile în tabelele legate prin cheile lor."])
    pair = compare_group([a, b])["pairs"][0]
    assert pair["share"] < 50 <= pair["fuzzy"]


def test_archived_groups_leave_the_workspace_but_stay_in_the_archive(tmp_path):
    import zipfile

    from docxclean.compare import archive
    root = str(tmp_path / "DocxClean MD" / "Grupe")
    old = groups.create_student(root, "TI-2141", "Ion")
    new = groups.create_student(root, "TI-2241", "Ana")
    _doc(os.path.join(old, "referat.docx"), [_SHARED])
    work = _doc(os.path.join(new, "referat.docx"), [_SHARED])
    groups.set_group_lang(root, "TI-2141", "ru")
    groups.set_archived(root, "TI-2141", True)
    assert groups.list_groups(root) == ["TI-2241"]
    assert groups.list_groups(root, archived=True) == ["TI-2141"]
    assert groups.group_lang(root, "TI-2141") == "ru"            # limba nu se pierde
    summary = archive.archive_summary(work, root, skip_folder=new)
    assert [m["name"] for m in summary["matches"]] == ["TI-2141/Ion/referat.docx"]
    path = groups.export_group(root, "TI-2141", str(tmp_path))
    assert "TI-2141/Ion/referat.docx" in zipfile.ZipFile(path).namelist()
    groups.set_archived(root, "TI-2141", False)
    assert groups.list_groups(root) == ["TI-2141", "TI-2241"]


def test_phone_internet_check_uses_titles_found_by_the_page(tmp_path):
    import json

    from docxclean.web_api import check, web_samples
    text = ("O rețea de calculatoare leagă o mulțime mai mică sau mai mare de calculatoare, "
            "astfel încât un calculator poate accesa datele altui calculator.")
    work = _doc(tmp_path / "w.docx", [text])
    found = json.loads(web_samples(work, "{}"))
    assert found["lang"] == "ro" and len(found["samples"]) == 1
    found["samples"][0]["title"] = "Rețea de calculatoare"      # ce a găsit pagina cu fetch
    result = json.loads(check(work, json.dumps({"web": {"samples": found["samples"]}})))
    assert "Wikipedia: Rețea de calculatoare" in result["html"] and result["total"] >= 1


def test_phone_check_takes_own_words(tmp_path):
    import json

    from docxclean.web_api import check
    work = _doc(tmp_path / "w.docx", ["Aplicația zorbix trimite datele."])
    plain = json.loads(check(work, json.dumps({"kinds": ["typo"]})))
    own = json.loads(check(work, json.dumps({"kinds": ["typo"], "words": ["zorbix"]})))
    assert own["total"] == plain["total"] - 1


def test_own_words_survive_a_settings_reload():
    import json

    from docxclean.workspace.settings import Settings
    s = Settings({}, persist=False)
    s.set("rules", "words", ["Hanganu", "zorbix"], save=False)
    again = Settings(json.loads(json.dumps(s.data)), persist=False)
    assert again.get("rules", "words") == ["Hanganu", "zorbix"]


def test_file_properties_show_an_author_that_is_not_the_student(tmp_path):
    from docx import Document

    from docxclean.check.file_info import same_person
    from docxclean.check.finder import check_file
    assert same_person("Hanganu S.", "Sergiu Hanganu") and not same_person("Ion Rusu", "Ana Lungu")
    path = tmp_path / "w.docx"
    doc = Document()
    doc.core_properties.author = "Ion Rusu"
    doc.add_paragraph("Un text scurt.")
    doc.save(path)
    report = check_file(str(path), kinds=["typo"], spelling=False, student="Ana Lungu")
    assert any("Ion Rusu" in w and "Ana Lungu" in w for w in report["file_warnings"])
    with open(report["html_path"], encoding="utf-8") as f:
        assert "Proprietățile fișierului" in f.read()
    same = check_file(str(path), kinds=["typo"], spelling=False, student="Ion Rusu")
    assert not any("nu seamănă" in w for w in same["file_warnings"])


def test_short_text_gets_a_note_and_is_counted_before_checking(tmp_path):
    from docxclean.check.finder import check_file
    from docxclean.core.readers import count_words
    path = _doc(tmp_path / "w.docx", ["Doar câteva cuvinte aici."])
    assert count_words(path) == 4
    report = check_file(path, kinds=["typo"], spelling=False, min_words=300)
    assert report["short"] and report["notes"][0].startswith("Text scurt: 4 cuvinte")
    assert not check_file(path, kinds=["typo"], spelling=False, min_words=0)["short"]


def test_themes_keep_each_students_works_apart(tmp_path):
    import pytest

    from docxclean.compare import archive
    root = str(tmp_path / "Grupe")
    for name in ("Ana", "Ion"):
        groups.create_student(root, "TI-2241", name)
    assert groups.add_theme(root, "TI-2241", "Laborator 1") == "Laborator 1"
    with pytest.raises(ValueError):
        groups.add_theme(root, "TI-2241", "laborator 1")
    ana_lab = groups.theme_dir(root, "TI-2241", "Ana", "Laborator 1")
    old = _doc(os.path.join(groups.student_dir(root, "TI-2241", "Ana"), "eseu.docx"), [_SHARED])
    lab = _doc(os.path.join(ana_lab, "lab.docx"), [_SHARED])
    ion = _doc(os.path.join(groups.student_dir(root, "TI-2241", "Ion"), "eseu.docx"), [_SHARED])
    assert groups.student_documents(root, "TI-2241", "Ana") == {"": [old], "Laborator 1": [lab]}
    assert groups.latest_per_student(root, "TI-2241", "Laborator 1") == {"Ana": lab}
    assert set(groups.latest_per_student(root, "TI-2241", "")) == {"Ana", "Ion"}
    # arhiva sare peste tot dosarul Anei, cu temele lui, dar vede lucrarea lui Ion
    paths = archive.archive_paths(root, groups.student_dir(root, "TI-2241", "Ana"))
    assert paths == [ion]
    with pytest.raises(ValueError):
        groups.remove_theme(root, "TI-2241", "Laborator 1")   # are lucrări
    os.remove(lab)
    groups.remove_theme(root, "TI-2241", "Laborator 1")
    assert groups.list_themes(root, "TI-2241") == []


def test_phone_check_reports_file_warnings_and_counts_words(tmp_path):
    import json

    from docx import Document

    from docxclean.web_api import check, word_count
    path = tmp_path / "w.docx"
    doc = Document()
    doc.core_properties.author = "Ion Rusu"
    doc.add_paragraph("Un text scurt despre rețele.")
    doc.save(path)
    assert json.loads(word_count(str(path))) == {"words": 5}
    result = json.loads(check(str(path), json.dumps({"student": "Ana Lungu", "min_words": 300})))
    assert result["short"] is True and any("Ion Rusu" in w for w in result["file_warnings"])


def test_docx_parts_are_parsed_without_external_entities():
    from docxclean.core.config import parse_part
    evil = (b'<?xml version="1.0"?><!DOCTYPE r [<!ENTITY x SYSTEM "file:///etc/passwd">]>'
            b'<r>&x;</r>')
    assert not (parse_part(evil).text or "")      # entitatea nu se citește din fișier
