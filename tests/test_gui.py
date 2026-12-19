"""Teste pentru interfață: construiesc fereastra reală și dialogurile, ca să
prindă erori de configurare a widgeturilor (parametri greșiți, nume lipsă),
plus funcțiile pure folosite de interfață."""
import os

import pytest

from docxclean import gui
from docxclean.workspace.settings import Settings

FIXTURES = os.path.join(os.path.dirname(__file__), "01_intrari")


# --- funcții pure ------------------------------------------------------------

def test_friendly_error_for_file_open_in_word():
    msg = gui.friendly_error(PermissionError("[Errno 13] Permission denied"))
    assert "Word" in msg and "Errno" not in msg


def test_friendly_error_keeps_pipeline_messages():
    assert gui.friendly_error(ValueError("Doar fișierele .docx sunt suportate.")) == \
        "Doar fișierele .docx sunt suportate."


def test_summarize_changes_lists_only_nonzero_counts():
    stats = {"invisible_removed": 3,
             "deep": {"hidden_runs": {"runs": 0}, "tracked_accepted": {"ins": 1, "del": 1}},
             "rm": {"headings": 5, "toc": 1, "bibliography": 0, "preset": "ctf"}}
    lines = gui.summarize_changes(stats)
    assert "3 caractere invizibile eliminate" in lines
    assert "2 revizii acceptate" in lines
    assert "5 titluri curățate și numerotate" in lines
    assert not any("bibliografie" in line for line in lines)
    assert not any("ascuns" in line for line in lines)


def test_summarize_changes_empty_stats():
    assert gui.summarize_changes({}) == []


# --- fereastra reală ----------------------------------------------------------

@pytest.fixture(scope="module")
def root():
    # o singură fereastră pe modul: tkdnd nu se încarcă stabil în multe
    # interpretoare Tcl create și distruse unul după altul (eșua aleator în CI)
    window = gui.DndCTk()
    window.withdraw()
    yield window
    window.destroy()


@pytest.fixture
def app(root):
    for child in root.winfo_children():
        child.destroy()
    # setări doar în memorie: testele nu scriu settings.json-ul utilizatorului
    return gui.DocxCleanApp(root, settings=Settings({"setup_done": True}, persist=False))


def _fixtures():
    return sorted(os.path.join(FIXTURES, f) for f in os.listdir(FIXTURES)
                  if f.endswith(".docx"))


def test_first_start_opens_the_wizard(root, monkeypatch):
    from docxclean import integration
    # ultimul pas scrie în registru: în test nu se atinge meniul real din Explorer
    written = {}
    for name in ("set_context_menu", "set_open_with", "set_autostart"):
        monkeypatch.setattr(integration, name, lambda on, n=name: written.update({n: on}))
    monkeypatch.setattr(integration, "notify_shell", lambda: None)
    for child in root.winfo_children():
        child.destroy()
    app = gui.DocxCleanApp(root, settings=Settings({}, persist=False))
    assert app.page == "wizard"
    wizard = app.pages["wizard"]
    wizard.next()
    wizard.next()
    wizard.next()           # ultimul pas: „Gata”
    assert app.settings.get("setup_done") is True
    assert app.page != "wizard"
    assert written.get("set_autostart") is False


def test_every_page_builds(app):
    from docxclean.ui.pages import PAGE_CLASSES
    for key in PAGE_CLASSES:
        if key != "wizard":
            app.show_page(key)
            app.root.update()
            assert app.page == key


def test_buttons_disabled_without_file(app):
    page = app.show_page("clean")
    assert page.clean_btn.cget("state") == "disabled"
    assert app.show_page("check").check_btn.cget("state") == "disabled"


def test_files_are_shared_between_pages(app):
    files = _fixtures()[:2]
    app._set_files(files)
    clean = app.show_page("clean")
    app.root.update()
    assert app.files == files
    assert clean.clean_btn.cget("state") == "normal"
    assert len(clean.table.rows) == 2
    check = app.show_page("check")
    assert len(check.table.rows) == 2


def test_long_file_list_is_cut_with_a_count(app, tmp_path, monkeypatch):
    from docxclean.ui.pages import documents
    monkeypatch.setattr(documents, "MAX_ROWS", 5)
    files = []
    for i in range(8):
        path = tmp_path / f"doc{i}.docx"
        path.write_bytes(b"x")
        files.append(str(path))
    app._set_files(files)
    page = app.show_page("clean")
    assert len(page.table.rows) == 6
    assert page.table.rows[-1].cget("text") == "și încă 3"


def test_checked_files_are_the_targets(app):
    files = _fixtures()[:3]
    app._set_files(files)
    assert app.targets() == files
    app.toggle_check(files[1], True)
    assert app.targets() == [files[1]]


def test_set_mode_remembers_the_page(app):
    app.set_mode("check")
    assert app.page == "check"
    assert app.settings.get("mode") == "check"
    assert app.settings.get("page") == "check"


def test_summary_names_the_chosen_profile(app):
    page = app.show_page("clean")
    app.settings.set("profile", "usm")
    app.on_settings_changed()
    assert "USM" in page.summary_label.cget("text")


def test_settings_page_builds_every_category(app):
    from docxclean.ui.pages.settings import CATEGORIES
    window = app.open_settings("Formatare")
    app.root.update()
    for name, _icon, _words in CATEGORIES:
        window.tabs.set(name)
        assert window.tabs.get() == name
    window.close()
    assert app.page == "home"


def test_settings_search_hides_other_categories(app):
    window = app.open_settings()
    window.search.insert(0, "meniu")
    window.filter_categories()
    shown = [n for n, b in window.cat_buttons.items() if b.winfo_manager()]
    assert shown == ["Integrare cu Windows"]


def test_rm_switch_disables_dependent_options(app):
    window = app.open_settings("Curățare")
    window.sw_rm.deselect()
    window._sync_clean()
    assert window.sw_toc.cget("state") == "disabled"


def test_builtin_profile_is_read_only_until_copied(app):
    window = app.open_settings("Formatare")
    assert window.save_profile_btn.cget("state") == "disabled"
    window._copy_profile()
    assert window.save_profile_btn.cget("state") == "normal"
    assert not app.settings.profile().builtin


def test_style_change_rebuilds_the_window(app):
    from docxclean.ui import theme
    window = app.open_settings("Aspect")
    window._on_style("xp")
    assert theme.STYLE == "xp"
    assert app.page == "settings"
    app.pages["settings"]._on_style("win11")
    assert theme.STYLE == "win11"


def test_title_page_builds_with_preview(app):
    app._set_file(_fixtures()[0])
    page = app.show_page("title")
    app.root.update()
    assert page.canvas.find_all()
    assert page.insert_btn.cget("state") == "normal"


def test_scan_dialog_builds(app):
    from docxclean.ui import dialogs
    app._set_file(_fixtures()[0])
    report = {"technical_findings": 2, "path": _fixtures()[0],
              "generator_fingerprint": {"verdict_code": "suspect_programmatic",
                                        "verdict_ro": "posibilă", "effective_points": 30}}
    dialogs.open_scan_dialog(app, report, "raport de test")
    app.root.update()


def test_compare_buttons_need_the_right_number_of_files(app):
    page = app.show_page("compare")
    app._set_file(_fixtures()[0])
    assert page.group_btn.cget("state") == "disabled"      # o lucrare nu are cu cine
    app._set_files(_fixtures()[:2])
    assert page.group_btn.cget("state") == "normal"
    assert page.versions_btn.cget("state") == "normal"
    app._set_files(_fixtures()[:3])
    assert page.versions_btn.cget("state") == "disabled"   # versiuni: exact două


def test_check_page_accepts_pdf_and_clean_page_does_not(app):
    assert ".pdf" in app.show_page("check").empty_formats.cget("text")
    assert ".pdf" not in app.show_page("clean").empty_formats.cget("text")


def test_queue_runs_jobs_one_after_another(app):
    done = []

    def work(path, progress):
        progress("a")
        return path.upper()

    first = app.enqueue("clean", "unu", ["a"], work, [("a", "pas")], lambda j: done.append(1))
    second = app.enqueue("clean", "doi", ["b"], work, [("a", "pas")], lambda j: done.append(2))
    assert first.state == "running" and second.state == "waiting"
    while app.jobs:
        app.root.update()
        app.root.after(20)
    assert done == [1, 2]
    assert second.outputs == ["B"]


def test_cancelled_waiting_job_never_runs(app):
    import threading
    gate = threading.Event()

    def slow(path, progress):
        gate.wait(5)
        return path

    first = app.enqueue("clean", "unu", ["a"], slow, [("a", "pas")], lambda j: None)
    second = app.enqueue("clean", "doi", ["b"], slow, [("a", "pas")], lambda j: None)
    app.cancel_job(second)
    gate.set()
    while app.jobs:
        app.root.update()
        app.root.after(20)
    assert second not in app.done_jobs
    assert first in app.done_jobs


def test_rules_page_adds_and_removes_phrases(app):
    page = app.show_page("rules")
    page.add("  în concluzie ")
    assert app.settings.get("rules", "phrases") == [{"text": "în concluzie", "kind": "ai_style"}]
    page.remove("în concluzie")
    assert app.settings.get("rules", "phrases") == []


def test_buttons_and_switches_take_keyboard_focus(app):
    # fără asta Tab nu ajunge la butoanele customtkinter (sunt desenate pe Canvas)
    page = app.show_page("clean")
    for widget in (page.clean_btn, page.summary_link, app.nav_buttons["check"]):
        assert str(widget._canvas.cget("takefocus")) == "1"
    win = app.open_settings("Curățare")
    assert str(win.sw_ai._canvas.cget("takefocus")) == "1"
