"""Teste pentru interfață: construiesc fereastra reală și dialogurile, ca să
prindă erori de configurare a widgeturilor (parametri greșiți, nume lipsă),
plus funcțiile pure folosite de interfață."""
import os

import pytest

from docxclean import gui
from docxclean.settings import Settings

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
    return gui.DocxCleanApp(root, settings=Settings({}, persist=False))


def _fixtures():
    return sorted(os.path.join(FIXTURES, f) for f in os.listdir(FIXTURES)
                  if f.endswith(".docx"))


def test_buttons_disabled_without_file(app):
    assert app.clean_btn.cget("state") == "disabled"
    assert app.scan_btn.cget("state") == "disabled"


def test_multiple_files_enable_clean_but_not_title(app):
    files = _fixtures()[:2]
    app._set_files(files)
    app.root.update()
    assert app.files == files
    assert app.clean_btn.cget("state") == "normal"
    assert len(app._file_rows) == 2


def test_long_file_list_shows_first_rows_and_a_count(app, tmp_path):
    files = []
    for i in range(8):
        path = tmp_path / f"doc{i}.docx"
        path.write_bytes(b"x")
        files.append(str(path))
    app._set_files(files)
    assert len(app._file_rows) == 5
    texts = [w.cget("text") for row in app.files_list.winfo_children()
             for w in row.winfo_children()]
    assert "și încă 3" in texts


def test_mode_switch_shows_one_primary_button(app):
    app.set_mode("check")
    app.root.update()
    assert app.check_btn.winfo_manager() == "pack"
    assert app.clean_btn.winfo_manager() == ""
    assert app.settings.get("mode") == "check"
    app.set_mode("clean")
    assert app.clean_btn.winfo_manager() == "pack"
    assert app.check_btn.winfo_manager() == ""


def test_summary_names_the_chosen_profile(app):
    app.settings.set("profile", "usm")
    app.on_settings_changed()
    assert "USM" in app.summary_label.cget("text")


def test_settings_window_builds_every_tab(app):
    window = app.open_settings("Formatare")
    app.root.update()
    for tab in ("Aspect", "Curățare", "Formatare", "Fișiere", "Verificare",
                "Foaia de titlu", "General"):
        window.tabs.set(tab)
    window.close()


def test_rm_switch_disables_dependent_options(app):
    window = app.open_settings("Curățare")
    window.sw_rm.deselect()
    window._sync_clean()
    assert window.sw_toc.cget("state") == "disabled"
    window.close()


def test_builtin_profile_is_read_only_until_copied(app):
    window = app.open_settings("Formatare")
    assert window.save_profile_btn.cget("state") == "disabled"
    window._copy_profile()
    assert window.save_profile_btn.cget("state") == "normal"
    assert not app.settings.profile().builtin
    window.close()


def test_title_dialog_builds_with_preview(app):
    app._set_file(_fixtures()[0])
    app.open_title_dialog()
    app.root.update()


def test_scan_dialog_builds(app):
    app._set_file(_fixtures()[0])
    report = {"technical_findings": 2,
              "generator_fingerprint": {"verdict_code": "suspect_programmatic",
                                        "verdict_ro": "posibilă", "effective_points": 30}}
    app.open_scan_dialog(report, "raport de test")
    app.root.update()


def test_mistake_finder_button_follows_file_selection(app):
    assert str(app.check_btn.cget("state")) == "disabled"
    app._set_file(os.path.join(os.path.dirname(__file__), "01_intrari", "01_referat_ai.docx"))
    assert str(app.check_btn.cget("state")) == "normal"


def test_compare_buttons_only_in_check_mode_and_need_files(app):
    app.set_mode("check")
    app._set_file(_fixtures()[0])
    assert app.compare_row.winfo_manager() == "pack"
    assert app.group_btn.cget("state") == "disabled"      # o lucrare nu are cu cine
    app._set_files(_fixtures()[:2])
    assert app.group_btn.cget("state") == "normal"
    assert app.versions_btn.cget("state") == "normal"
    app._set_files(_fixtures()[:3])
    assert app.versions_btn.cget("state") == "disabled"   # versiuni: exact două
    assert ".pdf" in app.drop_sub.cget("text")
    app.set_mode("clean")
    assert app.compare_row.winfo_manager() == ""
    assert ".pdf" not in app.drop_sub.cget("text")


def test_clean_batch_summary_lists_files_needing_a_manual_check(app):
    issue = {"message": "Figura fără legendă"}
    outputs = [("C:/x/a_Curat.docx", {"compliance": []}),
               ("C:/x/b_Curat.docx", {"compliance": [issue, issue]}),
               ("C:/x/c_Curat.docx", {"compliance": [issue]})]
    errors = [("C:/x/d.docx", "Fișierul e deschis în Word.")]
    lines = app._batch_clean_lines(outputs, errors)
    assert lines == ["d.docx: Fișierul e deschis în Word.",
                     "b_Curat.docx: 2 lucruri de verificat manual",
                     "c_Curat.docx: un lucru de verificat manual",
                     "a_Curat.docx: fără probleme"]
    app._set_files(["a", "b", "c", "d"])
    text = app._batch_clean_text(outputs, errors, "lângă originale")
    assert text == ("Salvate 3 din 4 documente, lângă originale. "
                    "2 documente au ceva de verificat manual.")


def test_buttons_and_switches_take_keyboard_focus(app):
    # fără asta Tab nu ajunge la butoanele customtkinter (sunt desenate pe Canvas)
    for widget in (app.clean_btn, app.check_btn, app.group_btn, app.summary_link):
        assert str(widget._canvas.cget("takefocus")) == "1"
    win = app.open_settings("Curățare")
    from docxclean.ui import theme
    theme.enable_keyboard(win.dlg)
    assert str(win.sw_ai._canvas.cget("takefocus")) == "1"
    tab = win.tabs._segmented_button._buttons_dict["Aspect"]
    assert str(tab._canvas.cget("takefocus")) == "1"
    win.close()
