"""Teste pentru interfață: construiesc fereastra reală și dialogurile, ca să
prindă erori de configurare a widgeturilor (parametri greșiți, nume lipsă),
plus funcțiile pure folosite de interfață."""
import os

import pytest

from docxclean import gui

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
    return gui.DocxCleanApp(root)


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


def test_rm_switch_disables_dependent_options(app):
    app.sw_rm.deselect()
    app._sync_switch_states()
    assert app.sw_toc.cget("state") == "disabled"
    assert app.preset_menu.cget("state") == "disabled"


def test_preset_var_updates_menu(app):
    app.preset_var.set("usm")
    assert app.preset_menu.get().startswith("USM")


def test_advanced_section_toggles(app):
    app.toggle_advanced()
    app.root.update()
    assert app.adv_frame.winfo_manager() == "pack"
    app.toggle_advanced()
    assert app.adv_frame.winfo_manager() == ""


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
