"""Profiluri de formatare, setările cu versiune și citirea altor formate."""
import json
import os

import pytest
from docx import Document
from docx.shared import Mm, Pt

from docxclean.clean.pipeline import OutputOptions, process_document
from docxclean.core.profiles import get_profile, profile_from_dict
from docxclean.core.readers import open_document, text_to_document
from docxclean.workspace.settings import SCHEMA_VERSION, Settings, migrate


def _sample(path):
    doc = Document()
    doc.add_paragraph("Introducere", style="Heading 1")
    doc.add_paragraph("Textul lucrării are destule cuvinte ca să fie un paragraf normal. " * 3)
    doc.save(path)
    return str(path)


# --- profiluri ---------------------------------------------------------------

def test_custom_profile_sets_font_size_spacing_and_margins(tmp_path):
    profile = profile_from_dict({"id": "p1", "name": "Arial mare", "font": "Arial",
                                 "size": 14, "line_spacing": 1.0, "margin_left": 20,
                                 "margin_right": 20, "margin_top": 20, "margin_bottom": 20})
    out = Document(process_document(_sample(tmp_path / "a.docx"), False, True,
                                    add_toc=False, profile=profile))
    section = out.sections[0]
    assert [round(m.mm) for m in (section.left_margin, section.right_margin,
                                  section.top_margin, section.bottom_margin)] == [20] * 4
    normal = out.styles["Normal"]
    assert normal.font.name == "Arial"
    assert normal.font.size == Pt(14)
    body = next(p for p in out.paragraphs if p.text.startswith("Textul"))
    assert body.paragraph_format.line_spacing == 1.0
    assert all(r.font.name == "Arial" for r in body.runs)


def test_builtin_presets_keep_their_margins(tmp_path):
    expected = {"ctf": (30, 10, 20, 20), "universal": (25, 15, 20, 20),
                "usm": (30, 15, 25, 25)}
    for preset, margins in expected.items():
        out = Document(process_document(_sample(tmp_path / f"{preset}.docx"), False, True,
                                        add_toc=False, preset=preset))
        s = out.sections[0]
        got = tuple(round(m / Mm(1)) for m in (s.left_margin, s.right_margin,
                                                s.top_margin, s.bottom_margin))
        assert got == margins, preset


def test_profile_values_out_of_range_fall_back_to_defaults():
    profile = profile_from_dict({"id": "x", "name": "Stricat", "size": 400,
                                 "line_spacing": "mult", "margin_left": 30})
    assert profile.size == 12.0
    assert profile.line_spacing == 1.5
    assert profile.margin_left == 30.0


def test_profile_without_name_is_rejected():
    with pytest.raises(ValueError):
        profile_from_dict({"id": "x", "name": "  "})


def test_unknown_profile_id_gives_default():
    assert get_profile("sters", []).id == "ctf"


# --- setări --------------------------------------------------------------------

def test_old_flat_settings_are_migrated():
    old = {"margin_preset": "usm", "deep_ai": False, "export_pdf": True,
           "header_text": "Colegiul", "appearance": "dark", "check_updates": False,
           "title": {"autor": "Ion", "necunoscut": "x"}}
    s = migrate(old)
    assert s["version"] == SCHEMA_VERSION
    assert s["profile"] == "usm"
    assert s["clean"]["deep_ai"] is False
    assert s["clean"]["pdf"] is True
    assert s["clean"]["header_text"] == "Colegiul"
    assert s["appearance"] == "dark"
    assert s["check_updates"] is False
    assert "necunoscut" not in s["title"]


def test_broken_settings_file_gives_defaults():
    for raw in (None, [], "text", {"version": 2, "ui_scale": 7, "mode": "zbor",
                                   "finder": {"kinds": ["inexistent"]}}):
        s = migrate(raw)
        assert s["ui_scale"] == 1.0
        assert s["mode"] == "clean"
        assert s["profile"] == "ctf"


def test_bad_output_suffix_is_replaced():
    s = migrate({"version": 2, "output": {"suffix": "..\\..\\x"}})
    assert s["output"]["suffix"] == "_Curat"


def test_saved_custom_profile_becomes_active_and_survives_reload():
    settings = Settings({}, persist=False)
    pid = settings.save_profile({"name": "Meu", "font": "Calibri", "size": 11})
    again = Settings(json.loads(json.dumps(settings.data)), persist=False)
    assert again.profile().id == pid
    assert again.profile().font == "Calibri"
    again.delete_profile(pid)
    assert again.profile().id == "ctf"


def test_builtin_profile_cannot_be_overwritten():
    settings = Settings({}, persist=False)
    with pytest.raises(ValueError):
        settings.save_profile({"id": "ctf", "name": "Altceva"})


def test_import_rejects_non_settings_file(tmp_path):
    bad = tmp_path / "x.json"
    bad.write_text("[1, 2]", encoding="utf-8")
    with pytest.raises(ValueError):
        Settings({}, persist=False).import_from(str(bad))


def test_output_folder_and_suffix_are_used(tmp_path):
    out_dir = tmp_path / "rezultate"
    out = process_document(_sample(tmp_path / "referat.docx"), True, False,
                           output=OutputOptions(folder=str(out_dir), suffix="_gata"))
    assert out == str(out_dir / "referat_gata.docx")


# --- alte formate -------------------------------------------------------------

def test_markdown_becomes_headings_lists_and_bold():
    doc = text_to_document("# Capitolul 1\n\nUn text **important** aici.\n\n- unu\n- doi\n")
    styles = [(p.style.name, p.text) for p in doc.paragraphs]
    assert ("Heading 1", "Capitolul 1") in styles
    assert ("List Bullet", "unu") in styles
    para = next(p for p in doc.paragraphs if p.text.startswith("Un text"))
    assert para.text == "Un text important aici."
    assert any(r.bold and r.text == "important" for r in para.runs)


def test_plain_text_joins_wrapped_lines(tmp_path):
    src = tmp_path / "notite.txt"
    # fișier vechi din Notepad, în codificarea Windows (cp1250), nu UTF-8
    src.write_bytes("Primul rând\nal paragrafului în română.\n\nAl doilea.".encode("cp1250"))
    doc = open_document(str(src))
    assert [p.text for p in doc.paragraphs] == ["Primul rând al paragrafului în română.",
                                                "Al doilea."]


def test_text_file_goes_through_the_whole_pipeline(tmp_path):
    src = tmp_path / "lucrare.md"
    src.write_text("# Introducere\n\nTextul lucrării, scris în Markdown.\n", encoding="utf-8")
    out = process_document(str(src), True, True, add_toc=False, preset="ctf")
    assert out.endswith("lucrare_Curat.docx")
    paragraphs = [(p.style.name, p.text) for p in Document(out).paragraphs]
    assert ("Heading 1", "INTRODUCERE") in paragraphs   # titlul de capitol devine majuscule


def test_unsupported_format_has_a_clear_message(tmp_path):
    src = tmp_path / "poza.png"
    src.write_bytes(b"\x89PNG")
    with pytest.raises(ValueError, match="nu e suportat"):
        open_document(str(src))


def test_same_name_different_format_keeps_the_extension(tmp_path):
    from docxclean.clean.pipeline import _output_candidates
    opts = OutputOptions(keep_ext=True)
    doc = next(_output_candidates(str(tmp_path / "a.doc"), opts))
    odt = next(_output_candidates(str(tmp_path / "a.odt"), opts))
    assert os.path.basename(doc) == "a_doc_Curat.docx"
    assert os.path.basename(odt) == "a_odt_Curat.docx"
    # fără conflict numele rămâne cel obișnuit
    assert os.path.basename(next(_output_candidates(str(tmp_path / "a.odt")))) == "a_Curat.docx"
