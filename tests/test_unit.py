"""Teste unitare pytest pentru funcțiile pure din main.py (fără GUI, fără .docx).
Rulare:  python -m pytest -q
"""
import os

import pytest

import main as m


# --- clean_text: curățarea unui fragment de text ---------------------------

def test_clean_text_removes_zero_width_space():
    assert m.clean_text("Text​cu​ZWSP") == "TextcuZWSP"


def test_clean_text_strips_markdown_bold_and_headings():
    # clean_text lucrează pe fragmente w:t din mijlocul paragrafului, deci
    # spațiul de la margine rămâne; se cere doar dispariția marcajelor
    out = m.clean_text("## Titlu **important**")
    assert "#" not in out and "*" not in out
    assert out.strip() == "Titlu important"


def test_clean_text_fixes_straight_quotes_to_romanian():
    assert m.clean_text('spune "da" acum') == "spune „da” acum"


def test_clean_text_normalizes_math_bold_letters_in_deep_mode():
    fake_bold = "\U0001d400\U0001d401\U0001d402"  # 𝐀𝐁𝐂
    assert m.clean_text(fake_bold, deep=True) == "ABC"


def test_clean_text_classic_mode_keeps_math_bold():
    fake_bold = "\U0001d400\U0001d401"
    assert m.clean_text(fake_bold, deep=False) == fake_bold


@pytest.mark.parametrize("text", ["", None])
def test_clean_text_empty_input_is_returned_as_is(text):
    assert m.clean_text(text) == text


# --- linkuri cu parametri de tracking AI -----------------------------------

def test_strip_ai_tracking_removes_only_ai_utm():
    url = "https://exemplu.md/pagina?id=7&utm_source=chatgpt.com"
    new, removed = m._strip_ai_tracking_from_url(url)
    assert removed == 1
    assert new == "https://exemplu.md/pagina?id=7"


def test_strip_ai_tracking_keeps_normal_utm():
    url = "https://exemplu.md/?utm_source=newsletter"
    assert m._strip_ai_tracking_from_url(url) == (url, 0)


# --- numele fișierului rezultat --------------------------------------------

def _first_candidate(path):
    return next(m._output_candidates(path))


def test_output_name_adds_curat_suffix(tmp_path):
    src = str(tmp_path / "referat.docx")
    assert _first_candidate(src) == str(tmp_path / "referat_Curat.docx")


def test_output_name_does_not_stack_suffix(tmp_path):
    # x_Curat.docx curățat din nou -> x_Curat_2.docx, nu x_Curat_Curat.docx
    src = str(tmp_path / "referat_Curat.docx")
    assert _first_candidate(src) == str(tmp_path / "referat_Curat_2.docx")


def test_output_name_never_overwrites_source(tmp_path):
    src = str(tmp_path / "referat_Curat_2.docx")
    candidates = list(m._output_candidates(src))
    assert os.path.abspath(src) not in [os.path.abspath(c) for c in candidates]
    assert candidates[0] == str(tmp_path / "referat_Curat.docx")


# --- preseturi de margini ----------------------------------------------------

def test_preset_labels_match_values():
    # eticheta „(stânga/dreapta/sus/jos)” trebuie să corespundă valorilor reale
    for _pid, label, left, right, top, bottom in m.MARGIN_PRESETS:
        assert f"({left}/{right}/{top}/{bottom})" in label
