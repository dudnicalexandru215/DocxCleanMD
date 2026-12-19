"""Versiunea web (web/) rulează docxclean.web_api în Pyodide. Aici aceleași
funcții rulează în Python obișnuit: dacă trec aici, trec și în browser, cu
excepția diferențelor de platformă (pe care le acoperă proba manuală)."""
import json
import os
import shutil
import subprocess
import sys

from docxclean.web_api import clean, scan

INPUTS = os.path.join(os.path.dirname(__file__), "01_intrari")


def _copy(tmp_path, name="01_referat_ai.docx"):
    dst = tmp_path / name
    shutil.copy(os.path.join(INPUTS, name), dst)
    return str(dst)


def test_clean_writes_file_and_reports_changes(tmp_path):
    steps = []
    result = json.loads(clean(_copy(tmp_path), json.dumps({"preset": "ctf"}),
                              lambda step, label: steps.append(step)))
    assert "error" not in result
    assert os.path.isfile(result["out_path"])
    assert result["out_name"].endswith("_Curat.docx")
    assert any("caractere invizibile" in c for c in result["changes"])
    assert steps == [1, 2, 3, 4]


def test_clean_unknown_preset_falls_back_to_default(tmp_path):
    result = json.loads(clean(_copy(tmp_path), json.dumps({"preset": "nu-exista"})))
    assert "error" not in result


def test_scan_reports_generator_fingerprint(tmp_path):
    result = json.loads(scan(_copy(tmp_path)))
    assert result["verdict_code"] != "none"
    assert result["report"]


def test_broken_file_gives_message_without_internal_path(tmp_path):
    bad = tmp_path / "stricat.docx"
    bad.write_bytes(b"nu e zip")
    for result in (json.loads(clean(str(bad), "{}")), json.loads(scan(str(bad)))):
        assert result["error"]
        assert str(tmp_path) not in result["error"]


def test_web_modules_do_not_need_tk_or_windows():
    # build_site.py nu copiază gui.py și pdf_export.py: web_api nu are voie să le importe
    code = ("import sys, docxclean.web_api; "
            "bad = [m for m in ('tkinter', 'customtkinter', 'docxclean.gui', 'docxclean.clean.pdf_export') "
            "if m in sys.modules]; print(bad); sys.exit(1 if bad else 0)")
    run = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True,
                         cwd=os.path.dirname(os.path.dirname(__file__)))
    assert run.returncode == 0, run.stdout + run.stderr


def test_check_returns_report_page_and_annotated_copy(tmp_path):
    from docxclean.web_api import check
    result = json.loads(check(_copy(tmp_path)))
    assert result["html"].startswith("<!DOCTYPE html>")
    assert result["out_name"].endswith("_Verificare.docx")
    assert os.path.isfile(result["out_path"])
    assert result["total"] > 0


def test_title_requires_mandatory_fields_and_then_adds_page(tmp_path):
    from docxclean.web_api import title, title_fields
    path = _copy(tmp_path)
    fields = json.loads(title_fields())
    assert any(f["required"] for f in fields)
    missing = json.loads(title(path, json.dumps({"tema": "X"})))
    assert "Completează" in missing["error"]
    values = {f["key"]: f["default"] or "Test" for f in fields}
    result = json.loads(title(path, json.dumps(values)))
    assert "error" not in result and os.path.isfile(result["out_path"])


def test_profiles_list_builtin_and_limits():
    from docxclean.web_api import profiles
    data = json.loads(profiles())
    assert {p["id"] for p in data["builtin"]} >= {"ctf", "universal"}
    assert data["default"] in {p["id"] for p in data["builtin"]}
    assert data["limits"]["size"][0] < data["limits"]["size"][1]


def test_clean_uses_custom_profile_from_phone_settings(tmp_path):
    from docx import Document
    from docx.shared import Mm
    custom = {"id": "custom", "name": "Propriu", "margin_left": 40, "margin_right": 10,
              "margin_top": 20, "margin_bottom": 20}
    result = json.loads(clean(_copy(tmp_path), json.dumps({"profile": custom, "toc": False})))
    section = Document(result["out_path"]).sections[0]
    assert abs(section.left_margin - Mm(40)) < Mm(1)
    assert abs(section.right_margin - Mm(10)) < Mm(1)


def test_clean_accepts_text_files(tmp_path):
    src = tmp_path / "notite.md"
    src.write_text("# Introducere\n\nUn paragraf scurt despre proiect.\n", encoding="utf-8")
    result = json.loads(clean(str(src), "{}"))
    assert "error" not in result
    assert result["out_name"].endswith(".docx")


def test_check_text_file_skips_generator_fingerprint(tmp_path):
    from docxclean.web_api import check
    src = tmp_path / "lucrare.txt"
    src.write_text("Este important de menționat că acest proiect este unul vast.\n", encoding="utf-8")
    result = json.loads(check(str(src), json.dumps({"kinds": ["ai_style"]})))
    assert result["verdict_code"] == "na"
    assert set(result["counts"]) <= {"ai_style"}


def test_compare_group_and_versions_from_phone(tmp_path):
    from docxclean.web_api import compare_group, compare_versions
    same = ("Rețelele de calculatoare permit schimbul de date între dispozitive aflate "
            "la distanță prin protocoale standardizate și echipamente dedicate.\n")
    a = tmp_path / "a.txt"
    b = tmp_path / "b.txt"
    a.write_text(same + "Prima lucrare are și o concluzie proprie despre subiect.\n", encoding="utf-8")
    b.write_text(same + "A doua lucrare vorbește despre altceva în final.\n", encoding="utf-8")
    group = json.loads(compare_group(json.dumps([str(a), str(b)])))
    assert group["pairs"][0]["share"] > 30
    assert "<mark" in group["html"]

    old = _copy(tmp_path)
    new = tmp_path / "nou.docx"
    from docx import Document
    doc = Document(old)
    doc.add_paragraph("Un paragraf nou adăugat la sfârșit.")
    doc.save(new)
    versions = json.loads(compare_versions(json.dumps([old, str(new)])))
    assert versions["inserted"] > 0
    assert os.path.isfile(versions["out_path"])


def test_phone_review_lists_changes_and_puts_rejected_ones_back(tmp_path):
    from docx import Document

    from docxclean.web_api import review, review_apply
    original = _copy(tmp_path)
    cleaned = json.loads(clean(original, "{}"))["out_path"]
    changes = json.loads(review(json.dumps([original, cleaned])))["changes"]
    assert changes
    changed = next(c for c in changes if c["kind"] == "changed")
    result = json.loads(review_apply(json.dumps([original, cleaned]),
                                     json.dumps({"rejected": [changed["id"]]})))
    assert result["undone"] == 1
    texts = [" ".join(p.text.split()) for p in Document(result["out_path"]).paragraphs]
    assert changed["old"] in texts


def test_phone_check_uses_own_phrases_and_returns_style(tmp_path):
    from docxclean.web_api import check
    path = _copy(tmp_path)
    plain = json.loads(check(path, json.dumps({"kinds": ["typo", "ai_style"]})))
    own = json.loads(check(path, json.dumps({"kinds": ["typo", "ai_style"], "phrases": [
        {"text": "umbrire și bordură", "kind": "ai_style"}, {"text": "", "kind": "ai"}]})))
    assert own["total"] == plain["total"] + 1
    assert set(own["style"]) in (set(), {"sentence", "word", "variety"})


def test_phone_style_check_flags_the_odd_work():
    from docxclean.web_api import style_check
    usual = {"sentence": 14.0, "word": 5.0, "variety": 0.5}
    metrics = {"a.docx": usual, "b.docx": usual, "c.docx": usual,
               "d.docx": {"sentence": 30.0, "word": 7.5, "variety": 0.5}, "e.docx": {}}
    assert json.loads(style_check(json.dumps({"metrics": metrics})))["outliers"] == ["d.docx"]
