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
            "bad = [m for m in ('tkinter', 'customtkinter', 'docxclean.gui', 'docxclean.pdf_export') "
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
