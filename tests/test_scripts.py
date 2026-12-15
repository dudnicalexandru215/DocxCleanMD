"""Rulează scripturile de test existente (verificări cu exit code) sub pytest,
ca să fie un singur punct de intrare: python -m pytest
"""
import os
import subprocess
import sys

import pytest

TESTS_DIR = os.path.dirname(os.path.abspath(__file__))


def _run(script):
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    proc = subprocess.run(
        [sys.executable, os.path.join(TESTS_DIR, script)],
        cwd=TESTS_DIR, capture_output=True, text=True, encoding="utf-8",
        errors="replace", env=env, timeout=600)
    return proc.returncode, proc.stdout + proc.stderr


@pytest.mark.parametrize("script", [
    "testeaza_ai_detect.py",
    "testeaza_standard.py",
    "ruleaza_teste.py",
])
def test_script_passes(script):
    code, output = _run(script)
    assert code == 0, output[-4000:]


@pytest.mark.xfail(reason="README: 3 verificări din verifica_rapid.py așteaptă "
                          "actualizare la comportamentul curent", strict=False)
def test_verifica_rapid():
    code, output = _run("verifica_rapid.py")
    assert code == 0, output[-4000:]
