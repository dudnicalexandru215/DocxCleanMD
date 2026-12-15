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


def _failure_summary(output):
    """Doar rândurile FAIL și finalul: în CI mesajul ajunge ca adnotare scurtă."""
    fails = [line for line in output.splitlines() if line.startswith(("FAIL", "RESULT"))]
    return "\n".join(fails) + "\n" + output[-1500:]


@pytest.mark.parametrize("script", [
    "testeaza_ai_detect.py",
    "testeaza_standard.py",
    "ruleaza_teste.py",
])
def test_script_passes(script):
    code, output = _run(script)
    assert code == 0, _failure_summary(output)


def test_verifica_rapid():
    code, output = _run("verifica_rapid.py")
    assert code == 0, _failure_summary(output)
