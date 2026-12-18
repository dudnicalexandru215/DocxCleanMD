"""Pagina pentru telefon (web/) fără browser: culorile stilurilor sunt aceleași ca
la PC, iar fișierele de care are nevoie pagina există."""
import os
import re

from docxclean.ui.theme import ACCENTS, STYLES

WEB = os.path.join(os.path.dirname(os.path.dirname(__file__)), "web")
ICONS = os.path.join(os.path.dirname(WEB), "assets", "icons", "svg")


def _read(name):
    with open(os.path.join(WEB, name), encoding="utf-8") as f:
        return f.read()


def _block(css, selector):
    match = re.search(re.escape(selector) + r"\s*\{([^}]*)\}", css)
    assert match, selector
    return dict(re.findall(r"--([\w-]+):\s*([^;]+);", match.group(1)))


def test_phone_styles_match_the_pc_styles():
    css = _read("style.css")
    for name, spec in STYLES.items():
        radii = _block(css, f':root[data-style="{name}"]')
        assert radii["radius-ctrl"] == f'{spec["r_ctrl"]}px'
        assert radii["radius-panel"] == f'{spec["r_panel"]}px'
        for i, theme in enumerate(("light", "dark")):
            block = _block(css, f':root[data-style="{name}"][data-theme="{theme}"]')
            for key, pair in spec["colors"].items():
                assert block[key.replace("_", "-")] == pair[i], (name, theme, key)
    for name, colors in ACCENTS.items():
        for i, theme in enumerate(("light", "dark")):
            block = _block(css, f':root[data-accent="{name}"][data-theme="{theme}"]')
            for key, pair in colors.items():
                assert block[key.replace("_", "-")] == pair[i], (name, theme, key)


def test_style_and_accent_choices_exist_on_both_sides():
    html = _read("index.html")
    for name in STYLES:
        assert f'<option value="{name}">' in html
    for name in ACCENTS:
        assert f'<option value="{name}">' in html


def test_every_icon_the_page_uses_is_shipped():
    used = set(re.findall(r'data-icon="(\w+)"', _read("index.html")))
    used |= set(re.findall(r'icon\("(\w+)"\)', _read("app.js")))
    assert used
    missing = [name for name in used if not os.path.isfile(os.path.join(ICONS, name + ".svg"))]
    assert missing == []


def test_every_element_the_script_reads_is_in_the_page():
    html = _read("index.html")
    ids = set(re.findall(r'\$\("([\w-]+)"\)', _read("app.js")))
    missing = [i for i in ids if f'id="{i}"' not in html]
    assert missing == []


def test_worker_offers_every_function_the_page_asks_for():
    asked = set(re.findall(r'request\("(\w+)"', _read("app.js")))
    offered = set(re.search(r"const API = new Set\(\[([^\]]*)\]", _read("worker.js")).group(1)
                  .replace('"', "").replace("\n", "").replace(" ", "").split(","))
    assert asked <= offered
    from docxclean import web_api
    assert all(callable(getattr(web_api, name)) for name in offered)
