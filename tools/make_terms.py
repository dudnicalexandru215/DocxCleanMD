#!/usr/bin/env python3
"""
Generează assets/dict/terms_tech.txt: termenii IT în engleză pe care dicționarul
românesc nu-i știe („markdown”, „GitHub”, „middleware”), ca ortografia să nu-i marcheze.

Sursa: listele cspell @cspell/dict-software-terms și @cspell/dict-fullstack
(licență MIT, Street Side Software), versiuni fixate mai jos. Rulat o dată, la
schimbarea versiunilor; fișierul rezultat e în repo, programul nu descarcă nimic.

    python tools/make_terms.py
"""

import gzip
import io
import json
import os
import re
import tarfile
import urllib.request

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "assets", "dict", "terms_tech.txt")
LICENSE_OUT = os.path.join(ROOT, "assets", "dict", "LICENSE_cspell.txt")
PACKAGES = {
    "@cspell/dict-software-terms": ("5.4.16", ["softwareTerms.txt.gz", "software-tools.txt",
                                               "networkingTerms.txt", "webServices.txt",
                                               "computing-acronyms.txt"]),
    "@cspell/dict-fullstack": ("3.2.11", ["fullstack.txt"]),
}
# listele cspell au și „cuvinte” hex (0ff1ce, 8badf00d) și fragmente de compuse (*Auth*)
_WORD_RE = re.compile(r"^[A-Za-z][A-Za-z0-9.+#_-]*$")
_HEX_RE = re.compile(r"^[0-9a-fA-F]+$")


def _tarball(name, version):
    url = f"https://registry.npmjs.org/{name}/{version}"
    with urllib.request.urlopen(url, timeout=30) as r:
        meta = json.load(r)
    with urllib.request.urlopen(meta["dist"]["tarball"], timeout=60) as r:
        return tarfile.open(fileobj=io.BytesIO(r.read()), mode="r:gz")


def main():
    words, license_text = set(), ""
    for name, (version, files) in PACKAGES.items():
        tar = _tarball(name, version)
        for member in files:
            data = tar.extractfile(f"package/dict/{member}").read()
            if member.endswith(".gz"):
                data = gzip.decompress(data)
            for line in data.decode("utf-8").splitlines():
                word = line.strip()
                if _WORD_RE.match(word) and not (_HEX_RE.match(word) and any(c.isdigit() for c in word)):
                    words.add(word)
        license_text = tar.extractfile("package/LICENSE").read().decode("utf-8")
    header = ["# Termeni IT pentru ortografie (docxclean/check/spelling.py).",
              "# Din " + ", ".join(f"{n} {v[0]}" for n, v in PACKAGES.items())
              + "; licență MIT, vezi LICENSE_cspell.txt.",
              "# Generat de tools/make_terms.py, nu se editează de mână."]
    with open(OUT, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(header + sorted(words, key=str.lower)) + "\n")
    with open(LICENSE_OUT, "w", encoding="utf-8", newline="\n") as f:
        f.write(license_text)
    print(f"{OUT}: {len(words)} termeni")


if __name__ == "__main__":
    main()
