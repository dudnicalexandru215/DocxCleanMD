"""Formatele citite doar pentru text (Verificare și Comparare), fără programe externe.

Toate merg și în Pyodide, pe telefon: biblioteca standard plus lxml.
- .odt, .odp: content.xml din arhiva OpenDocument;
- .html, .htm, .epub: titluri, paragrafe, liste și blocuri de cod;
- .ipynb: celulele Markdown ca text, celulele de cod ca blocuri de cod;
- .tex: textul fără comenzile LaTeX;
- cod sursă și .zip cu proiectul: fiecare fișier e un titlu urmat de codul lui,
  ca lucrările de laborator să se poată compara între studenți și cu arhiva.
- .pptx fără python-pptx (pe telefon): textul din ppt/slides/slideN.xml.

Fișierele vin de la studenți, deci arhivele au limite (număr de fișiere,
mărime despachetată), iar XML-ul se citește cu parserul fără entități.
"""

import json
import os
import posixpath
import re
import zipfile
from html.parser import HTMLParser

from .config import parse_part

MAX_MEMBERS = 3000                 # fișiere într-o arhivă
MAX_UNPACKED = 60 * 1024 * 1024    # octeți despachetați, în total (bombă zip)
MAX_CODE_FILE = 512 * 1024         # un fișier de cod mai mare e de obicei generat sau o bibliotecă
MAX_TEXT_FILE = 20 * 1024 * 1024   # .html, .ipynb, .tex citite întregi în memorie
CODE_EXTS = {".py", ".cs", ".js", ".ts", ".jsx", ".tsx", ".java", ".kt", ".c", ".h", ".cpp",
             ".hpp", ".php", ".sql", ".css", ".scss", ".go", ".rb", ".vb", ".swift", ".dart",
             ".pas", ".xaml", ".sh", ".ps1"}
# în .zip: ce nu e munca studentului (biblioteci, build, mediul Python, git)
SKIP_DIRS = {"node_modules", "bin", "obj", ".git", ".vs", ".idea", ".vscode", "venv", ".venv",
             "__pycache__", "dist", "build", "packages", "vendor", "Library", "Temp"}
ZIP_TEXT_EXTS = {".md", ".txt", ".html", ".htm"}

_NS = {"text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
       "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
       "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
       "opf": "http://www.idpf.org/2007/opf",
       "c": "urn:oasis:names:tc:opendocument:xmlns:container"}


def _q(prefix: str, name: str) -> str:
    return f"{{{_NS[prefix]}}}{name}"


# ------------------------------------------------------------------ arhive

def _open_zip(path: str) -> zipfile.ZipFile:
    try:
        archive = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError) as e:
        raise ValueError(f"Fișierul nu e o arhivă validă: {e}") from e
    infos = archive.infolist()
    if len(infos) > MAX_MEMBERS or sum(i.file_size for i in infos) > MAX_UNPACKED:
        archive.close()
        raise ValueError("Arhiva e prea mare pentru verificare (prea multe fișiere sau "
                         f"peste {MAX_UNPACKED // (1024 * 1024)} MB despachetat).")
    return archive


def _read_member(archive: zipfile.ZipFile, name: str) -> bytes:
    try:
        return archive.read(name)
    except KeyError as e:
        raise ValueError(f"În fișier lipsește partea {name}.") from e


def _read_capped(path: str) -> bytes:
    limit = MAX_TEXT_FILE
    with open(path, "rb") as f:
        raw = f.read(limit + 1)
    if len(raw) > limit:
        raise ValueError(f"Fișierul e prea mare pentru verificare (peste {limit // (1024 * 1024)} MB).")
    return raw


def _decode(raw: bytes) -> str:
    for encoding in ("utf-8-sig", "cp1250", "cp1251"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


# ------------------------------------------------------------------ blocuri

class Blocks:
    """Documentul ca listă de blocuri: ("h", text, nivel), ("p", text), ("li", text),
    ("code", text). readers.blocks_to_document face din ele un .docx."""

    def __init__(self):
        self.items = []

    def add(self, kind: str, text: str, level: int = 0):
        text = text if kind == "code" else " ".join(text.split())
        if text.strip():
            self.items.append((kind, text, level))

    def __bool__(self):
        return bool(self.items)


# ------------------------------------------------------------------ OpenDocument

def _odf_text(el) -> str:
    """Textul unui text:p / text:h: spațiile text:s, tab-urile și rândurile noi incluse."""
    parts = [el.text or ""]
    for child in el:
        tag = child.tag
        # text:s c="N" înseamnă N spații; Blocks.add le strânge oricum într-unul,
        # iar un N uriaș dintr-un fișier făcut anume ar umple memoria
        if tag in (_q("text", "s"), _q("text", "tab"), _q("text", "line-break")):
            parts.append(" ")
        elif tag != _q("text", "note"):       # notele de subsol nu intră în textul paragrafului
            parts.append(_odf_text(child))
        parts.append(child.tail or "")
    return "".join(parts)


def odf_blocks(path: str) -> Blocks:
    """.odt și .odp: titlurile (text:h cu nivelul lor), paragrafele și listele."""
    with _open_zip(path) as archive:
        root = parse_part(_read_member(archive, "content.xml"))
    blocks = Blocks()
    for el in root.iter(_q("text", "h"), _q("text", "p")):
        if el.tag == _q("text", "h"):
            level = int(el.get(_q("text", "outline-level"), "1") or 1)
            blocks.add("h", _odf_text(el), min(level, 3))
            continue
        # paragraful dintr-o listă rămâne un singur bloc; cele imbricate le ia iter()
        if any(a.tag == _q("text", "p") for a in el.iterancestors()):
            continue
        inside_list = any(a.tag == _q("text", "list-item") for a in el.iterancestors())
        blocks.add("li" if inside_list else "p", _odf_text(el))
    if not blocks:
        raise ValueError("Documentul nu are text.")
    return blocks


def pptx_text_from_zip(path: str) -> str:
    """Textul diapozitivelor fără python-pptx (pe telefon): <a:p> din slideN.xml, în ordine."""
    with _open_zip(path) as archive:
        names = [n for n in archive.namelist()
                 if re.fullmatch(r"ppt/(slides/slide|notesSlides/notesSlide)\d+\.xml", n)]
        names.sort(key=lambda n: ("notes" in n, int(re.search(r"(\d+)\.xml$", n).group(1))))
        parts = []
        for name in names:
            root = parse_part(archive.read(name))
            for p in root.iter(_q("a", "p")):
                text = "".join(t.text or "" for t in p.iter(_q("a", "t")))
                if text.strip():
                    parts.append(text)
    if not parts:
        raise ValueError("Prezentarea nu are text.")
    return "\n\n".join(parts)


# ------------------------------------------------------------------ HTML și EPUB

class _HtmlBlocks(HTMLParser):
    _HEADINGS = {"h1": 1, "h2": 2, "h3": 3, "h4": 3, "h5": 3, "h6": 3}
    _BREAKS = {"p", "div", "section", "article", "li", "tr", "br", "blockquote", "td", "th",
               "header", "footer", "main", "figcaption", "dd", "dt"}
    _SKIP = {"script", "style", "head", "nav", "noscript", "svg", "template"}

    def __init__(self, blocks: Blocks):
        super().__init__(convert_charrefs=True)
        self.blocks = blocks
        self.buf = []
        self.kind, self.level = "p", 0
        self.skip = 0
        self.pre = 0

    def _flush(self):
        text = "".join(self.buf)
        self.buf = []
        if self.pre:
            self.blocks.add("code", text.strip("\n"))
        else:
            self.blocks.add(self.kind, text, self.level)
        self.kind, self.level = "p", 0

    def handle_starttag(self, tag, attrs):
        if tag in self._SKIP:
            self.skip += 1
        elif tag == "pre":
            self._flush()
            self.pre += 1
        elif tag in self._HEADINGS:
            self._flush()
            self.kind, self.level = "h", self._HEADINGS[tag]
        elif tag in self._BREAKS and not self.pre:
            self._flush()
            if tag == "li":
                self.kind = "li"

    def handle_endtag(self, tag):
        if tag in self._SKIP:
            self.skip = max(0, self.skip - 1)
        elif tag == "pre" and self.pre:
            self._flush()
            self.pre -= 1
        elif (tag in self._HEADINGS or tag in self._BREAKS) and not self.pre:
            self._flush()

    def handle_data(self, data):
        if not self.skip:
            self.buf.append(data)

    def close(self):
        super().close()
        self._flush()


def html_blocks(html: str, blocks: Blocks = None) -> Blocks:
    blocks = blocks if blocks is not None else Blocks()
    parser = _HtmlBlocks(blocks)
    parser.feed(html)
    parser.close()
    return blocks


def html_file_blocks(path: str) -> Blocks:
    blocks = html_blocks(_decode(_read_capped(path)))
    if not blocks:
        raise ValueError("Pagina nu are text.")
    return blocks


def epub_blocks(path: str) -> Blocks:
    """Capitolele în ordinea din spine-ul cărții (META-INF/container.xml -> .opf)."""
    with _open_zip(path) as archive:
        container = parse_part(_read_member(archive, "META-INF/container.xml"))
        rootfile = next(container.iter(_q("c", "rootfile")), None)
        if rootfile is None:
            raise ValueError("Cartea .epub nu are lista capitolelor.")
        opf_path = rootfile.get("full-path", "")
        opf = parse_part(_read_member(archive, opf_path))
        base = posixpath.dirname(opf_path)
        items = {i.get("id"): i.get("href") for i in opf.iter(_q("opf", "item"))}
        blocks = Blocks()
        seen, budget = set(), MAX_UNPACKED
        for ref in opf.iter(_q("opf", "itemref")):
            href = items.get(ref.get("idref"))
            name = posixpath.join(base, href) if href else ""
            if not name or name in seen:      # același capitol de mai multe ori în spine
                continue
            seen.add(name)
            raw = _read_member(archive, name)
            budget -= len(raw)
            if budget < 0:
                raise ValueError("Cartea e prea mare pentru verificare.")
            html_blocks(_decode(raw), blocks)
    if not blocks:
        raise ValueError("Cartea nu are text.")
    return blocks


# ------------------------------------------------------------------ Jupyter, LaTeX

def ipynb_markdown(path: str) -> str:
    """Caietul Jupyter ca Markdown: celulele de cod între ``` (rezultatele nu intră)."""
    raw = _read_capped(path)
    try:
        notebook = json.loads(_decode(raw))
    except ValueError as e:
        raise ValueError(f"Caietul .ipynb nu e JSON valid: {e}") from e
    parts = []
    for cell in notebook.get("cells", []) if isinstance(notebook, dict) else []:
        source = cell.get("source", "")
        source = "".join(source) if isinstance(source, list) else str(source)
        if not source.strip():
            continue
        parts.append(f"```\n{source}\n```" if cell.get("cell_type") == "code" else source)
    if not parts:
        raise ValueError("Caietul nu are celule cu text sau cod.")
    return "\n\n".join(parts)


_TEX_SECTION = re.compile(r"\\(chapter|section|subsection|subsubsection)\*?\{([^{}]*)\}")
_TEX_CODE_ENVS = ("verbatim", "lstlisting", "minted")
# opțiunile de după \begin{lstlisting}[...] sau \begin{minted}{python}, ancorate la început
_TEX_ENV_ARGS = re.compile(r"(?:\[[^\]\n]*\]|\{[^}\n]*\})*")
_TEX_KEEP = re.compile(r"\\(?:textbf|textit|emph|underline|texttt|textsc|mbox|text)\{([^{}]*)\}")
_TEX_COMMAND = re.compile(r"\\[a-zA-Z@]+\*?(?:\[[^\]]*\])?(?:\{[^{}]*\})?")
_TEX_LEVELS = {"chapter": 1, "section": 1, "subsection": 2, "subsubsection": 3}


def tex_blocks(path: str) -> Blocks:
    """LaTeX: titlurile din \\section, codul din verbatim/lstlisting, restul fără comenzi."""
    tex = _decode(_read_capped(path))
    if "\\begin{document}" in tex:
        tex = tex.split("\\begin{document}", 1)[1].split("\\end{document}", 1)[0]
    tex = re.sub(r"(?<!\\)%.*", "", tex)                   # comentariile
    blocks = Blocks()
    pos = 0
    while True:
        start, env = _next_code_env(tex, pos)
        if start < 0:
            break
        body = start + len(f"\\begin{{{env}}}")
        body = _TEX_ENV_ARGS.match(tex, body).end()
        end = tex.find(f"\\end{{{env}}}", body)
        if end < 0:                                # fără sfârșit: restul e text obișnuit
            break
        _tex_text(tex[pos:start], blocks)
        blocks.add("code", tex[body:end].strip("\n"))
        pos = end + len(f"\\end{{{env}}}")
    _tex_text(tex[pos:], blocks)
    if not blocks:
        raise ValueError("Fișierul .tex nu are text.")
    return blocks


def _next_code_env(tex: str, pos: int):
    found = [(tex.find(f"\\begin{{{env}}}", pos), env) for env in _TEX_CODE_ENVS]
    found = [f for f in found if f[0] >= 0]
    return min(found) if found else (-1, "")


def _tex_text(tex: str, blocks: Blocks):
    for chunk in re.split(r"\n\s*\n", tex):
        pos = 0
        for m in _TEX_SECTION.finditer(chunk):
            _tex_paragraph(chunk[pos:m.start()], blocks)
            blocks.add("h", m.group(2), _TEX_LEVELS[m.group(1)])
            pos = m.end()
        _tex_paragraph(chunk[pos:], blocks)


def _tex_paragraph(text: str, blocks: Blocks):
    for _ in range(3):                                      # comenzi imbricate: \textbf{\emph{x}}
        text = _TEX_KEEP.sub(r"\1", text)
    text = _TEX_COMMAND.sub(" ", text).replace("~", " ").replace("{", "").replace("}", "")
    blocks.add("p", text.replace("\\\\", " "))


# ------------------------------------------------------------------ cod sursă

def code_blocks(path: str) -> Blocks:
    with open(path, "rb") as f:
        raw = f.read(MAX_CODE_FILE + 1)
    if len(raw) > MAX_CODE_FILE:
        raise ValueError("Fișierul de cod e prea mare (probabil generat sau o bibliotecă).")
    blocks = Blocks()
    blocks.add("h", os.path.basename(path), 1)
    blocks.add("code", _decode(raw))
    return blocks


def zip_blocks(path: str) -> Blocks:
    """Proiectul din .zip: fiecare fișier de cod sau text, cu calea lui ca titlu.
    Bibliotecile și folderele de build nu intră (SKIP_DIRS)."""
    blocks = Blocks()
    with _open_zip(path) as archive:
        for info in sorted(archive.infolist(), key=lambda i: i.filename):
            name = info.filename
            parts = name.split("/")
            ext = posixpath.splitext(name)[1].lower()
            if info.is_dir() or any(p in SKIP_DIRS for p in parts[:-1]) \
                    or info.file_size > MAX_CODE_FILE or ext not in CODE_EXTS | ZIP_TEXT_EXTS:
                continue
            text = _decode(archive.read(info))
            blocks.add("h", name, 2)
            if ext in (".html", ".htm"):
                html_blocks(text, blocks)
            elif ext in (".md", ".txt"):
                for chunk in re.split(r"\n\s*\n", text):
                    blocks.add("p", chunk)
            else:
                blocks.add("code", text)
    if not blocks:
        raise ValueError("Arhiva nu are fișiere de cod sau text de verificat.")
    return blocks
