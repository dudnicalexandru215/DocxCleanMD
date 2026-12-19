#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Rulează documentele din 01_intrari\\ prin aplicația DocxClean MD (clasa
DocxCleanApp din main.py — același cod ca în exe), în folderul separat
02_test_rulare\\, apoi verifică automat fiecare rezultat *_Curat.docx.

Raport: 03_raport\\RAPORT_TESTE.txt   (exit code 0 = toate verificările trec)

Rulare:  python ruleaza_teste.py
"""
import os
import shutil
import sys
import time
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import nsmap, qn

nsmap.setdefault("v", "urn:schemas-microsoft-com:vml")

from tkinterdnd2 import TkinterDnD  # noqa: E402

import main as app_main  # noqa: E402
from docxclean.workspace.settings import Settings  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
INTRARI = os.path.join(HERE, "01_intrari")
RULARE = os.path.join(HERE, "02_test_rulare")
RAPORT_DIR = os.path.join(HERE, "03_raport")
os.makedirs(RULARE, exist_ok=True)
os.makedirs(RAPORT_DIR, exist_ok=True)

RESULTS = []


def check(doc_name, name, fn):
    try:
        ok, detail = fn()
    except Exception as e:
        ok, detail = False, f"EXCEPȚIE: {type(e).__name__}: {e}"
    RESULTS.append((doc_name, name, bool(ok), str(detail)))
    print(f"[{'PASS' if ok else 'FAIL'}] {doc_name} :: {name} | {detail}")
    return ok


def full_text(d):
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                parts += [p.text for p in c.paragraphs]
    return "\n".join(parts)


def body_child_index(d, predicate):
    body = d.element.body
    for i, child in enumerate(body):
        if predicate(child):
            return i
    return -1


def para_text_of(el):
    return "".join((t.text or "") for t in el.iter(qn("w:t")))


def generic_checks(doc_name, src_path, out_path):
    d = Document(out_path)
    src = Document(src_path)
    txt = full_text(d)
    body_xml_tags = [el.tag for el in d.element.iter()]
    yield ("ieșire deschisă de python-docx", lambda: (len(d.paragraphs) > 0, f"paragrafe={len(d.paragraphs)}"))
    yield ("fără markdown ('##', '**', linie '---')",
           lambda: ("##" not in txt and "**" not in txt and "\n---\n" not in txt and not txt.startswith("---"),
                    f"##={'##' in txt} **={'**' in txt}"))
    yield ("fără ghilimele drepte '\"'",
           lambda: ('"' not in txt, f"nr. ghilimele drepte={txt.count(chr(34))}"))
    yield ("fără ZWSP / NBSP",
           lambda: ("\u200b" not in txt and "\u00a0" not in txt, "scanare text complet"))
    yield ("fără w:shd / w:highlight în corp",
           lambda: (not any(t.endswith("}shd") or t.endswith("}highlight") for t in body_xml_tags),
                    "scanare XML corp"))
    s0 = d.sections[0]
    def margins():
        vals = (round(s0.page_width.mm), round(s0.page_height.mm), round(s0.left_margin.mm),
                round(s0.right_margin.mm), round(s0.top_margin.mm), round(s0.bottom_margin.mm))
        return vals == (210, 297, 30, 10, 20, 20), f"A4+margini CTF (L/R/T/B)={vals}"
    yield ("A4 + margini 30/10/20/20", margins)
    def toc_count():
        n = 0
        for el in d.element.iter():
            if el.tag == qn("w:fldSimple") and "TOC" in (el.get(qn("w:instr")) or ""):
                n += 1
            if el.tag == qn("w:instrText") and el.text and "TOC" in el.text:
                n += 1
        return n == 1, f"TOC={n}"
    yield ("exact un câmp TOC", toc_count)
    def page_field():
        ok = False
        for sec in d.sections:
            for instr in sec.footer._element.iter(qn("w:instrText")):
                if instr.text and "PAGE" in instr.text:
                    ok = True
        return ok, "căutare w:instrText PAGE în subsol"
    yield ("numerotare pagini (PAGE în subsol)", page_field)
    yield ("prima pagină diferită (titlu fără număr)",
           lambda: (bool(s0.different_first_page_header_footer), f"diffFirst={s0.different_first_page_header_footer}"))
    yield ("imagini inline păstrate",
           lambda: (len(d.inline_shapes) == len(src.inline_shapes),
                    f"in={len(src.inline_shapes)} out={len(d.inline_shapes)}"))
    def fonts():
        bad = []
        for p in app_main.iter_all_paragraphs(d):
            for r_el in p._p.iter(qn("w:r")):
                if app_main._run_has_image(r_el):
                    continue
                t = "".join((t.text or "") for t in r_el.iter(qn("w:t")))
                if not t:
                    continue
                name = app_main._run_font_name(r_el)
                if name and ("Courier" in name or "Consolas" in name):
                    if "Courier" not in name:
                        bad.append(f"cod:{name!r}")
                    continue
                if name != "Times New Roman":
                    bad.append(f"{name!r}:{t[:25]!r}")
        return not bad, f"abateri={bad[:4]}"
    yield ("font TNR pe tot textul (Courier doar cod)", fonts)
    def colors():
        bad = []
        for p in app_main.iter_all_paragraphs(d):
            for r in p.runs:
                if not r.text:
                    continue
                try:
                    rgb = r.font.color.rgb
                except Exception:
                    rgb = None
                if rgb is not None and str(rgb) != "000000":
                    bad.append(str(rgb))
        return not bad, f"culori non-negru={sorted(set(bad))[:4]}"
    yield ("culoare neagră pe run-uri", colors)
    def normal_style():
        st = d.styles["Normal"]
        return (st.font.name == "Times New Roman" and st.font.size is not None
                and abs(st.font.size.pt - 12) < 0.01,
                f"{st.font.name}/{st.font.size.pt if st.font.size else None}")
    yield ("stil Normal TNR 12", normal_style)
    yield ("limba ro-RO în stiluri",
           lambda: ("ro-RO" in d.styles.element.xml, "scanare styles.xml"))
    def table_style():
        if not d.tables:
            return True, "fără tabele"
        names = [t.style.name if t.style else None for t in d.tables]
        return all(n == "Table Grid" for n in names), f"stiluri={names}"
    yield ("tabele fără stil colorat (Table Grid)", table_style)
    def zip_scan():
        z = zipfile.ZipFile(out_path)
        hits = []
        n_styles = None
        for n in z.namelist():
            if not n.endswith(".xml"):
                continue
            x = z.read(n).decode("utf-8", "ignore")
            for probe in ("2F5496", "4472C4", "1F4E79", "2E74B5", "5B9BD5", "0563C1", "4F81BD"):
                if probe in x:
                    hits.append(f"{n}:{probe}x{x.count(probe)}")
            if n.endswith("styles.xml"):
                n_styles = x.count("<w:style ")
                for probe in ("Calibri", "Cambria", "themeColor", "w:shd",
                              "Light Shading", "w:lsdException"):
                    if probe in x:
                        hits.append(f"styles.xml:{probe}x{x.count(probe)}")
        ok = not hits and n_styles is not None and n_styles <= 40
        return ok, f"stiluri={n_styles} urme={hits[:5]}"
    yield ("scanare ZIP: fără urme în styles/theme/numbering/fontTable", zip_scan)


def caption_positions(doc_name, d, fig_caption, tab_caption):
    def _fig():
        cap_i = body_child_index(d, lambda el: el.tag == qn("w:p") and fig_caption in para_text_of(el))
        img_i = body_child_index(d, lambda el: el.tag == qn("w:p") and el.find(".//" + qn("w:drawing")) is not None)
        return (cap_i > img_i >= 0, f"legenda@{cap_i} imagine@{img_i} (se cere legenda DUPĂ imagine)")
    def _tab():
        cap_i = body_child_index(d, lambda el: el.tag == qn("w:p") and tab_caption in para_text_of(el))
        tbl_i = body_child_index(d, lambda el: el.tag == qn("w:tbl"))
        return (0 <= cap_i < tbl_i, f"legenda@{cap_i} tabel@{tbl_i} (se cere legenda ÎNAINTE de tabel)")
    check(doc_name, "legendă figură după imagine", _fig)
    check(doc_name, "legendă tabel înaintea tabelului", _tab)


def specific_checks(doc_name, src_path, out_path):
    d = Document(out_path)
    txt = full_text(d)
    all_xml = d.element.xml
    for sec in d.sections:
        try:
            all_xml += sec.header._element.xml + sec.footer._element.xml
        except Exception:
            pass
    if doc_name.startswith("01"):
        check(doc_name, "fără prefix 'Capitolul' în titluri",
              lambda: (not any("Capitolul" in (p.text or "") for p in d.paragraphs
                               if p.style and "Heading" in (p.style.name or "")),
                       str([(p.style.name, p.text[:30]) for p in d.paragraphs
                            if p.style and "Heading" in (p.style.name or "")][:4])))
        def ctx_h2():
            for p in d.paragraphs:
                if "Context actual" in p.text:
                    return (p.style.name == "Heading 2", f"stil={p.style.name}")
            return False, "titlul nu a fost găsit"
        check(doc_name, "'1.1. Context actual' devine Heading 2", ctx_h2)
        check(doc_name, "ghilimele românești convertite",
              lambda: ("„sistemele inteligente" in txt, "căutare „sistemele"))
        check(doc_name, "watermark DRAFT (anchor) eliminat",
              lambda: ("DRAFT" not in all_xml, "scanare corp+antete"))
        caption_positions(doc_name, d, "Figura 1.", "Tabelul 1.")
        def bib():
            in_bib, found = False, []
            for p in d.paragraphs:
                if p.style and "Heading" in (p.style.name or ""):
                    in_bib = "IBLIOGRAFIE" in p.text.upper()
                    continue
                if in_bib and p.text.strip():
                    ind = p.paragraph_format.first_line_indent
                    found.append(round(ind.mm, 1) if ind is not None else None)
            return bool(found) and all(v == -10.0 for v in found), f"indent bibliografie={found} mm (= -1 cm)"
        check(doc_name, "bibliografie indent suspendat -1cm", bib)
    if doc_name.startswith("02"):
        check(doc_name, "watermark DRAFT (VML textpath) eliminat",
              lambda: ("DRAFT" not in all_xml, "scanare corp+antete"))
        check(doc_name, "sigla VML legitimă păstrată (v:imagedata prezent)",
              lambda: ("imagedata" in all_xml, "w:pict cu imagine, fără text — protecție imagini"))
        def code():
            for p in d.paragraphs:
                if "def proceseaza" in p.text:
                    rr = [(r.font.name, (r.font.size.pt if r.font.size else None)) for r in p.runs if r.text]
                    return (all(n == "Courier New" and s == 10.0 for n, s in rr), f"run-uri cod={rr}")
            return False, "paragraful de cod nu a fost găsit"
        check(doc_name, "cod Courier New 10pt", code)
        def hdr():
            t = "".join(p.text for p in d.sections[0].header.paragraphs)
            return ("Raport de testare" in t, f"antet={t[:50]!r}")
        check(doc_name, "antetul propriu păstrat", hdr)
        def letter():
            for p in d.paragraphs:
                if "REZULTATE" in p.text.upper() and "DISCUȚII" in p.text.upper():
                    return ("c)" not in p.text and p.text.strip().startswith("2."), f"titlu={p.text!r} stil={p.style.name}")
            return False, "titlul nu a fost găsit"
        check(doc_name, "'2. c) ...' curățat (fără literă)", letter)
        caption_positions(doc_name, d, "Figura 1.", "Tabelul 1.")
        check(doc_name, "celulă unită păstrată (gridSpan)",
              lambda: ("gridSpan" in all_xml, "scanare tabel"))
    if doc_name.startswith("03"):
        def justified():
            bad = []
            for p in d.paragraphs:
                if p.text.startswith(("Notițe", "La final", "Pasul important")):
                    if p.alignment != WD_ALIGN_PARAGRAPH.JUSTIFY:
                        bad.append((p.text[:25], str(p.alignment)))
                    sizes = [r.font.size.pt if r.font.size else None for r in p.runs if r.text]
                    if sizes and any(s != 12.0 for s in sizes):
                        bad.append((p.text[:25], f"mărimi={sizes}"))
            return not bad, f"abateri={bad}"
        check(doc_name, "fără titluri => text normal (Justify, 12pt), NU pagină de titlu", justified)
        check(doc_name, "ghilimele românești convertite",
              lambda: ("„salvează" in txt, "căutare „salvează"))
    if doc_name.startswith("04"):
        def heads():
            hs = [(p.style.name, p.text.strip()) for p in d.paragraphs
                  if p.style and "Heading" in (p.style.name or "")]
            exp = [("Heading 1", "1. INTRODUCERE"), ("Heading 2", "1.1. Context"),
                   ("Heading 1", "BIBLIOGRAFIE")]
            return hs == exp, f"titluri={hs}"
        check(doc_name, "titlurile corecte rămân neschimbate", heads)
        caption_positions(doc_name, d, "Figura 1.", "Tabelul 1.")


def wait_idle(root, app, timeout=25):
    end = time.time() + timeout
    while time.time() < end:
        root.update()
        time.sleep(0.05)
        if not getattr(app, "_working", False):
            root.update()
            return True
    return False


def prepare_copies():
    made = []
    for f in sorted(os.listdir(INTRARI)):
        if not f.lower().endswith(".docx"):
            continue
        dst = os.path.join(RULARE, f)
        shutil.copy2(os.path.join(INTRARI, f), dst)
        out = os.path.join(RULARE, os.path.splitext(f)[0] + "_Curat.docx")
        if os.path.exists(out):
            os.remove(out)
        made.append((f, dst, out))
    return made


def run_through_app(files):
    """Folosește clasa reală a aplicației (DocxCleanApp), ca un utilizator real."""
    root = TkinterDnD.Tk()
    statuses = {}
    try:
        settings = Settings({}, persist=False)   # implicit: profil CTF, AI + RM + cuprins
        app = app_main.DocxCleanApp(root, settings=settings)
        for name, src, _out in files:
            app._set_file(src)
            app.start_clean()
            ok = wait_idle(root, app)
            st = app.status.cget("text")
            statuses[name] = st
            print(f"APP {name}: idle={ok} | {st}")
            check(name, "aplicația a terminat cu succes (status Salvat)",
                  lambda st=st: ("Salvat" in st, st))
    finally:
        try:
            root.destroy()
        except Exception:
            pass
    return statuses


def idempotency_second_pass(files):
    """Doc. 04 curățat o dată e deja curat: o a doua curățare nu trebuie să
    dubleze cuprinsul, numerotarea titlurilor sau să mute legendele."""
    src4 = next(((n, s, o) for n, s, o in files if n.startswith("04")), None)
    if not src4 or not os.path.isfile(src4[2]):
        return
    name, _src, out1 = src4
    second = os.path.join(RULARE, "_idempotenta")
    os.makedirs(second, exist_ok=True)
    copy2 = os.path.join(second, os.path.basename(out1))
    shutil.copy2(out1, copy2)
    out2 = app_main.process_document(copy2, True, True, add_toc=True, preset="ctf")
    d = Document(out2)
    hs = [(p.style.name, p.text.strip()) for p in d.paragraphs
          if p.style and "Heading" in (p.style.name or "")]
    exp = [("Heading 1", "1. INTRODUCERE"), ("Heading 2", "1.1. Context"),
           ("Heading 1", "BIBLIOGRAFIE")]
    check(name, "a doua curățare: titluri neschimbate (fără dublă numerotare)",
          lambda hs=hs: (hs == exp, f"titluri={hs}"))
    n_toc = sum(1 for el in d.element.iter()
                if el.tag == qn("w:fldSimple") and "TOC" in (el.get(qn("w:instr")) or ""))
    check(name, "a doua curățare: tot un singur TOC",
          lambda n=n_toc: (n == 1, f"TOC={n}"))


def main():
    files = prepare_copies()
    print(f"Documente de test: {[f[0] for f in files]}\n")
    run_through_app(files)
    for name, src, out in files:
        print(f"\n--- {name} -> {os.path.basename(out)} ---")
        if not os.path.isfile(out):
            check(name, "fișier de ieșire creat", lambda out=out: (False, f"lipsește {out}"))
            continue
        RESULTS.append((name, "fișier de ieșire creat", True, out))
        for cname, fn in generic_checks(name, src, out):
            check(name, cname, fn)
        specific_checks(name, src, out)
    idempotency_second_pass(files)

    total = len(RESULTS)
    passed = sum(1 for r in RESULTS if r[2])
    failed = [r for r in RESULTS if not r[2]]
    report = os.path.join(RAPORT_DIR, "RAPORT_TESTE.txt")
    with open(report, "w", encoding="utf-8") as fh:
        fh.write("RAPORT TESTE DocxClean MD — documente de tip AI generate local\n")
        fh.write(f"Intrări: {INTRARI}\nRulare prin aplicație: {RULARE}\n\n")
        cur = None
        for doc_name, cname, ok, detail in RESULTS:
            if doc_name != cur:
                fh.write(f"\n== {doc_name} ==\n"); cur = doc_name
            fh.write(f"[{'PASS' if ok else 'FAIL'}] {cname} | {detail}\n")
        fh.write(f"\nSUMAR: {passed}/{total} verificări trecute, {len(failed)} eșecuri.\n")
    print(f"\nSUMAR: {passed}/{total} PASS | raport: {report}")
    return 0 if not failed else 1


if __name__ == "__main__":
    sys.exit(main())
