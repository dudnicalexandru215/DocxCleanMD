#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Testează editarea după standarde (descoperiri din documente umane Scribd/GOST):
cuprins manual cu puncte de trecere -> câmp TOC real; titluri structurale
promovate la Heading 1; completarea numerotării titlurilor; renumerotarea
legende­lor tabele/figuri + referințe în text; bibliografie numerotată [n] +
DOI normalizat; indent manual din spații eliminat (codul neatins);
antet de tabel repetat + cantSplit; secțiuni landscape păstrate.

Rulare:  python testeaza_standard.py   (exit 0 = toate verificările trec)
"""
import os
import re
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from docx import Document
from docx.enum.section import WD_ORIENTATION, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

import main as app_main

HERE = os.path.dirname(os.path.abspath(__file__))
RULARE = os.path.join(HERE, "_standard_rulare")
FAILURES = []


def check(name, cond, detail=""):
    print(f"[{'PASS' if cond else 'FAIL'}] {name} | {detail}")
    if not cond:
        FAILURES.append(name)
    return bool(cond)


def para_with_pagebreak_before(p):
    pPr = p._p.pPr
    return pPr is not None and pPr.find(qn("w:pageBreakBefore")) is not None


def make_doc(path):
    d = Document()
    for line in ("Ministerul Educației și Cercetării al Republicii Moldova",
                 "Universitatea de Stat — Facultatea de Informatică",
                 "Student: Student Test, grupa BD-000 ______",
                 "Conducător: ____________ (semnătura)"):
        p = d.add_paragraph(line)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # cuprins manual (bold, centrat) + intrări cu puncte de trecere
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("CUPRINS"); r.bold = True
    for entry in ("Introducere....................3",
                  "1. Capitolul întâi....................4",
                  "Bibliografie....................9"):
        d.add_paragraph(entry)

    # titlu structural manual (paragraf Normal, bold, centrat) -> promovat H1
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Introducere"); r.bold = True

    p = d.add_paragraph()
    p.add_run("    Textul introductiv cu indentare manuală din spații, nu din formatarea paragrafului.")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # cod: indentarea din spații TREBUIE păstrată
    p = d.add_paragraph()
    r = p.add_run("    cod_indentat = 1")
    r.font.name = "Consolas"

    h = d.add_paragraph(style="Heading 1")
    h.add_run("1. Capitolul întâi")
    h = d.add_paragraph(style="Heading 2")
    h.add_run("Subsecțiunea fără număr")

    d.add_paragraph("Tabelul 1. Primul tabel")
    tbl = d.add_table(rows=2, cols=2, style="Table Grid")
    tbl.cell(0, 0).text = "Câmp"; tbl.cell(0, 1).text = "Valoare"
    tbl.cell(1, 0).text = "Student"; tbl.cell(1, 1).text = "Student Test"

    d.add_paragraph("Datele din tabelul precedent sunt definitive.")
    tbl = d.add_table(rows=2, cols=2, style="Table Grid")
    tbl.cell(0, 0).text = "Indicator"; tbl.cell(0, 1).text = "Valoare"
    tbl.cell(1, 0).text = "Rânduri"; tbl.cell(1, 1).text = "2"
    # legenda celui de-al doilea tabel DUPĂ el și cu număr duplicat
    d.add_paragraph("Tabelul 1. Al doilea tabel cu număr greșit")

    d.add_paragraph("Rezultatele sunt prezentate mai jos.")
    img = os.path.join(HERE, "assets", "grafic1.png")
    img2 = os.path.join(HERE, "assets", "grafic2.png")
    if os.path.exists(img):
        d.add_paragraph("Figura 1. Imaginea inițială")  # legenda ÎNAINTEA imaginii (greșit)
        d.add_picture(img, width=Cm(12))
        pic = d.paragraphs[-1]; pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if os.path.exists(img2):
        d.add_picture(img2, width=Cm(12))
        pic = d.paragraphs[-1]; pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
        d.add_paragraph("Figura 1. A doua imagine cu număr duplicat")

    h = d.add_paragraph(style="Heading 1")
    h.add_run("Date experimentale")
    d.add_paragraph("Text de încheiere a capitolului doi, fără referințe speciale.")

    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Concluzii"); r.bold = True

    h = d.add_paragraph(style="Heading 1")
    h.add_run("Bibliografie")
    d.add_paragraph("[1] Autor Unu. Studiu important. Chișinău, 2020. doi:10.1234/abc")
    d.add_paragraph("Autor Doi. Alt studiu relevant. București, 2021.")

    # secțiune landscape la final (anexă)
    sec2 = d.add_section(WD_SECTION.NEW_PAGE)
    sec2.orientation = WD_ORIENTATION.LANDSCAPE
    sec2.page_width = Mm(297); sec2.page_height = Mm(210)
    h = d.add_paragraph(style="Heading 1")
    h.add_run("Anexa 1")
    d.add_paragraph("Tabel anexă în orientare peisaj.")

    d.save(path)
    return path


def main():
    if os.path.isdir(RULARE):
        shutil.rmtree(RULARE)
    os.makedirs(RULARE)
    src = make_doc(os.path.join(RULARE, "src_standard.docx"))
    out, _stats = app_main.process_document_with_stats(src, True, True, preset="ctf", deep_ai=True)
    doc = Document(out)
    texts = [p.text for p in doc.paragraphs]
    joined = "\n".join(texts)

    check("cuprins manual eliminat (fără puncte de trecere)",
          not any(re.search(r"\.{5,}\s*\d+\s*$", t or "") for t in texts), "")
    check("câmp TOC real prezent exact o dată",
          sum(1 for el in doc.element.iter(qn("w:fldSimple"))
              if "TOC" in (el.get(qn("w:instr")) or "")) == 1, "")
    intro = [p for p in doc.paragraphs if "INTRODUCERE" in (p.text or "").upper()]
    check("Introducere promovată la Heading 1",
          bool(intro) and intro[0].style is not None and intro[0].style.name == "Heading 1",
          str([(p.style.name if p.style else None, p.text) for p in intro[:2]]))
    check("Introducere începe pe pagină nouă",
          bool(intro) and para_with_pagebreak_before(intro[0]), "")
    sub = [p.text for p in doc.paragraphs if "Subsecțiunea" in (p.text or "")]
    check("subsecțiune nenumerotată primește 1.1.", bool(sub) and sub[0].startswith("1.1."), str(sub))
    cap2 = [p.text for p in doc.paragraphs if "DATE EXPERIMENTALE" in (p.text or "").upper()]
    check("capitol nenumerotat primește 2.", bool(cap2) and cap2[0].startswith("2."), str(cap2))
    concl = [p for p in doc.paragraphs if (p.text or "").strip().upper() == "CONCLUZII"]
    check("Concluzii promovate la Heading 1, fără număr",
          bool(concl) and concl[0].style is not None and concl[0].style.name == "Heading 1"
          and concl[0].text.strip() == "CONCLUZII",
          str([(p.style.name if p.style else None, p.text) for p in concl]))
    tab_caps = [re.match(r"\s*Tabelul\s*(\d+)", t).group(1) for t in texts
                if re.match(r"\s*Tabelul\s*\d+", t or "")]
    check("legende tabele renumerotate secvențial 1,2", tab_caps == ["1", "2"], str(tab_caps))
    fig_caps = [re.match(r"\s*Figura\s*(\d+)", t).group(1) for t in texts
                if re.match(r"\s*Figura\s*\d+", t or "")]
    check("legende figuri renumerotate secvențial 1,2", fig_caps == ["1", "2"], str(fig_caps))
    check("referință în text adăugată la figura 1", "(Figura 1)" in joined, "")
    check("referință în text adăugată la tabelul 2", "(Tabelul 2)" in joined, "")
    indent_ok = any(t.startswith("Textul introductiv") for t in texts)
    check("indent manual din spații eliminat din textul normal", indent_ok, "")
    code_ok = any((t or "").startswith("    cod_indentat") for t in texts)
    check("indentarea codului păstrată", code_ok, "")
    bib = [t for t in texts if t.startswith("[1]") or t.startswith("[2]")]
    check("bibliografie numerotată [1],[2]",
          len(bib) == 2 and bib[0].startswith("[1]") and bib[1].startswith("[2]"), str(bib))
    check("DOI normalizat la https://doi.org/", "https://doi.org/10.1234/abc" in joined
          and "doi:10.1234" not in joined, "")
    # antet repetat + cantSplit pe toate rândurile
    hdr_ok = True
    cant_ok = True
    for t in doc.tables:
        rows = list(t.rows)
        if len(rows) < 2:
            hdr_ok = False
            continue
        trPr0 = rows[0]._tr.trPr
        if trPr0 is None or trPr0.find(qn("w:tblHeader")) is None:
            hdr_ok = False
        for row in rows:
            trPr = row._tr.trPr
            if trPr is None or trPr.find(qn("w:cantSplit")) is None:
                cant_ok = False
    check("antetul primului rând repetat (tblHeader)", hdr_ok, "")
    check("rânduri ne-rupte între pagini (cantSplit)", cant_ok, "")
    landscape = any(s.page_width and s.page_height and s.page_width > s.page_height
                    for s in doc.sections)
    check("secțiunea landscape păstrată", landscape,
          str([(round(s.page_width.mm), round(s.page_height.mm)) for s in doc.sections]))

    print(f"\nFișier: {src} -> {out}")
    if FAILURES:
        print(f"SUMAR: {len(FAILURES)} EȘECURI: {FAILURES}")
        return 1
    print("SUMAR: toate verificările de standard trec")
    return 0


if __name__ == "__main__":
    sys.exit(main())
