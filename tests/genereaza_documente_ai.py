#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generează documente .docx care imită documentele făcute cu AI / python-docx:
markdown rămas în text, toate titlurile Heading 1 (deși numerotarea e pe
niveluri), culori albastre Calibri/Cambria, highlight+umbrire, tabele colorate,
cod Consolas, legende puse greșit (Figura înaintea imaginii, Tabelul după
tabel), ghilimele drepte, spații duble/NBSP/ZWSP, paragrafe goale, watermark
DRAFT (ancorat și VML), antet existent, pagină de titlu veche etc.

Ieșire: tests\\01_intrari\\*.docx (+ imagini în tests\\assets\\).

Rulare:  python genereaza_documente_ai.py
"""
import os

from PIL import Image, ImageDraw, ImageFont

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# pt. construirea formelor VML/wps din acest script (ca în main.py)
try:
    from docx.oxml.ns import nsmap as _ns
    _ns.setdefault("v", "urn:schemas-microsoft-com:vml")
    _ns.setdefault("o", "urn:schemas-microsoft-com:office:office")
    _ns.setdefault("wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape")
except Exception:
    pass

HERE = os.path.dirname(os.path.abspath(__file__))
INTRARI = os.path.join(HERE, "01_intrari")
ASSETS = os.path.join(HERE, "assets")
os.makedirs(INTRARI, exist_ok=True)
os.makedirs(ASSETS, exist_ok=True)

ALBASTRU = RGBColor(0x2F, 0x54, 0x96)
ALBASTRU2 = RGBColor(0x44, 0x72, 0xC4)
GRI = RGBColor(0x59, 0x59, 0x59)


def _font(name="arial.ttf", size=28):
    try:
        return ImageFont.truetype(os.path.join(r"C:\Windows\Fonts", name), size)
    except Exception:
        return ImageFont.load_default()


def make_image(fname, title, bars):
    path = os.path.join(ASSETS, fname)
    img = Image.new("RGB", (900, 540), "white")
    dr = ImageDraw.Draw(img)
    dr.rectangle([0, 0, 900, 70], fill=(47, 84, 150))
    dr.text((30, 18), title, fill="white", font=_font(size=30))
    dr.line([(80, 480), (860, 480)], fill=(60, 60, 60), width=3)
    dr.line([(80, 90), (80, 480)], fill=(60, 60, 60), width=3)
    x = 140
    for label, val, col in bars:
        h = int(val * 3.2)
        dr.rectangle([x, 480 - h, x + 110, 480], fill=col)
        dr.text((x + 8, 495), label, fill=(40, 40, 40), font=_font(size=22))
        dr.text((x + 26, 480 - h - 34), str(val), fill=(40, 40, 40), font=_font(size=24))
        x += 190
    dr.text((30, 505), "Sursa datelor: generat automat pentru test", fill=(120, 120, 120), font=_font(size=18))
    img.save(path)
    return path


def shade_para(p, fill="FFF2CC"):
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:fill"), fill)
    pPr.append(shd)


def para_border(p):
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single"); bottom.set(qn("w:sz"), "12")
    bottom.set(qn("w:space"), "4"); bottom.set(qn("w:color"), "2F5496")
    pbdr.append(bottom)
    pPr.append(pbdr)


def cell_shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def P(doc, text="", style=None, font="Calibri", size=11, color=None, bold=False,
      italic=False, align=None, highlight=None, space_after=6):
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    if text:
        r = p.add_run(text)
        r.font.name = font
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        if color is not None:
            r.font.color.rgb = color
        if highlight is not None:
            r.font.highlight_color = highlight
    return p


def heading_ai(doc, text, size=16):
    """AI-typical: TOATE titlurile Heading 1, albastre, Calibri."""
    p = doc.add_paragraph(style="Heading 1")
    r = p.add_run(text)
    r.font.name = "Calibri"; r.font.size = Pt(size)
    r.bold = True; r.font.color.rgb = ALBASTRU
    return p


def empty(doc, n=1):
    for _ in range(n):
        doc.add_paragraph("")


def add_watermark_anchor(paragraph, text="DRAFT"):
    """Formă plutitoare wp:anchor behindDoc cu text — watermark clasic Word."""
    r = paragraph.add_run()
    drawing = OxmlElement("w:drawing")
    anchor = OxmlElement("wp:anchor")
    anchor.set("behindDoc", "1")
    anchor.set("simplePos", "0")
    sp = OxmlElement("wp:simplePos"); sp.set("x", "0"); sp.set("y", "0"); anchor.append(sp)
    ph = OxmlElement("wp:positionH"); ph.set("relativeFrom", "page")
    pos = OxmlElement("wp:align"); pos.text = "center"; ph.append(pos); anchor.append(ph)
    pv = OxmlElement("wp:positionV"); pv.set("relativeFrom", "page")
    pos2 = OxmlElement("wp:align"); pos2.text = "center"; pv.append(pos2); anchor.append(pv)
    ext = OxmlElement("wp:extent"); ext.set("cx", "4572000"); ext.set("cy", "1143000"); anchor.append(ext)
    ee = OxmlElement("wp:effectExtent"); ee.set("l", "0"); ee.set("t", "0"); ee.set("r", "0"); ee.set("b", "0"); anchor.append(ee)
    anchor.append(OxmlElement("wp:wrapNone"))
    docPr = OxmlElement("wp:docPr"); docPr.set("name", "Watermark"); anchor.append(docPr)
    fr = OxmlElement("wp:cNvGraphicFramePr"); anchor.append(fr)
    graphic = OxmlElement("a:graphic")
    gd = OxmlElement("a:graphicData")
    gd.set("uri", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape")
    wsp = OxmlElement("wps:wsp")
    bodyPr = OxmlElement("wps:bodyPr"); wsp.append(bodyPr)
    txbx = OxmlElement("wps:txbx")
    tb = OxmlElement("w:txbxContent")
    tp = OxmlElement("w:p"); tr = OxmlElement("w:r"); tt = OxmlElement("w:t")
    tt.text = text; tr.append(tt); tp.append(tr); tb.append(tp)
    txbx.append(tb); wsp.append(txbx)
    gd.append(wsp); graphic.append(gd); anchor.append(graphic)
    drawing.append(anchor)
    r._r.append(drawing)
    return r


def add_vml_watermark(paragraph, text="DRAFT"):
    """Formă VML (w:pict/v:textpath) — cum emitea Word formele vechi."""
    r = paragraph.add_run()
    pict = OxmlElement("w:pict")
    shape = OxmlElement("v:shape")
    shape.set("style", "position:absolute;width:300pt;height:80pt;z-index:1")
    shape.set("fillcolor", "silver"); shape.set("stroked", "f")
    tp = OxmlElement("v:textpath")
    tp.set("style", "font-family:Calibri;font-size:48pt")
    tp.set("string", text)
    shape.append(tp)
    pict.append(shape)
    r._r.append(pict)
    return r


def add_vml_logo(paragraph, img_path, doc):
    """w:pict legitim cu v:imagedata (siglă) — NU trebuie șters la curățare."""
    rId, _size = doc.part.get_or_add_image(img_path)
    r = paragraph.add_run()
    pict = OxmlElement("w:pict")
    shape = OxmlElement("v:shape")
    shape.set("style", "width:60pt;height:36pt")
    shape.set("type", "#_x0000_t75")
    fill = OxmlElement("v:fill"); fill.set("on", "f"); shape.append(fill)
    imagedata = OxmlElement("v:imagedata")
    imagedata.set(qn("r:id"), rId)
    shape.append(imagedata)
    pict.append(shape)
    r._r.append(pict)
    return r


# ----------------------------------------------------------------------
# 1) Referat tipic AI: markdown, titluri H1 toate, legende deplasate, tabel albastru
# ----------------------------------------------------------------------
def doc1(img1):
    d = Document()
    P(d, "## Raport de cercetare generat automat", size=20, color=ALBASTRU, bold=True)
    d.add_paragraph("---")
    heading_ai(d, "Capitolul 1: Introducere", 18)
    p = P(d, size=11.5)
    r = p.add_run("Inteligența artificială reprezintă **una dintre** tehnologiile definitorii ale secolului.  ")
    r.font.name = "Calibri"; r.font.size = Pt(11.5)
    r2 = p.add_run("Așa cum afirmă literatura de specialitate, \"sistemele inteligente învață din date\".\u00a0")
    r2.font.name = "Calibri"; r2.font.size = Pt(11.5); r2.font.color.rgb = ALBASTRU2
    r3 = p.add_run("Acest text conține și un caracter invizibil\u200b aici.")
    r3.font.name = "Calibri"; r3.font.size = Pt(11.5)
    r4 = p.add_run(" Punctul cheie este subliniat aici.")
    r4.font.name = "Calibri"; r4.font.size = Pt(11.5)
    r4.font.highlight_color = WD_COLOR_INDEX.YELLOW
    empty(d, 2)
    heading_ai(d, "1.1. Context actual")
    p = P(d, "Paragraf cu umbrire și bordură decorativă, cum produc generatoarele automate. "
             "*Cuvintele italic* rămân cu asteriscuri în textul brut.", size=11)
    shade_para(p, "FFF2CC"); para_border(p)
    # legenda ÎNAINTEA imaginii (greșit pentru figuri: legenda trebuie după)
    P(d, "Figura 1. Evoluția numărului de utilizatori ai instrumentelor AI.",
      size=10, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    d.add_picture(img1, width=Cm(13))
    d.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    # tabel cu legenda DUPĂ tabel (greșit pentru tabele)
    tbl = d.add_table(rows=3, cols=3, style="Light Shading Accent 1")
    data = [["Indicator", "2023", "2025"],
            ["Utilizatori (milioane)", "100", "850"],
            ["Modele lansate", "12", "97"]]
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            c = tbl.cell(i, j)
            c.text = ""
            run = c.paragraphs[0].add_run(val)
            run.font.name = "Calibri"; run.font.size = Pt(11)
            if i == 0:
                run.bold = True; run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                cell_shade(c, "2F5496")
    P(d, "Tabelul 1. Indicatori de utilizare a instrumentelor AI.",
      size=10, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    heading_ai(d, "Capitolul 2: Analiză")
    heading_ai(d, "2.1. Date rezultate")
    P(d, "• Primul rezultat important al studiului efectuat")
    P(d, "• Al doilea rezultat, cu «ghilimele franțuzești» de înlocuit")
    P(d, "* Al treilea rezultat, marcat cu asterisc markdown", style="List Bullet")
    heading_ai(d, "2.2. Interpretarea rezultatelor")
    P(d, "Concluzia este că adoptarea este rapidă şi literatura recomandă "
         "evaluarea critică a surselor generate automat.", size=11)
    heading_ai(d, "Bibliografie")
    P(d, "[1] Autor A. Inteligența artificială în educație. Chișinău, 2024.", size=11)
    P(d, "[2] Autor B. Modele generative și limitele lor. București, 2025.", size=11)
    p = d.paragraphs[0]
    add_watermark_anchor(p, "DRAFT")
    out = os.path.join(INTRARI, "01_referat_ai.docx")
    d.save(out)
    return out


# ----------------------------------------------------------------------
# 2) Raport „python-docx": pagină de titlu veche, cod Consolas, VML, tabel unit, antet
# ----------------------------------------------------------------------
def doc2(img2, logo):
    d = Document()
    for line in ["Ministerul Educaţiei şi Cercetării al Republicii Moldova",
                 "IP Colegiul Tehnic Feroviar din Bălţi", "", "",
                 "RAPORT", "la proiectul de cercetare", "",
                 "TEMA: Testarea automată a documentelor Word", "", "",
                 "Specialitatea: 000000 Specialitate de exemplu",
                 "Calificarea: Calificare de exemplu", "", "",
                 "Efectuat: Student Test", "Grupa: BD-000", "",
                 "Verificat: Profesor Test", "", "Nota: ______"]:
        P(d, line, font="Cambria", size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
    d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # antet propriu existent (8pt, gri) — trebuie păstrat, doar formatat
    hdr = d.sections[0].header.paragraphs[0]
    hr = hdr.add_run("Raport de testare software — BD-000")
    hr.font.name = "Calibri"; hr.font.size = Pt(8); hr.font.color.rgb = GRI
    # subsol vechi — va fi înlocuit de numerotarea paginilor
    d.sections[0].footer.paragraphs[0].text = "Pagina veche 1"

    heading_ai(d, "1. Testarea aplicației")
    p0 = d.paragraphs[-1]
    add_vml_watermark(p0, "DRAFT")
    P(d, "Aplicația procesează documente generate cu python-docx, cu amprentele "
         "șablonului implicit (2013, Cambria, Calibri).", font="Cambria", size=12)
    empty(d)
    heading_ai(d, "1.1. Scenariul de test", 14)
    P(d, "Codul de test arată astfel:", font="Cambria", size=12)
    for line in ["def proceseaza(doc):", "    return curata(doc, standard='RM')  # comentariu",
                 "print(proceseaza_terminat)"]:
        p = P(d, "", space_after=0)
        r = p.add_run(line)
        r.font.name = "Consolas"; r.font.size = Pt(9); r.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
    # siglă VML legitimă (imagedata, fără text) — protecție imagini/formefără text
    plogo = d.add_paragraph()
    add_vml_logo(plogo, logo, d)
    # figura: legenda înaintea imaginii (va fi mutată după de aplicație)
    P(d, "Figura 1. Rezultatele rulării testelor pe calculator.", size=10, italic=True,
      align=WD_ALIGN_PARAGRAPH.CENTER)
    d.add_picture(img2, width=Cm(14))
    # tabel cu celule unite + umbrire
    tbl = d.add_table(rows=3, cols=3, style="Light Shading Accent 1")
    merged = tbl.cell(0, 0).merge(tbl.cell(0, 2))
    merged.text = ""
    mr = merged.paragraphs[0].add_run("Rezultate testare")
    mr.bold = True; mr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    cell_shade(merged, "4472C4")
    rows = [["Test", "Rezultat", "Observații"], ["T1", "trece", "fără erori"]]
    # rândul 2 devine antet-zonă, rândul 3 date
    for j, val in enumerate(rows[0]):
        c = tbl.cell(1, j); c.text = ""
        rr = c.paragraphs[0].add_run(val); rr.bold = True
        cell_shade(c, "D9E2F3")
    for j, val in enumerate(rows[1]):
        tbl.cell(2, j).text = val
    P(d, "Tabelul 1. Sumarul rulării testelor.", size=10, italic=True,
      align=WD_ALIGN_PARAGRAPH.CENTER)
    heading_ai(d, "2. c) Rezultate și discuții", 14)
    P(d, "Testele au fost rulate pe Windows 11, cu documente generate local.", font="Cambria", size=12)
    heading_ai(d, "Bibliografie")
    P(d, "[1] Documentația python-docx. https://python-docx.readthedocs.io", font="Cambria", size=12)
    out = os.path.join(INTRARI, "02_raport_python_docx.docx")
    d.save(out)
    return out


# ----------------------------------------------------------------------
# 3) Notițe scurte FĂRĂ niciun titlu (edge case: corpul NU e pagină de titlu)
# ----------------------------------------------------------------------
def doc3():
    d = Document()
    P(d, "Notițe de lucru despre instalarea aplicației pe calculatorul din laborator.", size=11)
    p = P(d, size=11)
    r = p.add_run("Pasul important: \"salvează mai întâi o copie\" ")
    r.font.name = "Calibri"; r.font.size = Pt(11); r.font.color.rgb = ALBASTRU2
    r2 = p.add_run("a documentului original.")
    r2.font.name = "Calibri"; r2.font.size = Pt(11)
    r2.font.highlight_color = WD_COLOR_INDEX.TURQUOISE
    P(d, "• Verifică versiunea instalată", size=11)
    P(d, "• Rulează pe o copie a documentului", size=11)
    empty(d)
    P(d, "1. Primul pas descris cu cifre scrise de mână", size=11)
    P(d, "2. Al doilea pas, fără stil de listă real", size=11)
    tbl = d.add_table(rows=2, cols=2, style="Table Grid")
    tbl.cell(0, 0).text = "Element"; tbl.cell(0, 1).text = "Stare"
    tbl.cell(1, 0).text = "Copie de siguranță"; tbl.cell(1, 1).text = "făcută"
    cell_shade(tbl.cell(0, 0), "BFBFBF"); cell_shade(tbl.cell(0, 1), "BFBFBF")
    P(d, "La final, documentul de notițe nu are capitole și nu trebuie centrat ca o pagină de titlu.", size=11)
    out = os.path.join(INTRARI, "03_notite_fara_titlu.docx")
    d.save(out)
    return out


# ----------------------------------------------------------------------
# 4) Document deja curat, corect formatat (control: nu trebuie stricat / dublat)
# ----------------------------------------------------------------------
def doc4(img1):
    d = Document()
    for line in ["Ministerul Educației și Cercetării al Republicii Moldova",
                 "IP Colegiul Tehnic Feroviar din Bălți", "", "RAPORT", "",
                 "TEMA: Document de control deja curat", "", "",
                 "Efectuat: Student Control", "Grupa: BD-001"]:
        P(d, line, font="Times New Roman", size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
    d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    h = d.add_paragraph(style="Heading 1")
    r = h.add_run("1. INTRODUCERE"); r.font.name = "Times New Roman"; r.font.size = Pt(14); r.bold = True
    h2 = d.add_paragraph(style="Heading 2")
    r = h2.add_run("1.1. Context"); r.font.name = "Times New Roman"; r.font.size = Pt(12); r.bold = True
    P(d, "Acesta este un paragraf normal, deja justificat, cu font Times New Roman "
         "și ghilimele românești „corecte” de la început.", font="Times New Roman", size=12,
      align=WD_ALIGN_PARAGRAPH.JUSTIFY)
    d.add_picture(img1, width=Cm(12))
    d.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    P(d, "Figura 1. Graficul de control (legenda e deja după imagine).", font="Times New Roman",
      size=12, align=WD_ALIGN_PARAGRAPH.CENTER)
    P(d, "Tabelul 1. Date de control (legenda e deja înaintea tabelului).", font="Times New Roman",
      size=12, align=WD_ALIGN_PARAGRAPH.CENTER)
    tbl = d.add_table(rows=2, cols=2, style="Table Grid")
    for i, row in enumerate([["Element", "Valoare"], ["Margine stânga", "30 mm"]]):
        for j, val in enumerate(row):
            c = tbl.cell(i, j); c.text = ""
            rr = c.paragraphs[0].add_run(val)
            rr.font.name = "Times New Roman"; rr.font.size = Pt(11); rr.bold = (i == 0)
    hb = d.add_paragraph(style="Heading 1")
    r = hb.add_run("BIBLIOGRAFIE"); r.font.name = "Times New Roman"; r.font.size = Pt(14); r.bold = True
    P(d, "[1] Standarde academice RM. Chișinău, 2023.", font="Times New Roman", size=12,
      align=WD_ALIGN_PARAGRAPH.JUSTIFY)
    out = os.path.join(INTRARI, "04_Document deja curat.docx")
    d.save(out)
    return out


def stats(path):
    d = Document(path)
    xml = d.element.xml if hasattr(d.element, "xml") else ""
    heads = [p.text for p in d.paragraphs if p.style and "Heading" in (p.style.name or "")]
    print(f"{os.path.basename(path)}: paragrafe={len(d.paragraphs)} tabele={len(d.tables)} "
          f"imagini_inline={len(d.inline_shapes)} titluri={len(heads)}")
    for htext in heads[:6]:
        print(f"    H: {htext!r}")


def main():
    img1 = make_image("grafic1.png", "Utilizatori AI (milioane)",
                      [("2021", 25, (68, 114, 196)), ("2023", 100, (47, 84, 150)), ("2025", 850, (31, 56, 100))])
    img2 = make_image("grafic2.png", "Teste rulate",
                      [("T1", 12, (84, 130, 53)), ("T2", 30, (47, 84, 150)), ("T3", 8, (191, 143, 0))])
    logo = make_image("logo_vml.png", "LOGO", [("LAB", 42, (89, 89, 89))])
    for maker in (lambda: doc1(img1), lambda: doc2(img2, logo), doc3, lambda: doc4(img1)):
        stats(maker())
    print(f"\nGenerate în: {INTRARI}")


if __name__ == "__main__":
    main()
