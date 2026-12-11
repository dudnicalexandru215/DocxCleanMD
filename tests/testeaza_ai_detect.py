#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Testează scanarea AI + curățarea profundă a invizibilelor/ascunselor.

Generează un .docx cu: ZWSP/soft-hyphen/bidi/spații exotice/tag-chars,
litere matematice + fullwidth, fragmente oaicite/turn0search, utm AI în
text și în relații hyperlink, run-uri vanish/alb/font 2pt, text alb LEGITIM
pe celulă umbrită, emoji ZWJ + variation selector, persană cu ZWNJ,
tracked changes (ins/del), proprietăți custom AI vs legitime, footnotes
cu invizibil (zip surgery) și coadă de spații/taburi (SNOW).

Verifică: scan_ai_traces (înainte), process_document_with_stats deep=True
(ieșirea + statistica), deep=False (comportament clasic păstrează math-bold)
și unitățile clean_text (control chars, RTL, emoji).

Rulare:  python testeaza_ai_detect.py   (exit 0 = toate verificările trec)
"""
import os
import re
import shutil
import sys
import zipfile
from datetime import datetime, timezone

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor

import main as app_main

HERE = os.path.dirname(os.path.abspath(__file__))
RULARE = os.path.join(HERE, "_ai_detect_rulare")
FAILURES = []


def check(name, cond, detail=""):
    print(f"[{'PASS' if cond else 'FAIL'}] {name} | {detail}")
    if not cond:
        FAILURES.append(name)
    return bool(cond)


def modify_zip(path, changes):
    """changes: {entry_name: bytes|str} — înlocuiește/adaugă intrări în zip."""
    entries = {}
    with zipfile.ZipFile(path) as zin:
        order = zin.namelist()
        for n in order:
            entries[n] = zin.read(n)
    for name, content in changes.items():
        entries[name] = content.encode("utf-8") if isinstance(content, str) else content
        if name not in order:
            order.append(name)
    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in order:
            zout.writestr(n, entries[n])
    shutil.move(tmp, path)


def add_custom_properties_and_footnotes(path):
    custom_xml = (
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        '<Property fmtid="{D5CDD505-2E9C-101B-9397-2BDBD8F69421}" pid="2" name="ChatGPT_Source">'
        '<vt:lpwstr>chatgpt.com</vt:lpwstr></Property>'
        '<Property fmtid="{D5CDD505-2E9C-101B-9397-2BDBD8F69421}" pid="3" name="CodIntern">'
        '<vt:lpwstr>BD-000</vt:lpwstr></Property></Properties>')
    footnotes_xml = (
        '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:footnote w:id="0" w:type="separator"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
        '<w:footnote w:id="1" w:type="continuationSeparator"><w:p><w:r>'
        '<w:continuationSeparator/></w:r></w:p></w:footnote>'
        '<w:footnote w:id="2"><w:p><w:r><w:t xml:space="preserve">'
        'Notă de subsol\u200b cu caracter invizibil.'
        '</w:t></w:r></w:p></w:footnote></w:footnotes>')

    with zipfile.ZipFile(path) as zin:
        raw = {n: zin.read(n) for n in zin.namelist()}
    ctypes = raw["[Content_Types].xml"].decode("utf-8")
    if "/docProps/custom.xml" not in ctypes:
        ctypes = ctypes.replace(
            "</Types>",
            '<Override PartName="/docProps/custom.xml" ContentType='
            '"application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>')
    if "/word/footnotes.xml" not in ctypes:
        ctypes = ctypes.replace(
            "</Types>",
            '<Override PartName="/word/footnotes.xml" ContentType='
            '"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>')
    pkg_rels = raw["_rels/.rels"].decode("utf-8")
    if "custom-propeties" not in pkg_rels and "custom-properties" not in pkg_rels:
        pkg_rels = pkg_rels.replace(
            "</Relationships>",
            '<Relationship Id="rId998" Type="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships/custom-properties" '
            'Target="docProps/custom.xml"/></Relationships>')
    doc_rels = raw["word/_rels/document.xml.rels"].decode("utf-8")
    if "footnotes.xml" not in doc_rels:
        doc_rels = doc_rels.replace(
            "</Relationships>",
            '<Relationship Id="rId999" Type="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships/footnotes" '
            'Target="footnotes.xml"/></Relationships>')
    modify_zip(path, {
        "[Content_Types].xml": ctypes,
        "_rels/.rels": pkg_rels,
        "word/_rels/document.xml.rels": doc_rels,
        "docProps/custom.xml": custom_xml,
        "word/footnotes.xml": footnotes_xml,
    })


def make_doc(path):
    d = Document()

    def P(text):
        return d.add_paragraph(text)

    # A) invizibile mixte între cuvinte/părți de cuvânt
    P("Alpha\u200bBeta\u00adGamma\u200e Delta\u202fEpsilon\u3000Zeta\U000e0041Eta\u2060Theta\ufeffIota")
    # B) litere matematice + fullwidth + cifre matematice
    P("\U0001d413\U0001d404\U0001d412\U0001d413 \uff21\uff22\uff23 \U0001d7cf\U0001d7d0\U0001d7d1")
    # C) fragmente de citare AI
    P("Datele confirmă【oaicite†L12-L15】 concluzia turn0search0 finală.")
    # D) utm AI într-un URL ca text simplu
    P("Sursa https://exemplu.ro/raport?utm_source=chatgpt.com&id=7 rămâne.")
    # E) legitime care TREBUIE păstrate: emoji ZWJ + ✈️ variation selector
    P("Emoji \U0001f469\u200d\U0001f4bb și \u2708\ufe0f păstrate.")
    # F) persană cu ZWNJ legitim — trebuie păstrat
    P("Persană \u0645\u06cc\u200c\u062e\u0648\u0627\u0647\u0645 păstrată.")
    # G) ascunse: vanish / alb / font 2pt între text vizibil
    p = d.add_paragraph()
    p.add_run("Vizibil ")
    r = p.add_run("ASCUNS_VANISH")
    rPr = r._r.get_or_add_rPr()
    vanish = OxmlElement("w:vanish")
    first = rPr.find(qn("w:rFonts"))
    if first is not None:
        first.addprevious(vanish)
    else:
        rPr.insert(0, vanish)
    p.add_run(" la mijloc ")
    r = p.add_run("ASCUNS_ALB")
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p.add_run(" și ")
    r = p.add_run("ASCUNS_MIC")
    r.font.size = Pt(2)
    p.add_run(" final.")
    # H) alb LEGITIM pe celulă umbrită (antet de tabel) — nu trebuie șters
    tbl = d.add_table(rows=1, cols=1, style="Table Grid")
    cell = tbl.cell(0, 0)
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:fill"), "2F5496")
    tcPr.append(shd)
    cell.text = ""
    r = cell.paragraphs[0].add_run("ANTET_ALB_LEGIT")
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r.bold = True
    # I) tracked changes: ins păstrat la accept, del eliminat la accept
    p = d.add_paragraph()
    p.add_run("Înainte ")
    ins = OxmlElement("w:ins")
    ins.set(qn("w:id"), "11"); ins.set(qn("w:author"), "Asistent AI")
    ins.set(qn("w:date"), "2026-01-01T00:00:00Z")
    r = OxmlElement("w:r"); t = OxmlElement("w:t"); t.text = "INSERAT_OK "
    r.append(t); ins.append(r); p._p.append(ins)
    p.add_run("mijloc ")
    dele = OxmlElement("w:del")
    dele.set(qn("w:id"), "12"); dele.set(qn("w:author"), "Asistent AI")
    dele.set(qn("w:date"), "2026-01-01T00:00:00Z")
    r = OxmlElement("w:r"); dt = OxmlElement("w:delText"); dt.text = "STERS_DELET"
    r.append(dt); dele.append(r); p._p.append(dele)
    p.add_run("după.")
    # J) coadă SNOW: spații + tab la final
    P("Linie cu coadă tehnică   \t")
    # K) formulă stilistică + em dash (raportate, NU se șterg)
    P("În concluzie, este important să menționăm — abordarea propusă este esențială.")
    # L) hyperlink cu utm AI în relație
    p = d.add_paragraph()
    p.add_run("Vezi ")
    rId = d.part.rels.get_or_add_ext_rel(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        "https://exemplu.ro/pagina?utm_source=chatgpt.com&utm_medium=chatgpt&x=1")
    hl = OxmlElement("w:hyperlink"); hl.set(qn("r:id"), rId)
    r = OxmlElement("w:r"); t = OxmlElement("w:t"); t.text = "Legătură externă"
    r.append(t); hl.append(r); p._p.append(hl)
    p.add_run(" pentru detalii.")

    d.save(path)
    add_custom_properties_and_footnotes(path)
    return path


def make_human_doc(path):
    """Document „uman” stil Scribd/GOST: titlu cu linii de semnătură + admis +
    oraș/an, cuprins manual cu puncte de trecere, capitole numerotate de pe
    pagină nouă, tabel alb-negru cu legendă deasupra, figură cu legendă dedesubt,
    istoric de editare plauzibil (TotalTime>0, revision>2, autor=modificator)."""
    d = Document()
    sec = d.sections[0]
    sec.left_margin = Mm(30); sec.right_margin = Mm(15)
    sec.top_margin = Mm(20); sec.bottom_margin = Mm(20)

    def C(text, bold=False, size=14):
        p = d.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER  # CENTER
        r = p.add_run(text)
        r.font.name = "Times New Roman"; r.font.size = Pt(size); r.bold = bold
        return p

    C("Ministerul Educației și Cercetării al Republicii Moldova")
    C("UNIVERSITATEA DE STAT")
    C("Admis la susținere: ________________ 2026", size=12)
    C("Student: Student Test, grupa BD-000 ________________", size=12)
    C("Conducător științific: ____________ (semnătura)", size=12)
    C("Chișinău 2026", size=12)
    d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    # cuprins manual cu puncte de trecere
    C("CUPRINS", bold=True)
    for entry in ("Introducere....................3",
                  "1. Noțiuni de bază....................3",
                  "1.1. Termeni și definiții....................4",
                  "Bibliografie....................9"):
        p = d.add_paragraph(entry)
        p.alignment = 0
    # capitol pe pagină nouă (page break para precedent pentru primul)
    h = d.add_paragraph(style="Heading 1"); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = h.add_run("INTRODUCERE"); r.font.name = "Times New Roman"; r.font.size = Pt(14); r.bold = True
    p = d.add_paragraph("Acest document de control imită o lucrare scrisă manual de un student: "
                        "text negru, aliniat pe lățime, cu alineat de paragraf și structură clasică academică.")
    p.alignment = 3  # JUSTIFY
    p.paragraph_format.first_line_indent = Cm(1.25)
    h = d.add_paragraph(style="Heading 1"); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h.paragraph_format.page_break_before = True
    r = h.add_run("1. NOȚIUNI DE BAZĂ"); r.font.name = "Times New Roman"; r.font.size = Pt(14); r.bold = True
    cap = d.add_paragraph("Tabelul 1 – Date de identificare")
    tbl = d.add_table(rows=2, cols=2, style="Table Grid")
    for j, val in enumerate(("Câmp", "Valoare")):
        c = tbl.cell(0, j); c.text = ""
        rr = c.paragraphs[0].add_run(val); rr.bold = True
    tbl.cell(1, 0).text = "Student"; tbl.cell(1, 1).text = "Student Test"
    img = os.path.join(HERE, "assets", "grafic1.png")
    if os.path.exists(img):
        d.add_picture(img, width=Cm(12))
        pic = d.paragraphs[-1]; pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
        C("Figura 1 – Imagine demonstrativă.", size=12)
    h = d.add_paragraph(style="Heading 1"); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h.paragraph_format.page_break_before = True
    r = h.add_run("BIBLIOGRAFIE"); r.font.name = "Times New Roman"; r.font.size = Pt(14); r.bold = True
    d.add_paragraph("[1] Standarde academice. Chișinău, 2024.")
    # numerotare pagini reală în subsol (câmp PAGE, prima pagină fără)
    try:
        app_main._add_page_numbers(d)
    except Exception:
        pass
    cp = d.core_properties
    cp.author = "Student Test"
    cp.last_modified_by = "Student Test"
    cp.title = "Lucrare umană de control"
    cp.comments = ""
    cp.created = datetime(2026, 1, 10, tzinfo=timezone.utc)
    cp.modified = datetime(2026, 3, 1, tzinfo=timezone.utc)
    cp.revision = 7
    d.save(path)
    # TotalTime plauzibil + Application ca în Word real
    app_xml = zip_entry(path, "docProps/app.xml") or ""
    app_xml = re.sub(r"<TotalTime>[^<]*</TotalTime>", "<TotalTime>240</TotalTime>", app_xml)
    app_xml = re.sub(r"<Application>[^<]*</Application>",
                     "<Application>Microsoft Office Word</Application>", app_xml)
    modify_zip(path, {"docProps/app.xml": app_xml})
    return path


def full_text(path):
    d = Document(path)
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                parts += [p.text for p in c.paragraphs]
    return "\n".join(parts)


def zip_entry(path, name):
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode("utf-8", "ignore") if name in z.namelist() else None


def rel_targets(path):
    d = Document(path)
    out = []
    for part in d.part.package.iter_parts():
        for rel in part.rels.values():
            if rel.is_external and isinstance(getattr(rel, "target_ref", None), str):
                out.append(rel.target_ref)
    return out


def unit_tests():
    check("U-control eliminat (deep)", app_main.clean_text("a\x02b") == "ab",
          ascii(app_main.clean_text("a\x02b")))
    check("U-emoji ZWJ păstrat", "\u200d" in app_main.clean_text("\U0001f469\u200d\U0001f4bb"),
          ascii(app_main.clean_text("\U0001f469\u200d\U0001f4bb")))
    check("U-persană ZWNJ păstrat", "\u200c" in app_main.clean_text("\u0645\u06cc\u200c\u062e\u0648\u0627\u0647\u0645"), "")
    check("U-math deep->ASCII", app_main.clean_text("\U0001d413\U0001d404") == "TE", "")
    check("U-math legacy neschimbat", app_main.clean_text("\U0001d413\U0001d404", deep=False) == "\U0001d413\U0001d404", "")
    check("U-citare ștearsă", "oaicite" not in app_main.clean_text("x【oaicite†L1】y"), "")


def main():
    unit_tests()
    if os.path.isdir(RULARE):
        shutil.rmtree(RULARE)
    os.makedirs(RULARE)
    src = make_doc(os.path.join(RULARE, "src_ai_detect.docx"))

    rep = app_main.scan_ai_traces(src)
    byc = rep["invisible_unicode"]["by_category"]
    for cat in ("zwsp", "soft_hyphen", "tag_chars", "math_alphanumeric", "bidi_marks"):
        check(f"scan-before categorie {cat} > 0", byc.get(cat, 0) > 0, str(byc))
    check("scan-before spații exotice/NBSP", byc.get("unicode_spaces", 0) + byc.get("nbsp", 0) > 0, str(byc))
    byr = rep["hidden_runs"]["by_reason"]
    for reason in ("vanish", "white_text", "tiny_font"):
        check(f"scan-before ascuns {reason} > 0", byr.get(reason, 0) > 0, str(byr))
    check("scan-before citări AI > 0", rep["ai_citations"]["total"] >= 2, str(rep["ai_citations"]))
    check("scan-before tracking hyperlink", rep["hyperlink_tracking"]["ai_params"] >= 2,
          str(rep["hyperlink_tracking"]))
    check("scan-before custom AI", "ChatGPT_Source" in rep["custom_properties"]["ai_matched"],
          str(rep["custom_properties"]))
    check("scan-before CodIntern NU e AI", "CodIntern" not in rep["custom_properties"]["ai_matched"],
          str(rep["custom_properties"]))
    tc = rep["tracked_changes"]
    check("scan-before tracked ins/del", tc["insertions"] >= 1 and tc["deletions"] >= 1, str(tc))
    check("scan-before footnotes", tc["footnotes"] >= 1, str(tc))
    check("scan-before coadă SNOW", rep["trailing_whitespace_paragraphs"] >= 1,
          str(rep["trailing_whitespace_paragraphs"]))
    si = rep["style_indicators"]
    check("scan-before formulă concluzie", any("concluzie" in k or "important" in k for k in si["phrases"]),
          str(si["phrases"]))
    check("scan-before em dash", si["em_dash"] >= 1, str(si["em_dash"]))
    report_text = app_main.format_ai_scan_report(rep)
    check("format raport conține secțiuni",
          "CARACTERE INVIZIBILE" in report_text and "NU dovedesc" in report_text
          or "nu dovedesc" in report_text, report_text.splitlines()[0] if report_text else "")
    fp_before = rep["generator_fingerprint"]
    check("verdict-before confirmat programmatic (fixture python-docx implicit)",
          fp_before["verdict_code"] == "confirmed_programmatic",
          f"{fp_before['verdict_code']} gen={fp_before['generator_points']} vis={fp_before['visual_points']}")
    check("verdict-before scor mare", fp_before["overall_points"] > 50,
          str(fp_before["overall_points"]))
    check("raport conține VERDICT + secțiunea vizuală",
          "VERDICT:" in report_text and "AMPrentă" in report_text or "AMPRENTĂ" in report_text,
          report_text.splitlines()[3] if len(report_text.splitlines()) > 3 else "")

    out, stats = app_main.process_document_with_stats(src, True, True, preset="ctf", deep_ai=True)
    deep = stats.get("deep") or {}
    check("stats invizibile eliminate > 0", (stats.get("invisible_removed") or 0) > 0, str(stats.get("invisible_removed")))
    check("stats ascunse eliminate >= 3", ((deep.get("hidden_runs") or {}).get("runs", 0)) >= 3,
          str(deep.get("hidden_runs")))
    check("stats revizii acceptate", ((deep.get("tracked_accepted") or {}).get("insertions", 0) >= 1
                                     and (deep.get("tracked_accepted") or {}).get("deletions", 0) >= 1),
          str(deep.get("tracked_accepted")))
    check("stats tracking eliminat", ((deep.get("hyperlinks") or {}).get("params_removed", 0)) >= 2,
          str(deep.get("hyperlinks")))
    check("stats custom AI eliminat >= 1", (deep.get("custom_properties_removed") or 0) >= 1,
          str(deep.get("custom_properties_removed")))

    txt = full_text(out)
    check("out AlphaBetaGamma fără invizibile",
          "AlphaBetaGamma" in txt and "\u200b" not in txt and "\u00ad" not in txt, "")
    check("out TEST ABC 123 normalizat", "TEST ABC 123" in txt, "")
    check("out fără citări AI", "oaicite" not in txt.lower() and "turn0search" not in txt, "")
    check("out URL text fără utm, cu id=7", "utm_source" not in txt and "id=7" in txt, "")
    check("out emoji ZWJ păstrat", "\U0001f469\u200d\U0001f4bb" in txt, "")
    check("out variation selector păstrat", "\u2708\ufe0f" in txt, "")
    check("out ZWNJ persan păstrat", "\u200c" in txt, "")
    for marker in ("ASCUNS_VANISH", "ASCUNS_ALB", "ASCUNS_MIC"):
        check(f"out {marker} eliminat", marker not in txt, "")
    check("out ANTET_ALB_LEGIT păstrat", "ANTET_ALB_LEGIT" in txt, "")
    check("out INSERAT_OK păstrat, STERS_DELET dispărut",
          "INSERAT_OK" in txt and "STERS_DELET" not in txt, "")
    # coada SNOW: niciun paragraf nu se termină cu spațiu/tab în textul extras
    ntails = sum(1 for ln in txt.splitlines() if ln != ln.rstrip(" \t"))
    check("out fără cozi de spații", ntails == 0, f"linii={ntails}")
    # footnote curățată în XML-ul părții
    fn = zip_entry(out, "word/footnotes.xml") or ""
    check("out footnote fără ZWSP", "\u200b" not in fn and "cu caracter invizibil" in fn, fn[:120])
    # custom properties: AI dus, legitim rămas
    cust = zip_entry(out, "docProps/custom.xml") or ""
    check("out custom ChatGPT_Source eliminat", "ChatGPT_Source" not in cust, cust[:120])
    check("out custom CodIntern păstrat", "CodIntern" in cust, cust[:120])
    # hyperlink relație: fără utm, cu x=1
    targets = rel_targets(out)
    check("out hyperlink fără utm, cu x=1",
          any("exemplu.ro/pagina" in t and "utm_" not in t and "x=1" in t for t in targets),
          str(targets))

    rep2 = app_main.scan_ai_traces(out)
    byc2 = rep2["invisible_unicode"]["by_category"]
    check("scan-after categoriile dure = 0",
          all(byc2.get(c, 0) == 0 for c in ("zwsp", "soft_hyphen", "tag_chars",
                                            "math_alphanumeric", "bidi_marks", "bidi_controls")),
          str(byc2))
    check("scan-after doar legitime (ZWJ/VS/ZWNJ ≤3)", rep2["invisible_unicode"]["total"] <= 3,
          str(byc2))
    check("scan-after ascunse = 0", rep2["hidden_runs"]["total_runs"] == 0,
          str(rep2["hidden_runs"]))
    check("scan-after citări/tracking/custom AI/tracked = 0",
          rep2["ai_citations"]["total"] == 0 and rep2["hyperlink_tracking"]["ai_params"] == 0
          and not rep2["custom_properties"]["ai_matched"]
          and rep2["tracked_changes"]["insertions"] == 0 and rep2["tracked_changes"]["deletions"] == 0,
          f"{rep2['ai_citations']} {rep2['hyperlink_tracking']} {rep2['tracked_changes']}")
    check("scan-after formula stilistică rămâne raportată (nu se șterge text)",
          rep2["style_indicators"]["em_dash"] >= 1, str(rep2["style_indicators"]))
    fp_after = rep2["generator_fingerprint"]
    after_codes = {i["code"] for i in fp_after["indicators"]}
    check("verdict-after NU mai e confirmat programmatic",
          fp_after["verdict_code"] != "confirmed_programmatic"
          and "generator_name_in_metadata" not in after_codes
          and "python_docx_default_date" not in after_codes,
          f"{fp_after['verdict_code']} codes={sorted(after_codes)}")
    check("verdict-after scor amprentei a scăzut mult",
          fp_after["overall_points"] < fp_before["overall_points"],
          f"{fp_after['overall_points']} < {fp_before['overall_points']}")

    # deep=False: comportament clasic — math-bold rămâne, vanish rămâne în text
    src_legacy = os.path.join(RULARE, "src_legacy.docx")
    shutil.copy2(src, src_legacy)
    out2, _s2 = app_main.process_document_with_stats(src_legacy, True, True, preset="ctf", deep_ai=False)
    txt2 = full_text(out2)
    check("legacy math-bold păstrat", "\U0001d413\U0001d404\U0001d412\U0001d413" in txt2, "")
    check("legacy text vanish prezent în XML", "ASCUNS_VANISH" in txt2, "")

    # document „uman” (stil Scribd/GOST): profilul uman trebuie să contrabalanseze
    human_path = make_human_doc(os.path.join(RULARE, "human_control.docx"))
    hrep = app_main.scan_ai_traces(human_path)
    hfp = hrep["generator_fingerprint"]
    hcodes = {i["code"] for i in hfp.get("human_indicators", [])}
    check("human verdict NU e programmatic confirmat", hfp["verdict_code"] == "none",
          f"{hfp['verdict_code']} gen={hfp['generator_points']} vis={hfp['visual_points']} "
          f"human={hfp.get('human_points')} eff={hfp.get('effective_points')}")
    check("human puncte umane >= 15", (hfp.get("human_points") or 0) >= 15,
          str(sorted(hcodes)))
    check("human semnături pe titlu detectate", "human_title_page_signatures" in hcodes,
          str(sorted(hcodes)))
    check("human cuprins manual detectat", "manual_toc_dot_leaders" in hcodes, str(sorted(hcodes)))
    check("human fără coduri definitive de generator",
          not ({"generator_name_in_metadata", "python_docx_default_date"}
               & {i["code"] for i in hfp["indicators"]}),
          str([i["code"] for i in hfp["indicators"]]))

    print(f"\nFișiere: {src} -> {out} (+ legacy {out2})")
    if FAILURES:
        print(f"SUMAR: {len(FAILURES)} EȘECURI: {FAILURES}")
        return 1
    print("SUMAR: toate verificările AI-detect trec")
    return 0


if __name__ == "__main__":
    sys.exit(main())
