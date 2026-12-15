# -*- coding: utf-8 -*-
"""Verificare rapidă (regresie) pentru DocxClean MD: preseturi de margini,
foaia de titlu, TOC, antet, metadate, teme/fonturi și altele, pe documente
temporare generate în memorie. Rulare:  python verifica_rapid.py
(exit 0 = toate verificările trec)"""
import os
import sys
import tempfile
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

PROJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PROJ)

import main as m
from docx import Document
from docx.shared import Pt, Mm, RGBColor
from docx.oxml.ns import qn

TMP = tempfile.mkdtemp(prefix="dcx_")
fails = []

def check(name, cond, extra=""):
    print(("PASS " if cond else "FAIL ") + name + ((" | " + str(extra)) if extra else ""))
    if not cond:
        fails.append(name)

def make_src(path):
    d = Document()
    # antet ca în originalul raportat: Calibri 8pt gri, distanță 12.49 mm
    _s = d.sections[0]
    _s.header_distance = Mm(12.49)
    _s.footer_distance = Mm(12.49)
    _hr = _s.header.paragraphs[0].add_run(
        "Lucrarea individuală nr. 3 — Documentația de test | Student Test | BD-000")
    _hr.font.name = "Calibri"; _hr.font.size = Pt(8)
    _hr.font.color.rgb = RGBColor.from_string("808080")
    d.add_paragraph("Introducere", style="Heading 1")
    d.add_paragraph("Acesta este un paragraf obișnuit de test cu diacritice ă â î ș ț.")
    d.add_paragraph("Analiza problemei", style="Heading 1")
    d.add_paragraph("Sursa datelor", style="Heading 2")
    cp = d.add_paragraph()
    r = cp.add_run("print('salut')\n")
    r.font.name = "Consolas"
    d.add_paragraph("Concluzii", style="Heading 1")
    d.save(path)

# ---------- 1. Preseturi margini ----------
for preset, exp in [("ctf", (30, 10, 20, 20)), ("universal", (25, 15, 20, 20)),
                    ("usm", (30, 15, 25, 25))]:
    src = os.path.join(TMP, f"t_{preset}.docx"); make_src(src)
    out = m.process_document(src, do_ai=False, do_rm=True, add_toc=False, preset=preset)
    s = Document(out).sections[0]
    got = (s.left_margin.mm, s.right_margin.mm, s.top_margin.mm, s.bottom_margin.mm)
    # OOXML хранит поля в twips — допустима погрешность округления < 0.06 мм
    ok = all(abs(a - b) < 0.06 for a, b in zip(got, exp, strict=True))
    check(f"margini {preset}", ok, got)
    check(f"A4 {preset}", all(abs(a - b) < 0.06 for a, b in
          zip((s.page_width.mm, s.page_height.mm), (210, 297), strict=True)))

# legacy strict=True -> usm
src = os.path.join(TMP, "t_legacy.docx"); make_src(src)
out = m.process_document(src, do_ai=False, do_rm=True, add_toc=False, strict=True)
s = Document(out).sections[0]
check("legacy strict=True -> usm", abs(s.left_margin.mm - 30) < 0.06 and abs(s.top_margin.mm - 25) < 0.06)

# ---------- 2. Titulnic ----------
src = os.path.join(TMP, "t_title.docx"); make_src(src)
fields = {"tema": "Site web pentru bibliotecă", "efectuat": "Student Test",
          "grupa": "BD-000", "specialitatea": "000000 Specialitate de exemplu",
          "calificarea": "Calificare de exemplu", "verificat": "Profesor Test",
          "nota": "______"}
out, action = m.apply_title_page(src, fields)
check("titlu inserted", action == "inserted", action)
d = Document(out)
texts = [p.text for p in d.paragraphs[:25]]
check("linia 1 Ministerul", texts[0] == "Ministerul Educației și Cercetării al Republicii Moldova", repr(texts[0]))
check("linia 2 IP Colegiul", texts[1] == "IP Colegiul Tehnic Feroviar din Bălți", repr(texts[1]))
check("RAPORT prezent", "RAPORT" in texts)
check("TEMA", any(t.startswith("TEMA: Site web pentru bibliotecă") for t in texts))
check("Efectuat/Grupa", any(t == "Efectuat: Student Test" for t in texts) and any(t == "Grupa: BD-000" for t in texts))
check("Nota", any(t == "Nota: ______" for t in texts))
check("verificat", any(t == "Verificat: Profesor Test" for t in texts))
check("oraș și an", any(t.startswith("Bălți, 20") for t in texts))

tp = d.paragraphs[0]
r0 = tp.runs[0]
check("titlu font TNR", r0.font.name == "Times New Roman", r0.font.name)
check("titlu 14pt", r0.font.size == Pt(14))
check("titlu bold", r0.font.bold is True)
check("titlu centrat", str(tp.alignment).startswith("CENTER"), str(tp.alignment))
ls = tp.paragraph_format.line_spacing
check("titlu interlat single", ls in (1.0, None), str(ls))
lang = r0._r.find(qn("w:rPr")).find(qn("w:lang"))
check("ro-RO", lang is not None and lang.get(qn("w:val")) == "ro-RO")

brk_idx = None
for i, p in enumerate(d.paragraphs[:30]):
    if any(br.get(qn("w:type")) == "page" for br in p._p.iter(qn("w:br"))):
        brk_idx = i; break
check("page break după titlu", brk_idx is not None and brk_idx >= 19, brk_idx)
check("different_first_page", d.sections[0].different_first_page_header_footer is True)

check("doc_has_title_page", m.doc_has_title_page(d))
out2, action2 = m.apply_title_page(out, fields, replace_if_exists=False)
check("exists fără înlocuire", action2 == "exists")
out3, action3 = m.apply_title_page(out, {**fields, "tema": "Tema NOUA"})
d3 = Document(out3)
cnt = sum(1 for p in d3.paragraphs[:30] if p.text.strip().lower().startswith("ministerul educa"))
check("înlocuit, o singură foaie", action3 == "replaced" and cnt == 1, (action3, cnt))
_grupa = sum(1 for pp in d3.paragraphs[:60] if pp.text.startswith("Grupa:"))
check("înlocuit fără resturi din foaia veche", _grupa == 1, _grupa)
check("tema înlocuită", any(t.startswith("TEMA: Tema NOUA") for t in (pp.text for pp in d3.paragraphs[:25])))
check("conținut păstrat", any(p.style and p.style.name == "Heading 1" for p in d3.paragraphs))

# ---------- 3. TOC după titlu ----------
out4 = m.process_document(out3, do_ai=False, do_rm=True, add_toc=True, preset="ctf")
d4 = Document(out4)
children = list(d4.element.body)
toc_pos = brk_pos = None
for i, el in enumerate(children):
    if el.tag != qn("w:p"):
        continue
    if brk_pos is None and any(br.get(qn("w:type")) == "page" for br in el.iter(qn("w:br"))):
        brk_pos = i
    has_toc = any("TOC" in (f.get(qn("w:instr")) or "") for f in el.iter(qn("w:fldSimple")))
    has_toc = has_toc or any("TOC" in (it.text or "") for it in el.iter(qn("w:instrText")))
    if toc_pos is None and has_toc:
        toc_pos = i
def _short(el):
    txt = "".join(t.text or "" for t in el.iter(qn("w:t")))[:18] or el.tag.split("}")[1]
    brk = any(br.get(qn("w:type")) == "page" for br in el.iter(qn("w:br")))
    return f"{txt}{'[BR]' if brk else ''}"
# la eșec: ce stă între page break și TOC (ex. resturi din foaia de titlu veche)
_between = [f"{i}:{_short(el)}" for i, el in enumerate(children[:(toc_pos or 0)]) if i >= 12]
check("TOC după page-break-ul titlului", toc_pos is not None and brk_pos is not None and brk_pos < toc_pos <= brk_pos + 2,
      (brk_pos, toc_pos, _between))

# ---------- 4. Logica existentă ----------
heads = [(p.text, p.style.name) for p in d4.paragraphs if p.style and p.style.name.startswith("Heading")]
check("numerotare H1 '1. Analiza...'", any(t.lower().startswith("1. analiza") for t, _ in heads), heads[:4])
h1 = next(p for p in d4.paragraphs if p.style and p.style.name == "Heading 1" and "analiza" in p.text.lower())
check("UPPERCASE H1", h1.text == h1.text.upper(), h1.text)
h2 = next(p for p in d4.paragraphs if p.style and p.style.name == "Heading 2")
check("numerotare H2 '1.1.'", h2.text.startswith("1.1."), h2.text)
check("fără 'capitolul'", "capitolul" not in h2.text.lower(), h2.text)
code_para = next(p for p in d4.paragraphs if "print" in p.text)
check("Courier New 10pt", m._run_font_name(code_para.runs[0]._r) == "Courier New" and code_para.runs[0].font.size == Pt(10))
foot = d4.sections[0].footer
has_page = any("PAGE" in (it.text or "") for it in foot.paragraphs[0]._p.iter(qn("w:instrText")))
check("footer PAGE", has_page)
check("first_page_footer deconectat", d4.sections[0].first_page_footer.is_linked_to_previous is False)
body_p = next(p for p in d4.paragraphs if "obișnuit" in p.text)
lang = body_p.runs[0]._r.find(qn("w:rPr")).find(qn("w:lang"))
check("limba ro-RO text", lang is not None and lang.get(qn("w:val")) == "ro-RO")
tp4 = d4.paragraphs[0]
check("titlu interlat single după re-curățare", tp4.paragraph_format.line_spacing in (1.0, None), str(tp4.paragraph_format.line_spacing))

# ---------- 5. Antete/subsoluri + limba în toate stilurile/run-urile ----------
_sec = d4.sections[0]
_hdr = _sec.header.paragraphs[0]
check("header text păstrat", "BD-000" in _hdr.text, _hdr.text)
_hr = _hdr.runs[0]
check("header TNR", _hr.font.name == "Times New Roman", _hr.font.name)
check("header mărime păstrată 8pt", _hr.font.size == Pt(8), str(_hr.font.size))
_hlang = _hr._r.find(qn("w:rPr")).find(qn("w:lang"))
check("header ro-RO", _hlang is not None and _hlang.get(qn("w:val")) == "ro-RO")
_hcol = _hr._r.find(qn("w:rPr")).find(qn("w:color"))
check("header negru", _hcol is not None and _hcol.get(qn("w:val")) == "000000",
      _hcol.get(qn("w:val")) if _hcol is not None else None)
_hpPr = _hdr._p.find(qn("w:pPr"))
_snap = _hpPr.find(qn("w:snapToGrid")) if _hpPr is not None else None
check("header snapToGrid=false",
      _snap is not None and _snap.get(qn("w:val")) in ("0", "false", "off"),
      _snap.get(qn("w:val")) if _snap is not None else None)
_hsp = _hpPr.find(qn("w:spacing")) if _hpPr is not None else None
check("header spacing single 0/0", _hsp is not None
      and _hsp.get(qn("w:before")) == "0" and _hsp.get(qn("w:after")) == "0"
      and _hsp.get(qn("w:line")) == "240" and _hsp.get(qn("w:lineRule")) == "auto",
      dict(_hsp.attrib) if _hsp is not None else None)
check("header_distance 10mm < top_margin",
      abs(_sec.header_distance.mm - 10) < 0.06 and _sec.header_distance.mm < _sec.top_margin.mm,
      (_sec.header_distance.mm, _sec.top_margin.mm))
check("footer_distance < bottom_margin",
      _sec.footer_distance.mm < _sec.bottom_margin.mm, _sec.footer_distance.mm)
check("first_page_header deconectat/fără număr",
      _sec.different_first_page_header_footer is True)

_no_lang_styles = []
for _st in d4.styles:
    _rpr = _st.element.find(qn("w:rPr"))
    _lg = _rpr.find(qn("w:lang")) if _rpr is not None else None
    if _lg is None or _lg.get(qn("w:val")) != "ro-RO":
        _no_lang_styles.append(_st.name)
check("w:lang ro-RO în toate stilurile", not _no_lang_styles, _no_lang_styles[:6])
_dd = d4.styles.element.find(qn("w:docDefaults"))
_dl = (_dd.find(qn("w:rPrDefault")).find(qn("w:rPr")).find(qn("w:lang"))
       if _dd is not None and _dd.find(qn("w:rPrDefault")) is not None
       and _dd.find(qn("w:rPrDefault")).find(qn("w:rPr")) is not None else None)
check("w:lang ro-RO în docDefaults", _dl is not None and _dl.get(qn("w:val")) == "ro-RO")

_bad_runs = 0
for _r in d4.element.body.iter(qn("w:r")):
    _ts = [t.text for t in _r.findall(qn("w:t")) if (t.text or "")]
    if not _ts or _r.find(qn("w:drawing")) is not None or _r.find(qn("w:pict")) is not None:
        continue
    _name = m._run_font_name(_r)
    _rpr = _r.find(qn("w:rPr"))
    _lg = _rpr.find(qn("w:lang")) if _rpr is not None else None
    _lang_ok = _lg is not None and _lg.get(qn("w:val")) == "ro-RO"
    if _name == "Courier New":
        if not _lang_ok:
            _bad_runs += 1
    elif _name != "Times New Roman" or not _lang_ok:
        _bad_runs += 1
check("toate run-urile corpului TNR/Courier + ro-RO", _bad_runs == 0, _bad_runs)

_bad_marks = 0
for _p_el in d4.element.body.iter(qn("w:p")):
    _pPr = _p_el.find(qn("w:pPr"))
    _mark = _pPr.find(qn("w:rPr")) if _pPr is not None else None
    if _mark is None:
        continue
    _lg = _mark.find(qn("w:lang"))
    if _lg is None or _lg.get(qn("w:val")) != "ro-RO":
        _bad_marks += 1
check("marcaje paragraf (pPr/rPr) cu ro-RO unde există", _bad_marks == 0, _bad_marks)
check("Heading 1 stil TNR negru", d4.styles["Heading 1"].font.name == "Times New Roman"
      and str(d4.styles["Heading 1"].font.color.rgb) == "000000",
      (d4.styles["Heading 1"].font.name, d4.styles["Heading 1"].font.color.rgb))

# ---------- 6. Antet configurabil: NU suprascrie antetul existent; aplică doar pe antet gol ----------
src = os.path.join(TMP, "t_header.docx"); make_src(src)
out = m.process_document(src, do_ai=False, do_rm=True, add_toc=False, preset="ctf",
                         header_text="TEXT STRAIN 999")
dh = Document(out)
_hp = dh.sections[0].header.paragraphs[0]
check("antet existent păstrat (anti-contaminare)", "BD-000" in _hp.text and "TEXT STRAIN" not in _hp.text, _hp.text)
check("antet păstrat formatat TNR negru", _hp.runs[0].font.name == "Times New Roman", _hp.runs[0].font.name)

src2 = os.path.join(TMP, "t_header2.docx"); make_src(src2)
_d2 = Document(src2)
for _r in list(_d2.sections[0].header.paragraphs[0]._p.iter(qn("w:r"))):
    _r.getparent().remove(_r)
_d2.save(src2)
out = m.process_document(src2, do_ai=False, do_rm=True, add_toc=False, preset="ctf",
                         header_text="Lucrarea individuală nr. 3 — Documentația de test | Student Test | BD-000")
dh = Document(out)
_hp = dh.sections[0].header.paragraphs[0]
check("header_text aplicat pe antet gol", _hp.text == "Lucrarea individuală nr. 3 — Documentația de test | Student Test | BD-000", _hp.text)
check("header_text aliniat dreapta (fără jc existent -> RIGHT)",
      str(_hp.alignment).startswith("RIGHT"), str(_hp.alignment))
_hrl = _hp.runs[0]._r.find(qn("w:rPr")).find(qn("w:lang")) if _hp.runs else None
check("header_text TNR + ro-RO", _hp.runs[0].font.name == "Times New Roman"
      and _hrl is not None and _hrl.get(qn("w:val")) == "ro-RO"
      and _hp.runs[0].font.size == Pt(10), (_hp.runs[0].font.name, _hp.runs[0].font.size))
check("prima pagină fără antet (different first page)", dh.sections[0].different_first_page_header_footer is True
      and dh.sections[0].first_page_header.paragraphs[0].text == "")

# ---------- 7. Tabele alb-negru + watermark detectat automat ----------
from docx.oxml import OxmlElement
src3 = os.path.join(TMP, "t_table.docx"); make_src(src3)
_d3 = Document(src3)
_t3 = _d3.add_table(rows=2, cols=2)
try:
    _sid = _d3.styles["Light Shading Accent 1"].style_id
except Exception:
    _sid = None
if _sid:
    _st = OxmlElement("w:tblStyle"); _st.set(qn("w:val"), _sid); _t3._tbl.tblPr.insert(0, _st)
for _cell in _t3.rows[0].cells:
    _tcPr = _cell._tc.get_or_add_tcPr()
    _shd = OxmlElement("w:shd"); _shd.set(qn("w:val"), "clear"); _shd.set(qn("w:fill"), "D3DFEE")
    _tcPr.append(_shd)
_d3.save(src3)
out = m.process_document(src3, do_ai=False, do_rm=True, add_toc=False, preset="ctf")
dt = Document(out)
_t = dt.tables[-1]
_tst = _t._tbl.tblPr.find(qn("w:tblStyle"))
check("tabel: stil -> Table Grid (fără culori)",
      _tst is not None and _tst.get(qn("w:val")) == dt.styles["Table Grid"].style_id,
      _tst.get(qn("w:val")) if _tst is not None else None)
check("tabel: zero umbrire directă", len(list(_t._tbl.iter(qn("w:shd")))) == 0,
      len(list(_t._tbl.iter(qn("w:shd")))))

src4 = os.path.join(TMP, "t_wm.docx"); make_src(src4)
_d4 = Document(src4)
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
_wm_xml = ('<w:r %s><w:drawing><wp:anchor behindDoc="1" simplePos="0" relativeHeight="0" '
           'locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
           '<wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>'
           '<wp:positionV relativeFrom="page"><wp:align>middle</wp:align></wp:positionV>'
           '<wp:extent cx="5000000" cy="1000000"/><wp:wrapNone/>'
           '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
           '<wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>CONFIDENTIAL</w:t></w:r></w:p>'
           '</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor>'
           '</w:drawing></w:r>') % (nsdecls("w", "wp", "a")
           + ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"')
_d4.sections[0].header.paragraphs[0]._p.append(parse_xml(_wm_xml))
_d4.save(src4)
out = m.process_document(src4, do_ai=True, do_rm=False)
dw = Document(out)
_hdr_txt = "".join(p.text for p in dw.sections[0].header.paragraphs)
check("watermark ancorat eliminat, antet păstrat",
      "CONFIDENTIAL" not in _hdr_txt and "BD-000" in _hdr_txt, _hdr_txt[:60])

# ---------- 8. Metadate/temă/fontTable/customXml + titluri + goale + alt ----------
import zipfile as _zf
from docx.oxml import parse_xml as _px
from docx.oxml.ns import nsdecls as _nd
src5 = os.path.join(TMP, "t_meta.docx"); make_src(src5)
_d5 = Document(src5)
_d5.core_properties.author = "Student Test"
_d5.core_properties.last_modified_by = "Alt Om"
# paragrafe goale în corp (3 la rând între conținut)
_p0 = _d5.paragraphs[1]
for _ in range(3):
    _p0._p.addnext(_px(f'<w:p {_nd("w")}/>'))

d5 = _d5  # NU redeschide: author/last_modified_by de mai sus încă nesalvați
# imagine + legendă pentru alt-text
_ip = d5.add_paragraph()
_icon = os.path.join(PROJ, "assets", "icon.png")
assert os.path.isfile(_icon), _icon
_ip.add_run().add_picture(_icon, width=Mm(20))
d5.add_paragraph("Figura 1. Schema de test.")
# tabele pentru mărime 11 + titluri anomalii
_t5 = d5.add_table(rows=1, cols=1); _t5.cell(0, 0).text = "Celula test"
d5.add_paragraph("10. C) DATE GRESITE", style="Heading 1")
d5.add_paragraph("Raportul de defecte", style="Heading 1")
d5.add_paragraph("10.1. Primul subpunct", style="Heading 2")
d5.add_paragraph("c) Subpunct separat", style="Heading 1")
d5.add_paragraph("11. CAPITOLUL FINAL", style="Heading 1")
d5.save(src5)
out = m.process_document(src5, do_ai=True, do_rm=True, add_toc=False, preset="ctf")
dm = Document(out)
_cp = dm.core_properties
check("metadate: last_modified_by == author", _cp.last_modified_by == "Student Test", _cp.last_modified_by)
check("metadate: created nu din 2013 (template)", _cp.created is not None and _cp.created.year >= 2020, str(_cp.created))
_z = _zf.ZipFile(out)
_docxml = _z.read("word/document.xml").decode("utf-8", "replace")
_setxml = _z.read("word/settings.xml").decode("utf-8", "replace")
check("rsid eliminați din document", "rsidR" not in _docxml and "rsid" not in _setxml, _docxml.count("rsid"))
check("customXml eliminat", not any(n.startswith("customXml") for n in _z.namelist()), [n for n in _z.namelist() if n.startswith("customXml")])
import re as _re
check("comments fără 'generated by python-docx'", "python-docx" not in (_cp.comments or ""), repr(_cp.comments))
_appxml = _z.read("docProps/app.xml").decode("utf-8", "replace") if "docProps/app.xml" in _z.namelist() else ""
_tt = _re.search(r"<TotalTime>(\d+)</TotalTime>", _appxml)
check("TotalTime >= 1 (nu 00:00:00)", _tt is not None and int(_tt.group(1)) >= 1, _tt.group(1) if _tt else None)
check("Application = Microsoft Office Word", "Microsoft Office Word" in _appxml, "python-docx" not in _appxml.lower())
check("thumbnail șablon eliminat", not any("thumbnail" in n.lower() for n in _z.namelist()), [n for n in _z.namelist() if "thumbnail" in n.lower()])
_th = _z.read("word/theme/theme1.xml").decode("utf-8", "replace")
import re as _re
check("tema: fonturi -> Times New Roman", set(_re.findall(r'<a:latin typeface="([^"]+)"', _th)) == {"Times New Roman"}, set(_re.findall(r'<a:latin typeface="([^"]+)"', _th)))
_ft = _z.read("word/fontTable.xml").decode("utf-8", "replace") if "word/fontTable.xml" in _z.namelist() else ""
check("fontTable fără Cambria/Calibri/MS", not any(x in _ft for x in ("Cambria", "Calibri", "MS Mincho", "MS Gothic")), _re.findall(r'w:name="([^"]+)"', _ft)[:8])
_heads5 = [(p.text, p.style.name) for p in dm.paragraphs if p.style and p.style.name.startswith("Heading")]
check("marcaj literă eliminat din titlu", any(t == "10. DATE GRESITE" for t, _ in _heads5), _heads5)
_rap = next(p for p in dm.paragraphs if "Raportul de defecte" in p.text)
check("H1 nenumerotat între 10 și 10.1 -> Heading 2", _rap.style.name == "Heading 2", _rap.style.name)
# titlul poate primi număr sau trece la Heading 2 (e între 10.1 și 11);
# cerința e doar ca marcajul „c)” să dispară și textul să rămână
_sub = [p.text for p in dm.paragraphs if "subpunct separat" in p.text.lower()]
check("marcaj pur literă eliminat (c) Subpunct separat)",
      len(_sub) == 1 and "c)" not in _sub[0].lower()
      and _sub[0].lower().rstrip().endswith("subpunct separat"), _sub)
_h1s = [p for p in dm.paragraphs if p.style and p.style.name == "Heading 1"]
# fiecare capitol pe pagină nouă; „Introducere” e element structural, deci
# primește și el pagină nouă chiar dacă e primul H1 (rm_standard, formatare H1)
check("pageBreakBefore pe fiecare H1",
      all(p.paragraph_format.page_break_before for p in _h1s),
      [(p.text[:20], bool(p.paragraph_format.page_break_before)) for p in _h1s])
_h2 = next(p for p in dm.paragraphs if p.style and p.style.name == "Heading 2" and "Primul" in p.text)
check("H2 alineat 1,25cm", _h2.paragraph_format.first_line_indent is not None and abs(_h2.paragraph_format.first_line_indent.cm - 1.25) < 0.05,
      str(_h2.paragraph_format.first_line_indent))
_ct5 = dm.tables[-1]
_cr5 = _ct5.cell(0, 0).paragraphs[0].runs[0]
check("tabel TNR 11pt", _cr5.font.size == Pt(11), str(_cr5.font.size))
_alt_ok = False
for _sh in dm.inline_shapes:
    if (_sh._inline.docPr.get("descr") or "").startswith("Figura 1"):
        _alt_ok = True
check("alt-text imagine din legendă", _alt_ok, [sh._inline.docPr.get("descr") for sh in dm.inline_shapes])
_empty5 = sum(1 for p in dm.paragraphs if not p.text.strip())
check("paragrafe goale din corp eliminate (rămân doar din corpul inițial)", _empty5 <= 2, _empty5)

cfg = m.load_config()
check("load_config dict", isinstance(cfg, dict))

print()
print("RESULT:", "ALL OK" if not fails else f"{len(fails)} FAILURES: {fails}")
sys.exit(1 if fails else 0)
