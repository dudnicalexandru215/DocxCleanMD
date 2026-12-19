"""„Înainte și după”: ce a schimbat curățarea în textul documentului, pe paragrafe.

Fiecare schimbare se poate respinge înainte de a păstra rezultatul:
- „changed”: paragraful are alt text -> respins, primește textul original;
- „removed”: curățarea a șters paragraful -> respins, se pune înapoi;
- „added”: curățarea a adăugat un paragraf (cuprins, titlu) -> respins, se scoate.
Formatarea (font, margini, stiluri) nu se compară: acolo e treaba profilului.
"""

import copy
import difflib

from docx.text.paragraph import Paragraph

from ..core.readers import open_document

MAX_LEN = 2000   # paragrafe foarte lungi: comparare doar pe primele caractere


def _paragraphs(doc):
    return [p for p in doc.paragraphs]


def _texts(paras):
    return [" ".join(p.text.split())[:MAX_LEN] for p in paras]


def diff_documents(original_path: str, cleaned_path: str) -> list:
    """Lista schimbărilor: {"id", "kind", "old", "new", "pos"}; pos e poziția
    paragrafului în documentul curățat (pentru „removed”: după care paragraf vine)."""
    old = _texts(_paragraphs(open_document(original_path, text_only=True)))
    new = _texts(_paragraphs(open_document(cleaned_path)))
    changes = []
    matcher = difflib.SequenceMatcher(a=old, b=new, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            continue
        changes.extend(_pair_block(old[i1:i2], new[j1:j2], j1))
    for n, change in enumerate(changes):
        change["id"] = n
    return changes


SIMILAR = 0.5      # peste atât, două paragrafe sunt „același paragraf, schimbat”


def _pair_block(olds, news, j0):
    """Un bloc diferit: fiecare paragraf vechi se potrivește, în ordine, cu primul
    paragraf nou destul de asemănător (curățarea scoate ** sau ##, adaugă cuprinsul).
    Ce rămâne nepotrivit e șters sau adăugat."""
    out, j = [], 0
    for text in olds:
        match = None
        for k in range(j, len(news)):
            if difflib.SequenceMatcher(a=text, b=news[k], autojunk=False).ratio() >= SIMILAR:
                match = k
                break
        if match is None:
            if text:
                out.append({"kind": "removed", "old": text, "new": "", "pos": j0 + j})
            continue
        for k in range(j, match):
            if news[k]:
                out.append({"kind": "added", "old": "", "new": news[k], "pos": j0 + k})
        if text != news[match]:
            out.append({"kind": "changed", "old": text, "new": news[match], "pos": j0 + match})
        j = match + 1
    for k in range(j, len(news)):
        if news[k]:
            out.append({"kind": "added", "old": "", "new": news[k], "pos": j0 + k})
    return out


def _set_text(para, text):
    """Textul nou păstrează formatarea primului fragment (run) al paragrafului."""
    runs = para.runs
    if not runs:
        para.add_run(text)
        return
    runs[0].text = text
    for run in runs[1:]:
        run._r.getparent().remove(run._r)


def apply_review(cleaned_path: str, changes, rejected_ids) -> int:
    """Pune la loc ce a fost respins și salvează documentul curățat. Întoarce câte s-au aplicat."""
    rejected = [c for c in changes if c["id"] in set(rejected_ids)]
    if not rejected:
        return 0
    doc = open_document(cleaned_path)
    paras = _paragraphs(doc)
    removals = []
    tail = paras[-1]._p if paras else None   # paragrafele puse după ultimul, în ordine
    # de la sfârșit spre început: pozițiile de dinainte rămân valabile; la aceeași
    # poziție paragrafele șterse se pun în ordinea lor (fiecare înaintea ancorei)
    for change in sorted(rejected, key=lambda c: (-c["pos"], c["id"])):
        pos = change["pos"]
        if change["kind"] == "changed" and pos < len(paras):
            _set_text(paras[pos], change["old"])
        elif change["kind"] == "added" and pos < len(paras):
            removals.append(paras[pos]._p)
        elif change["kind"] == "removed":
            anchor = paras[min(pos, len(paras) - 1)] if paras else None
            if anchor is None:
                doc.add_paragraph(change["old"])
                continue
            new_p = copy.deepcopy(anchor._p)
            if pos < len(paras):
                anchor._p.addprevious(new_p)
            else:
                tail.addnext(new_p)
                tail = new_p
            _set_text(Paragraph(new_p, anchor._parent), change["old"])
    for p_el in removals:
        p_el.getparent().remove(p_el)
    doc.save(cleaned_path)
    return len(rejected)
