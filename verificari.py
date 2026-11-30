"""
Verificari si ajutoare suplimentare:
  - locul fiecarui camp in PDF (pentru "clic pe camp -> arata in pagina")
  - a doua citire a CNP-ului (doar cifre) pentru a prinde cifre citite gresit
  - corector pentru diagnostic (dictionar de termeni + cuvinte invatate)
  - verificari de logica (scoala / clasa / nivel / valabilitate)
  - corecturi invatate din modificarile utilizatorului
"""
from __future__ import annotations

import difflib
import json
import os
import re
import sys

import extractor as E

# --------------------------------------------------------------------------- #
#  Locul campurilor in PDF
# --------------------------------------------------------------------------- #


def _plain(w):
    return E.strip_diacritics(w.text)


def span_bbox(p, start_rx, stop_rx=None, n_after=0, skip_start=False, max_words=80):
    """Dreptunghiul (300 dpi) care cuprinde cuvintele de la `start_rx` pana la `stop_rx` (exclusiv)."""
    words = p.words
    i0 = next((i for i, w in enumerate(words) if re.search(start_rx, _plain(w), re.I)), None)
    if i0 is None:
        return None
    sel = [] if skip_start else [words[i0]]
    for w in words[i0 + 1:i0 + 1 + max_words]:
        if stop_rx and re.search(stop_rx, _plain(w), re.I):
            break
        sel.append(w)
        if not stop_rx and len(sel) >= n_after + (0 if skip_start else 1):
            break
    if not sel:
        return None
    x0 = min(w.x for w in sel) - 12
    y0 = min(w.y for w in sel) - 12
    x1 = max(w.r for w in sel) + 12
    y1 = max(w.y + w.h for w in sel) + 12
    # textul care continua pe randul urmator: luam latimea intreaga
    if y1 - y0 > 2.2 * max(w.h for w in sel):
        x0, x1 = min(x0, 100), max(x1, 2380)
    return (max(0, x0), max(0, y0), x1, y1)


def locate_sources(rec, cert, rap):
    """rec.sources[col] = ("cert"/"raport", (x0, y0, x1, y1)) - coordonate la 300 dpi."""
    src = {}

    def put(cols, which, box):
        if box:
            for c in cols:
                src[c] = (which, [int(v) for v in box])

    if cert is not None:
        put("C", "cert", span_bbox(cert, r"T.n.rul$|T.n.rul\W", r"^mama"))
        put("F", "cert", span_bbox(cert, r"^mama$", r"^tat"))
        put("G", "cert", span_bbox(cert, r"^tat.l$", r"^n.scut"))
        put("E", "cert", span_bbox(cert, r"^n.scut$", r"^.n$|localitatea"))
        put("D", "cert", span_bbox(cert, r"^CNP", None, n_after=1))
        put("HI", "cert", span_bbox(cert, r"^domiciliat", r"^posesor"))
        put("N", "cert", span_bbox(cert, r"^Nivelul", None, n_after=1))
        put(["VALAB", "P"], "cert", span_bbox(cert, r"^valabil", r"^profesional"))
        if getattr(rec, "boxes_box", None):
            put(["L", "O", "ITIN"], "cert", rec.boxes_box)
        if getattr(rec, "c3_box", None):
            put(["C3", "T"], "cert", rec.c3_box)
        if getattr(rec, "nr_box", None):
            put("B", "cert", rec.nr_box)
    if rap is not None:
        put("Q", "raport", span_bbox(rap, r"^Diagnostic", r"^Prezentul"))
        put("R", "raport", span_bbox(rap, r"^Grad$", r"^Diagnostic"))
        put("S", "raport", span_bbox(rap, r"^prezint", None, n_after=4))
        if getattr(rap, "school_box", None):
            put("JKM", "raport", rap.school_box)
        if "C" not in src:
            put("C", "raport", span_bbox(rap, r"copilului", r"^CNP"))
        if "D" not in src:
            put("D", "raport", span_bbox(rap, r"^CNP", None, n_after=1))
    rec.sources = src


# --------------------------------------------------------------------------- #
#  A doua citire a CNP-ului (doar cifre)
# --------------------------------------------------------------------------- #

def reread_cnp(p) -> str:
    """Citeste din nou, doar cu cifre, zona de dupa cuvantul CNP. '' daca nu se poate."""
    try:
        import pytesseract
        if not getattr(pytesseract.pytesseract, "tesseract_cmd", "") or p.image is None:
            return ""
        ws = [w for w in p.words if re.match(r"^CNP", _plain(w))]
        if not ws:
            return ""
        w = ws[0]
        crop = p.image.crop((w.r + 5, w.y - 12, min(p.image.width, w.r + 620), w.y + w.h + 12)).convert("L")
        txt = pytesseract.image_to_string(crop, config="--psm 7 -c tessedit_char_whitelist=0123456789")
        d = re.sub(r"\D", "", txt)
        return d[:13] if len(d) >= 13 else ""
    except Exception:
        return ""


def double_check_cnp(rec, cert, rap):
    """Compara CNP-ul citit normal cu o a doua citire (doar cifre) de pe certificat si raport."""
    cur = rec.values.get("D", "")
    if not cur:
        return
    second = [x for x in (reread_cnp(cert) if cert is not None else "",
                          reread_cnp(rap) if rap is not None else "") if x]
    if not second:
        return
    rec.cnp_reads = second
    ok_cur = E.cnp_check(cur)[0] and (not rec.values.get("E") or E.cnp_birthdate(cur) == rec.values.get("E"))
    if all(s == cur for s in second):
        return
    good = [s for s in second if E.cnp_check(s)[0] and (not rec.values.get("E")
                                                         or E.cnp_birthdate(s) == rec.values.get("E"))]
    if not ok_cur and good:
        rec.set("D", good[0], E.VERIFY, f"Corectat prin a doua citire (doar cifre): {cur} → {good[0]}")
    elif ok_cur and any(s != cur for s in second):
        diff = [s for s in second if s != cur][0]
        rec.flag("D", E.VERIFY, f"A doua citire a dat {diff} - verifica cifrele in imagine")


# --------------------------------------------------------------------------- #
#  Corector diagnostic
# --------------------------------------------------------------------------- #

ENDINGS = ("", "A", "E", "I", "U", "UL", "LE", "LOR", "ILOR", "ULUI", "EI", "II", "ELE", "ATA", "AT", "ATE", "ATI",
           "ICA", "ICE", "IC", "ICI")


def _base_dir():
    return getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))


def _learn_file():
    return os.path.join(E.data_dir(), "corecturi_invatate.json")


class Vocab:
    def __init__(self):
        self.words = set()
        p = os.path.join(_base_dir(), "termeni.txt")
        if os.path.isfile(p):
            with open(p, encoding="utf-8") as f:
                self.words = {w.strip() for w in f if w.strip()}
        self.learned = {"words": [], "pairs": {}}
        try:
            with open(_learn_file(), encoding="utf-8") as f:
                self.learned = json.load(f)
        except Exception:
            pass
        self.words |= set(self.learned.get("words", []))

    def save(self):
        try:
            with open(_learn_file(), "w", encoding="utf-8") as f:
                json.dump(self.learned, f, ensure_ascii=False, indent=1)
        except OSError:
            pass

    # --- invatare din corecturile utilizatorului
    def learn_edit(self, old: str, new: str):
        """Retine perechile de cuvinte inlocuite (OCR -> corect) si cuvintele noi."""
        a = re.findall(r"[A-Z]+", E.norm(old))
        b = re.findall(r"[A-Z]+", E.norm(new))
        sm = difflib.SequenceMatcher(None, a, b)
        for op, i1, i2, j1, j2 in sm.get_opcodes():
            if op == "replace" and i2 - i1 == j2 - j1:
                for x, y in zip(a[i1:i2], b[j1:j2]):
                    if x != y and len(x) >= 3 and difflib.SequenceMatcher(None, x, y).ratio() >= 0.6:
                        d = self.learned["pairs"].setdefault(x, {})
                        d[y] = d.get(y, 0) + 1
        for w in b:
            if len(w) >= 4 and w not in self.words:
                self.words.add(w)
                self.learned["words"].append(w)
        self.save()

    def learned_fix(self, text: str):
        """Aplica perechile invatate de cel putin 2 ori. Intoarce (text, [schimbari])."""
        changes = []

        def sub(m):
            w = m.group(0)
            cand = self.learned["pairs"].get(w, {})
            if cand:
                best, n = max(cand.items(), key=lambda kv: kv[1])
                if n >= 2:
                    changes.append(f"{w} → {best}")
                    return best
            return w
        return re.sub(r"[A-Z]+", sub, text), changes

    # --- corector
    def _inflection(self, w: str) -> bool:
        for e1 in ENDINGS:
            if e1 and not w.endswith(e1):
                continue
            stem = w[:len(w) - len(e1)] if e1 else w
            if len(stem) < 4:
                continue
            for e2 in ENDINGS:
                if stem + e2 in self.words:
                    return True
        return False

    def check(self, text: str):
        """Intoarce (text_corectat, corecturi_automate, suspecte)."""
        fixed, auto, susp = text, [], []
        for w in sorted(set(re.findall(r"[A-Z]{5,}", text))):
            if w in self.words or self._inflection(w):
                continue
            close = difflib.get_close_matches(w, self.words, n=3, cutoff=0.8)
            if not close:
                continue
            best = close[0]
            # corectam singuri DOAR greseala tipica de OCR: o litera lipsa sau in plus, cuvant lung, si o
            # singura varianta posibila. Orice alta diferenta poate schimba sensul medical
            # (ex. MICRO/MACRO, PSIHOTIC/PSIHIC) -> doar sugestie, decide utilizatorul.
            one = [c for c in close if abs(len(c) - len(w)) == 1 and E.edit_distance(c, w) == 1]
            if len(w) >= 7 and len(one) == 1 and one[0] == best:
                fixed = re.sub(rf"\b{w}\b", best, fixed)
                auto.append(f"{w} → {best}")
            else:
                susp.append(f"{w} (poate {best}?)")
        return fixed, auto, susp


_VOCAB = None


def vocab() -> Vocab:
    global _VOCAB
    if _VOCAB is None:
        _VOCAB = Vocab()
    return _VOCAB


def spell_diagnostic(rec):
    q = rec.values.get("Q", "")
    if not q:
        return
    v = vocab()
    q2, learned = v.learned_fix(q)
    q3, auto, susp = v.check(q2)
    if q3 != q:
        rec.values["Q"] = q3
    notes = []
    if learned or auto:
        notes.append("Corectat automat: " + ", ".join(learned + auto))
    if susp:
        notes.append("Cuvinte posibil citite gresit: " + ", ".join(susp))
    if notes:
        rec.flag("Q", E.VERIFY, " | ".join(notes) + " - verifica in raport")


def apply_learned(rec, cols=("C", "F", "G", "I", "J")):
    v = vocab()
    for c in cols:
        val = rec.values.get(c, "")
        if not val:
            continue
        new, ch = v.learned_fix(val)
        if ch:
            rec.values[c] = new
            rec.flag(c, E.VERIFY, "Corectat automat (invatat din corecturile tale): " + ", ".join(ch))


# --------------------------------------------------------------------------- #
#  Verificari de logica (se pot rula din nou dupa modificari)
# --------------------------------------------------------------------------- #

LOGIC_TAG = "[logica] "


def logic_checks(rec) -> list:
    """Intoarce lista de (coloana, nivel, mesaj)."""
    v = rec.values
    out = []
    j, m, n = v.get("J", ""), v.get("M", ""), v.get("N", "")
    g = E.grade_of(m)
    if "GRADINITA" in j and "SCOALA" not in j and "LICEU" not in j and "COLEGIU" not in j and m.startswith("CLASA") \
            and "PREG" not in m:
        out.append(("M", E.ERROR, f"Unitatea e gradinita, dar clasa e {m}"))
    if re.search(r"SCOALA (GIMNAZIALA|PRIMARA)", j) and g is not None and g >= 9:
        out.append(("M", E.VERIFY, f"Scoala gimnaziala/primara, dar clasa e {m}"))
    if "GRUP" in m and n in ("PRIMAR", "GIMNAZIAL", "LICEAL"):
        out.append(("M", E.ERROR, f"Grupa de gradinita, dar nivelul e {n}"))
    va = v.get("VALAB", "")
    mm = re.match(r"FINALIZAREA CICLULUI (\w+)", va)
    if mm and n and mm.group(1)[:5] != n[:5] and not (mm.group(1) == "PRESCOLAR" and n == "ANTEPRESCOLAR"):
        out.append(("VALAB", E.VERIFY, f"Valabil pana la finalizarea ciclului {mm.group(1)}, dar nivelul e {n}"))
    return out


def apply_logic(rec):
    """Sterge mesajele de logica vechi si le pune pe cele actuale."""
    for c in ("M", "VALAB"):
        note = rec.notes.get(c, "")
        if LOGIC_TAG in note:
            parts = [x for x in note.split(" | ") if not x.startswith(LOGIC_TAG)]
            rec.notes[c] = " | ".join(parts)
            if not parts and rec.status.get(c) != E.OK:
                rec.status[c] = E.OK
    for c, lvl, msg in logic_checks(rec):
        rec.flag(c, lvl, LOGIC_TAG + msg)


def date_of(s: str):
    m = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", s or "")
    return (int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def date_checks(records):
    """Data certificatului: aceeasi in tot lotul (acelasi PDF) si nu inaintea datei raportului."""
    from collections import Counter
    by_pdf = {}
    for r in records:
        d = date_of(r.values.get("B", ""))
        if d:
            by_pdf.setdefault(r.pdf, []).append(d)
    common = {pdf: Counter(ds).most_common(1)[0][0] for pdf, ds in by_pdf.items() if len(ds) >= 3}
    out = {}
    for r in records:
        msgs = []
        d = date_of(r.values.get("B", ""))
        if d and r.pdf in common and d != common[r.pdf]:
            c = common[r.pdf]
            msgs.append(f"Data difera de restul lotului ({c[2]:02d}.{c[1]:02d}.{c[0]})")
        rd = date_of(getattr(r, "raport_nr", "") or "")
        if d and rd and rd > d:
            msgs.append(f"Data certificatului e inaintea datei raportului ({getattr(r, 'raport_nr', '')})")
        out[id(r)] = msgs
    return out
