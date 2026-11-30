"""
Baza de date cu unitatile de invatamant (Bucuresti + Ilfov).

- scoli.csv (langa aplicatie): denumire;sector;localitate;judet;adresa
- se poate importa din fisierul oficial "Reteaua scolara" (data.gov.ro, CSV sau XLSX)
- se completeaza singura cu ce corecteaza utilizatorul in aplicatie
"""
from __future__ import annotations

import csv
import difflib
import os
import re
import sys

from extractor import data_dir, norm

FIELDS = ["denumire", "sector", "localitate", "judet", "adresa"]

# cuvinte generice, ignorate la comparare
TYPE_WORDS = {
    "SCOALA", "GIMNAZIALA", "GIMNAZIU", "LICEUL", "LICEU", "TEORETIC", "TEHNOLOGIC", "COLEGIUL", "NATIONAL",
    "TEHNIC", "GRADINITA", "CU", "PROGRAM", "PRELUNGIT", "NORMAL", "SPECIALA", "SPECIAL", "PROFESIONALA",
    "NR", "DE", "SI", "PENTRU", "BILINGV", "ECONOMIC", "SPORTIV", "PEDAGOGIC", "ARTE", "CENTRUL", "SCOLAR",
    "EDUCATIE", "INCLUZIVA", "PALATUL", "COPIILOR", "SECTOR", "SECTORUL", "BUCURESTI", "STRUCTURA",
}


def db_path() -> str:
    return os.path.join(data_dir(), "scoli.csv")


def bundled_path() -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "scoli.csv")


def sector_from(*texts: str) -> str:
    for t in texts:
        m = re.search(r"SECTOR(?:UL)?\s*(\d)", norm(t or ""))
        if m:
            return f"SECTOR {m.group(1)}"
    return ""


ABBREV = {"SF": "SFANTUL", "SFT": "SFANTUL", "SFINTII": "SFINTII", "GRAL": "GENERAL", "GEN": "GENERAL",
          "ACAD": "ACADEMICIAN", "PROF": "PROFESOR", "DR": "DOCTOR", "REG": "REGELE", "VOIEVOD": "VOIEVOD"}


def tok_match(a: str, b: str) -> bool:
    if a == b:
        return True
    if len(a) == 1 or len(b) == 1:          # initiala: "N" ~ "NICOLAE"
        return a[0] == b[0]
    if a.startswith(b) or b.startswith(a):
        return min(len(a), len(b)) >= 3
    return difflib.SequenceMatcher(None, a, b).ratio() >= 0.8


def fuzzy_overlap(a: set, b: set) -> int:
    used, n = set(), 0
    for x in sorted(a, key=len, reverse=True):
        for y in b:
            if y not in used and tok_match(x, y):
                used.add(y)
                n += 1
                break
    return n


def key_tokens(name: str) -> tuple[str, set, str]:
    s = norm(name)
    s = re.sub(r"\b([A-Z]{1,5})\.", lambda m: ABBREV.get(m.group(1), m.group(1)) + " ", s)
    s = re.sub(r",?\s*SECTOR(?:UL)?\s*\d", " ", s)
    num = ""
    m = re.search(r"\bNR\.?\s*(\d+)", s) or re.search(r"\b(\d{1,3})\b", s)
    if m:
        num = m.group(1).lstrip("0")
    words = set(re.findall(r"[A-Z]+", s)) - TYPE_WORDS - {"A", "E", "I", "O"}
    kind = ""
    for k in ("GRADINITA", "LICEUL", "COLEGIUL", "SCOALA", "CENTRUL", "PALATUL"):
        if k in s:
            kind = k
            break
    return num, words, kind


class SchoolDB:
    def __init__(self):
        self.rows: list[dict] = []
        self.load()

    # ------------------------------------------------------------ persistenta
    def load(self):
        self.rows = []
        for p in (bundled_path(), db_path()):
            if os.path.isfile(p):
                with open(p, encoding="utf-8-sig", newline="") as f:
                    for r in csv.DictReader(f, delimiter=";"):
                        self._add(r)
                if p == db_path():
                    break  # fisierul local il contine deja pe cel livrat

    def save(self):
        try:
            with open(db_path(), "w", encoding="utf-8-sig", newline="") as f:
                w = csv.DictWriter(f, fieldnames=FIELDS, delimiter=";")
                w.writeheader()
                for r in sorted(self.rows, key=lambda r: (r["judet"], r["sector"], r["denumire"])):
                    w.writerow({k: r.get(k, "") for k in FIELDS})  # fara cheia interna _key
        except OSError:
            pass

    def _add(self, r: dict) -> bool:
        r = {k: norm(r.get(k, "") or "") for k in FIELDS}
        r["denumire"] = r["denumire"].replace('""', '"')
        if not r["denumire"]:
            return False
        for x in self.rows:
            if x["denumire"] == r["denumire"] and (x["sector"] == r["sector"] or not r["sector"]):
                for k in FIELDS:
                    if r[k] and not x[k]:
                        x[k] = r[k]
                return False
        self.rows.append(r)
        return True

    def learn(self, name: str, sector: str):
        """Retine ce a completat utilizatorul (scoala -> sector)."""
        name = re.sub(r",?\s*SECTOR(?:UL)?\s*\d\s*$", "", norm(name)).strip(" ,")
        if name and sector:
            self._add({"denumire": name, "sector": sector, "localitate": "BUCURESTI", "judet": "BUCURESTI"})

    # ------------------------------------------------------------------ import
    def import_file(self, path: str) -> int:
        """Importa lista oficiala (CSV / XLSX). Pastreaza doar Bucuresti si Ilfov."""
        rows = list(read_table(path))
        if not rows:
            raise ValueError("Fisierul este gol.")
        header = [norm(h) for h in rows[0]]

        def col(*keys, avoid=()):
            for i, h in enumerate(header):
                if any(k in h for k in keys) and not any(a in h for a in avoid):
                    return i
            return None

        c_name = col("DENUMIRE LUNGA")
        if c_name is None:
            c_name = col("DENUMIRE", "NUME UNITATE", "UNITATE", avoid=("PJ", "COD", "TIP", "SCURTA"))
        if c_name is None:
            c_name = col("DENUMIRE")
        c_jud = col("JUDET", avoid=("PJ",))
        c_jud = c_jud if c_jud is not None else col("JUDET")
        c_loc = col("LOCALITATE UNITATE")
        if c_loc is None:
            c_loc = col("LOCALITATE", avoid=("SUPERIOARA", "PJ"))
        c_loc = c_loc if c_loc is not None else col("LOCALITATE", avoid=("SUPERIOARA",))
        c_addr = col("ADRESA")
        c_str = col("STRADA")
        c_nr = col("NUMAR", "NR.", avoid=("TELEFON", "FAX", "ELEVI"))
        c_sec = col("SECTOR")
        c_tip = col("TIP UNITATE")
        if c_name is None:
            raise ValueError("Nu am gasit coloana cu denumirea unitatii.\nColoane: " + ", ".join(header[:30]))
        added = 0
        for r in rows[1:]:
            def g(i):
                return str(r[i]).strip() if i is not None and i < len(r) and r[i] is not None else ""
            jud, loc = norm(g(c_jud)), norm(g(c_loc))
            is_b = jud in ("B", "MUNICIPIUL BUCURESTI", "BUCURESTI") or "BUCURESTI" in loc
            is_if = jud in ("IF", "ILFOV") or "ILFOV" in jud
            if not (is_b or is_if):
                continue
            tip = norm(g(c_tip))
            if tip and "INVATAMANT" not in tip and "PALATUL" not in tip:
                continue        # inspectorate, cluburi sportive, comisii etc.
            street, nr = g(c_str), g(c_nr)
            addr = g(c_addr) or ", ".join(x for x in (street and f"STR. {street}", nr and f"NR. {nr}") if x)
            sector = sector_from(g(c_sec) and f"SECTOR {g(c_sec)}", loc, addr, g(c_name)) if is_b else ""
            judet = "ILFOV" if is_if else "BUCURESTI"
            if self._add({"denumire": g(c_name), "sector": sector, "localitate": loc, "judet": judet,
                          "adresa": addr}):
                added += 1
        self.save()
        return added

    # ------------------------------------------------------------------ cautare
    def match(self, name: str, limit: int = 5) -> list[tuple[float, dict]]:
        if not name or not self.rows:
            return []
        num, words, kind = key_tokens(name)
        target = norm(re.sub(r",?\s*SECTOR(?:UL)?\s*\d", "", name))
        out = []
        for r in self.rows:
            n2, w2, k2 = r.get("_key") or key_tokens(r["denumire"])
            r["_key"] = (n2, w2, k2)
            if num and n2 and num != n2:
                continue
            fz = fuzzy_overlap(words, w2)
            if num and not n2 and fz == 0:
                continue
            score = difflib.SequenceMatcher(None, target, r["denumire"]).ratio()
            if words or w2:
                inter = fz / max(1, len(words) + len(w2) - fz)
                score = 0.5 * score + 0.5 * inter
            if num and num == n2:
                score += 0.25
            if kind and k2 and kind != k2:
                score -= 0.2
            out.append((score, r))
        out.sort(key=lambda x: -x[0])
        # un singur rezultat cu acelasi numar si acelasi tip de unitate -> potrivire clara
        if num and out:
            same = [x for x in out if x[1]["_key"][0] == num and (not kind or x[1]["_key"][2] == kind)]
            if len(same) == 1 and same[0][0] < 0.85:
                out.remove(same[0])
                out.insert(0, (0.85, same[0][1]))
        return out[:limit]

    def best(self, name: str):
        """(randul, sigur?) - sigur doar daca potrivirea e clara si fara alte variante apropiate."""
        m = self.match(name)
        if not m or m[0][0] < 0.55:
            return None, False, m
        top = m[0]
        rivals = [x for x in m[1:] if x[0] > top[0] - 0.08 and x[1]["sector"] != top[1]["sector"]]
        located = bool(top[1]["sector"]) or top[1].get("judet") == "ILFOV"
        return top[1], (top[0] >= 0.8 and not rivals and located), m


def read_table(path: str):
    if path.lower().endswith((".xlsx", ".xlsm")):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        # primul rand cu cel putin 3 celule completate e capul de tabel
        for r in rows:
            if sum(1 for x in r if x not in (None, "")) >= 3:
                yield list(r)
                break
        for r in rows:
            yield list(r)
        return
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "cp1250", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    sample = text[:5000]
    delim = max([";", ",", "\t", "|"], key=sample.count)
    yield from csv.reader(text.splitlines(), delimiter=delim)
