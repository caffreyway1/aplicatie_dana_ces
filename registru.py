"""
Registrul copiilor exportati deja in Excel (dupa CNP) - pentru a semnala duplicatele
(ex. acelasi copil trecut si intr-un lot anterior, la o reorientare).
Fisier: copii_exportati.json langa aplicatie. Se completeaza automat la fiecare export si
se poate importa din Excel-urile completate inainte de folosirea aplicatiei.
"""
from __future__ import annotations

import datetime as dt
import json
import os
import re

import openpyxl

import extractor as E


def _file():
    return os.path.join(E.data_dir(), "copii_exportati.json")


class Registry:
    def __init__(self):
        self.data = {}
        try:
            with open(_file(), encoding="utf-8") as f:
                self.data = json.load(f)
        except Exception:
            self.data = {}

    def save(self):
        try:
            with open(_file(), "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=1)
        except OSError:
            pass

    def add(self, cnp: str, name: str, nr: str, fisier: str):
        cnp = re.sub(r"\D", "", str(cnp or ""))
        if len(cnp) != 13:
            return
        lst = self.data.setdefault(cnp, [])
        entry = {"nume": name, "nr": nr, "fisier": os.path.basename(fisier),
                 "data": dt.date.today().strftime("%d.%m.%Y")}
        if not any(e.get("nr") == nr and e.get("fisier") == entry["fisier"] for e in lst):
            lst.append(entry)

    def lookup(self, cnp: str) -> list:
        return self.data.get(re.sub(r"\D", "", str(cnp or "")), [])

    def import_excel(self, path: str) -> int:
        """Citeste un Excel completat anterior (acelasi cap de tabel) si retine CNP-urile."""
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        n = 0
        for ws in wb.worksheets:
            rows = ws.iter_rows(values_only=True)
            header = None
            for r in rows:
                cells = [E.norm(str(c or "")) for c in r]
                if any("CNP" in c for c in cells):
                    header = cells
                    break
            if not header:
                continue
            ci = next(i for i, c in enumerate(header) if "CNP" in c)
            ni = next((i for i, c in enumerate(header) if "NUME" in c and "MAMA" not in c and "TATA" not in c), None)
            bi = next((i for i, c in enumerate(header) if "EMITERII" in c or c.startswith("NR. SI DATA")), None)
            for r in rows:
                if ci >= len(r) or r[ci] in (None, ""):
                    continue
                cnp = re.sub(r"\D", "", str(r[ci]).split(".")[0])
                if len(cnp) != 13:
                    continue
                before = len(self.lookup(cnp))
                self.add(cnp, str(r[ni] or "") if ni is not None else "", str(r[bi] or "") if bi is not None else "",
                         path)
                n += len(self.lookup(cnp)) > before
        self.save()
        return n
