"""
Lucrarea in curs: copiii cititi, cu modificarile si confirmarile facute, salvati automat pe disc.
Se poate inchide aplicatia si continua a doua zi; exportul in Excel se face o singura data, la final.

Locatie: %APPDATA%\\CertificateCES\\lucru  (pe Windows), altfel langa aplicatie.
Contine date personale ale copiilor - ramane doar pe acest calculator.
"""
from __future__ import annotations

import json
import os
import shutil
import uuid

from PIL import Image

import extractor as E

VERSION = 1
CROPS = ("nr_crop", "tulburari_crop", "school_crop", "boxes_crop")


def folder() -> str:
    base = os.environ.get("APPDATA") or E.app_dir()
    d = os.path.join(base, "CertificateCES", "lucru")
    os.makedirs(d, exist_ok=True)
    return d


def _file() -> str:
    return os.path.join(folder(), "lucrare.json")


def ensure_uid(r: E.Record) -> str:
    if not getattr(r, "uid", None):
        r.uid = uuid.uuid4().hex[:12]
    return r.uid


def _page_ref(p):
    if p is None:
        return None
    return {"pdf": p.pdf, "index": p.index, "rotated": bool(getattr(p, "rotated", False)),
            "engine": getattr(p, "engine", "")}


def _page_from_ref(d):
    if not d:
        return None
    p = E.Page(d["pdf"], d["index"], None, None, [], "", rotated=d.get("rotated", False),
               engine=d.get("engine", ""))
    return p


def save(records: list) -> None:
    d = folder()
    out = []
    keep = set()
    for r in records:
        uid = ensure_uid(r)
        crops = {}
        for name in CROPS:
            img = getattr(r, name, None)
            fn = f"{uid}_{name}.png"
            path = os.path.join(d, fn)
            if img is not None:
                if not os.path.isfile(path):
                    img.save(path)
                crops[name] = fn
                keep.add(fn)
        out.append({
            "uid": uid,
            "values": r.values, "status": r.status, "notes": r.notes, "warnings": r.warnings,
            "checks": getattr(r, "checks", []),
            "source": r.source, "pdf": r.pdf, "pages": r.pages,
            "confirmed": bool(getattr(r, "confirmed", False)),
            "exported": bool(getattr(r, "exported", False)),
            "school_candidates": [{k: v for k, v in c.items() if not k.startswith("_")}
                                  for c in getattr(r, "school_candidates", [])],
            "tulburari_info": getattr(r, "tulburari_info", None),
            "sources": getattr(r, "sources", {}),
            "orig": getattr(r, "orig", {}),
            "raport_nr": getattr(r, "raport_nr", ""),
            "learned_seen": getattr(r, "learned_seen", {}),
            "cert": _page_ref(r.cert), "raport": _page_ref(r.raport),
            "crops": crops,
        })
    tmp = _file() + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"version": VERSION, "records": out}, f, ensure_ascii=False)
    os.replace(tmp, _file())
    # imaginile copiilor scosi din lucrare
    for fn in os.listdir(d):
        if fn.endswith(".png") and fn not in keep:
            try:
                os.remove(os.path.join(d, fn))
            except OSError:
                pass


class LazyCrop:
    """Incarca decupajul de pe disc doar cand e afisat."""

    def __init__(self, path):
        self.path = path

    def load(self):
        try:
            with Image.open(self.path) as im:
                return im.copy()
        except OSError:
            return None


def load() -> list:
    if not os.path.isfile(_file()):
        return []
    try:
        with open(_file(), encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        return []
    d = folder()
    recs = []
    for x in data.get("records", []):
        r = E.Record()
        r.uid = x.get("uid")
        r.values = x.get("values", {})
        r.status = x.get("status", {})
        r.notes = x.get("notes", {})
        r.warnings = x.get("warnings", [])
        r.checks = x.get("checks", [])
        r.source = x.get("source", "")
        r.pdf = x.get("pdf", "")
        r.pages = x.get("pages", [])
        r.confirmed = x.get("confirmed", False)
        r.exported = x.get("exported", False)
        r.school_candidates = x.get("school_candidates", [])
        r.tulburari_info = x.get("tulburari_info")
        r.sources = {k: tuple(v) for k, v in x.get("sources", {}).items()}
        r.orig = x.get("orig", {})
        r.raport_nr = x.get("raport_nr", "")
        r.learned_seen = x.get("learned_seen", {})
        r.cert = _page_from_ref(x.get("cert"))
        r.raport = _page_from_ref(x.get("raport"))
        for name in CROPS:
            fn = x.get("crops", {}).get(name)
            setattr(r, name, LazyCrop(os.path.join(d, fn)) if fn else None)
        recs.append(r)
    return recs


def summary() -> dict | None:
    recs_path = _file()
    if not os.path.isfile(recs_path):
        return None
    try:
        with open(recs_path, encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        return None
    rs = data.get("records", [])
    if not rs:
        return None
    return {"total": len(rs), "confirmed": sum(1 for r in rs if r.get("confirmed")),
            "exported": sum(1 for r in rs if r.get("exported")),
            "modified": os.path.getmtime(recs_path),
            "pdfs": len({r.get("pdf") for r in rs})}


def clear() -> None:
    d = folder()
    shutil.rmtree(d, ignore_errors=True)
    os.makedirs(d, exist_ok=True)
