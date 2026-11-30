"""
Extragerea datelor din certificatele de orientare scolara (CMBRAE) scanate.

Fiecare copil = 2 pagini:
  - CERTIFICAT DE ORIENTARE SCOLARA SI PROFESIONALA (date copil, parinti, nivel, bife)
  - RAPORT SINTETIC DE EVALUARE (diagnostic, grad handicap, CES, unitate, clasa)

OCR local cu Tesseract (limba romana). Nimic nu paraseste calculatorul.
"""
from __future__ import annotations

import difflib
import os
import re
import shutil
import sys
import unicodedata
from dataclasses import dataclass, field

import numpy as np
import pymupdf
import pytesseract
from PIL import Image

DPI = 300

# Coloanele din Excel (A..T)
COLUMNS = [
    ("A", "NR. CRT."),
    ("B", "NR. SI DATA EMITERII CERTIFICATULUI DE ORIENTARE SCOLARA"),
    ("C", "NUME/ PRENUME COPIL"),
    ("D", "CNP COPIL"),
    ("E", "DATA NASTERII"),
    ("F", "NUME/ PRENUME MAMA"),
    ("G", "NUME/ PRENUME TATA"),
    ("H", "SECTOR DE DOMICILIU"),
    ("I", "DOMICILIUL COPILULUI"),
    ("J", "INSTITUTIA DE INVATAMANT"),
    ("K", "SECTOR UNITATII DE INVATAMANT"),
    ("L", "INVATAMANT SPECIAL / SCOALA DE MASA / SPITAL"),
    ("M", "CLASA"),
    ("N", "NIVEL"),
    ("O", "FORMA DE SCOLARIZARE"),
    ("P", "PERIOADA DE SCOLARIZARE"),
    ("Q", "DIAGNOSTIC"),
    ("R", "GRAD DE HANDICAP"),
    ("S", "CU CES / FARA CES"),
    ("T", "OBSERVATII"),
]
OM_TEXT = "OM 3124/2017"

# Campuri ajutatoare (nu sunt coloane in Excel, dar se pot alege din lista in aplicatie)
#   C3    = ce e selectat la "cu cerinte educationale speciale", punctul c)  -> decide coloana T
#   ITIN  = bifa "cu profesor itinerant si de sprijin"                        -> inceputul coloanei P
#   VALAB = "Prezentul certificat este valabil pana la ..."                   -> restul coloanei P
C3_TULB = "TULBURARI DE INVATARE"
C3_DIF = "DIFICULTATI DE INVATARE"
C3_NONE = "NIMIC SELECTAT (TAIAT / NEMARCAT)"
C3_CHOICES = [C3_TULB, C3_DIF, C3_NONE]
ITIN_PREFIX = "CU PROFESOR ITINERANT SI DE SPRIJIN, "
P_TAIL = " SAU PANA LA O NOUA REORIENTARE SCOLARA SI PROFESIONALA"


def build_p(itin: str, valab: str, prefix: str = "") -> str:
    """Coloana P din bucatile ei: [alt prefix, ][CU PROFESOR ITINERANT..., ]PREZENTUL CERTIFICAT..."""
    if not valab:
        return ""
    s = f"PREZENTUL CERTIFICAT ESTE VALABIL PANA LA {valab}{P_TAIL}"
    if itin == "DA":
        s = ITIN_PREFIX + s
    elif itin and itin != "NU":
        s = itin.rstrip(", ") + ", " + s        # varianta scrisa de mana
    if prefix:
        s = prefix.rstrip(", ") + ", " + s
    return s


def t_from_c3(c3: str) -> str:
    return OM_TEXT if c3 == C3_TULB else ""


def valab_choices(year: int | None = None) -> list:
    import datetime as _dt
    y = year or _dt.date.today().year
    out = [f"FINALIZAREA CICLULUI {c}" for c in ("PRESCOLAR", "PRIMAR", "GIMNAZIAL", "LICEAL", "PROFESIONAL")]
    out += [f"DATA DE 31.08.{y + k}" for k in range(0, 5)]
    return out

# Nivel de incredere pentru fiecare camp (folosit la colorare in ecranul de verificare)
OK, VERIFY, ERROR = "ok", "verifica", "eroare"


# --------------------------------------------------------------------------- #
#  Tesseract
# --------------------------------------------------------------------------- #
def app_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def data_dir() -> str:
    """Folderul cu datele aplicatiei (setari, registru, corecturi invatate, scoli completate):
    %APPDATA%\\CertificateCES pe Windows - se poate scrie fara drepturi de administrator."""
    base = os.environ.get("APPDATA")
    d = os.path.join(base, "CertificateCES") if base else app_dir()
    try:
        os.makedirs(d, exist_ok=True)
    except OSError:
        d = app_dir()
    return d


def configure_tesseract() -> str:
    """Gaseste tesseract.exe. Intoarce calea sau ridica RuntimeError."""
    candidates = [
        os.path.join(app_dir(), "tesseract", "tesseract.exe"),
        os.path.join(getattr(sys, "_MEIPASS", app_dir()), "tesseract", "tesseract.exe"),
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
        shutil.which("tesseract") or "",
    ]
    for c in candidates:
        if c and os.path.isfile(c):
            pytesseract.pytesseract.tesseract_cmd = c
            tessdata = os.path.join(os.path.dirname(c), "tessdata")
            if os.path.isdir(tessdata) and not os.environ.get("TESSDATA_PREFIX"):
                os.environ["TESSDATA_PREFIX"] = tessdata
            langs = pytesseract.get_languages(config="")
            if "ron" not in langs:
                raise RuntimeError(
                    "Tesseract este instalat, dar lipseste limba romana (ron).\n"
                    "Reinstaleaza Tesseract si bifeaza 'Romanian' la Additional language data."
                )
            return c
    raise RuntimeError(
        "Nu am gasit Tesseract OCR.\n"
        "Instaleaza-l de la https://github.com/UB-Mannheim/tesseract/wiki\n"
        "(bifeaza limba 'Romanian' in timpul instalarii)."
    )


# --------------------------------------------------------------------------- #
#  Text helpers
# --------------------------------------------------------------------------- #
def strip_diacritics(s: str) -> str:
    s = (s.replace("ş", "s").replace("Ş", "S").replace("ţ", "t").replace("Ţ", "T")
          .replace("ș", "s").replace("Ș", "S").replace("ț", "t").replace("Ț", "T"))
    s = unicodedata.normalize("NFKD", s)
    return "".join(ch for ch in s if not unicodedata.combining(ch))


def norm(s: str) -> str:
    """Majuscule, fara diacritice, spatii curate, liniute/ghilimele simple."""
    if not s:
        return ""
    s = strip_diacritics(s)
    s = (s.replace("–", "-").replace("—", "-").replace("„", '"').replace("”", '"')
          .replace("“", '"').replace("’", "'").replace("`", "'"))
    s = s.upper()
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"\s+([,.;:)])", r"\1", s)
    s = re.sub(r"([(])\s+", r"\1", s)
    s = re.sub(r",(?=\S)", ", ", s)
    return s.strip(" ,;")


def fix_names(s: str) -> str:
    """Corecturi OCR frecvente in nume (l/I confundate)."""
    s = re.sub(r"\bLOAN\b", "IOAN", s)
    s = re.sub(r"\bLON\b", "ION", s)
    s = re.sub(r"\bLONUT\b", "IONUT", s)
    s = re.sub(r"\bLONELA\b", "IONELA", s)
    s = re.sub(r"\bLULIAN\b", "IULIAN", s)
    s = re.sub(r"\bLULIA\b", "IULIA", s)
    s = re.sub(r"\bLOANA\b", "IOANA", s)
    s = re.sub(r"\bLRINA\b", "IRINA", s)
    s = re.sub(r"\bLOSIF\b", "IOSIF", s)
    s = re.sub(r"\bLANIS\b", "IANIS", s)
    s = re.sub(r"\bLLINCA\b", "ILINCA", s)
    return s


def fix_person(s: str) -> str:
    """Nume de persoana: fara caractere parazite citite din pata/chenar ($ | [ ] ...)."""
    s = re.sub(r"[$|\\{}\[\]]", "", s)
    return fix_names(re.sub(r"\s{2,}", " ", s).strip())


def fix_qi(s: str) -> str:
    # "OI 70", "Ql 70", "QL 70" -> "QI 70"
    return re.sub(r"\b[O0Q][IL1|]\b(?=\s*[-=:]?\s*\d)", "QI", s)


# --------------------------------------------------------------------------- #
#  CNP
# --------------------------------------------------------------------------- #
CNP_WEIGHTS = "279146358279"


def cnp_check(cnp: str) -> tuple[bool, str]:
    if not re.fullmatch(r"\d{13}", cnp or ""):
        return False, "CNP-ul nu are 13 cifre"
    s = sum(int(a) * int(b) for a, b in zip(cnp[:12], CNP_WEIGHTS))
    c = s % 11
    c = 1 if c == 10 else c
    if c != int(cnp[12]):
        return False, f"CNP invalid (cifra de control ar trebui sa fie {c}, nu {cnp[12]})"
    return True, ""


def cnp_birthdate(cnp: str) -> str | None:
    if not re.fullmatch(r"\d{13}", cnp or ""):
        return None
    sx, yy, mm, dd = cnp[0], cnp[1:3], cnp[3:5], cnp[5:7]
    century = {"1": 1900, "2": 1900, "3": 1800, "4": 1800, "5": 2000, "6": 2000, "7": 1900, "8": 1900}.get(sx)
    if not century:
        return None
    return f"{dd}.{mm}.{century + int(yy)}"


# --------------------------------------------------------------------------- #
#  OCR page
# --------------------------------------------------------------------------- #
@dataclass
class Word:
    text: str
    x: int
    y: int
    w: int
    h: int
    line: tuple

    @property
    def r(self):
        return self.x + self.w

    @property
    def cy(self):
        return self.y + self.h // 2


@dataclass
class Page:
    pdf: str
    index: int
    image: Image.Image | None
    gray: np.ndarray | None
    words: list
    text: str
    kind: str = "?"  # "cert" / "raport" / "?"
    rotated: bool = False  # pagina era scanata invers
    engine: str = "tesseract"  # "tesseract" sau "text PDF" (ex. OCR facut in Adobe Acrobat)

    def load_image(self):
        """Imaginea paginii la 300 dpi (doar cat timp e nevoie de ea - economie de memorie)."""
        if self.image is None:
            self.image = render_page(self.pdf, self.index, rotated=self.rotated)
            self.gray = np.asarray(self.image.convert("L"))
        return self.image

    def release_image(self):
        self.image = None
        self.gray = None

    def lines(self):
        out, cur, key = [], [], None
        for w in self.words:
            if w.line != key and cur:
                out.append(cur)
                cur = []
            key = w.line
            cur.append(w)
        if cur:
            out.append(cur)
        return out


def render_page(pdf_path: str, idx: int, dpi: int = DPI, rotated: bool = False) -> Image.Image:
    doc = pymupdf.open(pdf_path)
    try:
        pix = doc[idx].get_pixmap(dpi=dpi)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    finally:
        doc.close()
    return img.rotate(180, expand=True) if rotated else img


def text_layer_words(pdf_path: str, idx: int) -> list:
    """Cuvintele din stratul de text al PDF-ului (ex. dupa 'Recunoastere text' in Adobe Acrobat),
    cu coordonatele convertite la pixeli de 300 dpi. Lista goala daca pagina nu are text."""
    doc = pymupdf.open(pdf_path)
    try:
        page = doc[idx]
        raw = page.get_text("words", sort=False)
        if page.rotation:
            mat = page.rotation_matrix
        else:
            mat = None
    finally:
        doc.close()
    k = DPI / 72.0
    out = []
    for x0, y0, x1, y1, t, b, ln, wn in raw:
        if mat is not None:
            r = pymupdf.Rect(x0, y0, x1, y1) * mat
            x0, y0, x1, y1 = r.x0, r.y0, r.x1, r.y1
        t = t.strip()
        if t:
            out.append(Word(t, int(x0 * k), int(y0 * k), max(1, int((x1 - x0) * k)), max(1, int((y1 - y0) * k)),
                            (b, 0, ln)))
    out.sort(key=lambda w: (w.line[0], w.line[2], w.x))
    return out


def page_from_words(pdf_path: str, idx: int, words: list, engine: str) -> Page:
    lines, cur, key = [], [], None
    for w in words:
        if w.line != key and cur:
            lines.append(" ".join(cur))
            cur = []
        key = w.line
        cur.append(w.text)
    if cur:
        lines.append(" ".join(cur))
    text = "\n".join(lines)
    p = Page(pdf_path, idx, None, None, words, text, engine=engine)
    up = strip_diacritics(text).upper()
    if "CERTIFICAT DE ORIENTARE" in up:
        p.kind = "cert"
    elif "RAPORT SINTETIC" in up:
        p.kind = "raport"
    return p


def render_pages(pdf_path: str):
    doc = pymupdf.open(pdf_path)
    for i, pg in enumerate(doc):
        pix = pg.get_pixmap(dpi=DPI)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        yield i, img
    doc.close()


def ocr_page(pdf_path: str, idx: int, img: Image.Image) -> Page:
    d = pytesseract.image_to_data(img, lang="ron", config="--psm 4", output_type=pytesseract.Output.DICT)
    words = []
    for i, t in enumerate(d["text"]):
        if t and t.strip():
            words.append(Word(t.strip(), d["left"][i], d["top"][i], d["width"][i], d["height"][i],
                              (d["block_num"][i], d["par_num"][i], d["line_num"][i])))
    lines, cur, key = [], [], None
    for w in words:
        if w.line != key and cur:
            lines.append(" ".join(cur))
            cur = []
        key = w.line
        cur.append(w.text)
    if cur:
        lines.append(" ".join(cur))
    text = "\n".join(lines)
    gray = np.asarray(img.convert("L"))
    p = Page(pdf_path, idx, img, gray, words, text)
    up = strip_diacritics(text).upper()
    if "CERTIFICAT DE ORIENTARE" in up:
        p.kind = "cert"
    elif "RAPORT SINTETIC" in up:
        p.kind = "raport"
    return p


# --------------------------------------------------------------------------- #
#  Image analysis: checkboxes, strike-through, bold
# --------------------------------------------------------------------------- #
def dark(gray: np.ndarray) -> np.ndarray:
    return gray < 140


def _vertical_runs(reg: np.ndarray) -> np.ndarray:
    """Pentru fiecare coloana: cea mai lunga secventa verticala de pixeli negri."""
    out = np.zeros(reg.shape[1], dtype=int)
    for j in range(reg.shape[1]):
        col = reg[:, j]
        if not col.any():
            continue
        d = np.diff(np.concatenate([[0], col.astype(np.int8), [0]]))
        st, en = np.where(d == 1)[0], np.where(d == -1)[0]
        out[j] = (en - st).max()
    return out


def _row_segments(row: np.ndarray, min_len: int = 45, gap: int = 3):
    d = np.diff(np.concatenate([[0], row.astype(np.int8), [0]]))
    st, en = np.where(d == 1)[0], np.where(d == -1)[0]
    segs, cur = [], None
    for s, e in zip(st, en):
        if cur and s - cur[1] <= gap:
            cur[1] = e
        else:
            if cur:
                segs.append(tuple(cur))
            cur = [s, e]
    if cur:
        segs.append(tuple(cur))
    return [(s, e - 1) for s, e in segs if e - s >= min_len]


def _box_from_horizontals(reg: np.ndarray):
    """Casuta gasita dupa laturile orizontale (sus/jos), care raman intregi la scanare
    chiar cand o latura verticala e stearsa. Intoarce (x0, x1, y0, y1) sau None."""
    lines = []   # (y, x0, x1)
    for y in range(reg.shape[0]):
        for s, e in _row_segments(reg[y]):
            if e - s <= 110:
                lines.append((y, s, e))
    # unim randurile adiacente ale aceleiasi linii
    merged = []
    for y, s, e in lines:
        for m in merged:
            if y - m[0] <= 3 and abs(s - m[1]) <= 8 and abs(e - m[2]) <= 8:
                m[0] = y
                break
        else:
            merged.append([y, s, e])
    best = None
    for i, (yt, s1, e1) in enumerate(merged):
        for yb, s2, e2 in merged[i + 1:]:
            if 50 <= yb - yt <= 115 and abs(s1 - s2) <= 10 and abs(e1 - e2) <= 10:
                w = min(e1, e2) - max(s1, s2)
                if 45 <= w <= 110 and 0.6 * w <= yb - yt <= 1.6 * w:
                    cand = (max(s1, s2), min(e1, e2), yt, yb)
                    # casuta trebuie sa fie la inaltimea cuvantului (centrul regiunii)
                    if not (yt < reg.shape[0] / 2 < yb):
                        continue
                    # si sa aiba macar o latura verticala vizibila
                    sides = [reg[yt:yb + 1, max(0, x - 2):x + 3].any(axis=1).mean() for x in (cand[0], cand[1])]
                    cov = max(sides)
                    if cov < 0.85:
                        continue
                    key = (round(cov, 1), cand[1])     # cea mai bine inchisa, apoi cea mai apropiata de cuvant
                    if best is None or key > best[0]:
                        best = (key, cand)
    return best[1] if best else None


def checkbox_left_of(page: Page, word: Word) -> float:
    """Densitatea de cerneala in interiorul casutei aflate imediat la stanga cuvantului.
    Casuta = doua laturi verticale (40-95 px la 300 dpi), cea mai apropiata de cuvant."""
    h = max(word.h, 34)
    cy = word.cy
    x1 = word.x + 4
    x0 = max(0, x1 - 230)
    y0, y1 = max(0, cy - 70), cy + 70
    reg = dark(page.gray[y0:y1, x0:x1])
    if reg.size == 0:
        return 0.0
    hb = _box_from_horizontals(reg)
    if hb is not None:
        bx0, bx1, by0, by1 = hb
        mx, my = int((bx1 - bx0) * 0.25), int((by1 - by0) * 0.25)
        inner = reg[by0 + my:by1 - my, bx0 + mx:bx1 - mx]
        return float(inner.mean()) if inner.size else 0.0
    vr = _vertical_runs(reg)
    cols = np.where((vr >= 52) & (vr <= 115))[0]
    # grupeaza coloanele adiacente in linii verticale
    lines = []
    for c in cols:
        if lines and c - lines[-1][1] <= 3:
            lines[-1][1] = c
        else:
            lines.append([c, c])
    def col_extent(c):
        col = reg[:, c]
        d = np.diff(np.concatenate([[0], col.astype(np.int8), [0]]))
        st, en = np.where(d == 1)[0], np.where(d == -1)[0]
        k = int(np.argmax(en - st))
        return st[k], en[k] - 1

    best = None
    for i in range(len(lines) - 1, 0, -1):
        for j in range(i - 1, -1, -1):
            lx, rx = lines[j][1], lines[i][0]
            wdt = rx - lx
            if not (45 <= wdt <= 100):
                continue
            lc = max(range(lines[j][0], lines[j][1] + 1), key=lambda c: vr[c])
            rc = max(range(lines[i][0], lines[i][1] + 1), key=lambda c: vr[c])
            t1, b1 = col_extent(lc)
            t2, b2 = col_extent(rc)
            if abs(t1 - t2) > 12 or abs(b1 - b2) > 12:
                continue
            top, bot = max(t1, t2), min(b1, b2)
            if not (0.7 * wdt <= bot - top <= 1.5 * wdt) or not (50 <= bot - top <= 115):
                continue
            # laturile orizontale (sus si jos) trebuie sa existe
            span = reg[:, lx:rx + 1]
            def has_h(y):
                rows = span[max(0, y - 4):y + 5]
                return rows.size and rows.mean(axis=1).max() > 0.7
            if not (has_h(top) and has_h(bot)):
                continue
            best = (lx, rx, top, bot)
            break
        if best:
            break
    if best is None:
        # fara casuta vizibila: zona centrala din stanga cuvantului (ex. "x" scris direct)
        hh, ww = reg.shape
        inner = reg[int(hh * 0.3):int(hh * 0.7), max(0, ww - int(2.0 * h)):max(1, ww - int(0.5 * h))]
        return float(inner.mean()) if inner.size else 0.0
    bx0, bx1, by0, by1 = best
    mx, my = int((bx1 - bx0) * 0.25), int((by1 - by0) * 0.25)
    inner = reg[by0 + my:by1 - my, bx0 + mx:bx1 - mx]
    return float(inner.mean()) if inner.size else 0.0


def band_run_fraction(reg: np.ndarray, band: int = 2, gap: int = 4) -> float:
    """Cea mai lunga linie orizontala (in fractie din latime), cautata pe benzi de `band` randuri,
    cu goluri de cel mult `gap` pixeli inchise. O linie de taiere da ~1.0, textul normal < 0.3."""
    if reg.size == 0:
        return 0.0
    best = 0
    for i in range(max(1, reg.shape[0] - band + 1)):
        row = reg[i:i + band].any(axis=0)
        d = np.diff(np.concatenate([[0], row.astype(np.int8), [0]]))
        st, en = np.where(d == 1)[0], np.where(d == -1)[0]
        cur, prev = 0, None
        for s, e in zip(st, en):
            cur = cur + (e - prev) if prev is not None and s - prev <= gap else e - s
            prev = e
            best = max(best, cur)
    return best / reg.shape[1]


def strike_rows(reg: np.ndarray, band: int = 2, gap: int = 4, thr: float = 0.8) -> np.ndarray:
    """Masca randurilor care fac parte dintr-o linie de taiere (pentru a le exclude la masurarea bold)."""
    mask = np.zeros(reg.shape[0], dtype=bool)
    for i in range(reg.shape[0]):
        if band_run_fraction(reg[i:i + 1], 1, gap) > thr:
            mask[max(0, i - 1):i + 2] = True
    return mask


def is_struck(gray: np.ndarray, x0: int, x1: int, y0: int, y1: int) -> tuple[bool, float]:
    reg = dark(gray[y0:y1, x0:x1])
    frac = band_run_fraction(reg)
    return frac > 0.62, float(frac)


def stroke_width(gray: np.ndarray, x0: int, x1: int, y0: int, y1: int, skip_rows=None) -> float:
    """Grosimea medie a tusei (lungimea medie a secventelor orizontale negre).
    Text normal ~5-6 px la 300 dpi, text bold ~7 px."""
    reg = dark(gray[y0:y1, x0:x1]).copy()
    if skip_rows is not None:
        reg[skip_rows] = False
    lens = []
    for row in reg:
        if not row.any():
            continue
        d = np.diff(np.concatenate([[0], row.astype(np.int8), [0]]))
        starts, ends = np.where(d == 1)[0], np.where(d == -1)[0]
        lens.extend((ends - starts)[(ends - starts) < 20])
    return float(np.mean(lens)) if lens else 0.0


def text_line_bbox(gray: np.ndarray, y0: int, y1: int, x_from: int, x_to: int):
    reg = dark(gray[y0:y1, x_from:x_to])
    cols = np.where(reg.sum(axis=0) > 0)[0]
    rows = np.where(reg.sum(axis=1) > 0)[0]
    if not len(cols):
        return None
    return x_from + cols.min(), x_from + cols.max(), y0 + rows.min(), y0 + rows.max()


# --------------------------------------------------------------------------- #
#  Result
# --------------------------------------------------------------------------- #
@dataclass
class Record:
    values: dict = field(default_factory=dict)      # col -> value
    status: dict = field(default_factory=dict)      # col -> OK / VERIFY / ERROR
    notes: dict = field(default_factory=dict)       # col -> explicatie
    cert: Page | None = None
    raport: Page | None = None
    nr_crop: Image.Image | None = None
    school_crop: Image.Image | None = None
    tulburari_crop: Image.Image | None = None
    boxes_crop: Image.Image | None = None
    source: str = ""
    warnings: list = field(default_factory=list)
    checks: list = field(default_factory=list)
    pdf: str = ""
    pages: list = field(default_factory=list)

    def set(self, col, value, status=OK, note=""):
        self.values[col] = value
        self.status[col] = status
        if note:
            self.notes[col] = note

    def flag(self, col, status, note):
        order = {OK: 0, VERIFY: 1, ERROR: 2}
        if order[status] > order[self.status.get(col, OK)]:
            self.status[col] = status
        self.notes[col] = (self.notes.get(col, "") + " | " if self.notes.get(col) else "") + note


# --------------------------------------------------------------------------- #
#  Parsing certificat
# --------------------------------------------------------------------------- #
def find_words(page: Page, pattern: str, y_min=0, y_max=10 ** 9):
    rx = re.compile(pattern, re.I)
    return [w for w in page.words if rx.search(strip_diacritics(w.text)) and y_min <= w.y <= y_max]


def flat(text: str) -> str:
    return re.sub(r"\s+", " ", text)


DOCNR_RX = r"(\d[\d ]{1,6})\s*/\s*([\d.,:\]|lI ]{8,14}\d)"


def norm_docnr(nr: str, date: str) -> str:
    """'3586 ', '07.]0.2026' -> '3586/07.10.2026'"""
    nr = re.sub(r"\D", "", nr)
    d = date.translate(str.maketrans({"]": "1", "|": "1", "l": "1", "I": "1"}))
    digits = re.sub(r"\D", "", d)
    if len(digits) >= 8:
        digits = digits[-8:]
        d = f"{digits[:2]}.{digits[2:4]}.{digits[4:]}"
    else:
        d = re.sub(r"[^\d.]", "", d)
    return f"{nr}/{d}"


def edit_distance(a: str, b: str) -> int:
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def name_key(s: str) -> str:
    return "".join(re.findall(r"[A-Z]{2,}", norm(s or "")))


def same_person(a: str, b: str) -> bool:
    """Acelasi nume, tolerand ordinea prenumelor, cratime si mici greseli de citire."""
    ta = set(re.findall(r"[A-Z]{2,}", norm(a)))
    tb = set(re.findall(r"[A-Z]{2,}", norm(b)))
    if not ta or not tb:
        return False
    hit = sum(1 for x in ta if any(x == y or difflib.SequenceMatcher(None, x, y).ratio() >= 0.8 for y in tb))
    return hit >= min(2, len(ta), len(tb))


def cross_checks(rec: Record, cert_cnp: str, r_vals: dict) -> list:
    """Pasul de verificare certificat <-> raport. Fiecare verificare:
    {key, label, cert, raport, level (ok/verifica/eroare), note, ack}"""
    out = []

    def add(key, label, a, b, level, note=""):
        out.append({"key": key, "label": label, "cert": a or "-", "raport": b or "-", "level": level,
                    "note": note, "ack": False})

    v = rec.values
    # 1. Numele copilului
    a, b = v.get("C", ""), r_vals.get("C", "")
    if not a or not b:
        add("nume", "Numele copilului", a, b, VERIFY, "Numele nu a putut fi citit pe una dintre pagini")
    elif name_key(a) == name_key(b):
        add("nume", "Numele copilului", a, b, OK)
    else:
        ratio = difflib.SequenceMatcher(None, name_key(a), name_key(b)).ratio()
        if ratio >= 0.85:
            add("nume", "Numele copilului", a, b, VERIFY,
                "Diferenta mica - probabil o litera citita gresit. Verifica in imagini.")
        else:
            add("nume", "Numele copilului", a, b, ERROR,
                "Numele difera pe certificat si pe raport - poate fi raportul altui copil!")
    # 2. CNP
    a, b = cert_cnp, r_vals.get("D", "")
    if not a or not b:
        add("cnp", "CNP", a, b, VERIFY, "CNP-ul nu a putut fi citit pe una dintre pagini")
    elif a == b:
        add("cnp", "CNP", a, b, OK)
    else:
        diff = sum(x != y for x, y in zip(a, b)) + abs(len(a) - len(b))
        if diff <= 2:
            add("cnp", "CNP", a, b, VERIFY,
                f"Difera {diff} cifr{'a' if diff == 1 else 'e'} - probabil citire gresita. "
                f"In Excel trece: {v.get('D', '')} (cel valid). Verifica in imagini.")
        else:
            add("cnp", "CNP", a, b, ERROR, "CNP-uri complet diferite - poate fi raportul altui copil!")
    # 3. Numarul raportului
    a, b = getattr(rec, "cert_raw", {}).get("NR", ""), r_vals.get("NR", "")
    if a and b:
        if a == b:
            add("nr", "Nr. raport (certificatul: «conform raportului nr. …»)", a, b, OK)
        else:
            (na, da), (nb, db) = a.split("/", 1), b.split("/", 1)
            dist = edit_distance(na, nb) + edit_distance(da, db)
            add("nr", "Nr. raport (certificatul: «conform raportului nr. …»)", a, b,
                VERIFY if dist <= 2 else ERROR,
                "Mica diferenta (o cifra) - poate fi citire gresita sau greseala in document."
                if dist <= 2 else "Certificatul pare sa se refere la alt raport!")
    elif a or b:
        add("nr", "Nr. raport (certificatul: «conform raportului nr. …»)", a, b, OK,
            "Numarul nu a putut fi citit pe una dintre pagini")
    # 4. Parintele care a facut cererea
    par = r_vals.get("PARINTE", "")
    if par:
        mama, tata = v.get("F", ""), v.get("G", "")
        if same_person(par, mama) or same_person(par, tata):
            add("parinte", "Părintele care a făcut cererea", f"mama: {mama} · tata: {tata}", par, OK)
        else:
            cal = r_vals.get("CALITATE", "")
            add("parinte", "Părintele care a făcut cererea", f"mama: {mama} · tata: {tata}", par, VERIFY,
                "Persoana din raport nu apare ca mama/tata pe certificat"
                + (f" (in raport: in calitate de {cal.lower()})" if cal else "")
                + " - poate fi alt reprezentant legal sau o greseala.")
    # 5. Adresa: strada + numerele (NR., BL., SC., ET., AP.)
    if r_vals.get("I") and v.get("I"):
        sa, sb = street_of(v["I"]), street_of(r_vals["I"])
        n = rec.notes.get("I", "") if rec.status.get("I") != OK else ""
        if sa and sb and not same_street(sa, sb):
            add("adresa", "Adresa", v["I"], r_vals["I"], ERROR,
                "Strada difera intre certificat si raport (in raport poate fi adresa de rezidenta) - verifica!")
        elif "diferit pe raport" in n:
            add("adresa", "Adresa", v["I"], r_vals["I"], VERIFY, n)
        else:
            add("adresa", "Adresa", v["I"], r_vals["I"], OK,
                n + " (corectat automat)" if n else "")
    # 6. Nivelul
    niv_r = norm(getattr(rec, "raport_nivel", "") or "")
    niv_r = "LICEAL" if niv_r.startswith("LICE") else niv_r
    if niv_r and v.get("N"):
        same = niv_r[:5] == v["N"][:5] or (niv_r.startswith("PREG") and v["N"] == "PRIMAR")
        add("nivel", "Nivelul", v["N"], niv_r, OK if same else VERIFY,
            "" if same else "Nivelul difera intre certificat si raport")
    return out


def same_street(a: str, b: str) -> bool:
    """Aceeasi strada, tolerand prescurtari ('AL. OBREGIA' = 'ALEXANDRU OBREGIA') si litere citite gresit."""
    ta, tb = a.split(), b.split()
    if not ta or not tb:
        return True

    def m(x, y):
        if x == y:
            return True
        if min(len(x), len(y)) <= 3 and (x.startswith(y) or y.startswith(x)):
            return True
        return min(len(x), len(y)) >= 4 and difflib.SequenceMatcher(None, x, y).ratio() >= 0.75

    hit = sum(1 for x in ta if any(m(x, y) for y in tb))
    return hit >= min(len(ta), len(tb))


def street_of(addr: str) -> str:
    """Numele strazii, fara tip (STR./BD./ALEEA...), fara numere (cuvinte separate prin spatiu)."""
    s = norm(addr)
    s = re.sub(r"^BUCURESTI,\s*", "", s)
    s = s.split(",")[0]
    s = re.sub(r"\b(STR|STRADA|BD|BLD|BULEVARDUL|SOS|SOSEAUA|ALEEA|ALE|CALEA|INTR|INTRAREA|SPL|SPLAIUL|PTA|PIATA|"
               r"INT|PRELUNGIREA|DRUMUL|PLT|PIT|DR)\b\.?", " ", s)
    s = re.sub(r"\b(NR|BL|SC|ET|AP)\b.*$", "", s)
    return " ".join(re.findall(r"[A-Z]{2,}", s))


def checks_open(rec: Record) -> list:
    return [c for c in getattr(rec, "checks", []) if c["level"] != OK and not c.get("ack")]


def parse_cert(p: Page, rec: Record):
    t = flat(p.text)

    # --- Numele copilului
    m = re.search(r"T[aâ]n[aă]rul\s+(.+?),?\s+mama\b", t, re.I)
    if not m:
        m = re.search(r"Elevul\S*\s+(.+?),\s*(?:mama|tat)", t, re.I)
    name = fix_person(norm(m.group(1))) if m else ""
    rec.set("C", name, OK if name else ERROR, "" if name else "Numele nu a fost gasit")

    # --- Mama / tata
    m = re.search(r"\bmama\s+(.+?),?\s+tat[aă]l\b", t, re.I) or re.search(r"mama\s+(.+?),\s*n[aă]scut", t, re.I)
    mama = fix_person(norm(m.group(1))) if m else ""
    m = re.search(r"\btat[aă]l\s+(.+?),?\s+n[aă]scut", t, re.I)
    tata = fix_person(norm(m.group(1))) if m else ""
    if not mama and not re.search(r"\bmama\b", t, re.I):
        mama = "-"
    if not tata and not re.search(r"\btat[aă]l\b", t, re.I):
        tata = "-"
    rec.set("F", mama, OK if mama else VERIFY, "" if mama else "Numele mamei nu a fost gasit")
    rec.set("G", tata, OK if tata else VERIFY, "" if tata else "Numele tatalui nu a fost gasit")

    # --- Data nasterii
    m = re.search(r"data de\s+(\d{1,2})\s*[./:,]\s*(\d{1,2})\s*[./:,]\s*(\d{4})", t, re.I)
    dn = f"{int(m.group(1)):02d}.{int(m.group(2)):02d}.{m.group(3)}" if m else ""
    rec.set("E", dn, OK if dn else ERROR, "" if dn else "Data nasterii nu a fost gasita")

    # --- CNP
    m = re.search(r"CNP\s*:?\s*([\d\s]{13,17})", t)
    cnp = re.sub(r"\D", "", m.group(1))[:13] if m else ""
    rec.set("D", cnp, OK if cnp else ERROR, "" if cnp else "CNP nu a fost gasit")

    # --- Domiciliu
    m = re.search(r"domiciliat\S*\s+[iî]n\s+(.+?),?\s*posesor", t, re.I)
    if not m:
        m = re.search(r"domiciliat\S*\s+[iî]n\s+(.+?),\s*CNP", t, re.I)
    addr = norm_address(m.group(1)) if m else ""
    rec.set("I", addr, OK if addr else ERROR, "" if addr else "Adresa nu a fost gasita")
    sec = re.search(r"SECTOR(?:UL)?\s*(\d)", addr)
    rec.set("H", f"SECTOR {sec.group(1)}" if sec else "", OK if sec else VERIFY,
            "" if sec else "Sectorul de domiciliu nu apare in adresa")

    # --- Nivel
    m = re.search(r"Nivelul\s*:?\s*([A-Za-zăâîșşțţĂÂÎȘŞȚŢ]+)", t)
    nivel = norm(m.group(1)) if m else ""
    nivel = {"LICEAL": "LICEAL", "LICEU": "LICEAL", "PRIMAR": "PRIMAR", "GIMNAZIAL": "GIMNAZIAL",
             "PRESCOLAR": "PRESCOLAR", "PROFESIONAL": "PROFESIONAL", "POSTLICEAL": "POSTLICEAL"}.get(nivel, nivel)
    rec.set("N", nivel, OK if nivel else VERIFY, "" if nivel else "Nivelul nu a fost gasit")

    # --- Valabilitate
    t_la = re.sub(r"\b[I1|]a\b", "la", t)
    m = re.search(r"valabil\s+(p[aâ]n[aă]\s+la\s+.+?)\s+sau\s+p[aâ]n[aă]\s+la\s+o\s+nou[aă]", t_la, re.I)
    valab = norm(m.group(1)) if m else ""
    valab = re.sub(r"PANA LA DATA (FINALIZARE)", r"PANA LA \1", valab)
    valab = re.sub(r"PANA LA DATA DE\s*", "PANA LA DATA DE ", valab)

    # --- numarul raportului la care se refera certificatul
    m = re.search(r"raportului\s+sintetic\W*de\W*evaluare\W+(?:nr|ar|n)?\W{0,3}" + DOCNR_RX, t, re.I)
    rec.cert_raw = {"NR": norm_docnr(m.group(1), m.group(2)) if m else ""}

    # --- Bife
    boxes = cert_checkboxes(p)
    rec.cert_boxes = boxes

    # L: masa / special
    if boxes.get("masa", 0) > boxes.get("special", 0) and boxes.get("masa", 0) > 0.06:
        rec.set("L", "SCOALA DE MASA")
    elif boxes.get("special", 0) > 0.06 or re.search(r"\b[Xx]\s*\|?\s*pentru deficien", p.text):
        rec.set("L", "INVATAMANT SPECIAL")
    else:
        rec.set("L", "", ERROR, "Bifa la 'invatamant de masa / special' nu a fost recunoscuta - alege din lista")

    # O: forma de scolarizare - optiuni care se exclud: alegem bifa clar dominanta
    opts = [("zi", "ZI"), ("domiciliu", "SCOLARIZARE LA DOMICILIU"), ("spital", "SCOLARIZARE IN SPITAL"),
            ("saptamanal", "INTERNAT SAPTAMANAL"), ("semestrial", "INTERNAT SEMESTRIAL")]
    vals = sorted(((boxes.get(k, 0.0), v) for k, v in opts), reverse=True)
    (v1, o1), (v2, o2) = vals[0], vals[1]
    if v1 < 0.08:
        rec.set("O", "", ERROR, "Bifa la 'Regim / Scolarizare' nu a fost recunoscuta - alege din lista")
    elif v2 > 0.5 * v1 and v2 >= 0.08:
        rec.set("O", o1, VERIFY, f"Par bifate doua variante ({o1} / {o2}) - alege varianta corecta din lista")
    else:
        rec.set("O", o1)

    # ITIN: "cu profesor itinerant si de sprijin"
    if "itinerant" in boxes:
        itin = "DA" if boxes["itinerant"] > 0.06 else "NU"
        unsure = 0.03 < boxes["itinerant"] <= 0.10
        rec.set("ITIN", itin, VERIFY if unsure else OK,
                "Bifa nu e clara - alege DA / NU din lista" if unsure else "")
    else:
        itin = ""
        rec.set("ITIN", "", ERROR, "Casuta 'cu profesor itinerant' nu a fost gasita - alege DA / NU din lista")
    # VALAB + P: perioada
    v = re.sub(r"^PANA LA\s+", "", valab)
    rec.set("VALAB", v, OK if v else ERROR,
            "" if v else "Fraza 'Prezentul certificat este valabil...' nu a fost citita - alege din lista")
    if v:
        alte = alte_situatii(t)
        st, note = (VERIFY if itin == "" else OK), ""
        if alte:
            st, note = VERIFY, f"La 'Alte situatii' scrie ceva: {alte}"
        rec.set("P", build_p(itin, v), st, note)
    else:
        rec.set("P", "", ERROR, "Se completeaza automat dupa ce alegi 'Certificat valabil pana la'")

    # decupaj cu zona de casute, pentru alegerea manuala din lista
    try:
        y_top = min(w.y for w in find_words(p, r"reorientat|orientat")) - 15
        sc = [w for w in find_words(p, r"colarizare|^S.{1,3}rizare") if w.y > y_top]
        y_bot = (sc[0].y + sc[0].h + 25) if sc else y_top + 600
        rec.boxes_box = (60, max(0, y_top), min(p.image.width, 2400), min(p.image.height, y_bot))
        rec.boxes_crop = p.image.crop(rec.boxes_box)
    except ValueError:
        rec.boxes_crop = None

    # T: tulburari de invatare (taiat / bold)
    analyse_tulburari(p, rec)

    # Nr. si data certificatului (scrise de mana) -> decupaj pentru verificare
    rec.nr_crop = crop_nr_data(p)
    rec.nr_box = p.nr_box
    rec.set("B", "", ERROR, "Scris de mana: completeaza numarul si data din imagine")


def alte_situatii(t: str) -> str:
    m = re.search(r"Alte situa\S*\s*(.*?)\s*Pentru nivel liceal", t, re.I)
    if not m:
        return ""
    s = re.sub(r"[.\s…„,_|'\"-]+", " ", m.group(1)).strip()
    return s if len(s) > 3 else ""


def norm_address(a: str) -> str:
    a = re.sub(r"\s[„\"“”]\s*(?=[A-Za-z])", ", ", a)   # virgula citita gresit ca ghilimea
    a = re.sub(r"^.*?\bre[zs]\w*\s*:\s*", "", strip_diacritics(a), flags=re.I)
    s = norm(a)
    s = re.sub(r",?\s*(MUN\.?\s*)?BUCURE\S*\s*$", "", s)
    s = re.sub(r"^(MUN\.?\s*)?BUCURE\S*\s*,?\s*", "", s)
    s = re.sub(r"\bSTR\.?\s+(BD|BLD|BULEVARDUL|SOS|SOSEAUA|CALEA|ALEEA|INTR|INTRAREA|SPL|SPLAIUL|PIATA|PTA|PRELUNGIREA|DRUMUL)\b\.?",
               lambda m: m.group(1) + ("." if m.group(1) in ("BD", "BLD", "SOS", "INTR", "SPL", "PTA") else ""), s)
    s = re.sub(r"\bSECT(?:OR(?:UL)?)?\.?\s*[|Il](?=\W|$)", "SECTORUL 1", s)
    s = re.sub(r"\bSECT(?:OR(?:UL)?)?\.?\s*(\d)", r"SECTORUL \1", s)
    s = re.sub(r"\b(NR|BL|SC|ET|AP|STR|BD|SOS)\s*\.\s*", r"\1. ", s)
    s = re.sub(r"\b(NR|BL|SC|ET|AP)\s+(?=[A-Z0-9])", r"\1. ", s)
    s = re.sub(r"\s+,", ",", s)
    s = re.sub(r",\s*,", ",", s)
    s = re.sub(r"\bET\. [|Il]\b", "ET. 1", s)
    s = re.sub(r"\b(NR|BL|SC|ET|AP)\s*,\s*(?=\d)", r"\1. ", s)      # "NR, 6"
    s = re.sub(r"(\d)\s*-\s*(\d)", r"\1-\2", s)                      # "89- 91"
    s = fix_names(s)
    s = re.sub(r"\b(BL|SC|ET|AP|NR)\.\s*(?=,|$)", "", s)     # campuri goale ("BL.,")
    s = re.sub(r"\s*,\s*(,\s*)+", ", ", s)
    s = re.sub(r"\s+", " ", s).strip(" ,")
    return "BUCURESTI, " + s if s else ""


ADDR_OK = {
    "NR": r"\d+[A-Z]?(-\d+[A-Z]?)?",
    "AP": r"\d+[A-Z]?",
    "ET": r"\d+|P|PARTER|M|D|S",
}


def addr_parts(s: str) -> dict:
    out = {}
    for k in ("NR", "BL", "SC", "ET", "AP"):
        m = re.search(rf"\b{k}\.\s*([^,\s]+)", s or "")
        if m:
            out[k] = m.group(1).strip(".")
    return out


def reconcile_address(rec: Record, rap_addr: str):
    """Compara numerele din adresa de pe certificat cu cele de pe raport.
    Cifrele citite ca litere (ex. 'NR. ZI' in loc de 'NR. 21') sunt corectate din raport."""
    addr = rec.values.get("I", "")
    if not addr:
        return
    a, b = addr_parts(addr), addr_parts(rap_addr)
    notes = []
    for k, pat in ADDR_OK.items():
        if k not in a:
            continue
        good_a = re.fullmatch(pat, a[k]) is not None
        good_b = k in b and re.fullmatch(pat, b[k]) is not None
        if not good_a and good_b:
            addr = re.sub(rf"\b{k}\.\s*{re.escape(a[k])}(?=,|\s|$)", f"{k}. {b[k]}", addr, count=1)
            notes.append(f"{k}. citit '{a[k]}' pe certificat, corectat din raport: {b[k]}")
        elif not good_a:
            guess = a[k].translate(str.maketrans({"I": "1", "L": "1", "|": "1", "]": "1", "Z": "2",
                                                  "S": "5", "O": "0"}))
            # ultima litera poate fi sufix real (ex. 15A)
            if not re.fullmatch(pat, guess) and len(a[k]) > 1:
                guess = a[k][:-1].translate(str.maketrans({"I": "1", "L": "1", "|": "1", "]": "1", "Z": "2",
                                                           "S": "5", "O": "0"})) + a[k][-1]
            if re.fullmatch(pat, guess):
                addr = re.sub(rf"\b{k}\.\s*{re.escape(a[k])}(?=,|\s|$)", f"{k}. {guess}", addr, count=1)
                notes.append(f"{k}. citit '{a[k]}', corectat automat in {guess} - verifica in certificat")
            else:
                notes.append(f"{k}. '{a[k]}' pare citit gresit - verifica")
        elif good_b and a[k] != b[k]:
            notes.append(f"{k}. diferit pe raport: {b[k]}")
    if notes:
        sure = all("corectat din raport" in n for n in notes)     # ambele documente spun acelasi lucru
        rec.set("I", addr, OK if sure else VERIFY, "; ".join(notes))


def label_word(p: Page, pattern: str, y_min: float, y_max: float, label: str):
    """Gaseste eticheta unei casute; daca OCR a lipit bifa de cuvant (ex. 'X|zi'),
    intoarce un cuvant 'virtual' care incepe acolo unde incepe eticheta propriu-zisa."""
    for w in p.words:
        if not (y_min <= w.cy <= y_max):
            continue
        t = strip_diacritics(w.text)
        if re.search(pattern, t, re.I):
            m = re.search(pattern, t, re.I)
            if m.start() > 0:
                cw = w.w / max(1, len(t))
                nx = w.x + int(m.start() * cw)
                return Word(label, nx, w.y, w.r - nx, w.h, w.line)
            return w
    return None


def cert_checkboxes(p: Page) -> dict:
    out = {}

    def first(pattern, y_min=0, y_max=10 ** 9, line_pat=None):
        ws = find_words(p, pattern, y_min, y_max)
        return ws[0] if ws else None

    ys = [w.y for w in find_words(p, r"^Unitatea|nitatea")]
    y_unit = ys[0] if ys else 0
    y_niv = ([w.y for w in find_words(p, r"^Nivelul")] or [10 ** 9])[0]
    y_or = ([w.y for w in find_words(p, r"reorientat|orientat")] or [0])[0]
    if not y_unit:
        y_unit = y_or + 60
    # "invatamant de [masa]" si "invatamant special": recunoscute dupa cuvantul care urmeaza
    for w in p.words:
        if not (y_or < w.y < y_niv) or w.text.endswith(":"):
            continue
        if not re.search(r"nv.{0,3}m.{0,2}nt", strip_diacritics(w.text), re.I):
            continue
        nxt = sorted([x for x in p.words if abs(x.cy - w.cy) < 25 and x.x > w.x + 100 and x.x - w.r < 140
                      and re.search(r"[A-Za-z]", strip_diacritics(x.text))], key=lambda x: x.x)
        nt = strip_diacritics(nxt[0].text).lower() if nxt else ""
        below = [x for x in p.words if 25 < x.cy - w.cy < 90 and abs(x.x - w.x) < 60]
        if not nt and below and re.match(r"mas", strip_diacritics(below[0].text), re.I):
            nt = "de"
        if nt.startswith("de") and "masa" not in out:
            out["masa"] = checkbox_left_of(p, w)
        elif nt.startswith("spec") and "special" not in out:
            out["special"] = checkbox_left_of(p, w)
    w = first(r"^individual", y_unit - 25, y_unit + 60)
    if w:
        out["individual"] = checkbox_left_of(p, w)
    w = first(r"^cu$", y_unit + 40, y_niv)
    if w:
        out["itinerant"] = checkbox_left_of(p, w)
    reg = find_words(p, r"^Regim")
    if reg:
        r = reg[0]
        w = label_word(p, r"zi$", r.cy - 40, r.cy + 40, "zi")
        if w and w.x > r.r:
            out["zi"] = checkbox_left_of(p, w)
        else:
            # eticheta "zi" necitita: cautam prima casuta dupa "Regim:"
            out["zi"] = max(checkbox_left_of(p, Word("zi", r.r + dx, r.y, 30, r.h, r.line))
                            for dx in range(150, 361, 30))
        ws = sorted([x for x in p.words if abs(x.cy - r.cy) < 40 and re.search(r"internat", x.text, re.I)],
                    key=lambda x: x.x)
        if ws:
            out["saptamanal"] = checkbox_left_of(p, ws[0])
        if len(ws) > 1:
            out["semestrial"] = checkbox_left_of(p, ws[1])
    sc = find_words(p, r"colarizare|^S.{1,3}rizare")
    sc = [x for x in sc if not reg or x.y > reg[0].y]
    if sc:
        s = sc[0]
        w = label_word(p, r"(^|\W)la$", s.cy - 40, s.cy + 40, "la")
        if w and w.x > s.r:
            out["domiciliu"] = checkbox_left_of(p, w)
        ws = sorted([x for x in p.words if abs(x.cy - s.cy) < 40 and x.x > s.r and re.search(r"^\W*[iî]n$", x.text)],
                    key=lambda x: x.x)
        if ws:
            out["spital"] = checkbox_left_of(p, ws[0])
    return out


def analyse_tulburari(p: Page, rec: Record):
    """Randul 'c) tulburari de invatare/dificultati de invatare' de pe certificat.
    Regula: daca 'tulburari de invatare' NU e taiat si e BOLD -> OM 3124/2017."""
    a_words = find_words(p, r"deficien")
    if not a_words:
        rec.set("C3", "", ERROR, "Randul c) nu a fost gasit pe certificat - alege din lista ce e selectat")
        rec.set("T", "", ERROR, "Se completeaza automat dupa ce alegi punctul c)")
        return
    a = a_words[0]
    fara = [w for w in find_words(p, r"^f.r.$") if w.y > a.y]
    fara_top = min(w.y for w in fara) if fara else a.y + 170
    c_words = [w for w in p.words if re.fullmatch(r"[cC][)}]", w.text) and a.y < w.y < fara_top]
    if c_words:
        c = c_words[0]
        line = [w for w in p.words if w.line == c.line and w.x > c.x]
        y0 = min([c.y] + [w.y for w in line]) - 4
        y1 = min(max([c.y + c.h] + [w.y + w.h for w in line]) + 2, fara_top - 3)
        x_start = c.r + 8
        x_end = max([w.r for w in line] + [c.r + 600])
    else:
        cy = a.cy + 2 * ((fara_top + 20) - a.cy) / 3
        y0, y1 = int(cy - 28), int(cy + 26)
        x_start = a.x
        bb = text_line_bbox(p.gray, y0, y1, x_start, x_start + 1400)
        x_end = bb[1] if bb else x_start + 800
    # limitele reale ale textului pe verticala
    bb = text_line_bbox(p.gray, y0, y1, x_start, x_end)
    if not bb:
        rec.set("C3", "", ERROR, "Randul c) nu a putut fi analizat - alege din lista ce e selectat")
        rec.set("T", "", ERROR, "Se completeaza automat dupa ce alegi punctul c)")
        return
    _, _, ly0, ly1 = bb
    w = x_end - x_start
    # "tulburari de invatare" ~ primele 40% din rand, "dificultati de invatare" ~ ultimele 45%
    t0, t1 = x_start + 8, x_start + int(0.40 * w)
    d0, d1 = x_start + int(0.55 * w), x_end
    struck_t, frac_t = is_struck(p.gray, t0, t1, ly0, ly1 + 1)
    struck_d, frac_d = is_struck(p.gray, d0, d1, ly0, ly1 + 1)

    # referinta pentru text normal: "Este orientat/reorientat pentru:" (nu e niciodata bold)
    ref_w = [w for w in find_words(p, r"orientat|^Este$|pentru:") if w.y > fara_top]
    ref_vals = [stroke_width(p.gray, w.x, w.r, w.y, w.y + w.h) for w in ref_w[:3]]
    ref_vals = [v for v in ref_vals if v > 0]
    ref = float(np.median(ref_vals)) if ref_vals else 5.3
    ref = min(max(ref, 4.5), 6.0)
    reg_t = dark(p.gray[ly0:ly1 + 1, t0:t1])
    sw_t = stroke_width(p.gray, t0, t1, ly0, ly1 + 1, skip_rows=strike_rows(reg_t))
    reg_d = dark(p.gray[ly0:ly1 + 1, d0:d1])
    sw_d = stroke_width(p.gray, d0, d1, ly0, ly1 + 1, skip_rows=strike_rows(reg_d))
    ratio = sw_t / ref if ref else 1.0
    bold_t = ratio >= 1.18

    rec.c3_box = (max(0, x_start - 80), ly0 - 20, min(p.image.width, x_end + 30), ly1 + 20)
    rec.tulburari_crop = p.image.crop(rec.c3_box)
    rec.tulburari_info = dict(taiat=bool(struck_t), linie=round(frac_t, 2), bold=bool(bold_t), raport=round(ratio, 2),
                              grosime=round(sw_t, 2), grosime_normal=round(ref, 2),
                              dificultati_taiat=bool(struck_d), dificultati_grosime=round(sw_d, 2))
    if struck_t:
        c3 = C3_DIF if not struck_d else C3_NONE
        why = "'tulburari de invatare' este taiat" + ("" if not struck_d else ", la fel si 'dificultati'")
    elif bold_t:
        c3, why = C3_TULB, "'tulburari de invatare' nu e taiat si e bold"
    else:
        c3, why = C3_NONE, "'tulburari de invatare' nu e taiat, dar nici bold (nimic selectat)"
    rec.set("C3", c3, OK, why + " (citit automat)")
    rec.set("T", t_from_c3(c3), OK, f"Din punctul c): {c3}")
    if 0.45 < frac_t <= 0.62:
        rec.flag("C3", VERIFY, "linia de taiere nu e clara - verifica in imagine si alege din lista")
        rec.flag("T", VERIFY, "depinde de punctul c), care e nesigur")
    if not struck_t and 1.08 <= ratio < 1.18:
        rec.flag("C3", VERIFY, "nu e clar daca e bold - verifica in imagine si alege din lista")
        rec.flag("T", VERIFY, "depinde de punctul c), care e nesigur")


def crop_nr_data(p: Page) -> Image.Image:
    """Randul 'Nr. ____, Data ____' de sub titlu (numarul si data sunt scrise de mana)."""
    H, W = p.gray.shape
    title = find_words(p, r"^CERTIFICAT$")
    y_min = title[0].y + 40 if title else H * 0.12
    child = [w for w in find_words(p, r"T.n.rul|Elevul|^Copilul") if w.y > y_min]
    y_max = child[0].y - 5 if child else H * 0.3
    data = [w for w in p.words if w.text.startswith("Data") and y_min < w.y < y_max]
    nr = [w for w in find_words(p, r"^Nr\W*$") if y_min < w.y < y_max]
    if data:
        d = data[0]
        box = (max(0, d.x - 1100), d.y - 95, min(W, d.x + 640), d.y + d.h + 40)
    elif nr:
        w = nr[0]
        box = (max(0, w.x - 40), w.y - 90, min(W, w.x + 1650), w.y + w.h + 40)
    elif title and child:
        box = (int(W * 0.15), int(child[0].y - 130), int(W * 0.85), int(child[0].y - 5))
    else:
        box = (int(W * 0.2), int(H * 0.17), int(W * 0.85), int(H * 0.215))
    p.nr_box = box
    return p.image.crop(box)


# --------------------------------------------------------------------------- #
#  Parsing raport
# --------------------------------------------------------------------------- #
def roman_class(s: str) -> str:
    s = norm(s)
    if not s:
        return ""
    if "PREG" in s:
        return "CLASA PREGATITOARE"
    m = re.search(r"\b(MARE|MIJLOCIE|MICA)\b", s)
    if m:
        return f"GRUPA {m.group(1)}"
    if "ANTEPRESCOLAR" in s or "CRESA" in s:
        return "GRUPE ANTEPRESCOLARI"
    if "GRUP" in s or "PRESCOLAR" in s:
        return "GRUPE PRESCOLARI"
    s2 = re.sub(r"^(A\s+|A-)", "", s.strip())
    s2 = s2.replace("|", "I").replace("1", "I").replace("L", "I")
    m = re.match(r"^([IVX]{1,4})(?:-?A)?\b", s2)
    if not m:
        m2 = re.search(r"\b(\d{1,2})\b", s)
        if m2:
            n = int(m2.group(1))
            r = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII", "XIII"][n] if n <= 13 else ""
        else:
            return ""
    else:
        r = m.group(1)
    if r not in ("I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII", "XIII"):
        return ""
    return "CLASA I" if r == "I" else f"CLASA A {r} A"


def parse_raport(p: Page, rec: Record, r_vals: dict):
    t = flat(p.text)

    m = (re.search(r"copilului\s*:\s*(.+?)\s+CNP", t, re.I)
         or re.search(r"T[aâ]n[aă]rul\s+(.+?),?\s+mama\b", t, re.I))      # varianta cu textul certificatului
    r_vals["C"] = fix_person(norm(m.group(1))) if m else ""
    r_vals["C_full"] = r_vals["C"]
    ma = (re.search(r"Adresa de domiciliu\S*\s*:?\s*(.+?)\s+Grad de handicap", t, re.I)
          or re.search(r"domiciliat\S*\s+[iî]n\s+(.+?),?\s*posesor", t, re.I))
    r_vals["I"] = norm_address(ma.group(1)) if ma else ""
    m = re.search(r"CNP\W{0,3}([\d\s]{13,17})", t)
    r_vals["D"] = re.sub(r"\D", "", m.group(1))[:13] if m else ""
    # numarul raportului (sus, "Nr. 3598/07.10.2026", sau "inregistrata ... cu nr. ...")
    m = re.search(r"^.{0,400}?\bNr\W{0,3}" + DOCNR_RX, t, re.I) or re.search(r"cu\s+nr\W{0,3}" + DOCNR_RX, t, re.I)
    r_vals["NR"] = norm_docnr(m.group(1), m.group(2)) if m else ""
    # parintele / reprezentantul care a facut cererea
    m = re.search(r"(?:cererii|solicit\w+)\s+(?:a\s+)?(?:/?d-nei|/?d-lui|dnei|dlui|doamnei|domnului|d-na|dna|dl)?\.?\s*"
                  r"(?:/?d-lui\s+)?(.+?),?\s+[iî]n\s+calitate\s+de\s+(\w+(?:\s+legal)?)", t, re.I)
    r_vals["PARINTE"] = fix_person(norm(m.group(1))).strip(" /") if m else ""
    r_vals["CALITATE"] = norm(m.group(2)) if m else ""

    # Grad de handicap
    m = re.search(r"Grad de handicap\s*:?\s*(.*?)\s*Diagnostic", t, re.I)
    g = norm(m.group(1)) if m else None
    if g is None:
        rec.set("R", "", VERIFY, "Nu am gasit 'Grad de handicap'")
    else:
        g = g.strip(" -.")
        if not re.search(r"[A-Z]{3,}", g):
            g = ""
        if g in ("", "NU", "NU ESTE CAZUL", "FARA", "NU ARE", "NU DETINE"):
            rec.set("R", "NU")
        else:
            gg = g
            if "GRAV" in gg and "ASIST" in gg:
                gg = "GRAV CU ASISTENT PERSONAL"
            elif re.fullmatch(r"(GRAD\s+)?(GRAV|ACCENTUAT|MEDIU|USOR)", gg):
                gg = gg.replace("GRAD ", "")
            rec.set("R", gg, VERIFY if gg not in ("GRAV", "ACCENTUAT", "MEDIU", "USOR", "GRAV CU ASISTENT PERSONAL") else OK,
                    "" if gg in ("GRAV", "ACCENTUAT", "MEDIU", "USOR", "GRAV CU ASISTENT PERSONAL") else "Verifica gradul de handicap")

    # Diagnostic
    m = re.search(r"Diagnostic\s*:?\s*(.+?)\s*Prezentul raport", t, re.I)
    diag = ""
    if m:
        diag = fix_qi(norm(m.group(1))).rstrip(". ")
        diag = re.sub(r"^(DIAGNOSTIC\s+)?MEDICAL\s*:\s*", "", diag)
    rec.set("Q", diag, OK if diag else ERROR, "" if diag else "Diagnosticul nu a fost gasit")
    # verificare incrucisata cu "evaluarea medicala": doar valoarea QI/QD (cel mai des citita gresit)
    m2 = re.search(r"evalu[aă]rii medicale\s*:?\s*-?\s*(.+?)\s*Concluziile", t, re.I)
    if diag and m2:
        d2 = fix_qi(norm(m2.group(1)))
        qa = re.findall(r"\bQ[ID]\s*[-=:]?\s*(\d{2,3})", diag)
        qb = re.findall(r"\bQ[ID]\s*[-=:]?\s*(\d{2,3})", d2)
        if qa and qb and qa != qb:
            rec.flag("Q", VERIFY, f"QI diferit la 'evaluarea medicala': {', '.join(qb)} (aici: {', '.join(qa)})")
    if diag and re.search(r"\bQ[ID]\b(?!\s*[-=:]?\s*\d{2,3}\b)", diag):
        rec.flag("Q", VERIFY, "Valoarea QI nu a fost citita complet - verifica in raport")

    # CES: casuta din fata lui "prezinta CES" si cea din fata lui "nu prezinta CES"
    ces = None
    for w in find_words(p, r"prezint"):
        line = sorted([x for x in p.words if abs(x.cy - w.cy) < 30], key=lambda x: x.x)
        after = [x for x in line if x.x > w.x][:1]
        if not after or not re.match(r"^CES", strip_diacritics(after[0].text), re.I):
            continue
        before = [x for x in line if x.r <= w.x + 5]
        if before and re.fullmatch(r"nu", strip_diacritics(before[-1].text), re.I):
            continue
        v_yes = checkbox_left_of(p, w)
        nu = [x for x in line if x.x > w.x and re.fullmatch(r"\W*[xX]?\W*nu", strip_diacritics(x.text), re.I)]
        v_no = 0.0
        if nu:
            n0 = nu[0]
            t0 = strip_diacritics(n0.text)
            if re.match(r"\W*[xX]", t0):
                v_no = 1.0
            else:
                cw = n0.w / max(1, len(t0))
                k = len(t0) - 2
                v_no = checkbox_left_of(p, Word("nu", n0.x + int(k * cw), n0.y, n0.w, n0.h, n0.line))
                prev = [x for x in line if x.r <= n0.x + 5 and x.x > w.r]
                if prev and re.fullmatch(r"\W*[xX]\W*", prev[-1].text):
                    v_no = max(v_no, 1.0)
        prev = [x for x in line if x.r <= w.x + 5]
        if prev and re.fullmatch(r"\W*[xX]\W*", prev[-1].text):
            v_yes = max(v_yes, 1.0)
        ces = (v_yes, v_no)
        break
    if ces is None:
        rec.set("S", "CES", VERIFY, "Nu am gasit bifa 'prezinta CES' - verifica")
    elif ces[0] > 0.06 and ces[0] > ces[1]:
        rec.set("S", "CES")
    elif ces[1] > 0.06:
        rec.set("S", "FARA CES")
    else:
        rec.set("S", "CES", VERIFY, "Bifa CES neclara - verifica")

    # Unitatea de invatamant (jos pe pagina) + clasa
    school, cls, nivel = extract_school(p)
    rec.raport_nivel = nivel
    m = re.search(r"SECTOR(?:UL)?\s*(\d)", school)
    if m:
        sector = f"SECTOR {m.group(1)}"
        school = re.sub(r",?\s*SECTOR(?:UL)?\s*\d", "", school).strip(" ,")
        rec.set("K", sector)
        rec.set("J", f"{school}, {sector}", OK)
    else:
        rec.set("K", "", ERROR, "Sectorul scolii nu apare in PDF - completeaza")
        rec.set("J", school, ERROR if not school else VERIFY,
                "Unitatea nu a fost gasita" if not school else "Adauga ', SECTOR X' si verifica numele scolii")
    cl = roman_class(cls) if cls else ""
    rec.set("M", cl, OK if cl else VERIFY, "" if cl else "Clasa nu a fost gasita")
    # cifra romana citita cu litere straine (ex. "a L-a" in loc de "a IX-a")
    raw = norm(cls or "")
    tok = re.sub(r"^(A\s+|A-)", "", raw).split("-")[0].split(" ")[0] if raw else ""
    tok = tok.replace("L", "I") if re.fullmatch(r"V[IL]{1,3}|[IL]{2,3}", tok) else tok   # "Vl", "Il" = VI, II
    tok = re.sub(r"A$", "", tok) if re.fullmatch(r"[IVX]+A", tok) else tok                # "VA" = V a
    if cl.startswith("CLASA") and "PREG" not in raw and tok and not re.fullmatch(r"[IVX]+|\d{1,2}", tok):
        rec.flag("M", VERIFY, f"In raport s-a citit '{cls.strip()}' - cifra romana nesigura, verifica in imagine")


def visual_lines(words, tol=22):
    """Grupeaza cuvintele pe randuri dupa pozitia verticala (nu dupa ordinea OCR)."""
    lines = []
    for w in sorted(words, key=lambda w: w.cy):
        for ln in lines:
            if abs(ln["cy"] - w.cy) <= tol:
                ln["w"].append(w)
                ln["cy"] = sum(x.cy for x in ln["w"]) / len(ln["w"])
                break
        else:
            lines.append({"cy": w.cy, "w": [w]})
    return [sorted(ln["w"], key=lambda w: w.x) for ln in sorted(lines, key=lambda l: l["cy"])]


STOP_RX = re.compile(r"^\W*(clasa|grupa|clasa/grupa|nivel|nivelul|regim|.colarizare|men.inere)\b", re.I)


def extract_school(p: Page):
    """Textul din coloana din stanga, sub 'Unitatea de invatamant', pana la 'Clasa/Grupa/Nivel'."""
    H, W = p.gray.shape
    unit = [w for w in find_words(p, r"^U?.?nita[tf]ea|^Uhita|^Unit") if w.y > H * 0.45]
    if not unit:
        # eticheta "Unitatea" a fost citita gresit: pornim de sub "...speciale catre:"
        catre = [w for w in find_words(p, r"^c.tre:?$") if w.y > H * 0.45]
        if not catre:
            return "", "", ""
        c = catre[-1]
        u = Word("Unitatea", 0, c.y + 20, 1, c.h, ("virtual",))
    else:
        u = unit[-1]
    box_col = [w.x for w in p.words if abs(w.cy - u.cy) < 160 and w.x > u.r + 380
               and re.match(r"^\W*.?nv.{0,3}.{0,2}m", strip_diacritics(w.text), re.I)]
    right_limit = (min(box_col) - 110) if box_col else int(W * 0.36)
    col = [w for w in p.words if w.y > u.y - 10 and w.y < u.y + 700 and w.r < right_limit + 30
           and w.h >= 18 and re.search(r"[A-Za-z0-9]", strip_diacritics(w.text))
           and not re.fullmatch(r"[XxL|\[\]_]+\|?", w.text)]
    lines = visual_lines(col)
    school_parts, cls_txt, niv_txt = [], "", ""
    started = False
    y_end = u.y + 400
    for ln in lines:
        txt = " ".join(w.text for w in ln)
        plain = strip_diacritics(txt)
        if not started:
            if any(w is u for w in ln) or (u.line == ("virtual",) and ln[0].cy > u.y):
                started = True
                m = re.search(r"nv.{0,3}m.{0,2}nt\s*:?\s*(.*)$", plain, re.I)
                rest = txt[len(txt) - len(m.group(1)):] if m and m.group(1).strip() else ""
                if rest:
                    school_parts.append(rest)
            continue
        if STOP_RX.match(plain) or STOP_RX.match(plain.lstrip("* ")):
            y_end = min(y_end, ln[0].y - 5)
            m = re.match(r"^\W*(?:clasa/grupa|clasa|grupa)\s*:?\s*(.*)$", plain.lstrip("* "), re.I)
            if m and not cls_txt:
                cls_txt = m.group(1)
            m = re.match(r"^\W*nivel(?:ul)?\s*:?\s*(.*)$", plain, re.I)
            if m and not niv_txt:
                niv_txt = m.group(1)
            continue
        if not cls_txt and not niv_txt:
            school_parts.append(txt)
    # varianta "* Scoala ..., clasa a VI-a" pe un singur rand lung (depaseste coloana din stanga)
    inline = [w for w in p.words if re.fullmatch(r"clasa:?", strip_diacritics(w.text), re.I)
              and w.x > u.x + 300 and u.y < w.y < u.y + 500]
    if inline:
        c = inline[0]
        row = sorted([w for w in p.words if abs(w.cy - c.cy) < 22], key=lambda w: w.x)
        before = [w.text for w in row if w.x < c.x]
        after = [w.text for w in row if w.x > c.x]
        if before and re.search(r"SCOALA|LICEUL|COLEGIUL|GRADINITA|CENTRUL|SEMINARUL|PALATUL",
                                norm(" ".join(before))):
            school_parts = [" ".join(before)]
            cls_txt = " ".join(after)
    school = norm(" ".join(school_parts))
    school = re.sub(r"^.*?\b(?:U?NITATEA|UHITA\w*)\s+DE\s+\S+\s*:?", "", school)
    m = re.search(r"\b(SCOALA|LICEUL|COLEGIUL|GRADINITA|CENTRUL|PALATUL|SEMINARUL|CLUBUL|CRESA)\b", school)
    if m:
        school = school[m.start():]
    school = re.sub(r"^[^A-Z0-9\"]+", "", school)
    m = re.search(r",?\s*\bCLASA\s+(.+)$", school)   # "Scoala ..., clasa a VI-a" pe acelasi rand
    if m:
        cls_txt = cls_txt or m.group(1)
        school = school[:m.start()]
    school = re.sub(r"\bNR\s*[.:,]?\s*(?=\d)", "NR. ", school)
    school = re.sub(r"[,\s]+(\w{1,4}\s+)*B?\s?UCURE\w*$", "", school).strip(" ,")
    # litere razlete citite din chenare (ex. "COLEGIUL A TEHNIC" -> "COLEGIUL TEHNIC")
    school = re.sub(r"(?<=[A-Z]{3}) [A-Z](?= [A-Z]{3})", "", school)
    p.school_box = (max(0, u.x - 30), u.y - 30, min(W, right_limit + 120), min(H, y_end + 160))
    return school, cls_txt, niv_txt


# --------------------------------------------------------------------------- #
#  Proces complet
# --------------------------------------------------------------------------- #
def ocr_with_rotation(pdf: str, idx: int, img: Image.Image) -> Page:
    p = ocr_page(pdf, idx, img)
    if p.kind == "?":
        # pagina poate fi scanata invers
        p2 = ocr_page(pdf, idx, img.rotate(180, expand=True))
        if p2.kind != "?":
            p2.rotated = True
            p = p2
    p.release_image()
    return p


def pdf_has_text(pdf_path: str) -> bool:
    doc = pymupdf.open(pdf_path)
    try:
        return any(len(pg.get_text("words")) > 50 for pg in doc)
    finally:
        doc.close()


def needs_ocr(paths: list[str], use_text_layer: bool = True) -> bool:
    return any(not (use_text_layer and pdf_has_text(p)) for p in paths)


def process_pdfs(paths: list[str], progress=lambda msg, i, n: None, use_text_layer: bool = True) -> list[Record]:
    """Pasul 1: textul fiecarei pagini (stratul de text al PDF-ului, daca exista - ex. Adobe Acrobat -
    altfel OCR Tesseract). Pasul 2: perechi certificat + raport si extragerea campurilor.
    Imaginile paginilor sunt tinute in memorie doar cat timp e nevoie de ele."""
    from concurrent.futures import ThreadPoolExecutor, as_completed
    os.environ.setdefault("OMP_THREAD_LIMIT", "1")
    jobs = []
    for pdf in paths:
        doc = pymupdf.open(pdf)
        jobs += [(pdf, i) for i in range(len(doc))]
        doc.close()
    n = len(jobs)
    progress("Pornesc citirea...", 0, n)
    pages: list = [None] * n
    workers = max(1, min(4, (os.cpu_count() or 2)))
    done = 0
    pending = {}
    with ThreadPoolExecutor(max_workers=workers) as ex:
        for k, (pdf, i) in enumerate(jobs):
            if use_text_layer:
                words = text_layer_words(pdf, i)
                if len(words) > 50:
                    p = page_from_words(pdf, i, words, "text PDF")
                    if p.kind != "?":
                        pages[k] = p
                        done += 1
                        progress(f"Citit (text din PDF) {os.path.basename(pdf)} - pagina {i + 1}", done, n)
                        continue
            img = render_page(pdf, i)
            pending[ex.submit(ocr_with_rotation, pdf, i, img)] = k
            del img
            # limitam cate imagini asteapta in memorie
            while len(pending) >= workers * 2:
                f = next(as_completed(pending))
                pages[pending.pop(f)] = f.result()
                done += 1
                progress(f"Citit (OCR) {os.path.basename(pdf)}", done, n)
        for f in as_completed(list(pending)):
            pages[pending.pop(f)] = f.result()
            done += 1
            progress("Citit (OCR)", done, n)

    progress("Extrag campurile...", n, n)
    records = pair_pages(pages)
    unmatched = [p for p in pages if p.kind == "?"]
    for p in unmatched:
        r = Record(source=f"{os.path.basename(p.pdf)} pag. {p.index + 1}", pdf=p.pdf, pages=[p.index + 1])
        r.warnings.append("PAGINA NERECUNOSCUTA - nu pare nici certificat, nici raport. Verifica pagina.")
        for c, _ in COLUMNS[1:]:
            r.set(c, "", ERROR, "Pagina nu a fost recunoscuta (nici certificat, nici raport)")
        r.cert = p
        records.append(r)
    return records


def page_identity(p: Page) -> tuple[str, str]:
    t = flat(p.text)
    if p.kind == "cert":
        m = re.search(r"T[aâ]n[aă]rul\s+(.+?),?\s+mama\b", t, re.I) or re.search(r"T[aâ]n[aă]rul\s+(.+?),", t, re.I)
    else:
        m = (re.search(r"copilului\s*:\s*(.+?)\s+CNP", t, re.I)
             or re.search(r"T[aâ]n[aă]rul\s+(.+?),?\s+mama\b", t, re.I))
    name = re.sub(r"[^A-Z]", "", norm(m.group(1))) if m else ""
    c = re.search(r"CNP\W{0,3}([\d\s]{13,17})", t)
    cnp = re.sub(r"\D", "", c.group(1))[:13] if c else ""
    return name, cnp


def same_child(a: Page, b: Page) -> bool:
    na, ca = page_identity(a)
    nb, cb = page_identity(b)
    if ca and cb and len(ca) == len(cb) == 13 and sum(x != y for x, y in zip(ca, cb)) <= 2:
        return True
    if na and nb and difflib.SequenceMatcher(None, na, nb).ratio() >= 0.85:
        return True
    return False


def pair_pages(pages: list) -> list:
    """Fiecare certificat e legat de raportul aceluiasi copil (dupa CNP / nume).
    Paginile ramase fara pereche devin inregistrari cu avertisment."""
    certs = [p for p in pages if p.kind == "cert"]
    raps = [p for p in pages if p.kind == "raport"]
    used = set()
    records = []
    order = {id(p): k for k, p in enumerate(pages)}
    for c in certs:
        k = order[id(c)]
        # intai pagina urmatoare, apoi oricare alta
        cand = sorted((r for r in raps if id(r) not in used), key=lambda r: (abs(order[id(r)] - k - 1), order[id(r)]))
        match = next((r for r in cand if same_child(c, r)), None)
        if match is not None:
            used.add(id(match))
        rec = build_record(c, match)
        if match is None and k + 1 < len(pages) and pages[k + 1].kind == "raport":
            nm, cn = page_identity(pages[k + 1])
            other = next((x for x in pages if x is pages[k + 1]), None)
            t = flat(other.text) if other else ""
            m = re.search(r"copilului\s*:\s*(.+?)\s+CNP", t, re.I)
            rec.warnings.append(f"Pagina urmatoare (pag. {pages[k + 1].index + 1}) este raportul ALTUI copil: "
                                f"{norm(m.group(1)) if m else nm} (CNP {cn or '?'}) - nu corespunde cu certificatul.")
        records.append((k, rec))
    for r in raps:
        if id(r) not in used:
            records.append((order[id(r)], build_record(None, r)))
    records.sort(key=lambda x: x[0])
    return [r for _, r in records]


def build_record(cert: Page | None, rap: Page | None) -> Record:
    loaded = []
    for p in (cert, rap):
        if p is not None and p.image is None:
            p.load_image()
            loaded.append(p)
    try:
        return _build_record(cert, rap)
    finally:
        for p in loaded:
            p.release_image()


def _build_record(cert: Page | None, rap: Page | None) -> Record:
    rec = Record(cert=cert, raport=rap)
    src = []
    for p in (cert, rap):
        if p:
            src.append(f"{os.path.basename(p.pdf)} pag. {p.index + 1}")
    rec.source = " + ".join(src)
    for c, _ in COLUMNS[1:]:
        rec.set(c, "", OK)
    r_vals = {}
    if cert:
        parse_cert(cert, rec)
    else:
        rec.warnings.append("LIPSESTE CERTIFICATUL (pagina 1) - datele copilului, parintii, adresa si "
                            "perioada nu pot fi citite. Am preluat ce se poate din raport.")
        for c in "BCDEFGHIP":
            rec.set(c, "", ERROR, "Lipseste pagina de certificat")
        rec.set("T", "", ERROR, "Lipseste certificatul - alege punctul c) din lista")
        rec.set("C3", "", ERROR, "Lipseste certificatul - alege din lista ce e selectat la punctul c)")
        rec.set("ITIN", "", ERROR, "Lipseste certificatul - alege DA / NU")
        rec.set("VALAB", "", ERROR, "Lipseste certificatul - alege din lista")
    if rap:
        parse_raport(rap, rec, r_vals)
        if getattr(rap, "school_box", None):
            rec.school_crop = rap.image.crop(rap.school_box)
    else:
        rec.warnings.append("LIPSESTE RAPORTUL (pagina 2) - diagnosticul, gradul de handicap, unitatea "
                            "de invatamant si clasa trebuie completate manual.")
        for c in "JKMQRS":
            rec.set(c, "", ERROR, "Lipseste pagina de raport")
    if not cert and rap:
        if r_vals.get("C"):
            rec.set("C", r_vals.get("C_full", ""), VERIFY, "Preluat din raport (certificatul lipseste)")
        if r_vals.get("D"):
            rec.set("D", r_vals["D"], VERIFY, "Preluat din raport (certificatul lipseste)")
            bd = cnp_birthdate(r_vals["D"])
            if bd:
                rec.set("E", bd, VERIFY, "Calculat din CNP (certificatul lipseste)")
        if r_vals.get("I"):
            rec.set("I", r_vals["I"], VERIFY, "Preluat din raport (certificatul lipseste)")
            sec = re.search(r"SECTOR(?:UL)?\s*(\d)", r_vals["I"])
            if sec:
                rec.set("H", f"SECTOR {sec.group(1)}", VERIFY, "Preluat din raport")
    p0 = cert or rap
    rec.pdf = p0.pdf
    rec.pages = [p.index + 1 for p in (cert, rap) if p]
    rec.raport_nr = r_vals.get("NR", "")
    validate(rec, r_vals)
    import verificari as V
    for step in (lambda: V.double_check_cnp(rec, cert, rap), lambda: V.spell_diagnostic(rec),
                 lambda: V.apply_learned(rec), lambda: V.apply_logic(rec),
                 lambda: V.locate_sources(rec, cert, rap)):
        try:
            step()
        except Exception:
            pass
    return rec


def cnp_ok_for(cnp: str, date: str) -> bool:
    ok, _ = cnp_check(cnp)
    return ok and (not date or cnp_birthdate(cnp) == date)


def validate(rec: Record, r_vals: dict):
    v = rec.values
    cert_cnp = v.get("D", "")
    try:
        _validate(rec, r_vals)
    finally:
        rec.checks = cross_checks(rec, cert_cnp, r_vals) if (rec.cert is not None and rec.raport is not None) else []


ROMAN = {"I": 1, "II": 2, "III": 3, "IV": 4, "V": 5, "VI": 6, "VII": 7, "VIII": 8, "IX": 9, "X": 10,
         "XI": 11, "XII": 12, "XIII": 13}
LEVEL_GRADES = {"PRIMAR": range(0, 5), "GIMNAZIAL": range(5, 9), "LICEAL": range(9, 14), "PROFESIONAL": range(9, 14)}


def grade_of(m: str):
    if m == "CLASA PREGATITOARE":
        return 0
    if m == "CLASA I":
        return 1
    mm = re.match(r"CLASA A ([IVX]+) A$", m or "")
    return ROMAN.get(mm.group(1)) if mm else None


def plausibility(rec: Record):
    """Clasa trebuie sa se potriveasca cu nivelul si (aproximativ) cu varsta copilului."""
    v = rec.values
    g = grade_of(v.get("M", ""))
    niv = v.get("N", "")
    if g is not None and niv in LEVEL_GRADES and g not in LEVEL_GRADES[niv]:
        rec.flag("M", ERROR, f"Clasa nu se potriveste cu nivelul {niv} - verifica in raport")
    if g is not None and niv in ("PRESCOLAR", "ANTEPRESCOLAR"):
        rec.flag("M", ERROR, f"Nivel {niv}, dar clasa e {v['M']} - verifica in raport")
    if "GRUP" in v.get("M", "") and niv in LEVEL_GRADES:
        rec.flag("M", ERROR, f"Grupa de gradinita, dar nivelul e {niv} - verifica")
    bd = v.get("E", "")
    if g is not None and re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", bd):
        import datetime as _dt
        today = _dt.date.today()
        start_year = today.year if today.month >= 9 else today.year - 1     # anul scolar curent
        age = start_year - int(bd[-4:])                                     # varsta la 1 sept. (aprox.)
        if abs(age - (g + 6)) >= 3:
            rec.flag("M", VERIFY, f"Copilul are ~{age} ani; pentru {v['M']} varsta obisnuita e ~{g + 6} ani "
                                   f"(poate fi corect - ex. repetentie / scolarizare tarzie)")


def _validate(rec: Record, r_vals: dict):
    try:
        _validate_inner(rec, r_vals)
    finally:
        plausibility(rec)


def _validate_inner(rec: Record, r_vals: dict):
    v = rec.values
    if rec.cert is not None and r_vals.get("I"):
        reconcile_address(rec, r_vals["I"])
    elif rec.cert is not None:
        reconcile_address(rec, "")
    cnp, cnp_r = v.get("D", ""), r_vals.get("D", "")
    # daca certificatul si raportul au CNP-uri diferite, il alegem pe cel valid
    if cnp and cnp_r and cnp != cnp_r:
        a_ok, b_ok = cnp_ok_for(cnp, v.get("E")), cnp_ok_for(cnp_r, v.get("E"))
        if b_ok and not a_ok:
            rec.set("D", cnp_r, VERIFY, f"Pe certificat s-a citit {cnp} (invalid); am luat CNP-ul de pe raport")
            cnp = cnp_r
        elif a_ok and not b_ok:
            rec.set("D", cnp, VERIFY, f"Pe raport s-a citit {cnp_r} (invalid); am pastrat CNP-ul de pe certificat")
        else:
            rec.flag("D", ERROR, f"Pe raport CNP-ul este {cnp_r}")
    if cnp:
        ok, msg = cnp_check(cnp)
        if not ok:
            rec.flag("D", ERROR, msg)
        bd = cnp_birthdate(cnp)
        if ok and bd and not v.get("E"):
            rec.set("E", bd, VERIFY, "Data nasterii necitita pe certificat - calculata din CNP")
        elif bd and v.get("E") and bd != v["E"]:
            rec.flag("D", ERROR, f"CNP-ul indica data nasterii {bd}, dar in certificat scrie {v['E']}")
            rec.flag("E", ERROR, f"Nu corespunde cu CNP-ul (CNP -> {bd})")
    if r_vals.get("C") and v.get("C"):
        a = re.sub(r"[^A-Z]", "", v["C"])
        b = re.sub(r"[^A-Z]", "", r_vals["C"])
        if a != b:
            rec.flag("C", VERIFY, f"Pe raport numele apare: {r_vals['C']}")
    niv_r = norm(getattr(rec, "raport_nivel", "") or "")
    niv_r = "LICEAL" if niv_r.startswith("LICE") else niv_r
    niv_r = {"PREGATITOARE": "PRIMAR", "CLASA PREGATITOARE": "PRIMAR"}.get(niv_r, niv_r)
    if niv_r and v.get("N") and niv_r[:5] != v["N"][:5]:
        rec.flag("N", VERIFY, f"Pe raport nivelul este: {niv_r}")
    if not v.get("N") and niv_r:
        rec.set("N", niv_r, VERIFY, "Nivel luat de pe raport")
    rec.set("A", "", OK)


def record_has_errors(rec: Record) -> bool:
    return any(s == ERROR for s in rec.status.values())


if __name__ == "__main__":
    configure_tesseract()
    recs = process_pdfs(sys.argv[1:], lambda m, i, n: print(m, file=sys.stderr))
    for r in recs:
        print("=" * 80)
        print(r.source)
        for c, h in COLUMNS[1:]:
            st = r.status.get(c, OK)
            print(f"{c} {h[:28]:28} [{st:8}] {r.values.get(c, '')}" + (f"   <-- {r.notes[c]}" if c in r.notes else ""))
        print("tulburari:", getattr(r, "tulburari_info", None))
        print("bife:", getattr(r, "cert_boxes", None))
