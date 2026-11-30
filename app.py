"""
Certificate CES -> Excel
Citeste PDF-urile scanate (certificat + raport pentru fiecare copil), extrage campurile,
le arata pentru verificare, pastreaza lucrarea pe disc si exporta totul intr-un Excel nou.
"""
from __future__ import annotations

import datetime as dt
import os
import re
import threading
import tkinter as tk
import traceback
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image, ImageTk

import json

import extractor as E
import lucrare
import verificari as V
from excel_writer import append_excel, write_excel
from registru import Registry
from scoli import SchoolDB


def settings_file():
    return os.path.join(E.data_dir(), "setari.json")


def load_settings() -> dict:
    try:
        with open(settings_file(), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_settings(s: dict):
    try:
        with open(settings_file(), "w", encoding="utf-8") as f:
            json.dump(s, f, ensure_ascii=False, indent=1)
    except OSError:
        pass

APP_TITLE = "Certificate CES \u2192 Excel"

# ------------------------------------------------------------------ tema
ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")
_T = ctk.ThemeManager.theme
_T["CTkButton"]["fg_color"] = ["#2563eb", "#2563eb"]
_T["CTkButton"]["hover_color"] = ["#1d4ed8", "#1d4ed8"]
_T["CTkSegmentedButton"]["selected_color"] = ["#2563eb", "#2563eb"]
_T["CTkSegmentedButton"]["selected_hover_color"] = ["#1d4ed8", "#1d4ed8"]
_T["CTkSegmentedButton"]["unselected_color"] = ["#94a3b8", "#94a3b8"]
_T["CTkSegmentedButton"]["unselected_hover_color"] = ["#7c8aa0", "#7c8aa0"]
_T["CTkSegmentedButton"]["fg_color"] = ["#94a3b8", "#94a3b8"]
_T["CTkSegmentedButton"]["text_color"] = ["#ffffff", "#ffffff"]
_T["CTkSwitch"]["progress_color"] = ["#2563eb", "#2563eb"]
_T["CTkCheckBox"]["fg_color"] = ["#2563eb", "#2563eb"]
_T["CTkCheckBox"]["hover_color"] = ["#1d4ed8", "#1d4ed8"]
_T["CTkRadioButton"]["fg_color"] = ["#2563eb", "#2563eb"]
_T["CTkProgressBar"]["progress_color"] = ["#2563eb", "#2563eb"]
_T["CTkProgressBar"]["fg_color"] = ["#e5e7eb", "#e5e7eb"]
_T["CTkComboBox"]["button_color"] = ["#e9edf5", "#e9edf5"]
_T["CTkComboBox"]["button_hover_color"] = ["#dfe6ff", "#dfe6ff"]
_T["DropdownMenu"]["fg_color"] = ["#ffffff", "#ffffff"]
_T["DropdownMenu"]["hover_color"] = ["#e8efff", "#e8efff"]
_T["DropdownMenu"]["text_color"] = ["#111827", "#111827"]
_T["CTkScrollbar"]["button_color"] = ["#cbd2de", "#cbd2de"]
_T["CTkScrollbar"]["button_hover_color"] = ["#9aa4b5", "#9aa4b5"]

ACCENT = "#2563eb"
GREEN = "#16a34a"
BG = "#f4f6fb"
CARD = "#ffffff"
BORDER = "#e3e7ef"
TEXT = "#111827"
MUTED = "#6b7280"
STATUS_FG = {E.OK: "#16a34a", E.VERIFY: "#d97706", E.ERROR: "#dc2626"}
STATUS_BG = {E.OK: "#ffffff", E.VERIFY: "#fff7e6", E.ERROR: "#fdecec"}
STATUS_BORDER = {E.OK: "#d6dbe4", E.VERIFY: "#f5b453", E.ERROR: "#ef6b6b"}
FONT = "Segoe UI"

LONG_FIELDS = {"I", "P", "Q"}
LABELS = {
    "B": "Nr. și data certificatului", "C": "Nume / prenume copil", "D": "CNP copil",
    "E": "Data nașterii", "F": "Nume / prenume mamă", "G": "Nume / prenume tată",
    "H": "Sector domiciliu", "I": "Domiciliul copilului", "J": "Instituția de învățământ",
    "K": "Sector unitate de învățământ", "L": "Masă / special / spital", "M": "Clasa",
    "N": "Nivel", "O": "Forma de școlarizare", "P": "Perioada de școlarizare",
    "Q": "Diagnostic", "R": "Grad de handicap", "S": "Cu CES / fără CES", "T": "Observații",
    "C3": "Cerințe educaționale speciale – punctul c) (ce e selectat)",
    "ITIN": "Cu profesor itinerant și de sprijin (căsuță)",
    "VALAB": "Certificat valabil până la",
}
SHORT = {
    "B": "nr./data certificat", "C": "nume", "D": "CNP", "E": "data nașterii", "F": "mama", "G": "tata",
    "H": "sector domiciliu", "I": "adresa", "J": "școala", "K": "sectorul școlii", "L": "masă/special",
    "M": "clasa", "N": "nivel", "O": "forma școlarizare", "P": "perioada", "Q": "diagnostic",
    "R": "grad handicap", "S": "CES", "T": "observații", "C3": "punctul c) CES",
    "ITIN": "prof. itinerant", "VALAB": "valabilitate",
}
SECTIONS = [
    ("Certificat", ["B"]),
    ("Copil", ["C", "D", "E", "F", "G", "H", "I"]),
    ("Școala", ["J", "K", "M", "N"]),
    ("Căsuțe bifate pe certificat", ["L", "O", "ITIN", "C3"]),
    ("Perioada de școlarizare", ["VALAB", "P"]),
    ("Evaluare (raport)", ["Q", "R", "S", "T"]),
]
# campuri cu valori standard: se aleg din lista, nu se scriu de mana
LOCKED = {"L", "O", "ITIN", "C3", "S", "T"}
OTHER = "ALTA \u2013 scrie de mână\u2026"
SECTORS = ["SECTOR 1", "SECTOR 2", "SECTOR 3", "SECTOR 4", "SECTOR 5", "SECTOR 6", "ILFOV"]
CHOICES = {
    "K": SECTORS, "H": SECTORS,
    "L": ["SCOALA DE MASA", "INVATAMANT SPECIAL", "SPITAL", "PRIVAT"],
    "N": ["ANTEPRESCOLAR", "PRESCOLAR", "PRIMAR", "GIMNAZIAL", "LICEAL", "PROFESIONAL", "POSTLICEAL"],
    "O": ["ZI", "SCOLARIZARE LA DOMICILIU", "SCOLARIZARE IN SPITAL", "INTERNAT SAPTAMANAL", "INTERNAT SEMESTRIAL"],
    "R": ["NU", "USOR", "MEDIU", "ACCENTUAT", "GRAV", "GRAV CU ASISTENT PERSONAL"],
    "S": ["CES", "FARA CES"],
    "T": ["", E.OM_TEXT],
    "C3": E.C3_CHOICES,
    "ITIN": ["DA", "NU"],
    "VALAB": E.valab_choices(),
    "M": ["GRUPE ANTEPRESCOLARI", "GRUPE PRESCOLARI", "GRUPA MICA", "GRUPA MIJLOCIE", "GRUPA MARE",
          "CLASA PREGATITOARE", "CLASA I"] + [f"CLASA A {r} A" for r in
                                             ("II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII")],
}
B_RX = re.compile(r"^\s*(\d+)\s*/\s*(\d{2})\.(\d{2})\.(\d{4})\s*$")


def rec_status(r: E.Record) -> str:
    open_checks = E.checks_open(r)
    if r.warnings or any(s == E.ERROR for s in r.status.values()) or any(c["level"] == E.ERROR for c in open_checks):
        return E.ERROR
    if any(s == E.VERIFY for s in r.status.values()) or open_checks:
        return E.VERIFY
    return E.OK


CHECK_SHORT = {"nume": "nume", "cnp": "CNP", "nr": "nr. raport", "parinte": "părinte", "adresa": "adresă",
               "nivel": "nivel"}


def missing_text(r: E.Record) -> str:
    """Explicatie scurta pentru lista: ce lipseste / ce trebuie verificat."""
    err = [SHORT[c] for c in LABELS if r.status.get(c) == E.ERROR]
    ver = [SHORT[c] for c in LABELS if r.status.get(c) == E.VERIFY]
    mism = [CHECK_SHORT.get(c["key"], c["key"]) for c in E.checks_open(r)]
    if mism and not r.warnings:
        return "\u2260 certificat \u2260 raport: " + ", ".join(mism) + (f"  ·  completează: {', '.join(err[:2])}"
                                                                       if err else "")
    if r.warnings:
        return "\u26a0 pagină lipsă" + (f"  ·  completează: {', '.join(err[:3])}" if err else "")
    if err:
        return "completează: " + ", ".join(err[:4]) + ("…" if len(err) > 4 else "")
    if ver:
        return "verifică: " + ", ".join(ver[:4]) + ("…" if len(ver) > 4 else "")
    return "totul citit sigur"


def crop_image(x):
    if x is None:
        return None
    if isinstance(x, lucrare.LazyCrop):
        return x.load()
    return x


def font(size=13, weight="normal"):
    return ctk.CTkFont(family=FONT, size=size, weight=weight)


def center_on(win, parent, w, h):
    parent.update_idletasks()
    x = parent.winfo_rootx() + max(0, (parent.winfo_width() - w) // 2)
    y = parent.winfo_rooty() + max(0, (parent.winfo_height() - h) // 3)
    win.geometry(f"{w}x{h}+{x}+{y}")


def ghost_button(master, text, command, width=None, height=36):
    kw = {"width": width} if width else {}
    return ctk.CTkButton(master, text=text, command=command, font=font(13), height=height, corner_radius=8,
                         fg_color="transparent", border_width=1, border_color=BORDER, text_color=TEXT,
                         hover_color="#eef2ff", **kw)


# ======================================================================
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1500x920")
        self.minsize(1200, 720)
        self.configure(fg_color=BG)
        try:
            self.state("zoomed")
        except tk.TclError:
            pass
        self.db = SchoolDB()
        self.reg = Registry()
        self.settings = load_settings()
        self.focus_mode = tk.BooleanVar(value=self.settings.get("doar_de_verificat", False))
        self.locate_on_click = tk.BooleanVar(value=self.settings.get("arata_locul", True))
        self.busy = False
        self.highlight_src = None
        self.records: list[E.Record] = []
        self.idx = 0
        self.shown = None
        self.files: list[str] = []
        self.fields: dict = {}
        self.unlocked: set = set()       # campuri cu lista in care se scrie de mana ("ALTA")
        self.list_items: list = []
        self.only_problems = tk.BooleanVar(value=False)
        self.use_text_layer = tk.BooleanVar(value=True)
        self.zoom = 1.0
        self._page_cache = {}
        self._save_job = None
        self.build_header()
        self.body = ctk.CTkFrame(self, fg_color=BG)
        self.body.pack(fill="both", expand=True, padx=16, pady=(0, 16))
        self.build_start()
        self.bind_all("<Control-Down>", lambda e: self.go(1))
        self.bind_all("<Control-Up>", lambda e: self.go(-1))
        self.bind_all("<Control-Return>", lambda e: self.confirm())
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(3000, self.watch_folder_tick)

    # ------------------------------------------------------------ header
    def build_header(self):
        bar = ctk.CTkFrame(self, fg_color=CARD, corner_radius=0, height=64)
        bar.pack(fill="x")
        bar.pack_propagate(False)
        ctk.CTkLabel(bar, text="CES", font=font(15, "bold"), text_color="white", fg_color=ACCENT,
                     corner_radius=8, width=56, height=34).pack(side="left", padx=(18, 10), pady=15)
        ctk.CTkLabel(bar, text="Certificate de orientare \u2192 Excel", font=font(17, "bold"),
                     text_color=TEXT).pack(side="left")
        self.hdr_info = ctk.CTkLabel(bar, text="", font=font(12), text_color=MUTED)
        self.hdr_info.pack(side="left", padx=16)
        self.btn_export = ctk.CTkButton(bar, text="Exportă în Excel", font=font(13, "bold"), height=36,
                                        corner_radius=8, command=self.export, state="disabled")
        self.btn_export.pack(side="right", padx=(6, 18))
        self.btn_more = ghost_button(bar, "\u22ef  Mai mult", self.open_menu, width=110)
        self.btn_more.pack(side="right", padx=6)
        ghost_button(bar, "+ Adaugă PDF-uri", self.add_more).pack(side="right", padx=6)
        self.btn_checks = ghost_button(bar, "Certificat \u2194 raport", self.open_checks_dialog)
        self.btn_checks.pack(side="right", padx=6)
        ghost_button(bar, "Numere certificate", self.open_numbers).pack(side="right", padx=6)
        self.btn_watch = ctk.CTkButton(bar, text="", font=font(12, "bold"), height=32, corner_radius=8,
                                       fg_color="#fff7e6", text_color="#92400e", hover_color="#ffedc2",
                                       command=self.read_watched)
        self.saved_lbl = ctk.CTkLabel(bar, text="", font=font(12), text_color=MUTED)
        self.saved_lbl.pack(side="right", padx=10)
        ctk.CTkFrame(self, fg_color=BORDER, height=1, corner_radius=0).pack(fill="x")

    # ------------------------------------------------------------ meniu "Mai mult"
    def open_menu(self):
        m = tk.Menu(self, tearoff=0, font=(FONT, 11))
        m.add_command(label="Listă școli (București + Ilfov)…", command=lambda: SchoolsDialog(self))
        m.add_command(label="Importă Excel-uri completate anterior (pentru duplicate)…",
                      command=self.import_previous_excel)
        m.add_separator()
        folder = self.settings.get("folder_scaner")
        m.add_command(label=("Folder scaner: " + folder) if folder else "Alege folderul scanerului…",
                      command=self.pick_watch_folder)
        if folder:
            self._auto_var = tk.BooleanVar(value=self.settings.get("citire_automata", False))
            m.add_checkbutton(label="Citește automat PDF-urile noi din folderul scanerului",
                              variable=self._auto_var, command=self.toggle_auto_read)
            m.add_command(label="Nu mai urmări folderul scanerului", command=self.clear_watch_folder)
        m.add_separator()
        m.add_checkbutton(label="La clic pe un câmp, arată locul lui în PDF", variable=self.locate_on_click,
                          command=lambda: self.set_setting("arata_locul", self.locate_on_click.get()))
        m.add_separator()
        m.add_command(label="Șterge lucrarea în curs…", command=self.discard_session_menu)
        x = self.btn_more.winfo_rootx()
        y = self.btn_more.winfo_rooty() + self.btn_more.winfo_height() + 4
        try:
            m.tk_popup(x, y)
        finally:
            m.grab_release()

    def set_setting(self, key, value):
        self.settings[key] = value
        save_settings(self.settings)

    def discard_session_menu(self):
        if not lucrare.summary() and not self.records:
            messagebox.showinfo(APP_TITLE, "Nu există nicio lucrare în curs.")
            return
        info = lucrare.summary() or {}
        left = info.get("total", 0) - info.get("exported", 0)
        msg = "Ștergi definitiv lucrarea în curs (toți copiii și imaginile lor)?"
        if left:
            msg += f"\n\nAtenție: {left} copii NU au fost încă exportați în Excel."
        if messagebox.askyesno(APP_TITLE, msg, icon="warning"):
            lucrare.clear()
            self.records = []
            self.build_start()

    def import_previous_excel(self):
        ps = filedialog.askopenfilenames(title="Excel-uri completate anterior", filetypes=[("Excel", "*.xlsx")])
        if not ps:
            return
        n = 0
        for p in ps:
            try:
                n += self.reg.import_excel(p)
            except Exception as e:
                messagebox.showerror(APP_TITLE, f"Nu am putut citi {os.path.basename(p)}:\n{e}")
        messagebox.showinfo(APP_TITLE, f"Am reținut {n} copii din {len(ps)} fișiere.\n"
                                       "Copiii care apar din nou în PDF-uri vor fi semnalați.")
        if self.records:
            for r in self.records:
                self.flag_registry(r)
            if hasattr(self, "list_frame"):
                self.refresh_list()
                self.select(self.idx)

    def flag_registry(self, r):
        prev = self.reg.lookup(r.values.get("D", ""))
        if prev and not getattr(r, "exported", False):
            p = prev[-1]
            r.flag("C", E.VERIFY, f"Copilul a mai fost trecut în Excel: nr. {p.get('nr') or '?'}, "
                                  f"fișierul {p.get('fisier')} (exportat {p.get('data')}) - poate fi o reorientare")

    # ------------------------------------------------------------ folder scaner
    def pick_watch_folder(self):
        d = filedialog.askdirectory(title="Folderul în care salvează scanerul PDF-urile")
        if d:
            self.set_setting("folder_scaner", d)
            seen = self.settings.get("vazute", [])
            if messagebox.askyesno(APP_TITLE, "Consider ca deja citite PDF-urile care sunt acum în folder?\n\n"
                                              "DA = urmăresc doar PDF-urile noi de acum înainte"):
                seen = sorted(set(seen) | set(self._folder_pdfs(d)))
            self.set_setting("vazute", seen)
            self.watch_folder_tick(reschedule=False)

    def clear_watch_folder(self):
        self.set_setting("folder_scaner", "")
        self.btn_watch.pack_forget()

    def toggle_auto_read(self):
        self.set_setting("citire_automata", self._auto_var.get())

    @staticmethod
    def _folder_pdfs(d):
        try:
            return [os.path.join(d, x) for x in os.listdir(d) if x.lower().endswith(".pdf")]
        except OSError:
            return []

    def _new_watched(self):
        d = self.settings.get("folder_scaner")
        if not d:
            return []
        known = set(self.settings.get("vazute", [])) | {r.pdf for r in self.records}
        out = []
        for p in self._folder_pdfs(d):
            if p in known:
                continue
            try:
                if dt.datetime.now().timestamp() - os.path.getmtime(p) < 8:   # scanerul inca scrie fisierul
                    continue
            except OSError:
                continue
            out.append(p)
        return sorted(out)

    def watch_folder_tick(self, reschedule=True):
        try:
            new = self._new_watched()
            if new:
                self.btn_watch.configure(text=f"\U0001F4E5  {len(new)} PDF-uri noi de la scaner — citește-le")
                if not self.btn_watch.winfo_ismapped():
                    self.btn_watch.pack(side="right", padx=6, before=self.saved_lbl)
                if self.settings.get("citire_automata") and not self.busy:
                    self.read_watched()
            elif self.btn_watch.winfo_ismapped():
                self.btn_watch.pack_forget()
        except Exception:
            pass
        if reschedule:
            self.after(15000, self.watch_folder_tick)

    def read_watched(self):
        new = self._new_watched()
        if not new or self.busy:
            return
        self.set_setting("vazute", sorted(set(self.settings.get("vazute", [])) | set(new)))
        self.btn_watch.pack_forget()
        if hasattr(self, "list_frame"):
            self.run(new, append=True)
        else:
            self.set_files(new) if hasattr(self, "files_box") and self.files_box.winfo_exists() else None
            self.run(new, append=bool(self.records))

    # ------------------------------------------------------------ numere certificate
    def open_numbers(self):
        if not self.records:
            messagebox.showinfo(APP_TITLE, "Încarcă întâi PDF-urile.")
            return
        if self.shown is not None:
            self.store_current()
        NumbersDialog(self)

    def next_number_hint(self):
        """Primul numar propus: urmatorul dupa cel mai mare numar exportat deja (registru) sau din lucrare."""
        best = 0
        for lst in self.reg.data.values():
            for e in lst:
                m = re.match(r"\s*(\d+)", str(e.get("nr", "")))
                if m:
                    best = max(best, int(m.group(1)))
        for r in self.records:
            m = B_RX.match(r.values.get("B", "") or "")
            if m:
                best = max(best, int(m.group(1)))
        return best + 1 if best else None

    def apply_date_checks(self):
        res = V.date_checks(self.records)
        for r in self.records:
            note = r.notes.get("B", "")
            parts = [x for x in note.split(" | ") if x and not x.startswith("[data] ")]
            msgs = res.get(id(r), [])
            if r.status.get("B") in (E.OK, E.VERIFY) and B_RX.match(r.values.get("B", "") or ""):
                base_status = E.VERIFY if any("Propunere" in p for p in parts) else E.OK
                r.status["B"] = E.VERIFY if msgs else base_status
            r.notes["B"] = " | ".join(parts + ["[data] " + m for m in msgs])
            if not r.notes["B"]:
                r.notes.pop("B", None)

    # ------------------------------------------------------------ confirmare in bloc
    def confirm_all_green(self):
        if self.shown is not None:
            self.store_current()
        green = [r for r in self.records if not getattr(r, "confirmed", False) and rec_status(r) == E.OK]
        if not green:
            messagebox.showinfo(APP_TITLE, "Nu există copii neconfirmați fără nicio problemă (verzi).")
            return
        if not messagebox.askyesno(APP_TITLE, f"Confirmi {len(green)} copii la care toate câmpurile sunt citite "
                                              f"sigur și certificatul corespunde cu raportul?"):
            return
        for r in green:
            r.confirmed = True
        self.refresh_list()
        self.update_confirm_ui()
        self.schedule_save()

    def clear_body(self):
        for w in self.body.winfo_children():
            w.destroy()
        for c in range(3):
            self.body.grid_columnconfigure(c, weight=0, minsize=0)
        if hasattr(self, "list_frame"):
            del self.list_frame

    # ------------------------------------------------------------ ecran start
    def build_start(self):
        self.clear_body()
        self.shown = None
        self.btn_export.configure(state="disabled")
        wrap = ctk.CTkFrame(self.body, fg_color=BG)
        wrap.place(relx=0.5, rely=0.47, anchor="center")

        info = lucrare.summary()
        if info:
            res = ctk.CTkFrame(wrap, fg_color="#eef4ff", corner_radius=14, border_width=1, border_color="#c7d7fe")
            res.pack(fill="x", padx=10, pady=(0, 12))
            row = ctk.CTkFrame(res, fg_color="transparent")
            row.pack(fill="x", padx=24, pady=16)
            when = dt.datetime.fromtimestamp(info["modified"]).strftime("%d.%m.%Y, ora %H:%M")
            txt = (f"Ai o lucrare în curs: {info['total']} copii din {info['pdfs']} PDF-uri  ·  "
                   f"{info['confirmed']} confirmați"
                   + (f"  ·  {info['exported']} exportați" if info["exported"] else "")
                   + f"\nUltima modificare: {when}")
            ctk.CTkLabel(row, text=txt, font=font(13), text_color=TEXT, justify="left").pack(side="left")
            ctk.CTkButton(row, text="Continuă lucrarea", font=font(13, "bold"), height=38, corner_radius=8,
                          command=self.resume).pack(side="right")
            ghost_button(row, "Începe una nouă", self.discard_session).pack(side="right", padx=8)

        card = ctk.CTkFrame(wrap, fg_color=CARD, corner_radius=16, border_width=1, border_color=BORDER)
        card.pack(padx=10, pady=10)
        inner = ctk.CTkFrame(card, fg_color=CARD)
        inner.pack(padx=40, pady=30)
        ctk.CTkLabel(inner, text="Încarcă certificatele scanate", font=font(24, "bold"),
                     text_color=TEXT).pack(anchor="w")
        ctk.CTkLabel(inner, text="Un PDF poate conține unul sau mai mulți copii (certificat + raport pentru fiecare).\n"
                                 "Datele sunt citite local, pe acest calculator — nimic nu este trimis pe internet.",
                     font=font(13), text_color=MUTED, justify="left").pack(anchor="w", pady=(6, 18))
        row = ctk.CTkFrame(inner, fg_color=CARD)
        row.pack(anchor="w")
        ctk.CTkButton(row, text="Alege fișiere PDF", font=font(14, "bold"), height=44, width=200,
                      corner_radius=10, command=self.pick_files).pack(side="left")
        ghost_button(row, "Alege un folder", self.pick_folder, width=180, height=44).pack(side="left", padx=10)
        self.files_box = ctk.CTkScrollableFrame(inner, width=720, height=170, fg_color="#f8fafc",
                                                corner_radius=10, border_width=1, border_color=BORDER)
        self.files_box.pack(fill="x", pady=(18, 10))
        ctk.CTkLabel(self.files_box, text="Niciun fișier ales încă.", font=font(13), text_color=MUTED).pack(pady=60)
        ctk.CTkCheckBox(inner, text="Folosește textul deja recunoscut în PDF, dacă există "
                                    "(ex. PDF-uri trecute prin „Recunoaștere text” în Adobe Acrobat)",
                        variable=self.use_text_layer, font=font(12), checkbox_width=20,
                        checkbox_height=20).pack(anchor="w", pady=(4, 6))
        self.progress = ctk.CTkProgressBar(inner, height=10, corner_radius=5)
        self.progress.set(0)
        self.progress.pack(fill="x", pady=(10, 4))
        self.status = ctk.CTkLabel(inner, text="", font=font(12), text_color=MUTED)
        self.status.pack(anchor="w")
        self.run_btn = ctk.CTkButton(inner, text="Citește PDF-urile  \u2192", font=font(15, "bold"), height=46,
                                     corner_radius=10, command=self.run, state="disabled")
        self.run_btn.pack(anchor="e", pady=(14, 0))

    def set_files(self, files):
        self.files = sorted(set(files), key=lambda p: os.path.basename(p).lower())
        for w in self.files_box.winfo_children():
            w.destroy()
        for p in self.files:
            r = ctk.CTkFrame(self.files_box, fg_color="#ffffff", corner_radius=8)
            r.pack(fill="x", pady=3, padx=4)
            ctk.CTkLabel(r, text="PDF", font=font(11, "bold"), text_color="white", fg_color="#ef4444",
                         corner_radius=6, width=38, height=24).pack(side="left", padx=8, pady=6)
            ctk.CTkLabel(r, text=os.path.basename(p), font=font(13), text_color=TEXT).pack(side="left")
            ctk.CTkLabel(r, text=os.path.dirname(p), font=font(11), text_color=MUTED).pack(side="left", padx=10)
        self.status.configure(text=f"{len(self.files)} fișiere alese")
        self.run_btn.configure(state="normal" if self.files else "disabled")

    def pick_files(self):
        fs = filedialog.askopenfilenames(title="Alege PDF-urile", filetypes=[("PDF", "*.pdf")])
        if fs:
            self.set_files(list(fs))

    def pick_folder(self):
        d = filedialog.askdirectory(title="Alege folderul cu PDF-uri")
        if d:
            self.set_files([os.path.join(d, x) for x in os.listdir(d) if x.lower().endswith(".pdf")])

    # ------------------------------------------------------------ lucrare
    def resume(self):
        self.records = lucrare.load()
        if not self.records:
            messagebox.showwarning(APP_TITLE, "Lucrarea salvată nu a putut fi citită.")
            return
        self.idx = next((i for i, r in enumerate(self.records) if not getattr(r, "confirmed", False)), 0)
        self.build_review()

    def discard_session(self):
        info = lucrare.summary() or {}
        left = info.get("total", 0) - info.get("exported", 0)
        msg = "Ștergi lucrarea în curs și începi una nouă?"
        if left:
            msg += f"\n\nAtenție: {left} copii NU au fost încă exportați în Excel."
        if messagebox.askyesno(APP_TITLE, msg, icon="warning"):
            lucrare.clear()
            self.records = []
            self.build_start()

    def schedule_save(self):
        if self._save_job:
            self.after_cancel(self._save_job)
        self._save_job = self.after(700, self.save_session)

    def save_session(self):
        self._save_job = None
        try:
            lucrare.save(self.records)
            self.saved_lbl.configure(text=f"\u2713 Lucrare salvată automat {dt.datetime.now():%H:%M}")
        except OSError as e:
            self.saved_lbl.configure(text=f"\u26a0 Nu am putut salva lucrarea: {e}")

    def on_close(self):
        if self.records:
            if self.shown is not None:
                self.store_current()
            self.save_session()
        self.destroy()

    # ------------------------------------------------------------ procesare
    def ensure_tesseract(self) -> bool:
        try:
            E.configure_tesseract()
            return True
        except RuntimeError as e:
            messagebox.showerror(APP_TITLE, str(e) + "\n\nAlternativ: trece PDF-urile prin „Recunoaștere text” "
                                                     "în Adobe Acrobat și bifează folosirea textului din PDF.")
            return False

    def run(self, files=None, append=False):
        files = files or self.files
        if not files:
            return
        use_text = self.use_text_layer.get()
        try:
            need = E.needs_ocr(files, use_text)
        except Exception:
            need = True
        if need and not self.ensure_tesseract():
            return
        if not append and not self.records and lucrare.summary():
            info = lucrare.summary()
            ans = messagebox.askyesnocancel(
                APP_TITLE, f"Ai o lucrare în curs cu {info['total']} copii ({info['confirmed']} confirmați).\n\n"
                           "DA = adaug PDF-urile noi la lucrarea existentă\n"
                           "NU = încep o lucrare nouă (cea veche se șterge)\n"
                           "Anulează = nu fac nimic")
            if ans is None:
                return
            if ans:
                self.records = lucrare.load()
            else:
                lucrare.clear()
        if not append:
            self.run_btn.configure(state="disabled")
        dlg = ProgressDialog(self) if append else None

        def progress(msg, i, n):
            def upd():
                frac = i / max(n, 1)
                if dlg:
                    dlg.update_progress(msg, frac, i, n)
                else:
                    self.progress.set(frac)
                    self.status.configure(text=f"{msg}   ·   {i} din {n} pagini")
            self.after(0, upd)

        self.busy = True

        def work():
            try:
                recs = E.process_pdfs(files, progress, use_text_layer=use_text)
                self.after(0, lambda: self.done(recs, append, dlg))
            except Exception:
                err = traceback.format_exc()
                self.after(0, lambda: (setattr(self, "busy", False), dlg and dlg.destroy(),
                                       messagebox.showerror(APP_TITLE, "Eroare la citire:\n\n" + err),
                                       not append and self.run_btn.configure(state="normal")))

        threading.Thread(target=work, daemon=True).start()

    def done(self, recs, append, dlg):
        self.busy = False
        if dlg:
            dlg.destroy()
        if not recs:
            messagebox.showwarning(APP_TITLE, "Nu am găsit niciun certificat sau raport în PDF-uri.")
            if not append:
                self.run_btn.configure(state="normal")
            return
        for r in recs:
            lucrare.ensure_uid(r)
            r.confirmed = False
            self.apply_school_db(r)
            V.apply_logic(r)
            self.flag_registry(r)
            r.orig = {k: v for k, v in r.values.items()}
        # acelasi copil (acelasi CNP) deja in lucrare
        known = {r.values.get("D"): i for i, r in enumerate(self.records) if r.values.get("D")}
        for r in recs:
            cnp = r.values.get("D")
            if cnp and cnp in known:
                r.flag("C", E.VERIFY, f"Copilul (același CNP) există deja în lucrare, la nr. {known[cnp] + 1}")
        start = len(self.records)
        self.records.extend(recs)
        if append and hasattr(self, "list_frame"):
            self.refresh_list()
            self.select(start)
        else:
            self.idx = start
            self.build_review()
        self.save_session()
        missing = [r for r in recs if r.warnings]
        if missing:
            names = "\n".join(f" •  {r.values.get('C') or '(nume necitit)'} — {r.source}" for r in missing[:12])
            more = f"\n ... și încă {len(missing) - 12}" if len(missing) > 12 else ""
            messagebox.showwarning(APP_TITLE, f"Atenție: {len(missing)} copii au o pagină lipsă sau nerecunoscută:"
                                              f"\n\n{names}{more}\n\nSunt marcați cu roșu în listă.")

    def add_more(self):
        if not hasattr(self, "list_frame"):
            self.pick_files()
            return
        fs = filedialog.askopenfilenames(title="Adaugă PDF-uri", filetypes=[("PDF", "*.pdf")])
        if fs:
            self.run(list(fs), append=True)

    # ------------------------------------------------------------ scoli
    def apply_school_db(self, r: E.Record):
        j = r.values.get("J", "")
        r.school_candidates = []
        if not j or r.values.get("K"):
            return
        best, sure, matches = self.db.best(j)
        r.school_candidates = [m[1] for m in matches if m[0] >= 0.45]
        if best and (best.get("sector") or best.get("judet") == "ILFOV"):
            sec = best["sector"] or "ILFOV"
            name = best["denumire"]
            full = f"{name}, {sec}" if sec != "ILFOV" else name
            if sure:
                rivals = [m for m in matches[1:] if m[1].get("sector") != best.get("sector")
                          and m[0] >= matches[0][0] - 0.15]
                exact = matches[0][0] >= 0.97 and not rivals
                st = E.OK if exact else E.VERIFY
                r.set("J", full, st, f"Găsit în lista oficială de școli. În PDF scrie: {j}")
                r.set("K", sec, st, "Sectorul nu e scris în PDF; luat din lista oficială de școli")
                return
            r.set("J", j, E.ERROR, "Școala nu a fost identificată sigur - alege varianta corectă din lista derulantă")
            r.set("K", "", E.ERROR, f"Cea mai apropiată variantă: {name} ({sec})")
            return
        r.set("J", j, E.ERROR, "Școala nu e în lista oficială - completează sectorul (îl reține pentru data viitoare)")
        r.set("K", "ILFOV" if re.search(r"\bILFOV\b", j) else "", E.ERROR,
              "Sectorul școlii nu apare nici în PDF, nici în lista de școli")

    # ------------------------------------------------------------ ecran verificare
    def build_review(self):
        self.clear_body()
        self.shown = None
        self.btn_export.configure(state="normal")
        self.body.grid_columnconfigure(0, weight=0, minsize=330)
        self.body.grid_columnconfigure(1, weight=5)
        self.body.grid_columnconfigure(2, weight=4)
        self.body.grid_rowconfigure(0, weight=1)

        # ---- stanga: lista copiilor
        side = ctk.CTkFrame(self.body, fg_color=CARD, corner_radius=14, border_width=1, border_color=BORDER,
                            width=330)
        side.grid(row=0, column=0, sticky="nsew", pady=(14, 0))
        side.pack_propagate(False)
        ctk.CTkLabel(side, text="Copii", font=font(16, "bold"), text_color=TEXT).pack(anchor="w", padx=16,
                                                                                    pady=(14, 6))
        self.search = ctk.CTkEntry(side, placeholder_text="Caută nume sau CNP…", height=34, corner_radius=8,
                                   font=font(13))
        self.search.pack(fill="x", padx=14)
        self.search.bind("<KeyRelease>", lambda e: self.refresh_list())
        ctk.CTkSwitch(side, text="Ascunde copiii confirmați", variable=self.only_problems,
                      font=font(12), command=self.refresh_list).pack(anchor="w", padx=16, pady=(10, 6))
        self.progress_lbl = ctk.CTkLabel(side, text="", font=font(13, "bold"), text_color=TEXT)
        self.progress_lbl.pack(anchor="w", padx=16)
        self.confirm_bar = ctk.CTkProgressBar(side, height=8, corner_radius=4, progress_color=GREEN)
        self.confirm_bar.pack(fill="x", padx=16, pady=(4, 6))
        st = ctk.CTkFrame(side, fg_color=CARD)
        st.pack(anchor="w", padx=14)
        self.stat_err = ctk.CTkLabel(st, text="", font=font(12, "bold"), text_color=STATUS_FG[E.ERROR])
        self.stat_err.pack(side="left")
        self.stat_ver = ctk.CTkLabel(st, text="", font=font(12, "bold"), text_color=STATUS_FG[E.VERIFY])
        self.stat_ver.pack(side="left", padx=(12, 0))
        ctk.CTkLabel(side, text="Roșu = lipsește o informație care nu se poate citi\nautomat (ex. nr. "
                                "certificatului, scris de mână).\nGalben = citit, dar merită verificat.",
                     font=font(11), text_color=MUTED, justify="left").pack(anchor="w", padx=16, pady=(2, 4))
        self.btn_green = ctk.CTkButton(side, text="\u2713  Confirmă toți copiii verzi", height=32, corner_radius=8,
                                       font=font(12, "bold"), fg_color="#e8f7ee", text_color=GREEN,
                                       hover_color="#d3f0de", command=self.confirm_all_green)
        self.btn_green.pack(fill="x", padx=14, pady=(2, 6))
        self.list_frame = ctk.CTkScrollableFrame(side, fg_color=CARD)
        self.list_frame.pack(fill="both", expand=True, padx=6, pady=(0, 8))

        # ---- mijloc: documentul
        mid = ctk.CTkFrame(self.body, fg_color=CARD, corner_radius=14, border_width=1, border_color=BORDER)
        mid.grid(row=0, column=1, sticky="nsew", padx=14, pady=(14, 0))
        top = ctk.CTkFrame(mid, fg_color=CARD)
        top.pack(fill="x", padx=14, pady=(12, 6))
        self.view = tk.StringVar(value="Detalii")
        ctk.CTkSegmentedButton(top, values=["Detalii", "Certificat", "Raport"], variable=self.view,
                               command=lambda _: self.show_doc(), font=font(13)).pack(side="left")
        for txt, f in (("+", 1.25), ("\u2212", 0.8)):
            ctk.CTkButton(top, text=txt, width=34, height=30, corner_radius=8, fg_color="#eef2ff", text_color=TEXT,
                          hover_color="#dfe6ff", command=lambda f=f: self.set_zoom(f)).pack(side="right", padx=(6, 0))
        self.doc_src = ctk.CTkLabel(mid, text="", font=font(12), text_color=MUTED)
        self.doc_src.pack(anchor="w", padx=16)
        holder = ctk.CTkFrame(mid, fg_color="#eef1f6", corner_radius=10)
        holder.pack(fill="both", expand=True, padx=12, pady=(6, 12))
        self.canvas = tk.Canvas(holder, bg="#eef1f6", highlightthickness=0)
        vs = ctk.CTkScrollbar(holder, command=self.canvas.yview)
        hs = ctk.CTkScrollbar(holder, orientation="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        vs.pack(side="right", fill="y")
        hs.pack(side="bottom", fill="x")
        self.canvas.pack(fill="both", expand=True, padx=4, pady=4)
        self.canvas.bind("<Configure>", self._on_canvas_resize)
        self.canvas.bind("<MouseWheel>", lambda e: self.canvas.yview_scroll(int(-e.delta / 120), "units"))

        # ---- dreapta: formularul
        right = ctk.CTkFrame(self.body, fg_color=CARD, corner_radius=14, border_width=1, border_color=BORDER)
        right.grid(row=0, column=2, sticky="nsew", pady=(14, 0))
        head = ctk.CTkFrame(right, fg_color=CARD)
        head.pack(fill="x", padx=16, pady=(12, 4))
        self.f_title = ctk.CTkLabel(head, text="", font=font(18, "bold"), text_color=TEXT, anchor="w")
        self.f_title.pack(side="left", fill="x", expand=True)
        sw = ctk.CTkSwitch(right, text="Arată doar câmpurile de completat / verificat", variable=self.focus_mode,
                           font=font(12), command=self.toggle_focus_mode)
        sw.pack(anchor="w", padx=18, pady=(0, 2))
        for txt, d in (("\u2193", 1), ("\u2191", -1)):
            ctk.CTkButton(head, text=txt, width=36, height=32, corner_radius=8, fg_color="#eef2ff", text_color=TEXT,
                          hover_color="#dfe6ff", command=lambda d=d: self.go(d)).pack(side="right", padx=(6, 0))
        self.banner = ctk.CTkFrame(right, fg_color="#fdecec", corner_radius=10, border_width=1,
                                   border_color="#f5a3a3")
        self.banner_lbl = ctk.CTkLabel(self.banner, text="", font=font(13, "bold"), text_color="#991b1b",
                                       justify="left", wraplength=520, anchor="w")
        self.banner_lbl.pack(fill="x", padx=14, pady=10)
        foot = ctk.CTkFrame(right, fg_color="#f8fafc", corner_radius=0, height=66)
        foot.pack(side="bottom", fill="x", padx=2, pady=(0, 2))
        foot.pack_propagate(False)
        self.confirm_state = ctk.CTkLabel(foot, text="", font=font(12), text_color=MUTED, anchor="w",
                                          justify="left")
        self.confirm_state.pack(side="left", padx=16)
        self.btn_confirm = ctk.CTkButton(foot, text="", font=font(14, "bold"), height=42, width=220,
                                         corner_radius=10, command=self.confirm)
        self.btn_confirm.pack(side="right", padx=14, pady=12)
        self.form = ctk.CTkScrollableFrame(right, fg_color=CARD)
        self.form.pack(fill="both", expand=True, padx=6, pady=(4, 6))
        self.form.grid_columnconfigure(0, weight=1)
        self.build_form()
        self.refresh_list()
        self.select(self.idx)

    def _on_canvas_resize(self, e):
        if getattr(self, "_last_w", None) != e.width:
            self._last_w = e.width
            self.after_idle(self.show_doc)

    def build_form(self):
        self.fields = {}
        self.check_card = ctk.CTkFrame(self.form, fg_color="#f8fafc", corner_radius=10, border_width=1,
                                       border_color=BORDER)
        self.check_card.grid(row=0, column=0, sticky="ew", padx=8, pady=(4, 6))
        self.check_card.grid_columnconfigure(1, weight=1)
        self.field_boxes = {}
        self.section_lbls = []
        self.hidden_lbl = ctk.CTkLabel(self.form, text="", font=font(11), text_color=MUTED, anchor="w")
        self.hidden_lbl.grid(row=999, column=0, sticky="w", padx=12, pady=(8, 4))
        row = 1
        for title, cols in SECTIONS:
            lbl = ctk.CTkLabel(self.form, text=title.upper(), font=font(11, "bold"), text_color=MUTED)
            lbl.grid(row=row, column=0, sticky="w", padx=10, pady=(14 if row else 4, 2))
            self.section_lbls.append((lbl, cols))
            row += 1
            for col in cols:
                box = ctk.CTkFrame(self.form, fg_color=CARD)
                box.grid(row=row, column=0, sticky="ew", padx=8, pady=3)
                self.field_boxes[col] = box
                box.grid_columnconfigure(0, weight=1)
                ctk.CTkLabel(box, text=LABELS[col], font=font(12, "bold"), text_color="#374151",
                             anchor="w").grid(row=0, column=0, sticky="w", padx=2)
                ctk.CTkLabel(box, text=col, font=font(11), text_color="#9ca3af").grid(row=0, column=1, sticky="e")
                if col in LONG_FIELDS:
                    w = ctk.CTkTextbox(box, height=64, font=font(13), corner_radius=8, border_width=1, wrap="word")
                    w.bind("<FocusOut>", lambda e, c=col: self.on_edit(c))
                    w.bind("<FocusIn>", lambda e, c=col: self.show_source(c))
                elif col in CHOICES or col == "J":
                    vals = CHOICES.get(col, []) + ([OTHER] if col in LOCKED else [])
                    w = ctk.CTkComboBox(box, values=vals, font=font(13), height=34, corner_radius=8,
                                        border_width=1, dropdown_font=font(12),
                                        command=lambda v, c=col: self.on_choice(c, v))
                    if col in LOCKED:
                        # alegere din lista: un clic pe camp deschide lista; "ALTA" deblocheaza scrisul de mana
                        w._entry.bind("<Button-1>", lambda e, c=col, cb=w:
                                      None if c in self.unlocked else cb._open_dropdown_menu())
                        w._entry.bind("<Key>", lambda e, c=col: None if c in self.unlocked else "break")
                    w._entry.bind("<FocusOut>", lambda e, c=col: self.on_edit(c))
                    w._entry.bind("<Return>", lambda e, c=col: self.on_enter(c))
                    w._entry.bind("<FocusIn>", lambda e, c=col: self.show_source(c), add="+")
                else:
                    w = ctk.CTkEntry(box, font=font(13), height=34, corner_radius=8, border_width=1)
                    w.bind("<FocusOut>", lambda e, c=col: self.on_edit(c))
                    w.bind("<Return>", lambda e, c=col: self.on_enter(c))
                    w.bind("<FocusIn>", lambda e, c=col: self.show_source(c), add="+")
                w.grid(row=1, column=0, columnspan=2, sticky="ew")
                note = ctk.CTkLabel(box, text="", font=font(11), anchor="w", justify="left", wraplength=500)
                note.grid(row=2, column=0, columnspan=2, sticky="w", padx=2)
                self.fields[col] = (w, note)
                row += 1

    # ------------------------------------------------------------ lista
    def refresh_list(self):
        if not hasattr(self, "list_frame"):
            return
        for w in self.list_frame.winfo_children():
            w.destroy()
        self.list_items = []
        q = E.norm(self.search.get())
        cur_pdf = None
        for i, r in enumerate(self.records):
            if self.only_problems.get() and getattr(r, "confirmed", False) and i != self.idx:
                continue
            if q and q not in (r.values.get("C") or "") and q not in (r.values.get("D") or ""):
                continue
            if r.pdf != cur_pdf:
                cur_pdf = r.pdf
                n_in = sum(1 for x in self.records if x.pdf == r.pdf)
                ctk.CTkLabel(self.list_frame, text=f"{os.path.basename(r.pdf)}  ·  {n_in} copii",
                             font=font(11, "bold"), text_color=MUTED, anchor="w").pack(fill="x", padx=8,
                                                                                     pady=(10, 2))
            item = ctk.CTkFrame(self.list_frame, fg_color=CARD, corner_radius=8, cursor="hand2")
            item.pack(fill="x", padx=2, pady=1)
            dot = ctk.CTkLabel(item, text="", font=font(14, "bold"), width=22)
            dot.pack(side="left", padx=(8, 4))
            txt = ctk.CTkFrame(item, fg_color="transparent")
            txt.pack(side="left", fill="x", expand=True, pady=4)
            l1 = ctk.CTkLabel(txt, text="", font=font(12, "bold"), text_color=TEXT, anchor="w")
            l1.pack(fill="x")
            l2 = ctk.CTkLabel(txt, text="", font=font(11), anchor="w", justify="left", wraplength=250)
            l2.pack(fill="x")
            for w in (item, dot, txt, l1, l2):
                w.bind("<Button-1>", lambda e, k=i: self.select(k))
            self.list_items.append((i, item, dot, l1, l2))
            self._paint_item(i, dot, l1, l2)
        self.refresh_counts()
        self.highlight()

    def _paint_item(self, i, dot, l1, l2):
        r = self.records[i]
        st = rec_status(r)
        conf = getattr(r, "confirmed", False)
        if conf:
            dot.configure(text="\u2713", text_color=GREEN)
        else:
            dot.configure(text="\u25cf", text_color=STATUS_FG[st])
        l1.configure(text=f"{i + 1}. {r.values.get('C') or '(nume necitit)'}")
        pages = ("pag. " + "-".join(str(x) for x in r.pages)) if r.pages else ""
        sub = missing_text(r)
        if conf:
            sub = "confirmat" + (" și exportat" if getattr(r, "exported", False) else "")
        l2.configure(text=f"{pages}  ·  {sub}", text_color=MUTED if conf else STATUS_FG[st])

    def update_item(self, k):
        for i, item, dot, l1, l2 in self.list_items:
            if i == k:
                self._paint_item(i, dot, l1, l2)
        self.refresh_counts()

    def refresh_counts(self):
        n = len(self.records)
        conf = sum(1 for r in self.records if getattr(r, "confirmed", False))
        todo = [r for r in self.records if not getattr(r, "confirmed", False)]
        err = sum(1 for r in todo if rec_status(r) == E.ERROR)
        ver = sum(1 for r in todo if rec_status(r) == E.VERIFY)
        self.progress_lbl.configure(text=f"{conf} din {n} copii confirmați")
        self.confirm_bar.set(conf / n if n else 0)
        self.stat_err.configure(text=f"\u25cf {err} cu informații lipsă")
        self.stat_ver.configure(text=f"\u25cf {ver} de verificat")
        self.hdr_info.configure(text=f"{n} copii din {len({r.pdf for r in self.records})} PDF-uri")
        self.btn_export.configure(text=f"Exportă în Excel ({conf} confirmați)" if conf else "Exportă în Excel")
        if hasattr(self, "btn_green"):
            ng = sum(1 for r in todo if rec_status(r) == E.OK)
            self.btn_green.configure(text=f"\u2713  Confirmă toți copiii verzi ({ng})",
                                     state="normal" if ng else "disabled")

    def highlight(self):
        for i, item, *_ in self.list_items:
            item.configure(fg_color="#e8efff" if i == self.idx else CARD)

    # ------------------------------------------------------------ selectie
    def select(self, i):
        if not self.records:
            return
        if self.fields and self.shown is not None and self.shown < len(self.records):
            self.store_current()
            self.update_item(self.shown)
        self.idx = max(0, min(len(self.records) - 1, i))
        r = self.records[self.idx]
        self.f_title.configure(text=f"{self.idx + 1}. {r.values.get('C') or '(nume necitit)'}")
        if r.warnings:
            self.banner_lbl.configure(text="\u26a0  " + "\n\u26a0  ".join(r.warnings))
            self.banner.pack(fill="x", padx=16, pady=(4, 6), before=self.form._parent_frame)
        else:
            self.banner.pack_forget()
        self.unlocked = {c for c in LOCKED if r.values.get(c) and r.values.get(c) not in CHOICES[c]}
        for col in self.fields:
            self.put(col, r.values.get(col, ""))
            self.paint(col)
        cands = [f"{c['denumire']}, {c['sector']}" if c.get("sector") else c["denumire"]
                 for c in getattr(r, "school_candidates", [])]
        self.fields["J"][0].configure(values=cands or ["(nicio variantă în lista de școli)"])
        engines = {getattr(p, "engine", "") for p in (r.cert, r.raport) if p is not None}
        eng = " / ".join(sorted("text din PDF (Adobe)" if e == "text PDF" else "OCR Tesseract"
                                for e in engines if e))
        self.doc_src.configure(text=r.source + (f"   ·   citit cu: {eng}" if eng else ""))
        self.shown = self.idx
        self.highlight_src = None
        self.render_checks()
        self.apply_focus_mode()
        self.highlight()
        self.update_confirm_ui()
        self.show_doc()
        self.form._parent_canvas.yview_moveto(0)
        self.after(80, lambda: self.focus_next_problem(None, scroll=False))

    # ------------------------------------------------------------ certificat <-> raport
    def render_checks(self):
        card = self.check_card
        for w in card.winfo_children():
            w.destroy()
        r = self.records[self.idx]
        checks = getattr(r, "checks", []) or []
        opn = E.checks_open(r)
        if not checks:
            title = ("VERIFICARE CERTIFICAT \u2194 RAPORT: nu se poate face (lipsește o pagină)"
                     if (r.cert is None or r.raport is None) else "VERIFICARE CERTIFICAT \u2194 RAPORT")
            ctk.CTkLabel(card, text=title, font=font(11, "bold"), text_color="#dc2626" if r.warnings else MUTED
                         ).grid(row=0, column=0, columnspan=3, sticky="w", padx=12, pady=8)
            return
        if opn:
            head = (f"VERIFICARE CERTIFICAT \u2194 RAPORT  ·  {len(opn)} "
                    f"{'nepotrivire' if len(opn) == 1 else 'nepotriviri'} de verificat")
            col = STATUS_FG[E.ERROR] if any(c["level"] == E.ERROR for c in opn) else STATUS_FG[E.VERIFY]
        else:
            head = "VERIFICARE CERTIFICAT \u2194 RAPORT  ·  \u2713 datele corespund"
            col = GREEN
        ctk.CTkLabel(card, text=head, font=font(11, "bold"), text_color=col).grid(
            row=0, column=0, columnspan=3, sticky="w", padx=12, pady=(8, 4))
        row = 1
        for i, c in enumerate(checks):
            ok = c["level"] == E.OK
            ack = c.get("ack")
            icon, ic = ("\u2713", GREEN) if ok or ack else (("\u2715", STATUS_FG[E.ERROR]) if c["level"] == E.ERROR
                                                            else ("\u26a0", STATUS_FG[E.VERIFY]))
            ctk.CTkLabel(card, text=icon, font=font(14, "bold"), text_color=ic, width=22).grid(
                row=row, column=0, sticky="nw", padx=(10, 2), pady=2)
            if ok:
                ctk.CTkLabel(card, text=f"{c['label']}: corespunde", font=font(12), text_color=MUTED,
                             anchor="w").grid(row=row, column=1, sticky="w", pady=2)
                row += 1
                continue
            box = ctk.CTkFrame(card, fg_color="transparent")
            box.grid(row=row, column=1, sticky="ew", pady=3)
            ctk.CTkLabel(box, text=c["label"], font=font(12, "bold"), text_color=TEXT, anchor="w").pack(anchor="w")
            ctk.CTkLabel(box, text=f"Certificat:  {c['cert']}", font=font(12), text_color="#374151", anchor="w",
                         justify="left", wraplength=360).pack(anchor="w")
            ctk.CTkLabel(box, text=f"Raport:       {c['raport']}", font=font(12), text_color="#374151", anchor="w",
                         justify="left", wraplength=360).pack(anchor="w")
            if c.get("note"):
                ctk.CTkLabel(box, text=c["note"], font=font(11), text_color=ic, anchor="w", justify="left",
                             wraplength=360).pack(anchor="w")
            if ack:
                ctk.CTkButton(box, text="\u2713 Verificat de tine · Anulează", width=180, height=26, font=font(11),
                              fg_color="#e5e7eb", text_color=TEXT, hover_color="#d1d5db",
                              command=lambda k=i: self.ack_check(k, False)).pack(anchor="w", pady=(4, 2))
            else:
                ctk.CTkButton(box, text="\u2713 E corect (am verificat)", width=180, height=28, font=font(11, "bold"),
                              fg_color=GREEN, hover_color="#15803d",
                              command=lambda k=i: self.ack_check(k, True)).pack(anchor="w", pady=(4, 2))
            row += 1
        ctk.CTkLabel(card, text="Verifică în imagini (Certificat / Raport). „E corect” = am verificat; dacă e "
                                "nevoie, corectează câmpurile de mai jos.", font=font(10), text_color=MUTED,
                     wraplength=380, justify="left").grid(row=row, column=0, columnspan=3, sticky="w", padx=12,
                                                         pady=(2, 8))

    def ack_check(self, k, value):
        r = self.records[self.idx]
        r.checks[k]["ack"] = value
        self.render_checks()
        self.update_item(self.idx)
        self.schedule_save()

    def open_checks_dialog(self):
        if not self.records:
            messagebox.showinfo(APP_TITLE, "Încarcă întâi PDF-urile.")
            return
        if self.shown is not None:
            self.store_current()
        ChecksDialog(self)

    def update_confirm_ui(self):
        r = self.records[self.idx]
        if getattr(r, "confirmed", False):
            self.confirm_state.configure(text="\u2713 Confirmat" + (" și exportat" if getattr(r, "exported", False)
                                                                     else "  ·  intră la export"),
                                         text_color=GREEN)
            self.btn_confirm.configure(text="Anulează confirmarea", fg_color="#e5e7eb", text_color=TEXT,
                                       hover_color="#d1d5db")
        else:
            self.confirm_state.configure(text="Verifică datele și confirmă.\nTreci apoi automat la următorul.",
                                         text_color=MUTED)
            self.btn_confirm.configure(text="\u2713  Confirmă copilul", fg_color=GREEN,
                                       text_color="white", hover_color="#15803d")

    # ------------------------------------------------------------ mod "doar ce trebuie" + tastatura
    def problem_cols(self):
        r = self.records[self.idx]
        order = [c for _, cols in SECTIONS for c in cols]
        err = [c for c in order if r.status.get(c) == E.ERROR]
        ver = [c for c in order if r.status.get(c) == E.VERIFY]
        return err + ver

    def toggle_focus_mode(self):
        self.set_setting("doar_de_verificat", self.focus_mode.get())
        self.apply_focus_mode()

    def apply_focus_mode(self):
        if not self.fields:
            return
        r = self.records[self.idx]
        only = self.focus_mode.get()
        hidden = 0
        for col, box in self.field_boxes.items():
            show = (not only) or r.status.get(col, E.OK) != E.OK or col in self.unlocked
            if show:
                box.grid()
            else:
                box.grid_remove()
                hidden += 1
        for lbl, cols in self.section_lbls:
            if any(self.field_boxes[c].winfo_manager() for c in cols) or not only:
                lbl.grid()
            else:
                lbl.grid_remove()
        self.hidden_lbl.configure(text=(f"\u2713 {hidden} câmpuri citite sigur sunt ascunse "
                                        f"(dezactivează comutatorul de sus ca să le vezi)") if only and hidden else "")

    def _focus_widget(self, col):
        w = self.fields[col][0]
        target = w._entry if isinstance(w, ctk.CTkComboBox) else (w._textbox if isinstance(w, ctk.CTkTextbox) else w)
        try:
            target.focus_set()
        except Exception:
            pass

    def focus_next_problem(self, after_col, scroll=True):
        if not self.records or not self.fields:
            return
        probs = self.problem_cols()
        order = [c for _, cols in SECTIONS for c in cols]
        if after_col in order:
            k = order.index(after_col)
            probs = [c for c in probs if order.index(c) > k] or []
        if probs:
            self._focus_widget(probs[0])
        else:
            self.btn_confirm.focus_set()

    def on_enter(self, col):
        self.on_edit(col)
        self.focus_next_problem(col)
        return "break"

    # ------------------------------------------------------------ locul campului in PDF
    def show_source(self, col):
        if not self.locate_on_click.get() or not self.records:
            return
        r = self.records[self.idx]
        src = getattr(r, "sources", {}).get(col)
        if not src:
            return
        which, box = src
        in_details = col in ("B", "L", "O", "ITIN", "C3", "T", "J", "K", "M")
        if self.view.get() == "Detalii" and in_details:
            return
        target = "Certificat" if which == "cert" else "Raport"
        self.highlight_src = (target, tuple(box))
        if self.view.get() != target:
            self.view.set(target)
        self.show_doc(keep_scroll=True)

    def go(self, d):
        if not self.records or not hasattr(self, "list_frame"):
            return
        self.select(self.idx + d)

    def confirm(self):
        if not self.records or self.shown is None:
            return
        self.store_current()
        r = self.records[self.idx]
        if getattr(r, "confirmed", False):
            r.confirmed = False
            self.update_item(self.idx)
            self.update_confirm_ui()
            self.schedule_save()
            return
        errs = [LABELS[c] for c in self.fields if r.status.get(c) == E.ERROR]
        mism = [f"certificatul nu corespunde cu raportul la: {c['label']}" for c in E.checks_open(r)]
        if r.warnings or errs or mism:
            msg = ("Acest copil mai are probleme nerezolvate:\n\n"
                   + "\n".join([f" •  {w}" for w in r.warnings] + [f" •  {e}" for e in mism]
                                + [f" •  lipsește: {e}" for e in errs])
                   + "\n\nConfirmi oricum?")
            if not messagebox.askyesno(APP_TITLE, msg, icon="warning"):
                return
        if r.status.get("B") == E.VERIFY and B_RX.match(r.values.get("B", "")):
            r.status["B"] = E.OK
            r.notes.pop("B", None)
        r.confirmed = True
        self.update_item(self.idx)
        self.schedule_save()
        order = list(range(self.idx + 1, len(self.records))) + list(range(0, self.idx))
        nxt = next((k for k in order if not getattr(self.records[k], "confirmed", False)), None)
        if nxt is None:
            self.update_confirm_ui()
            if messagebox.askyesno(APP_TITLE, "Toți copiii sunt confirmați. Exporți acum în Excel?"):
                self.export()
        else:
            self.select(nxt)

    # ------------------------------------------------------------ document
    def set_zoom(self, f):
        self.zoom = min(4.0, max(0.4, self.zoom * f))
        self.show_doc()

    def page_image(self, p):
        key = (p.pdf, p.index, getattr(p, "rotated", False))
        img = self._page_cache.get(key)
        if img is None:
            if not os.path.isfile(p.pdf):
                return None
            img = E.render_page(p.pdf, p.index, dpi=150, rotated=getattr(p, "rotated", False))
            if len(self._page_cache) > 6:
                self._page_cache.pop(next(iter(self._page_cache)))
            self._page_cache[key] = img
        return img

    def show_doc(self, keep_scroll=False):
        if not self.records or not hasattr(self, "canvas"):
            return
        r = self.records[self.idx]
        cv = self.canvas
        cv.delete("all")
        self._imgs = []
        mode = self.view.get()
        if mode == "Detalii":
            width = max(400, cv.winfo_width() - 30)
            y = 10
            parts = [("Nr. și data certificatului (scris de mână) \u2192 câmpul B", r.nr_crop),
                     ("Certificat: căsuțele bifate \u2192 masă/special, regim/școlarizare, profesor itinerant",
                      getattr(r, "boxes_crop", None)),
                     ("Certificat, punctul c): „tulburări de învățare” tăiat? bold? \u2192 câmpul T",
                      r.tulburari_crop),
                     ("Raport: unitatea de învățământ și clasa \u2192 câmpurile J, K, M", r.school_crop)]
            any_img = False
            for title, src in parts:
                img = crop_image(src)
                if img is None:
                    continue
                any_img = True
                cv.create_text(14, y, text=title, anchor="nw", font=(FONT, 11, "bold"), fill="#374151")
                y += 24
                w = min(width, int(img.width * 0.75))
                h = int(img.height * w / img.width)
                ph = ImageTk.PhotoImage(img.resize((w, h), Image.LANCZOS))
                self._imgs.append(ph)
                cv.create_rectangle(13, y - 1, 14 + w, y + h, outline="#cbd5e1")
                cv.create_image(14, y, image=ph, anchor="nw")
                y += h + 22
            if not any_img:
                cv.create_text(20, 20, text="Nu există imagini pentru acest copil.", anchor="nw",
                               font=(FONT, 12), fill=MUTED)
            cv.configure(scrollregion=(0, 0, width + 30, y))
        else:
            page = r.cert if mode == "Certificat" else r.raport
            img = self.page_image(page) if page is not None else None
            if img is None:
                what = "Certificatul" if mode == "Certificat" else "Raportul"
                why = ("lipsește pentru acest copil." if page is None
                       else f"nu poate fi afișat: fișierul PDF a fost mutat sau șters.\n{page.pdf}")
                cv.create_text(20, 20, text=f"\u26a0  {what} {why}", anchor="nw", font=(FONT, 13, "bold"),
                               fill="#dc2626")
                cv.configure(scrollregion=(0, 0, 600, 100))
                return
            fit = max(300, cv.winfo_width() - 30) / img.width
            z = fit * self.zoom
            im = img.resize((int(img.width * z), int(img.height * z)), Image.LANCZOS)
            ph = ImageTk.PhotoImage(im)
            self._imgs.append(ph)
            cv.create_image(10, 10, image=ph, anchor="nw")
            cv.configure(scrollregion=(0, 0, im.width + 20, im.height + 20))
            hl = self.highlight_src
            if hl and hl[0] == mode:
                k = z / 2.0            # pagina e randata la 150 dpi, coordonatele sunt la 300 dpi
                x0, y0, x1, y1 = [v * k + 10 for v in hl[1]]
                cv.create_rectangle(x0 - 3, y0 - 3, x1 + 3, y1 + 3, outline="#f59e0b", width=3)
                cv.create_rectangle(x0 - 3, y0 - 3, x1 + 3, y1 + 3, outline="", fill="#fde68a", stipple="gray25")
                total = im.height + 20
                cv.yview_moveto(max(0.0, (y0 - 120) / total))
                return
        cv.yview_moveto(0)

    # ------------------------------------------------------------ campuri
    def get(self, col) -> str:
        w = self.fields[col][0]
        if isinstance(w, ctk.CTkTextbox):
            return w.get("1.0", "end").strip()
        return w.get().strip()

    def put(self, col, val):
        w = self.fields[col][0]
        val = val or ""
        if isinstance(w, ctk.CTkTextbox):
            w.delete("1.0", "end")
            w.insert("1.0", val)
        elif isinstance(w, ctk.CTkComboBox):
            w.set(val)
        else:
            w.delete(0, "end")
            w.insert(0, val)

    def paint(self, col):
        r = self.records[self.idx]
        st = r.status.get(col, E.OK)
        w, note = self.fields[col]
        w.configure(fg_color=STATUS_BG[st], border_color=STATUS_BORDER[st])
        txt = r.notes.get(col, "")
        if st == E.OK and col not in ("T", "C3") and txt not in ("Ales manual", "Scris de mână") \
                and not txt.startswith(("Găsit în lista oficială", "Completat automat din lista")):
            txt = ""
        note.configure(text=txt, text_color=STATUS_FG[st] if st != E.OK else MUTED)

    def store_current(self):
        if self.shown is None:
            return
        r = self.records[self.shown]
        changed = False
        for col in self.fields:
            v = self.get(col)
            if v == OTHER:
                continue
            if col in LOCKED and v:
                v = E.norm(v)
            if v != (r.values.get(col) or "") and not (col == "J" and v.startswith("(nicio")):
                r.values[col] = v
                self.revalidate(r, col)
                changed = True
        if changed:
            self.schedule_save()

    def on_choice(self, col, v):
        if col in LOCKED and v == OTHER:
            self.unlocked.add(col)
            w, note = self.fields[col]
            w.set("")
            w._entry.focus_set()
            w.configure(fg_color="#ffffff", border_color=ACCENT)
            note.configure(text="Scrie valoarea și apasă Enter (sau alege din nou din listă)", text_color=ACCENT)
            return
        if col in LOCKED:
            self.unlocked.discard(col)
        self.on_edit(col)

    def on_edit(self, col):
        if not self.records or self.shown != self.idx:
            return
        r = self.records[self.idx]
        v = self.get(col)
        if v == OTHER:
            return
        if col in LOCKED and v:
            v = E.norm(v)
            if v in CHOICES[col]:
                self.unlocked.discard(col)
        r._old = {col: r.values.get(col, "")}
        if col == "J" and v.startswith("(nicio"):
            self.put("J", r.values.get("J", ""))
            return
        if v == (r.values.get(col) or "") and r.status.get(col) != E.ERROR:
            return
        old_val = r.values.get(col, "")
        r.values[col] = v
        self.revalidate(r, col)
        if col in ("Q", "C", "F", "G", "I", "J") and old_val and v and old_val != v:
            try:
                V.vocab().learn_edit(old_val, v)
            except Exception:
                pass
        if col in ("J", "M", "N", "VALAB", "K"):
            V.apply_logic(r)
        if col == "B":
            self.apply_date_checks()
        if col == "J":
            cands = [f"{c['denumire']}, {c['sector']}" if c.get("sector") else c["denumire"]
                     for c in getattr(r, "school_candidates", [])]
            self.fields["J"][0].configure(values=cands or ["(nicio variantă în lista de școli)"])
        for c in ("B", "D", "E", "J", "K", "T", "P", "C3", "M", "VALAB", col):
            self.put(c, r.values.get(c, ""))
            self.paint(c)
        self.f_title.configure(text=f"{self.idx + 1}. {r.values.get('C') or '(nume necitit)'}")
        self.update_item(self.idx)
        if col == "B":
            for k in range(len(self.records)):
                self.update_item(k)
        if self.focus_mode.get():
            self.apply_focus_mode()
        self.schedule_save()

    def revalidate(self, r: E.Record, col: str):
        v = r.values.get(col, "")
        st, note = E.OK, ""
        if col == "B":
            m = B_RX.match(v)
            if not m:
                st, note = E.ERROR, "Formatul trebuie să fie: 3763 / 11.11.2026"
            else:
                r.values["B"] = f"{m.group(1)} / {m.group(2)}.{m.group(3)}.{m.group(4)}"
                r.status["B"] = E.OK
                r.notes.pop("B", None)
                self.suggest_next_numbers()
                return
        elif col == "D":
            ok, msg = E.cnp_check(v)
            bd = E.cnp_birthdate(v)
            if not ok:
                st, note = E.ERROR, msg
            elif bd and r.values.get("E") and bd != r.values["E"]:
                st, note = E.ERROR, f"CNP-ul indică data nașterii {bd}, dar câmpul E are {r.values['E']}"
            if ok and r.values.get("E") and bd == r.values["E"]:
                r.status["E"] = E.OK
                r.notes.pop("E", None)
        elif col == "E":
            bd = E.cnp_birthdate(r.values.get("D", ""))
            if not re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", v):
                st, note = E.ERROR, "Format: zz.ll.aaaa"
            elif bd and bd != v:
                st, note = E.ERROR, f"Nu corespunde cu CNP-ul (CNP \u2192 {bd})"
            if r.values.get("D"):
                ok, msg = E.cnp_check(r.values["D"])
                good = ok and (not bd or bd == v)
                r.status["D"] = E.OK if good else E.ERROR
                if good:
                    r.notes.pop("D", None)
                else:
                    r.notes["D"] = msg or f"CNP-ul indică data nașterii {bd}"
        elif col == "K":
            vv = E.norm(v)
            m = re.search(r"(\d)", vv)
            if "ILFOV" in vv:
                sec = "ILFOV"
            elif m:
                sec = f"SECTOR {m.group(1)}"
            else:
                r.status["K"], r.notes["K"] = E.ERROR, "Scrie sectorul, de ex. 4 sau SECTOR 4"
                return
            r.values["K"] = sec
            j = re.sub(r",?\s*SECTOR(?:UL)?\s*\d\s*$", "", E.norm(r.values.get("J", ""))).strip(" ,")
            if j:
                if sec != "ILFOV":
                    r.values["J"] = f"{j}, {sec}"
                    self.db.learn(j, sec)
                r.status["J"] = E.OK
                r.notes.pop("J", None)
        elif col == "J":
            vn = E.norm(v)
            base = re.sub(r",?\s*SECTOR(?:UL)?\s*\d\s*$", "", vn).strip(" ,")
            m = re.search(r"SECTOR(?:UL)?\s*(\d)\s*$", vn)
            cand = next((c for c in getattr(r, "school_candidates", []) if E.norm(c["denumire"]) == base), None)
            if m:
                r.values["K"] = f"SECTOR {m.group(1)}"
                r.status["K"] = E.OK
                r.notes.pop("K", None)
                self.db.learn(vn, r.values["K"])
            elif cand is not None and cand.get("judet") == "ILFOV":
                r.values["K"] = "ILFOV"
                r.status["K"] = E.OK
                r.notes.pop("K", None)
            elif not v:
                st, note = E.ERROR, "Completează unitatea de învățământ"
            else:
                # scoala scrisa / modificata de mana: o cautam in lista oficiala si completam sectorul.
                # Un sector pus automat pentru scoala de dinainte nu mai e valabil.
                if r.notes.get("K", "").startswith(("Completat automat", "Sectorul nu e scris în PDF", "Din lista")):
                    r.values["K"] = ""
                best, sure, matches = self.db.best(base)
                r.school_candidates = [mm[1] for mm in matches if mm[0] >= 0.45]
                located = best is not None and (best.get("sector") or best.get("judet") == "ILFOV")
                if located and (sure or matches[0][0] >= 0.85):
                    sec = best["sector"] or "ILFOV"
                    r.values["J"] = f"{best['denumire']}, {sec}" if sec != "ILFOV" else best["denumire"]
                    r.values["K"] = sec
                    r.status["K"] = E.OK
                    r.notes["K"] = "Completat automat din lista oficială de școli"
                    note = f"Găsit în lista oficială de școli ({sec})" + (f". Ai scris: {v}" if E.norm(v) != best["denumire"]
                                                                       else "")
                    if best.get("adresa"):
                        note += f"  ·  adresa: {best['adresa']}"
                elif r.school_candidates:
                    st, note = E.VERIFY, "Nu am găsit-o sigur în lista de școli - alege varianta corectă din lista derulantă"
                    if not r.values.get("K"):
                        r.status["K"], r.notes["K"] = E.ERROR, "Alege școala din lista derulantă sau scrie sectorul"
                else:
                    st, note = E.VERIFY, ("Școala nu e în lista oficială - scrie sectorul în câmpul K "
                                          "(îl rețin pentru data viitoare)")
                    if not r.values.get("K"):
                        r.status["K"], r.notes["K"] = E.ERROR, "Scrie sectorul, de ex. 4 sau SECTOR 4"
        elif col == "C3":
            if not v:
                st, note = E.ERROR, "Alege din listă ce e selectat la punctul c)"
            elif v not in E.C3_CHOICES:
                st, note = E.VERIFY, "Scris de mână"
                r.status["T"] = E.VERIFY
                r.notes["T"] = "Punctul c) e scris de mână - alege tu dacă se pune „OM 3124/2017”"
            else:
                r.values["T"] = E.t_from_c3(v)
                r.status["T"] = E.OK
                r.notes["T"] = f"Completat automat din punctul c): {v}"
                note = "Ales manual"
        elif col in ("ITIN", "VALAB"):
            if not v:
                st, note = E.ERROR, "Alege din listă"
            else:
                std = v in CHOICES[col] or (col == "VALAB")
                st, note = (E.OK, "Ales manual") if std else (E.VERIFY, "Scris de mână")
                p_old = r.values.get("P", "")
                head = p_old.split("PREZENTUL CERTIFICAT")[0] if "PREZENTUL CERTIFICAT" in p_old else ""
                old_itin = (getattr(r, "_old", {}) or {}).get("ITIN", "")
                for part in (E.ITIN_PREFIX.strip(" ,"), old_itin if old_itin not in ("DA", "NU") else ""):
                    if part:
                        head = head.replace(part, "")
                prefix = head.strip(" ,")
                itin = r.values.get("ITIN", "")
                valab = r.values.get("VALAB", "")
                if valab:
                    r.values["P"] = E.build_p(itin, valab, prefix)
                    r.status["P"] = E.OK if itin else E.VERIFY
                    r.notes["P"] = "Refăcut automat din câmpurile de mai sus"
        elif col in ("L", "O", "S"):
            if v not in CHOICES[col]:
                st, note = (E.ERROR, "Alege din listă") if not v else (E.VERIFY, "Scris de mână")
            else:
                note = "Ales manual"
        elif col == "T":
            if v and E.norm(v) != E.OM_TEXT:
                st, note = E.VERIFY, f"De obicei aici este fie gol, fie „{E.OM_TEXT}”"
            else:
                note = "Modificat manual"
        elif not v:
            st, note = E.VERIFY, "Câmp gol"
        r.status[col] = st
        if note:
            r.notes[col] = note
        else:
            r.notes.pop(col, None)

    def suggest_next_numbers(self):
        """Dupa ce s-a completat un numar, propune numerele urmatoare (consecutive) pentru copiii urmatori."""
        last = None
        for r in self.records:
            m = B_RX.match(r.values.get("B", "") or "")
            if m and r.status.get("B") == E.OK:
                last = (int(m.group(1)), f"{m.group(2)}.{m.group(3)}.{m.group(4)}")
            elif last and not r.values.get("B") and r.cert is not None:
                nr = last[0] + 1
                r.values["B"] = f"{nr} / {last[1]}"
                r.status["B"] = E.VERIFY
                r.notes["B"] = "Propunere (numărul următor, aceeași dată) - verifică în imagine"
                last = (nr, last[1])
            elif last and r.status.get("B") == E.VERIFY:
                m2 = B_RX.match(r.values.get("B", ""))
                last = (int(m2.group(1)), f"{m2.group(2)}.{m2.group(3)}.{m2.group(4)}") if m2 else last
        self.apply_date_checks()

    # ---------------------------------------------------------------- export
    def export(self):
        if not self.records:
            return
        if self.shown is not None:
            self.store_current()
        ExportDialog(self)

    def audit_row(self, r):
        orig = getattr(r, "orig", {}) or {}
        mods = []
        for c in [c for c, _ in E.COLUMNS[1:]] + ["C3", "ITIN", "VALAB"]:
            a, b = orig.get(c, ""), r.values.get(c, "")
            if (a or "") != (b or ""):
                mods.append(f"{c}: {a or '(gol)'} \u2192 {b or '(gol)'}")
        acked = [f"{c['label'].split(' (')[0]}: {c['cert']} \u2260 {c['raport']}"
                 for c in getattr(r, "checks", []) if c["level"] != E.OK and c.get("ack")]
        left = ([f"lipsește: {SHORT[c]}" for c in LABELS if r.status.get(c) == E.ERROR]
                + [f"\u2260 {c['label'].split(' (')[0]}" for c in E.checks_open(r)] + list(r.warnings))
        engines = {getattr(p, "engine", "") for p in (r.cert, r.raport) if p is not None}
        return {"nume": r.values.get("C", ""), "cnp": r.values.get("D", ""), "sursa": r.source,
                "citit_cu": ", ".join(sorted("text PDF (Adobe)" if e == "text PDF" else "OCR" for e in engines if e)),
                "modificari": "\n".join(mods), "nepotriviri": "\n".join(acked), "probleme": "\n".join(left),
                "confirmat": getattr(r, "confirmed", False)}

    def do_export(self, only_confirmed: bool, remove_after: bool, mode: str = "new") -> bool:
        rows = [r for r in self.records if getattr(r, "confirmed", False) or not only_confirmed]
        if not rows:
            messagebox.showwarning(APP_TITLE, "Niciun copil confirmat încă. Confirmă copiii verificați "
                                              "(butonul verde) sau alege „Toți copiii”.")
            return False
        problems = [f"{self.records.index(r) + 1}. {r.values.get('C') or r.source}: "
                    + ", ".join([SHORT[c] for c in LABELS if r.status.get(c) == E.ERROR]
                                + [f"≠ {CHECK_SHORT.get(c['key'], c['key'])}" for c in E.checks_open(r)])
                    for r in rows if any(r.status.get(c) == E.ERROR for c in LABELS) or E.checks_open(r)]
        if problems:
            msg = (f"{len(problems)} copii au încă informații lipsă sau nepotriviri certificat \u2194 raport "
                   f"(≠):\n\n" + "\n".join(problems[:12]))
            if len(problems) > 12:
                msg += f"\n... și încă {len(problems) - 12}."
            if not messagebox.askyesno(APP_TITLE, msg + "\n\nExporți oricum?", icon="warning"):
                return False
        audit = [self.audit_row(r) for r in rows]
        backup = None
        if mode == "append":
            path = filedialog.askopenfilename(title="Excel-ul la care adaug copiii", filetypes=[("Excel", "*.xlsx")],
                                              initialfile=os.path.basename(self.settings.get("excel_general", "")),
                                              initialdir=os.path.dirname(self.settings.get("excel_general", "")) or None)
        else:
            default = f"Certificate_{dt.date.today():%d.%m.%Y}.xlsx"
            path = filedialog.asksaveasfilename(title="Exportă în Excel", defaultextension=".xlsx",
                                                initialfile=default, filetypes=[("Excel", "*.xlsx")])
        if not path:
            return False
        try:
            if mode == "append":
                backup = append_excel([r.values for r in rows], path, audit)
                self.set_setting("excel_general", path)
            else:
                write_excel([r.values for r in rows], path, audit)
        except PermissionError:
            messagebox.showerror(APP_TITLE, "Nu pot scrie fișierul. Este deschis în Excel? "
                                            "Închide-l și încearcă din nou.")
            return False
        except Exception as e:
            messagebox.showerror(APP_TITLE, f"Exportul nu a reușit:\n{e}")
            return False
        self.db.save()
        for r in rows:
            r.exported = True
            self.reg.add(r.values.get("D", ""), r.values.get("C", ""), r.values.get("B", ""), path)
        self.reg.save()
        if remove_after:
            self.records = [r for r in self.records if r not in rows]
        self.save_session()
        if self.records:
            self.idx = min(self.idx, len(self.records) - 1)
            self.shown = None
            self.refresh_list()
            self.select(self.idx)
        else:
            self.build_start()
        extra = f"\n\nCopie de siguranță a fișierului dinainte:\n{backup}" if backup else ""
        if messagebox.askyesno(APP_TITLE, f"Am exportat {len(rows)} copii în:\n{path}{extra}\n\n"
                                          f"Lucrarea rămâne salvată (o ștergi tu din „Mai mult”, când nu mai ai nevoie)."
                                          f"\n\nDeschid fișierul?"):
            try:
                os.startfile(path)  # Windows
            except Exception:
                pass
        return True


# ======================================================================
class ExportDialog(ctk.CTkToplevel):
    def __init__(self, app: App):
        super().__init__(app)
        self.app = app
        self.title("Exportă în Excel")
        center_on(self, app, 560, 430)
        self.resizable(False, False)
        self.transient(app)
        n = len(app.records)
        conf = sum(1 for r in app.records if getattr(r, "confirmed", False))
        ctk.CTkLabel(self, text="Exportă în Excel", font=font(18, "bold")).pack(anchor="w", padx=24, pady=(20, 4))
        ctk.CTkLabel(self, text="Copiii aleși intră toți într-un singur fișier Excel nou.", font=font(12),
                     text_color=MUTED).pack(anchor="w", padx=24)
        self.which = tk.StringVar(value="conf" if conf else "all")
        ctk.CTkRadioButton(self, text=f"Doar copiii confirmați ({conf})", variable=self.which, value="conf",
                           font=font(13), state="normal" if conf else "disabled").pack(anchor="w", padx=28,
                                                                                      pady=(16, 6))
        ctk.CTkRadioButton(self, text=f"Toți copiii din lucrare ({n})", variable=self.which, value="all",
                           font=font(13)).pack(anchor="w", padx=28, pady=6)
        ctk.CTkLabel(self, text="Unde", font=font(13, "bold")).pack(anchor="w", padx=24, pady=(12, 0))
        self.dest = tk.StringVar(value=app.settings.get("export_mod", "new"))
        ctk.CTkRadioButton(self, text="Într-un fișier Excel nou", variable=self.dest, value="new",
                           font=font(13)).pack(anchor="w", padx=28, pady=(8, 4))
        gen = app.settings.get("excel_general", "")
        ctk.CTkRadioButton(self, text="Adaugă la finalul unui Excel existent" +
                                      (f" (ultimul: {os.path.basename(gen)})" if gen else "") +
                                      "  ·  se face întâi o copie de siguranță",
                           variable=self.dest, value="append", font=font(13)).pack(anchor="w", padx=28, pady=4)
        self.remove = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(self, text="După export, scoate copiii exportați din lucrare", variable=self.remove,
                        font=font(12), checkbox_width=20, checkbox_height=20).pack(anchor="w", padx=28, pady=(14, 4))
        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.pack(fill="x", side="bottom", padx=24, pady=18)
        ctk.CTkButton(bar, text="Exportă", font=font(13, "bold"), height=38, command=self.ok).pack(side="right")
        ghost_button(bar, "Renunță", self.destroy).pack(side="right", padx=8)

    def ok(self):
        only = self.which.get() == "conf"
        remove = self.remove.get()
        mode = self.dest.get()
        self.app.set_setting("export_mod", mode)
        self.withdraw()
        if self.app.do_export(only, remove, mode):
            self.destroy()
        else:
            self.deiconify()


class NumbersDialog(ctk.CTkToplevel):
    """Toate numerele / datele certificatelor (scrise de mana) intr-un singur ecran."""

    def __init__(self, app: App):
        super().__init__(app)
        self.app = app
        self.title("Numerele certificatelor")
        center_on(self, app, 1040, 780)
        self.transient(app)
        recs = [(i, r) for i, r in enumerate(app.records) if r.cert is not None]
        self.rows = []
        top = ctk.CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", padx=20, pady=(16, 4))
        ctk.CTkLabel(top, text="Numerele și datele certificatelor", font=font(18, "bold")).pack(anchor="w")
        ctk.CTkLabel(top, text="Sunt scrise de mână, deci aplicația le propune consecutiv. Uită-te pe imagini și "
                               "corectează doar unde nu se potrivește\n— la Enter, numerele de dedesubt se "
                               "renumerotează automat de la cel corectat.",
                     font=font(12), text_color=MUTED, justify="left").pack(anchor="w", pady=(2, 8))
        ctl = ctk.CTkFrame(top, fg_color="#f8fafc", corner_radius=10)
        ctl.pack(fill="x")
        dates = [B_RX.match(r.values.get("B", "") or "") for _, r in recs]
        dates = [f"{m.group(2)}.{m.group(3)}.{m.group(4)}" for m in dates if m]
        first = next((B_RX.match(r.values.get("B", "")) for _, r in recs if B_RX.match(r.values.get("B", "") or "")),
                     None)
        hint = int(first.group(1)) if first else app.next_number_hint()
        ctk.CTkLabel(ctl, text="Primul număr:", font=font(13)).pack(side="left", padx=(14, 6), pady=10)
        self.first = ctk.CTkEntry(ctl, width=90, font=font(13))
        self.first.pack(side="left")
        if hint:
            self.first.insert(0, str(hint))
        ctk.CTkLabel(ctl, text="Data:", font=font(13)).pack(side="left", padx=(18, 6))
        self.date = ctk.CTkEntry(ctl, width=120, font=font(13), placeholder_text="zz.ll.aaaa")
        self.date.pack(side="left")
        if dates:
            self.date.insert(0, max(set(dates), key=dates.count))
        ctk.CTkButton(ctl, text="Numerotează consecutiv", height=32, font=font(13, "bold"),
                      command=self.fill_all).pack(side="left", padx=14)
        self.first.bind("<Return>", lambda e: self.date.focus_set() if not self._date() else self.fill_all())
        self.date.bind("<Return>", lambda e: self.fill_all())
        if hint and not first:
            ctk.CTkLabel(ctl, text="(propus după ultimul număr exportat)", font=font(11),
                         text_color=MUTED).pack(side="left")
        box = ctk.CTkScrollableFrame(self, fg_color="#eef1f6", corner_radius=10)
        box.pack(fill="both", expand=True, padx=20, pady=8)
        self._imgs = []
        for i, r in recs:
            row = ctk.CTkFrame(box, fg_color=CARD, corner_radius=8)
            row.pack(fill="x", pady=3, padx=2)
            info = ctk.CTkFrame(row, fg_color="transparent", width=230)
            info.pack(side="left", padx=10, pady=6)
            ctk.CTkLabel(info, text=f"{i + 1}. {(r.values.get('C') or '')[:26]}", font=font(12, "bold"),
                         anchor="w", width=230).pack(anchor="w")
            ctk.CTkLabel(info, text=r.source.split(" + ")[0], font=font(10), text_color=MUTED,
                         anchor="w").pack(anchor="w")
            img = crop_image(r.nr_crop)
            if img is not None:
                w = 520
                h = max(1, int(img.height * w / img.width))
                ph = ImageTk.PhotoImage(img.resize((w, h), Image.LANCZOS))
                self._imgs.append(ph)
                tk.Label(row, image=ph, bd=0, bg="white").pack(side="left", padx=4, pady=4)
            ent = ctk.CTkEntry(row, width=170, font=font(14, "bold"), height=36)
            ent.pack(side="left", padx=12)
            ent.insert(0, r.values.get("B", "") or "")
            st = ctk.CTkLabel(row, text="", font=font(14, "bold"), width=24)
            st.pack(side="left")
            k = len(self.rows)
            ent.bind("<Return>", lambda e, k=k: self.cascade(k))
            ent.bind("<KeyRelease>", lambda e, k=k: self.mark(k))
            self.rows.append({"rec": r, "ent": ent, "st": st, "manual": False})
            self.mark(k, manual=False)
        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.pack(fill="x", padx=20, pady=(4, 16))
        ctk.CTkButton(bar, text="Salvează numerele", font=font(13, "bold"), height=38,
                      command=self.save).pack(side="right")
        ghost_button(bar, "Renunță", self.destroy).pack(side="right", padx=8)
        if not any(B_RX.match(x["ent"].get()) for x in self.rows) and hint and self.date.get():
            self.fill_all()
        elif not self.date.get():
            self.after(200, self.date.focus_set)

    def mark(self, k, manual=True):
        row = self.rows[k]
        if manual:
            row["manual"] = True
        ok = bool(B_RX.match(row["ent"].get()))
        row["st"].configure(text="\u2713" if ok else "\u2715", text_color=GREEN if ok else STATUS_FG[E.ERROR])

    def _date(self):
        d = self.date.get().strip()
        return d if re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", d) else None

    def fill_all(self):
        try:
            n = int(self.first.get().strip())
        except ValueError:
            messagebox.showwarning(APP_TITLE, "Scrie primul număr (ex. 3560).", parent=self)
            return
        d = self._date()
        if not d:
            messagebox.showwarning(APP_TITLE, "Scrie data în formatul zz.ll.aaaa.", parent=self)
            return
        for k, row in enumerate(self.rows):
            row["ent"].delete(0, "end")
            row["ent"].insert(0, f"{n + k} / {d}")
            row["manual"] = False
            self.mark(k, manual=False)

    def cascade(self, k):
        m = B_RX.match(self.rows[k]["ent"].get())
        if not m:
            return
        n, d = int(m.group(1)), f"{m.group(2)}.{m.group(3)}.{m.group(4)}"
        self.rows[k]["ent"].delete(0, "end")
        self.rows[k]["ent"].insert(0, f"{n} / {d}")
        for j in range(k + 1, len(self.rows)):
            if self.rows[j]["manual"]:
                break
            n += 1
            self.rows[j]["ent"].delete(0, "end")
            self.rows[j]["ent"].insert(0, f"{n} / {d}")
            self.mark(j, manual=False)
        if k + 1 < len(self.rows):
            self.rows[k + 1]["ent"].focus_set()

    def save(self):
        bad = 0
        for row in self.rows:
            v = row["ent"].get().strip()
            r = row["rec"]
            m = B_RX.match(v)
            if m:
                r.values["B"] = f"{m.group(1)} / {m.group(2)}.{m.group(3)}.{m.group(4)}"
                r.status["B"] = E.OK
                r.notes["B"] = "Verificat în ecranul „Numere certificate”"
            elif v:
                bad += 1
        self.app.apply_date_checks()
        nums = [int(B_RX.match(x["rec"].values.get("B", "")).group(1)) for x in self.rows
                if B_RX.match(x["rec"].values.get("B", "") or "")]
        dup = {n for n in nums if nums.count(n) > 1}
        for row in self.rows:
            m = B_RX.match(row["rec"].values.get("B", "") or "")
            if m and int(m.group(1)) in dup:
                row["rec"].flag("B", E.ERROR, "Același număr apare la mai mulți copii")
        self.app.refresh_list()
        if self.app.shown is not None:
            self.app.select(self.app.idx)
        self.app.schedule_save()
        if bad:
            messagebox.showwarning(APP_TITLE, f"{bad} valori nu au formatul „3560 / 04.11.2026” și nu au fost salvate.",
                                   parent=self)
        self.destroy()


class ChecksDialog(ctk.CTkToplevel):
    """Pasul de verificare: toti copiii la care certificatul nu corespunde cu raportul."""

    def __init__(self, app: App):
        super().__init__(app)
        self.app = app
        self.title("Verificare certificat \u2194 raport")
        center_on(self, app, 900, 620)
        self.transient(app)
        recs = app.records
        both = [r for r in recs if r.cert is not None and r.raport is not None]
        missing = [r for r in recs if r.cert is None or r.raport is None]
        bad = [(i, r) for i, r in enumerate(recs) if E.checks_open(r)]
        ctk.CTkLabel(self, text="Verificare certificat \u2194 raport", font=font(18, "bold")).pack(
            anchor="w", padx=20, pady=(18, 2))
        ctk.CTkLabel(self, text="Pentru fiecare copil se compară, între certificat și raport: numele, CNP-ul, "
                                "numărul raportului,\npărintele care a făcut cererea, adresa și nivelul.",
                     font=font(12), text_color=MUTED, justify="left").pack(anchor="w", padx=20)
        summ = ctk.CTkFrame(self, fg_color="transparent")
        summ.pack(anchor="w", padx=20, pady=10)
        ok_n = len(both) - len([1 for _, r in bad if r in both])
        for txt, colr in ((f"\u2713 {ok_n} corespund", GREEN),
                          (f"\u26a0 {len(bad)} cu nepotriviri de verificat", STATUS_FG[E.VERIFY]),
                          (f"\u2715 {len(missing)} fără una dintre pagini", STATUS_FG[E.ERROR])):
            ctk.CTkLabel(summ, text=txt, font=font(13, "bold"), text_color=colr).pack(side="left", padx=(0, 18))
        box = ctk.CTkScrollableFrame(self, fg_color="#f8fafc", corner_radius=10)
        box.pack(fill="both", expand=True, padx=20, pady=(0, 10))
        if not bad and not missing:
            ctk.CTkLabel(box, text="\u2713 Toate certificatele corespund cu rapoartele.", font=font(14, "bold"),
                         text_color=GREEN).pack(pady=40)
        for i, r in bad + [(recs.index(r), r) for r in missing]:
            row = ctk.CTkFrame(box, fg_color=CARD, corner_radius=8)
            row.pack(fill="x", pady=3, padx=2)
            opn = E.checks_open(r)
            sev = E.ERROR if (r in missing or any(c["level"] == E.ERROR for c in opn)) else E.VERIFY
            ctk.CTkLabel(row, text="\u2715" if sev == E.ERROR else "\u26a0", font=font(15, "bold"),
                         text_color=STATUS_FG[sev], width=26).pack(side="left", padx=(10, 4), pady=8)
            txt = ctk.CTkFrame(row, fg_color="transparent")
            txt.pack(side="left", fill="x", expand=True, pady=6)
            ctk.CTkLabel(txt, text=f"{i + 1}. {r.values.get('C') or '(nume necitit)'}   ·   {r.source}",
                         font=font(12, "bold"), anchor="w").pack(anchor="w")
            if r in missing:
                detail = "lipsește " + ("certificatul" if r.cert is None else "raportul") + " - nu se poate compara"
            else:
                detail = "   ".join(f"{c['label'].split(' (')[0]}: {c['cert'][:38]}  \u2260  {c['raport'][:38]}"
                                    for c in opn)
            ctk.CTkLabel(txt, text=detail, font=font(11), text_color="#374151", anchor="w", justify="left",
                         wraplength=640).pack(anchor="w")
            ctk.CTkButton(row, text="Deschide", width=90, height=30, font=font(12),
                          command=lambda k=i: self.goto(k)).pack(side="right", padx=10)
        ghost_button(self, "Închide", self.destroy).pack(anchor="e", padx=20, pady=(0, 16))

    def goto(self, k):
        self.app.select(k)
        self.destroy()


class ProgressDialog(ctk.CTkToplevel):
    def __init__(self, master):
        super().__init__(master)
        self.title("Citesc PDF-urile")
        center_on(self, master, 520, 150)
        self.resizable(False, False)
        self.transient(master)
        self.lbl = ctk.CTkLabel(self, text="Pornesc…", font=font(13))
        self.lbl.pack(anchor="w", padx=20, pady=(24, 8))
        self.bar = ctk.CTkProgressBar(self, height=10)
        self.bar.set(0)
        self.bar.pack(fill="x", padx=20)

    def update_progress(self, msg, frac, i, n):
        self.lbl.configure(text=f"{msg}   ·   {i} din {n} pagini")
        self.bar.set(frac)


class SchoolsDialog(ctk.CTkToplevel):
    def __init__(self, app: App):
        super().__init__(app)
        self.app = app
        self.title("Lista de școli")
        center_on(self, app, 980, 640)
        self.transient(app)
        top = ctk.CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", padx=18, pady=(16, 6))
        ctk.CTkLabel(top, text="Lista de școli (București + Ilfov)", font=font(18, "bold")).pack(side="left")
        ctk.CTkButton(top, text="Importă lista oficială (CSV / Excel)…", height=34, corner_radius=8,
                      command=self.do_import).pack(side="right")
        ctk.CTkLabel(self, text="Folosită când în PDF nu apare sectorul școlii. Conține rețeaua școlară oficială "
                                "2025-2026 (export SIIIR).\nLa un an școlar nou, importă exportul actualizat. "
                                "Școlile completate de tine în aplicație sunt reținute automat.",
                     font=font(12), text_color=MUTED, justify="left").pack(anchor="w", padx=18)
        self.q = ctk.CTkEntry(self, placeholder_text="Caută…", height=34)
        self.q.pack(fill="x", padx=18, pady=10)
        self.q.bind("<KeyRelease>", lambda e: self.fill())
        self.count = ctk.CTkLabel(self, text="", font=font(12), text_color=MUTED)
        self.count.pack(anchor="w", padx=18)
        self.box = ctk.CTkTextbox(self, font=("Consolas", 12), wrap="none")
        self.box.pack(fill="both", expand=True, padx=18, pady=(4, 18))
        self.fill()

    def fill(self):
        q = E.norm(self.q.get())
        rows = [r for r in self.app.db.rows if not q or q in r["denumire"] or q in r.get("adresa", "")
                or q in r.get("localitate", "")]
        self.count.configure(text=f"{len(self.app.db.rows)} școli în listă   ·   {len(rows)} afișate")
        self.box.configure(state="normal")
        self.box.delete("1.0", "end")
        for r in rows[:1500]:
            where = r["sector"] or (r.get("localitate") or r["judet"]).title()
            self.box.insert("end", f"{where:<16}  {r['denumire']}"
                                   f"{'   — ' + r['adresa'] if r.get('adresa') else ''}\n")
        self.box.configure(state="disabled")

    def do_import(self):
        p = filedialog.askopenfilename(parent=self, title="Fișierul cu rețeaua școlară",
                                       filetypes=[("CSV sau Excel", "*.csv *.xlsx"), ("Toate", "*.*")])
        if not p:
            return
        try:
            n = self.app.db.import_file(p)
        except Exception as e:
            messagebox.showerror(APP_TITLE, f"Nu am putut importa fișierul:\n{e}", parent=self)
            return
        messagebox.showinfo(APP_TITLE, f"Am adăugat {n} școli noi din București și Ilfov.", parent=self)
        for r in self.app.records:
            if r.status.get("K") == E.ERROR:
                self.app.apply_school_db(r)
        if self.app.records and hasattr(self.app, "list_frame"):
            self.app.refresh_list()
            self.app.select(self.app.idx)
        self.fill()


def selftest(out_path: str) -> int:
    """Verificare rapida a aplicatiei instalate (folosita la construirea installer-ului):
    gaseste Tesseract + limba romana, citeste un text, incarca lista de scoli si modelul Excel."""
    import pytesseract
    from PIL import ImageDraw, ImageFont
    res = {}
    try:
        res["tesseract"] = E.configure_tesseract()
        img = Image.new("RGB", (1800, 220), "white")
        d = ImageDraw.Draw(img)
        try:
            f = ImageFont.load_default(size=56)
        except TypeError:
            f = ImageFont.load_default()
        d.text((40, 70), "CERTIFICAT DE ORIENTARE ȘCOLARĂ", fill="black", font=f)
        txt = pytesseract.image_to_string(img, lang="ron")
        res["ocr"] = txt.strip()
        res["scoli"] = len(SchoolDB().rows)
        import excel_writer
        res["template"] = os.path.isfile(excel_writer.template_path())
        res["termeni"] = len(V.vocab().words)
        res["ok"] = ("CERTIFICAT" in txt.upper() and res["scoli"] > 900 and res["template"] and res["termeni"] > 100)
    except Exception as e:
        res["error"] = repr(e)
        res["ok"] = False
    with open(out_path, "w", encoding="utf-8") as fh:
        json.dump(res, fh, ensure_ascii=False, indent=1)
    return 0 if res.get("ok") else 1


if __name__ == "__main__":
    import sys
    if len(sys.argv) >= 3 and sys.argv[1] == "--selftest":
        sys.exit(selftest(sys.argv[2]))
    App().mainloop()
