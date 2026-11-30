"""Scrierea randurilor in Excel: fisier nou (cu capul de tabel al modelului) sau adaugare la un
Excel existent. Plus foaia "Verificari" (ce s-a citit automat, ce s-a modificat manual)."""
from __future__ import annotations

import copy
import datetime as dt
import os
import shutil
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from extractor import COLUMNS, norm

WIDTHS = {"A": 7, "B": 18, "C": 26, "D": 16, "E": 12, "F": 24, "G": 24, "H": 11, "I": 42, "J": 38, "K": 11,
          "L": 18, "M": 16, "N": 12, "O": 14, "P": 48, "Q": 52, "R": 18, "S": 10, "T": 16}
AUDIT_HEADER = ["NR. CRT.", "NUME / PRENUME COPIL", "CNP", "SURSA (PDF / PAGINI)", "CITIT CU",
                "CAMPURI MODIFICATE MANUAL (citit automat -> final)", "NEPOTRIVIRI CERTIFICAT - RAPORT VERIFICATE",
                "PROBLEME RAMASE LA EXPORT", "CONFIRMAT", "DATA EXPORT"]


def template_path() -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "template.xlsx")


def clean(v: str) -> str:
    """Fara diacritice, majuscule (regula pentru tot tabelul)."""
    return norm(v) if v else ""


def _cell_value(col, row, nr):
    if col == "A":
        return nr
    if col == "D":
        d = "".join(ch for ch in str(row.get("D", "")) if ch.isdigit())
        return int(d) if len(d) == 13 else (row.get("D") or None)
    return clean(row.get(col, "")) or None


def _new_book():
    tp = template_path()
    if os.path.isfile(tp):
        wb = openpyxl.load_workbook(tp)
        ws = wb.active
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row)
        return wb, ws
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    full = {"P": "PERIOADA DE SCOLARIZARE( AN SCOLAR/ CICLU PRIMAR/ CICLU GIMNAZIAL/ RAMURILE PANA LA FINALIZAREA SCOLII)"}
    for i, (c, h) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=i, value=full.get(c, h))
        cell.font = Font(name="Times New Roman", size=11, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 70.5
    return wb, ws


def _last_data_row(ws) -> int:
    last = 1
    for r in range(ws.max_row, 1, -1):
        if any(ws.cell(row=r, column=c).value not in (None, "") for c in (2, 3, 4)):
            last = r
            break
    return last


def _last_nr(ws, last_row) -> int:
    for r in range(last_row, 1, -1):
        v = ws.cell(row=r, column=1).value
        if isinstance(v, (int, float)):
            return int(v)
        if isinstance(v, str) and v.strip().isdigit():
            return int(v.strip())
    return max(0, last_row - 1)


def _write_rows(ws, rows, start_row, start_nr, style_row=None):
    wrap = Alignment(wrap_text=True, vertical="top")
    for k, row in enumerate(rows):
        r = start_row + k
        for j, (col, _) in enumerate(COLUMNS, start=1):
            cell = ws.cell(row=r, column=j, value=_cell_value(col, row, start_nr + k))
            if style_row:
                src = ws.cell(row=style_row, column=j)
                if src.has_style:
                    cell.font = copy.copy(src.font)
                    cell.border = copy.copy(src.border)
                    cell.fill = copy.copy(src.fill)
                    cell.alignment = copy.copy(src.alignment)
            else:
                cell.alignment = wrap
            if col == "D" and isinstance(cell.value, int):
                cell.number_format = "0"
            if col == "E":
                cell.number_format = "@"


def _format_sheet(ws, last_row):
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:T{max(last_row, 2)}"
    for col, w in WIDTHS.items():
        ws.column_dimensions[col].width = w


def _audit(wb, audit_rows, start_nr=1):
    if not audit_rows:
        return
    if "Verificari" in wb.sheetnames:
        ws = wb["Verificari"]
        start = ws.max_row + 1
    else:
        ws = wb.create_sheet("Verificari")
        for i, h in enumerate(AUDIT_HEADER, start=1):
            c = ws.cell(row=1, column=i, value=h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DDE7FF")
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for i, w in enumerate([7, 28, 16, 34, 16, 60, 60, 40, 11, 12], start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        start = 2
    today = dt.date.today().strftime("%d.%m.%Y")
    for k, a in enumerate(audit_rows):
        vals = [start_nr + k, a.get("nume", ""), a.get("cnp", ""), a.get("sursa", ""), a.get("citit_cu", ""),
                a.get("modificari", ""), a.get("nepotriviri", ""), a.get("probleme", ""),
                "DA" if a.get("confirmat") else "NU", today]
        for i, v in enumerate(vals, start=1):
            c = ws.cell(row=start + k, column=i, value=v)
            c.alignment = Alignment(wrap_text=True, vertical="top")


def write_excel(rows: list[dict], out_path: str, audit_rows: list | None = None):
    wb, ws = _new_book()
    _write_rows(ws, rows, 2, 1)
    _format_sheet(ws, len(rows) + 1)
    _audit(wb, audit_rows, 1)
    wb.save(out_path)


def append_excel(rows: list[dict], path: str, audit_rows: list | None = None) -> str:
    """Adauga randurile la finalul unui Excel existent. Face intai o copie de siguranta. Intoarce calea copiei."""
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = os.path.splitext(path)[0] + f"_copie_{stamp}.xlsx"
    shutil.copy2(path, backup)
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    last = _last_data_row(ws)
    nr0 = _last_nr(ws, last) + 1
    _write_rows(ws, rows, last + 1, nr0, style_row=last if last > 1 else None)
    if ws.auto_filter.ref:
        ws.auto_filter.ref = f"A1:T{last + len(rows)}"
    _audit(wb, audit_rows, nr0)
    wb.save(path)
    return backup
