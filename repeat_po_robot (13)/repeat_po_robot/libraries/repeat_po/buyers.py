"""Buyer list (Buyer_Codes): Buyer ID = purchasing group -> buyer name / department / e-mail.
Used to tell the right Buyer about exceptions, validation errors and the PO creation report (TO-BE steps 4, 12, 15)."""
from __future__ import annotations

import csv
from dataclasses import dataclass
from pathlib import Path


@dataclass
class Buyer:
    group: str
    department: str = ""
    name: str = ""
    email: str = ""


def norm_group(value) -> str:
    """'07' / 7 / 7.0 / ' 07 ' -> '7'; 'S04' stays 'S04'."""
    t = str(value if value is not None else "").strip()
    if not t:
        return ""
    try:
        return str(int(float(t)))
    except ValueError:
        return t.upper()


def load_buyers(path) -> dict[str, Buyer]:
    """{normalised purchasing group: Buyer}. Missing / unreadable file -> {} (the run is not stopped by it).
    When a Buyer ID is listed twice the first line wins."""
    p = Path(path) if path else None
    if not p or not p.exists():
        return {}
    rows: list[list] = []
    suffix = p.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        import openpyxl
        ws = openpyxl.load_workbook(p, read_only=True, data_only=True).worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    elif suffix == ".xls":
        import xlrd
        sh = xlrd.open_workbook(str(p)).sheet_by_index(0)
        rows = [sh.row_values(i) for i in range(sh.nrows)]
    else:
        with p.open(newline="", encoding="utf-8-sig") as fh:
            rows = [list(r) for r in csv.reader(fh)]
    out: dict[str, Buyer] = {}
    for row in rows[1:]:
        row = list(row) + [""] * 4
        g = norm_group(row[0])
        if g and g not in out:
            out[g] = Buyer(group=g, department=str(row[1] or "").strip(), name=str(row[2] or "").strip(),
                           email=str(row[3] or "").strip())
    return out
