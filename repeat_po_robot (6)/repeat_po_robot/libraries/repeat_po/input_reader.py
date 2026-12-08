"""
Buyer input file  (TO-BE step 1: "Prepare input file with PR details & negotiated rate / discount").

Excel (.xlsx) or CSV with one row per PR line item. Header names are case-insensitive,
spaces/underscores are ignored, these aliases are accepted:

    PR_NUMBER      (PR, PR No, Purchase Requisition)           required
    PR_ITEM        (Item, PR Item, Serial, Serial No)          required
    GROSS_PRICE    (Price, Gross)                              optional*
    DISCOUNT_PCT   (Discount, Disc %, Discount %)              optional
    NEGOTIATED_RATE(Rate, Negotiated Rate)                     optional*

* A price is needed: GROSS_PRICE, else NEGOTIATED_RATE, else the PO_DEFAULT_GROSS_PRICE from .env.
  If both GROSS_PRICE and NEGOTIATED_RATE are given, NEGOTIATED_RATE is the price that is typed in
  (it is the rate agreed with the vendor); GROSS_PRICE is kept for the report.
"""
from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from pathlib import Path

from .sapgui import PODataError

ALIASES = {
    "pr_number": ("prnumber", "pr", "prno", "purchaserequisition", "purchasingrequisition", "banfn"),
    "pr_item": ("pritem", "item", "serial", "serialno", "itemserial", "prserial", "bnfpo"),
    "gross_price": ("grossprice", "price", "gross"),
    "discount_pct": ("discountpct", "discount", "disc", "discpct", "discountpercent"),
    "negotiated_rate": ("negotiatedrate", "rate"),
}


@dataclass
class PoLine:
    pr_number: str
    pr_item: str
    gross_price: float | None = None
    discount_pct: float = 0.0
    negotiated_rate: float | None = None
    row_no: int = 0                       # row in the input file (for the report)
    extra: dict = field(default_factory=dict)

    @property
    def key(self) -> tuple[str, str]:
        return (self.pr_number, self.pr_item)

    def price(self, default: float = 0.0) -> float:
        """The price that is typed into ME21N."""
        for v in (self.negotiated_rate, self.gross_price):
            if v is not None and v > 0:
                return float(v)
        return float(default)


def _norm_header(h) -> str:
    return re.sub(r"[^a-z0-9]", "", str(h or "").lower())


def _map_headers(headers: list) -> dict[str, int]:
    out: dict[str, int] = {}
    for idx, h in enumerate(headers):
        n = _norm_header(h)
        if not n:
            continue
        for canon, names in ALIASES.items():
            if canon not in out and (n == _norm_header(canon) or n in names):
                out[canon] = idx
    return out


def _num(v, what: str, row_no: int) -> float | None:
    if v is None or str(v).strip() == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip().replace("%", "").replace("Rs", "").replace("INR", "").replace(" ", "")
    if "," in t and "." in t:                      # 1,234.50  or  1.234,50
        t = t.replace(",", "") if t.rfind(".") > t.rfind(",") else t.replace(".", "").replace(",", ".")
    elif "," in t:
        t = t.replace(",", ".") if re.fullmatch(r"-?\d+,\d{1,2}", t) else t.replace(",", "")
    try:
        return float(t)
    except ValueError:
        raise PODataError(f"Input row {row_no}: {what} '{v}' is not a number") from None


def _digits(v) -> str:
    """PR number / item as a clean string: 10012345.0 -> '10012345', ' 00010 ' -> '00010' kept as typed."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def norm_item(item: str) -> str:
    """'10', '010', '00010' all compare equal (SAP shows 00010)."""
    t = str(item or "").strip().lstrip("0")
    return t or ("0" if str(item or "").strip() else "")


def norm_pr(pr: str) -> str:
    return str(pr or "").strip().lstrip("0")


def _rows_from_file(path: Path, sheet: str) -> list[list]:
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        if sheet:
            if sheet not in wb.sheetnames:
                raise PODataError(f"Input file has no sheet '{sheet}' (sheets: {wb.sheetnames})")
            ws = wb[sheet]
        else:
            ws = wb[wb.sheetnames[0]]
        return [list(r) for r in ws.iter_rows(values_only=True)]
    if suffix in (".csv", ".txt"):
        text = path.read_text(encoding="utf-8-sig")
        dialect = csv.Sniffer().sniff(text[:2048], delimiters=",;\t") if text.strip() else csv.excel
        return [row for row in csv.reader(text.splitlines(), dialect)]
    raise PODataError(f"Input file type '{suffix}' not supported (use .xlsx or .csv)")


def read_input(path: str | Path, sheet: str = "") -> list[PoLine]:
    """Read + validate the Buyer's input file. Raises PODataError with a clear message."""
    p = Path(str(path))
    if not str(path).strip():
        raise PODataError("PO_INPUT_FILE is not set - the Buyer's input file is required (TO-BE step 1)")
    if not p.exists():
        raise PODataError(f"Input file not found: {p}")
    rows = _rows_from_file(p, sheet)
    # header = first row that contains a PR column
    hdr_idx, cols = -1, {}
    for i, r in enumerate(rows[:10]):
        m = _map_headers(r)
        if "pr_number" in m and "pr_item" in m:
            hdr_idx, cols = i, m
            break
    if hdr_idx < 0:
        raise PODataError("Input file needs the columns PR_NUMBER and PR_ITEM in the first rows")

    lines: list[PoLine] = []
    seen: set[tuple[str, str]] = set()
    for i in range(hdr_idx + 1, len(rows)):
        r = rows[i]
        row_no = i + 1
        get = lambda k: (r[cols[k]] if k in cols and cols[k] < len(r) else None)   # noqa: E731
        pr, item = _digits(get("pr_number")), _digits(get("pr_item"))
        if not pr and not item and all(c in (None, "") for c in r):
            continue                                            # blank row
        if not pr or not item:
            raise PODataError(f"Input row {row_no}: PR_NUMBER and PR_ITEM are both required")
        disc = _num(get("discount_pct"), "DISCOUNT_PCT", row_no) or 0.0
        if not 0 <= disc <= 100:
            raise PODataError(f"Input row {row_no}: DISCOUNT_PCT {disc} must be between 0 and 100")
        gross = _num(get("gross_price"), "GROSS_PRICE", row_no)
        rate = _num(get("negotiated_rate"), "NEGOTIATED_RATE", row_no)
        for name, v in (("GROSS_PRICE", gross), ("NEGOTIATED_RATE", rate)):
            if v is not None and v < 0:
                raise PODataError(f"Input row {row_no}: {name} cannot be negative")
        key = (norm_pr(pr), norm_item(item))
        if key in seen:
            raise PODataError(f"Input row {row_no}: PR {pr} item {item} appears twice in the file")
        seen.add(key)
        lines.append(PoLine(pr_number=pr, pr_item=item, gross_price=gross, discount_pct=disc,
                            negotiated_rate=rate, row_no=row_no))
    if not lines:
        raise PODataError("Input file has a header but no data rows")
    return lines
