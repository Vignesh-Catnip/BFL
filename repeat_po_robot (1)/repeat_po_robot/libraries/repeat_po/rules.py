"""Business rules of the Repeat PO process - no SAP calls here, so they can be tested anywhere."""
from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, datetime, timedelta


# ----------------------------------------------------------------------------- formatting
def format_sap_date(d: date | datetime | str, fmt: str = "%d.%m.%Y") -> str:
    if isinstance(d, datetime):
        d = d.date()
    if isinstance(d, str):
        return d
    return d.strftime(fmt)


def format_sap_amount(value: float, decimal_sep: str = ".") -> str:
    """SAP input without thousand separators: 1234.5 -> '1234.50' (or '1234,50')."""
    s = f"{float(value):.2f}"
    return s.replace(".", ",") if decimal_sep == "," else s


def parse_sap_number(text: str, decimal_sep: str = ".") -> float:
    """'1,234.50' -> 1234.5 ; '1.234,50' -> 1234.5 ; '1,234.50-' -> -1234.5 ; '' -> 0."""
    t = str(text or "").strip().replace(" ", "")
    if not t:
        return 0.0
    neg = t.endswith("-") or t.startswith("-")
    t = t.strip("-")
    if decimal_sep == ",":
        t = t.replace(".", "").replace(",", ".")
    else:
        t = t.replace(",", "")
    try:
        v = float(t)
    except ValueError:
        return 0.0
    return -v if neg else v


# ----------------------------------------------------------------------------- delivery dates
def delivery_dates(count: int, start: date | None = None, offset_days: int = 0, step_days: int = 1) -> list[date]:
    """TO-BE step 11 "Set Delivery Date Sequentially from Current Date":
    item 1 = today + offset, item 2 = item 1 + step, ... (step 0 = same date for all)."""
    base = (start or date.today()) + timedelta(days=offset_days)
    return [base + timedelta(days=i * step_days) for i in range(count)]


def delivery_date_next_month(today: date | None = None, months: int = 1, extra_days: int = 1) -> date:
    """Same day `months` ahead (clamped to month end) + `extra_days`: 08.12.2026 -> 09.01.2027."""
    import calendar
    t = today or date.today()
    m = t.month - 1 + months
    y, m = t.year + m // 12, m % 12 + 1
    d = min(t.day, calendar.monthrange(y, m)[1])
    return date(y, m, d) + timedelta(days=extra_days)


def parse_sap_date(text: str) -> date | None:
    """'11.01.2027' / '11/01/2027' / '11-01-2027' / '2027-01-11' -> date; blank or unreadable -> None."""
    t = str(text or "").strip()
    m = re.match(r"^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$", t)
    if m:
        d, mo, y = int(m[1]), int(m[2]), int(m[3])
    else:
        m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", t)
        if not m:
            return None
        y, mo, d = int(m[1]), int(m[2]), int(m[3])
    try:
        return date(y, mo, d)
    except ValueError:
        return None


def next_working_day(d: date, skip_weekdays: set[int]) -> date:
    """Move d forward until its weekday (0=Mon ... 6=Sun) is not in skip_weekdays (a Sunday -> the Monday)."""
    if len(skip_weekdays) >= 7:
        return d
    while d.weekday() in skip_weekdays:
        d += timedelta(days=1)
    return d


# ----------------------------------------------------------------------------- price
def net_price(gross: float, discount_pct: float) -> float:
    return round(float(gross) * (1 - float(discount_pct) / 100.0), 2)


# ----------------------------------------------------------------------------- PR checks
@dataclass
class PrRow:
    """One line of the ME5A ALV grid."""
    pr_number: str
    pr_item: str
    desired_vendor: str = ""
    fixed_vendor: str = ""
    purch_group: str = ""
    material: str = ""
    quantity: float = 0.0
    released: bool = True
    grid_row: int = -1                  # row in the ME5A ALV grid (to double-click it)

    @property
    def vendor(self) -> str:
        """Vendor code of the line = the 'Desired Vendor' column (LIFNR) of the ME5A list. Blank = not processed."""
        return self.desired_vendor.strip()


def source_of_supply_error(pr: PrRow | None) -> str:
    """'' when the PR line can be turned into a PO, else the exception text for the Buyer (TO-BE decision 1)."""
    if pr is None:
        return "PR line not found in ME5A (not open / not released / outside the purchasing groups filter)"
    if not pr.vendor:
        return "Source of Supply missing in PR (no desired / fixed vendor)"
    return ""


def approval_required(total_value: float, threshold: float) -> bool:
    """TO-BE note 5: below the threshold no approval is needed. threshold <= 0 means the rule is off."""
    return threshold > 0 and total_value > threshold


def group_by_vendor(pairs: list[tuple]) -> dict[str, list]:
    """One PO per vendor: [(PoLine, PrRow), ...] -> {vendor: [(PoLine, PrRow), ...]} keeping file order."""
    out: dict[str, list] = {}
    for line, pr in pairs:
        out.setdefault(pr.vendor, []).append((line, pr))
    return out


def group_for_po(pairs: list[tuple]) -> dict[str, list]:
    """One PO per vendor. The PO header has ONE purchasing group, so when the PR lines of a vendor belong to
    different groups they are split into one PO per group (key 'vendor|group')."""
    out: dict[str, list] = {}
    for vendor, items in group_by_vendor(pairs).items():
        if len({pr.purch_group for _, pr in items}) <= 1:
            out[vendor] = items
        else:
            for line, pr in items:
                out.setdefault(f"{vendor}|{pr.purch_group}", []).append((line, pr))
    return out


def extract_po_number(text: str) -> str:
    """'Standard PO created under the number 4500012345' -> '4500012345' (10 digits starting 45/46/..)."""
    m = re.search(r"\b(\d{10})\b", str(text or ""))
    return m.group(1) if m else ""


def pick_item(item_rows: list[dict], material: str, qty: float, current_row: int = -1) -> str:
    """Which item of an opened PR belongs to the ME5A line that was double-clicked.

    item_rows: [{"item": "00010", "matnr": "...", "menge": 5.0}, ...] as shown in the PR item overview.
    One item -> that one. Several -> the item with the same material AND quantity as the ME5A line; if that is
    still ambiguous, the item SAP has selected (current_row). Returns '' when it cannot be decided (never guesses)."""
    items = [r for r in item_rows if str(r.get("item") or "").strip()]
    if not items:
        return ""
    if len(items) == 1:
        return str(items[0]["item"]).strip()

    def mat(x) -> str:
        return str(x or "").strip().lstrip("0").upper()

    hits = [r for r in items if mat(r.get("matnr")) == mat(material)
            and abs(float(r.get("menge") or 0) - float(qty or 0)) < 1e-6]
    if len(hits) == 1:
        return str(hits[0]["item"]).strip()
    if hits and 0 <= current_row < len(item_rows):
        cur = str(item_rows[current_row].get("item") or "").strip()
        if cur and any(str(h["item"]).strip() == cur for h in hits):
            return cur
    return ""
