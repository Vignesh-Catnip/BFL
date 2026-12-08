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

    @property
    def vendor(self) -> str:
        """Vendor in the Source of Supply of the PR (fixed vendor wins over desired vendor)."""
        return (self.fixed_vendor or self.desired_vendor).strip()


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


def extract_po_number(text: str) -> str:
    """'Standard PO created under the number 4500012345' -> '4500012345' (10 digits starting 45/46/..)."""
    m = re.search(r"\b(\d{10})\b", str(text or ""))
    return m.group(1) if m else ""
