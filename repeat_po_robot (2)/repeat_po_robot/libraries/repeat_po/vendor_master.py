"""Vendor master (export of the SAP vendors: vendor_code, vendor_gstin, vendor_city, vendor_country_key).
Only used when SAP asks for a tax code: Maharashtra vendor -> inside-state code, other state -> outside-state code."""
from __future__ import annotations

import csv
import re
from dataclasses import dataclass
from pathlib import Path


@dataclass
class VendorInfo:
    code: str
    name: str = ""
    gstin: str = ""
    city: str = ""
    country: str = ""


# GSTIN state code of Maharashtra = 27. Without a valid GSTIN the city decides.
MAHARASHTRA_CITIES = {
    "PUNE", "MUMBAI", "NAVI MUMBAI", "THANE", "SATARA", "BARAMATI", "KOLHAPUR", "NASHIK", "NASIK", "AHMEDNAGAR",
    "NAGPUR", "CHAKAN", "AURANGABAD", "SOLAPUR", "SANGLI", "KARAD", "PIMPRI", "CHINCHWAD", "PIMPRI CHINCHWAD",
    "PIMPRI-CHINCHWAD", "BHOSARI", "TALEGAON", "RANJANGAON", "SHIRUR", "LONAVALA", "LONAVLA", "KHOPOLI", "PANVEL",
    "ALIBAG", "RAIGAD", "JALGAON", "NANDED", "LATUR", "AKOLA", "AMRAVATI", "DHULE", "RATNAGIRI", "WAI", "PHALTAN",
    "DAUND", "URULI KANCHAN", "HADAPSAR", "KALYAN", "BHIWANDI", "VASAI", "VIRAR", "PALGHAR", "BOISAR", "TARAPUR",
    "MAHARASHTRA", "PCMC", "HINJEWADI", "HINJAWADI", "BHOR", "INDAPUR", "SASWAD", "JEJURI", "WAGHOLI", "SANASWADI",
}


def vendor_code10(code) -> str:
    """SAP vendor number as in the vendor master: digits only, zero filled to 10 (10158 -> 0000010158)."""
    digits = re.sub(r"\D", "", str(code or ""))
    return digits.zfill(10) if digits else ""


def load_vendor_master(path) -> dict[str, VendorInfo]:
    p = Path(path) if path else None
    if not p or not p.exists():
        return {}
    out: dict[str, VendorInfo] = {}
    with p.open(newline="", encoding="utf-8-sig") as fh:
        for r in csv.DictReader(fh):
            def g(k):
                v = (r.get(k) or "").strip()
                return "" if v.upper() == "NULL" else v
            code = vendor_code10(g("vendor_code"))
            if code:
                out[code] = VendorInfo(code, g("vendor_name"), g("vendor_gstin").upper(), g("vendor_city"),
                                       g("vendor_country_key").upper())
    return out


def is_maharashtra(v: VendorInfo, home_state_code: str = "27") -> tuple[bool, str]:
    """(True = inside Maharashtra, how it was decided)."""
    if re.fullmatch(r"\d{2}[A-Z0-9]{13}", v.gstin):
        return v.gstin[:2] == home_state_code, f"GSTIN {v.gstin}"
    city = re.sub(r"[^A-Z ]", " ", v.city.upper()).strip()
    city = re.sub(r"\s+", " ", city)
    if city in MAHARASHTRA_CITIES or any(c in city.split() for c in ("PUNE", "MUMBAI", "THANE")):
        return True, f"city {v.city}"
    return False, f"city '{v.city or '?'}' (no valid GSTIN)"


def tax_code_for(vendor_code, master: dict[str, VendorInfo], in_state: str, out_state: str,
                 foreign: str = "", home_state_code: str = "27") -> tuple[str, str]:
    """(tax code, reason). Raises LookupError when the vendor cannot be decided (the PO is then a validation error)."""
    key = vendor_code10(vendor_code)
    v = master.get(key)
    if v is None:
        raise LookupError(f"Vendor {key} not found in the vendor master file")
    if v.country and v.country != "IN":
        if not foreign:
            raise LookupError(f"Vendor {key} is a foreign vendor ({v.country}) - no tax code rule (set PO_TAX_FOREIGN)")
        return foreign, f"foreign vendor ({v.country})"
    inside, how = is_maharashtra(v, home_state_code)
    return (in_state if inside else out_state), f"{'inside' if inside else 'outside'} Maharashtra by {how}"
