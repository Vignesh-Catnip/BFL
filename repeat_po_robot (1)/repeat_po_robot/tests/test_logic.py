"""Tests for everything that does not need SAP: input file, business rules, report."""
import sys
from datetime import date
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "libraries"))

from repeat_po import report as rpt                                   # noqa: E402
from repeat_po.config import Config, load_config                                 # noqa: E402
from repeat_po.input_reader import PoLine, norm_item, read_input      # noqa: E402
from repeat_po.rules import (PrRow, approval_required, delivery_dates, extract_po_number,   # noqa: E402
                             format_sap_amount, group_by_vendor, group_for_po, net_price, parse_sap_number, pick_item,
                             source_of_supply_error)
from repeat_po.sapgui import PODataError                              # noqa: E402


# ------------------------------------------------------------------ input file
def _csv(tmp_path, text):
    p = tmp_path / "in.csv"
    p.write_text(text, encoding="utf-8")
    return p


def test_sample_input_reads():
    lines = read_input(ROOT / "input" / "sample_input.csv")
    assert [(l.pr_number, l.pr_item) for l in lines] == [("1000012345", "10"), ("1000012345", "20"), ("1000012399", "10")]
    assert lines[0].discount_pct == 5 and lines[0].price() == 100
    assert lines[1].negotiated_rate == 92.5 and lines[1].price() == 92.5        # rate wins, no gross
    assert lines[2].price() == 250.75


def test_negotiated_rate_wins_over_gross(tmp_path):
    l = read_input(_csv(tmp_path, "PR,Item,Price,Rate\n1,10,100,90\n"))[0]
    assert l.price() == 90


def test_header_aliases_and_comma_decimals(tmp_path):
    l = read_input(_csv(tmp_path, "PR No;Serial No;Gross;Disc %\n1;10;1.234,50;2,5\n"))[0]
    assert l.gross_price == 1234.5 and l.discount_pct == 2.5


def test_excel_input_with_float_pr_numbers(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["PR_NUMBER", "PR_ITEM", "GROSS_PRICE", "DISCOUNT_PCT"])
    ws.append([1000012345.0, 10, 100, 5])
    ws.append([None, None, None, None])                                         # blank row ignored
    p = tmp_path / "in.xlsx"
    wb.save(p)
    lines = read_input(p)
    assert len(lines) == 1 and lines[0].pr_number == "1000012345" and lines[0].row_no == 2


@pytest.mark.parametrize("text, msg", [
    ("PR_NUMBER,PR_ITEM,DISCOUNT_PCT\n1,10,150\n", "between 0 and 100"),
    ("PR_NUMBER,PR_ITEM,GROSS_PRICE\n1,10,abc\n", "not a number"),
    ("PR_NUMBER,PR_ITEM,GROSS_PRICE\n1,10,-5\n", "negative"),
    ("PR_NUMBER,PR_ITEM\n1,\n", "both required"),
    ("PR_NUMBER,PR_ITEM\n1,10\n1,010\n", "twice"),
    ("FOO,BAR\n1,2\n", "PR_NUMBER and PR_ITEM"),
    ("PR_NUMBER,PR_ITEM\n", "no data rows"),
])
def test_input_errors(tmp_path, text, msg):
    with pytest.raises(PODataError, match=msg):
        read_input(_csv(tmp_path, text))


def test_missing_file_and_unset_path(tmp_path):
    with pytest.raises(PODataError, match="not found"):
        read_input(tmp_path / "nope.xlsx")
    with pytest.raises(PODataError, match="not set"):
        read_input("")


def test_norm_item():
    assert norm_item("00010") == norm_item("10") == "10"


# ------------------------------------------------------------------ rules
def test_delivery_dates_sequential():
    d = delivery_dates(3, start=date(2026, 12, 3), offset_days=0, step_days=1)
    assert d == [date(2026, 12, 3), date(2026, 12, 4), date(2026, 12, 5)]
    d = delivery_dates(2, start=date(2026, 12, 31), offset_days=2, step_days=0)
    assert d == [date(2027, 1, 2), date(2027, 1, 2)]


def test_net_price_and_formatting():
    assert net_price(100, 5) == 95.0
    assert net_price(250.75, 2.5) == 244.48
    assert format_sap_amount(1234.5) == "1234.50" and format_sap_amount(1234.5, ",") == "1234,50"
    assert parse_sap_number("1,234.50") == 1234.5
    assert parse_sap_number("1.234,50", ",") == 1234.5
    assert parse_sap_number("12.00-") == -12.0
    assert parse_sap_number("") == 0.0


def test_source_of_supply():
    assert "not found" in source_of_supply_error(None)
    assert "Source of Supply missing" in source_of_supply_error(PrRow("1", "10"))
    assert source_of_supply_error(PrRow("1", "10", desired_vendor="V1")) == ""
    assert PrRow("1", "10", desired_vendor="V1", fixed_vendor="V2").vendor == "V1"     # Desired Vendor column decides
    assert PrRow("1", "10", desired_vendor="", fixed_vendor="V2").vendor == ""          # blank Desired Vendor = no vendor


def test_approval_threshold():
    assert not approval_required(1_000_000, 0)            # rule off
    assert not approval_required(500, 1000)
    assert approval_required(1001, 1000)
    assert not approval_required(1000, 1000)              # at the threshold = still no approval


def test_group_by_vendor_keeps_order():
    pairs = [(PoLine("1", "10"), PrRow("1", "10", desired_vendor="B")),
             (PoLine("2", "10"), PrRow("2", "10", desired_vendor="A")),
             (PoLine("3", "10"), PrRow("3", "10", desired_vendor="B"))]
    g = group_by_vendor(pairs)
    assert list(g) == ["B", "A"] and [l.pr_number for l, _ in g["B"]] == ["1", "3"]


def test_extract_po_number():
    assert extract_po_number("Standard PO created under the number 4500012345") == "4500012345"
    assert extract_po_number("No document") == ""


# ------------------------------------------------------------------ report
def test_report_and_summary(tmp_path):
    cfg = Config(output_dir=tmp_path)
    results = [rpt.Result(2, "1", "10", "V1", rpt.CREATED, "4500000001", 95.0, "03.12.2026"),
               rpt.Result(3, "1", "20", "", rpt.EXCEPTION, message="Source of Supply missing in PR")]
    path = rpt.write_report(results, cfg)
    wb = openpyxl.load_workbook(path)
    assert wb.sheetnames == ["PO creation report", "Summary", "By Buyer"]
    assert wb["PO creation report"]["F2"].value == "4500000001"
    text = rpt.summary_text(results, cfg)
    assert "CREATED: 1" in text and "Source of Supply missing" in text
    assert "no e-mail sent" in rpt.notify_buyer(results, path, cfg)


def test_config_validation(tmp_path):
    c = Config(output_dir=tmp_path, mode="create", purchasing_groups="07,33,19")
    c.validate()
    assert c.mode == "CREATE" and c.purchasing_group_list == ["07", "33", "19"]
    with pytest.raises(ValueError):
        Config(output_dir=tmp_path, mode="POST").validate()


def test_pick_item():
    one = [{"item": "00010", "matnr": "Z1", "menge": 5}]
    assert pick_item(one, "Z9", 1) == "00010"                                   # single item: no doubt
    many = [{"item": "00010", "matnr": "000Z1", "menge": 5}, {"item": "00020", "matnr": "Z2", "menge": 5},
            {"item": "00030", "matnr": "Z2", "menge": 7}]
    assert pick_item(many, "Z1", 5) == "00010"                                  # material, leading zeros ignored
    assert pick_item(many, "Z2", 7) == "00030"                                  # same material, qty decides
    twins = [{"item": "00010", "matnr": "Z2", "menge": 5}, {"item": "00020", "matnr": "Z2", "menge": 5}]
    assert pick_item(twins, "Z2", 5, current_row=1) == "00020"                  # still ambiguous -> SAP's selected row
    assert pick_item(twins, "Z2", 5, current_row=-1) == ""                      # never guesses
    assert pick_item(many, "Z7", 5) == "" and pick_item([], "Z1", 1) == ""


def test_group_for_po_splits_when_purchasing_groups_differ():
    a = (PoLine("1", "10"), PrRow("1", "10", desired_vendor="V", purch_group="19"))
    b = (PoLine("2", "10"), PrRow("2", "10", desired_vendor="V", purch_group="33"))
    c = (PoLine("3", "10"), PrRow("3", "10", desired_vendor="W", purch_group="19"))
    d = (PoLine("4", "10"), PrRow("4", "10", desired_vendor="V", purch_group="19"))
    g = group_for_po([a, c, d])
    assert list(g) == ["V", "W"] and len(g["V"]) == 2              # same group -> one PO per vendor
    g = group_for_po([a, b, c])
    assert list(g) == ["V|19", "V|33", "W"]                        # vendor V has two groups -> two POs


def test_doc_type_text_match_ignores_spaces_and_hyphens():
    import re
    norm = lambda t: re.sub(r"[^a-z0-9]", "", str(t).lower())
    assert norm("Subcontract PO - Local") == norm("Subcontract PO-Local")
    assert norm("Subcontract PO - Local") != norm("Subcontract PO(STK)")


def test_resolve_items_takes_all_items_of_pr_and_skips_vendorless_lines():
    from repeat_po.po_screen import Me5a
    opened = []

    class StubMe5a(Me5a):
        def _open_and_read(self, r):
            opened.append(r.pr_number)
            items = {"1": [{"item": "00010", "matnr": "Z1", "menge": 5.0}, {"item": "00020", "matnr": "Z2", "menge": 7.0}],
                     "3": [{"item": "00010", "matnr": "Z5", "menge": 1.0}, {"item": "00020", "matnr": "Z6", "menge": 1.0}]}
            return items[r.pr_number], -1

    rows = [PrRow("1", "", desired_vendor="2158", purch_group="19", material="Z1", quantity=5, grid_row=0),
            PrRow("1", "", desired_vendor="2158", purch_group="19", material="Z2", quantity=7, grid_row=1),
            PrRow("2", "", desired_vendor="", purch_group="19", grid_row=2),                    # no vendor: untouched
            PrRow("3", "", desired_vendor="9", purch_group="19", material="Z6", quantity=1, grid_row=3),
            PrRow("3", "", desired_vendor="", purch_group="19", material="Z5", quantity=1, grid_row=4)]
    out = StubMe5a(None, Config(), lambda m: None).resolve_items(rows)
    assert [(r.pr_number, r.pr_item) for r in out] == [("1", "00010"), ("1", "00020"), ("2", ""), ("3", "00020"), ("3", "")]
    assert opened == ["1", "3"]                                   # PR 1 opened ONCE for both items; PR 2 never opened
    assert out[0].vendor == "2158" and out[1].material == "Z2"


def test_purch_group_message_is_ignored_early_but_other_errors_raise():
    import pytest
    from repeat_po.po_screen import EARLY_OK, handle_messages
    from repeat_po.sapgui import SapError

    class S:
        def __init__(self, st): self.st = st
        def popup_open(self): return False
        def status(self): return self.st
    notes = []
    handle_messages(S(("E", "Enter Purch. Group")), "vendor", notes.append, ignore=EARLY_OK)
    assert "ignored" in notes[0]
    with pytest.raises(SapError):
        handle_messages(S(("E", "Enter Purch. Group")), "vendor", notes.append)           # not ignored by default
    with pytest.raises(SapError, match="Vendor blocked"):
        handle_messages(S(("E", "Vendor blocked")), "vendor", notes.append, ignore=EARLY_OK)


class _FakeEl:
    Text = ""
    def Select(self): pass
    def Press(self): pass


class _Info:
    def __init__(self, owner): self._o = owner
    @property
    def User(self): return "KRP" if self._o.polls >= self._o.after else ""
    Program = "SAPLSMTR"


def test_logon_waits_until_finished():
    """Logon that needs ~4 polls to complete must not be reported as 'still on logon screen'."""
    from repeat_po import logon as lg

    class Sess:                       # the COM session
        def __init__(self): self.polls, self.after, self.Info = 0, 4, _Info(self)

    class S:                          # SapSession stand-in
        def __init__(self): self.s = Sess(); self.typed = {}
        def exists(self, i): return i == "wnd[0]/usr/txtRSYST-BNAME"
        def find(self, i): self.typed[i] = 1; return _FakeEl()
        def enter(self, wnd=0): pass
        def status(self): self.s.polls += 1; return "", ""
        def popup_open(self): return False
        def screen_info(self): return "X"
    s = S()
    lg.logon(s, Config(sap_user="u", sap_password="p"))
    assert s.s.polls >= 4


def test_back_to_list_waits_and_retries_f3(monkeypatch):
    from repeat_po import po_screen as ps
    monkeypatch.setattr(ps.time, "sleep", lambda x: None)

    class S:
        def __init__(self, list_after_f3): self.f3, self.need, self.checks = 0, list_after_f3, 0
        def vkey(self, k, wnd=0): self.f3 += 1 if k == 3 else 0
        def popup_open(self): return False
        def exists(self, i): return False
        def screen_info(self): return "ME53N"
        def find(self, i, required=True):
            return object() if self.f3 >= self.need else None
        def transaction(self): return "ME5A" if self.f3 >= self.need else "ME53N"

    m = ps.Me5a(S(2), Config(), lambda t: None)                # needs the SECOND F3
    ticks = iter(range(10_000))
    monkeypatch.setattr(ps.time, "time", lambda: next(ticks) * 0.5)
    m._back_to_list()
    assert m.s.f3 == 2

    m = ps.Me5a(S(99), Config(), lambda t: None)               # F3 never works -> ME5A is started again
    restarted = []
    m.open_and_filter = lambda: (restarted.append(1), setattr(m.s, "need", 0))[0]
    m._back_to_list()
    assert restarted == [1]


def test_logon_reports_closed_connection():
    import pytest
    from repeat_po import logon as lg
    from repeat_po.sapgui import SapLogonError

    class Sess:
        class Info:
            @property
            def User(self): return ""
            Program = "SAPMSYST"
        Info = Info()

    class S:
        s = Sess()
        def exists(self, i): return i == "wnd[0]/usr/txtRSYST-BNAME"
        def find(self, i): return _FakeEl()
        def enter(self, wnd=0): pass
        def status(self): return "", ""
        def popup_open(self): return False
        def screen_info(self): return "?"                 # session unreadable = SAP closed the connection
    with pytest.raises(SapLogonError, match="closed the connection"):
        lg.logon(S(), Config(sap_user="u", sap_password="p"))


def test_describe_sessions_never_raises():
    from repeat_po.logon import describe_sessions
    assert "unavailable" in describe_sessions(object())


def test_delivery_date_next_month():
    from repeat_po.rules import delivery_date_next_month
    assert delivery_date_next_month(date(2026, 12, 8), 1, 1) == date(2027, 1, 9)
    assert delivery_date_next_month(date(2027, 1, 31), 1, 1) == date(2027, 3, 1)


def test_buyer_list_and_per_buyer_report(tmp_path):
    from repeat_po.buyers import load_buyers, norm_group
    b = load_buyers(Path(__file__).resolve().parents[1] / "input" / "Buyer_Codes.xlsx")
    assert norm_group("07") == "7" and b["7"].name == "A L Kamble" and b["19"].name == "K R PANDARE"
    assert b["33"].email == "swapnilparab@bharatforge.com"
    cfg = Config(output_dir=tmp_path)
    rs = [rpt.Result(2, "1", "10", "V1", rpt.CHECKED, purch_group="19", buyer="K R PANDARE"),
          rpt.Result(3, "2", "10", "V2", rpt.VALIDATION_ERROR, message="x", purch_group="07", buyer="A L Kamble")]
    path = rpt.write_report(rs, cfg)
    assert "no e-mail sent" in rpt.notify_buyer(rs, path, cfg)


def test_delivery_date_never_on_sunday():
    from repeat_po.rules import next_working_day
    assert date(2027, 1, 10).weekday() == 6                                  # 10.01.2027 is a Sunday
    assert next_working_day(date(2027, 1, 10), {6}) == date(2027, 1, 11)
    assert next_working_day(date(2027, 1, 9), {6}) == date(2027, 1, 9)       # Saturday stays
    assert next_working_day(date(2027, 1, 9), {5, 6}) == date(2027, 1, 11)


def test_buyer_ids_become_purchasing_groups(monkeypatch):
    from repeat_po.buyers import sap_group, buyer_groups
    assert [sap_group(x) for x in (6, 7.0, "19", 100, "S04")] == ["06", "07", "19", "100", "S04"]
    g = buyer_groups(Path(__file__).resolve().parents[1] / "input" / "Buyer_Codes.xlsx")
    assert g[:4] == ["06", "07", "11", "19"] and g.count("55") == 1 and "S06" in g
    monkeypatch.setenv("PO_PURCHASING_GROUPS", "BUYER_FILE")
    assert Config.__dataclass_fields__ and load_config().purchasing_group_list == g
    monkeypatch.setenv("PO_PURCHASING_GROUPS", "07,33,19")
    assert load_config().purchasing_group_list == ["07", "33", "19"]


def test_tax_code_from_vendor_master():
    from repeat_po.vendor_master import load_vendor_master, tax_code_for, vendor_code10
    m = load_vendor_master(Path(__file__).resolve().parents[1] / "input" / "vendor_master.csv")
    assert vendor_code10("10158") == "0000010158" and len(m) > 50000
    assert tax_code_for("10158", m, "9A", "9C")[0] == "9A"             # GSTIN 27... Baramati = Maharashtra
    chennai = next(v for v in m.values() if v.country == "IN" and v.gstin[:2] == "33")
    assert tax_code_for(chennai.code, m, "9A", "9C")[0] == "9C"        # other state
    foreign = next(v for v in m.values() if v.country == "DE")
    with pytest.raises(LookupError):
        tax_code_for(foreign.code, m, "9A", "9C")
    with pytest.raises(LookupError):
        tax_code_for("99999999", m, "9A", "9C")
    nogst = next(v for v in m.values() if v.country == "IN" and not v.gstin and v.city.upper() == "PUNE")
    assert tax_code_for(nogst.code, m, "9A", "9C")[0] == "9A"          # no GSTIN: city decides


def test_parse_sap_date_and_sap_base():
    from repeat_po.rules import parse_sap_date, delivery_date_next_month, next_working_day
    assert parse_sap_date("11.12.2026") == date(2026, 12, 11)
    assert parse_sap_date("") is None and parse_sap_date("xx") is None
    d = delivery_date_next_month(today=parse_sap_date("10.12.2026"), months=1, extra_days=0)
    assert d == date(2027, 1, 10) and next_working_day(d, {6}) == date(2027, 1, 11)   # Sunday -> Monday


def test_tax_enter_retries_on_com_error(monkeypatch):
    import repeat_po.po_screen as ps
    monkeypatch.setattr(ps.time, "sleep", lambda *_: None)
    calls = {"n": 0}

    class S:
        def say(self, *_): pass
        def wait_ready(self): pass
        def enter(self):
            calls["n"] += 1
            if calls["n"] < 3:
                raise RuntimeError("The server threw an exception")
    monkeypatch.setattr(ps, "handle_messages", lambda *a, **k: None)
    m = ps.Me21n.__new__(ps.Me21n)
    m.s, m.note = S(), print
    m._enter_after_edit()
    assert calls["n"] == 3


def test_condition_price_waits_for_the_right_item(monkeypatch):
    import repeat_po.po_screen as ps
    from repeat_po.config import Config
    monkeypatch.setattr(ps, "handle_messages", lambda *a, **k: None)

    class Cell:
        Text = ""
    class Tbl:
        VisibleRowCount = 2
        def __init__(self): self.cells = {}
        def GetCell(self, r, c): return self.cells.setdefault((r, c), Cell())
    tbl = Tbl()
    tbl.GetCell(0, 1).Text = "P001"
    class S:
        def say(self, *_): pass
        def _show(self, *_): pass
        def wait_ready(self): pass
        def enter(self): pass
    m = ps.Me21n.__new__(ps.Me21n)
    m.s, m.cfg, m.note = S(), Config(), print
    state = {"modes": [], "grid": [0.0, 0.0, 0.0]}
    def select(row, mode=0):
        state["modes"].append(mode)
        tbl.GetCell(0, 3).Text = "100.00" if len(state["modes"]) == 1 else ""   # 1st way: detail still shows item 1 (priced)
    monkeypatch.setattr(m, "_select_item", select)
    monkeypatch.setattr(m, "_open_conditions", lambda row: tbl)
    monkeypatch.setattr(m, "_cond_col", lambda t, f: {"KSCHL": 1, "KBETR": 3}[f])
    monkeypatch.setattr(m, "_detail_matches_row", lambda row: None)
    monkeypatch.setattr(m, "_item_combo", lambda: None)
    monkeypatch.setattr(m, "_detail_item_no", lambda: "?")
    monkeypatch.setattr(m, "read_net_price", lambda row: state["grid"].pop(0))
    monkeypatch.setattr(m, "_cond_shows_price", lambda line, price: len(state["modes"]) == 2)   # grid stays 0.00 (tax missing)
    assert m._set_condition_price(1, 100.0) is True
    assert state["modes"] == [1, 2]                           # way 1 showed another item -> nothing typed, way 2 worked
    assert tbl.GetCell(0, 3).Text == "100.00"


def test_me5a_reads_the_whole_list_by_scrolling(monkeypatch):
    """The ALV grid only gives out the rows it has loaded: rows far below the first screen are empty until scrolled to."""
    import repeat_po.po_screen as ps
    from repeat_po.config import Config
    monkeypatch.setattr(ps.time, "sleep", lambda *_: None)
    TOTAL, VIS = 130, 25

    class Grid:
        VisibleRowCount = VIS
        RowCount = TOTAL
        def __init__(self): self.FirstVisibleRow = 0
        ColumnOrder = None
    grid = Grid()

    class S:
        def say(self, *_): pass
        def wait_ready(self): pass
        def find(self, *_a, **_k): return grid
        def status(self): return ("", "")
        def grid_row_count(self, g): return TOTAL
        def grid_cell_value(self, g, row, col):
            loaded = row < TOTAL and g.FirstVisibleRow <= row < g.FirstVisibleRow + VIS   # only the visible block has data
            if not loaded:
                return ""
            return {"BANFN": f"2000{row:06d}", "LIFNR": "4437", "EKGRP": "07", "MATNR": "Z1", "MENGE": "1"}.get(col, "")
    m = ps.Me5a.__new__(ps.Me5a)
    m.s, m.cfg, m.note = S(), Config(), lambda *_: None
    rows = m.read_rows()
    assert len(rows) == TOTAL and rows[-1].grid_row == TOTAL - 1


def test_me5a_list_loaded_in_packets_is_read_completely(monkeypatch):
    """RowCount first says 52 (rows loaded so far); every scroll to the bottom loads the next packet - 260 rows in all."""
    import repeat_po.po_screen as ps
    from repeat_po.config import Config
    monkeypatch.setattr(ps.time, "sleep", lambda *_: None)
    TOTAL, VIS, PACKET = 260, 26, 52

    class Grid:
        VisibleRowCount = VIS
        ColumnOrder = None
        def __init__(self): self.loaded, self._first = PACKET, 0
        @property
        def RowCount(self): return self.loaded
        @property
        def FirstVisibleRow(self): return self._first
        @FirstVisibleRow.setter
        def FirstVisibleRow(self, v):
            self._first = v
            if v + VIS >= self.loaded:                       # scrolled to the bottom of the loaded rows -> next packet
                self.loaded = min(self.loaded + PACKET, TOTAL)
    grid = Grid()

    class S:
        def say(self, *_): pass
        def wait_ready(self): pass
        def find(self, *_a, **_k): return grid
        def status(self): return ("", "")
        def grid_row_count(self, g): return g.RowCount
        def grid_cell_value(self, g, row, col):
            if not (row < g.loaded and g.FirstVisibleRow <= row < g.FirstVisibleRow + VIS):
                return ""
            return {"BANFN": f"2000{row:06d}", "LIFNR": "4437", "EKGRP": "07", "MATNR": "Z1", "MENGE": "1"}.get(col, "")
    m = ps.Me5a.__new__(ps.Me5a)
    m.s, m.cfg, m.note = S(), Config(), lambda *_: None
    rows = m.read_rows()
    assert len(rows) == TOTAL and rows[-1].grid_row == TOTAL - 1
