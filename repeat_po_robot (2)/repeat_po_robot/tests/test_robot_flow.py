"""
End-to-end run of tasks/repeat_po.robot against a FAKE SAP (no SAP GUI needed).

It proves the process logic of the TO-BE flowchart: grouping per vendor, exception / validation-error /
approval paths, the single retry, the "never retry after Save" rule, ME9F and the report.
It does NOT prove the SAP screen IDs - that needs a run against a real system in CHECK mode.
"""
import sys
from contextlib import contextmanager
from datetime import date
from pathlib import Path

import openpyxl
import pytest
import robot

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "libraries"))

import RepeatPOLibrary as lib                                          # noqa: E402
from repeat_po.po_screen import Me5a                                   # noqa: E402
from repeat_po.rules import PrRow                                      # noqa: E402
from repeat_po.sapgui import PODataError, SapError, SapTimeoutError    # noqa: E402

PRS = [
    PrRow("1000000001", "00010", desired_vendor="VEND_A"),
    PrRow("1000000001", "00020", desired_vendor="VEND_A"),
    PrRow("1000000002", "00010", desired_vendor="VEND_B"),     # check fails        -> VALIDATION_ERROR
    PrRow("1000000003", "00010", desired_vendor="VEND_C"),     # above threshold    -> APPROVAL_REQUIRED
    PrRow("1000000004", "00010", desired_vendor="VEND_D"),     # SAP error once     -> retried, CREATED
    PrRow("1000000005", "00010", desired_vendor="VEND_E"),     # timeout on Save    -> UNKNOWN, no retry
    PrRow("1000000006", "00010"),                              # no source of supply -> EXCEPTION
    PrRow("1000000008", "00010", desired_vendor="VEND_F"),     # SAP error twice    -> FAILED
]
CALLS: list = []


class FakeSap:
    def is_responding(self): return True
    def screenshot(self, path): return ""
    def screen_info(self): return "FAKE/0/0"
    def status(self): return "S", ""
    @contextmanager
    def long_wait(self, seconds): yield


class FakeMe5a:
    index = staticmethod(Me5a.index)
    def __init__(self, s, cfg, note): pass
    def open_and_filter(self): CALLS.append("ME5A")
    def read_rows(self): return PRS
    def _in_list(self): return False                     # the robot has left ME5A -> list is started again per PR
    def resolve_items(self, rows):
        return rows

    def _open_and_read(self, r):
        CALLS.append(("open_pr", r.pr_number))
        return [{"item": x.pr_item, "vendor": x.vendor, "matnr": x.material, "menge": x.quantity}
                for x in self.read_rows() if x.pr_number == r.pr_number and x.vendor], 0


class FakeMe21n:
    attempts: dict = {}
    po_counter = [4500000000]

    def __init__(self, s, cfg, note):
        self.cfg, self.vendor, self.n, self.nets = cfg, "", 0, {}

    def open(self): pass
    def set_doc_type(self): pass
    def set_vendor(self, v): self.vendor = v; CALLS.append(("vendor", v))
    def set_org_data(self, group=""): pass
    def verify_org_data(self): pass

    def add_pr_item(self, row, line):
        self.n += 1
        if self.vendor == "VEND_D":
            FakeMe21n.attempts["D"] = FakeMe21n.attempts.get("D", 0) + 1
            if FakeMe21n.attempts["D"] == 1:
                raise SapError("[PR item] SAP error: temporary lock")
        if self.vendor == "VEND_F":
            raise SapError("[PR item] SAP error: still locked")

    def set_price(self, row, line):
        from repeat_po.rules import net_price
        self.nets[row] = net_price(line.price(self.cfg.default_gross_price), line.discount_pct)
        return self.nets[row]

    def set_delivery_dates(self, count):
        from repeat_po.rules import delivery_dates
        return delivery_dates(count, start=date(2026, 12, 3))

    def read_net_price(self, row):
        return self.nets.get(row, 0.0)             # SAP shows what was typed (gross 100, 5% -> 95.00; rate 92.50); unpriced item = 0

    def check(self):
        if self.vendor == "VEND_B":
            raise PODataError("PO check failed: Plant missing in item 1")
        if any(i not in self.nets for i in range(self.n)):      # item 2+ without a price of its own: SAP's Check says so
            raise PODataError("PO check failed: Net price must be greater than 0")
        return ""

    def total_value(self, count): return 99999.0 if self.vendor == "VEND_C" else 500.0

    def save(self):
        if self.vendor == "VEND_E":
            raise SapTimeoutError("SAP timeout - no response after 30s")
        FakeMe21n.po_counter[0] += 1
        po = str(FakeMe21n.po_counter[0])
        CALLS.append(("saved", self.vendor, po))
        return po, f"Subcontract PO created under the number {po}"


class FakeMe9f:
    def __init__(self, s, cfg, note): pass
    def output(self, pos): CALLS.append(("ME9F", tuple(pos))); return "Output processed"


@pytest.fixture
def run_robot(tmp_path, monkeypatch):
    inp = tmp_path / "in.csv"
    inp.write_text("PR_NUMBER,PR_ITEM,GROSS_PRICE,DISCOUNT_PCT,NEGOTIATED_RATE\n"
                   "1000000001,10,100,5,\n1000000001,20,,,92.50\n1000000002,10,50,,\n1000000003,10,50,,\n"
                   "1000000004,10,50,,\n1000000005,10,50,,\n1000000006,10,50,,\n1000000007,10,50,,\n"
                   "1000000008,10,50,,\n", encoding="utf-8")
    for k, v in {"PO_MODE": "CREATE", "PO_OUTPUT_DIR": str(tmp_path / "out"), "PO_INPUT_DIR": str(tmp_path / "in"), "PO_APPROVAL_THRESHOLD": "10000",
                 "PO_SAP_HARD_RESTART": "false", "PO_STEP_DELAY": "0", "PO_STOP_AFTER": "",
                 "PO_APPROVAL_THRESHOLD": "10000", "PO_RUN_ME9F": "true", "PO_STOP_ON_ERROR": "false",
                 "PO_MAX_RETRIES": "1", "PO_MAX_POS": "0"}.items():
        monkeypatch.setenv(k, v)
    monkeypatch.setattr(lib, "connect_sap", lambda cfg: FakeSap())
    monkeypatch.setattr(lib, "close_sap", lambda s: None)
    monkeypatch.setattr(lib, "Me5a", FakeMe5a)
    monkeypatch.setattr(lib, "Me21n", FakeMe21n)
    monkeypatch.setattr(lib, "Me9f", FakeMe9f)
    monkeypatch.setattr(lib, "leave_transaction", lambda s: None)
    monkeypatch.setattr(lib.time, "sleep", lambda s: None)
    CALLS.clear()
    FakeMe21n.attempts.clear()
    FakeMe21n.po_counter[0] = 4500000000

    def _run():
        rc = robot.run(str(ROOT / "tasks" / "repeat_po.robot"), outputdir=str(tmp_path / "rb"),
                       variable=[f"INPUT_FILE:{inp}"], stdout=open(tmp_path / "stdout.txt", "w"), loglevel="INFO")
        ws = openpyxl.load_workbook(next((tmp_path / "out").glob("repeat_po_report_*.xlsx")))["PO creation report"]
        rows = list(ws.iter_rows(min_row=2, values_only=True))
        return rc, {(r[1], r[2]): r for r in rows}
    return _run


def test_full_flow(run_robot):
    rc, rows = run_robot()
    status = {k: v[4] for k, v in rows.items()}

    # one PO for vendor A with two items, net prices + sequential delivery dates recorded
    a1, a2 = rows[("1000000001", "10")], rows[("1000000001", "20")]
    assert a1[4] == a2[4] == "CREATED" and a1[5] == a2[5] == "4500000001"
    assert (a1[6], a2[6]) == (95.0, 92.5)
    assert (a1[7], a2[7]) == ("03.12.2026", "04.12.2026")

    assert status[("1000000002", "10")] == "VALIDATION_ERROR" and "Plant missing" in rows[("1000000002", "10")][9]
    assert status[("1000000003", "10")] == "APPROVAL_REQUIRED"
    assert status[("1000000004", "10")] == "CREATED"                 # first try failed, retry worked
    assert FakeMe21n.attempts["D"] == 2
    assert status[("1000000005", "10")] == "UNKNOWN"                 # timeout while saving
    assert status[("1000000006", "10")] == "EXCEPTION" and "Source of Supply missing" in rows[("1000000006", "10")][9]
    assert status[("1000000007", "10")] == "EXCEPTION" and "not found in ME5A" in rows[("1000000007", "10")][9]
    assert status[("1000000008", "10")] == "FAILED" and "failed again after 1 retry" in rows[("1000000008", "10")][9]

    saved = [c for c in CALLS if isinstance(c, tuple) and c[0] == "saved"]
    assert [c[1] for c in saved] == ["VEND_A", "VEND_D"]            # nothing saved for B, C, E, F
    assert ("ME9F", ("4500000001", "4500000002")) in CALLS
    assert rows[("1000000001", "10")][8].startswith("ME9F ok")


def test_check_mode_saves_nothing(run_robot, monkeypatch):
    monkeypatch.setenv("PO_MODE", "CHECK")
    rc, rows = run_robot()
    assert not [c for c in CALLS if isinstance(c, tuple) and c[0] == "saved"]
    assert rows[("1000000001", "10")][4] == "CHECKED"
    assert not any(isinstance(c, tuple) and c[0] == "ME9F" for c in CALLS)       # nothing created -> no output run


def test_no_excel_stop_after_delivery_date(run_robot, monkeypatch):
    monkeypatch.setenv("PO_STOP_AFTER", "DELIVERY_DATE")
    monkeypatch.setenv("PO_DEFAULT_GROSS_PRICE", "100")
    orig = lib.RepeatPOLibrary.read_buyer_input
    monkeypatch.setattr(lib.RepeatPOLibrary, "read_buyer_input", lambda self, path="": orig(self, ""))   # ignore the file
    lib.RepeatPOLibrary.read_buyer_input.robot_name = "Read Buyer Input File"
    checks = []
    monkeypatch.setattr(FakeMe21n, "check", lambda self: checks.append(1) or "")
    rc, rows = run_robot()
    assert rows[("1000000001", "00010")][4] == "CHECKED" and "Stopped after delivery dates" in rows[("1000000001", "00010")][9]
    assert rows[("1000000001", "00010")][7] == "03.12.2026"
    assert not checks and not [c for c in CALLS if isinstance(c, tuple) and c[0] == "saved"]



def test_no_excel_only_rows_with_vendor_and_items_in_order(run_robot, monkeypatch):
    extra = [PrRow("1000000001", "00030", desired_vendor="VEND_A"), PrRow("1000000001", "00005", desired_vendor="VEND_A")]
    monkeypatch.setattr(FakeMe5a, "read_rows", lambda self: PRS + extra)
    monkeypatch.setenv("PO_STOP_AFTER", "DELIVERY_DATE")
    orig = lib.RepeatPOLibrary.read_buyer_input
    monkeypatch.setattr(lib.RepeatPOLibrary, "read_buyer_input", lambda self, path="": orig(self, ""))
    lib.RepeatPOLibrary.read_buyer_input.robot_name = "Read Buyer Input File"
    added = []
    monkeypatch.setattr(FakeMe21n, "add_pr_item", lambda self, row, line: added.append((self.vendor, row, line.pr_number, line.pr_item)))
    rc, rows = run_robot()
    assert ("1000000006", "00010") not in rows                         # no vendor code -> not touched, not in report
    assert [a[1:] for a in added if a[0] == "VEND_A"] == [(0, "1000000001", "00005"), (1, "1000000001", "00010"),
                                                         (2, "1000000001", "00020"), (3, "1000000001", "00030")]


def test_stops_after_three_failures_in_a_row(run_robot, monkeypatch):
    monkeypatch.setattr(FakeMe21n, "add_pr_item", lambda self, row, line: (_ for _ in ()).throw(SapError("field not found")))
    rc, rows = run_robot()
    failed = [r for r in rows.values() if r[4] == "FAILED"]
    assert {r[3] for r in failed} == {"VEND_A", "VEND_B", "VEND_C"}   # 3 POs (4 PR lines), then the run stopped
    assert not [c for c in CALLS if isinstance(c, tuple) and c[0] == "saved"]


def test_me5a_item_column_detection():
    assert Me5a._item_column(["BANFN", "BNFPO", "LIFNR"], {}) == "BNFPO"
    assert Me5a._item_column(["BANFN", "ZITEM", "EBELP"], {"ZITEM": "Requisn Item", "EBELP": "Item"}) == "ZITEM"
    assert Me5a._item_column([], {}) == "BNFPO"


def test_stop_after_pr_items_enters_no_prices(run_robot, monkeypatch):
    monkeypatch.setenv("PO_STOP_AFTER", "PR_ITEMS")
    prices = []
    monkeypatch.setattr(FakeMe21n, "set_price", lambda self, row, line: prices.append(row) or 1.0)
    rc, rows = run_robot()
    assert rows[("1000000001", "10")][4] == "CHECKED" and "Stopped after PR items" in rows[("1000000001", "10")][9]
    assert not prices and not [c for c in CALLS if isinstance(c, tuple) and c[0] == "saved"]


def test_sap_list_mode_goes_pr_by_pr(run_robot, monkeypatch):
    """Open PR 1 -> its PO in ME21N -> next PR ... (not: open every PR first and create the POs afterwards)."""
    monkeypatch.setenv("PO_STOP_AFTER", "PR_ITEMS")
    orig = lib.RepeatPOLibrary.read_buyer_input
    monkeypatch.setattr(lib.RepeatPOLibrary, "read_buyer_input", lambda self, path="": orig(self, ""))
    lib.RepeatPOLibrary.read_buyer_input.robot_name = "Read Buyer Input File"
    rc, rows = run_robot()
    seq = [c for c in CALLS if isinstance(c, tuple) and c[0] in ("open_pr", "vendor")]
    assert seq[:4] == [("open_pr", "1000000001"), ("vendor", "VEND_A"), ("open_pr", "1000000002"), ("vendor", "VEND_B")]
    assert ("open_pr", "1000000006") not in seq                     # PR 6 has no vendor -> never opened
    assert CALLS.count("ME5A") >= 1


def test_stops_at_first_error_without_retry(run_robot, monkeypatch):
    monkeypatch.setenv("PO_STOP_ON_ERROR", "true")
    monkeypatch.setenv("PO_MAX_RETRIES", "0")
    monkeypatch.setattr(FakeMe21n, "add_pr_item", lambda self, row, line: (_ for _ in ()).throw(SapError("boom")))
    rc, rows = run_robot()
    failed = [r for r in rows.values() if r[4] == "FAILED"]
    assert {r[1] for r in failed} == {"1000000001"} and not [r for r in rows.values() if r[4] in ("CREATED", "CHECKED")]   # nothing after it
    assert all("boom" in r[9] and "retry" not in r[9] for r in failed)             # no second try


def test_only_items_of_the_clicked_vendor_go_into_the_po(run_robot, monkeypatch):
    rows = [PrRow("1000000001", "", desired_vendor="VEND_A", purch_group="19"),
            PrRow("1000000001", "", desired_vendor="VEND_B", purch_group="19"),
            PrRow("1000000001", "", desired_vendor="VEND_A", purch_group="19")]
    display = [{"item": "1", "vendor": "VEND_A"}, {"item": "2", "vendor": "VEND_B"}, {"item": "3", "vendor": "VEND_A"}]
    monkeypatch.setattr(FakeMe5a, "read_rows", lambda self: rows)
    monkeypatch.setattr(FakeMe5a, "_open_and_read", lambda self, r: (CALLS.append(("open_pr", r.pr_number, r.vendor)) or display, 0))
    monkeypatch.setenv("PO_STOP_AFTER", "DELIVERY_DATE")
    orig = lib.RepeatPOLibrary.read_buyer_input
    monkeypatch.setattr(lib.RepeatPOLibrary, "read_buyer_input", lambda self, path="": orig(self, ""))
    lib.RepeatPOLibrary.read_buyer_input.robot_name = "Read Buyer Input File"
    added = []
    monkeypatch.setattr(FakeMe21n, "add_pr_item", lambda self, row, line: added.append((self.vendor, row, line.pr_item)))
    run_robot()
    assert [c for c in CALLS if isinstance(c, tuple) and c[0] == "open_pr"] == [
        ("open_pr", "1000000001", "VEND_A"), ("open_pr", "1000000001", "VEND_B")]     # one click per vendor line
    assert added == [("VEND_A", 0, "1"), ("VEND_A", 1, "3"), ("VEND_B", 0, "2")]       # only that vendor's items


def test_po_limit_stops_cleanly_after_first_saved_po(run_robot, monkeypatch):
    monkeypatch.setenv("PO_MAX_POS", "1")
    rc, rows = run_robot()
    created = {r[5] for r in rows.values() if r[4] == "CREATED"}
    assert rc == 0 and len(created) == 1                      # one PO saved, run ended normally, rest untouched


def test_vendor_missing_in_vendor_master_is_exception_and_run_goes_on(run_robot, monkeypatch):
    from repeat_po.sapgui import PODataError
    orig_check = FakeMe21n.check
    def check(self):
        if self.vendor == "VEND_A":
            raise PODataError("PO check failed: Enter tax code")          # SAP asks for a tax code
        return orig_check(self)
    monkeypatch.setattr(FakeMe21n, "check", check)
    monkeypatch.setenv("PO_STOP_ON_ERROR", "true")                       # stop-on-error must NOT stop for an EXCEPTION
    monkeypatch.setenv("PO_VENDOR_MASTER_FILE", "no_such_master.csv")
    rc, rows = run_robot()
    a = [r for r in rows.values() if r[3] == "VEND_A"]
    assert a and all(r[4] == "EXCEPTION" and "Tax code needed" in r[9] or "vendor master" in r[9] for r in a)
    assert any(r[3] != "VEND_A" for r in rows.values())                  # the run went on with the next PO


def test_tax_is_entered_for_the_item_right_after_its_price():
    from types import SimpleNamespace
    filled = []
    me = SimpleNamespace(s=SimpleNamespace(status=lambda: ("E", "Enter Tax code")),
                         fill_tax_code_row=lambda row, code: filled.append((row, code)))
    stub = SimpleNamespace(cfg=SimpleNamespace(tax_mode="ON_ERROR"), me21n=me, _decide_tax_code=lambda why: "9A")
    lib.RepeatPOLibrary._tax_if_asked(stub, 1)
    assert filled == [(1, "9A")]
    me.s.status = lambda: ("S", "Item 1 changed")                 # no tax message -> nothing entered
    lib.RepeatPOLibrary._tax_if_asked(stub, 0)
    assert filled == [(1, "9A")]
