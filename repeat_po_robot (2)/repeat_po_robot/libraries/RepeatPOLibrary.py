"""
Robot Framework keyword library for the KTFL Repeat PO robot (PR -> PO).

Used by tasks/repeat_po.robot. One keyword = one business step of the TO-BE flowchart, so the
Robot log shows exactly where a PR stopped.

Error handling (TO-BE decisions):
    Source of Supply missing / PR not in ME5A   -> EXCEPTION         PR skipped, Buyer notified
    ME21N check / data problem                  -> VALIDATION_ERROR  PO discarded, Buyer notified, never retried
    PO value above PO_APPROVAL_THRESHOLD        -> APPROVAL_REQUIRED PO discarded (not saved), Buyer notified
    SAP / technical error before Save           -> retried once, then FAILED
    Error while saving                          -> UNKNOWN           PO may exist - check ME23N, never retried
"""
from __future__ import annotations

import functools
import sys
import time
import traceback
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from robot.api import logger                                  # noqa: E402
from robot.api.deco import keyword, library                   # noqa: E402

from repeat_po import report as rpt                           # noqa: E402
from repeat_po.runlog import RunLog, mirror_console            # noqa: E402
from repeat_po.config import load_config                      # noqa: E402
from repeat_po.input_reader import PoLine, norm_item, norm_pr, read_input   # noqa: E402
from repeat_po.vendor_master import load_vendor_master, tax_code_for               # noqa: E402
from repeat_po.buyers import load_buyers, norm_group               # noqa: E402
from repeat_po.logon import close_sap, close_second_session, connect_sap, open_second_session            # noqa: E402
from repeat_po.po_screen import Me21n, Me5a, Me9f, leave_transaction       # noqa: E402
from repeat_po.rules import (PrRow, approval_required, group_for_po, net_price,    # noqa: E402
                             source_of_supply_error)
from repeat_po.sapgui import (POException, PODataError, SapError, SapTimeoutError, SapWatchdog,   # noqa: E402
                              dismiss_crash_dialogs, kill_sap, sap_not_responding)


def _track(fn):
    """Remember what kind of error a keyword raised, so the failure can be classified."""
    @functools.wraps(fn)
    def wrapper(self, *a, **kw):
        try:
            return fn(self, *a, **kw)
        except POException:
            self._error_kind = "EXCEPTION"
            raise
        except PODataError:
            self._error_kind = "DATA"
            raise
        except SapError as exc:
            if self._error_kind != "SAVE":
                self._error_kind = "SAP"
            if isinstance(exc, SapTimeoutError):
                self._sap_timeout = True
            raise
        except Exception as exc:
            if self._error_kind != "SAVE":
                self._error_kind = "TECH"
            logger.debug(traceback.format_exc())
            if type(exc).__name__ == "com_error":
                last = list(self._notes[-4:])
                raise SapError(f"Step '{fn.__name__.replace('_', ' ')}': SAP rejected a call "
                               f"({exc}). Last actions: {' | '.join(last) or 'n/a'}") from exc
            raise
    return wrapper


@library(scope="SUITE", auto_keywords=False, listener="SELF")
class RepeatPOLibrary:
    ROBOT_LISTENER_API_VERSION = 3

    def end_test(self, data, result):                       # the task line Robot prints at the end -> also in the run log
        rl = getattr(self, "runlog", None)
        if rl is not None:
            rl.write(f"{result.name} | {result.status}" + (f" | {result.message}" if result.message else ""))

    def __init__(self):
        self.cfg = None
        self.sap = None
        self._sap2 = None                   # second SAP window for ME21N
        self._sap2_failed = False
        self.me5a = self.me21n = self.me9f = None
        self.lines: list[PoLine] = []
        self.pr_index: dict = {}
        self.results: list[rpt.Result] = []
        self._notes: list[str] = []
        self._error_kind = ""
        self._sap_timeout = False
        self._saved = False
        self._cur_results: list[rpt.Result] = []
        self._watchdog = None
        self._approval_msg = ""
        self._from_sap = False
        self._fail_streak = 0
        self._po_vendor, self._pairs_now = "", []
        self._stop_requested = False        # PO_STOP_ON_ERROR: first error stops the run, SAP screen is left as it is
        self._pr_todo: list[str] = []
        self._pr_group: dict[str, str] = {}   # PR number -> purchasing group (to find the Buyer)
        self._seq = 1                       # running number of a PR line in the report (row 1 = header)

    # ================================================================ setup
    @keyword("Initialize Repeat PO Robot")
    def initialize(self):
        self.cfg = load_config()
        c = self.cfg
        self.runlog = RunLog(c.log_dir, c.log_keep_days)         # the cmd window text is kept in a file too
        self.runlog.open()
        mirror_console(logger, self.runlog)
        logger.info(f"Run log file: {self.runlog.path}", also_console=True)
        logger.info(f"Repeat PO | mode {c.mode} | doc type '{c.po_doc_type}' | purch org {c.po_purch_org} | "
                    f"groups {len(c.purchasing_group_list)} ({c.purchasing_groups}) | material {c.material_filter} | input {c.input_file or '-'}",
                    also_console=True)
        if c.mode == "CREATE":
            logger.warn("PO_MODE=CREATE - purchase orders WILL be saved in SAP")

    @keyword("Read Buyer Input File")
    def read_buyer_input(self, path: str = ""):
        """TO-BE step 1. Raises PODataError (run stops, nothing touched in SAP) when the file is missing / invalid."""
        if not (path or self.cfg.input_file).strip():
            # no Excel: every released PR of the purchasing groups (07/33/19) comes straight from ME5A
            self.lines, self._from_sap = [], True
            logger.info(f"No input file - all PR lines of {len(self.cfg.purchasing_group_list)} purchasing group(s) from ME5A "
                        "(price = PO_DEFAULT_GROSS_PRICE, no discount)", also_console=True)
            return 0
        self._from_sap = False
        self.lines = read_input(path or self.cfg.input_file, self.cfg.input_sheet)
        if len(self.lines) > self.cfg.batch_limit:
            raise PODataError(f"Input file has {len(self.lines)} lines, PO_BATCH_LIMIT is {self.cfg.batch_limit}")
        logger.info(f"Input file: {len(self.lines)} PR line(s)", also_console=True)
        return len(self.lines)

    @keyword("Connect To SAP")
    @_track
    def connect_to_sap(self):
        self.sap = connect_sap(self.cfg)
        self.sap.say = self._say
        self._start_watchdog()
        logger.info(f"SAP session ready ({self.sap.screen_info()})", also_console=True)

    def _po(self):
        """SAP window for ME21N: a second window (as in the recording) so the ME5A list stays open in the first.
        Falls back to the first window when no second one can be opened."""
        if self._sap2 is None and self.cfg.new_session and not self._sap2_failed and self.sap is not None:
            try:
                self._sap2 = open_second_session(self.sap)
                logger.info("ME21N runs in a second SAP window", also_console=True)
            except Exception as exc:
                self._sap2_failed = True
                logger.warn(f"Second SAP window not possible ({exc}) - ME21N will use the first window")
        return self._sap2 or self.sap

    def _start_watchdog(self):
        if not self.cfg.sap_hard_restart:
            return
        if self._watchdog is not None and self._watchdog.is_alive():
            return

        def killed():
            self._sap_timeout = True
            logger.warn("SAP was 'Not Responding' - ended by the watchdog; recovery follows")
        self._watchdog = SapWatchdog(limit=self.cfg.sap_kill_seconds, on_kill=killed)
        self._watchdog.start()

    # ================================================================ ME5A  (TO-BE steps 2-4)
    @keyword("Load PR List From SAP")
    @_track
    def load_pr_list(self):
        """ME5A: material / purchasing-group filter, released PRs only, read the ALV grid."""
        self.me5a = Me5a(self.sap, self.cfg, self._note)
        self.me5a.open_and_filter()
        rows = self.me5a.read_rows()
        self._pr_group = {norm_pr(r.pr_number): r.purch_group for r in rows}
        if self._from_sap:
            # no Excel: every PR that has a vendor code in 'Desired Vendor' is handled ONE BY ONE later
            # (open the PR -> read items + vendor -> ME21N -> back to the list -> next PR)
            seen: set[tuple[str, str]] = set()
            self._pr_todo = []
            for r in rows:                                      # list order: first vendor row on top first
                key = (norm_pr(r.pr_number), r.vendor.strip().lstrip("0"))
                if r.vendor and key not in seen:                # one visit per PR + vendor code (that row is clicked)
                    seen.add(key)
                    self._pr_todo.append(f"{r.pr_number}|{r.vendor.strip()}")
            ignored = sum(1 for r in rows if not r.vendor)
            logger.info(f"ME5A: {len(rows)} line(s), {ignored} without vendor code (ignored) -> "
                        f"{len(self._pr_todo)} PR / vendor line(s) to process", also_console=True)
            if len(self._pr_todo) > self.cfg.batch_limit:
                raise PODataError(f"{len(self._pr_todo)} PRs in the list, PO_BATCH_LIMIT is {self.cfg.batch_limit}")
            if self.cfg.default_gross_price <= 0:
                raise PODataError("No input file and PO_DEFAULT_GROSS_PRICE is 0 - set a price (AS-IS used 100) in .env")
            return len(self._pr_todo)
        rows = self.me5a.resolve_items(rows)      # Excel mode: open the vendor lines once to read the item numbers
        self.pr_index = Me5a.index(rows)
        logger.info(f"ME5A: {len(rows)} open PR line(s)", also_console=True)
        return len(rows)

    @keyword("Use SAP List Mode")
    def use_sap_list_mode(self) -> bool:
        """True when there is no input file: the PRs come from the ME5A list, one PR after the other."""
        return self._from_sap

    @keyword("Get PR Numbers")
    def get_pr_numbers(self):
        return list(self._pr_todo)

    @keyword("Open PR And Read Items")
    @_track
    def open_pr_and_read_items(self, token):
        """One list line (PR + vendor, token 'PR|vendor'): ME5A list (started again when the robot is not on it),
        double-click the line of this vendor, read the PR items from the PR display, F3 back. ONLY the items with this
        vendor code are used - other vendors of the same PR have their own list lines. Returns
        {vendor: [(PoLine, PrRow), ...]} = the PO for this vendor, items in item order."""
        pr_number, _, want = str(token).partition("|")
        want_key = want.strip().lstrip("0")
        me5a = self.me5a
        if not me5a._in_list():
            leave_transaction(self.sap)
            me5a.open_and_filter()
        pr_rows = [r for r in me5a.read_rows() if norm_pr(r.pr_number) == norm_pr(pr_number)]
        vendor_rows = [r for r in pr_rows if r.vendor and (not want_key or r.vendor.strip().lstrip("0") == want_key)]
        if not vendor_rows:
            raise PODataError(f"PR {pr_number} has no list line with Desired Vendor {want} any more "
                              f"(already processed or changed meanwhile)")
        first = vendor_rows[0]
        info, _cur = me5a._open_and_read(first)
        info = [i for i in info if str(i.get("item", "")).strip()]
        if not info:
            raise SapError(f"PR {pr_number}: no items found in the PR display")
        logger.info(f"PR {pr_number} display: {[(i['item'], i.get('vendor', '')) for i in info]} "
                    f"(item, desired vendor) -> using only vendor {first.vendor}", also_console=True)
        items: list[PrRow] = []
        if any(str(i.get("vendor", "")).strip() for i in info):
            # the PR display has the Desired Vendor column: only the items of THIS vendor code
            for i in info:
                if str(i.get("vendor", "")).strip().lstrip("0") != first.vendor.strip().lstrip("0"):
                    continue
                items.append(PrRow(pr_number=first.pr_number, pr_item=i["item"], desired_vendor=first.desired_vendor,
                                   fixed_vendor=first.fixed_vendor, purch_group=first.purch_group,
                                   material=i.get("matnr", ""), quantity=i.get("menge", 0.0), grid_row=first.grid_row))
        else:
            others = {r.vendor.strip().lstrip("0") for r in pr_rows if r.vendor} - {first.vendor.strip().lstrip("0")}
            if others:
                raise PODataError(f"PR {pr_number} has several vendors {sorted(others | {want_key})} but the PR display "
                                  f"shows no Desired Vendor column - cannot tell which item belongs to which vendor")
            for i in info:
                items.append(PrRow(pr_number=first.pr_number, pr_item=i["item"], desired_vendor=first.desired_vendor,
                                   fixed_vendor=first.fixed_vendor, purch_group=first.purch_group,
                                   material=i.get("matnr", ""), quantity=i.get("menge", 0.0), grid_row=first.grid_row))
        if not items:
            raise PODataError(f"PR {pr_number}: no item with desired vendor {first.vendor} in the PR display")
        items.sort(key=lambda r: norm_item(r.pr_item).zfill(5))
        pairs = []
        for r in items:
            self._seq += 1
            pairs.append((PoLine(pr_number=r.pr_number, pr_item=r.pr_item, row_no=self._seq), r))
        groups = group_for_po(pairs)
        logger.info(f"PR {pr_number}: {len(pairs)} item(s) -> {len(groups)} PO(s): "
                    f"{{{', '.join(f'{k}: {[l.pr_item for l, _ in v]}' for k, v in groups.items())}}}", also_console=True)
        return groups

    @keyword("Record PR Failure")
    def record_pr_failure(self, token, error):
        """The PR could not even be opened / read. Data problem -> EXCEPTION, SAP problem -> FAILED. Run goes on."""
        status = rpt.EXCEPTION if self._error_kind == "DATA" else rpt.FAILED
        pr_number, _, vend = str(token).partition("|")
        self._seq += 1
        self.results.append(rpt.Result(row_no=self._seq, pr_number=pr_number, pr_item="", vendor=vend, status=status,
                                       message=str(error)))
        self._fail_streak = self._fail_streak + 1 if status == rpt.FAILED else self._fail_streak
        logger.warn(f"PR {pr_number}: {status} - {error}")
        self._error_kind = ""
        self._flag_stop(status)
        if self._stop_requested:
            return status                                      # leave the SAP screen as it is
        try:
            if not (self.me5a is not None and self.me5a._in_list()):     # stay on the ME5A list when it is open
                leave_transaction(self.sap)
        except Exception as exc:
            logger.warn(f"Could not leave the screen after the failure: {exc}")
        return status

    @keyword("Match Input With PR List")
    def match_input(self):
        """TO-BE decision 'Source of Supply available?'. Lines without one are logged as EXCEPTION and skipped.
        Returns {vendor: [(PoLine, PrRow), ...]} - one PO per vendor."""
        ok_pairs = []
        for line in self.lines:
            pr: PrRow | None = self.pr_index.get((norm_pr(line.pr_number), norm_item(line.pr_item)))
            err = source_of_supply_error(pr)
            if err:
                self._add_result(line, rpt.EXCEPTION, err, vendor=pr.vendor if pr else "")
                logger.warn(f"PR {line.pr_number}/{line.pr_item}: {err} -> skipped, Buyer will be notified")
                continue
            ok_pairs.append((line, pr))
        groups = group_for_po(ok_pairs)
        logger.info(f"{len(ok_pairs)} PR line(s) ready -> {len(groups)} PO(s) (one per vendor); "
                    f"{len(self.lines) - len(ok_pairs)} exception(s)", also_console=True)
        return groups

    # ================================================================ ME21N  (TO-BE steps 6-13)
    @keyword("Start PO")
    def start_po(self, vendor, pairs):
        """Reset the per-PO state before the steps run."""
        self._error_kind = ""
        self._sap_timeout = False
        self._saved = False
        self._notes = []
        self._cur_results = []
        for line, pr in pairs:
            self._cur_results.append(rpt.Result(row_no=line.row_no, pr_number=line.pr_number,
                                                pr_item=line.pr_item, vendor=pr.vendor, purch_group=pr.purch_group))
        self.me21n = Me21n(self._po(), self.cfg, self._note)
        logger.info(f"=== PO for vendor {vendor}: {len(pairs)} item(s) "
                    f"{[f'{l.pr_number}/{l.pr_item}' for l, _ in pairs]} ===", also_console=True)

    @keyword("Open ME21N And Set Header")
    @_track
    def open_and_header(self, vendor, pairs):
        """Steps 6-7: ME21N, document type Subcontract PO - Local, vendor, purchasing organisation."""
        self.me21n.open()
        self.me21n.set_doc_type()
        first = pairs[0][1]                                  # PrRow: the real vendor code (Desired Vendor)
        self._po_vendor, self._pairs_now = first.vendor, pairs
        self.me21n.set_vendor(first.vendor)
        self.me21n.set_org_data()

    @keyword("Add PR Items")
    @_track
    def add_pr_items(self, pairs):
        """Steps 8-9: PR number + item serial per row, then verify purchasing org / group."""
        for i, (line, _pr) in enumerate(pairs):
            self.me21n.add_pr_item(i, line)
        try:
            self.me21n.verify_org_data()
        except PODataError:
            raise
        except SapError as exc:                      # header tab not reachable now: the check is informative only
            logger.warn(f"Purchasing org / group check skipped: {exc}")

    @keyword("Enter Prices And Delivery Dates")
    @_track
    def prices_and_dates(self, pairs):
        """Steps 10-11: gross price / discount / negotiated rate from the input file, sequential delivery dates.
        The net price SAP shows is compared with gross x (1 - discount)."""
        # As done by hand: item 1 price -> its tax code (SAP will not leave an item with an open error) -> item 2 price ->
        # its tax code ... then the delivery dates of every line.
        expected = []
        for i, (line, _pr) in enumerate(pairs):
            expected.append(self.me21n.set_price(i, line))
            self._tax_if_asked(i)
        dates = self.me21n.set_delivery_dates(len(pairs))
        for i, (line, _pr) in enumerate(pairs):
            try:
                got = self.me21n.read_net_price(i)
            except SapError as exc:                  # price column not shown in the item grid: nothing to compare
                logger.warn(f"Net price check skipped: {exc}")
                got = expected[i]
            if abs(got - expected[i]) > 0.01 and got <= 0:        # 0.00 = pricing not finished yet (tax code, item 2 ...)
                logger.info(f"item {i + 1}: net price {got:,.2f} (expected {expected[i]:,.2f}) - SAP's Check decides",
                            also_console=True)
            elif abs(got - expected[i]) > 0.01:                   # a real, different amount
                raise PODataError(f"Net price of item {i + 1} (PR {line.pr_number}/{line.pr_item}) is {got:,.2f} in SAP, "
                                  f"expected {expected[i]:,.2f} (gross {line.price(self.cfg.default_gross_price):,.2f}, "
                                  f"discount {line.discount_pct}%)")
            r = self._cur_results[i]
            r.net_price = got
            r.delivery_date = dates[i].strftime("%d.%m.%Y")

    @keyword("Stop After Step")
    @_track
    def stop_after_step(self, step) -> bool:
        """PO_STOP_AFTER=PR_ITEMS / DELIVERY_DATE: ME21N is left right after that step (nothing checked / saved)."""
        if self.cfg.stop_after != step:
            return False
        label = {"PR_ITEMS": "PR items", "DELIVERY_DATE": "delivery dates"}.get(step, step)
        self._shot(f"after_{step.lower()}")
        leave_transaction(self._po())
        self._finish_current(rpt.CHECKED, f"Stopped after {label} (PO_STOP_AFTER={step}) - not checked, not saved")
        return True

    @keyword("Check PO")
    @_track
    def check_po(self):
        """Step 12: Check icon. 'Validation successful?' NO -> PODataError -> VALIDATION_ERROR.
        SAP asks for a tax code -> from the vendor master; SAP says an item has no price -> that item gets its price."""
        tax_rounds = price_rounds = 0
        txt = ""
        for _ in range(6):
            try:
                txt = self.me21n.check()
                break
            except PODataError as exc:
                low = str(exc).lower()
                if "tax" in low and self.cfg.tax_mode != "OFF" and tax_rounds < 3:
                    tax_rounds += 1
                    self._fill_tax(exc)
                elif ("net price" in low or "greater than 0" in low) and price_rounds < 3:
                    price_rounds += 1
                    self._price_missing_items(exc)
                else:
                    raise
        else:
            raise PODataError("PO check still failing after the tax code / price corrections")
        logger.info(f"PO check OK {('- ' + txt) if txt else ''}", also_console=True)

    def _price_missing_items(self, check_error) -> None:
        """Items 2+ whose net price is still 0: give them their price (the detail pane is switched to the item)."""
        logger.info(f"SAP asks for a price ({str(check_error)[:80]}) -> pricing the items without one", also_console=True)
        for i, (line, _pr) in enumerate(self._pairs_now):
            try:
                got = self.me21n.read_net_price(i)
            except SapError:
                got = 0.0
            if got <= 0:
                self.me21n.set_price(i, line)
                self._cur_results[i].net_price = net_price(line.price(self.cfg.default_gross_price), line.discount_pct)

    def _decide_tax_code(self, why_asked) -> str:
        c = self.cfg
        master = load_vendor_master(c.input_path(c.vendor_master_file))
        if not master:
            raise POException(f"{why_asked} - and the vendor master file ({c.input_path(c.vendor_master_file)}) "
                              f"is missing / empty")
        try:
            code, why = tax_code_for(self._po_vendor, master, c.tax_code_in_state, c.tax_code_out_state,
                                     c.tax_code_foreign, c.home_state_code)
        except LookupError as exc:                           # vendor not in the vendor master -> EXCEPTION, next PR
            raise POException(f"Tax code needed but not decided: {exc}")
        logger.info(f"SAP asks for a tax code -> vendor {self._po_vendor}: {code} ({why})", also_console=True)
        return code

    def _tax_if_asked(self, row: int) -> None:
        """Right after an item's price: when SAP's status line asks for a tax code, enter it for THAT item."""
        if self.cfg.tax_mode == "OFF":
            return
        sap = getattr(self.me21n, "s", None)
        if sap is None or not hasattr(sap, "status"):
            return
        try:
            _mt, txt = sap.status()
        except Exception:
            return
        if "tax" in str(txt or "").lower():
            code = self._decide_tax_code(txt)
            self.me21n.fill_tax_code_row(row, code)

    def _fill_tax(self, check_error) -> None:
        code = self._decide_tax_code(check_error)
        n = self.me21n.fill_tax_codes(len(self._pairs_now), code)
        logger.info(f"tax code {code} entered for {n} item(s), PO check again", also_console=True)

    @keyword("PO Needs Approval")
    @_track
    def po_needs_approval(self, pairs) -> bool:
        """TO-BE note 5: PO value above PO_APPROVAL_THRESHOLD -> the robot does not save it."""
        total = self.me21n.total_value(len(pairs))
        needs = approval_required(total, self.cfg.approval_threshold)
        self._approval_msg = (f"PO value {total:,.2f} is above PO_APPROVAL_THRESHOLD "
                              f"{self.cfg.approval_threshold:,.2f} - needs approval, not saved")
        return needs

    @keyword("Complete PO")
    @_track
    def complete_po(self):
        """CHECK -> discard without saving.  CREATE -> Save (step 13) and capture the PO number."""
        if self.cfg.mode == "CHECK":
            self._shot("checked")
            leave_transaction(self._po())
            self._finish_current(rpt.CHECKED, "Filled and validated in ME21N - not saved (CHECK mode)")
            return "CHECKED"
        self._shot("before_save")
        self._error_kind = "SAVE"                              # from here an error may mean "saved?"
        try:
            with self._po().long_wait(self.cfg.save_wait_timeout):
                po, txt = self.me21n.save()
        except SapTimeoutError:
            self._error_kind = "SAVE"
            raise
        except SapError:
            self._error_kind = "SAP"                           # SAP explicitly refused -> nothing saved
            raise
        if not po:
            self._error_kind = "SAVE"
            raise SapError(f"No PO number after Save: '{txt}' - check ME23N / ME2L before re-running")
        self._saved = True
        self._error_kind = ""
        self._finish_current(rpt.CREATED, txt, po_number=po)
        logger.info(f"PO {po} created: {txt}", also_console=True)
        return po

    @keyword("Is PO Saved")
    def is_saved(self) -> bool:
        return self._saved

    # ---------------------------------------------------------------- failure handling
    @keyword("Should Retry PO")
    def should_retry(self, error):
        """True when the PO failed with a SAP / technical error BEFORE saving and may be tried once more."""
        kind = self._error_kind or "TECH"
        ok = self.cfg.max_retries > 0 and not self.cfg.stop_on_error and kind in ("SAP", "TECH") and not self._saved
        if ok and (self._sap_timeout or self.sap is None or not self.sap.is_responding()):
            ok = self.recover_sap(f"timeout: {error}")
        logger.info(f"first try failed ({kind}: {error}) -> {'retrying once' if ok else 'no retry'}", also_console=True)
        return ok

    @keyword("Prepare Retry")
    def prepare_retry(self):
        self._shot("first_try_error")
        self._error_kind = ""
        self._notes = []
        try:
            leave_transaction(self._po())
        except Exception as exc:
            logger.warn(f"Reset before retry failed: {exc}")
        logger.info("=== RETRY 1/1 ===", also_console=True)

    @keyword("Record PO Failure")
    def record_failure(self, error, retried=False):
        """Classify the error and write it to every PR line of the PO. Buyer notification = the report."""
        kind = self._error_kind or "TECH"
        status = {"DATA": rpt.VALIDATION_ERROR, "EXCEPTION": rpt.EXCEPTION, "SAVE": rpt.UNKNOWN}.get(kind, rpt.FAILED)
        msg = str(error) + (" [failed again after 1 retry]" if str(retried).lower() in ("true", "1", "yes") else "")
        self._shot("error")
        self._finish_current(status, msg, soft=(kind == "EXCEPTION"))
        logger.warn(f"{status} - {msg}")
        if status != rpt.UNKNOWN and self.sap is not None and not self._stop_requested:
            try:
                leave_transaction(self._po())
            except Exception as exc:
                logger.warn(f"Could not leave ME21N after the failure: {exc}")
        return status

    @keyword("PO Limit Reached")
    def po_limit_reached(self) -> bool:
        """PO_MAX_POS > 0: True once that many POs were saved - the run ends normally (first real test: 1 PO)."""
        n = len({r.po_number for r in self.results if r.status == rpt.CREATED and r.po_number})
        if self.cfg.max_pos > 0 and n >= self.cfg.max_pos:
            logger.info(f"PO_MAX_POS={self.cfg.max_pos} reached ({n} PO saved) - run ends here, the rest is not touched",
                        also_console=True)
            return True
        return False

    @keyword("Too Many Failures")
    def too_many_failures(self) -> bool:
        """True after PO_MAX_CONSECUTIVE_FAILURES SAP/technical failures in a row - the same error would hit every PO."""
        if self._stop_requested:
            last = self.results[-1] if self.results else None
            logger.error("STOPPED at the first error (PO_STOP_ON_ERROR=true): "
                         f"PR {last.pr_number if last else ''} [{last.status if last else ''}] "
                         f"{last.message if last else ''}")
            return True
        limit = self.cfg.max_consecutive_failures
        bad = limit > 0 and self._fail_streak >= limit
        if bad:
            logger.error(f"{self._fail_streak} POs failed in a row - stopping. Last error: "
                         f"{self.results[-1].message if self.results else ''}")
        return bad

    @keyword("Discard PO For Approval")
    def discard_for_approval(self):
        """Leave ME21N without saving; every PR line of the PO is recorded as APPROVAL_REQUIRED."""
        try:
            leave_transaction(self._po())
        finally:
            self._finish_current(rpt.APPROVAL_REQUIRED, self._approval_msg)
        logger.warn(f"{rpt.APPROVAL_REQUIRED} - {self._approval_msg}")

    # ================================================================ ME9F  (TO-BE step 14)
    @keyword("Run ME9F For Created POs")
    @_track
    def run_me9f(self):
        """Output of every PO created in this run. A failure here NEVER changes the PO status (it exists)."""
        pos = sorted({r.po_number for r in self.results if r.status == rpt.CREATED and r.po_number})
        if not pos or not self.cfg.run_me9f:
            return "skipped"
        try:
            txt = Me9f(self.sap, self.cfg, self._note).output(pos)
            status = f"ME9F ok: {txt}"
        except Exception as exc:
            status = f"ME9F failed: {exc}"
            logger.warn(f"{status} - POs {pos} exist, process the output manually in ME9F")
            self._shot("me9f_error")
        for r in self.results:
            if r.po_number in pos:
                r.output_status = status
        logger.info(status, also_console=True)
        return status

    # ================================================================ SAP recovery
    def recover_sap(self, reason: str = "") -> bool:
        """Close the session the robot opened, start a fresh one and check that SAP answers. Two attempts."""
        logger.warn(f"SAP RECOVERY started ({reason or 'no reason'})")
        if dismiss_crash_dialogs():
            logger.warn("SAP GUI crash dialog closed")
        try:
            close_sap(self.sap)
        except Exception as exc:
            logger.warn(f"SAP recovery: close failed ({exc})")
        self.sap, self._sap_timeout = None, False
        self._sap2 = None
        time.sleep(3)
        for attempt in (1, 2):
            if self.cfg.sap_hard_restart and (attempt == 2 or sap_not_responding()):
                logger.warn("SAP RECOVERY: ending SAP Logon / SAP GUI completely and starting again")
                kill_sap()
                time.sleep(3)
            try:
                self.sap = connect_sap(self.cfg)
                self.sap.say = self._say
                self._start_watchdog()
                self.me21n = Me21n(self.sap, self.cfg, self._note)
                self.me21n = None
                if self.sap.is_responding():
                    logger.info(f"SAP RECOVERY ok on attempt {attempt}", also_console=True)
                    return True
            except Exception as exc:
                logger.warn(f"SAP recovery attempt {attempt} failed: {exc}")
            self.sap = None
            time.sleep(2)
        logger.error("SAP RECOVERY FAILED")
        return False

    @keyword("Ensure SAP Responding")
    def ensure_sap_responding(self, error=""):
        """After a failed PO: True when SAP is usable for the next one, False -> the run must stop."""
        text = str(error).lower()
        if dismiss_crash_dialogs():
            self._sap_timeout = True
        hung = self._sap_timeout or self.sap is None or any(k in text for k in ("timeout", "not responding", "hang"))
        if not hung and self.sap is not None and self.sap.is_responding():
            return True
        return self.recover_sap(f"after error: {error}")

    # ================================================================ report  (TO-BE step 15)
    @keyword("Write Report And Notify Buyer")
    def write_report_and_notify(self):
        """Step 15: Excel report of every PR line + mail to the Buyer when SMTP is configured."""
        self.results.sort(key=lambda r: r.row_no)
        buyers = load_buyers(self.cfg.input_path(self.cfg.buyer_file))
        for r in self.results:                                 # find the Buyer of every line by purchasing group
            grp = r.purch_group or self._pr_group.get(norm_pr(r.pr_number), "")
            b = buyers.get(norm_group(grp))
            r.purch_group = grp
            if b:
                r.buyer, r.buyer_email = b.name, b.email
        if not buyers:
            logger.warn(f"Buyer list not found / empty ({self.cfg.buyer_file}) - report has no buyer names")
        path = rpt.write_report(self.results, self.cfg)
        mail = rpt.notify_buyer(self.results, path, self.cfg)
        logger.info(rpt.summary_text(self.results, self.cfg), also_console=True)
        logger.info(f"Report: {path} | {mail}", also_console=True)
        return str(path)

    @keyword("Reset SAP Screen")
    def reset_screen(self):
        if self._stop_requested:
            return                                             # keep the error screen for the user
        if self._sap2 is not None:
            leave_transaction(self._sap2)
        if self.sap is not None:
            leave_transaction(self.sap)

    @keyword("Close Connections")
    def close(self):
        if self._watchdog is not None:
            self._watchdog.stop()
        try:
            if self._sap2 is not None and not self._stop_requested:
                leave_transaction(self._sap2)
                close_second_session(self._sap2)
        except Exception as exc:
            logger.warn(f"Second SAP window not closed: {exc}")
        try:
            close_sap(self.sap)
        except Exception as exc:
            logger.warn(f"SAP close skipped: {exc}")

    # ================================================================ helpers
    def _note(self, msg):
        self._notes.append(str(msg))
        logger.info(msg)

    def _say(self, msg):
        logger.info(msg)
        if self.cfg.step_delay > 0:
            logger.console(msg)

    def _add_result(self, line: PoLine, status: str, message: str, vendor: str = ""):
        self.results.append(rpt.Result(row_no=line.row_no, pr_number=line.pr_number, pr_item=line.pr_item,
                                       vendor=vendor, status=status, message=message))

    def _flag_stop(self, status: str):
        if self.cfg.stop_on_error and status in (rpt.EXCEPTION, rpt.VALIDATION_ERROR, rpt.FAILED, rpt.UNKNOWN):
            self._stop_requested = True

    def _finish_current(self, status: str, message: str, po_number: str = "", soft: bool = False):
        for r in self._cur_results:
            r.status, r.message, r.po_number = status, message, po_number or r.po_number
            self.results.append(r)
        self._cur_results = []
        if not soft:                                           # soft = EXCEPTION: PO moved to the exception list, run goes on
            self._flag_stop(status)
        if status == rpt.FAILED:
            self._fail_streak += 1
        elif status in (rpt.CREATED, rpt.CHECKED):
            self._fail_streak = 0

    def _shot(self, tag: str):
        if not self.sap or not self.cfg.screenshots:
            return ""
        path = self.cfg.output_dir / "screenshots" / f"{datetime.now():%Y%m%d_%H%M%S}_{tag}.png"
        p = self.sap.screenshot(path)
        if p:
            logger.info(f"Screenshot: {p}")
        return p
