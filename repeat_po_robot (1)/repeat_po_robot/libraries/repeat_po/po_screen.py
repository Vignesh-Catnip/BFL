"""
SAP screen operations for the Repeat PO process.

  ME5A   PR list         - IDs taken 1:1 from the SAP GUI recording (material, purchasing-group
                           multi-select popup, "released" checkbox, ALV grid GRID1)
  ME21N  Create PO       - fields located by TECHNICAL NAME (FindByName) like the MIRO robot, so
                           changing subscreen numbers does not break it
  ME9F   PO output

!! The ME21N / ME9F parts were NOT recorded - the names below are the standard SAP ones.
   Run in PO_MODE=CHECK with PO_STEP_DELAY=1.5 first and watch every step. Anything that does not
   match your system is a setting in .env (PO_COL_*) or one line in this file.
"""
from __future__ import annotations

import logging
import re
import time
from datetime import date, timedelta

from .config import Config
from .input_reader import PoLine, norm_item, norm_pr
from .rules import (PrRow, parse_sap_date, delivery_dates, next_working_day, delivery_date_next_month, pick_item, extract_po_number, format_sap_amount, format_sap_date,
                    net_price, parse_sap_number)
from .sapgui import PODataError, SapError, SapSession

log = logging.getLogger("repeat_po.screen")

ITEM_TABLE = "SAPLMEGUITC_1211"


# =============================================================================== generic helpers
# SAP complains "Enter Purch. Group" until the first PR item is in (the group then comes from the PR) -> not an error yet
EARLY_OK = ("purch. group", "purchasing group", "purchasing org")
# SAP asks for mandatory fields one after the other (Incoterms, price, ...) - the later steps fill them and the Check
# at the end reports what is really missing, so "Enter ..." messages are only logged in the steps before.
FILL_OK = EARLY_OK + ("enter ",)
# the PR's own (old) delivery date is still on the item until the date step below replaces it
PRICE_OK = FILL_OK + ("delivery date in the past", "date in the past")
ITEM_OK = PRICE_OK + ("net price must be greater",)


def _set_clipboard(text: str) -> None:
    import win32clipboard                                                            # pywin32 (already required)
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32clipboard.CF_UNICODETEXT, text)
    finally:
        win32clipboard.CloseClipboard()


def handle_messages(s: SapSession, stage: str, note, max_confirms: int = 4, ignore: tuple = ()) -> None:
    """After an Enter: popups are logged + confirmed, E/A messages raise, W/I are logged.
    `ignore`: error texts (lower case, substring) that are only logged."""
    for _ in range(max_confirms):
        if s.popup_open():
            note(f"[{stage}] popup: {s.popup_text()}")
            getattr(s, "say", print)(f"  [{stage}] popup: {s.popup_text()[:150]}")
            s.enter(1)
            continue
        mt, txt = s.status()
        if mt in ("E", "A"):
            if any(i in txt.lower() for i in ignore):
                note(f"[{stage}] ignored for now: {txt}")
                getattr(s, "say", print)(f"  [{stage}] SAP message (ignored for now): {txt[:150]}")
                return
            raise SapError(f"[{stage}] SAP error: {txt}")
        if mt == "W":
            note(f"[{stage}] warning: {txt}")
            s.enter()
            continue
        if txt:
            note(f"[{stage}] {mt or 'msg'}: {txt}")
        return


def _walk(node, depth: int = 0, max_depth: int = 12):
    """Yield every child control below node (COM tree)."""
    if depth > max_depth:
        return
    try:
        n = node.Children.Count
    except Exception:
        return
    for i in range(n):
        try:
            ch = node.Children.ElementAt(i)
        except Exception:
            continue
        yield ch
        if getattr(ch, "Type", "") in ("GuiTableControl", "GuiShell"):      # do not crawl thousands of cells
            continue
        yield from _walk(ch, depth + 1, max_depth)


def find_by_text(s: SapSession, container_id: str, type_name: str, text: str):
    """First control of the given SAP type whose Text / Tooltip contains `text` (case-insensitive)."""
    root = s.find(container_id, required=False)
    if root is None:
        return None
    want = text.lower()
    for ch in _walk(root):
        try:
            if getattr(ch, "Type", "") != type_name:
                continue
            if want in str(getattr(ch, "Text", "") or "").lower() or want in str(getattr(ch, "Tooltip", "") or "").lower():
                return ch
        except Exception:
            continue
    return None


def press_toolbar(s: SapSession, *tooltips: str, bar: str = "wnd[0]/tbar[1]") -> bool:
    """Press the first application-toolbar button whose tooltip/text contains one of `tooltips`."""
    root = s.find(bar, required=False)
    if root is None:
        return False
    for ch in _walk(root, max_depth=2):
        try:
            label = (str(getattr(ch, "Tooltip", "") or "") + " " + str(getattr(ch, "Text", "") or "")).lower()
        except Exception:
            continue
        if any(t.lower() in label for t in tooltips):
            s._show(ch, f"Press toolbar '{tooltips[0]}'")
            ch.Press()
            s.wait_ready()
            return True
    return False


def leave_transaction(s: SapSession) -> None:
    """Back to the SAP Easy Access menu without saving (answers 'data will be lost' popups)."""
    try:
        s.okcode("/n")
        for _ in range(4):
            if not s.popup_open():
                break
            for btn in ("wnd[1]/usr/btnSPOP-OPTION1", "wnd[1]/tbar[0]/btn[0]"):
                if s.exists(btn):
                    s.find(btn).Press()
                    s.wait_ready()
                    break
            else:
                s.vkey(12, wnd=1)
            time.sleep(s.cfg.poll_interval)
    except Exception:
        pass


# =============================================================================== ME5A
class Me5a:
    """AS-IS steps 1-4 / TO-BE steps 2-4: PR list, filter, vendor / source of supply."""

    GRID = "wnd[0]/usr/cntlGRID1/shellcont/shell"
    GROUP_BTN = "wnd[0]/usr/btn%_BA_EKGRP_%_APP_%-VALU_PUSH"
    GROUP_CELL = ("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/"
                  "tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,{row}]")

    def __init__(self, s: SapSession, cfg: Config, note):
        self.s, self.cfg, self.note = s, cfg, note

    def open_and_filter(self) -> None:
        s, c = self.s, self.cfg
        s.okcode("/nME5A")
        if s.transaction().upper() != "ME5A":
            raise SapError(f"Could not open ME5A ({s.status()[1] or s.screen_info()})")
        s.set_field_by_id("wnd[0]/usr/ctxtBA_MATNR-LOW", c.material_filter)         # recording: "Z*"
        groups = c.purchasing_group_list
        if c.purchasing_groups.strip().upper() in ("", "BUYER_FILE", "BUYERS", "EXCEL") and not groups:
            raise PODataError(f"No Buyer IDs found in the Buyer file ({c.buyer_file}) - purchasing groups cannot be selected")
        if groups:
            s.press_by_id(self.GROUP_BTN)                                            # multiple selection popup
            self._fill_groups(groups)
            s._show(None, f"Purchasing groups ({len(groups)}): {', '.join(groups)}")
            s.find("wnd[1]/tbar[0]/btn[8]").Press()                                  # copy (F8)
            s.wait_ready()
            if s.popup_open() and s.exists("wnd[1]/usr/btnSPOP-OPTION1"):
                s.enter(1)
        if c.released_only and s.exists("wnd[0]/usr/chkP_FREIG"):
            s.find("wnd[0]/usr/chkP_FREIG").Selected = True                          # recording: released PRs only
        s.find("wnd[0]/tbar[1]/btn[8]").Press()                                      # Execute
        s.wait_ready()
        if s.popup_open():
            self.note(f"[ME5A] popup: {s.popup_text()}")
            s.enter(1)

    def _fill_groups(self, groups: list[str]) -> None:
        """Purchasing groups into the multiple-selection popup. Up to 8: typed row by row (as recorded). More: pasted
        with the popup's 'Upload from clipboard' button (the table shows only a few rows)."""
        s = self.s
        typed = 0
        for row in range(8):                                                         # overwrite / blank the first rows
            cell = s.find(self.GROUP_CELL.format(row=row), required=False)
            if cell is None:
                break
            cell.Text = groups[row] if row < len(groups) else ""
            typed += 1
        if len(groups) <= typed:
            return
        rest = groups[typed:]
        try:
            _set_clipboard("\r\n".join(rest))
            s._show(None, f"Purchasing groups {typed + 1}-{len(groups)} from the clipboard")
            s.find("wnd[1]/tbar[0]/btn[24]").Press()                                # Upload from clipboard (Shift+F12)
            s.wait_ready()
        except Exception as exc:
            raise SapError(f"{len(groups)} purchasing groups do not fit the popup ({typed} rows) and the clipboard "
                           f"upload failed: {exc}. Use PO_PURCHASING_GROUPS=07,19,33 (max {typed}) instead")

    def read_rows(self) -> list[PrRow]:
        """All lines of the ALV grid. An empty result (status bar says so, no grid) -> []."""
        s = self.s
        grid = s.find(self.GRID, required=False)
        if grid is None:
            mt, txt = s.status()
            self.note(f"[ME5A] no result grid ({mt}: {txt})")
            return []
        names, titles = self._grid_columns(grid)
        self.note(f"[ME5A] grid columns: {', '.join(f'{c}={titles.get(c, '')}' for c in names) or 'unknown'}")
        s.say("  [ME5A] columns: " + (", ".join(f"{c}={titles.get(c, '')}" for c in names) or "unknown"))
        item_col = self._item_column(names, titles)
        rows: list[PrRow] = []
        for r in self._scroll_rows(grid):
            g = lambda col: s.grid_cell_value(grid, r, col)          # noqa: E731
            pr = g("BANFN")
            if not pr:
                continue
            # the standard layout has no item column: the item is read after opening the PR (resolve_items)
            item = g(item_col) if (not names or item_col in names) else ""
            # vendor = Desired Vendor column (LIFNR); EMLIF is only kept for information
            rows.append(PrRow(pr_number=pr, pr_item=item, desired_vendor=g("LIFNR"),
                              fixed_vendor=g("EMLIF") or g("FLIEF"), purch_group=g("EKGRP"), material=g("MATNR"),
                              quantity=parse_sap_number(g("MENGE"), self.cfg.sap_decimal_sep), grid_row=r))
        self.note(f"[ME5A] {len(rows)} PR line(s) in the list")
        return rows

    def _scroll_rows(self, grid):
        """Row numbers of the WHOLE list. A big ALV list is loaded in packets: grid.RowCount only counts the rows
        loaded so far (e.g. 52 of 260) and the rest arrives when the grid is scrolled to its end. So first the grid is
        scrolled to the bottom again and again until RowCount stops growing, then the rows are handed out block by block
        (a block = the visible rows, scrolled into view so that its data is there)."""
        s = self.s
        try:
            vis = max(int(grid.VisibleRowCount), 5)
        except Exception:
            vis = 20
        total = self._load_all_rows(grid, vis)
        s.say(f"  [ME5A] the list holds {total} row(s) (block of {vis})")
        start = 0
        while start < total:
            try:
                grid.FirstVisibleRow = start
            except Exception:
                pass
            for _ in range(16):                                       # the data of the block arrives after the scroll
                if s.grid_cell_value(grid, start, "BANFN"):
                    break
                time.sleep(0.25)
                s.wait_ready()
            for i in range(start, min(start + vis, total)):
                yield i
            start += vis
        try:
            grid.FirstVisibleRow = 0
        except Exception:
            pass

    def _load_all_rows(self, grid, vis: int) -> int:
        """Scroll to the bottom of the loaded rows until the grid has no more rows to load; returns the row count."""
        s = self.s
        last, stable = -1, 0
        for _ in range(600):                                          # 600 packets are far more than any list
            n = s.grid_row_count(grid)
            if n == last:
                stable += 1
                if stable >= 2:
                    break
            else:
                stable = 0
            last = n
            try:
                grid.FirstVisibleRow = max(n - vis, 0)
            except Exception:
                pass
            s.wait_ready()
            time.sleep(0.3)
        return max(last, 0)

    @staticmethod
    def _grid_columns(grid) -> tuple[list[str], dict[str, str]]:
        """Technical names (+ titles) of the visible ALV columns - for the log and for finding the item column."""
        names: list[str] = []
        try:
            co = grid.ColumnOrder
            for i in range(int(co.Count)):
                for getter in (lambda: co.ElementAt(i), lambda: co.Item(i), lambda: co(i)):
                    try:
                        names.append(str(getter()))
                        break
                    except Exception:
                        continue
        except Exception:
            pass
        titles: dict[str, str] = {}
        for c in names:
            try:
                t = grid.GetColumnTitles(c)
                titles[c] = str(t.ElementAt(0)) if hasattr(t, "ElementAt") else str(t)
            except Exception:
                titles[c] = ""
        return names, titles

    @staticmethod
    def _item_column(names: list[str], titles: dict[str, str]) -> str:
        """PR item column: BNFPO (standard) - else a column whose title says 'item' (not the PO item EBELP)."""
        if not names or "BNFPO" in names:
            return "BNFPO"
        for c in names:
            if c.upper() in ("EBELP", "EBELN"):
                continue
            t = titles.get(c, "").lower()
            if "item" in t and ("req" in t or "itm" in t or t.strip() in ("item", "itm")):
                return c
        return "BNFPO"

    # ------------------------------------------------------------------ open each vendor line (double-click)
    def resolve_items(self, rows: list[PrRow]) -> list[PrRow]:
        """ME5A lines have no item number. For every PR that has a vendor code in 'Desired Vendor':
        double-click its line, read the item overview of the PR display, go back (F3).
        * all ME5A lines of the PR have the same vendor / group and the PR shows the same number of items
          -> every item of the PR is taken (PR number + item 1, then the same PR + item 2 ...)
        * otherwise each vendor line is matched to its PR item by material + quantity (never guessed).
        Lines without vendor code are returned untouched (and ignored later). Returns the new list of lines."""
        s = self.s
        by_pr: dict[str, list[PrRow]] = {}
        for r in rows:
            by_pr.setdefault(norm_pr(r.pr_number), []).append(r)
        repl: dict[int, list[PrRow]] = {}
        todo = [g for g in by_pr.values() if any(r.vendor and not r.pr_item for r in g)]
        if todo:
            self.note(f"[ME5A] {len(todo)} PR(s) with vendor code -> opening each PR to read its items")
        for group in todo:
            vr = [r for r in group if r.vendor and not r.pr_item]
            first = vr[0]
            info, cur = self._open_and_read(first)
            same = (len(info) == len(group) and all(r.vendor for r in group)
                    and len({r.vendor for r in group}) == 1 and len({r.purch_group for r in group}) == 1)
            if same:
                self.note(f"[ME5A] PR {first.pr_number}: {len(info)} item(s), vendor {first.vendor} -> all items taken")
                repl[id(first)] = [PrRow(pr_number=first.pr_number, pr_item=i["item"], desired_vendor=first.desired_vendor,
                                         fixed_vendor=first.fixed_vendor, purch_group=first.purch_group,
                                         material=i["matnr"], quantity=i["menge"], grid_row=first.grid_row) for i in info]
                for r in group:
                    if r is not first:
                        repl[id(r)] = []
                continue
            self.note(f"[ME5A] PR {first.pr_number}: {len(group)} list line(s) / {len(info)} PR item(s) / "
                      f"vendors {sorted({r.vendor for r in group})} -> matching line by line")
            for n, r in enumerate(vr):
                if n:
                    info, cur = self._open_and_read(r)
                item = pick_item(info, r.material, r.quantity, cur)
                if not item:
                    raise SapError(f"PR {r.pr_number}: cannot tell which item is the ME5A line (material {r.material}, "
                                   f"qty {r.quantity:g}). Items in the PR: {info}")
                r.pr_item = item
                self.note(f"[ME5A] PR {r.pr_number} line {r.grid_row + 1} -> item {item}")
        out: list[PrRow] = []
        for r in rows:
            out.extend(repl[id(r)] if id(r) in repl else [r])
        return out

    def _open_and_read(self, r: PrRow):
        """Double-click the ME5A line (BANFN cell), read the items of the PR display, come back with F3."""
        s = self.s
        grid = s.find(self.GRID)
        row = self._locate_row(grid, r)
        self.note(f"[ME5A] open PR {r.pr_number} (list row {row + 1}, desired vendor {r.vendor})")
        s.grid_double_click(grid, row, "BANFN")
        if s.popup_open():
            self.note(f"[ME5A] popup: {s.popup_text()}")
            s.enter(1)
        try:
            return self._read_pr_items()
        finally:
            self._back_to_list()

    def _in_list(self) -> bool:
        s = self.s
        return s.find(self.GRID, required=False) is not None and s.transaction().upper().startswith("ME5A")

    def _back_to_list(self) -> None:
        """F3 from the PR display back to the ME5A list. SAP needs a moment to change screen, so the list is awaited;
        a second F3 is tried, and as the last resort ME5A is started again with the same selection."""
        s = self.s
        for attempt in (1, 2):
            s.vkey(3)                                              # F3 = Back
            for _ in range(3):                                     # 'leave without saving?' etc.
                if not s.popup_open():
                    break
                for btn in ("wnd[1]/usr/btnSPOP-OPTION2", "wnd[1]/usr/btnSPOP-OPTION1", "wnd[1]/tbar[0]/btn[0]"):
                    if s.exists(btn):                              # display only - nothing was changed
                        s.find(btn).Press()
                        s.wait_ready()
                        break
                else:
                    s.vkey(12, wnd=1)
            deadline = time.time() + 8.0
            while time.time() < deadline:
                if self._in_list():
                    return
                time.sleep(0.4)
            self.note(f"[ME5A] still on {s.screen_info()} after F3 (try {attempt})")
        self.note("[ME5A] could not go back with F3 - starting ME5A again")
        self.open_and_filter()
        if not self._in_list():
            raise SapError(f"Back to the ME5A list failed (screen {s.screen_info()})")

    def _locate_row(self, grid, r: PrRow) -> int:
        """Row of the PR in the grid. After ME5A was restarted the order is the same, but check and search to be sure."""
        s = self.s
        try:
            grid.FirstVisibleRow = max(0, r.grid_row - 1)
        except Exception:
            pass
        if s.grid_cell_value(grid, r.grid_row, "BANFN") == r.pr_number:
            return r.grid_row
        for i in self._scroll_rows(grid):
            if s.grid_cell_value(grid, i, "BANFN") == r.pr_number:
                return i
        raise SapError(f"PR {r.pr_number} is not in the ME5A list any more")

    def _scan_item_overview(self):
        """(items, current_row) of the PR item overview, or None when no item overview is visible."""
        s = self.s
        root = s.find("wnd[0]/usr", required=False)
        if root is None:
            return None
        found: list[str] = []
        for ch in _walk(root, max_depth=14):
            t = getattr(ch, "Type", "")
            if t == "GuiShell" and getattr(ch, "SubType", "") == "GridView":
                names, _ = self._grid_columns(ch)
                found.append(f"grid {getattr(ch, 'Name', '')}: {names[:12]}")
                col = lambda suffix: next((c for c in names if c.upper().endswith(suffix)), "")      # noqa: E731
                bn, mt, mg, lf = col("BNFPO"), col("MATNR"), col("MENGE"), col("LIFNR")
                if not bn:
                    continue
                items = []
                for i in range(s.grid_row_count(ch)):
                    if not s.grid_cell_value(ch, i, bn).strip():
                        continue                                       # total / empty lines
                    items.append({"item": s.grid_cell_value(ch, i, bn),
                                  "vendor": s.grid_cell_value(ch, i, lf) if lf else "",
                                  "matnr": s.grid_cell_value(ch, i, mt) if mt else "",
                                  "menge": parse_sap_number(s.grid_cell_value(ch, i, mg), self.cfg.sap_decimal_sep) if mg else 0.0})
                try:
                    cur = int(ch.CurrentCellRow)
                except Exception:
                    cur = -1
                return items, cur
            if t == "GuiTableControl":
                cols: dict[str, int] = {}
                for ci in range(int(ch.Columns.Count)):
                    try:
                        cols[str(ch.GetCell(0, ci).Name or "").upper()] = ci
                    except Exception:
                        continue
                found.append(f"table {getattr(ch, 'Name', '')}: {list(cols)[:12]}")
                find = lambda suffix: next((ci for n, ci in cols.items() if n.endswith(suffix)), None)  # noqa: E731
                bn, mt, mg, lf = find("BNFPO"), find("MATNR"), find("MENGE"), find("LIFNR")
                if bn is None:
                    continue
                items, cur = [], -1
                for i in range(int(ch.VisibleRowCount)):
                    try:
                        item = str(ch.GetCell(i, bn).Text or "").strip()
                    except Exception:
                        break
                    if not item:
                        continue
                    items.append({"item": item,
                                  "vendor": str(ch.GetCell(i, lf).Text or "").strip() if lf is not None else "",
                                  "matnr": str(ch.GetCell(i, mt).Text or "") if mt is not None else "",
                                  "menge": parse_sap_number(str(ch.GetCell(i, mg).Text or ""), self.cfg.sap_decimal_sep) if mg is not None else 0.0})
                    try:
                        if cur < 0 and ch.GetAbsoluteRow(i).Selected:
                            cur = len(items) - 1
                    except Exception:
                        pass
                return items, cur
        self._scan_seen = found
        return None

    def _read_pr_items(self):
        """Item list of the opened PR. If the item overview is collapsed, the toggle button of the recording is pressed."""
        s = self.s
        res = self._scan_item_overview()
        if res is None:
            btn = s.find_name("DYN_4000-BUTTON", types=("GuiButton",), required=False)
            if btn is not None:
                btn.Press()
                s.wait_ready()
                res = self._scan_item_overview()
        if res is None:
            raise SapError(f"PR item overview not found on screen {s.screen_info()}. Controls seen: "
                           f"{getattr(self, '_scan_seen', [])} (send me this text)")
        self.note(f"[ME5A] PR shows {len(res[0])} item(s): {[(i['item'], i.get('vendor', '')) for i in res[0]]}")
        return res

    @staticmethod
    def index(rows: list[PrRow]) -> dict[tuple[str, str], PrRow]:
        return {(norm_pr(r.pr_number), norm_item(r.pr_item)): r for r in rows}


# =============================================================================== ME21N
class Me21n:
    """TO-BE steps 6-13: create the PO for one vendor with one or more PR items."""

    def __init__(self, s: SapSession, cfg: Config, note):
        self.s, self.cfg, self.note = s, cfg, note

    # ---------------------------------------------------------------- open / header
    def open(self) -> None:
        s = self.s
        leave_transaction(s)
        s.okcode("/nME21N")
        for _ in range(4):                                       # info popups after start
            if not s.popup_open():
                break
            self.note(f"[ME21N] popup dismissed: {s.popup_text()[:120]}")
            s.enter(1)
        if s.transaction().upper() != "ME21N":
            raise SapError(f"Could not open ME21N ({s.status()[1] or s.screen_info()})")
        self._close_overview()

    def _close_overview(self) -> None:
        """ME21N starts with the document-overview pane on the left; 'Document Overview Off' gives the item grid room."""
        btn = find_by_text(self.s, "wnd[0]/usr", "GuiButton", "Document Overview Off")
        if btn is not None:
            btn.Press()
            self.s.wait_ready()

    def set_doc_type(self) -> None:
        """Step 7: document type 'Subcontract PO - Local' (drop-down; matched by text or key)."""
        want = self.cfg.po_doc_type.strip()
        combo = None
        for nm in ("MEPO_TOPLINE-BSART", "DYN_4000-BSART"):
            combo = self.s.find_name(nm, types=("GuiComboBox",), required=False)
            if combo is not None:
                break
        combos = []
        if combo is None:                                        # last resort: any drop-down whose name has BSART
            root = self.s.find("wnd[0]/usr", required=False)
            for ch in (_walk(root) if root is not None else []):
                if getattr(ch, "Type", "") == "GuiComboBox":
                    combos.append(str(getattr(ch, "Name", "")))
                    if "BSART" in combos[-1].upper():
                        combo = ch
                        break
        if combo is None:
            raise SapError("Document type drop-down not found on ME21N (tried MEPO_TOPLINE-BSART, DYN_4000-BSART). "
                           f"Drop-downs on screen {self.s.screen_info()}: {combos or 'none'}")
        entries = []
        for i in range(combo.Entries.Count):
            e = combo.Entries.ElementAt(i)
            entries.append((str(e.Key).strip(), str(e.Value).strip()))
        norm = lambda t: re.sub(r"[^a-z0-9]", "", str(t).lower())          # noqa: E731  ignore spaces / hyphens / case
        w = norm(want)
        key = self.cfg.po_doc_type_key.strip()
        hit = [k for k, _ in entries if key and k.upper() == key.upper()] or [k for k, v in entries if norm(v) == w] \
            or [k for k, _ in entries if norm(k) == w] or [k for k, v in entries if w in norm(v)]
        if len(hit) != 1:
            raise PODataError(f"PO document type '{want}' not found / not unique in the ME21N drop-down. "
                              f"Available: {[v for _, v in entries][:40]}")
        self.s._show(combo, f"Document type: {want}")
        combo.Key = hit[0]
        self.s.wait_ready()
        self.note(f"Document type {hit[0]} '{want}'")

    def set_vendor(self, vendor: str) -> None:
        # as recorded: vendor and purchasing organisation are typed first, ONE Enter follows (set_org_data)
        self.s.set_field("MEPO_TOPLINE-SUPERFIELD", vendor)

    def _header_tabs(self) -> list:
        root = self.s.find("wnd[0]/usr", required=False)
        return [ch for ch in (_walk(root) if root is not None else [])
                if getattr(ch, "Type", "") == "GuiTab" and str(getattr(ch, "Name", "")).upper().startswith("TABHDT")]

    def _header_field(self, name: str):
        """Header fields sit on different tabs (Org. Data ...). Try the current tab, then every header tab; when the
        header area is folded away, open it with its toggle button first."""
        s = self.s
        el = s.find_name(name, required=False)
        if el is not None:
            return el
        for attempt in (1, 2):
            tabs = self._header_tabs()
            for tab in tabs:
                try:
                    tab.Select()
                    s.wait_ready()
                except Exception:
                    continue
                el = s.find_name(name, required=False)
                if el is not None:
                    return el
            if attempt == 1:                                   # header folded? press its toggle once
                btn = s.find_name("DYN_4000-BUTTON", types=("GuiButton",), required=False) \
                    or find_by_text(s, "wnd[0]/usr", "GuiButton", "Header")
                if btn is None:
                    break
                self.note("[ME21N] header area folded - opening it")
                btn.Press()
                s.wait_ready()
        seen = [str(getattr(t, "Name", "")) for t in self._header_tabs()]
        raise SapError(f"ME21N header field {name} not found (header tabs seen: {seen or 'none'}; "
                       f"screen {s.screen_info()})")

    def _header_field_suffix(self, suffix: str):
        """Header field whose name ends with e.g. INCO1 (MEPO1219-INCO1 ...) on the current or any header tab."""
        s = self.s
        def look():
            root = s.find("wnd[0]/usr", required=False)
            for ch in (_walk(root) if root is not None else []):
                if str(getattr(ch, "Name", "")).upper().endswith("-" + suffix):
                    return ch
            return None
        el = look()
        if el is not None:
            return el
        for tab in self._header_tabs():
            try:
                tab.Select()
                s.wait_ready()
            except Exception:
                continue
            el = look()
            if el is not None:
                return el
        raise SapError(f"ME21N header field *-{suffix} (Incoterms) not found on any header tab")

    def set_org_data(self, purch_group: str = "") -> None:
        """Org Data tab: purchasing organisation BFLH. The purchasing group comes from the PR by itself (typed only when
        PO_PURCH_GROUP is set in .env)."""
        c = self.cfg
        if c.po_purch_org:
            el = self._header_field("MEPO1222-EKORG")
            self.s._show(el, f"Purchasing organisation = {c.po_purch_org}")
            el.Text = c.po_purch_org
        grp = c.po_purch_group.strip()
        if grp:
            el = self._header_field("MEPO1222-EKGRP")
            self.s._show(el, f"Purchasing group = {grp}")
            el.Text = grp
        for suffix, value in (("INCO1", c.po_incoterms), ("INCO2", c.po_incoterms_place)):
            if value:
                el = self._header_field_suffix(suffix)
                self.s._show(el, f"Incoterms {suffix} = {value}")
                el.Text = value
        if c.company_code:
            el = self.s.find_name("MEPO1222-BUKRS", required=False)
            if el is not None and not str(el.Text or "").strip():
                el.Text = c.company_code
        self.s.enter()
        handle_messages(self.s, "org data", self.note, ignore=EARLY_OK)

    def verify_org_data(self) -> None:
        """Read-only check after the PR items: nothing is clicked (selecting header tabs / the header toggle changes the
        ME21N layout and breaks the next steps). Fields that are not on the visible tab are simply not checked."""
        c = self.cfg
        el_org = self.s.find_name("MEPO1222-EKORG", required=False)
        el_grp = self.s.find_name("MEPO1222-EKGRP", required=False)
        porg = str(el_org.Text or "").strip() if el_org is not None else ""
        pgrp = str(el_grp.Text or "").strip() if el_grp is not None else ""
        self.note(f"Purchasing org '{porg or '?'}', purchasing group '{pgrp or '?'}' (visible header tab only)")
        if porg and c.expected_purch_org and porg.upper() != c.expected_purch_org.upper():
            raise PODataError(f"Purchasing organisation is '{porg}', expected '{c.expected_purch_org}' (PO_EXPECTED_PURCH_ORG)")
        if pgrp and c.expected_purch_group and pgrp.upper() != c.expected_purch_group.upper():
            raise PODataError(f"Purchasing group is '{pgrp}', expected '{c.expected_purch_group}' (PO_EXPECTED_PURCH_GROUP)")

    # ---------------------------------------------------------------- item table
    def _table(self):
        return self.s.find_name(ITEM_TABLE, types=("GuiTableControl",))

    def _columns(self, table) -> dict[str, int]:
        cols: dict[str, int] = {}
        for ci in range(table.Columns.Count):
            name = ""
            try:
                name = str(table.Columns.ElementAt(ci).Name or "")
            except Exception:
                pass
            if not name:
                try:
                    name = str(table.GetCell(0, ci).Name or "")
                except Exception:
                    name = ""
            name = re.sub(r"\[\d+,\d+\]$", "", name)          # cell names look like MEPO1211-BANFN[11,0]
            if name:
                cols.setdefault(name.upper(), ci)
        return cols

    def _col(self, cols: dict, field: str) -> int:
        if field.upper() not in cols:
            raise SapError(f"Column {field} is not visible in the ME21N item overview. Add it with the table "
                           f"layout, or set the right technical name in .env (PO_COL_*). Visible: {sorted(cols)[:30]}")
        return cols[field.upper()]

    def _row_cell(self, row: int, col_name: str):
        """Cell of absolute item row `row`, scrolling the table control when the row is not visible."""
        table = self._table()
        visible = max(1, int(table.VisibleRowCount))
        pos = int(table.VerticalScrollbar.Position)
        if not pos <= row < pos + visible:
            table.VerticalScrollbar.Position = row
            self.s.wait_ready()
            table = self._table()
            pos = int(table.VerticalScrollbar.Position)
        cols = self._columns(table)
        return table, table.GetCell(row - pos, self._col(cols, col_name))

    def add_pr_item(self, row: int, line: PoLine) -> None:
        """Step 8: PR number + item serial typed in the next free item row, Enter pulls material/qty/vendor."""
        c = self.cfg
        _, cell = self._row_cell(row, c.col_pr)
        pr_cell = cell
        self.s._show(cell, f"Item {row + 1}: PR {line.pr_number}")
        cell.Text = line.pr_number
        _, cell = self._row_cell(row, c.col_pr_item)
        cell.Text = line.pr_item
        self.s.say(f"  [ME21N] table row {row + 1}: PR cell '{pr_cell.Text}', item cell '{cell.Text}'")
        self.s.enter()
        handle_messages(self.s, f"PR item {line.pr_number}/{line.pr_item}", self.note, ignore=ITEM_OK)

    def set_price(self, row: int, line: PoLine) -> float:
        """Step 10: gross price from the Buyer file (AS-IS default Rs 100), discount on the Conditions tab.
        Returns the expected net price."""
        c = self.cfg
        price = line.price(c.default_gross_price)
        if price <= 0:
            raise PODataError(f"No price for PR {line.pr_number}/{line.pr_item}: put GROSS_PRICE or NEGOTIATED_RATE "
                              f"in the input file (or set PO_DEFAULT_GROSS_PRICE)")
        # item 1: Conditions tab as recorded. Further items: the price cell of THEIR row when it accepts input,
        # else the Conditions tab. Every route is verified by reading the net price of THAT row back.
        done = row > 0 and self._set_grid_price(row, price) and self._price_landed(row)
        if not done:
            try:
                done = self._set_condition_price(row, price)
            except SapError as exc:
                if row == 0 or not self._set_grid_price(row, price, c.col_gross_price) or not self._price_landed(row):
                    raise
                self.s.say(f"  [ME21N] item {row + 1}: price entered in the gross price column instead ({str(exc)[:60]})")
                done = True
        if not done:
            _, cell = self._row_cell(row, c.col_gross_price)       # fallback: price column of the item grid
            if not getattr(cell, "Changeable", True):
                raise SapError(f"Gross price cell of item {row + 1} is read-only ({c.col_gross_price})")
            self.s._show(cell, f"Item {row + 1}: gross price {price:,.2f}")
            cell.Text = format_sap_amount(price, c.sap_decimal_sep)
            self.s.enter()
            handle_messages(self.s, "gross price", self.note, ignore=PRICE_OK)
        if line.discount_pct > 0:
            self._apply_discount(row, line.discount_pct)
        return net_price(price, line.discount_pct)

    def _set_grid_price(self, row: int, price: float, col: str = "") -> bool:
        """Price cell of the item row itself (same row addressing as the PR number). False = not editable here."""
        c = self.cfg
        try:
            _, cell = self._row_cell(row, col or c.col_net_price)
        except SapError:
            return False
        if not getattr(cell, "Changeable", False):
            self.s.say(f"  [ME21N] item {row + 1}: price cell {col or c.col_net_price} is read-only")
            return False
        self.s._show(cell, f"Item {row + 1}: net price {price:,.2f} (item grid)")
        cell.Text = format_sap_amount(price, c.sap_decimal_sep)
        self.s.enter()
        handle_messages(self.s, "price", self.note, ignore=PRICE_OK)
        return True

    def _price_landed(self, row: int) -> bool:
        """True when the net price of item `row` is now above 0 (or cannot be read - then nothing to compare)."""
        try:
            got = self.read_net_price(row)
        except Exception as exc:
            self.s.say(f"  [ME21N] item {row + 1}: net price not readable ({str(exc)[:60]})")
            return True
        self.s.say(f"  [ME21N] item {row + 1}: net price in the grid now {got:,.2f}")
        return got > 0

    def _cond_shows_price(self, line: int, price: float) -> bool:
        """Read the gross price condition back after Enter: True when it holds the price that was just typed."""
        try:
            tbl = self.s.find_name("SAPLV69ATCTRL_KONDITIONEN", types=("GuiTableControl",), required=False)
            if tbl is None:
                return False
            txt = str(tbl.GetCell(line, self._cond_col(tbl, "KBETR")).Text)
            return abs(parse_sap_number(txt, self.cfg.sap_decimal_sep) - price) < 0.01
        except Exception:
            return False

    def _item_combo(self):
        """The 'Item [ 1 ] material , text' selector of the item detail pane (it decides which item the tabs show)."""
        root = self.s.find("wnd[0]/usr", required=False)
        for ch in (_walk(root) if root is not None else []):
            try:
                if getattr(ch, "Type", "") == "GuiComboBox" and re.match(r"^\[\s*\d+\s*\]", str(ch.Text).strip()):
                    return ch
            except Exception:
                continue
        return None

    def _detail_item_no(self) -> str:
        """Item number the item detail pane shows ('?' = the selector was not found)."""
        combo = self._item_combo()
        if combo is None:
            return "?"
        m = re.match(r"^\[\s*(\d+)\s*\]", str(combo.Text).strip())
        return m.group(1) if m else "?"

    def _cond_rows(self, tbl) -> list[tuple[int, str, str]]:
        out = []
        try:
            kc, vc = self._cond_col(tbl, "KSCHL"), self._cond_col(tbl, "KBETR")
        except SapError:
            return out
        for r in range(min(int(tbl.VisibleRowCount), 6)):
            try:
                out.append((r, str(tbl.GetCell(r, kc).Text).strip(), str(tbl.GetCell(r, vc).Text).strip()))
            except Exception:
                break
        return out

    def _open_conditions(self, row: int):
        """Select item `row`, open the Conditions tab of the item detail -> the conditions table (None if not found)."""
        s = self.s
        tab = s.find_name("TABIDT8", types=("GuiTab",), required=False) or find_by_text(s, "wnd[0]/usr", "GuiTab", "Conditions")
        if tab is None:
            return None
        tab.Select()
        s.wait_ready()
        return s.find_name("SAPLV69ATCTRL_KONDITIONEN", types=("GuiTableControl",), required=False)

    def _set_condition_price(self, row: int, price: float) -> bool:
        """As recorded: item detail > Conditions tab (TABIDT8) > gross price condition line, KOMV-KBETR = price.
        For item 2+ the price is typed ONLY when the detail pane really shows that item (checked by the grid values
        and by the net price of the row); otherwise the item is selected another way (3 ways, then an error)."""
        s, c = self.s, self.cfg
        modes = [4, 1, 2, 3] if self._item_combo() is not None else ([0, 1, 2] if row == 0 else [1, 2, 3])
        for attempt, mode in enumerate(modes, 1):
            try:
                self._select_item(row, mode)
            except SapError as exc:
                s.say(f"  [ME21N] item {row + 1}: select way {mode} failed ({str(exc)[:80]})")
                continue
            shown_no = self._detail_item_no()
            if shown_no not in ("?", str(row + 1)):
                s.say(f"  [ME21N] item {row + 1} (select way {mode}): the detail pane shows item {shown_no} - next way")
                continue
            tbl = self._open_conditions(row)
            if tbl is None:
                return False
            rows = self._cond_rows(tbl)
            line = next((r for r, kschl, _ in rows if kschl.upper() in ("PB00", "PBXX", "PB01")), 0)
            kb = self._cond_col(tbl, "KBETR")
            shown = str(tbl.GetCell(line, kb).Text).strip()
            s.say(f"  [ME21N] item {row + 1} (select way {mode}): conditions {rows}")
            if row > 0 and shown_no != str(row + 1):             # item selector not readable: compare with the grid row
                match = self._detail_matches_row(row)
                try:
                    grid_net = self.read_net_price(row)
                except Exception:
                    grid_net = 0.0
                try:
                    shown_val = float(shown.replace(",", "") or 0)
                except ValueError:
                    shown_val = 0.0
                if match is False or (shown_val > 0 and grid_net <= 0):
                    s.say(f"  [ME21N] item {row + 1}: the detail pane still shows another item - trying the next way")
                    continue
            cell = tbl.GetCell(line, kb)
            s._show(cell, f"Item {row + 1}: price (condition KBETR, line {line + 1}) {price:,.2f}")
            cell.Text = format_sap_amount(price, c.sap_decimal_sep)
            s.enter()
            handle_messages(s, "price", self.note, ignore=ITEM_OK)
            if self._price_landed(row):
                return True
            if self._cond_shows_price(line, price):          # grid net price can stay 0.00 while the tax code is missing
                s.say(f"  [ME21N] item {row + 1}: the Conditions tab holds {price:,.2f} (grid net price follows after the tax code)")
                return True
        raise SapError(f"Item {row + 1}: the item detail pane could not be switched to this item ({len(modes)} ways tried) - "
                       f"see the 'select way' lines above")

    def _select_item(self, row: int, mode: int = 0) -> None:
        """Make item `row` the current item of the item detail pane.
        mode 0: only this row selected + cursor in its PR cell (no round trip; fine for item 1).
        mode 1: cursor in an INPUT cell of the row (delivery date / quantity) + row selected + Enter (round trip).
        mode 2: only this row selected + cursor in its PR cell + Enter.
        mode 3: like 1, with the table scrolled so that the row is the first visible one."""
        c = self.cfg
        if mode == 4:                                           # the item selector of the detail pane: the reliable way
            combo = self._item_combo()
            if combo is None:
                raise SapError("item selector of the item detail pane not found")
            want = row + 1
            for i in range(int(combo.Entries.Count)):
                e = combo.Entries.ElementAt(i)
                if re.match(rf"^\[\s*{want}\s*\]", str(e.Value).strip()):
                    combo.Key = e.Key
                    self.s.wait_ready()
                    handle_messages(self.s, "select item", self.note, ignore=ITEM_OK)
                    return
            raise SapError(f"item {want} is not in the item selector")
        try:
            table, cell = self._row_cell(row, c.col_pr)
            if mode == 3:
                table.VerticalScrollbar.Position = row
                self.s.wait_ready()
                table, cell = self._row_cell(row, c.col_pr)
            try:
                total = int(table.RowCount)
            except Exception:
                total = max(row + 1, int(table.VisibleRowCount))
            for i in range(total):
                if i == row:
                    continue
                try:
                    r = table.GetAbsoluteRow(i)
                    if r.Selected:
                        r.Selected = False
                except Exception:
                    pass
            table.GetAbsoluteRow(row).Selected = True
            target = cell
            if mode in (1, 3):
                for col in (c.col_delivery_date, "MEPO1211-MENGE", "MEPO1211-EEIND"):
                    try:
                        _, cand = self._row_cell(row, col)
                        if getattr(cand, "Changeable", False):
                            target = cand
                            break
                    except Exception:
                        continue
            try:
                target.SetFocus()
            except Exception as exc:
                self.s.say(f"  [ME21N] item {row + 1}: SetFocus failed ({str(exc)[:60]})")
            self.s.wait_ready()
            if mode:
                self.s.enter()
                handle_messages(self.s, "select item", self.note, ignore=ITEM_OK)
        except Exception as exc:
            if row > 0:                                        # never put the price on the wrong item
                raise SapError(f"Item {row + 1} could not be selected for the Conditions tab: {str(exc)[:120]}")
            self.s.say(f"  [ME21N] item 1 not selected explicitly ({str(exc)[:80]}) - it is the current item")

    def _detail_matches_row(self, row: int):
        """True / False when the item detail pane shows the same material / short text / quantity as grid row `row`;
        None when no field can be compared."""
        root = self.s.find("wnd[0]/usr", required=False)
        if root is None:
            return None
        detail = {}
        for ch in _walk(root):
            try:
                nm = str(getattr(ch, "Name", "")).upper()
                if "1303" not in str(getattr(ch, "Id", "")) or getattr(ch, "Type", "") in ("GuiLabel", "GuiTab"):
                    continue
                for suf in ("TXZ01", "EMATN", "MATNR", "MENGE"):
                    if nm.endswith("-" + suf) and suf not in detail:
                        detail[suf] = str(ch.Text).strip()
            except Exception:
                continue
        same = diff = 0
        for suf, val in detail.items():
            try:
                _, g = self._row_cell(row, "MEPO1211-" + suf)
                gv = str(g.Text).strip()
            except Exception:
                continue
            if not val or not gv:
                continue
            try:
                eq = float(val.replace(",", "")) == float(gv.replace(",", ""))
            except ValueError:
                eq = val.lower() == gv.lower()
            same, diff = same + eq, diff + (not eq)
        self.s.say(f"  [ME21N] item {row + 1}: detail fields {detail} -> {same} equal / {diff} different to the grid row")
        return None if same + diff == 0 else diff == 0

    def _apply_discount(self, row: int, pct: float) -> None:
        """Conditions tab of the item detail: new line, condition type (PO_DISCOUNT_CONDITION), value = pct."""
        s, c = self.s, self.cfg
        self._select_item(row)
        tab = find_by_text(s, "wnd[0]/usr", "GuiTab", "Conditions")
        if tab is None:
            raise SapError("Item detail 'Conditions' tab not found - open the item detail pane in ME21N "
                           "(Item Detail button) or record this step")
        tab.Select()
        s.wait_ready()
        tbl = None
        for ch in _walk(s.find("wnd[0]/usr")):
            if getattr(ch, "Type", "") == "GuiTableControl" and "KONDITION" in str(getattr(ch, "Name", "")).upper():
                tbl = ch
                break
        if tbl is None:
            raise SapError("Conditions table control not found on the item detail")
        target = None
        for r in range(int(tbl.VisibleRowCount)):
            try:
                kschl = tbl.GetCell(r, self._cond_col(tbl, "KSCHL"))
            except Exception:
                continue
            if not str(kschl.Text or "").replace("_", "").strip():
                target = r
                break
        if target is None:
            raise SapError("No free line in the item conditions table for the discount")
        tbl.GetCell(target, self._cond_col(tbl, "KSCHL")).Text = c.discount_condition
        tbl.GetCell(target, self._cond_col(tbl, "KBETR")).Text = format_sap_amount(pct, c.sap_decimal_sep)
        s._show(None, f"Discount {c.discount_condition} = {pct}%")
        s.enter()
        handle_messages(s, "discount", self.note)

    @staticmethod
    def _cond_col(tbl, field: str) -> int:
        """Column index of a conditions-table field: column name, else the name of a cell in it, else the recorded
        position (KBETR = column 3)."""
        rx = re.compile(r"\[\d+,\d+\]$")
        for ci in range(int(tbl.Columns.Count)):
            for getter in (lambda: tbl.Columns.ElementAt(ci).Name, lambda: tbl.GetCell(0, ci).Name):
                try:
                    if rx.sub("", str(getter() or "")).upper().endswith(field):
                        return ci
                except Exception:
                    continue
        if field == "KBETR":
            return 3
        raise SapError(f"Conditions table column {field} not found")

    def set_delivery_dates(self, count: int) -> list[date]:
        """Step 11: sequential delivery dates from today (see PO_DELIVERY_START_OFFSET_DAYS / PO_DELIVERY_STEP_DAYS)."""
        c = self.cfg
        skip = {int(x) for x in re.split(r"[ ,;]+", c.delivery_skip_weekdays.strip()) if x.strip().isdigit()}
        if c.delivery_months > 0 and c.delivery_base == "SAP":    # each item: the date SAP shows + months (+ extra days)
            dates = []
            for i in range(count):
                _, cell = self._row_cell(i, c.col_delivery_date)
                base = parse_sap_date(str(cell.Text or ""))
                self.note(f"Item {i + 1}: SAP delivery date '{cell.Text}'" + ("" if base else " - unreadable/blank, using today"))
                dates.append(delivery_date_next_month(today=base, months=c.delivery_months, extra_days=c.delivery_extra_days))
        elif c.delivery_months > 0:                            # same date for every item: next month + extra days
            dates = [delivery_date_next_month(months=c.delivery_months, extra_days=c.delivery_extra_days)] * count
        else:
            dates = delivery_dates(count, offset_days=c.delivery_start_offset_days, step_days=c.delivery_step_days)
        dates = [next_working_day(d, skip) for d in dates]
        for i, d in enumerate(dates):
            _, cell = self._row_cell(i, c.col_delivery_date)
            txt = format_sap_date(d, c.sap_date_format)
            self.s._show(cell, f"Item {i + 1}: delivery date {txt}")
            cell.Text = txt
        self.s.enter()
        handle_messages(self.s, "delivery dates", self.note, ignore=ITEM_OK)
        return dates

    def read_net_price(self, row: int) -> float:
        _, cell = self._row_cell(row, self.cfg.col_net_price)
        return parse_sap_number(str(cell.Text or ""), self.cfg.sap_decimal_sep)

    def total_value(self, count: int) -> float:
        """Sum of the item net values (net price x quantity / price unit is not needed - SAP header total is read)."""
        el = self.s.find_name("MEPO_TOPLINE-NETWR", required=False) or self.s.find_name("MEPO1226-NETWR", required=False)
        if el is not None:
            return parse_sap_number(str(el.Text or ""), self.cfg.sap_decimal_sep)
        return 0.0

    # ---------------------------------------------------------------- check / save
    def _find_suffix(self, suffix: str):
        root = self.s.find("wnd[0]/usr", required=False)
        for ch in (_walk(root) if root is not None else []):
            if str(getattr(ch, "Name", "")).upper().endswith("-" + suffix):
                return ch
        return None

    @staticmethod
    def _tax_value(cell) -> str:
        """Tax code really entered in the cell: SAP codes are 1-2 characters ('9A'); a longer text such as the
        column title 'Tax code' is a label, not a value."""
        t = str(getattr(cell, "Text", "") or "").strip()
        return t if 0 < len(t) <= 2 else ""

    def _tax_candidates(self) -> list:
        """Every control named *-MWSKZ on the screen, logged so a wrong match is visible in the console."""
        root = self.s.find("wnd[0]/usr", required=False)
        found = []
        for ch in (_walk(root) if root is not None else []):
            try:
                if str(getattr(ch, "Name", "")).upper().endswith("-MWSKZ"):
                    found.append(ch)
            except Exception:
                continue
        for ch in found:
            try:
                self.s.say(f"  [ME21N] tax field candidate: type={getattr(ch, 'Type', '?')} name={ch.Name} "
                           f"text='{getattr(ch, 'Text', '')}' changeable={getattr(ch, 'Changeable', '?')} id={getattr(ch, 'Id', '?')}")
            except Exception:
                pass
        return found

    def _tax_detail_cell(self, row: int):
        """Editable tax code field of the item detail (item selected, Invoice tab)."""
        s = self.s
        try:
            self._select_item(row, 4)
        except SapError:
            self._select_item(row, 1 if row > 0 else 0)
        tab = find_by_text(s, "wnd[0]/usr", "GuiTab", "Invoice")
        if tab is not None:
            tab.Select()
            s.wait_ready()
        found = self._tax_candidates()
        inputs = [c for c in found if getattr(c, "Type", "") in ("GuiCTextField", "GuiTextField")]
        for c in inputs + [c for c in found if c not in inputs]:
            if getattr(c, "Changeable", False):
                return c
        return found[0] if found else None

    def _enter_after_edit(self) -> None:
        """Enter after the tax code was typed. SAP re-draws the item detail tab strip meanwhile and a call made
        in that moment fails with 'The server threw an exception' (-2147417851): wait and try again."""
        s = self.s
        last = None
        for attempt in range(4):
            try:
                time.sleep(0.5 * attempt)
                if attempt:
                    s.say(f"  [ME21N] tax code Enter again (attempt {attempt + 1}) after: {str(last)[:80]}")
                    s.wait_ready()
                s.enter()
                handle_messages(s, "tax code", self.note, ignore=PRICE_OK)
                return
            except SapError:
                raise
            except Exception as exc:                          # COM error on a stale / busy SAP GUI
                last = exc
        raise SapError(f"SAP GUI did not accept Enter after the tax code: {str(last)[:160]}")

    def fill_tax_codes(self, count: int, code: str) -> int:
        """Tax code (MWSKZ) of every item that has none. Returns how many items were filled."""
        return sum(self.fill_tax_code_row(row, code) for row in range(count))

    def fill_tax_code_row(self, row: int, code: str) -> int:
        """Tax code of ONE item (item grid column when it takes input, else the item detail, Invoice tab).
        1 = filled, 0 = the item already had a tax code."""
        s = self.s
        cell = None
        try:
            _, cell = self._row_cell(row, "MEPO1211-MWSKZ")
            if not getattr(cell, "Changeable", True):
                s.say(f"  [ME21N] item {row + 1}: grid tax cell not editable - using the item detail")
                cell = None
        except SapError as exc:
            s.say(f"  [ME21N] item {row + 1}: no tax code column in the item grid ({str(exc)[:100]})")
        if cell is not None and self._tax_value(cell):
            s.say(f"  [ME21N] item {row + 1}: tax code '{cell.Text}' already set - kept")
            return 0
        if cell is None:
            cell = self._tax_detail_cell(row)
            if cell is None:
                raise SapError(f"Tax code field (MWSKZ) of item {row + 1} not found (item grid and item detail)")
            if self._tax_value(cell):
                s.say(f"  [ME21N] item {row + 1}: tax code '{cell.Text}' already set - kept")
                return 0
        s._show(cell, f"Item {row + 1}: tax code {code}")
        try:
            cell.Text = code
        except Exception as exc:
            raise SapError(f"Tax code of item {row + 1} could not be typed (type={getattr(cell, 'Type', '?')}, "
                           f"changeable={getattr(cell, 'Changeable', '?')}): {str(exc)[:120]}")
        self._enter_after_edit()
        s.say(f"  [ME21N] item {row + 1}: tax code {code} entered")   # the field object is stale after Enter - not read back
        return 1

    def check(self) -> str:
        """Step 12: Check icon. Errors raise PODataError (validation error, Buyer notified, no retry)."""
        s = self.s
        if not press_toolbar(s, "Check"):
            s.vkey(26)                                         # Ctrl+F2 = Check
        problems = []
        for _ in range(4):
            if s.popup_open():
                problems.append(s.popup_text())
                s.enter(1)
                continue
            break
        mt, txt = s.status()
        if mt in ("E", "A"):
            problems.append(txt)
        if problems:
            raise PODataError("PO check failed: " + " | ".join(p for p in problems if p))
        self.note(f"[check] {mt or 'ok'}: {txt}")
        return txt

    def save(self) -> tuple[str, str]:
        """Step 13: Save -> (po_number, status text). Raises SapError when SAP gave no PO number."""
        s = self.s
        s.vkey(11)
        popups = []
        for _ in range(5):
            if not s.popup_open():
                break
            ptxt = s.popup_text()
            popups.append(ptxt)
            self.note(f"[save] popup: {ptxt}")
            if s.exists("wnd[1]/usr/btnSPOP-OPTION1"):        # 'Save document?'  Yes
                s.find("wnd[1]/usr/btnSPOP-OPTION1").Press()
                s.wait_ready()
            else:
                s.enter(1)
        mt, txt = s.status()
        po = extract_po_number(txt)
        if not po:
            time.sleep(1.5)                                      # status bar is sometimes filled a moment later
            mt, txt = s.status()
            po = extract_po_number(txt) or extract_po_number(" ".join(popups))
        if mt in ("E", "A") and not po:
            raise SapError(f"[save] SAP refused saving: {txt}")
        return po, txt


# =============================================================================== ME9F
class Me9f:
    """Step 14: output of the new PO(s) via ME9F."""

    def __init__(self, s: SapSession, cfg: Config, note):
        self.s, self.cfg, self.note = s, cfg, note

    def output(self, po_numbers: list[str]) -> str:
        s, c = self.s, self.cfg
        leave_transaction(s)
        s.okcode("/nME9F")
        if s.transaction().upper() != "ME9F":
            raise SapError(f"Could not open ME9F ({s.status()[1] or s.screen_info()})")
        po_field = None
        for name in ("SO_EBELN-LOW", "S_EBELN-LOW", "EN_EBELN-LOW", "SO_EBELN"):
            po_field = s.find_name(name, required=False)
            if po_field is not None:
                break
        if po_field is None:
            raise SapError("ME9F purchasing-document field not found (record ME9F and set the field name in po_screen.py)")
        po_field.Text = po_numbers[0]
        if len(po_numbers) > 1:
            po_field_high = s.find_name(po_field.Name.replace("LOW", "HIGH"), required=False)
            if po_field_high is not None:
                po_field_high.Text = po_numbers[-1]
        if c.output_type:
            kschl = s.find_name("SO_KSCHL-LOW", required=False) or s.find_name("S_KSCHL-LOW", required=False)
            if kschl is not None:
                kschl.Text = c.output_type
        s.vkey(8)                                                 # Execute
        handle_messages(s, "ME9F list", self.note)
        grid = s.find("wnd[0]/usr/cntlGRID1/shellcont/shell", required=False)
        if grid is not None:
            n = s.grid_row_count(grid)
            if n == 0:
                raise SapError("ME9F shows no output message for the PO")
            grid.SelectedRows = f"0-{n - 1}"
        if not press_toolbar(s, "Output Messages", "Process", "Output", bar="wnd[0]/tbar[1]"):
            raise SapError("ME9F 'Output Messages' button not found")
        handle_messages(s, "ME9F output", self.note)
        mt, txt = s.status()
        self.note(f"[ME9F] {mt}: {txt}")
        return txt or "ME9F executed"
