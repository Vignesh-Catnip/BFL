# KTFL Repeat PO Robot (PR -> PO)

Robot Framework + Python (SAP GUI Scripting), same architecture as the MIRO robot.
Implements the **TO-BE Repeat PO flowchart**.

## Setup (robot PC, Windows)
1. `pip install -r requirements.txt`
2. SAP GUI: *Enable scripting* ON, *Notify when a script attaches* OFF (Basis: `sapgui/user_scripting = TRUE`)
3. Copy `.env.example` to `.env` and fill in `SAP_CONNECTION`, `SAP_USER`, `SAP_PASSWORD`, `PO_INPUT_FILE`
4. Buyer prepares the input file - see `input/sample_input.csv`
   (`PR_NUMBER, PR_ITEM, GROSS_PRICE, DISCOUNT_PCT, NEGOTIATED_RATE`; if `NEGOTIATED_RATE` is filled it is the price typed in)

## Run
```
run_repeat_po.bat                      (uses PO_INPUT_FILE from .env)
run_repeat_po.bat input\today.xlsx     (override the input file)
```
`PO_MODE=CHECK` (default) fills everything and presses *Check* in ME21N but **never saves**.
Switch to `PO_MODE=CREATE` only after CHECK runs look right. Results: `output/repeat_po_report_*.xlsx`
(+ e-mail to the Buyer if `PO_SMTP_HOST` / `PO_MAIL_TO` are set), `output/log.html`, `output/screenshots/`.

## Flowchart -> code
| TO-BE step | Where |
|---|---|
| 1 Input file | `input_reader.py`, keyword *Read Buyer Input File* |
| 2-4 ME5A, filter, vendor / source of supply | `po_screen.Me5a` (IDs from your recording), *Load PR List From SAP*, *Match Input With PR List* |
| Source of Supply? NO | `rules.source_of_supply_error` -> `EXCEPTION`, PR skipped, in report |
| 6-9 ME21N header, PR + item, org / group check | `Me21n.set_doc_type / set_vendor / set_org_data / add_pr_item / verify_org_data` |
| 10 gross price, discount, rate | `Me21n.set_price` (net price in SAP is compared with gross x (1 - discount)) |
| 11 delivery dates | `rules.delivery_dates` (today + offset, +step per item) |
| 12 Check / Validation successful? NO | `Me21n.check` -> `VALIDATION_ERROR`, never retried |
| Approval threshold (note 5) | `PO_APPROVAL_THRESHOLD` -> `APPROVAL_REQUIRED`, not saved |
| 13 Save | `Me21n.save` -> PO number |
| 14 ME9F | `Me9f.output` (failure here never changes the PO status) |
| More PRs? loop / 15 report | one PO **per vendor** in a loop; `report.py` |

Statuses: `CREATED, CHECKED, EXCEPTION, VALIDATION_ERROR, APPROVAL_REQUIRED, FAILED` (SAP/tech error, retried once
before Save), `UNKNOWN` (error *during* Save - PO may exist, check ME23N/ME2L, never retried).

## Must be verified against your SAP (not recorded yet)
The ME5A part uses your recorded IDs. ME21N and ME9F use standard SAP technical names - run in CHECK mode with
`PO_STEP_DELAY=1.5` and watch; record a script for any step that stops and send it over:
- ME21N item column names (`PO_COL_*`; the **gross price** column must be visible in the item overview layout)
- Discount entry on the item *Conditions* tab (`PO_DISCOUNT_CONDITION`, sign of the value - the net-price check will catch a wrong sign)
- ME9F selection field names and the *Output Messages* button
- Open points in the flowchart: purch. org typed `BFLH` (AS-IS step 6) vs verified `PFH` (step 8); approval threshold;
  meaning of "sequential" delivery dates; bot trigger (scheduled / on demand)

## Tests (no SAP needed)
`python -m pytest tests` - input file, rules, report, and the whole `.robot` flow against a fake SAP
(exceptions, validation error, approval, retry, save-timeout, ME9F, CHECK mode).

## Without Excel (current default in .env.example)
`PO_INPUT_FILE=` empty -> no Excel. The robot takes every released PR line of purchasing groups `07,33,19` (`PO_PURCHASING_GROUPS`)
straight from ME5A, price = `PO_DEFAULT_GROSS_PRICE` (100), no discount. `PO_STOP_AFTER=DELIVERY_DATE` -> ME21N is left
right after the delivery dates are entered (no Check, no Save). Clear it for the full flow.

## No-Excel mode: PR after PR
For every PR that has a vendor code in the ME5A column "Desired Vendor" (lines without vendor are never clicked):
open the PR line -> read PR number, items, vendor -> F3 -> ME21N (doc type, vendor, purch org, PR + item 1, same PR + item 2 ...)
-> leave ME21N -> ME5A is started again -> next PR. One PO per PR (per vendor of that PR).

## Buyer list and the full TO-BE flow (no save)
* `input/Buyer_Codes.xlsx` = the Buyer list (Buyer ID = purchasing group: 07 A L Kamble, 19 K R Pandare, 33 Swapnil Parab ...).
  The report has the columns PURCH_GROUP / BUYER and a sheet "By Buyer". With `PO_SMTP_HOST` set, every Buyer gets
  the mail for his own group (`PO_MAIL_TEST_TO` sends all mails to one address while testing).
* Flow per PR (`PO_MODE=CHECK`, `PO_STOP_AFTER=` empty): ME5A -> vendor rows -> PR display -> ME21N (ZREL, vendor, BFLH)
  -> PR + item -> price 100 (Conditions tab) -> delivery date (today + 1 month + 1 day) -> **Check** -> leave without saving.
  Check errors = VALIDATION_ERROR, listed for the Buyer in the report. `PO_MODE=CREATE` saves, ME9F follows.
* Incoterms: if Check says "Enter Incoterms" set `PO_INCOTERMS` (and `PO_INCOTERMS_PLACE`) in `.env`.
