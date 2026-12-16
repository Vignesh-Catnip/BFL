"""
Central configuration for the KTFL Repeat PO robot.

Every value can be overridden with an environment variable (or a .env file in the
project root). Passwords are NEVER stored in code - set them as environment variables
or in the Windows credential store / Orchestrator vault and export them before the run.
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[2]


def _load_dotenv(path: Path) -> None:
    """Minimal .env loader. Real environment variables always win."""
    if not path.exists():
        return
    for raw in path.read_text(encoding="utf-8-sig").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        key, val = key.strip(), val.strip()
        if val[:1] in ('"', "'") and val.find(val[0], 1) > 0:
            val = val[1:val.find(val[0], 1)]
        else:
            val = re.split(r"\s+#", val, maxsplit=1)[0].strip()
        os.environ.setdefault(key, val)


def _env(name: str, default: str = "") -> str:
    return os.environ.get(name, default).strip()


def _env_bool(name: str, default: bool) -> bool:
    v = _env(name, "")
    return default if v == "" else v.lower() in ("1", "true", "yes", "y", "on")


def _env_float(name: str, default: float) -> float:
    v = _env(name, "")
    try:
        return default if v == "" else float(v)
    except ValueError:
        raise ValueError(f"{name} must be a number, got '{v}'") from None


def _env_int(name: str, default: int) -> int:
    v = _env(name, "")
    try:
        return default if v == "" else int(v)
    except ValueError:
        raise ValueError(f"{name} must be a whole number, got '{v}'") from None


VALID_MODES = ("CHECK", "CREATE")


@dataclass
class Config:
    # ---- SAP GUI -------------------------------------------------------------------------
    sap_logon_exe: str = r"C:\Program Files\SAP\FrontEnd\SAPGUI\saplogon.exe"
    sap_connection: str = ""              # SAP Logon pad entry description, e.g. "KTFL PRD"
    sap_client: str = ""
    sap_user: str = ""
    sap_password: str = ""
    sap_language: str = "EN"
    sap_multi_logon_option: str = "2"     # 1 = end other sessions, 2 = continue

    # number / date format of the SAP user (SU3 -> Defaults)
    sap_decimal_sep: str = "."
    sap_date_format: str = "%d.%m.%Y"

    # ---- ME5A filters (PR List) ----------------------------------------------------------
    material_filter: str = "Z*"                       # material number pattern
    purchasing_groups: str = "BUYER_FILE"             # BUYER_FILE = Buyer IDs of the Buyer_Codes file | or 07,33,19 comma-separated
    released_only: bool = True                        # only released PRs

    # ---- PO Creation (ME21N) -------------------------------------------------------------
    # CHECK  = fill + press Check (validate), do NOT save   (safe default for UAT)
    # CREATE = fill + Check + Save
    mode: str = "CHECK"
    po_doc_type_key: str = "ZREL"                     # key recorded in ME21N for Subcontract PO-Local (tried first)
    po_doc_type: str = "Subcontract PO-Local"       # drop-down text or key of the PO document type
    po_purch_org: str = "BFLH"                        # AS-IS step 6: purchasing organisation typed on ME21N
    expected_purch_org: str = "BFLH"                   # AS-IS step 8: value to VERIFY after PR is pulled in ("" = skip check)
    po_purch_group: str = ""                          # "" = purchasing group of the PR (ME5A column) is typed on the PO header
    expected_purch_group: str = ""                    # "" = just take what the PR brings
    company_code: str = ""                            # "" = keep what SAP proposes (BFL). Only typed when the field is empty
    approval_threshold: float = 0.0                   # PO value above this is NOT saved (APPROVAL_REQUIRED). 0 = off. TBC with process owner
    delivery_months: int = 1                          # delivery date = same day next month(s) + extra days (0 = use the sequential rule below)
    delivery_base: str = "SAP"                        # SAP = date SAP already shows in the item row (blank -> today) | TODAY
    delivery_extra_days: int = 1                      # 08.12.2026 -> 08.01.2027 -> 09.01.2027
    delivery_start_offset_days: int = 0               # first item delivery date = today + this
    delivery_step_days: int = 1                       # each next item = previous + this ("sequentially from current date")
    default_gross_price: float = 100.0                  # used when the input file has no price (AS-IS used Rs 100). 0 = price required

    # ME21N item-overview column technical names (change in .env if your layout differs)
    col_pr: str = "MEPO1211-BANFN"
    col_pr_item: str = "MEPO1211-BNFPO"
    col_gross_price: str = "MEPO1211-BRTWR"
    col_net_price: str = "MEPO1211-NETPR"
    col_delivery_date: str = "MEPO1211-EEIND"
    discount_condition: str = "RA01"                  # condition type used for the % discount (Conditions tab)

    # "" = full flow | "DELIVERY_DATE" = go up to the delivery-date edit, then leave ME21N (no Check, no Save)
    new_session: bool = True                          # ME21N runs in a second SAP window; the ME5A list stays open in the first
    stop_after: str = ""

    # ---- Input file (Buyer's negotiated rates) -------------------------------------------
    buyer_file: str = "Buyer_Codes.xlsx"              # in the input folder: Buyer ID (= purchasing group) -> buyer name / e-mail
    mail_test_to: str = ""                            # set = every Buyer mail goes to this address only (testing)
    po_incoterms: str = ""                            # header Incoterms (INCO1) typed before the items, e.g. FOR / EXW. Empty = not typed
    po_incoterms_place: str = ""                      # header Incoterms part 2 (INCO2), e.g. Pune
    input_file: str = ""                              # Excel/CSV: PR_NUMBER, PR_ITEM, GROSS_PRICE, DISCOUNT_PCT, NEGOTIATED_RATE
    input_sheet: str = ""                             # "" = first sheet

    # ---- ME9F (PO output) ----------------------------------------------------------------
    run_me9f: bool = True
    output_type: str = "NEU"                          # message type to process in ME9F

    # ---- Report / buyer notification -----------------------------------------------------
    send_mail: bool = False                           # PO_SEND_MAIL=true is needed before any Buyer mail is sent
    smtp_host: str = ""                               # "" = no e-mail, report file only
    smtp_port: int = 25
    mail_from: str = ""
    mail_to: str = ""                                 # comma separated Buyer addresses

    # ---- Timing / output -----------------------------------------------------------------
    wait_timeout: float = 30.0
    sap_response_timeout: float = 15.0
    sap_hard_restart: bool = True
    sap_kill_seconds: float = 30.0
    save_wait_timeout: float = 30.0
    poll_interval: float = 0.3
    screenshots: bool = False                         # PO_SCREENSHOTS=true -> PNG of the SAP screen at key steps / errors
    step_delay: float = 0.0                           # seconds to pause on every step (watch mode)
    max_consecutive_failures: int = 3                 # this many FAILED POs in a row -> stop the run (same error every time)
    max_pos: int = 0                                  # stop cleanly after this many POs were SAVED (0 = no limit). First real test: 1
    vendor_master_file: str = "vendor_master.csv"     # in the input folder: export of the vendor master (code, GSTIN, city, country)
    tax_mode: str = "ON_ERROR"                        # ON_ERROR = tax code only when the PO check asks for it | OFF
    tax_code_in_state: str = "9A"                     # vendor in Maharashtra
    tax_code_out_state: str = "9C"                    # vendor outside Maharashtra
    tax_code_foreign: str = ""                        # foreign vendor: empty = no rule -> validation error
    home_state_code: str = "27"                       # GSTIN state code of Maharashtra
    stop_on_error: bool = True                        # first error (exception / validation / SAP) -> stop the run, SAP screen stays as it is
    delivery_skip_weekdays: str = "6"                 # delivery date never on these weekdays (0=Mon ... 6=Sun) - moved to the next working day
    max_retries: int = 1                              # retry a PR once on SAP/tech error
    batch_limit: int = 100                            # max PRs per run
    input_dir: Path = field(default_factory=lambda: PROJECT_ROOT / "input")      # Buyer_Codes, vendor master
    output_dir: Path = field(default_factory=lambda: PROJECT_ROOT / "output")    # the Excel report only
    log_dir: Path = field(default_factory=lambda: PROJECT_ROOT / "log")          # text copy of the cmd window, one file per run
    log_keep_days: int = 30                           # run logs older than this are deleted (0 = keep all)

    def validate(self) -> None:
        self.mode = self.mode.upper()
        if self.mode not in VALID_MODES:
            raise ValueError(f"PO_MODE must be one of {VALID_MODES}, got '{self.mode}'")
        if self.sap_decimal_sep not in (".", ","):
            raise ValueError("SAP_DECIMAL_SEP must be '.' or ','")
        if self.stop_after not in ("", "PR_ITEMS", "DELIVERY_DATE"):
            raise ValueError("PO_STOP_AFTER must be empty, PR_ITEMS or DELIVERY_DATE")
        self.output_dir.mkdir(parents=True, exist_ok=True)
        if self.screenshots:
            (self.output_dir / "screenshots").mkdir(parents=True, exist_ok=True)

    def input_path(self, name: str) -> Path:
        """Input file: absolute path as given, else <input folder>/<name>. A file that is missing in the input folder is
        copied there from the project's own input folder (so the input folder is always complete)."""
        p = Path(name)
        if p.is_absolute():
            return p
        target = self.input_dir / p
        bundled = PROJECT_ROOT / "input" / p
        if not target.exists() and bundled.exists() and bundled.resolve() != target.resolve():
            try:
                target.parent.mkdir(parents=True, exist_ok=True)
                import shutil
                shutil.copy2(bundled, target)
            except OSError:
                return bundled
        return target

    @property
    def purchasing_group_list(self) -> list[str]:
        """PO_PURCHASING_GROUPS=07,33,19 -> those; BUYER_FILE (or empty) -> every Buyer ID of the Buyer_Codes file."""
        raw = self.purchasing_groups.strip()
        if raw.upper() in ("", "BUYER_FILE", "BUYERS", "EXCEL"):
            from .buyers import buyer_groups
            return buyer_groups(self.input_path(self.buyer_file))
        return [g.strip() for g in raw.split(",") if g.strip()]


def load_config() -> Config:
    _load_dotenv(PROJECT_ROOT / ".env")
    c = Config(
        sap_logon_exe=_env("SAP_LOGON_EXE", Config.sap_logon_exe),
        sap_connection=_env("SAP_CONNECTION", ""),
        sap_client=_env("SAP_CLIENT", Config.sap_client),
        sap_user=_env("SAP_USER", ""),
        sap_password=_env("SAP_PASSWORD", ""),
        sap_language=_env("SAP_LANGUAGE", Config.sap_language),
        sap_multi_logon_option=_env("SAP_MULTI_LOGON_OPTION", Config.sap_multi_logon_option),
        sap_decimal_sep=_env("SAP_DECIMAL_SEP", Config.sap_decimal_sep),
        sap_date_format=_env("SAP_DATE_FORMAT", Config.sap_date_format),
        material_filter=_env("PO_MATERIAL_FILTER", Config.material_filter),
        purchasing_groups=_env("PO_PURCHASING_GROUPS", Config.purchasing_groups),
        released_only=_env_bool("PO_RELEASED_ONLY", Config.released_only),
        mode=_env("PO_MODE", Config.mode),
        po_doc_type_key=_env("PO_DOC_TYPE_KEY", Config.po_doc_type_key),
        po_doc_type=_env("PO_DOC_TYPE", Config.po_doc_type),
        po_purch_org=_env("PO_PURCH_ORG", Config.po_purch_org),
        expected_purch_org=_env("PO_EXPECTED_PURCH_ORG", Config.expected_purch_org),
        po_purch_group=_env("PO_PURCH_GROUP", Config.po_purch_group),
        expected_purch_group=_env("PO_EXPECTED_PURCH_GROUP", Config.expected_purch_group),
        company_code=_env("PO_COMPANY_CODE", Config.company_code),
        approval_threshold=_env_float("PO_APPROVAL_THRESHOLD", Config.approval_threshold),
        delivery_months=_env_int("PO_DELIVERY_MONTHS", Config.delivery_months),
        delivery_base=_env("PO_DELIVERY_BASE", Config.delivery_base).upper(),
        delivery_extra_days=_env_int("PO_DELIVERY_EXTRA_DAYS", Config.delivery_extra_days),
        delivery_start_offset_days=_env_int("PO_DELIVERY_START_OFFSET_DAYS", Config.delivery_start_offset_days),
        delivery_step_days=_env_int("PO_DELIVERY_STEP_DAYS", Config.delivery_step_days),
        default_gross_price=_env_float("PO_DEFAULT_GROSS_PRICE", Config.default_gross_price),
        col_pr=_env("PO_COL_PR", Config.col_pr),
        col_pr_item=_env("PO_COL_PR_ITEM", Config.col_pr_item),
        col_gross_price=_env("PO_COL_GROSS_PRICE", Config.col_gross_price),
        col_net_price=_env("PO_COL_NET_PRICE", Config.col_net_price),
        col_delivery_date=_env("PO_COL_DELIVERY_DATE", Config.col_delivery_date),
        discount_condition=_env("PO_DISCOUNT_CONDITION", Config.discount_condition),
        new_session=_env_bool("PO_NEW_SESSION", Config.new_session),
        stop_after=_env("PO_STOP_AFTER", "").upper(),
        buyer_file=_env("PO_BUYER_FILE", Config.buyer_file),
        mail_test_to=_env("PO_MAIL_TEST_TO", ""),
        po_incoterms=_env("PO_INCOTERMS", ""),
        po_incoterms_place=_env("PO_INCOTERMS_PLACE", ""),
        input_file=_env("PO_INPUT_FILE", ""),
        input_sheet=_env("PO_INPUT_SHEET", ""),
        run_me9f=_env_bool("PO_RUN_ME9F", Config.run_me9f),
        output_type=_env("PO_OUTPUT_TYPE", Config.output_type),
        send_mail=_env_bool("PO_SEND_MAIL", Config.send_mail),
        smtp_host=_env("PO_SMTP_HOST", ""),
        smtp_port=_env_int("PO_SMTP_PORT", Config.smtp_port),
        mail_from=_env("PO_MAIL_FROM", ""),
        mail_to=_env("PO_MAIL_TO", ""),
        wait_timeout=_env_float("PO_WAIT_TIMEOUT", Config.wait_timeout),
        sap_response_timeout=_env_float("PO_SAP_RESPONSE_TIMEOUT", Config.sap_response_timeout),
        sap_hard_restart=_env_bool("PO_SAP_HARD_RESTART", Config.sap_hard_restart),
        sap_kill_seconds=_env_float("PO_SAP_KILL_SECONDS", Config.sap_kill_seconds),
        save_wait_timeout=_env_float("PO_SAVE_WAIT_TIMEOUT", Config.save_wait_timeout),
        poll_interval=_env_float("PO_POLL_INTERVAL", Config.poll_interval),
        screenshots=_env_bool("PO_SCREENSHOTS", Config.screenshots),
        step_delay=_env_float("PO_STEP_DELAY", Config.step_delay),
        max_consecutive_failures=_env_int("PO_MAX_CONSECUTIVE_FAILURES", Config.max_consecutive_failures),
        max_retries=_env_int("PO_MAX_RETRIES", Config.max_retries),
        max_pos=_env_int("PO_MAX_POS", Config.max_pos),
        vendor_master_file=_env("PO_VENDOR_MASTER_FILE", Config.vendor_master_file),
        tax_mode=_env("PO_TAX_MODE", Config.tax_mode).upper(),
        tax_code_in_state=_env("PO_TAX_CODE_IN_STATE", Config.tax_code_in_state),
        tax_code_out_state=_env("PO_TAX_CODE_OUT_STATE", Config.tax_code_out_state),
        tax_code_foreign=_env("PO_TAX_FOREIGN", ""),
        home_state_code=_env("PO_HOME_STATE_CODE", Config.home_state_code),
        stop_on_error=_env_bool("PO_STOP_ON_ERROR", Config.stop_on_error),
        delivery_skip_weekdays=_env("PO_DELIVERY_SKIP_WEEKDAYS", Config.delivery_skip_weekdays),
        batch_limit=_env_int("PO_BATCH_LIMIT", Config.batch_limit),
        input_dir=Path(_env("PO_INPUT_DIR", str(PROJECT_ROOT / "input"))),
        output_dir=Path(_env("PO_OUTPUT_DIR", str(PROJECT_ROOT / "output"))),
        log_dir=Path(_env("PO_LOG_DIR", str(PROJECT_ROOT / "log"))),
        log_keep_days=_env_int("PO_LOG_KEEP_DAYS", 30),
    )
    c.validate()
    return c
