"""PO creation report (TO-BE step 15) and Buyer notification (exception / validation-error paths)."""
from __future__ import annotations

import smtplib
from dataclasses import asdict, dataclass
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

from .config import Config

# status values
CREATED = "CREATED"                    # PO saved in SAP
CHECKED = "CHECKED"                    # CHECK mode: filled + validated, nothing saved
EXCEPTION = "EXCEPTION"                # source of supply missing / PR not in list  -> Buyer notified, PR skipped
VALIDATION_ERROR = "VALIDATION_ERROR"  # ME21N check failed / data problem          -> Buyer notified, not retried
APPROVAL_REQUIRED = "APPROVAL_REQUIRED"  # above threshold, PO not saved
FAILED = "FAILED"                      # SAP / technical error before saving
UNKNOWN = "UNKNOWN"                    # error while saving - PO may exist, check ME23N / ME2L

NEEDS_BUYER = (EXCEPTION, VALIDATION_ERROR, APPROVAL_REQUIRED, FAILED, UNKNOWN)

COLUMNS = ["row_no", "pr_number", "pr_item", "vendor", "status", "po_number", "net_price",
           "delivery_date", "output_status", "message", "purch_group", "buyer"]


@dataclass
class Result:
    row_no: int
    pr_number: str
    pr_item: str
    vendor: str = ""
    status: str = ""
    po_number: str = ""
    net_price: float | None = None
    delivery_date: str = ""
    output_status: str = ""
    message: str = ""
    purch_group: str = ""
    buyer: str = ""
    buyer_email: str = ""


def write_report(results: list[Result], cfg: Config) -> Path:
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PO creation report"
    ws.append([c.upper() for c in COLUMNS])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="305496")
    colors = {CREATED: "C6EFCE", CHECKED: "DDEBF7", EXCEPTION: "FFEB9C", VALIDATION_ERROR: "FFC7CE",
              APPROVAL_REQUIRED: "FFEB9C", FAILED: "FFC7CE", UNKNOWN: "FFC7CE"}
    for r in results:
        d = asdict(r)
        ws.append([d[c] for c in COLUMNS])
        fill = colors.get(r.status)
        if fill:
            ws.cell(row=ws.max_row, column=COLUMNS.index("status") + 1).fill = PatternFill("solid", fgColor=fill)
    for i, c in enumerate(COLUMNS, 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = 70 if c == "message" else 18
    ws.freeze_panes = "A2"

    # summary sheet
    sm = wb.create_sheet("Summary")
    counts: dict[str, int] = {}
    for r in results:
        counts[r.status] = counts.get(r.status, 0) + 1
    sm.append(["Run", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    sm.append(["Mode", cfg.mode])
    sm.append(["PR lines", len(results)])
    for k, v in sorted(counts.items()):
        sm.append([k, v])

    # one line per Buyer (purchasing group)
    bb = wb.create_sheet("By Buyer")
    bb.append(["PURCH_GROUP", "BUYER", "E-MAIL", "PR LINES", "NEEDS ATTENTION"])
    for (grp, name, mail), rs in sorted(_by_buyer(results).items()):
        bb.append([grp, name, mail, len(rs), sum(1 for r in rs if r.status in NEEDS_BUYER)])

    out = cfg.output_dir / f"repeat_po_report_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb.save(out)
    return out


def summary_text(results: list[Result], cfg: Config) -> str:
    counts: dict[str, int] = {}
    for r in results:
        counts[r.status] = counts.get(r.status, 0) + 1
    lines = [f"Repeat PO run ({cfg.mode} mode): {len(results)} PR line(s)"]
    lines += [f"  {k}: {v}" for k, v in sorted(counts.items())]
    todo = [r for r in results if r.status in NEEDS_BUYER]
    if todo:
        lines.append("")
        lines.append("Needs the Buyer's attention:")
        for r in todo:
            lines.append(f"  PR {r.pr_number}/{r.pr_item} [{r.status}] {r.message}")
    return "\n".join(lines)


def _by_buyer(results: list[Result]) -> dict[tuple[str, str, str], list[Result]]:
    out: dict[tuple[str, str, str], list[Result]] = {}
    for r in results:
        out.setdefault((r.purch_group or "-", r.buyer or "(no buyer in Buyer_Codes)", r.buyer_email), []).append(r)
    return out


def notify_buyer(results: list[Result], report: Path, cfg: Config) -> str:
    """TO-BE step 15: every Buyer gets the lines of his own purchasing group (exceptions / validation errors included),
    the full report is attached. Without PO_SMTP_HOST nothing is sent. PO_MAIL_TEST_TO redirects every mail (testing).
    Never raises - a mail problem must not fail the run."""
    parts = []
    for (grp, name, mail), rs in sorted(_by_buyer(results).items()):
        bad = sum(1 for r in rs if r.status in NEEDS_BUYER)
        parts.append(f"{name} (group {grp}): {len(rs)} line(s), {bad} need attention")
    overview = "; ".join(parts) or "no lines"
    if not cfg.send_mail or not cfg.smtp_host:
        return f"no e-mail sent (mail is off: PO_SEND_MAIL=false). Buyers: {overview}"
    sent, problems = [], []
    try:
        with smtplib.SMTP(cfg.smtp_host, cfg.smtp_port, timeout=30) as smtp:
            for (grp, name, mail), rs in sorted(_by_buyer(results).items()):
                to = cfg.mail_test_to or mail or cfg.mail_to
                if not to:
                    problems.append(f"{name} (group {grp}): no e-mail address")
                    continue
                msg = EmailMessage()
                msg["Subject"] = f"Repeat PO report - purchasing group {grp}: {len(rs)} PR line(s), " \
                                 f"{sum(1 for r in rs if r.status == CREATED)} PO(s) created"
                msg["From"] = cfg.mail_from or "repeat-po-robot@localhost"
                msg["To"] = to
                msg.set_content(f"Dear {name},\n\n" + summary_text(rs, cfg))
                msg.add_attachment(report.read_bytes(), maintype="application",
                                   subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=report.name)
                smtp.send_message(msg)
                sent.append(to)
    except Exception as exc:
        return f"e-mail failed: {exc}"
    return f"report e-mailed to {', '.join(sent) or 'nobody'}" + (f" | not sent: {'; '.join(problems)}" if problems else "")
