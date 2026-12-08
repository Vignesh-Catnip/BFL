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
           "delivery_date", "output_status", "message"]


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


def notify_buyer(results: list[Result], report: Path, cfg: Config) -> str:
    """Mail the report to PO_MAIL_TO. Returns a short status (never raises - a mail problem must not fail the run)."""
    if not cfg.smtp_host or not cfg.mail_to:
        return "no e-mail sent (PO_SMTP_HOST / PO_MAIL_TO not set) - report file only"
    try:
        msg = EmailMessage()
        msg["Subject"] = f"Repeat PO report - {len(results)} PR line(s), " \
                         f"{sum(1 for r in results if r.status == CREATED)} PO line(s) created"
        msg["From"] = cfg.mail_from or "repeat-po-robot@localhost"
        msg["To"] = cfg.mail_to
        msg.set_content(summary_text(results, cfg))
        msg.add_attachment(report.read_bytes(), maintype="application",
                           subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=report.name)
        with smtplib.SMTP(cfg.smtp_host, cfg.smtp_port, timeout=30) as smtp:
            smtp.send_message(msg)
        return f"report e-mailed to {cfg.mail_to}"
    except Exception as exc:
        return f"e-mail failed: {exc}"
