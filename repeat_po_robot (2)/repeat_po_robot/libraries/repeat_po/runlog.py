"""Run log: everything the robot prints in the cmd window is written to a text file as well.

One file per DAY (repeat_po_log_YYYYMMDD.txt) in PO_LOG_DIR, every run of that day is appended to it; files older than PO_LOG_KEEP_DAYS days are removed.
Every line is flushed at once, so the file is complete even when SAP hangs or the window is closed.
"""
from __future__ import annotations

import time
from datetime import datetime
from pathlib import Path


class RunLog:
    def __init__(self, folder: Path, keep_days: int = 30):
        self.folder = Path(folder)
        self.keep_days = keep_days
        self.path: Path | None = None
        self._f = None

    def open(self) -> Path | None:
        if self._f is not None:
            return self.path
        try:
            self.folder.mkdir(parents=True, exist_ok=True)
            self._cleanup()
            self.path = self.folder / f"repeat_po_log_{datetime.now():%Y%m%d}.txt"
            self._f = open(self.path, "a", encoding="utf-8", buffering=1)
            self._f.write(f"\n===== Run started {datetime.now():%d.%m.%Y %H:%M:%S} =====\n")
        except OSError:                                    # a log problem must never stop the robot
            self._f = None
        return self.path

    def write(self, msg, level: str = "") -> None:
        if self._f is None:
            return
        try:
            tag = f"[{level}] " if level else ""
            for line in str(msg).splitlines() or [""]:
                self._f.write(f"{datetime.now():%H:%M:%S} {tag}{line}\n")
        except (OSError, ValueError):
            pass

    def close(self) -> None:
        if self._f is not None:
            try:
                self._f.close()
            except OSError:
                pass
            self._f = None

    def _cleanup(self) -> None:
        if self.keep_days <= 0:
            return
        limit = time.time() - self.keep_days * 86400
        for p in self.folder.glob("repeat_po_log_*.txt"):
            try:
                if p.stat().st_mtime < limit:
                    p.unlink()
            except OSError:
                pass


def mirror_console(logger_module, runlog: RunLog) -> None:
    """Make robot.api.logger copy what it prints in the cmd window (console / info+also_console / warn / error) to the file."""
    if getattr(logger_module, "_runlog_target", None) is not None:      # already patched: only point to the new file
        logger_module._runlog_target = runlog
        return
    logger_module._runlog_target = runlog
    o_console, o_info, o_warn, o_error = (logger_module.console, logger_module.info,
                                          logger_module.warn, logger_module.error)

    def console(msg, newline=True, stream="stdout"):
        o_console(msg, newline, stream)
        logger_module._runlog_target.write(msg)

    def info(msg, html=False, also_console=False):
        o_info(msg, html, also_console)
        if also_console:
            logger_module._runlog_target.write(msg)

    def warn(msg, html=False):
        o_warn(msg, html)
        logger_module._runlog_target.write(msg, "WARN")

    def error(msg, html=False):
        o_error(msg, html)
        logger_module._runlog_target.write(msg, "ERROR")

    logger_module.console, logger_module.info, logger_module.warn, logger_module.error = console, info, warn, error
