# -*- coding: utf-8 -*-
"""
PH Probation review reminder emails - DL only, Middle/Final two groups.

- All reminders use the DL batch templates (grouped per manager).
- Two reminder groups, each keyed to its own evaluation due date, with the
  same three reminder stages per group (First / Escalation / Overdue):
    Middle  : "Middle 日期"        (auto = Hire Date + 3 months)
    Final   : "5 Months 评估日期"  (auto = Hire Date + 5 months)
      - First Reminder     : 14-21 days before the due date
      - Escalation Reminder: 1-7 days before the due date
      - Overdue            : due date passed, evaluation not received
- Evaluation result is recorded as Pass / Fail for each group.
    - Middle result = Fail  -> highlighted (red, bold) inside Final reminder emails; no extra email.
    - Final result  = Fail  -> extra "Final Fail Notification" email to the Manager, CC HRBP (HR Manager).
- Middle / 5-Months dates are computed in memory from the Hire Date when blank.
  They are NOT written back to the workbook, and non-blank cells are never
  overwritten (a formula or an unrecognised text date is left untouched with a warning).

Gating rules (stage handoff, never go back):
    - While the person is in the MIDDLE phase, only Middle reminders fire
      (and only while "Middle Result" is empty; once it has any value, Middle
      reminders stop).
    - Once the FINAL stage becomes actionable (the 5-Months date is within a
      reminder window or overdue), ONLY the Final email fires — the earlier
      Middle stage (including Middle Overdue) is never sent. So when BOTH the
      3-month and 5-month evaluations are overdue, only the Final Overdue email
      is sent.
    - Once "Final Result" has any value, only the Final Fail Notification can fire.

Sending is made crash-safe:
    - a writability pre-check refuses to start while the workbook is open in Excel;
    - the workbook is saved after every manager/action batch (not once at the end);
    - an append-only journal (sent_journal.jsonl in the log/ folder) records every
      successful send as a LOG ONLY — whether a status was sent is decided solely
      by the workbook's sent-date columns.

Default workbook:
    DEV/data/21Probation - PH/Probation_Review_Tracking_Template.xlsx

Requirements:
    pip install openpyxl pywin32

Run:
    python "21 my_send_probation_review_reminders.py"                 # send
    python "21 my_send_probation_review_reminders.py" --dry-run       # open compose windows, no send / no writes
    python "21 my_send_probation_review_reminders.py" --outlook-mode draft   # save drafts, no send / no writes
"""

import argparse
import calendar
import csv
import html as htmlmod
import json
import os
import re
import shutil
import sys
import traceback
import xml.sax.saxutils as saxutils
import zipfile
from collections import defaultdict
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import tkinter as tk
from tkinter import filedialog, messagebox

from openpyxl import load_workbook

try:
    import pythoncom
    import win32com.client as win32
except ImportError:
    pythoncom = None
    win32 = None

# ---------------------------------------------------------------------------
# Web-run awareness
# ---------------------------------------------------------------------------

def is_web_run() -> bool:
    """True when launched by the DEV web workbench (it sets DOCUSIGN_WORKBENCH_WEB).

    A web run has no interactive display, so results must be written to stdout
    (captured in the online run log) instead of popped in a tkinter dialog."""
    return bool(os.environ.get("DOCUSIGN_WORKBENCH_WEB"))


# Popups are only used by a frozen build without a console (PyInstaller exe);
# everything else prints to stdout (safe for automation / logs).
def _want_popup() -> bool:
    return getattr(sys, "frozen", False) and sys.stdout is None


def notify_user(title: str, message: str, warn: bool = False):
    """Surface a message: a tkinter dialog when interactive popups are enabled,
    otherwise a line on stdout (so web runs / scheduled tasks / CI capture it)."""
    if _want_popup():
        if warn:
            messagebox.showwarning(title, message)
        else:
            messagebox.showinfo(title, message)
    else:
        print(f"[{title}] {message}")


# When bundled by PyInstaller, __file__ lives in a temp _MEI dir.
# Resolve the real base directory to the executable's folder instead.
BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
# The live tracking workbook and appraisal files all live in the unified data
# folder (DEV/data/21Probation - PH), NOT in the script folder. Default there.
DATA_DIR = BASE_DIR.parent / "data" / BASE_DIR.name
try:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
except OSError:
    pass  # read-only environment: default folder may be unavailable, that is fine
# Operational logs (skipped-window, send journal, run CSV) go here, not next to
# the workbook, so the data folder stays clean. Backups remain under the workbook.
LOG_DIR = DATA_DIR / "log"
try:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
except OSError:
    pass
DEFAULT_FOLDER = DATA_DIR
# Tracking workbook was renamed by the user to "PH Probation_Review_Tracking_Template.xlsx"
DEFAULT_TEMPLATE = DEFAULT_FOLDER / "PH Probation_Review_Tracking_Template.xlsx"
# Working directory setting (persisted in the script folder so it survives runs).
WORKDIR_CONFIG = BASE_DIR / "workdir.json"


def load_workdir() -> Path:
    """Return the last chosen working (data) directory, or the default data folder."""
    try:
        if WORKDIR_CONFIG.exists():
            data = json.loads(WORKDIR_CONFIG.read_text(encoding="utf-8"))
            path = data.get("workdir")
            if path and Path(path).is_dir():
                return Path(path)
    except Exception:
        pass
    return DEFAULT_FOLDER


def load_last_workbook(workdir: Path) -> Optional[str]:
    """Return the last selected workbook path persisted in <workdir>/last_workbook.json, or None."""
    cfg = workdir / "last_workbook.json"
    try:
        if cfg.exists():
            data = json.loads(cfg.read_text(encoding="utf-8"))
            path = data.get("last_workbook")
            if path and Path(path).exists():
                return path
    except Exception:
        pass
    return None


def save_last_workbook(path: str, workdir: Path) -> None:
    """Persist the selected workbook path to <workdir>/last_workbook.json."""
    try:
        cfg = workdir / "last_workbook.json"
        cfg.write_text(
            json.dumps({"last_workbook": str(path)}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except Exception:
        pass


def pick_workbook(workdir: Path, last: Optional[str] = None) -> Optional[str]:
    """Show a file picker dialog rooted at the working directory.

    Defaults to the last selected file inside that directory (if any).
    Returns the chosen path, or None if the user cancels / no display is available.
    """
    root = None
    try:
        root = tk.Tk()
        root.withdraw()
        root.attributes('-topmost', True)
        root.lift()
        root.focus_force()
        try:
            initial_dir = str(workdir)
            if last and Path(last).parent == workdir:
                initial_file = Path(last).name
            else:
                initial_file = str(DEFAULT_TEMPLATE)
            path = filedialog.askopenfilename(
                title="Select Probation Review Tracking Workbook",
                initialdir=initial_dir,
                initialfile=Path(initial_file).name,
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            )
        finally:
            root.attributes('-topmost', False)
        return path or None
    except tk.TclError:
        print("Cannot open the file dialog (no display in this environment). Please pass --workbook to select the workbook.")
        return None
    finally:
        if root is not None:
            try:
                root.destroy()
            except Exception:
                pass


TRACKING_SHEET = "Tracking"
SEND_LOG_SHEET = "Send_Log"
DL_SHEET = "DL"

# Column names used by the script.
# Middle / 5-Months dates are computed in memory from the Hire Date and are
# intentionally NOT written to the workbook (the sheet has no such columns).
HIRE_DATE_COL = "Hire Date"
MIDDLE_DATE_COL = "Middle 日期"
MIDDLE_RESULT_COL = "Middle Result"
FINAL_DATE_COL = "5 Months 评估日期"
FINAL_RESULT_COL = "Final Result"
COST_CENTER_COL = "Cost Center Name"
JOB_TITLE_COL = "GJF Title Job Title"

NEW_TRACKING_COLUMNS = [
    COST_CENTER_COL, JOB_TITLE_COL,
    MIDDLE_RESULT_COL, "Middle Feedback Returned Date",
    "Middle -3W Sent Date", "Middle -1W Sent Date", "Middle Overdue Sent Date",
    FINAL_RESULT_COL, "Final Feedback Returned Date",
    "Final -3W Sent Date", "Final -1W Sent Date", "Final Overdue Sent Date",
    "Final Fail Sent Date",
    "Notification Stage", "Last Updated",
]

# action type -> sent-date column written after a successful send
STAGE_COLUMNS = {
    "Middle First Reminder": "Middle -3W Sent Date",
    "Middle Escalation Reminder": "Middle -1W Sent Date",
    "Middle Overdue": "Middle Overdue Sent Date",
    "Final First Reminder": "Final -3W Sent Date",
    "Final Escalation Reminder": "Final -1W Sent Date",
    "Final Overdue": "Final Overdue Sent Date",
    "Final Fail Notification": "Final Fail Sent Date",
}

REQUIRED_TEMPLATE_TYPES = [
    "Middle First Reminder", "Middle Escalation Reminder", "Middle Overdue",
    "Final First Reminder", "Final Escalation Reminder", "Final Overdue",
    "Final Fail Notification",
]

# Reminder stage suffixes keyed by remaining-days windows (relative to the group's date).
WEEK_STAGES = [
    (14, 21, "First Reminder"),
    (1, 7, "Escalation Reminder"),
    (None, 0, "Overdue"),
]

# Deterministic day-range label used for the {{Days}} placeholders so a batch that
# mixes 14-day and 21-day rows does not show a wrong per-row figure in the subject.
STAGE_DAYS_LABEL = {
    "First Reminder": "14-21 days",
    "Escalation Reminder": "1-7 days",
    "Overdue": "overdue",
}

# Columns of the DL batch email table: (display label, source column or None=computed).
# Middle reminders carry basic info + the expected feedback date only.
BATCH_HEADERS_MIDDLE = [
    ("EMPID", "EMPID"),
    ("Employee Name", None),
    ("Cost Center Name", COST_CENTER_COL),
    ("Hire Date", "Hire Date"),
    ("GJF Title Job Title", JOB_TITLE_COL),
    ("Probation End Date", "Probationary Period End Date"),
    ("Expected Feedback Date", None),
    ("Remaining Days", None),
    ("Action Type", None),
]

# Final reminders additionally show the 5-Months date as the expected feedback date
# and the Middle evaluation result (Final result is handled by the Fail notification).
BATCH_HEADERS_FINAL = [
    ("EMPID", "EMPID"),
    ("Employee Name", None),
    ("Cost Center Name", COST_CENTER_COL),
    ("Hire Date", "Hire Date"),
    ("GJF Title Job Title", JOB_TITLE_COL),
    ("Middle Date", MIDDLE_DATE_COL),
    ("Probation End Date", "Probationary Period End Date"),
    ("Expected Feedback Date", None),
    ("Remaining Days", None),
    ("Action Type", None),
    ("Middle Result", MIDDLE_RESULT_COL),
]

# Final Fail Notification: highlights the FAIL result(s); no feedback-date column.
BATCH_HEADERS_FAIL = [
    ("EMPID", "EMPID"),
    ("Employee Name", None),
    ("Cost Center Name", COST_CENTER_COL),
    ("Hire Date", "Hire Date"),
    ("GJF Title Job Title", JOB_TITLE_COL),
    ("Probation End Date", "Probationary Period End Date"),
    ("Action Type", None),
    ("Middle Result", MIDDLE_RESULT_COL),
    ("Final Result", FINAL_RESULT_COL),
]

# Display label overrides for the Action Type column in the email tables.
ACTION_DISPLAY = {
    "Final Fail Notification": "Termination Process Required",
}


def batch_headers_for(action_type: str) -> List[tuple]:
    """Return the email-table columns for the given action type."""
    if action_type == "Final Fail Notification":
        return BATCH_HEADERS_FAIL
    if action_type.startswith("Middle"):
        return BATCH_HEADERS_MIDDLE
    return BATCH_HEADERS_FINAL

# CC columns by action type (HR Manager doubles as HRBP).
CC_COLUMNS = {
    "Middle Overdue": ("2nd Manager Email", "HR Manager"),
    "Final Overdue": ("2nd Manager Email", "HR Manager"),
    "Final Fail Notification": ("HR Manager",),
}

# Every workbook column referenced by the email tables / CC logic. Missing ones
# are warned about at startup so a renamed/removed column never silently renders
# an empty cell. The two virtual date columns are intentionally not in the sheet.
REFERENCED_COLUMNS = {src for hdrs in (BATCH_HEADERS_MIDDLE, BATCH_HEADERS_FINAL, BATCH_HEADERS_FAIL)
                      for _, src in hdrs if src}
REFERENCED_COLUMNS.update(c for cols in CC_COLUMNS.values() for c in cols)
REFERENCED_COLUMNS.update([HIRE_DATE_COL, MIDDLE_RESULT_COL, FINAL_RESULT_COL,
                           "First Name", "Last Name", "Manager Email", "Manager Name"])
VIRTUAL_COLUMNS = {MIDDLE_DATE_COL, FINAL_DATE_COL}

# Assessment form attached to the Middle/Final reminder emails (not the Fail notification).
# Expected to sit in the same folder as the tracking workbook (record data folder).
ASSESSMENT_FORM_NAME = "TEPH-HRM-F14- Rev.01-  EMPLOYEE CONFIRMATION ASSESSMENT FORM.xlsx"
ATTACH_FORM_ACTIONS = {t for t in REQUIRED_TEMPLATE_TYPES if t != "Final Fail Notification"}

# Optional: Outlook account used as the sender, e.g. "hr@example.com".
# Leave empty to use the Outlook default account. If the configured account
# is not found in Outlook, the default account is used as a fallback.
SENDER_EMAIL = ""

# When True, a row is considered already processed once its relevant sent-date
# column has any value (and, additionally, if today's journal records the send).
SKIP_IF_SENT_DATE_SET = True

# Number of dated backups to keep in the backup/ folder.
BACKUP_KEEP = 5

# Per-cell font style for the DL batch table. Applied to every <td>/<th> so
# Outlook/Word (which does not reliably inherit font-size from <table>) keeps
# every column the same size.
_BATCH_CELL_STYLE = "font-family:Arial;font-size:10.5pt;"

_PLACEHOLDER_RE = re.compile(r"\{\{[^}]*\}\}")

# Headers we have already warned about (avoid spamming the same warning).
_missing_warned = set()


@dataclass
class RowItem:
    excel_row: int
    values: Dict[str, Any]
    remaining_days: int
    action_type: str
    relevant_date_column: Optional[str]


def norm_header(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def norm_text(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def as_date(value: Any) -> Optional[date]:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = norm_text(value)
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def normalize_result(value: Any) -> str:
    """Return 'pass'/'fail' for known values, else the lowercased raw text
    (used only to detect unrecognised non-empty values for warnings)."""
    return norm_text(value).lower()


def html_escape(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (date, datetime)):
        return value.strftime("%Y-%m-%d")
    return htmlmod.escape(str(value))


def get_employee_name(values: Dict[str, Any]) -> str:
    return f"{norm_text(values.get('First Name'))} {norm_text(values.get('Last Name'))}".strip()


def expected_feedback_date(item: RowItem) -> Optional[date]:
    """Feedback due date shown in the email table.

    For 3-month (Middle) reminders the manager must submit feedback 7 days
    before the Middle date; for 5-month (Final) reminders, 14 days before the
    5-Months date. Returns None when the due date is unavailable.
    """
    if item.action_type.startswith("Middle"):
        d = as_date(item.values.get(MIDDLE_DATE_COL))
        return (d - timedelta(days=7)) if d else None
    d = as_date(item.values.get(FINAL_DATE_COL))
    return (d - timedelta(days=14)) if d else None


def add_months(d: date, months: int) -> date:
    """Return the date `months` months after `d`, clamping the day to month length."""
    m = d.month - 1 + months
    y = d.year + m // 12
    m = m % 12 + 1
    day = min(d.day, calendar.monthrange(y, m)[1])
    return date(y, m, day)


def find_header_row(ws) -> int:
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20)):
        values = [norm_header(c.value) for c in row]
        if "EMPID" in values and "Manager Email" in values and "Hire Date" in values:
            return row[0].row
    raise ValueError("Cannot find header row. Required headers: EMPID, Manager Email, Hire Date.")


def build_header_map(ws, header_row: int) -> Dict[str, int]:
    headers = {}
    for cell in ws[header_row]:
        header = norm_header(cell.value)
        if header:
            headers[header] = cell.column
    return headers


def get_cell(ws, row: int, headers: Dict[str, int], header: str) -> Any:
    col = headers.get(header)
    return ws.cell(row, col).value if col else None


def _warn_missing_column(header: str, row: int) -> None:
    if header in _missing_warned:
        return
    print(f"  Warning: column '{header}' is missing in the worksheet; write skipped (row {row})")
    _missing_warned.add(header)


def set_cell(ws, row: int, headers: Dict[str, int], header: str, value: Any) -> bool:
    col = headers.get(header)
    if not col:
        _warn_missing_column(header, row)
        return False
    ws.cell(row, col).value = value
    return True


def _write_date_cell(ws, row: int, headers: Dict[str, int], header: str, value: Any) -> bool:
    col = headers.get(header)
    if not col:
        _warn_missing_column(header, row)
        return False
    cell = ws.cell(row, col)
    cell.value = value
    if isinstance(value, (date, datetime)):
        cell.number_format = "yyyy-mm-dd"
    return True


def ensure_tracking_columns(ws, header_row: int) -> Dict[str, int]:
    """Append any missing new columns to the Tracking header row and return the header map."""
    headers = build_header_map(ws, header_row)
    if all(h in headers for h in NEW_TRACKING_COLUMNS):
        return headers
    last_col = max(c.column for c in ws[header_row] if c.value)
    src = ws.cell(header_row, last_col)
    for name in NEW_TRACKING_COLUMNS:
        if name in headers:
            continue
        last_col += 1
        cell = ws.cell(header_row, last_col, name)
        cell.font = copy(src.font)
        cell.fill = copy(src.fill)
        cell.border = copy(src.border)
        cell.alignment = copy(src.alignment)
        cell.number_format = src.number_format
    return build_header_map(ws, header_row)


def auto_fill_dates(ws, row: int, headers: Dict[str, int], values: Dict[str, Any],
                    warned_unparseable: set) -> None:
    """Compute Middle / 5-Months dates from the Hire Date when the cell is blank.

    The dates are used in memory only (never written back). A non-blank cell is
    never overwritten: if it does not parse as a date (e.g. a formula or a text
    date in an unknown format) a warning is emitted and the cell is left alone.
    """
    hire = as_date(values.get(HIRE_DATE_COL))
    if not hire:
        return
    for col, months in ((MIDDLE_DATE_COL, 3), (FINAL_DATE_COL, 5)):
        raw = get_cell(ws, row, headers, col)
        if raw is None or (isinstance(raw, str) and not raw.strip()):
            # blank -> compute in memory (design: dates are not stored)
            values[col] = add_months(hire, months)
            continue
        parsed = as_date(raw)
        if parsed is None:
            if (row, col) not in warned_unparseable:
                print(f"  Warning: row {row} {col} value cannot be parsed as a date {raw!r}; skipped auto-fill, value kept")
                warned_unparseable.add((row, col))
            values[col] = None
        else:
            values[col] = parsed


def resolve_stage(remaining_days: int) -> Optional[str]:
    for lo, hi, stage in WEEK_STAGES:
        if lo is None:
            if remaining_days <= hi:
                return stage
        elif lo <= remaining_days <= hi:
            return stage
    return None


def already_processed(row_values: Dict[str, Any], item: RowItem) -> bool:
    """True when the stage's sent-date column already holds a date.

    The workbook's sent-date columns are the SINGLE source of truth for whether
    a status has been sent. The append-only journal is NOT consulted here — it
    exists only as a log (see append_journal) and never decides whether to send.
    """
    if not SKIP_IF_SENT_DATE_SET:
        return False
    if item.relevant_date_column:
        return as_date(row_values.get(item.relevant_date_column)) is not None
    return False


def _log_skipped(row: int, group_date: date, today: date, group_name: str,
                 values: Dict[str, Any], skipped_stages: List[str]) -> None:
    """Record stages whose window has passed without the reminder being sent."""
    remaining = (group_date - today).days
    for lo, hi, stage in WEEK_STAGES:
        if lo is None:
            continue
        if remaining < lo:
            sent_col = STAGE_COLUMNS[group_name + " " + stage]
            if as_date(values.get(sent_col)) is None:
                skipped_stages.append(f"row {row} {group_name} {stage}: window passed without sending (remaining {remaining} days)")


def plan_row(values: Dict[str, Any], today: date) -> List[Tuple[str, str, int]]:
    """Pure planning for one row: [(action_type, relevant_date_column, remaining_days)].

    No IO, fully deterministic. Stages whose sent-date column is already set are
    skipped. Middle reminders only while the person is still in the Middle phase
    (Middle Result empty AND the Final stage is not yet actionable). Once the
    Final stage becomes actionable (its date is within a reminder window or
    overdue), ONLY the Final email fires — the earlier Middle stage (including
    Middle Overdue) is never sent. So when both evaluations are overdue, only
    the Final Overdue email is sent.
    """
    actions: List[Tuple[str, str, int]] = []
    final_result = normalize_result(values.get(FINAL_RESULT_COL))
    if final_result in ("pass", "fail"):
        # Final evaluation returned -> only the Fail notification can still fire.
        if final_result == "fail" and as_date(values.get("Final Fail Sent Date")) is None:
            actions.append(("Final Fail Notification", "Final Fail Sent Date", 0))
        return actions

    middle_result = normalize_result(values.get(MIDDLE_RESULT_COL))
    middle_date = as_date(values.get(MIDDLE_DATE_COL))
    final_date = as_date(values.get(FINAL_DATE_COL))

    # Is the Final stage currently actionable (14-21d / 1-7d / overdue)?
    final_remaining = (final_date - today).days if final_date else None
    final_stage = resolve_stage(final_remaining) if final_remaining is not None else None

    # Once the Final stage is actionable the person has moved into the Final
    # phase: send ONLY the Final email (the earlier Middle stage is skipped).
    if final_stage:
        action = "Final " + final_stage
        if as_date(values.get(STAGE_COLUMNS[action])) is None:
            actions.append((action, STAGE_COLUMNS[action], final_remaining))
        return actions

    # Still in the Middle phase: Middle reminders only while no Middle result.
    if not middle_result and middle_date:
        remaining = (middle_date - today).days
        stage = resolve_stage(remaining)
        if stage:
            action = "Middle " + stage
            if as_date(values.get(STAGE_COLUMNS[action])) is None:
                actions.append((action, STAGE_COLUMNS[action], remaining))
    return actions


def collect_pending_items(ws, headers: Dict[str, int], today: date,
                          header_row: Optional[int] = None) -> Tuple[List[RowItem], List[str], List[str]]:
    pending: List[RowItem] = []
    skipped_stages: List[str] = []
    unrecognized: List[str] = []
    required_headers = ["EMPID", "First Name", "Last Name", "Manager Name", "Manager Email", "Hire Date"]
    missing = [h for h in required_headers if h not in headers]
    if missing:
        raise ValueError(f"Missing required column(s): {', '.join(missing)}")

    if header_row is None:
        header_row = find_header_row(ws)
    warned_unparseable: set = set()

    for row in range(header_row + 1, ws.max_row + 1):
        teid = norm_text(get_cell(ws, row, headers, "EMPID"))
        if not teid:
            continue

        values = {h: get_cell(ws, row, headers, h) for h in headers}
        if not norm_text(values.get("Manager Email")):
            continue

        auto_fill_dates(ws, row, headers, values, warned_unparseable)

        raw_middle = values.get(MIDDLE_RESULT_COL)
        raw_final = values.get(FINAL_RESULT_COL)
        if raw_middle is not None and norm_text(raw_middle) and normalize_result(raw_middle) not in ("pass", "fail"):
            unrecognized.append(f"row {row} Middle Result = {norm_text(raw_middle)!r} (expected Pass/Fail)")
        if raw_final is not None and norm_text(raw_final) and normalize_result(raw_final) not in ("pass", "fail"):
            unrecognized.append(f"row {row} Final Result = {norm_text(raw_final)!r} (expected Pass/Fail)")

        middle_result = normalize_result(raw_middle)
        final_result = normalize_result(raw_final)
        middle_date = as_date(values.get(MIDDLE_DATE_COL))
        final_date = as_date(values.get(FINAL_DATE_COL))

        # Pure planning decides what (if anything) to send for this row.
        for action, sent_col, remaining in plan_row(values, today):
            item = RowItem(row, values, remaining, action, sent_col)
            if not already_processed(values, item):
                pending.append(item)

        # Skipped-window logging while reminders are still relevant (design:
        # late stages are NOT sent late, but the miss is reported).
        if final_result not in ("pass", "fail"):
            if not middle_result and middle_date:
                _log_skipped(row, middle_date, today, "Middle", values, skipped_stages)
            if final_date:
                _log_skipped(row, final_date, today, "Final", values, skipped_stages)

    return pending, skipped_stages, unrecognized


def group_by_manager(items: List[RowItem]) -> Dict[str, List[RowItem]]:
    groups: Dict[str, List[RowItem]] = defaultdict(list)
    for item in items:
        groups[norm_text(item.values.get("Manager Email")).lower()].append(item)
    return groups


def iter_batches(manager_groups: Dict[str, List[RowItem]]):
    """Yield (manager_email, action_type, batch_items) in a stable order."""
    for manager_email, items in manager_groups.items():
        for action_type in sorted({i.action_type for i in items}):
            yield manager_email, action_type, [i for i in items if i.action_type == action_type]


# ── Template loading ──────────────────────────────────────────────────

def load_templates(ws) -> Dict[str, Dict[str, str]]:
    """Load templates from the DL sheet. Columns are looked up by name so the
    table can be re-ordered / shifted without silently picking wrong values."""
    idx: Dict[str, int] = {}
    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20)):
        row_idx = {norm_header(c.value): i for i, c in enumerate(row) if norm_header(c.value)}
        if "Template Type" in row_idx and "Subject" in row_idx and "Body" in row_idx:
            idx = row_idx
            header_row = row[0].row
            break
    if header_row is None:
        raise ValueError("Cannot find template header row. Required headers: Template Type, Subject, Body.")

    templates = {}
    col = lambda name: idx[name] + 1  # 0-based enumerate -> 1-based cell column
    for r in range(header_row + 1, ws.max_row + 1):
        ttype = norm_text(ws.cell(r, col("Template Type")).value)
        if not ttype:
            continue
        templates[ttype] = {
            "subject": norm_text(ws.cell(r, col("Subject")).value),
            "body": str(ws.cell(r, col("Body")).value or ""),
        }
    return templates


def validate_templates(templates: Dict[str, Dict[str, str]], required_types: List[str]) -> None:
    missing = [t for t in required_types if t not in templates]
    if missing:
        raise ValueError(f"Missing required template types: {', '.join(missing)}. "
                        f"Please ensure they exist in the {DL_SHEET} sheet.")


def verify_template_sheet(wb, sheet_name: str, required_types: List[str]) -> None:
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Template sheet '{sheet_name}' not found in workbook. "
                        f"Please ensure it exists with columns: Template Type, Trigger, Subject, Body")
    templates = load_templates(wb[sheet_name])
    validate_templates(templates, required_types)


# ── Placeholder rendering ─────────────────────────────────────────────

def _replace_all(text: str, mapping: Dict[str, str]) -> str:
    for key, val in mapping.items():
        text = text.replace("{{" + key + "}}", val)
    return text


def _text_to_html(text: str) -> str:
    escaped = htmlmod.escape(text)
    escaped = escaped.replace("\n", "<br>\n")
    return (
        '<html>\n<body style="font-family:Arial;font-size:10.5pt;color:#000000;">\n'
        + escaped
        + '\n</body>\n</html>'
    )


def _result_cell(value: Any) -> str:
    """Render an evaluation-result cell; Fail is shown red and bold."""
    txt = html_escape(value)
    if norm_text(value).lower() == "fail":
        return f"<td style='color:#C00000;font-weight:bold;{_BATCH_CELL_STYLE}'>{txt}</td>"
    return f"<td style='{_BATCH_CELL_STYLE}'>{txt}</td>"


def _build_batch_table(items: List[RowItem], headers: List[tuple]) -> str:
    rows_html = []
    for item in sorted(items, key=lambda x: (x.remaining_days, get_employee_name(x.values))):
        v = item.values
        cells = []
        for display, key in headers:
            if key is None:
                if display == "Employee Name":
                    cells.append(f"<td style='{_BATCH_CELL_STYLE}'>{html_escape(get_employee_name(v))}</td>")
                elif display == "Expected Feedback Date":
                    cells.append(f"<td style='{_BATCH_CELL_STYLE}'>{html_escape(expected_feedback_date(item))}</td>")
                elif display == "Remaining Days":
                    cells.append(f"<td style='{_BATCH_CELL_STYLE}'>{item.remaining_days}</td>")
                elif display == "Action Type":
                    label = ACTION_DISPLAY.get(item.action_type, item.action_type)
                    cells.append(f"<td style='{_BATCH_CELL_STYLE}'>{html_escape(label)}</td>")
                else:
                    cells.append(f"<td style='{_BATCH_CELL_STYLE}'></td>")
            elif display in ("Middle Result", "Final Result"):
                cells.append(_result_cell(v.get(key)))
            else:
                cells.append(f"<td style='{_BATCH_CELL_STYLE}'>{html_escape(v.get(key))}</td>")
        rows_html.append("<tr>" + "".join(cells) + "</tr>")

    header_cells = "".join(f"<th style='{_BATCH_CELL_STYLE}'>{html_escape(display)}</th>" for display, _ in headers)
    return (
        '<table border="1" cellspacing="0" cellpadding="6" style="border-collapse:collapse;font-family:Arial;font-size:10.5pt;">'
        '<thead style="background-color:#1F4E78;color:white;font-size:10.5pt;">'
        f"<tr>{header_cells}</tr>"
        "</thead><tbody>\n"
        + "\n".join(rows_html)
        + "</tbody></table>"
    )


def _stage_suffix(action_type: str) -> str:
    return action_type.split(" ", 1)[1] if " " in action_type else action_type


def _render_batch(template: Dict[str, str], items: List[RowItem]) -> tuple[str, str]:
    """Return (subject, html_body) for a batch of employees."""
    v0 = items[0].values
    days_label = STAGE_DAYS_LABEL.get(_stage_suffix(items[0].action_type), str(items[0].remaining_days))
    batch_map = {
        "Manager Name": norm_text(v0.get("Manager Name")),
        "First Name": "",
        "Last Name": "",
        "EMPID": "",
        "Hire Date": "",
        "Probation End Date": "",
        "Probationary Period End Date": "",
        "Middle Date": "",
        "5 Months Date": "",
        "Middle Result": "",
        "Final Result": "",
        "Days": days_label,
        "Open Days": days_label,
        "Remaining Days": days_label,
        "Department Head": norm_text(v0.get("Department Head")),
        "2nd Manager": norm_text(v0.get("2nd Manager")),
    }
    subject = _replace_all(template["subject"], batch_map)
    raw_body = _replace_all(template["body"], batch_map)

    if "{{TABLE_ROWS}}" in raw_body:
        prefix, suffix = raw_body.split("{{TABLE_ROWS}}", 1)
        rows_html = _build_batch_table(items, batch_headers_for(items[0].action_type))
        body_prefix = htmlmod.escape(prefix).replace("\n", "<br>\n")
        body_suffix = htmlmod.escape(suffix).replace("\n", "<br>\n")
        html_body = (
            '<html>\n<body style="font-family:Arial;font-size:10.5pt;color:#000000;">\n'
            + body_prefix + "\n" + rows_html + "\n" + body_suffix
            + '\n</body>\n</html>'
        )
    else:
        html_body = _text_to_html(raw_body)
    return subject, html_body


def _warn_unrendered(action_type: str, subject: str, html_body: str) -> None:
    leftovers = sorted(set(_PLACEHOLDER_RE.findall(subject)) | set(_PLACEHOLDER_RE.findall(html_body)))
    if leftovers:
        print(f"  Warning: {action_type} still has unreplaced placeholders after rendering: {leftovers}")


# ── CC collection ─────────────────────────────────────────────────────

def _collect_cc_emails(items: List[RowItem], cols: tuple) -> str:
    seen = set()
    emails = []
    for item in items:
        for col in cols:
            for one in re.split(r"[;,]", norm_text(item.values.get(col, ""))):
                one = one.strip()
                if not one:
                    continue
                if "@" not in one:
                    print(f"  Warning: row {item.excel_row} {col} is not an email; skipped from CC: {one!r}")
                    continue
                key = one.lower()
                if key not in seen:
                    seen.add(key)
                    emails.append(one)
    return ";".join(emails)


# ── Actual email sending ──────────────────────────────────────────────

class OutlookSession:
    """One Outlook COM instance reused for the whole run (created once).

    The underlying Outlook application is NEVER quit: the script may attach to
    the user's running Outlook, and calling Quit() would close it. We only
    release the COM reference and un-initialize COM on this thread.
    """

    def __init__(self):
        self._outlook = None

    @property
    def outlook(self):
        return self._outlook

    def connect(self):
        if win32 is None or pythoncom is None:
            raise RuntimeError("pywin32 is not installed. Run: pip install pywin32")
        pythoncom.CoInitialize()
        self._outlook = win32.Dispatch("Outlook.Application")

    def close(self):
        # Do NOT call Quit(): that would close the user's Outlook. Just drop the
        # COM reference and un-initialize COM on this thread.
        self._outlook = None
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _find_outlook_account(outlook, email: str):
    """Return the Outlook account whose SMTP address matches `email`, or None."""
    try:
        for account in outlook.Session.Accounts:
            try:
                smtp = account.SmtpAddress
            except Exception:
                continue
            if smtp and smtp.strip().lower() == email.strip().lower():
                return account
    except Exception:
        return None
    return None


def send_outlook_email(outlook, to_email: str, cc_emails: str, subject: str, html_body: str,
                       mode: str, attachments: Optional[List[Path]] = None,
                       followup_days: int = 0) -> str:
    """Build and send/draft/display a mail. `mode` is 'send', 'draft' or 'display'."""
    mail = outlook.CreateItem(0)
    mail.To = to_email
    if cc_emails:
        mail.CC = cc_emails
    mail.Subject = subject
    mail.BodyFormat = 2
    mail.HTMLBody = html_body
    for path in (attachments or []):
        if path and path.exists():
            # Outlook resolves attachment paths against its own working
            # directory, so always hand it an absolute path.
            mail.Attachments.Add(str(Path(path).resolve()))
    # Follow-up (reply) reminder: embed a recipient-facing flag so the manager
    # is prompted to reply by the due date (send date + N days). This must use
    # the classic FlagRequest / FlagStatus / FlagDueBy properties on the
    # OUTBOUND item — MarkAsTask only works on already sent/received items and
    # always throws before Send(). Any failure here must not block the send.
    if mode == "send" and followup_days > 0:
        try:
            mail.FlagRequest = "Please reply"
            mail.FlagStatus = 2  # olFlagMarked
            mail.FlagDueBy = datetime.now() + timedelta(days=followup_days)
            mail.ReminderSet = False
        except Exception as exc:
            print(f"  Warning: cannot set follow-up flag ({exc}); email will still be sent")
    if SENDER_EMAIL:
        account = _find_outlook_account(outlook, SENDER_EMAIL)
        if account is not None:
            mail.SendUsingAccount = account
        else:
            print(f"  Warning: SENDER_EMAIL '{SENDER_EMAIL}' not found in Outlook accounts, using default account.")
    if mode == "send":
        mail.Send()
        return "Sent"
    if mode == "draft":
        mail.Save()
        return "Draft Saved"
    mail.Display(False)
    return "Draft Displayed"


def update_rows_after_send(ws, headers: Dict[str, int], items: List[RowItem], today: date) -> None:
    for item in items:
        set_cell(ws, item.excel_row, headers, "Notification Stage", item.action_type)
        if item.relevant_date_column:
            _write_date_cell(ws, item.excel_row, headers, item.relevant_date_column, today)
        _write_date_cell(ws, item.excel_row, headers, "Last Updated", today)


def ensure_log_sheet(wb):
    if SEND_LOG_SHEET in wb.sheetnames:
        return wb[SEND_LOG_SHEET]
    ws = wb.create_sheet(SEND_LOG_SHEET)
    ws.append(["Run Timestamp", "Mode", "Manager Email", "CC", "Subject", "Row Numbers", "Status", "Error"])
    return ws


def _log_row(ws, run_ts: str, mode: str, mgr: str, cc: str, subject: str, rows: str, status: str, err: str) -> None:
    ws.append([run_ts, mode, mgr, cc, subject, rows, status, err])


def _log_csv(path: Path, run_ts: str, mode: str, mgr: str, cc: str, subject: str,
             rows: str, status: str, err: str) -> None:
    """Write one run-log line to a CSV (used for non-send modes that never save the workbook)."""
    try:
        new = not path.exists()
        with open(path, "a", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh)
            if new:
                w.writerow(["Run Timestamp", "Mode", "Manager Email", "CC", "Subject", "Row Numbers", "Status", "Error"])
            w.writerow([run_ts, mode, mgr, cc, subject, rows, status, err])
    except OSError as exc:
        print(f"  Warning: cannot write log CSV {path}: {exc}")


def append_skipped_log(workbook_path: Path, run_ts: str, skipped: List[str]) -> None:
    """Write skipped-stage-window notices to an append-only log file.

    These are informational ("missed-run notice, no late sends") and are not
    shown on stdout — only the count appears in the run summary.
    """
    path = LOG_DIR / f"{workbook_path.stem}_skipped_windows.log"
    try:
        with open(path, "a", encoding="utf-8") as fh:
            for s in skipped:
                fh.write(f"[{run_ts}] {s}\n")
    except OSError as exc:
        print(f"  Warning: cannot write skipped-window log {path}: {exc}")


# ── Journal (append-only log of successful sends) ─────────────────────
# The journal is purely a log for audit/troubleshooting. Whether a status has
# been sent is decided ONLY by the workbook's sent-date columns
# (see already_processed); the journal is never used as a dedup basis.

def journal_path(workbook_path: Path) -> Path:
    return LOG_DIR / (workbook_path.stem + "_sent_journal.jsonl")


def append_journal(workbook_path: Path, today: date, items: List[RowItem]) -> None:
    """Append one line per sent email to the journal (log only, flushed immediately)."""
    jf = journal_path(workbook_path)
    try:
        with open(jf, "a", encoding="utf-8") as fh:
            for it in items:
                fh.write(json.dumps({"date": today.isoformat(), "row": it.excel_row, "action": it.action_type},
                                    ensure_ascii=False) + "\n")
            fh.flush()
    except OSError as exc:
        print(f"  Warning: cannot write journal {jf}: {exc}")


# ── Assessment form fill ────────────────────────────────────────────────
# Each reminder email gets ONE filled assessment form per employee. The
# template (a fixed .xlsx) is copied and the employee's data written into the
# per-employee cells; the copy is named with the employee's name appended.
#
# The copy is made by patching ONLY the worksheet XML inside the original zip,
# so the form's checkboxes / form controls (VML drawings, ctrlProps, printer
# settings, ...) are preserved byte-for-byte. openpyxl's load+save would drop
# those legacy parts.

# Form cell layout (ECAF_Proby sheet, xl/worksheets/sheet4.xml):
#   C8  Employee Name, C9  ID # (EMPID), H8  Position Title,
#   C11 Job Band / Level,  H10 Immediate Superior (Manager Name)
_FORM_SHEET_XML = "xl/worksheets/sheet4.xml"
_FORM_NAME_CELL = "C8"
_FORM_EMPID_CELL = "C9"
_FORM_GJF_CELL = "H8"
_FORM_BAND_CELL = "C11"
_FORM_MANAGER_CELL = "H10"


def _set_sheet_cell(xml_text: str, ref: str, value: Any) -> Tuple[str, bool]:
    """Write ``value`` into cell ``ref`` of a worksheet XML document.

    The existing <c> element is reused so its style is kept; the value is written
    as an inline string. Blank values are left untouched. Returns (new_xml, ok).
    """
    if value is None or value == "":
        return xml_text, True
    esc = saxutils.escape(str(value), {'"': "&quot;", "'": "&apos;"})
    row = int(re.sub(r"\D", "", ref))
    cell_pat = re.compile(r'<c r="%s"[^>]*?(?:/>|>.*?</c>)' % re.escape(ref), re.S)
    m = cell_pat.search(xml_text)
    if m:
        attrs = ""
        sm = re.search(r'\bs="\d+"', m.group(0))
        if sm:
            attrs = sm.group(0) + " "
        new_cell = f'<c r="{ref}" {attrs}t="inlineStr"><is><t>{esc}</t></is></c>'
        return xml_text[:m.start()] + new_cell + xml_text[m.end():], True
    # Cell not present in the XML — insert it at the start of its row.
    row_pat = re.compile(r'(<row r="%d"[^>]*>)' % row)
    rm = row_pat.search(xml_text)
    if rm:
        new_cell = f'<c r="{ref}" t="inlineStr"><is><t>{esc}</t></is></c>'
        return xml_text[:rm.end()] + new_cell + xml_text[rm.end():], True
    return xml_text, False


def fill_assessment_form(form_template: Path, item: RowItem, out_dir: Path) -> Path:
    """Copy the assessment form and fill the employee's cells for one RowItem.

    The sheet XML inside the original .xlsx zip is patched in place, so the
    form's checkboxes / form controls are preserved. The filled copy is saved to
    ``out_dir`` as ``<template stem>_<employee name>.xlsx`` and returned, ready to
    attach to the reminder email.
    """
    values = item.values
    cells = {
        _FORM_NAME_CELL: get_employee_name(values),
        _FORM_EMPID_CELL: norm_text(values.get("EMPID")),
        _FORM_GJF_CELL: norm_text(values.get(JOB_TITLE_COL)),
        _FORM_BAND_CELL: norm_text(values.get("Band")),
        _FORM_MANAGER_CELL: norm_text(values.get("Manager Name")),
    }

    name = cells[_FORM_NAME_CELL]
    safe_name = re.sub(r'[\\/:*?"<>|]', "_", name).strip() or "Employee"
    out_path = out_dir / f"{form_template.stem}_{safe_name}{form_template.suffix}"

    with zipfile.ZipFile(form_template) as zin:
        entries = zin.namelist()
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for entry in entries:
                data = zin.read(entry)
                if entry == _FORM_SHEET_XML:
                    xml_text = data.decode("utf-8")
                    for ref, value in cells.items():
                        xml_text, ok = _set_sheet_cell(xml_text, ref, value)
                        if not ok:
                            print(f"  Warning: could not fill cell {ref} in {form_template.name}")
                    data = xml_text.encode("utf-8")
                zout.writestr(entry, data)
    return out_path


# ── Backup retention ──────────────────────────────────────────────────

def prune_backups(backup_dir: Path, keep: int = BACKUP_KEEP) -> None:
    try:
        backups = sorted(backup_dir.glob(f"*_backup_*.xlsx"))
        for old in backups[:-keep]:
            old.unlink(missing_ok=True)
    except OSError as exc:
        print(f"  Warning: backup pruning failed: {exc}")


# ── Main ──────────────────────────────────────────────────────────────

def _followup_days_type(value: str) -> int:
    """Parse --followup-days; blank/invalid values mean "no follow-up" (0)."""
    try:
        return int(value) if str(value).strip() else 0
    except (TypeError, ValueError):
        return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Send PH probation review reminders based on Excel tracking workbook.")
    parser.add_argument("--workbook", default=None, help="Path to the tracking workbook (overrides the default).")
    parser.add_argument("--dir", default=None, help="Working (data) directory; the workbook is picked from inside it.")
    parser.add_argument("--outlook-mode", choices=["send", "draft", "display"], default=None,
                        help="send (default) / draft (Save to Drafts, no send) / display (open compose windows).")
    parser.add_argument("--dry-run", action="store_true", default=False,
                        help="Alias for --outlook-mode display: no sends, no workbook changes.")
    parser.add_argument("--followup-days", type=_followup_days_type, default=7,
                        help="Flag sent emails for a reply reminder due in N days (0 or empty = off; default 7).")
    parser.add_argument("--no-backup", action="store_true", help="Do not create a backup copy before saving updates.")
    parser.add_argument("--headless", action="store_true", help="Print the result summary instead of showing a GUI message box (for automation).")
    args = parser.parse_args()

    # Resolve the effective Outlook mode. All modes share the same file-selection
    # path below (--workbook, or the interactive picker / last-selected workbook).
    mode = args.outlook_mode or ("display" if args.dry_run else "send")
    no_side_effects = mode != "send"

    # Resolve the workbook path.
    if args.workbook:
        # Resolve to an absolute path so the attachment lookup (and Outlook)
        # never works with a cwd-relative path.
        workbook_path = Path(args.workbook).resolve()
    elif is_web_run():
        # A web run has no interactive display, so the file picker cannot work.
        print("[Web Run] Please pass --workbook to select the workbook (web run has no display, the file dialog cannot open).")
        return 1
    else:
        # Resolve the working (data) directory: --dir > last chosen > default data folder.
        workdir = Path(args.dir) if args.dir else load_workdir()
        workdir.mkdir(parents=True, exist_ok=True)
        last = load_last_workbook(workdir)
        picked = pick_workbook(workdir, last)
        if not picked:
            notify_user("Cancelled", "No workbook selected. Operation cancelled.")
            return 0
        workbook_path = Path(picked).resolve()
        save_last_workbook(str(workbook_path), workdir)

    if not workbook_path.exists():
        notify_user("File Not Found", f"Workbook not found:\n{workbook_path}", warn=True)
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    if workbook_path.suffix.lower() != ".xlsx":
        notify_user("Unsupported File", f"Only .xlsx workbooks are supported (no xlsm/macros):\n{workbook_path}", warn=True)
        return 1

    today = date.today()
    run_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # Refuse to start if the workbook cannot be written (e.g. open in Excel).
    if not no_side_effects:
        try:
            with open(workbook_path, "r+b"):
                pass
        except PermissionError:
            notify_user("File Locked",
                        f"The workbook is open in Excel or another program; please close it and retry:\n{workbook_path}", warn=True)
            return 1
        except OSError as exc:
            notify_user("File Error", f"Cannot write to the workbook: {exc}", warn=True)
            return 1

    wb = load_workbook(workbook_path)
    if TRACKING_SHEET not in wb.sheetnames:
        raise ValueError(f"Sheet not found: {TRACKING_SHEET}")

    verify_template_sheet(wb, DL_SHEET, REQUIRED_TEMPLATE_TYPES)
    batch_templates = load_templates(wb[DL_SHEET])

    ws = wb[TRACKING_SHEET]
    header_row = find_header_row(ws)
    headers = ensure_tracking_columns(ws, header_row)

    # Startup validation: warn about referenced columns that are missing from the sheet.
    missing_refs = sorted(r for r in REFERENCED_COLUMNS - VIRTUAL_COLUMNS if r not in headers)
    for r in missing_refs:
        print(f"  Warning: referenced column '{r}' is missing in the worksheet; related table cells will be empty")

    pending_items, skipped_stages, unrecognized = collect_pending_items(
        ws, headers, today, header_row=header_row)

    # Skipped stage windows go to an append-only log, NOT to stdout (the final
    # summary still shows the count). Unrecognized result values stay on screen
    # because they are data-quality alerts that need human attention.
    if skipped_stages:
        append_skipped_log(workbook_path, run_ts, skipped_stages)
    if unrecognized:
        print(f"Unrecognized result values (expected Pass/Fail) ({len(unrecognized)}):")
        for u in unrecognized:
            print("  " + u)

    manager_groups = group_by_manager(pending_items)

    if not pending_items:
        print("No emails to send.")
        return 0

    # Backup (only when the workbook will actually be changed).
    if not args.no_backup and not no_side_effects:
        backup_dir = workbook_path.parent / "backup"
        backup_dir.mkdir(exist_ok=True)
        backup_path = backup_dir / f"{workbook_path.stem}_backup_{datetime.now():%Y%m%d_%H%M%S}{workbook_path.suffix}"
        shutil.copy2(workbook_path, backup_path)
        prune_backups(backup_dir)

    log_ws = ensure_log_sheet(wb)
    run_log_csv = LOG_DIR / f"{workbook_path.stem}_{mode}_run_log.csv"

    # Pre-send confirmation for real sends in an interactive session.
    if mode == "send" and not args.headless and not is_web_run() \
            and sys.stdout and sys.stdout.isatty():
        n_emails = sum(1 for _ in iter_batches(manager_groups))
        print(f"Will send {n_emails} email(s) to {len(manager_groups)} manager(s). Type YES to proceed, anything else to cancel: ", end="")
        try:
            reply = input().strip()
        except EOFError:
            reply = ""
        if reply != "YES":
            print("Cancelled; the workbook was not modified.")
            return 0

    success_count = 0
    failure_count = 0

    session = OutlookSession()
    if mode in ("send", "draft", "display"):
        try:
            session.connect()
        except RuntimeError as exc:
            print(f"Error: {exc}")
            return 1
    try:
        for manager_email, action_type, batch in iter_batches(manager_groups):
            template = batch_templates.get(action_type)
            if not template:
                print(f"  Warning: no template for '{action_type}' in {DL_SHEET}, skipping {len(batch)} row(s)")
                continue

            subject, html_body = _render_batch(template, batch)
            _warn_unrendered(action_type, subject, html_body)
            cc_emails = _collect_cc_emails(batch, CC_COLUMNS.get(action_type, ()))

            # Attach the assessment form to the Middle/Final reminder emails
            # (the Fail notification carries no form). One filled form per
            # employee in the batch, named with the employee's name.
            attachments: List[Path] = []
            if action_type in ATTACH_FORM_ACTIONS:
                form_template = workbook_path.parent / ASSESSMENT_FORM_NAME
                if form_template.exists():
                    form_out_dir = workbook_path.parent / "temp"
                    form_out_dir.mkdir(parents=True, exist_ok=True)
                    for item in batch:
                        try:
                            attachments.append(fill_assessment_form(form_template, item, form_out_dir))
                        except Exception as exc:
                            print(f"  Warning: cannot fill assessment form for row {item.excel_row}: {exc}")
                else:
                    print(f"  Warning: assessment form not found next to workbook: {form_template}")

            row_numbers = ",".join(str(i.excel_row) for i in batch)
            log_mode = {"send": "SEND", "draft": "DRAFT", "display": "DISPLAY"}.get(mode, mode.upper())
            try:
                status = send_outlook_email(session.outlook, manager_email, cc_emails, subject, html_body,
                                            mode, attachments, args.followup_days)
                if mode == "send":
                    update_rows_after_send(ws, headers, batch, today)
                    append_journal(workbook_path, today, batch)
                    wb.save(workbook_path)
                    _log_row(log_ws, run_ts, log_mode, manager_email, cc_emails, subject, row_numbers, status, "")
                else:
                    _log_csv(run_log_csv, run_ts, log_mode, manager_email, cc_emails, subject, row_numbers, status, "")
                success_count += 1
            except Exception as exc:
                failure_count += 1
                err = f"{type(exc).__name__}: {exc}"
                if mode == "send":
                    _log_row(log_ws, run_ts, log_mode, manager_email, cc_emails, subject, row_numbers, "Failed", err)
                else:
                    _log_csv(run_log_csv, run_ts, log_mode, manager_email, cc_emails, subject, row_numbers, "Failed", err)
                traceback.print_exc()
    finally:
        if session is not None:
            session.close()
        if mode == "send":
            # Persist any failure-log rows written since the last batch save.
            try:
                wb.save(workbook_path)
            except Exception as exc:
                print(f"  Warning: final save failed: {exc}")

    summary = (
        f"Workbook: {workbook_path}\n"
        f"Pending employee rows processed: {len(pending_items)}\n"
        f"Emails sent/drafted: {success_count}\n"
        f"Emails failed: {failure_count}\n"
        f"Mode: {mode.upper()}\n"
        + (f"Unrecognized result values: {len(unrecognized)}\n" if unrecognized else "")
        + "Completed."
    )

    if args.headless or is_web_run() or not _want_popup():
        print(summary)
    else:
        notify_user("Done" if failure_count == 0 else "Completed with failures", summary, warn=failure_count > 0)
    return 0 if failure_count == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
