# -*- coding: utf-8 -*-
"""
Send probation review reminder emails from the Excel tracking workbook.

Reads email templates from IDL and DL sheets.

- Indirect employees → individual email (IDL)
- Direct employees   → batch email per manager/action (DL), multi-row table

Default workbook:
    C:/Run/WK/AI_Pilot/MY mail/Probation_Review_Tracking_Template.xlsx

Requirements:
    pip install openpyxl pywin32

Run:
    python send_probation_review_reminders.py
    python send_probation_review_reminders.py --dry-run
"""

import argparse
import html as htmlmod
import json
import os
import re
import shutil
import sys
import traceback
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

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


def notify_user(title: str, message: str, warn: bool = False):
    """Surface a message to the user.

    Under a web run we print to stdout so the message is recorded in the online
    log; otherwise we use a tkinter dialog (info/warning)."""
    if is_web_run():
        print(f"[{title}] {message}")
        return
    if warn:
        messagebox.showwarning(title, message)
    else:
        messagebox.showinfo(title, message)


# When bundled by PyInstaller, __file__ lives in a temp _MEI dir.
# Resolve the real base directory to the executable's folder instead.
BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
# The live tracking workbook and appraisal files all live in the unified data
# folder (DEV/data/20Probation), NOT in the script folder. Default there.
DATA_DIR = BASE_DIR.parent / "data" / BASE_DIR.name
DATA_DIR.mkdir(parents=True, exist_ok=True)
DEFAULT_FOLDER = DATA_DIR
DEFAULT_TEMPLATE = DEFAULT_FOLDER / "Probation_Review_Tracking_Template.xlsx"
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


def save_workdir(path: str) -> None:
    """Persist the chosen working directory to workdir.json."""
    try:
        WORKDIR_CONFIG.write_text(
            json.dumps({"workdir": str(path)}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except Exception:
        pass


def pick_workdir(initial: Optional[str]) -> Optional[str]:
    """Show a directory picker to set the working (data) folder.

    Returns the chosen path, or None if the user cancels.
    """
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    root.lift()
    root.focus_force()
    try:
        path = filedialog.askdirectory(
            title="Select Working Directory (data folder)",
            initialdir=initial or str(DEFAULT_FOLDER),
        )
    finally:
        root.attributes('-topmost', False)
        root.destroy()
    return path or None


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
    Returns the chosen path, or None if the user cancels.
    """
    root = tk.Tk()
    root.withdraw()
    # Force the dialog above any other window. Without this the dialog can
    # appear behind the active window after the hidden root is withdrawn.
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
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
    finally:
        root.attributes('-topmost', False)
        root.destroy()
    return path or None


TRACKING_SHEET = "Tracking"
SEND_LOG_SHEET = "Send_Log"

PERFORMANCE_APPRAISAL_PATH: Optional[Path] = DEFAULT_FOLDER / "Performance Appraisal For Confirmation.xlsx"
PERFORMANCE_APPRAISAL_EXT_PATH: Optional[Path] = DEFAULT_FOLDER / "Performance Appraisal For Extention.xlsx"

# Optional: Outlook account used as the sender, e.g. "hr@example.com".
# Leave empty to use the Outlook default account. If the configured account
# is not found in Outlook, the default account is used as a fallback.
SENDER_EMAIL = ""

SKIP_IF_RELEVANT_SENT_DATE_IS_TODAY = True

YES_VALUES = {"yes", "y", "true", "1", "是"}
NO_VALUES = {"no", "n", "false", "0", "否", ""}

# Extra appraisal-rating columns shown only in the Direct (DL batch) email.
# Values are read from the Tracking sheet by these exact header names.
NEW_DIRECT_COLUMNS = [
    "FUNCTIONAL / TECHNICAL SKILLS",
    "QUALITY OF WORK",
    "SPEED AND ACCURACY",
    "CO-OPERATIVENESS / INTERPERSONAL SKILLS",
    "RESPONSIBILITY AND BUSINESS ACCOUNTABILITY",
    "EFFORTS AND INITIATIVES",
    "BUSINESS CONDUCT",
    "CONCLUSION(Confirm,Extend,Terminate)",
    "Notes",
]

# Scoring legend shown under the Direct (DL batch) email table.
RATING_LEGEND = [
    ("5", "Significantly Exceeds Expectations"),
    ("4", "Exceeds Expectations"),
    ("3", "Meets Expectations"),
    ("2", "Below Expectations"),
    ("1", "Does Not Meet Expectations"),
]

# Per-cell font style for the DL batch table. Applied to every <td>/<th> so
# Outlook/Word (which does not reliably inherit font-size from <table>) keeps
# the new appraisal columns the same size as the original columns.
_BATCH_CELL_STYLE = "font-family:Arial;font-size:10.5pt;"


@dataclass
class RowItem:
    excel_row: int
    values: Dict[str, Any]
    remaining_days: int
    action_type: str
    relevant_date_column: Optional[str]
    indicator: str


def norm_header(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def norm_text(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def is_yes(value: Any) -> bool:
    return norm_text(value).lower() in YES_VALUES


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


def html_escape(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (date, datetime)):
        return value.strftime("%Y-%m-%d")
    return htmlmod.escape(str(value))


def get_employee_name(values: Dict[str, Any]) -> str:
    return f"{norm_text(values.get('First Name'))} {norm_text(values.get('Last Name'))}".strip()


# Characters not allowed in Windows file names: < > : " / \ | ? * and control chars.
_INVALID_FILENAME_CHARS = set('<>:"/\\|?*') | set(chr(c) for c in range(32))


def safe_filename(name: str) -> str:
    """Return `name` with characters invalid in a file path replaced by '_'."""
    return "".join("_" if ch in _INVALID_FILENAME_CHARS else ch for ch in norm_text(name)).strip().strip(".") or "Employee"


def find_header_row(ws) -> int:
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20)):
        values = [norm_header(c.value) for c in row]
        if "EMPID" in values and "Manager Email" in values and "Evaluation Form Received" in values:
            return row[0].row
    raise ValueError("Cannot find header row. Required headers: EMPID, Manager Email, Evaluation Form Received.")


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


def set_cell(ws, row: int, headers: Dict[str, int], header: str, value: Any) -> None:
    col = headers.get(header)
    if col:
        ws.cell(row, col).value = value


def calculate_remaining_days(probation_end_date: Any, today: date) -> int:
    end_date = as_date(probation_end_date)
    if not end_date:
        return 9999
    return (end_date - today).days


def determine_action_type(row_values: Dict[str, Any], remaining_days: int) -> tuple[Optional[str], Optional[str]]:
    extension_required = is_yes(row_values.get("Extension Required"))
    extension_status = norm_text(row_values.get("Extension Approval Status")).lower()
    if extension_required and extension_status not in {"approved", "rejected"}:
        return "Extension Follow-up", None

    if remaining_days <= 0:
        return "Overdue", "Overdue Date"
    if 1 <= remaining_days <= 7:
        return "Escalation", "Escalation Sent Date"
    if 14 <= remaining_days <= 21:
        return "Reminder", "Reminder Sent Date"
    if 28 <= remaining_days <= 35:
        return "Initial Notification", "Initial Email Sent Date"
    return None, None


def already_processed(row_values: Dict[str, Any], item: RowItem) -> bool:
    if not SKIP_IF_RELEVANT_SENT_DATE_IS_TODAY:
        return False
    if item.relevant_date_column:
        return as_date(row_values.get(item.relevant_date_column)) is not None
    if item.action_type == "Extension Follow-up":
        return is_yes(row_values.get("Extension Form Sent")) and as_date(row_values.get("Last Updated")) is not None
    return False


def collect_pending_items(ws, headers: Dict[str, int], today: date) -> List[RowItem]:
    pending: List[RowItem] = []
    required_headers = [
        "EMPID", "First Name", "Last Name", "Manager Name", "Manager Email",
        "Hire Date", "Probationary Period End Date", "Evaluation Form Received"
    ]
    missing = [h for h in required_headers if h not in headers]
    if missing:
        raise ValueError(f"Missing required column(s): {', '.join(missing)}")

    for row in range(find_header_row(ws) + 1, ws.max_row + 1):
        teid = norm_text(get_cell(ws, row, headers, "EMPID"))
        if not teid:
            continue

        values = {h: get_cell(ws, row, headers, h) for h in headers}
        if is_yes(values.get("Evaluation Form Received")):
            continue

        manager_email = norm_text(values.get("Manager Email"))
        if not manager_email:
            continue

        remaining_days = calculate_remaining_days(values.get("Probationary Period End Date"), today)
        action_type, date_col = determine_action_type(values, remaining_days)
        if action_type is None:
            continue

        indicator = norm_text(values.get("Employee indictor")).lower() if "Employee indictor" in headers else "indirect"
        item = RowItem(row, values, remaining_days, action_type, date_col, indicator)
        if already_processed(values, item):
            continue
        pending.append(item)
    return pending


def group_by_manager(items: List[RowItem]) -> Dict[str, List[RowItem]]:
    groups: Dict[str, List[RowItem]] = defaultdict(list)
    for item in items:
        groups[norm_text(item.values.get("Manager Email")).lower()].append(item)
    return groups


# ── Template loading ──────────────────────────────────────────────────

def load_templates(ws) -> Dict[str, Dict[str, str]]:
    """Load templates from Excel sheet. Expects columns: Template Type, Trigger, Subject, Body"""
    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20)):
        values = [norm_header(c.value) for c in row]
        if "Template Type" in values and "Subject" in values and "Body" in values:
            header_row = row[0].row
            break
    if header_row is None:
        raise ValueError("Cannot find template header row. Required headers: Template Type, Subject, Body.")

    templates = {}
    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, values_only=True):
        if not row or len(row) < 4:
            continue
        ttype = norm_text(row[0])
        if not ttype:
            continue
        templates[ttype] = {
            "subject": norm_text(row[2]) if row[2] else "",
            "body": (row[3] or ""),
        }
    return templates


def validate_templates(templates: Dict[str, Dict[str, str]], required_types: List[str]) -> None:
    """Validate that all required template types exist"""
    missing = [t for t in required_types if t not in templates]
    if missing:
        raise ValueError(f"Missing required template types: {', '.join(missing)}. "
                        f"Please ensure they exist in the Excel template sheet.")


# ── Placeholder rendering ─────────────────────────────────────────────

def _replace_all(text: str, mapping: Dict[str, str]) -> str:
    for key, val in mapping.items():
        text = text.replace("{{" + key + "}}", val)
    return text


def _individual_replacements(v: Dict[str, Any], item: RowItem) -> Dict[str, str]:
    remaining = str(item.remaining_days)
    return {
        "Manager Name": norm_text(v.get("Manager Name")),
        "First Name": norm_text(v.get("First Name")),
        "Last Name": norm_text(v.get("Last Name")),
        "EMPID": norm_text(v.get("EMPID")),
        "Hire Date": html_escape(v.get("Hire Date")),
        "Probation End Date": html_escape(v.get("Probationary Period End Date")),
        "Probationary Period End Date": html_escape(v.get("Probationary Period End Date")),
        "Open Days": remaining,
        "Days": remaining,
        "Remaining Days": remaining,
        "Department Head": norm_text(v.get("Department Head")),
        "2nd Manager": norm_text(v.get("2nd Manager")),
    }


def _text_to_html(text: str) -> str:
    escaped = htmlmod.escape(text)
    escaped = escaped.replace("\n", "<br>\n")
    return (
        '<html>\n<body style="font-family:Arial;font-size:10.5pt;color:#000000;">\n'
        + escaped
        + '\n</body>\n</html>'
    )


def _batch_header_label(col: str) -> str:
    """Return the <th> inner HTML for a column header.

    Headers are displayed in Title Case (first letter of each word). The
    underlying data is still looked up by the original column name, so this
    only affects presentation. The CONCLUSION column header is long, so it
    is split onto two lines (label + allowed options) for readability.
    """
    if col == "CONCLUSION(Confirm,Extend,Terminate)":
        return ("Conclusion<br>"
                "<span style='font-weight:normal;font-size:9pt;'>(Confirm, Extend, Terminate)</span>")
    return html_escape(col.title())


def _build_batch_table(items: List[RowItem]) -> str:
    # Explicit per-cell font so Outlook/Word rendering stays consistent across
    # all columns (it does not reliably inherit font-size from the <table>).
    rows_html = []
    for item in sorted(items, key=lambda x: (x.remaining_days, get_employee_name(x.values))):
        v = item.values
        emp_name = get_employee_name(v)
        cells = [
            f"<td style='{_BATCH_CELL_STYLE}'>{html_escape(v.get('EMPID'))}</td>",
            f"<td style='{_BATCH_CELL_STYLE}'>{html_escape(emp_name)}</td>",
            f"<td style='{_BATCH_CELL_STYLE}'>{html_escape(v.get('Hire Date'))}</td>",
            f"<td style='{_BATCH_CELL_STYLE}'>{html_escape(v.get('Probationary Period End Date'))}</td>",
            f"<td style='text-align:left;{_BATCH_CELL_STYLE}'>{item.remaining_days}</td>",
            f"<td style='{_BATCH_CELL_STYLE}'>{html_escape(item.action_type)}</td>",
        ]
        # Append the extra appraisal-rating columns (blank if not present in the sheet).
        for col in NEW_DIRECT_COLUMNS:
            cells.append(f"<td style='{_BATCH_CELL_STYLE}'>{html_escape(v.get(col))}</td>")
        rows_html.append("<tr>" + "".join(cells) + "</tr>")
    header_cells = (
        f"<th style='{_BATCH_CELL_STYLE}'>EMPID</th>"
        f"<th style='{_BATCH_CELL_STYLE}'>Employee Name</th>"
        f"<th style='{_BATCH_CELL_STYLE}'>Hire Date</th>"
        f"<th style='{_BATCH_CELL_STYLE}'>Probation End Date</th>"
        f"<th style='{_BATCH_CELL_STYLE}'>Remaining Days</th>"
        f"<th style='{_BATCH_CELL_STYLE}'>Action Type</th>"
        + "".join(f"<th style='{_BATCH_CELL_STYLE}'>{_batch_header_label(col)}</th>" for col in NEW_DIRECT_COLUMNS)
    )
    return """
<table border="1" cellspacing="0" cellpadding="6" style="border-collapse:collapse;font-family:Arial;font-size:10.5pt;">
<thead style="background-color:#1F4E78;color:white;font-size:10.5pt;">
<tr>
%s
</tr>
</thead>
<tbody>
%s
</tbody>
</table>
""" % (header_cells, "\n".join(rows_html))


def _build_rating_legend() -> str:
    """Render the 1-5 scoring guide shown under the Direct (DL) batch table."""
    lines = "".join(
        f'<div style="margin:2px 0;"><b>{score}</b> = {htmlmod.escape(desc)}</div>'
        for score, desc in RATING_LEGEND
    )
    return (
        '<div style="margin-top:12px;font-family:Arial;font-size:10.5pt;color:#000000;">'
        '<div style="font-weight:bold;margin-bottom:4px;">Scoring Guide (Rating Scale):</div>'
        + lines +
        '</div>'
    )


def _build_details_pre(v: Dict[str, Any], item: RowItem) -> str:
    """Render the employee details as a monospace <pre> block with labels padded
    so the values line up vertically, regardless of value length."""
    rows = [
        ("EMPID", html_escape(v.get("EMPID"))),
        ("Employee Name", html_escape(get_employee_name(v))),
        ("Hire Date", html_escape(v.get("Hire Date"))),
        ("Probation End Date", html_escape(v.get("Probationary Period End Date"))),
        ("Remaining Days", str(item.remaining_days)),
    ]
    width = max(len(label) for label, _ in rows)
    block = "\n".join(f"<b>{label}</b>{' ' * (width - len(label))} : {val}" for label, val in rows)
    return (
        '<pre style="font-family:Consolas,Menlo,monospace;font-size:10.5pt;'
        'line-height:1.4;margin:0;white-space:pre;color:#000000;">'
        + block
        + "</pre>"
    )


# ── Email building ────────────────────────────────────────────────────

def _render_individual(template: Dict[str, str], item: RowItem) -> tuple[str, str]:
    """Return (subject, html_body) for one employee."""
    mapping = _individual_replacements(item.values, item)
    subject = _replace_all(template["subject"], mapping)
    raw_body = _replace_all(template["body"], mapping)
    html_body = _text_to_html(raw_body)
    if "{{EMPLOYEE_DETAILS}}" in html_body:
        html_body = html_body.replace("{{EMPLOYEE_DETAILS}}", _build_details_pre(item.values, item))
    return subject, html_body


def _render_batch(template: Dict[str, str], items: List[RowItem]) -> tuple[str, str]:
    """Return (subject, html_body) for a batch of employees."""
    v0 = items[0].values
    remaining = str(items[0].remaining_days)
    batch_map = {
        "Manager Name": norm_text(v0.get("Manager Name")),
        "Days": remaining,
        "Open Days": remaining,
        "First Name": "",
        "Last Name": "",
        "EMPID": "",
        "Hire Date": "",
        "Probation End Date": "",
        "Probationary Period End Date": "",
        "Remaining Days": "",
        "Department Head": norm_text(v0.get("Department Head")),
        "2nd Manager": norm_text(v0.get("2nd Manager")),
    }
    subject = _replace_all(template["subject"], batch_map)
    raw_body = _replace_all(template["body"], batch_map)

    if "{{TABLE_ROWS}}" in raw_body:
        prefix, suffix = raw_body.split("{{TABLE_ROWS}}", 1)
        rows_html = _build_batch_table(items)
        # Escape the text halves manually, then combine with the table into
        # a single <html><body> wrapper (avoids double-wrapping).
        body_prefix = htmlmod.escape(prefix).replace("\n", "<br>\n")
        body_suffix = htmlmod.escape(suffix).replace("\n", "<br>\n")
        html_body = (
            '<html>\n<body style="font-family:Arial;font-size:10.5pt;color:#000000;">\n'
            + body_prefix + "\n" + rows_html + "\n" + _build_rating_legend() + "\n" + body_suffix
            + '\n</body>\n</html>'
        )
    else:
        html_body = _text_to_html(raw_body)
    return subject, html_body


# ── CC collection ─────────────────────────────────────────────────────

def _collect_cc_emails(items: List[RowItem]) -> str:
    seen = set()
    emails = []
    for item in items:
        for col in ("2nd Manager Email", "HR Manager"):
            val = norm_text(item.values.get(col, ""))
            if val and val not in seen:
                seen.add(val)
                emails.append(val)
    return ";".join(emails)


# ── Actual email sending ──────────────────────────────────────────────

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


def send_outlook_email(to_email: str, cc_emails: str, subject: str, html_body: str, dry_run: bool, attachments: List[Path]) -> str:
    if win32 is None or pythoncom is None:
        raise RuntimeError("pywin32 is not installed. Run: pip install pywin32")

    pythoncom.CoInitialize()
    try:
        outlook = win32.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        mail.To = to_email
        if cc_emails:
            mail.CC = cc_emails
        mail.Subject = subject
        mail.BodyFormat = 2
        mail.HTMLBody = html_body
        for path in attachments:
            if path and path.exists():
                mail.Attachments.Add(str(path))
        # Use the configured sending account if it exists in Outlook,
        # otherwise fall back to the Outlook default account.
        if SENDER_EMAIL:
            account = _find_outlook_account(outlook, SENDER_EMAIL)
            if account is not None:
                mail.SendUsingAccount = account
            else:
                print(f"  Warning: SENDER_EMAIL '{SENDER_EMAIL}' not found in Outlook accounts, using default account.")
        if dry_run:
            mail.Display(False)
            return "Draft Displayed"
        mail.Send()
        return "Sent"
    finally:
        pythoncom.CoUninitialize()


def update_rows_after_send(ws, headers: Dict[str, int], items: List[RowItem], today: date) -> None:
    for item in items:
        set_cell(ws, item.excel_row, headers, "Notification Stage", item.action_type)
        if item.relevant_date_column:
            set_cell(ws, item.excel_row, headers, item.relevant_date_column, today)
        if item.action_type == "Extension Follow-up":
            set_cell(ws, item.excel_row, headers, "Extension Form Sent", "Yes")
        set_cell(ws, item.excel_row, headers, "Last Updated", today)


def ensure_log_sheet(wb):
    if SEND_LOG_SHEET in wb.sheetnames:
        return wb[SEND_LOG_SHEET]
    ws = wb.create_sheet(SEND_LOG_SHEET)
    ws.append(["Run Timestamp", "Mode", "Manager Email", "CC", "Subject", "Row Numbers", "Status", "Error"])
    return ws


def verify_template_sheet(wb, sheet_name: str, required_types: List[str]) -> None:
    """Verify that the template sheet exists and contains all required template types"""
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Template sheet '{sheet_name}' not found in workbook. "
                        f"Please ensure it exists with columns: Template Type, Trigger, Subject, Body")
    
    ws = wb[sheet_name]
    templates = load_templates(ws)
    validate_templates(templates, required_types)


# ── Main ──────────────────────────────────────────────────────────────

def main() -> int:
    parser = argparse.ArgumentParser(description="Send probation review reminders based on Excel tracking workbook.")
    parser.add_argument("--workbook", default=None, help="Path to the tracking workbook (overrides input_file in .env).")
    parser.add_argument("--dir", default=None, help="Working (data) directory; the workbook is picked from inside it.")
    parser.add_argument("--dry-run", action="store_true", default=False, help="Display drafts instead of sending.")
    parser.add_argument("--no-backup", action="store_true", help="Do not create a backup copy before saving updates.")
    parser.add_argument("--headless", action="store_true", help="Print the result summary instead of showing a GUI message box (for automation).")
    args = parser.parse_args()

    # Determine the workbook: CLI arg > dialog (defaulting to last selection).
    if args.workbook:
        workbook_path = Path(args.workbook)
    else:
        # Resolve the working (data) directory: --dir > last chosen > default data folder.
        workdir = Path(args.dir) if args.dir else load_workdir()
        # Working-directory selection is a web-run behaviour only. A normal IDE /
        # command-line run picks the file directly (no directory dialog).
        if not args.dir and is_web_run():
            picked_dir = pick_workdir(str(workdir))
            if picked_dir:
                workdir = Path(picked_dir)
                save_workdir(str(workdir))
        workdir.mkdir(parents=True, exist_ok=True)

        last = load_last_workbook(workdir)
        picked = pick_workbook(workdir, last)
        if not picked:
            notify_user("Cancelled", "No workbook selected. Operation cancelled.")
            return 0
        workbook_path = Path(picked)
        save_last_workbook(str(workbook_path), workdir)

    if not workbook_path.exists():
        notify_user("File Not Found", f"Workbook not found:\n{workbook_path}", warn=True)
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    today = date.today()
    run_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    if not args.no_backup:
        backup_dir = workbook_path.parent / "backup"
        backup_dir.mkdir(exist_ok=True)
        backup_path = backup_dir / f"{workbook_path.stem}_backup_{datetime.now():%Y%m%d_%H%M%S}{workbook_path.suffix}"
        shutil.copy2(workbook_path, backup_path)

    wb = load_workbook(workbook_path)
    if TRACKING_SHEET not in wb.sheetnames:
        raise ValueError(f"Sheet not found: {TRACKING_SHEET}")

    # Verify template sheets exist and contain required templates
    REQUIRED_INDIVIDUAL_TYPES = ["Initial Notification", "Reminder", "Escalation", "Overdue", "Extension Follow-up"]
    REQUIRED_BATCH_TYPES = ["Initial Notification", "Reminder", "Escalation", "Overdue", "Extension Follow-up"]
    
    verify_template_sheet(wb, "IDL", REQUIRED_INDIVIDUAL_TYPES)
    verify_template_sheet(wb, "DL", REQUIRED_BATCH_TYPES)
    
    # Load templates from Excel (only)
    individual_templates = load_templates(wb["IDL"])
    batch_templates = load_templates(wb["DL"])

    ws = wb[TRACKING_SHEET]
    header_row = find_header_row(ws)
    headers = build_header_map(ws, header_row)
    log_ws = ensure_log_sheet(wb)

    pending_items = collect_pending_items(ws, headers, today)
    manager_groups = group_by_manager(pending_items)

    success_count = 0
    failure_count = 0

    for manager_email, items in manager_groups.items():
        direct_items = [i for i in items if i.indicator == "direct"]
        indirect_items = [i for i in items if i.indicator != "direct"]

        # ── BATCH emails for Direct employees ──
        if direct_items:
            for action_type in sorted({i.action_type for i in direct_items}):
                batch = [i for i in direct_items if i.action_type == action_type]
                template = batch_templates.get(action_type)
                if not template:
                    print(f"  Warning: no batch template for '{action_type}' in DL, skipping {len(batch)} Direct row(s)")
                    continue

                subject, html_body = _render_batch(template, batch)

                cc_emails = _collect_cc_emails(batch) if action_type in ("Escalation", "Overdue") else ""

                # Direct (DL) batch emails carry the ratings inline + scoring
                # legend, so the Performance Appraisal attachment is omitted.
                attachments = []

                row_numbers = ",".join(str(i.excel_row) for i in batch)
                try:
                    status = send_outlook_email(manager_email, cc_emails, subject, html_body, args.dry_run, attachments)
                    if not args.dry_run:
                        update_rows_after_send(ws, headers, batch, today)
                    log_ws.append([run_ts, "DRY_RUN" if args.dry_run else "SEND", manager_email, cc_emails, subject, row_numbers, status, ""])
                    success_count += 1
                except Exception as exc:
                    failure_count += 1
                    err = f"{type(exc).__name__}: {exc}"
                    log_ws.append([run_ts, "DRY_RUN" if args.dry_run else "SEND", manager_email, cc_emails, subject, row_numbers, "Failed", err])
                    traceback.print_exc()

        # ── INDIVIDUAL emails for Indirect employees ──
        if indirect_items:
            for item in indirect_items:
                template = individual_templates.get(item.action_type)
                if not template:
                    print(f"  Warning: no individual template for '{item.action_type}' in IDL, skipping {item.excel_row}")
                    continue

                subject, html_body = _render_individual(template, item)

                cc_emails = _collect_cc_emails([item]) if item.action_type in ("Escalation", "Overdue") else ""

                emp_name = safe_filename(get_employee_name(item.values))
                appraisal_copies = []
                for base, label in ((PERFORMANCE_APPRAISAL_PATH, "Confirmation"),
                                    (PERFORMANCE_APPRAISAL_EXT_PATH, "Extention")):
                    if base and base.exists():
                        appraisal_copy = base.with_name(f"Performance Appraisal For {label} - {emp_name}{base.suffix}")
                        shutil.copy2(base, appraisal_copy)
                        appraisal_copies.append(appraisal_copy)

                attachments = []
                attachments.extend(appraisal_copies)

                row_numbers = str(item.excel_row)
                try:
                    status = send_outlook_email(manager_email, cc_emails, subject, html_body, args.dry_run, attachments)
                    if not args.dry_run:
                        update_rows_after_send(ws, headers, [item], today)
                    log_ws.append([run_ts, "DRY_RUN" if args.dry_run else "SEND", manager_email, cc_emails, subject, row_numbers, status, ""])
                    success_count += 1
                except Exception as exc:
                    failure_count += 1
                    err = f"{type(exc).__name__}: {exc}"
                    log_ws.append([run_ts, "DRY_RUN" if args.dry_run else "SEND", manager_email, cc_emails, subject, row_numbers, "Failed", err])
                    traceback.print_exc()
                finally:
                    for copy in appraisal_copies:
                        if copy.exists():
                            copy.unlink()

    if not args.dry_run:
        wb.save(workbook_path)

    summary = (
        f"Workbook: {workbook_path}\n"
        f"Pending employee rows processed: {len(pending_items)}\n"
        f"Emails sent/drafted: {success_count}\n"
        f"Emails failed: {failure_count}\n"
        f"Mode: {'DRY RUN' if args.dry_run else 'SEND'}\n"
        f"Completed."
    )

    # In GUI/executable mode, surface the result via a dialog instead of stdout.
    # A web run (or --headless) prints to stdout so the result lands in the
    # online run log instead of popping a tkinter dialog.
    if args.headless or is_web_run():
        print(summary)
    elif getattr(sys, "frozen", False) or not sys.stdout or sys.stdout.isatty() is False:
        if failure_count == 0:
            notify_user("Done", summary)
        else:
            notify_user("Completed with failures", summary, warn=True)
    else:
        print(summary)
    return 0 if failure_count == 0 else 1


if __name__ == "__main__":
    sys.exit(main())