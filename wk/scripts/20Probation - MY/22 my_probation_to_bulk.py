"""DEV · Probation Review → MY Plant bulk input converter + send write-back.

Two modes (--mode):

  convert    Read the probation review tracking template, keep only rows whose
             "Evaluation Form Received" = Yes AND "Bulk File" != Yes (skip rows
             already in a bulk file), transform them into the DocuSign bulk-send
             input file (MY_Probation_Plant.input.xlsx), and mark the source rows
             with "Bulk File" = Yes. The column mapping + filter are also written
             back into the template (Conversion_Rules sheet) together with a
             row-level map (Conversion_Map sheet) used by write-back.

  writeback  After the bulk send is performed in the Workbench, read the latest
             batch job from DEV/data/batch_send.db, correlate each sent row back to
             its tracking row via Conversion_Map, and update the tracking status
             (Review Form Sent = Yes, Initial Email Sent Date) + append Send_Log.

Convention: this is a numeric-prefixed runnable script living in the
"20 Probation" module folder.

Usage:
  python "22 probation_to_bulk.py" --mode convert [--dry-run]
  python "22 probation_to_bulk.py" --mode writeback [--job-id N] [--dry-run]
"""
from __future__ import annotations

import argparse
import os
import re
import sqlite3
import sys
from datetime import datetime, timedelta
from pathlib import Path

import openpyxl
import json
import tkinter as tk
from tkinter import filedialog

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
_DEV_DIR = Path(__file__).resolve().parent.parent
# Default data folder (used only as a fallback for --help / the file picker).
# At runtime the chosen workbook drives source + target paths.
_DATA_DIR = _DEV_DIR / "data" / "20Probation"
SOURCE_XLSX = _DATA_DIR / "Probation_Review_Tracking_Template.xlsx"
TARGET_XLSX = _DATA_DIR / "MY_Probation_Plant.input.xlsx"
JOB_DB = _DEV_DIR / "data" / "batch_send.db"

# Shared "last opened workbook" persistence — same file as the reminder script,
# so both tools remember the same tracking template.
_BASE_DIR = Path(__file__).resolve().parent
_LAST_WB_DIR = _BASE_DIR.parent / "data" / _BASE_DIR.name
_LAST_WB_DIR.mkdir(parents=True, exist_ok=True)
LAST_WORKBOOK_CONFIG = _LAST_WB_DIR / "last_workbook.json"


def load_last_workbook() -> Optional[str]:
    """Return the last selected workbook path persisted in last_workbook.json, or None."""
    try:
        if LAST_WORKBOOK_CONFIG.exists():
            data = json.loads(LAST_WORKBOOK_CONFIG.read_text(encoding="utf-8"))
            path = data.get("last_workbook")
            if path and Path(path).exists():
                return path
    except Exception:
        pass
    return None


def save_last_workbook(path: str) -> None:
    """Persist the selected workbook path to last_workbook.json."""
    try:
        LAST_WORKBOOK_CONFIG.write_text(
            json.dumps({"last_workbook": str(path)}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except Exception:
        pass


def pick_workbook(initial: Optional[str]) -> Optional[str]:
    """Show a file picker dialog, defaulting to the last selected file.

    Returns the chosen path, or None if the user cancels.
    """
    root = tk.Tk()
    root.withdraw()
    try:
        initial_dir = str(Path(initial).parent) if initial else str(_BASE_DIR)
        initial_file = str(initial) if initial else str(SOURCE_XLSX)
        return filedialog.askopenfilename(
            title="Select Probation Review Tracking Workbook",
            initialdir=initial_dir,
            initialfile=Path(initial_file).name,
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        ) or None
    finally:
        root.destroy()

# Source (Tracking sheet) header detection
HEADER_MARKERS = ("EMPID", "Evaluation Form Received")
FILTER_COLUMN = "Evaluation Form Received"
BULKFILE_COLUMN = "Bulk File"
REVIEW_SENT_COLUMN = "Review Form Sent"
RECEIVED_DATE_COLUMN = "Received Date"
ICNR_COLUMN = "ICNR"
END_DATE_COLUMN = "Probationary Period End Date"

BUSINESS_NAME = "Example Company Malaysia"
DATE_FMT = "%d/%m/%Y"  # Malaysian dd/mm/yyyy, matches the template's existing dates

# Source column -> target (Bulk Recipients) column mapping
COLUMN_MAP = {
    "Manager::Name": "Manager Name",
    "Manager::Email": "Manager Email",
    "Employee::Name": "Employee Name",
    "Employee::Email": "Personal email",
    "Employee::Identification Card Number": ICNR_COLUMN,
    "Document Generation::Employee_Full_Name": "Employee Name",
    "Document Generation::Identification_Card_Number": ICNR_COLUMN,
    "Document Generation::Business_Name": None,            # constant BUSINESS_NAME
    "Document Generation::Initiate_Date": "Hire Date",      # formatted, no +1
    "Document Generation::Effective_Date": END_DATE_COLUMN,  # +1 day
    "Document Generation::Job_Title": "Job Title",
    "Document Generation::Manager_Name": "Manager Name",
    "Document Generation::Manager_Title": "Manager Title",
    "Document Generation::BU": "BU",                        # only filled when the template has a BU DocGen field
}

# Source columns that must exist in the Tracking sheet for the DocGen mapping
# to carry the full employee/manager info into the bulk input. convert() adds
# any missing ones (like it already does for ICNR) so users can fill them in.
REQUIRED_SOURCE_COLUMNS = ["Job Title", "BU", "Manager Title"]

# Default values per target (Bulk Recipients) column. Applied when the source
# Tracking value is empty/missing, so the DocuSign document never shows a blank
# field. Only text fields get a default — date fields (Initiate/Effective) stay
# empty when missing rather than showing a wrong date.
FIELD_DEFAULTS = {
    "Document Generation::Job_Title": "N/A",
    "Document Generation::Manager_Title": "N/A",
    "Document Generation::BU": "N/A",
}

# Email subject for each bulk-sent envelope. The template's defaultSubject uses a
# [[Employee_UserName]] merge token that has NO matching DocGen field (the
# template's field is Employee_Full_Name), so it would be sent literally.
# We build a concrete per-row subject carrying the employee full name instead.
SUBJECT_TEMPLATE = "MY_Probation_Plant - {employee_name}"

# Fixed DocuSign template for the Probation bulk send. This is the DocGen
# template used by Bulk Send 2 (MY_Probation_Plant); the convert output is a
# v2 DocGen import template, so its Envelope Fields sheet records this id/name.
DOCGEN_TEMPLATE_ID = "REPLACE_WITH_DOCGEN_TEMPLATE_ID"
DOCGEN_TEMPLATE_NAME = "MY_Probation_Plant"
TEST_EMAIL = "user@example.com"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def _find_header_row(ws) -> int:
    """Return the 1-based row index of the Tracking header row."""
    for ri, row in enumerate(ws.iter_rows(values_only=True), start=1):
        cells = [str(c) for c in row if c is not None]
        if all(m in cells for m in HEADER_MARKERS):
            return ri
    raise RuntimeError("Cannot locate the Tracking header row (markers: %s)" % ", ".join(HEADER_MARKERS))


def _norm(v) -> str:
    return "" if v is None else str(v).strip()


def _parse_date(v):
    """Parse a date cell (datetime or string) into a datetime, or None."""
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v
    s = _norm(v)
    for fmt in (DATE_FMT, "%Y-%m-%d", "%m/%d/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    # last resort: try ISO
    try:
        return datetime.fromisoformat(s[:19])
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# convert mode
# ---------------------------------------------------------------------------
def do_convert(dry_run: bool, source_xlsx: Path, target_xlsx: Path) -> None:
    if not source_xlsx.exists():
        raise SystemExit(f"Source not found: {source_xlsx}")
    if not target_xlsx.exists():
        raise SystemExit(f"Target not found: {target_xlsx}")

    src = openpyxl.load_workbook(source_xlsx)
    if "Tracking" not in src.sheetnames:
        raise SystemExit("Source has no 'Tracking' sheet")
    tws = src["Tracking"]
    header_row = _find_header_row(tws)
    headers = [str(c) for c in next(tws.iter_rows(min_row=header_row, max_row=header_row, values_only=True))]
    col_idx = {name: i for i, name in enumerate(headers) if name}

    def cval(row_cells, name):
        i = col_idx.get(name)
        return row_cells[i] if i is not None and i < len(row_cells) else None

    # Ensure required source columns exist in the Tracking sheet (ICNR is added
    # automatically; so are Job Title / BU / Manager Title so the DocGen fields
    # can carry the full info into the bulk input).
    next_free_col = len(headers)  # 0-based; columns added below extend the sheet
    for col_name in [ICNR_COLUMN] + REQUIRED_SOURCE_COLUMNS:
        if col_name not in col_idx:
            tws.cell(row=header_row, column=next_free_col + 1, value=col_name)
            col_idx[col_name] = next_free_col
            print(f"[convert] added new source column '{col_name}' at col {next_free_col + 1}")
            next_free_col += 1

    # Collect filtered rows: Evaluation Form Received == Yes, EMPID present,
    # and Bulk File != Yes (skip rows already pushed into a bulk file)
    filtered = []  # list of (excel_row, values_tuple)
    bulk_col = col_idx[BULKFILE_COLUMN] + 1  # 1-based for writing
    for ri in range(header_row + 1, tws.max_row + 1):
        vals = [c for c in next(tws.iter_rows(min_row=ri, max_row=ri, values_only=True))]
        teid = _norm(cval(vals, "EMPID"))
        received = _norm(cval(vals, FILTER_COLUMN)).lower()
        bulk = _norm(cval(vals, BULKFILE_COLUMN)).lower()
        if not teid:
            continue
        if received not in ("yes", "y", "true"):
            continue
        if bulk in ("yes", "y", "true"):
            continue
        filtered.append((ri, vals))

    print(f"[convert] filtered rows (Evaluation Form Received=Yes, EMPID present, Bulk File!=Yes): {len(filtered)}")

    # Build Bulk Recipients rows
    target = openpyxl.load_workbook(target_xlsx)
    bws = target["Bulk Recipients"]
    b_headers = [str(c) for c in next(bws.iter_rows(min_row=1, max_row=1, values_only=True))]
    b_col_idx = {name: i for i, name in enumerate(b_headers) if name}

    def get_src(name):
        i = col_idx.get(name)
        return vals[i] if i is not None and i < len(vals) else None

    out_rows = []
    map_rows = []  # (input_row_1based, tracking_excel_row, teid, employee_name, manager_email)
    for n, (excel_row, vals) in enumerate(filtered, start=1):
        row = {}
        for tcol, scol in COLUMN_MAP.items():
            if scol is None:
                row[tcol] = BUSINESS_NAME if tcol == "Document Generation::Business_Name" else ""
                continue
            v = get_src(scol)
            if tcol == "Document Generation::Effective_Date":
                d = _parse_date(v)
                row[tcol] = (d + timedelta(days=1)).strftime(DATE_FMT) if d else ""
            elif tcol == "Document Generation::Initiate_Date":
                d = _parse_date(v)
                row[tcol] = d.strftime(DATE_FMT) if d else ""
            else:
                row[tcol] = _norm(v)
        # Fall back to a default value when the source data was empty, so the
        # DocuSign document never shows a blank field.
        for tcol, default in FIELD_DEFAULTS.items():
            if tcol in row and not row.get(tcol):
                row[tcol] = default
        # Employee full name is used in several places (document DocGen field
        # Employee_Full_Name + email subject). Resolve the subject per row with
        # the employee full name so no [[...]] token is left unresolved.
        emp_name = row.get("Document Generation::Employee_Full_Name") or _norm(get_src("Employee Name"))
        row["email_subject"] = SUBJECT_TEMPLATE.format(employee_name=emp_name) if emp_name else ""
        # Preserve sample-like blank fields for columns not in the mapping
        out_rows.append(row)
        # input_row must match the webapp's batch_rows.row_number, which is the
        # 1-based Excel DATA row in the Bulk Recipients sheet (header is row 1,
        # so the n-th filtered row lands on Excel row n+1). The webapp's
        # parse_workbook emits row_number = idx+2, so record n+1 here.
        map_rows.append((n + 1, excel_row, _norm(get_src("EMPID")),
                         _norm(get_src("Employee Name")), _norm(get_src("Manager Email"))))

    if dry_run:
        print(f"[convert DRY-RUN] would write {len(out_rows)} recipient rows to {target_xlsx.name}")
        print(f"[convert DRY-RUN] would set Bulk File=Yes on {len(filtered)} source rows + write Conversion_Rules/Conversion_Map")
        for r in out_rows[:3]:
            print("   sample:", {k: r.get(k, "") for k in (
                "email_subject", "Employee::Name", "Employee::Email", "Manager::Email",
                "Document Generation::Effective_Date", "Document Generation::Initiate_Date",
                "Document Generation::Job_Title", "Document Generation::Manager_Title", "Document Generation::BU")})
        return

    # Write Bulk Recipients (keep header, replace data rows)
    for r in range(2, bws.max_row + 1):
        for c in range(1, bws.max_column + 1):
            bws.cell(row=r, column=c, value=None)
    for i, row in enumerate(out_rows, start=2):
        for tcol, val in row.items():
            ci = b_col_idx.get(tcol)
            if ci is not None:
                bws.cell(row=i, column=ci + 1, value=val)
    # Make the output a self-describing v2 (DocGen) import template.
    _write_envelope_fields(target, DOCGEN_TEMPLATE_ID, DOCGEN_TEMPLATE_NAME, len(out_rows))
    target.save(target_xlsx)
    print(f"[convert] wrote {len(out_rows)} recipient rows -> {target_xlsx.name}")

    # Mark Bulk File = Yes in source Tracking
    for excel_row, _ in filtered:
        tws.cell(row=excel_row, column=bulk_col, value="Yes")
    _write_rules_and_map(src, tws, header_row, headers, len(filtered), map_rows, source_xlsx.name, target_xlsx.name)
    src.save(source_xlsx)
    print(f"[convert] set Bulk File=Yes on {len(filtered)} source rows; rules+map written to template")


def _write_envelope_fields(target, template_id: str, template_name: str, n_rows: int) -> None:
    """Write the Envelope Fields metadata sheet so the output is a self-describing
    v2 (DocGen / Bulk Send 2) import template. ``max_rows`` matches the number of
    recipient rows just written, so the Workbench enforces the same count."""
    if "Envelope Fields" in target.sheetnames:
        del target["Envelope Fields"]
    ws = target.create_sheet("Envelope Fields")
    ws.append(["key", "value"])
    ws.append(["template_id", template_id])
    ws.append(["template_name", template_name])
    ws.append(["max_rows", str(n_rows)])
    ws.append(["method", "docgen"])
    ws.append(["test_email", TEST_EMAIL])


def _write_rules_and_map(src, tws, header_row, headers, n_filtered, map_rows, source_name: str, target_name: str) -> None:
    # Conversion_Rules sheet: human-readable mapping + filter
    if "Conversion_Rules" in src.sheetnames:
        del src["Conversion_Rules"]
    rs = src.create_sheet("Conversion_Rules")
    rs.append(["Field", "Value / Mapping"])
    rs.append(["Source file", source_name])
    rs.append(["Target file", target_name])
    rs.append(["Filter", f"{FILTER_COLUMN} = Yes AND EMPID not empty AND {BULKFILE_COLUMN} != Yes"])
    rs.append(["ICNR column", f"added to Tracking if missing; target Identification Card Number columns read from it"])
    rs.append(["Effective Date", f"{END_DATE_COLUMN} + 1 day (format {DATE_FMT})"])
    rs.append(["Business Name", BUSINESS_NAME])
    rs.append(["", ""])
    rs.append(["Target column", "Source column"])
    for tcol, scol in COLUMN_MAP.items():
        rs.append([tcol, scol if scol else f"(constant: {BUSINESS_NAME})"])
    rs.append(["", ""])
    rs.append(["Generated at", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    rs.append(["Filtered row count", n_filtered])

    # Conversion_Map sheet: input_row <-> tracking Excel row (for write-back)
    if "Conversion_Map" in src.sheetnames:
        del src["Conversion_Map"]
    ms = src.create_sheet("Conversion_Map")
    ms.append(["input_row", "tracking_row", "teid", "employee_name", "manager_email"])
    for n, excel_row, teid, ename, memail in map_rows:
        ms.append([n, excel_row, teid, ename, memail])


# ---------------------------------------------------------------------------
# writeback mode
# ---------------------------------------------------------------------------
def do_writeback(job_id: int | None, dry_run: bool, source_xlsx: Path) -> None:
    if not JOB_DB.exists():
        raise SystemExit(f"Job DB not found: {JOB_DB}")
    if not source_xlsx.exists():
        raise SystemExit(f"Source not found: {source_xlsx}")

    conn = sqlite3.connect(str(JOB_DB))
    if job_id is None:
        row = conn.execute("SELECT id, created_at, status FROM batch_jobs ORDER BY id DESC LIMIT 1").fetchone()
        if not row:
            raise SystemExit("No batch jobs found")
        job_id, created_at, _ = row
    else:
        row = conn.execute("SELECT id, created_at, status FROM batch_jobs WHERE id=?", (job_id,)).fetchone()
        if not row:
            raise SystemExit(f"Job {job_id} not found")
        job_id, created_at, _ = row
    job_rows = conn.execute(
        "SELECT row_number, envelope_id, recipient_role, status, message "
        "FROM batch_rows WHERE job_id=? ORDER BY row_number", (job_id,)
    ).fetchall()
    conn.close()
    print(f"[writeback] job_id={job_id} created_at={created_at} rows={len(job_rows)}")

    # Map input row_number -> succeeded?
    success_by_row = {}
    for rn, env_id, role, status, msg in job_rows:
        success_by_row.setdefault(rn, False)
        if status == "success":
            success_by_row[rn] = True

    # Load Conversion_Map from the template
    src = openpyxl.load_workbook(source_xlsx)
    if "Conversion_Map" not in src.sheetnames:
        raise SystemExit("Conversion_Map sheet missing in template; run convert first")
    mws = src["Conversion_Map"]
    track_by_input = {}
    for r in mws.iter_rows(min_row=2, values_only=True):
        if not r or r[0] is None:
            continue
        track_by_input[int(r[0])] = int(r[1])

    tws = src["Tracking"]
    header_row = _find_header_row(tws)
    headers = [str(c) for c in next(tws.iter_rows(min_row=header_row, max_row=header_row, values_only=True))]
    col_idx = {name: i for i, name in enumerate(headers) if name}
    review_col = col_idx.get(REVIEW_SENT_COLUMN)
    sent_date_col = col_idx.get("Initial Email Sent Date")
    send_log = src["Send_Log"] if "Send_Log" in src.sheetnames else src.create_sheet("Send_Log")

    send_date = _norm(created_at)[:10]
    try:
        send_date = datetime.strptime(_norm(created_at)[:19], "%Y-%m-%d %H:%M:%S").strftime(DATE_FMT)
    except ValueError:
        pass

    updated = 0
    log_entries = []
    for rn, ok in success_by_row.items():
        trow = track_by_input.get(rn)
        if trow is None:
            print(f"[writeback] input_row {rn}: no Tracking mapping, skipped")
            continue
        if not ok:
            print(f"[writeback] input_row {rn} (Tracking row {trow}): not all recipients succeeded, skipped")
            continue
        if dry_run:
            print(f"[writeback DRY-RUN] Tracking row {trow}: set {REVIEW_SENT_COLUMN}=Yes, Initial Email Sent Date={send_date}")
            updated += 1
            continue
        if review_col is not None:
            tws.cell(row=trow, column=review_col + 1, value="Yes")
        if sent_date_col is not None:
            tws.cell(row=trow, column=sent_date_col + 1, value=send_date)
        log_entries.append([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "SEND",
                            "", "", f"Probation bulk job {job_id} row {rn}", str(trow), "Sent", ""])
        updated += 1

    if dry_run:
        print(f"[writeback DRY-RUN] would update {updated} Tracking rows + append {len(log_entries)} Send_Log entries")
        return

    for e in log_entries:
        send_log.append(e)
    src.save(source_xlsx)
    print(f"[writeback] updated {updated} Tracking rows; appended {len(log_entries)} Send_Log entries")


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------
def main() -> None:
    ap = argparse.ArgumentParser(description="Probation Review -> MY Plant bulk input converter")
    ap.add_argument("--mode", choices=["convert", "writeback"], default="convert")
    ap.add_argument("--workbook", default=None, help="Path to the tracking workbook (overrides the file picker / last opened)")
    ap.add_argument("--job-id", type=int, default=None, help="batch job id for writeback (default: latest)")
    ap.add_argument("--dry-run", action="store_true", help="print planned changes without writing")
    args = ap.parse_args()

    # Choose the workbook: CLI arg > file picker (defaulting to last opened file)
    if args.workbook:
        source_xlsx = Path(args.workbook)
    else:
        last = load_last_workbook()
        picked = pick_workbook(last)
        if not picked:
            print("No workbook selected; operation cancelled.")
            return 0
        source_xlsx = Path(picked)
        save_last_workbook(str(source_xlsx))
    if not source_xlsx.exists():
        raise SystemExit(f"Workbook not found: {source_xlsx}")

    # The bulk input file lives beside the chosen tracking workbook.
    target_xlsx = source_xlsx.parent / "MY_Probation_Plant.input.xlsx"

    if args.mode == "convert":
        do_convert(args.dry_run, source_xlsx, target_xlsx)
    else:
        do_writeback(args.job_id, args.dry_run, source_xlsx)


if __name__ == "__main__":
    main()
