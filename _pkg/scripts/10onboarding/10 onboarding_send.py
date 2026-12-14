#!/usr/bin/env python3
"""
Onboarding Sender — Multi-template onboarding envelope sender.

Orchestrates the complete onboarding envelope-sending flow:
1. Reads the comprehensive onboarding XLSX data
2. For each employee, sends separate envelopes for each document type
3. Tracks all envelopes in the tracking database
4. Generates a summary report

This script delegates to the existing docusign_bulk_send.py logic for
actual envelope creation, so it reuses all the tested API interaction code.

Usage:
    # Send onboarding documents to all employees
    python onboarding_send.py --xlsx data.xlsx --account EXAMPLE_ACCOUNT_ID

    # Send only specific document types
    python onboarding_send.py --xlsx data.xlsx --doc-types offer_letter nda

    # Dry-run (validate without sending)
    python onboarding_send.py --xlsx data.xlsx --dry-run

    # Use specific template IDs (skip auto-discovery)
    python onboarding_send.py --xlsx data.xlsx \\
        --template-map '{"offer_letter": "<GUID>", "nda": "<GUID>"}'
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import sqlite3
import sys
import datetime
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


# Add parent dir for imports
PARENT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PARENT))

from docusign_auth import get_access_token, get_api_headers, _base_url

# Reuse tracking DB from docusign_bulk_send
BULK_SEND_DIR = PARENT
TRACKING_DB: Path = BULK_SEND_DIR / "tracking.db"

import urllib.request
import urllib.error


# ---------------------------------------------------------------------------
# Template ID mapping — document type → template identifier
# ---------------------------------------------------------------------------

# Default template IDs for account EXAMPLE_ACCOUNT_ID (main)
# Each entry: (template_id, role_name)
DEFAULT_TEMPLATES_EXAMPLE: Dict[str, tuple[str, str]] = {
    "offer_letter": ("REPLACE_WITH_TEMPLATE_ID", "New Hire"),      # Employment Offer Letter 2025 (role: New Hire)
    "nda": ("REPLACE_WITH_TEMPLATE_ID", "Employee"),               # Employee Confidentiality Agreement (role: Employee)
    "privacy_authorization": ("REPLACE_WITH_TEMPLATE_ID", "Employee"),
    "info_collection_form": ("REPLACE_WITH_TEMPLATE_ID", "Employee"),
    "bank_info": ("REPLACE_WITH_BANK_TEMPLATE_ID", "Employee"),
    "id_documents": ("REPLACE_WITH_IDDOC_TEMPLATE_ID", "Employee"),
}

# Default template IDs for account EXAMPLE_ACCOUNT_ID (example-MY)
DEFAULT_TEMPLATES_EXAMPLE: Dict[str, tuple[str, str]] = {
    "offer_letter": ("REPLACE_WITH_OFFER_TEMPLATE_ID", "New Hire"),      # Employment Offer Letter 2025 (role: New Hire)
    "nda": ("REPLACE_WITH_NDA_TEMPLATE_ID", "Employee"),               # MY_Onboarding_Information_Collection
    "privacy_authorization": ("REPLACE_WITH_PRIVACY_TEMPLATE_ID", "Employee"),
    "info_collection_form": ("REPLACE_WITH_INFO_TEMPLATE_ID", "Employee"),
    "bank_info": ("REPLACE_WITH_BANK_TEMPLATE_ID", "Employee"),
    "id_documents": ("REPLACE_WITH_IDDOC_TEMPLATE_ID", "Employee"),
}

DOCUMENT_TYPE_LABELS: Dict[str, str] = {
    "offer_letter": "录用通知书 (Offer Letter)",
    "nda": "保密协议 (NDA)",
    "privacy_authorization": "个人信息授权书 (Privacy Authorization)",
    "info_collection_form": "个人信息采集表 (Info Collection)",
    "bank_info": "银行账户信息 (Bank Info)",
    "id_documents": "证件信息采集 (ID Documents)",
}


# ---------------------------------------------------------------------------
# XLSX data loading
# ---------------------------------------------------------------------------

try:
    import openpyxl
except ImportError:
    openpyxl = None


def load_xlsx_sheets(xlsx_path: Path) -> Dict[str, List[Dict[str, str]]]:
    """Load all sheets from the onboarding XLSX."""
    if openpyxl is None:
        print("ERROR: openpyxl required: pip install openpyxl")
        sys.exit(1)

    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    result: Dict[str, List[Dict[str, str]]] = {}

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if len(rows) < 2:
            continue

        # Find header row
        header_row_idx = 0
        for i, row in enumerate(rows):
            if row[0] and str(row[0]).strip() in (
                "employee_id", "employee_name", "name", "email",
            ):
                header_row_idx = i
                break

        headers = [str(h).strip() if h else "" for h in rows[header_row_idx]]
        sheet_rows = []
        for row in rows[header_row_idx + 1:]:
            if row[0] is None or str(row[0]).strip() == "":
                continue
            record = {}
            for col_idx, val in enumerate(row):
                if col_idx < len(headers) and headers[col_idx]:
                    record[headers[col_idx]] = str(val).strip() if val is not None else ""
            if record.get("employee_id"):
                sheet_rows.append(record)
        result[sheet_name] = sheet_rows

    wb.close()
    return result


def get_employee_data(
    sheets: Dict[str, List[Dict[str, str]]],
    employee_id: str,
) -> Dict[str, Dict[str, str]]:
    """Get all data for one employee across all sheets."""
    data: Dict[str, Dict[str, str]] = {}
    for sheet_name, rows in sheets.items():
        for row in rows:
            if row.get("employee_id") == employee_id:
                data[sheet_name] = row
                break
    return data


# ---------------------------------------------------------------------------
# CSV generation (for docusign_bulk_send.py consumption)
# ---------------------------------------------------------------------------

FIELD_MAP: Dict[str, Dict[str, str]] = {
    "offer_letter": {
        # CSV column name (must match template tab label) → source field name in XLSX
        "employee_name": "employee_name",
        "employee_email": "employee_email",
        "position": "position",
        "department": "department",
        "contract_start_date": "contract_start_date",
        "contract_end_date": "contract_end_date",
        "base_salary": "base_salary",
        "salary_currency": "salary_currency",
        "work_location": "work_location",
    },
    "nda": {
        "employee_name": "employee_name",
        "employee_email": "employee_email",
        "nda_company_name": "nda_company_name",
        "nda_date": "nda_date",
        "nda_disclosure_period": "nda_disclosure_period",
    },
    "privacy_authorization": {
        "employee_name": "employee_name",
        "employee_email": "employee_email",
        "id_card_number": "id_card_number",
        "privacy_consent_date": "privacy_consent_date",
        "privacy_purpose": "privacy_purpose",
        "data_retention_years": "data_retention_years",
    },
    "info_collection_form": {
        "employee_name": "employee_name",
        "employee_email": "employee_email",
        "phone": "phone",
        "gender": "gender",
        "date_of_birth": "date_of_birth",
        "id_card_number": "id_card_number",
        "nationality": "nationality",
        "marital_status": "marital_status",
        "address": "address",
        "emergency_contact": "emergency_contact",
        "emergency_phone": "emergency_phone",
        "highest_education": "highest_education",
        "position": "position",
        "work_location": "work_location",
    },
    "bank_info": {
        "employee_name": "employee_name",
        "employee_email": "employee_email",
        "bank_name": "bank_name",
        "bank_account": "bank_account",
        "bank_account_name": "bank_account_name",
        "bank_branch": "bank_branch",
    },
    "id_documents": {
        "employee_name": "employee_name",
        "employee_email": "employee_email",
        "id_card_type": "id_card_type",
        "id_card_number": "id_card_number",
        "passport_number": "passport_number",
        "work_permit_number": "work_permit_number",
    },
}

# Sheets needed per document type
DOC_SHEET_MAP: Dict[str, str] = {
    "offer_letter": "Contract Info",
    "nda": "NDA & Authorization",
    "privacy_authorization": "NDA & Authorization",
    "info_collection_form": "Contract Info",
    "bank_info": "Bank Info",
    "id_documents": "ID Documents",
}


def _find_field(
    sheets: Dict[str, List[Dict[str, str]]],
    employee_id: str,
    field_name: str,
    sheet_order: List[str],
) -> str:
    """Find a field value across multiple sheets for a given employee."""
    for sheet_name in sheet_order:
        sheet_rows = sheets.get(sheet_name, [])
        for row in sheet_rows:
            if row.get("employee_id") == employee_id:
                val = row.get(field_name, "")
                if val:
                    return val
        # Also try case-insensitive match on keys
        for row in sheet_rows:
            if row.get("employee_id") == employee_id:
                for k, v in row.items():
                    if k.lower().replace(" ", "_") == field_name.lower().replace(" ", "_"):
                        if v:
                            return v
    return ""


def generate_template_csv(
    sheets: Dict[str, List[Dict[str, str]]],
    doc_type: str,
    template_id: str,
    output_dir: Path,
) -> Optional[Path]:
    """Generate a CSV for a specific document type, consumable by docusign_bulk_send.py.

    FIELD_MAP maps CSV column name → source field name in XLSX sheets.
    Source fields are searched in: Employee Info → Doc-specific sheet → NDA & Authorization.

    Returns:
        Path to generated CSV, or None if no data.
    """
    field_map = FIELD_MAP.get(doc_type)
    if not field_map:
        return None

    emp_sheet = sheets.get("Employee Info", [])
    data_sheet_name = DOC_SHEET_MAP.get(doc_type, "Contract Info")
    rows: List[Dict[str, str]] = []

    for emp in emp_sheet:
        eid = emp.get("employee_id", "")
        row_data: Dict[str, str] = {}

        for csv_col, source_col in field_map.items():
            # Search across sheets in priority order
            sheet_priority = ["Employee Info"]
            if data_sheet_name and data_sheet_name != "Employee Info":
                sheet_priority.append(data_sheet_name)
            if "NDA & Authorization" not in sheet_priority:
                sheet_priority.append("NDA & Authorization")

            value = _find_field(sheets, eid, source_col, sheet_priority)
            row_data[csv_col] = value

        # Only include if we have employee_name and employee_email
        if row_data.get("employee_name") and row_data.get("employee_email"):
            csv_cols = list(field_map.keys())
            row_data_filtered = {k: row_data.get(k, "") for k in csv_cols}
            rows.append(row_data_filtered)

    if not rows:
        return None

    # Write CSV
    output_path = output_dir / f"{doc_type}.csv"
    csv_cols = list(field_map.keys())

    with open(output_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=csv_cols)
        writer.writeheader()
        writer.writerows(rows)

    print(f"  ✓ {doc_type}: {output_path} ({len(rows)} employee(s))")
    return output_path


# ---------------------------------------------------------------------------
# API helper for envelope creation
# ---------------------------------------------------------------------------

def _api_post(base: str, path: str, headers: Dict[str, str],
              data: Dict[str, Any]) -> Dict[str, Any]:
    """POST JSON to DocuSign API."""
    if path == "/envelopes" and isinstance(data, dict):
        cf = data.setdefault("customFields", {})
        tcf = cf.setdefault("textCustomFields", [])
        if not any(f.get("name") == "api_send" for f in tcf):
            tcf.append({"name": "api_send", "value": "Y"})
    url = f"{base}{path}"
    body = json.dumps(data).encode("utf-8")
    req = urllib.request.Request(url, data=body, headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req) as resp:
            return json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        err_body = e.read().decode()[:500]
        raise RuntimeError(f"POST {path} failed: {e.code} {e.reason} - {err_body}")


# ---------------------------------------------------------------------------
# Tracking database
# ---------------------------------------------------------------------------

def _init_db() -> sqlite3.Connection:
    """Initialize tracking database connection."""
    TRACKING_DB.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(TRACKING_DB))
    conn.execute("PRAGMA journal_mode=WAL")
    conn.executescript("""
        CREATE TABLE IF NOT EXISTS envelopes (
            envelope_id      TEXT PRIMARY KEY,
            account_id       TEXT NOT NULL DEFAULT '',
            employee_name    TEXT NOT NULL,
            employee_email   TEXT NOT NULL,
            template_id      TEXT NOT NULL,
            template_name    TEXT DEFAULT '',
            status           TEXT DEFAULT 'created',
            created_at       TEXT DEFAULT (datetime('now')),
            sent_at          TEXT,
            completed_at     TEXT,
            pdf_path         TEXT,
            form_data_json   TEXT,
            bulk_list_id     TEXT,
            error_message    TEXT
        );
    """)
    # Add account_id column if missing (idempotent migration)
    cols = {row[1] for row in conn.execute("PRAGMA table_info(envelopes)").fetchall()}
    if "account_id" not in cols:
        conn.execute("ALTER TABLE envelopes ADD COLUMN account_id TEXT NOT NULL DEFAULT ''")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_envelopes_status ON envelopes(status)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_envelopes_email  ON envelopes(employee_email)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_envelopes_account ON envelopes(account_id)")
    conn.commit()
    return conn


def _record_envelope(
    conn: sqlite3.Connection,
    envelope_id: str,
    employee_name: str,
    employee_email: str,
    template_id: str,
    template_name: str = "",
    status: str = "created",
    account_id: str = "",
) -> None:
    """Record an envelope in the tracking database."""
    conn.execute(
        """
        INSERT INTO envelopes
            (envelope_id, account_id, employee_name, employee_email,
             template_id, template_name, status)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(envelope_id) DO UPDATE SET
            account_id     = excluded.account_id,
            status         = excluded.status,
            sent_at        = CASE
                               WHEN excluded.status IN ('sent','created')
                               THEN datetime('now')
                               ELSE envelopes.sent_at
                             END
        """,
        (envelope_id, account_id, employee_name, employee_email,
         template_id, template_name, status),
    )
    conn.commit()


def get_api_client(account_id: str) -> Dict[str, Any]:
    """Get authenticated DocuSign client for a specific account."""
    old_id = os.environ.get("DOCUSIGN_ACCOUNT_ID", "")
    try:
        if account_id:
            os.environ["DOCUSIGN_ACCOUNT_ID"] = account_id
        from docusign_auth import get_access_token, get_api_headers, _base_url
        token = get_access_token()
        headers = get_api_headers(token)
        base = _base_url()
        return {"base": base, "headers": headers, "account_id": account_id}
    finally:
        if old_id:
            os.environ["DOCUSIGN_ACCOUNT_ID"] = old_id
        elif account_id:
            os.environ.pop("DOCUSIGN_ACCOUNT_ID", None)


def send_onboarding_envelopes(
    template_id: str,
    csv_path: Path,
    role_name: str = "Employee",
    template_name: str = "",
    account_id: str = "EXAMPLE_ACCOUNT_ID",
    status: str = "sent",
    dry_run: bool = False,
) -> Dict[str, Any]:
    """Send envelopes for one document type.

    Creates envelopes via DocuSign API and records them in the tracking DB.

    This calls the same API endpoints as docusign_bulk_send._create_single_envelope,
    but directly to avoid import complexity.
    """
    client = get_api_client(account_id)
    base = client["base"]
    headers = client["headers"]

    # Open tracking DB
    db_conn = _init_db()

    # Read CSV
    rows = []
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            rows.append(row)

    if not rows:
        db_conn.close()
        return {"template": template_name, "envelopes": [], "errors": 0}

    results: List[Dict[str, Any]] = []
    errors = 0

    for idx, row in enumerate(rows):
        name = row.get("employee_name", row.get("name", "")).strip()
        email = row.get("employee_email", row.get("email", "")).strip()

        if not email:
            print(f"    [{idx + 1}/{len(rows)}] {name} — SKIP (no email)")
            continue

        # Build tabs (include all columns except template_name)
        # employee_name and employee_email are tabs too (defined in template form fields)
        tabs: Dict[str, list] = {}
        text_tabs = []
        for col, val in row.items():
            col_clean = col.strip().lower()
            if col_clean in ("template_name", ""):
                continue
            val = val.strip()
            if val:
                text_tabs.append({"tabLabel": col.strip(), "value": val})
        if text_tabs:
            tabs = {"textTabs": text_tabs}

        if dry_run:
            print(f"    [{idx + 1}/{len(rows)}] {name} <{email}> — [DRY RUN]")
            results.append({"name": name, "email": email, "status": "dry_run"})
            continue

        # Create envelope
        payload: Dict[str, Any] = {
            "templateId": template_id,
            "templateRoles": [
                {
                    "roleName": role_name,
                    "name": name,
                    "email": email,
                    "tabs": tabs,
                }
            ],
            "emailSubject": f"请签署: {template_name or 'Onboarding Document'}",
            "status": status,
        }

        try:
            result = _api_post(base, "/envelopes", headers, payload)
            env_id = result.get("envelopeId", "?")
            print(f"    [{idx + 1}/{len(rows)}] {name} <{email}> → {env_id}")
            # Record in tracking DB
            _record_envelope(
                conn=db_conn,
                envelope_id=env_id,
                employee_name=name,
                employee_email=email,
                template_id=template_id,
                template_name=template_name,
                status=status,
                account_id=account_id,
            )
            results.append({
                "name": name,
                "email": email,
                "envelope_id": env_id,
                "status": status,
            })
        except RuntimeError as e:
            print(f"    [{idx + 1}/{len(rows)}] {name} — ERROR: {e}")
            errors += 1
            results.append({
                "name": name,
                "email": email,
                "envelope_id": None,
                "status": "error",
                "error": str(e),
            })

    db_conn.close()

    return {
        "template": template_name,
        "template_id": template_id,
        "total": len(rows),
        "sent": sum(1 for r in results if r.get("envelope_id")),
        "errors": errors,
        "envelopes": results,
    }


# ---------------------------------------------------------------------------
# Main orchestrator
# ---------------------------------------------------------------------------

def main() -> None:
    parser = argparse.ArgumentParser(description="Onboarding envelope sender")
    parser.add_argument("--xlsx", "-x", type=Path, required=True,
                        help="Onboarding data XLSX path")
    parser.add_argument("--account", "-a", default=os.environ.get("DOCUSIGN_ACCOUNT_ID", "EXAMPLE_ACCOUNT_ID"),
                        help="DocuSign account ID")
    parser.add_argument("--doc-types", "-t", type=str, nargs="+",
                        choices=list(FIELD_MAP.keys()),
                        default=list(FIELD_MAP.keys()),
                        help="Document types to send (default: all)")
    parser.add_argument("--role", default="Employee",
                        help="Signer role name in the template")
    parser.add_argument("--template-map", type=str, default=None,
                        help="JSON string: {'doc_type': 'template_id', ...}")
    parser.add_argument("--dry-run", action="store_true",
                        help="Validate without sending")
    parser.add_argument("--status", default="sent",
                        choices=["created", "sent"],
                        help="Envelope status (default: sent)")
    args = parser.parse_args()

    if not args.xlsx.exists():
        print(f"ERROR: XLSX not found: {args.xlsx}")
        sys.exit(1)

    # Load template map
    template_map: Dict[str, str] = {}
    role_map: Dict[str, str] = {}
    if args.template_map:
        try:
            raw_map = json.loads(args.template_map)
            # CLI --template-map expects simple dict of doc_type → template_id
            for k, v in raw_map.items():
                template_map[k] = v
                role_map[k] = args.role  # use global --role
        except json.JSONDecodeError as e:
            print(f"ERROR: Invalid --template-map JSON: {e}")
            sys.exit(1)
    else:
        # Auto-select based on account — DEFAULT_TEMPLATES are (template_id, role_name) tuples
        accounts_to_templates = {
            "EXAMPLE_ACCOUNT_ID": DEFAULT_TEMPLATES_EXAMPLE,
            "EXAMPLE_ACCOUNT_ID": DEFAULT_TEMPLATES_EXAMPLE,
        }
        raw_map = accounts_to_templates.get(args.account, DEFAULT_TEMPLATES_EXAMPLE)
        for doc_type, (tid, rname) in raw_map.items():
            if tid:
                template_map[doc_type] = tid
                role_map[doc_type] = rname
        print(f"Using default template map for account {args.account}")

    print(f"\n{'=' * 60}")
    print(f"Onboarding Sender — Account: {args.account}")
    print(f"XLSX: {args.xlsx}")
    print(f"Document types: {', '.join(args.doc_types)}")
    if args.dry_run:
        print(f"Mode: DRY RUN (no envelopes will be sent)")
    print(f"{'=' * 60}\n")

    # Load XLSX
    print("Loading XLSX data...")
    sheets = load_xlsx_sheets(args.xlsx)
    emp_count = len(sheets.get("Employee Info", []))
    print(f"  Found {emp_count} employee(s) in {len(sheets)} sheet(s)\n")

    if emp_count == 0:
        print("ERROR: No employees found in XLSX")
        sys.exit(1)

    # Create temp dir for generated CSVs
    work_dir = Path(tempfile.mkdtemp(prefix="onboarding_send_"))
    print(f"Work directory: {work_dir}\n")

    all_results: Dict[str, Dict[str, Any]] = {}
    total_sent = 0
    total_errors = 0

    for doc_type in args.doc_types:
        template_id = template_map.get(doc_type)
        if not template_id:
            print(f"  ⚠ No template mapped for '{doc_type}', skipping")
            continue

        label = DOCUMENT_TYPE_LABELS.get(doc_type, doc_type)
        print(f"\n--- {label} ---")

        # Generate CSV
        csv_path = generate_template_csv(sheets, doc_type, template_id, work_dir)
        if csv_path is None:
            print(f"  ⚠ No data for '{doc_type}', skipping")
            continue

        # Send envelopes
        per_template_role = role_map.get(doc_type, args.role)
        result = send_onboarding_envelopes(
            template_id=template_id,
            csv_path=csv_path,
            role_name=per_template_role,
            template_name=label,
            account_id=args.account,
            status=args.status,
            dry_run=args.dry_run,
        )
        all_results[doc_type] = result
        total_sent += result.get("sent", 0)
        total_errors += result.get("errors", 0)

    # Summary
    print(f"\n{'=' * 60}")
    print(f"SUMMARY")
    print(f"{'=' * 60}")
    for doc_type, result in all_results.items():
        label = DOCUMENT_TYPE_LABELS.get(doc_type, doc_type)
        if result.get("dry_run"):
            print(f"  {label}: {result.get('total', 0)} prepared (dry run)")
        else:
            print(f"  {label}: {result.get('sent', 0)}/{result.get('total', 0)} sent, "
                  f"{result.get('errors', 0)} errors")
    print(f"  Total: {total_sent} envelope(s) sent, {total_errors} error(s)")

    # Cleanup
    import shutil
    shutil.rmtree(work_dir, ignore_errors=True)
    print(f"\n✅ Done. Temporary files cleaned up.")


if __name__ == "__main__":
    main()
