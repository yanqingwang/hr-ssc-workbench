#!/usr/bin/env python3
"""
Onboarding Status Monitor.

Queries the tracking DB and DocuSign API to show real-time status
of all onboarding envelopes grouped by employee and document type.

Usage:
    python onboarding/onboarding_status.py
    python onboarding/onboarding_status.py --account EXAMPLE_ACCOUNT_ID
    python onboarding/onboarding_status.py --since 2026-06-07
    python onboarding/onboarding_status.py --refresh   # API refresh
    python onboarding/onboarding_status.py --watch 10  # poll every 10s
"""

from __future__ import annotations

import argparse
import os
import sqlite3
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

_SCRIPT_DIR: Path = Path(__file__).resolve().parent
_KEYS_DIR: Path = _SCRIPT_DIR.parent
if str(_KEYS_DIR) not in sys.path:
    sys.path.insert(0, str(_KEYS_DIR))

from docusign_auth import get_access_token, get_api_headers, _base_url

TRACKING_DB: Path = _KEYS_DIR / "tracking.db"

DOC_LABELS: Dict[str, str] = {
    "offer_letter": "录用通知书",
    "nda": "保密协议",
    "privacy_authorization": "个人信息授权书",
    "info_collection_form": "个人信息采集表",
    "bank_info": "银行账户信息采集",
    "id_documents": "证件信息采集",
}


def _get_db() -> sqlite3.Connection:
    db_path: Path = TRACKING_DB
    if not db_path.exists():
        print(f"ERROR: Tracking DB not found at {db_path}", file=sys.stderr)
        sys.exit(1)
    conn: sqlite3.Connection = sqlite3.connect(str(db_path))
    conn.row_factory = sqlite3.Row
    return conn


def _resolve_template_name(template_id: str, template_id_to_name: Dict[str, str]) -> str:
    if template_id in template_id_to_name:
        return template_id_to_name[template_id]
    for key, label in DOC_LABELS.items():
        if template_id.startswith(key):
            return label
    return template_id[:20] + "..."


def _refresh_status(conn: sqlite3.Connection, account_id: str) -> int:
    """Query DocuSign API for each non-completed envelope and update status."""
    rows = conn.execute(
        "SELECT envelope_id, status FROM envelopes WHERE account_id = ? ORDER BY created_at ASC",
        (account_id,),
    ).fetchall()

    from docusign_auth import api_get

    old_id = os.environ.get("DOCUSIGN_ACCOUNT_ID", "")
    try:
        if account_id:
            os.environ["DOCUSIGN_ACCOUNT_ID"] = account_id

        updated = 0
        for row in rows:
            env_id = row["envelope_id"]
            current_status = row["status"]
            if current_status in ("completed", "declined", "voided"):
                continue
            try:
                resp: Dict[str, Any] = api_get(f"/envelopes/{env_id}")
                new_status = resp.get("status", current_status)
                if new_status != current_status:
                    conn.execute(
                        "UPDATE envelopes SET status = ? WHERE envelope_id = ?",
                        (new_status, env_id),
                    )
                    updated += 1
            except Exception as exc:
                print(f"  [warn] Failed to refresh {env_id}: {exc}", file=sys.stderr)

        if updated:
            conn.commit()
        return updated
    finally:
        if old_id:
            os.environ["DOCUSIGN_ACCOUNT_ID"] = old_id
        elif account_id:
            os.environ.pop("DOCUSIGN_ACCOUNT_ID", None)


def _format_duration(seconds: float) -> str:
    if seconds < 60:
        return f"{seconds:.0f}s"
    elif seconds < 3600:
        return f"{seconds/60:.0f}m"
    else:
        return f"{seconds/3600:.1f}h"


def show_status(
    conn: sqlite3.Connection,
    account_id: Optional[str] = None,
    since: Optional[str] = None,
    doc_types: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """Display onboarding envelope status grouped by employee."""
    query = "SELECT * FROM envelopes WHERE 1=1"
    params: List[str] = []

    if account_id:
        query += " AND account_id = ?"
        params.append(account_id)

    if since:
        query += " AND date(created_at) >= date(?)"
        params.append(since)

    query += " ORDER BY created_at ASC"

    rows = conn.execute(query, params).fetchall()

    if not rows:
        print("No envelopes found in tracking DB.")
        return {"total": 0}

    # Build template_id → template_name mapping
    template_names: Dict[str, str] = {}
    for row in rows:
        tid = row["template_id"]
        if tid and tid not in template_names:
            tname = row["template_name"] or ""
            if tname:
                template_names[tid] = tname

    # Group by employee
    employees: Dict[str, Dict[str, Any]] = {}
    combined_template_ids: Dict[str, int] = {}

    for row in rows:
        name = row["employee_name"] or "Unknown"
        email = row["employee_email"] or ""
        template_id = row["template_id"] or ""
        template_name = template_names.get(template_id, template_id[:20])
        status = row["status"] or "unknown"
        env_id = row["envelope_id"]

        if doc_types:
            matched = False
            for dt in doc_types:
                if dt in template_id or dt in template_name:
                    matched = True
                    break
            if not matched:
                continue

        if email not in employees:
            employees[email] = {
                "name": name,
                "email": email,
                "envelopes": [],
                "total": 0,
                "sent": 0,
                "completed": 0,
            }

        emp = employees[email]
        emp["envelopes"].append({
            "envelope_id": env_id,
            "template_name": template_name,
            "template_id": template_id,
            "status": status,
        })
        emp["total"] += 1
        if status in ("sent", "delivered"):
            emp["sent"] += 1
        elif status == "completed":
            emp["completed"] += 1

        combined_template_ids[template_id] = combined_template_ids.get(template_id, 0) + 1

    # Display
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"\n{'=' * 70}")
    print(f"  DocuSign Onboarding Status  —  {now}")
    print(f"{'=' * 70}")

    if account_id:
        print(f"  Account: {account_id}")
    if since:
        print(f"  Since:   {since}")

    status_counts: Dict[str, int] = {}
    for row in rows:
        s = row["status"] or "unknown"
        status_counts[s] = status_counts.get(s, 0) + 1

    print(f"  Total:   {len(rows)} envelope(s)")
    print(f"  Status:  {', '.join(f'{k}={v}' for k, v in sorted(status_counts.items()))}")
    print()

    for email, emp in sorted(employees.items()):
        if emp["completed"] == emp["total"]:
            icon = "✅"
        elif emp["sent"] > 0 or any(e["status"] in ("sent", "delivered") for e in emp["envelopes"]):
            icon = "📨"
        elif emp["total"] > 0:
            icon = "📄"
        else:
            icon = "❓"

        print(f"  {icon}  {emp['name']} <{emp['email']}>")
        print(f"      {emp['completed']}/{emp['total']} completed, "
              f"{emp['sent']}/{emp['total']} sent")
        for env in emp["envelopes"]:
            s = env["status"]
            s_icon = "✅" if s == "completed" else "📨" if s in ("sent", "delivered") else "📄"
            print(f"      {s_icon} [{s:12s}] {env['template_name']}")
        print()

    # Template summary
    if len(combined_template_ids) > 1:
        print(f"  --- Per-Template Summary ---")
        for tid, count in sorted(combined_template_ids.items(), key=lambda x: -x[1]):
            tname = template_names.get(tid, tid[:20])
            print(f"    {tname}: {count} envelope(s)")
        print()

    return {
        "total": len(rows),
        "employees": len(employees),
        "accounts": {account_id} if account_id else set(),
        "status_counts": status_counts,
    }


def main() -> None:
    parser = argparse.ArgumentParser(
        description="DocuSign Onboarding Status Monitor",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("--account", "-a",
                        default=os.environ.get("DOCUSIGN_ACCOUNT_ID", ""),
                        help="DocuSign account ID")
    parser.add_argument("--since", default=None,
                        help="Only show envelopes since this date (YYYY-MM-DD)")
    parser.add_argument("--doc-type", "-t", dest="doc_types",
                        nargs="+", choices=list(DOC_LABELS.keys()),
                        help="Filter by document type(s)")
    parser.add_argument("--refresh", action="store_true",
                        help="Query API to refresh envelope statuses before display")
    parser.add_argument("--watch", type=int, default=0, metavar="SECONDS",
                        help="Poll every N seconds (continuous mode)")

    args = parser.parse_args()

    try:
        while True:
            conn = _get_db()

            if args.refresh and args.account:
                updated = _refresh_status(conn, args.account)
                if updated:
                    print(f"  Refreshed {updated} envelope status(es) from API", file=sys.stderr)

            show_status(
                conn=conn,
                account_id=args.account,
                since=args.since,
                doc_types=args.doc_types,
            )

            conn.close()

            if args.watch <= 0:
                break

            print(f"\n  Waiting {args.watch}s... (Ctrl+C to stop)\n")
            try:
                time.sleep(args.watch)
            except KeyboardInterrupt:
                print("\n  Stopped.")
                break

    except KeyboardInterrupt:
        print("\nStopped.")


if __name__ == "__main__":
    main()
