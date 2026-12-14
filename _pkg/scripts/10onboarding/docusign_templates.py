#!/usr/bin/env python3
"""
DocuSign Template Manager.

Creates and manages DocuSign templates for the onboarding flow.
Supports uploading PDF documents, adding form fields (tabs),
and listing existing templates.

Usage:
    python docusign_templates.py list --account EXAMPLE_ACCOUNT_ID
    python docusign_templates.py create --name "Onboarding" --pdfs ./docs/*.pdf --account EXAMPLE_ACCOUNT_ID
    python docusign_templates.py inspect --template-id <GUID> --account EXAMPLE_ACCOUNT_ID
"""

from __future__ import annotations

import argparse
import base64
import json
import mimetypes
import os
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# Add parent dir to path for docusign_auth import
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from docusign_auth import get_access_token, get_api_headers, _base_url

import urllib.request
import urllib.error
import urllib.parse


# ---------------------------------------------------------------------------
# API helpers
# ---------------------------------------------------------------------------

def _api_get(base: str, path: str, headers: Dict[str, str]) -> Dict[str, Any]:
    """GET request to DocuSign API."""
    url = f"{base}{path}"
    req = urllib.request.Request(url, headers=headers)
    try:
        with urllib.request.urlopen(req) as resp:
            return json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        body = e.read().decode()[:1000]
        raise RuntimeError(f"GET {path} failed: {e.code} {e.reason} - {body}")


def _api_post(base: str, path: str, headers: Dict[str, str],
              data: Dict[str, Any]) -> Dict[str, Any]:
    """POST JSON to DocuSign API."""
    url = f"{base}{path}"
    body = json.dumps(data).encode("utf-8")
    req = urllib.request.Request(url, data=body, headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req) as resp:
            return json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        err_body = e.read().decode()[:1000]
        raise RuntimeError(f"POST {path} failed: {e.code} {e.reason} - {err_body}")


def _api_put(base: str, path: str, headers: Dict[str, str],
             data: Any) -> Dict[str, Any]:
    """PUT request (for document upload with multipart)."""
    url = f"{base}{path}"
    if isinstance(data, bytes):
        req = urllib.request.Request(url, data=data, headers=headers, method="PUT")
    else:
        body = json.dumps(data).encode("utf-8")
        req = urllib.request.Request(url, data=body, headers=headers, method="PUT")
    try:
        with urllib.request.urlopen(req) as resp:
            return json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        err_body = e.read().decode()[:1000]
        raise RuntimeError(f"PUT {path} failed: {e.code} {e.reason} - {err_body}")


def get_client(account_id: str, env_path: Optional[Path] = None) -> Dict[str, Any]:
    """Get authenticated DocuSign client for a specific account.

    Overrides DOCUSIGN_ACCOUNT_ID env var temporarily.
    """
    old_id = os.environ.get("DOCUSIGN_ACCOUNT_ID", "")
    try:
        if account_id:
            os.environ["DOCUSIGN_ACCOUNT_ID"] = account_id
        token = get_access_token(env_path=env_path)
        headers = get_api_headers(token)
        base = _base_url(env_path=env_path)
        return {"base": base, "headers": headers, "account_id": account_id, "token": token}
    finally:
        if old_id:
            os.environ["DOCUSIGN_ACCOUNT_ID"] = old_id
        elif account_id:
            os.environ.pop("DOCUSIGN_ACCOUNT_ID", None)


# ---------------------------------------------------------------------------
# Template listing and inspection
# ---------------------------------------------------------------------------

def list_templates(account_id: str, env_path: Optional[Path] = None) -> List[Dict[str, Any]]:
    """List all templates for an account."""
    client = get_client(account_id, env_path)
    data = _api_get(client["base"], "/templates?count=100",
                     client["headers"])
    return data.get("envelopeTemplates", [])


def inspect_template(template_id: str, account_id: str,
                     env_path: Optional[Path] = None) -> Dict[str, Any]:
    """Get full template details including documents, recipients, tabs."""
    client = get_client(account_id, env_path)
    detail = _api_get(client["base"], f"/templates/{template_id}",
                       client["headers"])
    return detail


# ---------------------------------------------------------------------------
# Template creation
# ---------------------------------------------------------------------------

# Field definitions per document type
# Each field: (tab_label, tab_type, page_number, x_position, y_position, width, height, required)
# tab_type: text, date, email, phone, number, checkbox, list

DOCUMENT_FIELD_MAP: Dict[str, List[Dict[str, Any]]] = {
    "offer_letter": [
        {"label": "employee_name", "type": "text", "page": 1, "x": 120, "y": 80, "w": 100, "h": 14, "required": True},
        {"label": "position", "type": "text", "page": 1, "x": 100, "y": 140, "w": 120, "h": 14, "required": True},
        {"label": "contract_start_date", "type": "date", "page": 1, "x": 100, "y": 175, "w": 80, "h": 14, "required": True},
        {"label": "base_salary", "type": "number", "page": 1, "x": 100, "y": 210, "w": 80, "h": 14, "required": True},
        {"label": "contract_end_date", "type": "date", "page": 1, "x": 100, "y": 245, "w": 80, "h": 14, "required": False},
        {"label": "department", "type": "text", "page": 1, "x": 100, "y": 280, "w": 100, "h": 14, "required": False},
    ],
    "nda": [
        {"label": "employee_name", "type": "text", "page": 1, "x": 120, "y": 90, "w": 100, "h": 14, "required": True},
        {"label": "nda_company_name", "type": "text", "page": 1, "x": 120, "y": 120, "w": 120, "h": 14, "required": True},
        {"label": "nda_date", "type": "date", "page": 1, "x": 100, "y": 160, "w": 80, "h": 14, "required": True},
    ],
    "privacy_authorization": [
        {"label": "employee_name", "type": "text", "page": 1, "x": 80, "y": 80, "w": 100, "h": 14, "required": True},
        {"label": "id_card_number", "type": "text", "page": 1, "x": 80, "y": 110, "w": 120, "h": 14, "required": True},
        {"label": "privacy_consent_date", "type": "date", "page": 1, "x": 150, "y": 680, "w": 80, "h": 14, "required": True},
    ],
    "info_collection_form": [
        {"label": "employee_name", "type": "text", "page": 1, "x": 80, "y": 100, "w": 100, "h": 14, "required": True},
        {"label": "phone", "type": "phone", "page": 1, "x": 80, "y": 130, "w": 100, "h": 14, "required": True},
        {"label": "gender", "type": "text", "page": 1, "x": 80, "y": 160, "w": 60, "h": 14, "required": True},
        {"label": "date_of_birth", "type": "date", "page": 1, "x": 80, "y": 190, "w": 80, "h": 14, "required": True},
        {"label": "id_card_number", "type": "text", "page": 1, "x": 80, "y": 220, "w": 120, "h": 14, "required": True},
        {"label": "address", "type": "text", "page": 1, "x": 80, "y": 250, "w": 140, "h": 14, "required": True},
        {"label": "emergency_contact", "type": "text", "page": 1, "x": 80, "y": 280, "w": 100, "h": 14, "required": True},
        {"label": "emergency_phone", "type": "phone", "page": 1, "x": 80, "y": 310, "w": 100, "h": 14, "required": True},
        {"label": "highest_education", "type": "text", "page": 1, "x": 80, "y": 340, "w": 100, "h": 14, "required": False},
        {"label": "position", "type": "text", "page": 1, "x": 80, "y": 370, "w": 100, "h": 14, "required": True},
        {"label": "work_location", "type": "text", "page": 1, "x": 80, "y": 400, "w": 120, "h": 14, "required": True},
    ],
    "bank_info": [
        {"label": "employee_name", "type": "text", "page": 1, "x": 80, "y": 120, "w": 100, "h": 14, "required": True},
        {"label": "bank_name", "type": "text", "page": 1, "x": 80, "y": 150, "w": 130, "h": 14, "required": True},
        {"label": "bank_account", "type": "text", "page": 1, "x": 80, "y": 180, "w": 140, "h": 14, "required": True},
        {"label": "bank_account_name", "type": "text", "page": 1, "x": 80, "y": 210, "w": 100, "h": 14, "required": True},
        {"label": "bank_branch", "type": "text", "page": 1, "x": 80, "y": 240, "w": 130, "h": 14, "required": False},
    ],
    "id_documents": [
        {"label": "employee_name", "type": "text", "page": 1, "x": 80, "y": 100, "w": 100, "h": 14, "required": True},
        {"label": "id_card_type", "type": "text", "page": 1, "x": 80, "y": 130, "w": 100, "h": 14, "required": True},
        {"label": "id_card_number", "type": "text", "page": 1, "x": 80, "y": 160, "w": 130, "h": 14, "required": True},
        {"label": "passport_number", "type": "text", "page": 1, "x": 80, "y": 200, "w": 130, "h": 14, "required": False},
        {"label": "work_permit_number", "type": "text", "page": 1, "x": 80, "y": 230, "w": 130, "h": 14, "required": False},
    ],
}


def _tab_type_to_docusign(tab_type: str) -> str:
    """Map generic tab type to DocuSign tab type name."""
    mapping = {
        "text": "textTabs",
        "date": "dateTabs",
        "email": "emailTabs",
        "phone": "phoneTabs",
        "number": "numberTabs",
        "checkbox": "checkboxTabs",
        "list": "listTabs",
    }
    return mapping.get(tab_type, "textTabs")


def _build_tab_object(field: Dict[str, Any], document_id: str,
                       role_name: str) -> Dict[str, Any]:
    """Build a DocuSign tab definition from field metadata."""
    tab = {
        "tabLabel": field["label"],
        "documentId": document_id,
        "recipientId": "1",  # Assuming first signer
        "pageNumber": str(field["page"]),
        "xPosition": str(field["x"]),
        "yPosition": str(field["y"]),
        "width": str(field["w"]),
        "height": str(field["h"]),
        "required": "true" if field.get("required", False) else "false",
        "locked": "false",
        "tabOrder": "0",
    }

    tab_type = field["type"]
    if tab_type == "date":
        tab["validationPattern"] = "^\\\\d{4}-\\\\d{2}-\\\\d{2}$"
        tab["validationMessage"] = "Date must be in YYYY-MM-DD format"
    elif tab_type == "number":
        tab["validationPattern"] = "^\\\\d+(\\\\.\\\\d+)?$"
        tab["validationMessage"] = "Must be a valid number"
    elif tab_type == "phone":
        tab["validationPattern"] = "^\\\\+?\\\\d{6,15}$"
        tab["validationMessage"] = "Must be a valid phone number"
    elif tab_type == "email":
        tab["validationPattern"] = "^\\\\S+@\\\\S+\\\\.\\\\S+$"
        tab["validationMessage"] = "Must be a valid email address"

    return tab


def create_template_from_pdfs(
    account_id: str,
    template_name: str,
    pdf_paths: List[Path],
    role_name: str = "Employee",
    doc_type: Optional[str] = None,
    env_path: Optional[Path] = None,
) -> str:
    """Create a DocuSign template from PDF files with form fields.

    Args:
        account_id: DocuSign account ID.
        template_name: Name for the template.
        pdf_paths: List of PDF file paths to include as documents.
        role_name: Signer role name.
        doc_type: Document type key (for field mapping). If None, no fields added.
        env_path: Optional .env path override.

    Returns:
        The created template ID.
    """
    client = get_client(account_id, env_path)

    # --- Step 1: Create template (without documents) ---
    create_payload: Dict[str, Any] = {
        "name": template_name,
        "emailSubject": f"请签署: {template_name}",
        "emailBlurb": f"您好，请完成{template_name}的签署。",
        "recipients": {
            "signers": [
                {
                    "roleName": role_name,
                    "recipientId": "1",
                    "routingOrder": "1",
                }
            ]
        },
        "status": "created",
    }
    result = _api_post(client["base"], "/templates", client["headers"], create_payload)
    template_id: str = result.get("templateId", "")

    if not template_id:
        raise RuntimeError(f"Failed to create template: {result}")
    print(f"  ✓ Template created: {template_id} ({template_name})")

    # --- Step 2: Upload documents to template ---
    for idx, pdf_path in enumerate(pdf_paths):
        doc_name = pdf_path.stem
        # Truncate doc name for API
        if len(doc_name) > 100:
            doc_name = doc_name[:100]

        with open(pdf_path, "rb") as f:
            pdf_bytes = f.read()
        pdf_b64 = base64.b64encode(pdf_bytes).decode("utf-8")

        doc_payload = {
            "documents": [
                {
                    "documentId": str(idx + 1),
                    "name": doc_name,
                    "fileExtension": "pdf",
                    "documentBase64": pdf_b64,
                }
            ]
        }
        doc_result = _api_put(
            client["base"],
            f"/templates/{template_id}/documents/{idx + 1}",
            client["headers"],
            doc_payload,
        )
        print(f"  ✓ Document uploaded: {doc_name} (docId: {idx + 1})")

    # --- Step 3: Add form fields (tabs) if doc_type specified ---
    if doc_type and doc_type in DOCUMENT_FIELD_MAP:
        fields = DOCUMENT_FIELD_MAP[doc_type]
        # Build tabs per type
        tabs_payload: Dict[str, Any] = {}
        for field in fields:
            ds_tab_type = _tab_type_to_docusign(field["type"])
            tab_obj = _build_tab_object(field, str(field.get("docId", 1)), role_name)
            if ds_tab_type not in tabs_payload:
                tabs_payload[ds_tab_type] = []
            tabs_payload[ds_tab_type].append(tab_obj)

        try:
            # First get the recipient ID for the role
            recip_resp = _api_get(
                client["base"],
                f"/templates/{template_id}/recipients",
                client["headers"],
            )
            signers = recip_resp.get("signers", [])
            rid = signers[0]["recipientId"] if signers else "1"

            # POST /templates/{id}/recipients/{rid}/tabs (PUT silently discards tabs)
            tabs_result = _api_post(
                client["base"],
                f"/templates/{template_id}/recipients/{rid}/tabs",
                client["headers"],
                tabs_payload,
            )
            print(f"  ✓ Added {len(fields)} form fields (tabs) to recipient {rid}")
        except RuntimeError as e:
            print(f"  ⚠ Could not add form fields: {e}")

    return template_id


def main() -> None:
    parser = argparse.ArgumentParser(description="DocuSign Template Manager")
    parser.add_argument("--account", default=os.environ.get("DOCUSIGN_ACCOUNT_ID", "EXAMPLE_ACCOUNT_ID"),
                        help="DocuSign account ID")
    parser.add_argument("--env", type=Path, default=None,
                        help="Path to .env file")

    subparsers = parser.add_subparsers(dest="command", required=True)

    # list
    list_p = subparsers.add_parser("list", help="List all templates")
    list_p.add_argument("--search", type=str, default=None, help="Filter by name")

    # inspect
    insp_p = subparsers.add_parser("inspect", help="Inspect a template")
    insp_p.add_argument("--template-id", required=True, help="Template GUID")

    # create
    create_p = subparsers.add_parser("create", help="Create template from PDFs")
    create_p.add_argument("--name", required=True, help="Template name")
    create_p.add_argument("--pdfs", type=Path, nargs="+", required=True,
                          help="PDF files to include")
    create_p.add_argument("--role", default="Employee", help="Signer role name")
    create_p.add_argument("--doc-type", choices=list(DOCUMENT_FIELD_MAP.keys()),
                          default=None, help="Document type for auto field placement")
    create_p.add_argument("--dry-run", action="store_true",
                          help="Validate without creating")

    args = parser.parse_args()

    try:
        if args.command == "list":
            templates = list_templates(args.account, args.env)
            print(f"Templates for account {args.account}:")
            print(f"{'ID':<40} {'Name':<50} {'Docs':<5} {'Status':<10}")
            print("-" * 105)
            for t in templates:
                tid = t.get("templateId", "?")
                name = t.get("name", "?")
                docs = t.get("documentsCount", 0)
                status = t.get("status", "?")
                if args.search and args.search.lower() not in name.lower():
                    continue
                print(f"{tid:<40} {name:<50} {str(docs):<5} {status:<10}")
            print(f"\nTotal: {len(templates)}")
            if args.search:
                print(f"(filtered by: {args.search})")

        elif args.command == "inspect":
            detail = inspect_template(args.template_id, args.account, args.env)
            print(f"Template: {detail.get('name', '?')} ({args.template_id})")
            docs = detail.get("documents", [])
            print(f"Documents ({len(docs)}):")
            for d in docs:
                print(f"  - docId {d.get('documentId')}: {d.get('name', '?')}")
            recipients = detail.get("recipients", {}).get("signers", [])
            print(f"Signer roles ({len(recipients)}):")
            for r in recipients:
                print(f"  - role: {r.get('roleName', '?')}")
                tab_count = 0
                for t_type in ["textTabs","dateTabs","checkboxTabs","listTabs",
                                "numberTabs","emailTabs","phoneTabs","radioGroupTabs"]:
                    tab_count += len(r.get("tabs", {}).get(t_type, []))
                print(f"      tabs: {tab_count}")

        elif args.command == "create":
            if args.dry_run:
                print(f"[DRY RUN] Would create template '{args.name}'")
                for p in args.pdfs:
                    size = p.stat().st_size if p.exists() else 0
                    print(f"  PDF: {p} ({size} bytes)")
                print(f"  Role: {args.role}")
                print(f"  Doc type: {args.doc_type or 'none'}")
                return

            missing = [p for p in args.pdfs if not p.exists()]
            if missing:
                print(f"ERROR: PDFs not found: {missing}")
                sys.exit(1)

            print(f"Creating template '{args.name}'...")
            template_id = create_template_from_pdfs(
                account_id=args.account,
                template_name=args.name,
                pdf_paths=args.pdfs,
                role_name=args.role,
                doc_type=args.doc_type,
                env_path=args.env,
            )
            print(f"\n✅ Template created: {template_id}")
            print(f"   Name: {args.name}")
            print(f"   Docs: {len(args.pdfs)}")
            print(f"   Fields: {len(DOCUMENT_FIELD_MAP.get(args.doc_type or '', []))}")

        else:
            parser.print_help()

    except RuntimeError as e:
        print(f"ERROR: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
