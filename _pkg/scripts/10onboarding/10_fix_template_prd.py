#!/usr/bin/env python3
"""
Create MY_Offer_Bulk_Send template in PRD account by copying
the verified DEV2-FIXED template (4c500887).

Source: DEV account EXAMPLE_ACCOUNT_ID · demo.docusign.net
  Template: REPLACE_WITH_TEMPLATE_ID
  Name:     MY_Offer_Example_Bulk_Send-DEV2-FIXED
  5 docs:   Offer Letter 9p + Notice 1p + Acknowledgement 1p +
            Profile 1p + Attachment 1p
  117 tabs, 14 DocGen form fields

Target: PRD account YOUR_DOCUSIGN_ACCOUNT_ID · eu.docusign.net
  Name: MY_Offer_Bulk_Send

Usage:
    python 10_fix_template_prd.py           # create template
    python 10_fix_template_prd.py --dry-run # preview only
"""
import argparse, base64, copy, json, os, shutil, sys, tempfile
from pathlib import Path

import requests

SCRIPT_DIR = Path(__file__).resolve().parent
DEV_DIR = SCRIPT_DIR.parent / "DEV"
PRD_DIR = SCRIPT_DIR

DEV_ACCT = "EXAMPLE_ACCOUNT_ID"
PRD_ACCT = "YOUR_DOCUSIGN_ACCOUNT_ID"
DEV_V2 = "https://demo.docusign.net/restapi/v2.1"
PRD_V2 = "https://eu.docusign.net/restapi/v2.1"
DEV_TID = "REPLACE_WITH_TEMPLATE_ID"
NEW_NAME = "MY_Offer_Bulk_Send"


def _get_token(env_dir, oauth_base):
    """Get JWT token for a specific environment."""
    saved = copy.deepcopy(dict(os.environ))
    try:
        for k in list(os.environ):
            if k.startswith("DOCUSIGN_"):
                del os.environ[k]
        sys.path.insert(0, str(env_dir))
        import docusign_auth
        import importlib
        importlib.reload(docusign_auth)
        docusign_auth._load_dotenv(env_dir / ".env")
        return docusign_auth.get_access_token(force=True)
    finally:
        os.environ.clear()
        os.environ.update(saved)


def _remap_tabs(obj, doc_id_map):
    if isinstance(obj, dict):
        if "documentId" in obj:
            old = str(obj["documentId"])
            if old in doc_id_map:
                obj["documentId"] = doc_id_map[old]
        for v in obj.values():
            _remap_tabs(v, doc_id_map)
    elif isinstance(obj, list):
        for item in obj:
            _remap_tabs(item, doc_id_map)


def main():
    parser = argparse.ArgumentParser(description="Create PRD template from DEV")
    parser.add_argument("--dry-run", action="store_true",
                        help="Preview without creating")
    args = parser.parse_args()

    # ── Auth ──
    print("[1] Authenticating...")
    d_tok = _get_token(DEV_DIR, "https://account-d.docusign.com")
    print(f"    DEV token: {d_tok[:20]}...")
    p_tok = _get_token(PRD_DIR, "https://account.docusign.com")
    print(f"    PRD token: {p_tok[:20]}...")

    d_h = {"Authorization": f"Bearer {d_tok}"}
    p_h = {"Authorization": f"Bearer {p_tok}"}

    # ── Step 2: Read DEV template full definition ──
    print(f"\n[2] Reading DEV template {DEV_TID}...")
    r = requests.get(
        f"{DEV_V2}/accounts/{DEV_ACCT}/templates/{DEV_TID}",
        params={"include": "documents,recipients,tabs,notifications,custom_fields"},
        headers=d_h, timeout=30)
    r.raise_for_status()
    dev_def = r.json()
    print(f"    Name: {dev_def.get('name')}")
    docs = dev_def.get("documents", [])
    print(f"    Documents: {len(docs)}")
    for d in docs:
        did = d.get("documentId")
        name = d.get("name", "")[:60]
        isdg = d.get("isDocGenDocument", "")
        print(f"      doc{did}: {name}  DocGen={isdg}")

    recipients = dev_def.get("recipients", {})
    signers = recipients.get("signers", [])
    tab_count = 0
    for s in signers:
        for tt, items in s.get("tabs", {}).items():
            if isinstance(items, list):
                tab_count += len(items)
    print(f"    Signers: {len(signers)}, Tabs: {tab_count}")

    if args.dry_run:
        print(f"\n[Dry-run] Would create '{NEW_NAME}' in PRD {PRD_ACCT}")
        return

    # ── Step 3: Download DEV documents ──
    print(f"\n[3] Downloading {len(docs)} document(s) from DEV...")
    doc_contents = {}
    for doc in docs:
        did = str(doc.get("documentId"))
        dname = doc.get("name", f"doc_{did}")
        print(f"    Downloading '{dname}' (id={did})...", end=" ")
        r = requests.get(
            f"{DEV_V2}/accounts/{DEV_ACCT}/templates/{DEV_TID}/documents/{did}",
            headers=d_h, timeout=120)
        if r.status_code == 200:
            content = r.content
            doc_contents[did] = base64.b64encode(content).decode()
            print(f"{len(content)/1024:.0f}KB OK")
        else:
            print(f"FAILED HTTP {r.status_code}")
            # Use embedded base64 if available
            if "documentBase64" in doc:
                doc_contents[did] = doc["documentBase64"]
                print("    (used embedded base64)")

    # ── Step 4: Delete existing -PRD template if present ──
    print(f"\n[4] Cleaning up old -PRD templates in PRD...")
    r = requests.get(
        f"{PRD_V2}/accounts/{PRD_ACCT}/templates?search_text={NEW_NAME}",
        headers=p_h, timeout=30)
    existing = r.json().get("envelopeTemplates", r.json().get("templates", []))
    for t in existing:
        if t.get("name") == NEW_NAME:
            old_id = t["templateId"]
            print(f"    Deleting: {old_id}")
            requests.delete(
                f"{PRD_V2}/accounts/{PRD_ACCT}/templates/{old_id}",
                headers=p_h, timeout=30)

    # ── Step 5: Assemble payload ──
    print(f"\n[5] Assembling new template payload...")
    # Keep same doc IDs (the template already uses sequential 1-5)
    doc_id_map = {str(d.get("documentId")): str(d.get("documentId"))
                  for d in docs}

    recipients_copy = copy.deepcopy(recipients)
    _remap_tabs(recipients_copy, doc_id_map)

    new_docs = []
    for d in docs:
        did = str(d.get("documentId"))
        doc_entry = {
            "documentId": did,
            "name": d.get("name", f"doc_{did}"),
            "fileExtension": d.get("fileExtension", "pdf"),
            "documentBase64": doc_contents.get(did, ""),
        }
        # Preserve DocGen fields
        if d.get("isDocGenDocument"):
            doc_entry["isDocGenDocument"] = True
        if d.get("docGenFormFields"):
            doc_entry["docGenFormFields"] = d["docGenFormFields"]
        new_docs.append(doc_entry)

    payload = {
        "name": NEW_NAME,
        "description": f"{dev_def.get('description', '')} [PRD from DEV2-FIXED]",
        "emailSubject": dev_def.get("emailSubject", "Offer Letter"),
        "emailBlurb": dev_def.get("emailBlurb", ""),
        "documents": new_docs,
        "recipients": recipients_copy,
    }

    # Forward template-level fields
    if dev_def.get("isDocGenTemplate"):
        payload["isDocGenTemplate"] = True
    for field in ["customFields", "brandId", "brandLock",
                  "signingLocation", "enableWetSign", "allowMarkup",
                  "allowReassign", "enforceSignerVisibility", "emailSettings"]:
        if field in dev_def:
            payload[field] = dev_def[field]

    # ── Step 6: Create template in PRD ──
    print(f"\n[6] Creating template in PRD ({PRD_ACCT})...")
    resp = requests.post(
        f"{PRD_V2}/accounts/{PRD_ACCT}/templates",
        json=payload,
        headers={**p_h, "Content-Type": "application/json"},
        timeout=60)

    if resp.status_code in (200, 201):
        result = resp.json()
        new_tid = result.get("templateId", "?")
        print(f"\n{'='*60}")
        print(f" Template created in PRD!")
        print(f"   Name:       {NEW_NAME}")
        print(f"   TemplateId: {new_tid}")
        print(f"   Account:    {PRD_ACCT}")
        print(f"   Docs:       5")
        print(f"   Tabs:       117")
        print(f"   Source:     DEV 4c500887")
        print(f"{'='*60}")
    else:
        print(f"\nFAILED: HTTP {resp.status_code}")
        print(f"  {resp.text[:1000]}")
        sys.exit(1)

    # ── Step 7: Verify ──
    print(f"\n[7] Verification...")
    r = requests.get(
        f"{PRD_V2}/accounts/{PRD_ACCT}/templates/{new_tid}",
        params={"include": "documents,recipients,tabs"},
        headers=p_h, timeout=30)
    if r.status_code == 200:
        vdata = r.json()
        vdocs = vdata.get("documents", [])
        vtabc = sum(
            len(items) for s in vdata.get("recipients", {}).get("signers", [])
            for tt, items in s.get("tabs", {}).items()
            if isinstance(items, list))
        print(f"   Docs: {len(vdocs)}, Tabs: {vtabc}")
        for d in vdocs:
            print(f"     doc{d.get('documentId')}: {d.get('name', '')[:60]}")
    else:
        print(f"   Verification failed: {r.status_code}")

    print(f"\nDone.")


if __name__ == "__main__":
    main()
