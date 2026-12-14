#!/usr/bin/env python3
"""
Bulk send offer envelopes using MY_Offer_Bulk_Send template (PRD environment).

Features:
  - CSV / XLSX data input with prefix-based column mapping
  - Pre-send validation: all template tabs must have data or be explicitly optional
  - Phone number (SMS/WhatsApp) delivery with automatic email fallback
  - Post-send verification: compare envelope tabs against expected values
  - PDF pre-fill: replace {{Field_Name}} placeholders in Offer Letter via PyMuPDF
  - Auto-void envelopes with data issues

Usage:
    python 11_offer_bulk_send.py --xlsx Sample-Bulk-Recipient.xlsx --status sent
    python 11_offer_bulk_send.py --xlsx Sample-Bulk-Recipient.xlsx --dry-run
    python 11_offer_bulk_send.py --index 0 --status sent
    python 11_offer_bulk_send.py                     # built-in sample data

Environment: PRD (Production), account YOUR_DOCUSIGN_ACCOUNT_ID · eu.docusign.net
"""

import argparse
import csv
import json
import os
import re
import sys
import urllib.request
import urllib.error
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

_SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(_SCRIPT_DIR))

from docusign_auth import get_access_token, get_api_headers, _load_dotenv

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

TEMPLATE_ID = "REPLACE_WITH_TEMPLATE_ID"
TEMPLATE_NAME = "MY_Offer_Bulk_Send"
DEFAULT_EMAIL = "user@example.com"


def _account_id() -> str:
    return os.environ.get("DOCUSIGN_ACCOUNT_ID", "YOUR_DOCUSIGN_ACCOUNT_ID")


def _api_base() -> str:
    return f"https://eu.docusign.net/restapi/v2.1/accounts/{_account_id()}"


DOCGEN_FIELDS = [
    "REQ_ID", "Initiate_Date", "Employee_Full_Name", "Identification_Card_Number",
    "Employee_Home_Address", "Job_Title", "Band_Level_Role", "Effective_Date",
    "Currency", "Monthly_Basic_Salary", "Incentive_Rate", "Probation_Period",
    "Month_s_Notice_Confirmed", "Month_s_Written_Notice",
]

SKIP_FIELDS = {"name", "email", "language", "template_name", "phonenumber",
               "email subject", "email body"}

# ---------------------------------------------------------------------------
# Template introspection
# ---------------------------------------------------------------------------

def fetch_template_tabs() -> Dict[str, Dict[str, str]]:
    """Return {tabLabel: {type, role, required}} for all fillable tabs."""
    token = get_access_token()
    headers = get_api_headers(token)
    url = f"{_api_base()}/templates/{TEMPLATE_ID}/recipients?include_tabs=true"
    req = urllib.request.Request(url, headers=headers)
    resp = urllib.request.urlopen(req)
    data = json.loads(resp.read().decode())

    result = {}
    for r in data.get("signers", []):
        role = r.get("roleName", "")
        for tab_type, items in r.get("tabs", {}).items():
            if not isinstance(items, list):
                continue
            for t in items:
                label = t.get("tabLabel") or t.get("groupName") or ""
                if not label:
                    continue
                if tab_type in ("signHereTabs", "signerAttachmentTabs",
                                "fullNameTabs", "dateSignedTabs"):
                    continue
                result[label] = {
                    "type": tab_type,
                    "role": role,
                    "required": str(t.get("required", "false")).lower(),
                }
    return result


def fetch_template_docgen_fields() -> Dict[str, str]:
    """Return {normalized_name: exact_name} for all DocGen form fields."""
    token = get_access_token()
    headers = get_api_headers(token)
    url = f"{_api_base()}/templates/{TEMPLATE_ID}/doc_gen_form_fields"
    req = urllib.request.Request(url, headers=headers)
    try:
        resp = urllib.request.urlopen(req)
        data = json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        print(f"  [WARN] Could not fetch DocGen fields: {e.code}")
        return {}

    result = {}
    for doc in data.get("documents", []):
        if doc.get("isDocGenDocument") == "true":
            for f in doc.get("docGenFormFields", []):
                exact_name = f.get("name", "")
                if exact_name:
                    normalized = normalize(exact_name)
                    result[normalized] = exact_name
    return result


def normalize(s: str) -> str:
    return re.sub(r"[\s'\-]+", "_", s).lower()


def _to_ddmmyyyy(value: str) -> str:
    """Convert YYYY-MM-DD to DD/MM/YYYY. Returns identity if no match."""
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", value)
    if m:
        return f"{m.group(3)}/{m.group(2)}/{m.group(1)}"
    return value


def _format_nric(value: str) -> str:
    """Normalize Malaysian NRIC to nnnnnn-nn-nnnn format (12 digits).

    Handles both 12-digit and 11-digit (missing leading zero) inputs.
    Passport numbers and other IDs pass through unchanged.
    """
    if not value:
        return value
    clean = re.sub(r"[^0-9a-zA-Z]", "", value)
    if not clean.isdigit():
        return value
    if len(clean) == 11:
        clean = "0" + clean
    if len(clean) != 12:
        return value
    return f"{clean[:6]}-{clean[6:8]}-{clean[8:12]}"


# ---------------------------------------------------------------------------
# Column parsing
# ---------------------------------------------------------------------------

def _detect_prefix(col: str) -> Tuple[str, str]:
    for prefix in ["HR Manager::", "Document Generation::", "Employee::"]:
        if col.startswith(prefix):
            return prefix, col[len(prefix):]
    return "", col


def build_tabs_from_row(
    row: Dict[str, str],
    tab_type_map: Dict[str, str],
) -> Tuple[Dict[str, list], Dict[str, str]]:
    """Parse row into (tabs_dict, metadata)."""
    tabs: Dict[str, list] = {}
    meta: Dict[str, str] = {}
    hr_info: Dict[str, str] = {}
    docgen_info: Dict[str, str] = {}

    for col, val in row.items():
        col = col.strip()
        if not col or col.startswith("_") or not isinstance(val, str) or not val.strip():
            continue
        prefix, raw = _detect_prefix(col)
        val = val.strip()

        if prefix == "HR Manager::":
            lr = raw.lower()
            if lr in SKIP_FIELDS:
                hr_info[lr] = val
            elif lr == "email subject":
                hr_info["email_subject"] = val
            elif lr == "email body":
                hr_info["email_body"] = val
            continue

        if prefix == "Document Generation::":
            docgen_info[re.sub(r"[\s'\-]+", "_", raw)] = val
            continue

        if raw.lower() in SKIP_FIELDS:
            meta[raw.lower()] = val
            continue
        if raw.lower() == "email subject":
            meta["email_subject"] = val
            continue
        if raw.lower() == "email body":
            meta["email_body"] = val
            continue

        tab_type = tab_type_map.get(raw, "")
        if not tab_type:
            continue

        if tab_type == "textTabs":
            tabs.setdefault("textTabs", []).append(
                {"tabLabel": raw, "value": _format_nric(val)})
        elif tab_type == "listTabs":
            tabs.setdefault("listTabs", []).append(
                {"tabLabel": raw, "value": _format_nric(val)})
        elif tab_type == "dateTabs":
            tabs.setdefault("dateTabs", []).append(
                {"tabLabel": raw, "value": _to_ddmmyyyy(val)})
        elif tab_type == "numberTabs":
            tabs.setdefault("numberTabs", []).append({"tabLabel": raw, "value": val})
        elif tab_type == "radioGroupTabs":
            tabs.setdefault("radioGroupTabs", []).append(
                {"groupName": raw, "radios": [{"value": val, "selected": True}]})

    meta["name"] = meta.get("name") or row.get("name", "")
    meta["email"] = meta.get("email") or row.get("email", "")
    meta["docgen"] = {**{k: v for k, v in meta.items() if k in DOCGEN_FIELDS},
                       **docgen_info}

    row["_name"] = meta.get("name", "")
    row["_email"] = meta.get("email", "")
    row["_phone"] = meta.get("phonenumber", "")
    row["_language"] = meta.get("language", "en")
    row["_email_subject"] = meta.get("email_subject", "")
    row["_email_body"] = meta.get("email_body", "")
    row["_docgen"] = meta.get("docgen", {})
    row["_hr_name"] = hr_info.get("name", "")
    row["_hr_email"] = hr_info.get("email", "")
    row["_hr_phone"] = hr_info.get("phonenumber", "")
    row["_hr_language"] = hr_info.get("language", "en")
    row["_hr_email_subject"] = hr_info.get("email_subject", "")
    row["_hr_email_body"] = hr_info.get("email_body", "")

    return tabs, {k: v for k, v in row.items() if k.startswith("_")}


# ---------------------------------------------------------------------------
# Pre-send validation
# ---------------------------------------------------------------------------

def validate_row(
    row: Dict[str, str],
    template_tabs: Dict[str, Dict[str, str]],
    tab_type_map: Dict[str, str],
) -> Tuple[bool, List[str]]:
    """Check all fillable template tabs have data in the row."""
    errors: List[str] = []

    row_fields = set()
    for col, val in row.items():
        col = col.strip()
        if not col or col.startswith("_") or not isinstance(val, str) or not val.strip():
            continue
        prefix, raw = _detect_prefix(col)
        if prefix in ("HR Manager::", "Document Generation::"):
            continue
        row_fields.add(normalize(raw))

    for label, info in template_tabs.items():
        n = normalize(label)
        if n in row_fields:
            continue
        if info["required"] == "true":
            errors.append(f'REQUIRED field missing data: "{label}" ({info["type"]}, {info["role"]})')

    if not row.get("_name") and not row.get("Employee::Name"):
        errors.append("Employee name is required")

    return len(errors) == 0, errors


# ---------------------------------------------------------------------------
# Phone number parsing
# ---------------------------------------------------------------------------

def _parse_phone(raw: str) -> Optional[Dict[str, str]]:
    if not raw:
        return None
    raw = raw.strip().lstrip("+").replace("-", "").replace(" ", "")
    raw = raw.replace("(", "").replace(")", "")
    if len(raw) > 10:
        return {"countryCode": raw[:-9], "number": raw[-9:]}
    if raw:
        return {"countryCode": "60", "number": raw}
    return None


# ---------------------------------------------------------------------------
# Envelope operations
# ---------------------------------------------------------------------------

def create_envelope(
    row: Dict[str, str],
    tab_type_map: Dict[str, str],
    status: str = "created",
    dry_run: bool = False,
    template_tabs: Optional[Dict[str, Dict[str, str]]] = None,
    template_docgen_field_names: Optional[Dict[str, str]] = None,
) -> Optional[Dict[str, Any]]:

    tabs, _ = build_tabs_from_row(row, tab_type_map)
    tab_count = sum(len(v) for v in tabs.values())

    name = row.get("_name", "").strip()
    email = row.get("_email", "").strip() or DEFAULT_EMAIL
    language = row.get("_language", "en")
    email_subject = row.get("_email_subject") or f"Offer Letter - {name}"
    email_body = row.get("_email_body") or "Please review and sign the attached documents."
    phone = row.get("_phone", "")
    hr_name = row.get("_hr_name") or "HR Manager"
    hr_email = row.get("_hr_email", "").strip() or DEFAULT_EMAIL
    hr_phone = row.get("_hr_phone", "")
    hr_delivery = row.get("_hr_delivery", "sms").lower()
    emp_delivery = row.get("_delivery", "sms").lower()

    if not name:
        print("  [FAIL] ERROR: Employee name is required")
        return None

    if template_tabs:
        valid, errors = validate_row(row, template_tabs, tab_type_map)
        if not valid:
            print(f"  [FAIL] VALIDATION FAILED  --  {len(errors)} error(s):")
            for e in errors:
                print(f"    - {e}")
            return None

    covered = 0
    if template_tabs:
        row_fields = set()
        for col, val in row.items():
            col = col.strip()
            if not col or col.startswith("_") or not isinstance(val, str) or not val.strip():
                continue
            p, r = _detect_prefix(col)
            if p in ("HR Manager::", "Document Generation::"):
                continue
            row_fields.add(normalize(r))
        covered = sum(1 for lbl in template_tabs if normalize(lbl) in row_fields)
        print(f"  Tab coverage: {covered}/{len(template_tabs)} fillable tabs have data")

    print(f"  Built {tab_count} tab values across {len(tabs)} types")

    docgen_values = row.get("_docgen", {})
    docgen_form_fields = [{"name": k, "value": v}
                           for k, v in docgen_values.items() if v]
    for f in docgen_form_fields:
        f["value"] = _to_ddmmyyyy(_format_nric(f["value"]))

    def _resolve_delivery(phone_obj, delivery, fallback_email):
        if phone_obj and delivery in ("sms", "whatsapp"):
            return (delivery, phone_obj, None)
        return ("email", None, fallback_email)

    hr_phone_obj = _parse_phone(hr_phone)
    emp_phone_obj = _parse_phone(phone)
    hr_method, hr_ph, hr_em = _resolve_delivery(hr_phone_obj, hr_delivery, hr_email)
    emp_method, emp_ph, emp_em = _resolve_delivery(emp_phone_obj, emp_delivery, email)

    hr_recipient: Dict[str, Any] = {
        "roleName": "HR Manager", "routingOrder": 1, "name": hr_name}
    if hr_ph:
        hr_recipient["phoneNumber"] = hr_ph
        hr_recipient["deliveryMethod"] = hr_method
    else:
        hr_recipient["email"] = hr_em

    emp_recipient: Dict[str, Any] = {
        "roleName": "Employee", "routingOrder": 2, "name": name,
        "tabs": tabs, "supportedLanguage": language}
    if emp_ph:
        emp_recipient["phoneNumber"] = emp_ph
        emp_recipient["deliveryMethod"] = emp_method
    else:
        emp_recipient["email"] = emp_em

    payload: Dict[str, Any] = {
        "templateId": TEMPLATE_ID,
        "templateRoles": [hr_recipient, emp_recipient],
        "emailSubject": email_subject,
        "emailBlurb": email_body,
        "status": "created" if docgen_form_fields else status,
        "customFields": {"textCustomFields": [{"name": "api_send", "value": "Y"}]},
    }

    if dry_run:
        print(f"\n  DRY-RUN: Would create envelope for {name}")
        hr_dlv = f"{hr_method.upper()} +{hr_ph['countryCode']}{hr_ph['number']}" if hr_ph else f"Email {hr_em}"
        emp_dlv = f"{emp_method.upper()} +{emp_ph['countryCode']}{emp_ph['number']}" if emp_ph else f"Email {emp_em}"
        print(f"  HR Manager: {hr_name} ({hr_dlv})")
        print(f"  Employee:   {name} ({emp_dlv})")
        if docgen_form_fields:
            print(f"  DocGen fields: {len(docgen_form_fields)}")
        print(f"  Status: {status}")
        return None

    return _post_envelope(payload, status,
                          docgen_form_fields, template_docgen_field_names)


def _prefill_doc4(
    docgen_form_fields: List[Dict[str, str]],
    template_docgen_field_names: Optional[Dict[str, str]] = None,
) -> bytes:
    """Download Offer Letter PDF and replace {{Field_Name}} placeholders with values."""
    import fitz
    token = get_access_token()
    base = _api_base()
    headers = get_api_headers(token)

    offer_tpl_doc_id = "1"
    try:
        list_url = f"{base}/templates/{TEMPLATE_ID}/documents"
        list_req = urllib.request.Request(list_url, headers=headers)
        list_resp = json.loads(urllib.request.urlopen(list_req).read().decode())
        for d in list_resp.get("templateDocuments", []):
            name = d.get("name", "")
            if "Offer" in name or "test 001" in name:
                offer_tpl_doc_id = str(d.get("documentId", "1"))
                break
    except Exception:
        pass

    url = f"{base}/templates/{TEMPLATE_ID}/documents/{offer_tpl_doc_id}"
    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req) as resp:
        pdf_data = resp.read()

    doc = fitz.open(stream=pdf_data, filetype="pdf")

    norm_to_value: Dict[str, str] = {}
    for f in docgen_form_fields:
        n = normalize(f["name"])
        v = f["value"]
        if v:
            norm_to_value[n] = v

    BASE_FONTSIZE = 9
    MIN_FONTSIZE = 6
    FONTNAME = "helv"

    FIELD_FONT_MULT: Dict[str, float] = {
        "job_title": 2.0,
        "monthly_basic_salary": 0.5,
        "incentive_rate": 0.5,
    }

    def _fit_fontsize(page, rect, text, mult=1.0):
        target_w = rect.width * mult
        if target_w <= 0:
            return BASE_FONTSIZE
        w = fitz.get_text_length(text, fontname=FONTNAME, fontsize=BASE_FONTSIZE)
        if w <= target_w:
            return BASE_FONTSIZE
        fs = BASE_FONTSIZE * (target_w / w)
        return max(fs, MIN_FONTSIZE)

    PLACEHOLDER_RE = re.compile(r"\{\{(.+?)\}\}")
    replaced = 0
    for page in doc:
        text = page.get_text()
        placeholder_names = {m.group(1) for m in PLACEHOLDER_RE.finditer(text)}
        if not placeholder_names:
            continue

        page_ph_to_value: Dict[str, str] = {}
        for ph_name in placeholder_names:
            ph_norm = normalize(ph_name)
            if ph_norm in norm_to_value:
                page_ph_to_value[ph_name] = norm_to_value[ph_norm]
                continue
            if template_docgen_field_names:
                exact_match = template_docgen_field_names.get(ph_norm)
                if exact_match and exact_match in norm_to_value:
                    page_ph_to_value[ph_name] = norm_to_value[exact_match]

        page_replacements: List[tuple] = []
        for ph_name, value in page_ph_to_value.items():
            search_term = "{{" + ph_name + "}}"
            areas = page.search_for(search_term)
            for rect in areas:
                page_replacements.append((rect, value, ph_name))

        if not page_replacements:
            continue

        for rect, _, _ in page_replacements:
            page.add_redact_annot(rect)
        page.apply_redactions()

        for rect, value, ph_name in page_replacements:
            ph_norm = normalize(ph_name)
            mult = FIELD_FONT_MULT.get(ph_norm, 1.0)
            fs = _fit_fontsize(page, rect, value, mult=mult)
            page.insert_text(fitz.Point(rect.x0, rect.y1 - 3), value,
                             fontname=FONTNAME, fontsize=fs)
            replaced += 1

    print(f"  [PRE-FILL] {replaced} placeholder(s) replaced in Offer Letter PDF")
    return doc.write()


def _find_and_replace_offer_copies(env_id: str, prefill_pdf: bytes) -> int:
    """Replace ALL Offer Letter documents with pre-filled PDF."""
    token = get_access_token()
    base = _api_base()
    headers = get_api_headers(token)

    url = f"{base}/envelopes/{env_id}/documents"
    req = urllib.request.Request(url, headers=headers)
    docs = json.loads(urllib.request.urlopen(req).read().decode()).get(
        "envelopeDocuments", [])

    replaced = 0
    for d in docs:
        name = d.get("name", "")
        did = str(d.get("documentId", ""))
        if did == "certificate" or name == "Summary":
            continue
        if "test 001" not in name and "Offer" not in name:
            continue

        headers_put = dict(headers)
        headers_put["Content-Type"] = "application/pdf"
        headers_put["Content-Disposition"] = 'filename="Offer_Letter.pdf"'
        put_url = f"{base}/envelopes/{env_id}/documents/{did}"
        req3 = urllib.request.Request(put_url, data=prefill_pdf,
                                      headers=headers_put, method="PUT")
        try:
            urllib.request.urlopen(req3)
            print(f"  [OK] Replaced doc {did} ({name})")
            replaced += 1
        except urllib.error.HTTPError as e:
            print(f"  [WARN] Replace doc {did} failed: {e.code}")

    return replaced


def _fix_attachment_if_broken(env_id: str) -> bool:
    """Check Attachment doc; if too many pages, replace with 1p placeholder."""
    import fitz
    token = get_access_token()
    base = _api_base()
    headers = get_api_headers(token)

    url = f"{base}/envelopes/{env_id}/documents"
    req = urllib.request.Request(url, headers=headers)
    docs = json.loads(urllib.request.urlopen(req).read().decode()).get(
        "envelopeDocuments", [])

    for d in docs:
        name = d.get("name", "")
        did = str(d.get("documentId", ""))
        if did == "certificate" or name == "Summary":
            continue
        if "Attachment" not in name:
            continue

        try:
            doc_url = f"{base}/envelopes/{env_id}/documents/{did}"
            req2 = urllib.request.Request(doc_url, headers=headers)
            data = urllib.request.urlopen(req2).read()
        except urllib.error.HTTPError:
            continue

        pdf = fitz.open(stream=data, filetype="pdf")
        pages = pdf.page_count
        pdf.close()

        if pages <= 2:
            return False

        print(f"  [WARN] Attachment doc {did} is {pages}p  --  replacing")
        blank_pdf = fitz.open()
        blank_pdf.new_page()
        page = blank_pdf[0]
        page.insert_text(fitz.Point(72, 72),
                         "Attachment Collection Form\n\nThis document will be updated by HR.",
                         fontname="helv", fontsize=12)
        placeholder_bytes = blank_pdf.write()
        blank_pdf.close()

        headers_put = dict(headers)
        headers_put["Content-Type"] = "application/pdf"
        headers_put["Content-Disposition"] = 'filename="Attachment_Collection.pdf"'
        put_url = f"{base}/envelopes/{env_id}/documents/{did}"
        req3 = urllib.request.Request(put_url, data=placeholder_bytes,
                                      headers=headers_put, method="PUT")
        try:
            urllib.request.urlopen(req3)
            print(f"  [OK] Attachment doc replaced with placeholder")
            return True
        except urllib.error.HTTPError as e:
            print(f"  [WARN] Attachment fix failed: {e.code}")

    return False


def _post_envelope(
    payload: Dict[str, Any],
    desired_status: str,
    docgen_form_fields=None,
    template_docgen_field_names=None,
) -> Optional[Dict[str, Any]]:
    """POST the envelope, pre-fill Offer Letter, then update status."""
    token = get_access_token()
    headers = get_api_headers(token)
    headers["Content-Type"] = "application/json"
    url = f"{_api_base()}/envelopes"
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(url, data=data, headers=headers, method="POST")

    try:
        resp = urllib.request.urlopen(req)
        result = json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        body = e.read().decode()
        sms_error = "ACCOUNT_LACKS_PERMISSIONS" in body and ("SMS" in body or "WhatsApp" in body)
        if sms_error:
            print(f"  [WARN] SMS/WhatsApp not permitted  --  retrying with email...")
            roles = payload["templateRoles"]
            for r in roles:
                r.pop("phoneNumber", None)
                r.pop("deliveryMethod", None)
                r["email"] = DEFAULT_EMAIL
            data = json.dumps(payload).encode("utf-8")
            req = urllib.request.Request(url, data=data, headers=headers, method="POST")
            try:
                resp = urllib.request.urlopen(req)
                result = json.loads(resp.read().decode())
            except urllib.error.HTTPError as e2:
                print(f"  [FAIL] HTTP {e2.code}: {e2.read().decode()[:500]}")
                return None
        else:
            print(f"  [FAIL] HTTP {e.code}: {body[:500]}")
            return None

    env_id = result.get("envelopeId", "?")
    print(f"  [OK] Envelope created: {env_id}  status={result.get('status')}")

    if docgen_form_fields and result.get("status") == "created":
        prefill_pdf = _prefill_doc4(docgen_form_fields, template_docgen_field_names)
        n = _find_and_replace_offer_copies(env_id, prefill_pdf)
        if n == 0:
            print(f"  [WARN] No Offer Letter docs found to replace")

    if desired_status == "sent" and result.get("status") == "created":
        _update_status(env_id, "sent")

    return result


def _update_status(envelope_id: str, status: str):
    token = get_access_token()
    headers = get_api_headers(token)
    headers["Content-Type"] = "application/json"
    url = f"{_api_base()}/envelopes/{envelope_id}"
    payload = {"status": status}
    req = urllib.request.Request(url, json.dumps(payload).encode(),
                                headers=headers, method="PUT")
    try:
        urllib.request.urlopen(req)
        print(f"  [OK] Status updated to {status}")
    except urllib.error.HTTPError as e:
        print(f"  [FAIL] Status update failed: {e.code} {e.read().decode()[:200]}")


def void_envelope(envelope_id: str, reason: str = "Data validation failed"):
    token = get_access_token()
    headers = get_api_headers(token)
    headers["Content-Type"] = "application/json"
    url = f"{_api_base()}/envelopes/{envelope_id}"
    payload = {"status": "voided", "voidedReason": reason}
    req = urllib.request.Request(url, json.dumps(payload).encode(),
                                headers=headers, method="PUT")
    try:
        urllib.request.urlopen(req)
        print(f"  [OK] Envelope {envelope_id} voided: {reason}")
    except urllib.error.HTTPError as e:
        print(f"  [FAIL] Void failed for {envelope_id}: {e.code}")


def verify_envelope(envelope_id: str, expected_tabs: Dict[str, str]) -> bool:
    """Post-send verification: check that tab values were actually set."""
    token = get_access_token()
    headers = get_api_headers(token)
    url = f"{_api_base()}/envelopes/{envelope_id}/recipients?include_tabs=true"
    req = urllib.request.Request(url, headers=headers)
    try:
        resp = urllib.request.urlopen(req)
        data = json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        print(f"  [FAIL] Verification failed: {e.code}")
        return False

    actual_values: Dict[str, str] = {}
    for r in data.get("signers", []):
        for tab_type, items in r.get("tabs", {}).items():
            if not isinstance(items, list):
                continue
            for t in items:
                label = t.get("tabLabel") or t.get("groupName") or ""
                value = t.get("value", "")
                if label and value:
                    actual_values[label] = value

    filled = 0
    empty = 0
    for label, expected_val in expected_tabs.items():
        actual = actual_values.get(label, "")
        if actual:
            filled += 1
        else:
            empty += 1

    print(f"  Verification: {filled} tabs filled, {empty} tabs empty (out of {len(expected_tabs)} with data)")
    if empty > 0:
        print(f"  [WARN] {empty} tabs had data in input but are empty in envelope")
    return empty == 0


# ---------------------------------------------------------------------------
# File parsing
# ---------------------------------------------------------------------------

def parse_employee_file(path: Path) -> List[Dict[str, str]]:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        ws = wb.active
        rows_iter = ws.iter_rows(values_only=True)
        headers = [str(h).strip() if h else "" for h in next(rows_iter)]
        rows = []
        for raw in rows_iter:
            if raw is None or all(c is None or (isinstance(c, str) and not c.strip()) for c in raw):
                continue
            row = {}
            for k, v in zip(headers, raw):
                row[k] = "" if v is None else str(v).strip()
            rows.append(row)
        wb.close()
        return rows
    else:
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            reader.fieldnames = [h.strip() for h in reader.fieldnames or []]
            return list(reader)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description=f"Bulk send offers using {TEMPLATE_NAME} (PRD)")
    parser.add_argument("--csv", type=Path, help="CSV data file")
    parser.add_argument("--xlsx", type=Path, help="XLSX data file")
    parser.add_argument("--index", type=int, default=None, help="Send only row N (0-based)")
    parser.add_argument("--dry-run", action="store_true", help="Validate without sending")
    parser.add_argument("--status", choices=["created", "sent"], default="created")
    parser.add_argument("--no-verify", action="store_true", help="Skip post-send verification")
    args = parser.parse_args()

    # Load PRD environment
    _load_dotenv()
    print(f"\n{'='*60}")
    print(f" DocuSign Offer Bulk Send  --  {TEMPLATE_NAME}  (PRD)")
    print(f"{'='*60}")

    # Step 1: Fetch template structure
    print(f"\n[1] Fetching template tab structure...")
    template_tabs = fetch_template_tabs()
    tab_type_map = {label: info["type"] for label, info in template_tabs.items()}
    required_count = sum(1 for v in template_tabs.values() if v["required"] == "true")
    print(f"  {len(template_tabs)} fillable tabs ({required_count} required)")

    # Step 1b: DocGen fields
    template_docgen_field_names = fetch_template_docgen_fields()
    if template_docgen_field_names:
        print(f"  {len(template_docgen_field_names)} DocGen fields for Offer Letter pre-fill")
    else:
        print(f"  [WARN] No DocGen fields found  --  Offer Letter pre-fill may not work")

    # Step 2: Load data
    print(f"\n[2] Loading data...")
    if args.csv:
        rows = parse_employee_file(args.csv)
        print(f"  {len(rows)} row(s) from {args.csv}")
    elif args.xlsx:
        rows = parse_employee_file(args.xlsx)
        print(f"  {len(rows)} row(s) from {args.xlsx}")
    else:
        rows = [_build_sample_row()]
        print(f"  Using built-in sample data (1 row)")

    if args.index is not None:
        if 0 <= args.index < len(rows):
            rows = [rows[args.index]]
            print(f"  --index={args.index}: row {args.index+1} only")
        else:
            print(f"  ERROR: --index={args.index} out of range (0-{len(rows)-1})")
            sys.exit(1)

    # Step 3: Validate
    print(f"\n[3] Pre-send validation...")
    valid_rows = []
    for i, row in enumerate(rows):
        build_tabs_from_row(row, tab_type_map)
        ok, errors = validate_row(row, template_tabs, tab_type_map)
        if ok:
            valid_rows.append((i, row))
            print(f"  [OK] Row {i}: valid")
        else:
            print(f"  [FAIL] Row {i}: INVALID  --  {len(errors)} error(s)")
            for e in errors:
                print(f"      {e}")

    if not valid_rows:
        print("\n  No valid rows to send. Aborting.")
        sys.exit(1)

    # Step 4: Send
    print(f"\n[4] Creating {len(valid_rows)} envelope(s)...")
    results = []
    for idx, (i, row) in enumerate(valid_rows):
        name = row.get("_name") or row.get("Employee::Name", "?")
        print(f"\n  --- Row {i}: {name} ---")
        result = create_envelope(row, tab_type_map,
                                 status=args.status,
                                 dry_run=args.dry_run,
                                 template_tabs=template_tabs,
                                 template_docgen_field_names=template_docgen_field_names)
        if result:
            results.append((i, result, row))
        elif args.dry_run:
            results.append((i, {"envelopeId": "DRY-RUN", "status": "dry-run"}, row))
        else:
            print(f"  [FAIL] Row {i} failed  --  skipped")

    # Step 5: Verify
    if not args.dry_run and not args.no_verify and results:
        print(f"\n[5] Post-send verification...")
        for i, result, row in results:
            env_id = result.get("envelopeId", "?")
            name = row.get("_name", "?")
            print(f"\n  Verifying {name} ({env_id})...")

            expected = {}
            for col, val in row.items():
                col = col.strip()
                if not col or col.startswith("_") or not isinstance(val, str) or not val.strip():
                    continue
                p, raw = _detect_prefix(col)
                if p in ("HR Manager::", "Document Generation::"):
                    continue
                if raw.lower() in SKIP_FIELDS:
                    continue
                if raw.lower() in ("email subject", "email body"):
                    continue
                if raw in tab_type_map:
                    expected[raw] = val.strip()

            ok = verify_envelope(env_id, expected)
            if not ok and args.status == "created":
                void_envelope(env_id, "Verification failed  --  some tab values empty")
                print(f"  [FAIL] Envelope {env_id} voided due to verification failure")

    print(f"\n{'='*60}")
    print(f" Done. {len(results)} envelope(s) processed.")
    if args.dry_run:
        print(" (dry-run  --  no envelopes created)")
    print(f"{'='*60}\n")


def _build_sample_row() -> Dict[str, str]:
    return {
        "Employee::Name": "Test Employee Example",
        "Employee::Email": DEFAULT_EMAIL,
        "Employee::Emp. No": "EMP001",
        "Employee::Passport No.": "A12345678",
        "Employee::Income Tax No.": "SG-1234567890",
        "Employee::Income Tax Branch": "Kuala Lumpur",
        "Employee::EPF No": "12-3456-7890",
        "Employee::SOCSO No.": "12-3456-789-01",
        "Employee::Full Name as Per IC": "Test Employee Example Bin Testing",
        "Employee::Display name": "Test Employee Example",
        "Employee::Identification Card Number": "881212-10-5678",
        "Employee::Country": "Malaysia",
        "Employee::Correspondance Address": "No 12, Jalan Testing",
        "Employee::Address Line 2": "Bukit Bintang",
        "Employee::City": "Kuala Lumpur",
        "Employee::Postal Code": "50400",
        "Employee::Phone No": "012-3456789",
        "Employee::Date of Birth": "1988-12-12",
        "Employee::Effective Date": "2026-07-01",
        "Employee::Bank Account No": "123456789012",
        "Employee::Opening Bank": "MALAYAN BANKING BERHAD",
        "Employee::Emergency Contact Name": "Jane Testing",
        "Employee::Emergency phone No": "016-98765432",
        "Employee::Emergency Relationship": "Spouse/Partner",
        "Employee::Spouse's Name": "Jane Testing Abdullah",
        "Employee::Spouse's NRIC No.": "900101-10-1234",
        "Employee::Spouse Working": "Yes",
        "Employee::No. of Children <18": "2",
        "Employee::No. of Children >=18": "0",
        "Employee::Socso Contribute": "Yes",
        "Employee::Confirm-Yes": "Yes",
        "Employee::Sex": "Male",
        "Employee::Race": "Chinese (Cina)",
        "Employee::Religion": "Buddhism",
        "Employee::Nationality": "Malaysia",
        "Employee::Citizenship": "Wilayah Persekutuan Kuala Lumpur",
        "Employee::Marital Status": "Married",
        "Employee::Salutation": "MR",
        "Employee::Family Details-1 Full Name": "Jane Testing",
        "Employee::Family Details-1 Age": "35",
        "Employee::Family Details-1 Gender": "Female",
        "Employee::Family Details-1 No.": "1",
        "Employee::Family Details-1 No KP / IC No. / Passport No.": "900101-10-1234",
        "Employee::Family Details-1 Gender REPLACE_WITH_TAB_ID": "Spouse/Partner",
        "Employee::Family Details-2 Full Name": "Child One",
        "Employee::Family Details-2 Age": "8",
        "Employee::Family Details-2 Gender": "Male",
        "Employee::Family Details-2 No.": "2",
        "Employee::Family Details-3 Full Name": "Parent One",
        "Employee::Family Details-3 Age": "60",
        "Employee::Family Details-3 Gender": "Male",
        "Employee::Family Details-3 No.": "3",
        "Employee::Family Details-3 No KP / IC No. / Passport No.": "S123456",
        "Employee::Family Details-3 Gender REPLACE_WITH_TAB_ID": "Parent",
        "Employee::Nominee's Details-1 Full Name": "Jane Testing",
        "Employee::Nominee's Details-1 Percentage": "100",
        "Employee::Nominee's Details-1 Relationship": "Spouse/Partner",
        "Employee::Nominee's Details-1 Effective Date": "2026-07-01",
        "Employee::Nominee's Details-1 No.": "1",
        "Employee::Nominee's Details-1 No KP / IC No. / Passport No.": "900101-10-1234",
        "HR Manager::Name": "HR Manager",
        "HR Manager::Email": DEFAULT_EMAIL,
        "Document Generation::REQ_ID": "REQ-2026-00123",
        "Document Generation::Initiate Date": "2026-06-13",
        "Document Generation::Employee Full Name": "Test Employee Example",
        "Document Generation::Identification Card Number": "881212-10-5678",
        "Document Generation::Employee Home Address": "No 12, Jalan Testing, KL",
        "Document Generation::Job Title": "Senior Software Engineer",
        "Document Generation::Band-Level-Role": "Band 5.1",
        "Document Generation::Effective Date": "2026-07-01",
        "Document Generation::Currency": "MYR",
        "Document Generation::Monthly Basic Salary": "7500",
        "Document Generation::Incentive Rate": "10%",
        "Document Generation::Probation Period": "6 months",
        "Document Generation::Month's Notice Confirmed": "1 month",
        "Document Generation::Month's Written Notice": "1 month",
    }


if __name__ == "__main__":
    main()
