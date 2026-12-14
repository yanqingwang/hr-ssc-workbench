# -*- coding: utf-8 -*-
"""
PH Permanency Appointment Letter generator - filled DOCX -> signed PDF -> email.

Reads employee rows from the probation tracking workbook
(Probation_Review_Tracking_Template.xlsx, sheet "Tracking"; title rows 1-4,
real header at row 5, data from row 6):

  1. Fill the DOCX template mail-merge placeholders ({{...}}) per employee.
  2. Export the filled letter to PDF via Word COM (wdFormatPDF).
  3. Digitally SIGN the PDF with a generated self-signed sender certificate
     (detached PKCS#7 / adbe.pkcs7.detached). The PDF is NOT password-encrypted
     (user decision) - the recipient can open it freely and see the signature.
  4. Name each PDF by replacing "Template" with the employee's Full name.
  5. Email the signed PDF:
        To = HR Manager column,  CC = Manager Email column   (per user decision)
  6. On actual SEND, write back to the tracking workbook:
        regularization Letter      = "Yes"
        regularization Letter Date = send date (today)

Column mapping (Tracking sheet -> DOCX placeholder):
    EMPID                      -> {{Employee ID}}
    Employee Name            -> {{Full name}}
    First Name               -> {{First name}}
    BU                       -> {{BU}}
    GJF Title Job Title      -> {{GJF}}
    Band                     -> {{Band}}
    Hire Date                -> {{Hire date}}     (formatted "%B %d, %Y")
    Probationary Period End Date -> {{Probation}} (formatted "%B %d, %Y")
    (today)                  -> {{Today}}          = send date
    HR Manager               -> email To
    Manager Email            -> email CC

Sending is safe:
  - --outlook-mode send (default) / draft (Save to Drafts) / display (compose window)
  - --dry-run is an alias for --outlook-mode display (no send, no side effects)
  - The regularization Letter / Date columns are written ONLY on a real send
    (draft/display never mutate the tracking workbook).
  - Web runs (DOCUSIGN_WORKBENCH_WEB set) print a summary to stdout, no GUI.

Default workbook:
    DEV/data/21Probation - PH/Probation_Review_Tracking_Template.xlsx
Default template:
    DEV/data/21Probation - PH/regularization Appointment Letter_Entity 2 - Template.docx
Default output:
    DEV/data/21Probation - PH/regularization Letters/

Requirements:
    cryptography, pypdf, python-docx, openpyxl, pywin32  (all already present)

Run:
    python "24 PH_generate_regularization_letter.py"                       # send + write-back
    python "24 PH_generate_regularization_letter.py" --outlook-mode draft  # drafts, no write-back
    python "24 PH_generate_regularization_letter.py" --dry-run             # compose windows
"""

import argparse
import html as htmlmod
import io
import os
import re
import shutil
import sys
import tempfile
import traceback
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import load_workbook

try:
    import pythoncom
    import win32com.client as win32
except ImportError:
    pythoncom = None
    win32 = None

# Manual detached-CMS PDF signing (pyhanko is broken on Python 3.14 here).
import hashlib
from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import rsa
from cryptography.hazmat.primitives.serialization import pkcs7
from cryptography.x509.oid import NameOID

# ---------------------------------------------------------------------------
# Web-run awareness
# ---------------------------------------------------------------------------

def is_web_run() -> bool:
    return bool(os.environ.get("DOCUSIGN_WORKBENCH_WEB"))


# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR.parent / "data" / BASE_DIR.name
try:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
except OSError:
    pass
# Operational run logs go here, separate from the generated letters / backups.
LOG_DIR = DATA_DIR / "log"
try:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
except OSError:
    pass


class _Tee:
    """Mirror stdout to both the console and a timestamped run-log file in LOG_DIR."""

    def __init__(self, log_path: Path):
        self._console = sys.stdout
        self._fh = log_path.open("a", encoding="utf-8")

    def write(self, s):
        self._console.write(s)
        self._fh.write(s)
        return len(s)

    def flush(self):
        self._console.flush()
        self._fh.flush()

    def close(self):
        try:
            self._fh.flush()
            self._fh.close()
        except Exception:
            pass


# The tracking workbook was renamed by the user to "PH Probation_Review_Tracking_Template.xlsx"
DEFAULT_XLSX = DATA_DIR / "PH Probation_Review_Tracking_Template.xlsx"
# NOTE: the DOCX template on disk is still named "Permanency Appointment Letter_Entity 2 - Template.docx"
# (only this script was renamed to "regularization"). Reference the real file.
DEFAULT_DOCX_TEMPLATE = DATA_DIR / "Permanency Appointment Letter_Entity 2 - Template.docx"
DEFAULT_OUTPUT_DIR = DATA_DIR / "Permanency Letters"
TRACKING_SHEET = "Tracking"
HEADER_ROW = 5          # title rows 1-4, real header at row 5
DATA_START_ROW = 6

# Self-signed sender certificate (generated once, reused for every run).
CERT_PEM = DATA_DIR / "sender_cert.pem"
KEY_PEM = DATA_DIR / "sender_key.pem"

SIGNER_NAME = "HR Sender"
SIGNER_REASON = "Confirmation of Permanency Appointment"

# Tracking sheet column (by header text, case-insensitive) -> DOCX token
EMP_MAP = {
    "Employee ID": "EMPID",
    "Full name": "Employee Name",
    "First name": "First Name",
    "BU": "BU",
    "GJF": "GJF Title Job Title",
    "Band": "Band",
    "Hire date": "Hire Date",
    "Probation": "Probationary Period End Date",
}
TO_COL = "HR Manager"
CC_COL = "Manager Email"
REG_LETTER_COL = "regularization Letter"
REG_DATE_COL = "regularization Letter Date"

# Placeholder tokens the DOCX template uses (inside {{ }}, normalised).
DOCX_TOKENS = ["Today", "Full name", "Employee ID", "BU", "First name", "GJF", "Band", "Probation", "Hire date"]

_TOKEN_RE = re.compile(r"\{\{\s*([\w ]+?)\s*\}\}")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def norm_header(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def norm_text(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def html_escape(value: Any) -> str:
    return htmlmod.escape("" if value is None else str(value))


def fmt_date(value: Any) -> str:
    """Format a cell value as 'Month DD, YYYY' for the letter."""
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%B %d, %Y")
    s = str(value).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%b-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s, fmt).strftime("%B %d, %Y")
        except ValueError:
            continue
    return s


def build_col_index(ws, header_row: int) -> Dict[str, int]:
    """Map normalised header text (lower) -> 1-based column index."""
    hdr = [norm_header(c.value) for c in ws[header_row]]
    return {h.lower(): i + 1 for i, h in enumerate(hdr) if h}


def get_cell_value(ws, row: int, col_index: Dict[str, int], name: str) -> Any:
    ci = col_index.get(name.lower())
    return ws.cell(row, ci).value if ci else None


# ---------------------------------------------------------------------------
# DOCX fill
# ---------------------------------------------------------------------------

def _fill_runs(runs, mapping: Dict[str, str]) -> None:
    if not runs:
        return
    full = "".join(r.text for r in runs)
    new = _TOKEN_RE.sub(lambda m: mapping.get(m.group(1).strip(), m.group(0)), full)
    runs[0].text = new
    for r in runs[1:]:
        r.text = ""


def fill_docx(template_path: Path, employee: Dict[str, str], today: date) -> io.BytesIO:
    import docx
    doc = docx.Document(str(template_path))
    mapping: Dict[str, str] = {}
    for tok in DOCX_TOKENS:
        if tok == "Today":
            mapping["Today"] = today.strftime("%B %d, %Y")
        else:
            mapping[tok] = employee.get(tok, "")
    for p in doc.paragraphs:
        _fill_runs(p.runs, mapping)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _fill_runs(p.runs, mapping)
    for sect in doc.sections:
        for hf in (sect.header, sect.footer):
            for p in hf.paragraphs:
                _fill_runs(p.runs, mapping)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ---------------------------------------------------------------------------
# Digital signature (manual detached-CMS, no external signing lib)
# ---------------------------------------------------------------------------

def load_or_make_cert():
    if KEY_PEM.exists() and CERT_PEM.exists():
        key = serialization.load_pem_private_key(KEY_PEM.read_bytes(), password=None)
        cert = x509.load_pem_x509_certificate(CERT_PEM.read_bytes())
        return key, cert
    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    name = x509.Name([
        x509.NameAttribute(NameOID.COMMON_NAME, SIGNER_NAME),
        x509.NameAttribute(NameOID.ORGANIZATION_NAME, "Example Company"),
    ])
    now = datetime.now()
    cert = (x509.CertificateBuilder()
            .subject_name(name).issuer_name(name).public_key(key.public_key())
            .serial_number(x509.random_serial_number())
            .not_valid_before(now).not_valid_after(now.replace(year=now.year + 10))
            .add_extension(x509.BasicConstraints(ca=True, path_length=None), critical=True)
            .add_extension(x509.KeyUsage(digital_signature=True, content_commitment=True,
                                         key_cert_sign=True, crl_sign=True,
                                         key_encipherment=False, data_encipherment=False,
                                         key_agreement=False, encipher_only=None, decipher_only=None),
                           critical=True)
            .sign(key, hashes.SHA256()))
    KEY_PEM.write_bytes(key.private_bytes(serialization.Encoding.PEM,
                                          serialization.PrivateFormat.PKCS8,
                                          serialization.NoEncryption()))
    CERT_PEM.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
    print(f"  Generated self-signed sender certificate -> {CERT_PEM.name}")
    return key, cert


def _last_startxref(src: bytes) -> int:
    m = re.findall(rb"startxref\r?\n(\d+)\r?\n%%EOF", src)
    return int(m[-1]) if m else 0


def sign_pdf_manual(src_bytes: bytes, key, cert,
                    hex_len: int = 12000,
                    reason: str = SIGNER_REASON,
                    signer_name: str = SIGNER_NAME) -> Tuple[bytes, bool]:
    from pypdf import PdfReader
    rd = PdfReader(io.BytesIO(src_bytes))
    cat_ref = rd.trailer.get("/Root")
    catalog = cat_ref.idnum if cat_ref is not None else 1
    page_ref = getattr(rd.pages[0], "indirect_reference", None).idnum if rd.pages else 0
    pages = getattr(cat_ref.get_object().get("/Pages"), "idnum", 0) if cat_ref is not None else 0
    if not catalog or not pages:
        raise ValueError(f"cannot resolve catalog={catalog} pages={pages}")
    orig_cat = cat_ref.get_object() if cat_ref is not None else {}
    lang = orig_cat.get("/Lang")
    meta = orig_cat.get("/Metadata")
    lang_s = f" /Lang ({lang})" if lang else ""
    meta_s = f" /Metadata {meta.idnum} 0 R" if meta is not None and hasattr(meta, "idnum") else ""

    max_obj = max((int(m.group(1)) for m in re.finditer(rb"(\d+) 0 obj", src_bytes)), default=catalog)
    max_obj = max(max_obj,
                  max((int(m.group(1)) for m in re.finditer(rb"/(\d+)\s+\d+\s+0\s+R", src_bytes)), default=0))

    n_sig = max_obj + 1
    n_wid = n_sig + 1
    n_acr = n_sig + 2

    zeros = "0" * hex_len
    m_date = f"D:{datetime.now().strftime('%Y%m%d%H%M%S')}"
    br_ph = "0000000000 0000000000 0000000000 0000000000"

    sig_obj = (f"{n_sig} 0 obj\n<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached\n"
               f"/ByteRange [{br_ph}]\n/Contents <{zeros}>\n"
               f"/M ({m_date})\n/Name ({signer_name})\n/Reason ({reason})\n>>\nendobj\n").encode("latin1")
    wid_obj = (f"{n_wid} 0 obj\n<< /Type /Annot /Subtype /Widget /FT /Sig /T (Sig) /F 132\n"
               f"/Rect [72 72 330 130] /P {page_ref} 0 R /V {n_sig} 0 R\n>>\nendobj\n").encode("latin1")
    acr_obj = (f"{n_acr} 0 obj\n<< /Fields [{n_wid} 0 R] /SigFlags 3 >>\nendobj\n").encode("latin1")

    new_cat_raw = (f"<< /Type /Catalog /Pages {pages} 0 R /AcroForm {n_acr} 0 R"
                   f"{lang_s}{meta_s} >>").encode("latin1")
    cat_obj = (f"{catalog} 0 obj\n".encode() + new_cat_raw + b"\nendobj\n")

    body = sig_obj + wid_obj + acr_obj + cat_obj
    xref_off = len(src_bytes) + len(body)
    offs = {
        n_sig: len(src_bytes),
        n_wid: len(src_bytes) + len(sig_obj),
        n_acr: len(src_bytes) + len(sig_obj) + len(wid_obj),
        catalog: len(src_bytes) + len(sig_obj) + len(wid_obj) + len(acr_obj),
    }
    prev_sxref = _last_startxref(src_bytes)
    size = max(offs) + 1
    xref = b"xref\n0 1\n0000000000 65535 f \n"
    for onum in (n_sig, n_wid, n_acr, catalog):
        xref += f"{onum} 1\n{offs[onum]:010d} 00000 n \n".encode("latin1")
    trailer = (f"trailer\n<< /Size {size} /Root {catalog} 0 R /Prev {prev_sxref} >>\n"
               f"startxref\n{xref_off}\n%%EOF\n").encode("latin1")

    full = src_bytes + body + xref + trailer

    a = full.find(b"<" + zeros.encode() + b">")
    if a < 0:
        raise ValueError("signature placeholder not found")
    a += 1
    b = hex_len
    c = len(full) - (a + b)

    br_new = f"0000000000 {a:010d} {a + b:010d} {c:010d}"
    idx = full.find(br_ph.encode("latin1"))
    full = full[:idx] + br_new.encode("latin1") + full[idx + len(br_ph):]

    seg = full[:a] + full[a + b:]
    der = pkcs7.PKCS7SignatureBuilder() \
        .set_data(seg) \
        .add_signer(cert, key, hashes.SHA256()) \
        .sign(serialization.Encoding.DER, [pkcs7.PKCS7Options.DetachedSignature])
    hexsig = der.hex()
    if len(hexsig) > b:
        raise ValueError(f"CMS too big: {len(hexsig)} > {b}")
    hexsig = hexsig.ljust(b, "0")
    full = full[:a] + hexsig.encode("latin1") + full[a + b:]

    digest2 = hashlib.sha256(full[:a] + full[a + b:]).digest()
    return full, digest2 == hashlib.sha256(seg).digest()


# ---------------------------------------------------------------------------
# Outlook
# ---------------------------------------------------------------------------

class OutlookSession:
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
        self._outlook = None
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def send_outlook_email(outlook, to_email, cc_emails, subject, html_body, mode,
                       attachments=None) -> str:
    mail = outlook.CreateItem(0)
    mail.To = to_email
    if cc_emails:
        mail.CC = cc_emails
    mail.Subject = subject
    mail.BodyFormat = 2
    mail.HTMLBody = html_body
    for path in (attachments or []):
        if path and Path(path).exists():
            mail.Attachments.Add(str(Path(path).resolve()))
    if mode == "send":
        mail.Send()
        return "Sent"
    if mode == "draft":
        mail.Save()
        return "Draft Saved"
    mail.Display(False)
    return "Draft Displayed"


# ---------------------------------------------------------------------------
# PDF export via Word COM
# ---------------------------------------------------------------------------

def export_docx_to_pdf(word, docx_path: Path, pdf_path: Path) -> None:
    doc = word.Documents.Open(str(docx_path), ReadOnly=True)
    try:
        doc.SaveAs(str(pdf_path), FileFormat=17)  # wdFormatPDF = 17
    finally:
        doc.Close(False)


# ---------------------------------------------------------------------------
# Write-back to tracking workbook
# ---------------------------------------------------------------------------

def write_back_regularization(wb_path: Path, sheet: str, header_row: int,
                              sent_rows: List[int], today: date) -> Path:
    """Set regularization Letter=Yes and Date=today for sent_rows. Backs up first."""
    backup_dir = DATA_DIR / "backup"
    backup_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    bak = backup_dir / f"{wb_path.stem}_bak_{ts}{wb_path.suffix}"
    shutil.copy(wb_path, bak)
    print(f"  Backup: {bak.name}")

    wb = load_workbook(wb_path)
    ws = wb[sheet]
    col_index = build_col_index(ws, header_row)
    reg_col = col_index.get(REG_LETTER_COL.lower())
    regdate_col = col_index.get(REG_DATE_COL.lower())
    if not reg_col or not regdate_col:
        raise RuntimeError(f"cannot find {REG_LETTER_COL!r}/{REG_DATE_COL!r} columns")
    for r in sent_rows:
        ws.cell(r, reg_col).value = "Yes"
        ws.cell(r, regdate_col).value = today
    wb.save(wb_path)
    return bak


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> int:
    parser = argparse.ArgumentParser(description="Generate signed Permanency Appointment Letters and email them.")
    parser.add_argument("--workbook", default=None, help="Path to the tracking workbook (overrides default).")
    parser.add_argument("--sheet", default=TRACKING_SHEET, help=f"Worksheet name (default {TRACKING_SHEET!r}).")
    parser.add_argument("--template", default=None, help="Path to the DOCX letter template (overrides default).")
    parser.add_argument("--output-dir", default=None, help="Output folder for signed PDFs (overrides default).")
    parser.add_argument("--header-row", type=int, default=HEADER_ROW, help="1-based header row (default 5).")
    parser.add_argument("--outlook-mode", choices=["send", "draft", "display"], default=None,
                        help="send (default) / draft (Save to Drafts) / display (compose window).")
    parser.add_argument("--dry-run", action="store_true", default=False,
                        help="Alias for --outlook-mode display: no sends, no write-back.")
    parser.add_argument("--headless", action="store_true", help="Print summary instead of GUI popup.")
    parser.add_argument("--no-cleanup", action="store_true", help="Keep temp DOCX/PDF working files.")
    parser.add_argument("--no-writeback", action="store_true",
                        help="Do not update the tracking workbook even on send (debug).")
    args = parser.parse_args()

    mode = args.outlook_mode or ("display" if args.dry_run else "send")
    writeback = (mode == "send") and not args.no_writeback

    workbook_path = Path(args.workbook).resolve() if args.workbook else DEFAULT_XLSX
    template_path = Path(args.template).resolve() if args.template else DEFAULT_DOCX_TEMPLATE
    output_dir = Path(args.output_dir).resolve() if args.output_dir else DEFAULT_OUTPUT_DIR

    if not workbook_path.exists():
        print(f"[File Not Found] Workbook not found:\n{workbook_path}")
        return 1
    if not template_path.exists():
        print(f"[File Not Found] Template not found:\n{template_path}")
        return 1

    today = date.today()

    # --- Read employees from the tracking sheet ---
    wb = load_workbook(workbook_path, data_only=True)
    ws = wb[args.sheet]
    col_index = build_col_index(ws, args.header_row)
    required = list(EMP_MAP.values()) + [TO_COL]
    missing = [c for c in required if c.lower() not in col_index]
    if missing:
        print(f"[Missing Columns] Tracking sheet missing: {', '.join(missing)}")
        return 1

    employees: List[Dict[str, Any]] = []
    for row in range(DATA_START_ROW, ws.max_row + 1):
        teid = norm_text(get_cell_value(ws, row, col_index, "EMPID"))
        if not teid:
            continue
        # Idempotent re-runs: skip rows already marked sent (only on a real SEND)
        if mode == "send" and norm_text(get_cell_value(ws, row, col_index, REG_LETTER_COL)).lower() == "yes":
            print(f"  Skipping row {row} ({teid}): regularization Letter already Yes")
            continue
        emp = {tok: norm_text(get_cell_value(ws, row, col_index, src)) for tok, src in EMP_MAP.items()}
        emp["Probation"] = fmt_date(get_cell_value(ws, row, col_index, "Probationary Period End Date"))
        emp["Hire date"] = fmt_date(get_cell_value(ws, row, col_index, "Hire Date"))
        emp["_to"] = norm_text(get_cell_value(ws, row, col_index, TO_COL))
        emp["_cc"] = norm_text(get_cell_value(ws, row, col_index, CC_COL))
        emp["_row"] = row
        emp["_teid"] = teid
        if not emp["_to"] or "@" not in emp["_to"]:
            print(f"  Skipping row {row} ({teid}): no valid To ({TO_COL})")
            continue
        employees.append(emp)

    if not employees:
        print("No employees to process.")
        return 0

    key, cert = load_or_make_cert()
    output_dir.mkdir(parents=True, exist_ok=True)

    tmp_dir = Path(tempfile.gettempdir()) / "perm_letter_tmp"
    tmp_dir.mkdir(parents=True, exist_ok=True)

    make_pdf = True
    word = None
    if win32 is None:
        make_pdf = False
    else:
        try:
            pythoncom.CoInitialize()
            word = win32.Dispatch("Word.Application")
            word.Visible = False
        except Exception as exc:
            print(f"  Warning: Word COM unavailable ({exc}); PDF export disabled")
            make_pdf = False

    session = OutlookSession()
    try:
        session.connect()
    except RuntimeError as exc:
        print(f"Error: {exc}")
        return 1

    generated: List[Path] = []
    emailed: List[Tuple[str, str, str]] = []
    sent_rows: List[int] = []
    failures: List[str] = []
    try:
        for emp in employees:
            teid = emp["_teid"]
            full_name = emp.get("Full name", teid)
            try:
                filled = fill_docx(template_path, emp, today)
                tmp_docx = tmp_dir / f"{teid}.docx"
                tmp_docx.write_bytes(filled.getvalue())
                tmp_pdf = tmp_dir / f"{teid}.pdf"

                if make_pdf and word is not None:
                    export_docx_to_pdf(word, tmp_docx, tmp_pdf)
                else:
                    print(f"  Skipping {full_name}: PDF export unavailable")
                    failures.append(f"{full_name}: PDF export unavailable")
                    continue
                if not tmp_pdf.exists():
                    print(f"  Skipping {full_name}: PDF not created")
                    failures.append(f"{full_name}: PDF not created")
                    continue

                src = tmp_pdf.read_bytes()
                signed, ok = sign_pdf_manual(src, key, cert)
                if not ok:
                    print(f"  Warning: signature digest mismatch for {full_name}")

                stem = template_path.stem
                # Sanitize the employee name for use in a filename (e.g. 'Aa/ron' -> 'Aa-ron')
                safe_name = re.sub(r'[\\/:*?"<>|]', "-", full_name).strip()
                out_stem = stem.replace("Template", safe_name) if "Template" in stem else f"{stem} - {safe_name}"
                out_pdf = output_dir / f"{out_stem}.pdf"
                out_pdf.write_bytes(signed)
                generated.append(out_pdf)
                print(f"  Signed PDF: {out_pdf.name}  (sig digest ok={ok})")

                to_email = emp["_to"]
                cc_email = emp["_cc"]
                subject = f"Confirmation of Permanency Appointment - {full_name}"
                body = (
                    '<html><body style="font-family:Arial;font-size:10.5pt;color:#000000;">'
                    f"<p>Dear HR Team,</p>"
                    f"<p>Please find attached the digitally signed Confirmation of Permanency "
                    f"Appointment letter for <b>{html_escape(full_name)}</b> "
                    f"(Employee ID: {html_escape(teid)}).</p>"
                    f"<p>This letter was generated and signed electronically; the PDF is not "
                    f"password-protected and carries a visible digital signature.</p>"
                    f"<p>Regards,<br>HRBP</p>"
                    "</body></html>"
                )
                status = send_outlook_email(session.outlook, to_email, cc_email, subject, body,
                                            mode, attachments=[out_pdf])
                emailed.append((full_name, to_email, cc_email))
                if status == "Sent":
                    sent_rows.append(emp["_row"])
                print(f"  Email [{status}] To={to_email} CC={cc_email} attach={out_pdf.name}")

                if not args.no_cleanup:
                    for f in (tmp_docx, tmp_pdf):
                        try:
                            f.unlink(missing_ok=True)
                        except OSError:
                            pass
            except Exception as exc:
                failures.append(f"{full_name}: {type(exc).__name__}: {exc}")
                traceback.print_exc()
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
        session.close()

    # --- Write-back (only on a real send) ---
    if writeback and sent_rows:
        try:
            bak = write_back_regularization(workbook_path, args.sheet, args.header_row, sent_rows, today)
            print(f"  Updated {len(sent_rows)} row(s): regularization Letter=Yes, Date={today.isoformat()}")
        except Exception as exc:
            print(f"  ERROR writing back to tracking workbook: {exc}")
            traceback.print_exc()
            failures.append(f"writeback: {exc}")
    elif mode != "send":
        print("  (draft/display mode: regularization Letter columns NOT updated)")

    summary = (
        f"Workbook : {workbook_path}\n"
        f"Employees : {len(employees)}\n"
        f"PDFs signed: {len(generated)}\n"
        f"Emails ({mode.upper()}): {len(emailed)}\n"
        + (f"Write-back : {'YES (' + str(len(sent_rows)) + ' rows)' if (writeback and sent_rows) else 'no'}\n"
           if writeback else "")
        + f"Failures  : {len(failures)}\n"
        + (f"Output dir: {output_dir}\n" if generated else "")
        + ("Completed." if not failures else "Completed with failures.")
    )
    print("\n=== Summary ===")
    print(summary)
    if failures:
        print("Failures:")
        for f in failures:
            print("  - " + f)
    return 0 if not failures else 1


if __name__ == "__main__":
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = LOG_DIR / f"24_regularization_{ts}.log"
    tee = _Tee(log_path)
    old_stdout = sys.stdout
    sys.stdout = tee
    try:
        rc = main()
    except Exception:
        traceback.print_exc()
        rc = 1
    finally:
        sys.stdout = old_stdout
        tee.close()
        print(f"[run log] {log_path}")
    sys.exit(rc)
