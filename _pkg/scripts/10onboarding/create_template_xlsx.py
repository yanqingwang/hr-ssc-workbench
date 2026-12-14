#!/usr/bin/env python3
"""
Create comprehensive onboarding data template XLSX.

Generates a multi-sheet Excel workbook for batch employee onboarding data entry.
Each sheet corresponds to a document type in the onboarding flow.

Usage:
    python create_template_xlsx.py
    python create_template_xlsx.py --output /path/to/output.xlsx
"""

from __future__ import annotations

import argparse
import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    print("openpyxl required: pip install openpyxl")
    sys.exit(1)

import sys


def _styled_header(ws, headers: List[str], row: int = 1) -> None:
    """Write styled header row."""
    header_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="medium"),
    )

    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border


def _auto_width(ws, min_width: int = 10, max_width: int = 40) -> None:
    """Auto-adjust column widths."""
    from openpyxl.cell.cell import Cell
    for col_cells in ws.columns:
        max_len = min_width
        col_letter = None
        for cell in col_cells:
            if not isinstance(cell, Cell):
                continue
            if col_letter is None:
                col_letter = cell.column_letter
            if cell.value:
                try:
                    length = len(str(cell.value))
                    if length > max_len:
                        max_len = length
                except Exception:
                    pass
        if col_letter:
            ws.column_dimensions[col_letter].width = min(max_len + 2, max_width)


# ---------------------------------------------------------------------------
# Sheet definitions
# ---------------------------------------------------------------------------

SHEET_EMPLOYEE = {
    "name": "Employee Info",
    "description": "Basic personal information for each employee",
    "headers": [
        "employee_id",        # Unique ID per row
        "employee_name",      # Full name
        "employee_email",     # Email for DocuSign
        "phone",              # Mobile phone number
        "gender",             # Male / Female
        "date_of_birth",      # YYYY-MM-DD
        "id_card_type",       # 身份证 / 护照 / 其他
        "id_card_number",     # ID card or passport number
        "id_card_expiry",     # YYYY-MM-DD
        "nationality",        # 中国 / 马来西亚 / etc
        "marital_status",     # Single / Married / Divorced
        "emergency_contact",  # Emergency contact name
        "emergency_phone",    # Emergency contact phone
        "emergency_relation", # Relationship
        "address",            # Current residential address
        "highest_education",  # 小学 / 初中 / 高中 / 大专 / 本科 / 硕士 / 博士
        "graduate_school",    # School name
        "graduate_major",     # Major field of study
    ],
    "example_row": [
        "EMP001",
        "张三",
        "user3@example.com",
        "00000000000",
        "Male",
        "1990-01-15",
        "身份证",
        "000000000000000000",
        "2030-01-15",
        "中国",
        "Married",
        "李四",
        "00000000000",
        "Spouse",
        "北京市朝阳区XX路XX号",
        "高中",
        "XX市第一中学",
        "",
    ],
}

SHEET_CONTRACT = {
    "name": "Contract Info",
    "description": "Employment contract terms",
    "headers": [
        "employee_id",          # Link to Employee Info
        "position",             # Job title
        "department",           # Department
        "employment_type",      # 全职 / 兼职 / 临时
        "contract_start_date",  # YYYY-MM-DD
        "contract_end_date",    # YYYY-MM-DD (or permanent)
        "probation_months",     # 1-6
        "probation_end_date",   # YYYY-MM-DD
        "base_salary",          # Monthly base salary amount
        "salary_currency",      # CNY / MYR / etc
        "salary_frequency",     # Monthly / Weekly / Daily / Hourly
        "overtime_rate",        # 1.5 / 2.0 (multiple)
        "work_location",        # Office/factory address
        "work_schedule",        # 5天8小时 / 6天 / 倒班制
        "reporting_to",         # Manager name
        "benefits_notes",       # Any benefit details
    ],
    "example_row": [
        "EMP001",
        "装配工 (Assembly Worker)",
        "生产部",
        "全职",
        "2026-07-01",
        "2027-06-30",
        "2",
        "2026-08-31",
        "3500",
        "CNY",
        "Monthly",
        "1.5",
        "上海市浦东新区XX工厂",
        "5天8小时",
        "王经理",
        "提供工作餐、住宿补贴",
    ],
}

SHEET_NDA = {
    "name": "NDA & Authorization",
    "description": "NDA and personal data authorization details",
    "headers": [
        "employee_id",           # Link to Employee Info
        "nda_company_name",      # Company name for NDA
        "nda_date",              # Signature date (YYYY-MM-DD)
        "nda_disclosure_period", # Confidentiality period (years)
        "privacy_consent_date",  # YYYY-MM-DD
        "privacy_purpose",       # Purpose of data processing
        "data_retention_years",  # How long data is retained
        "authorized_uses",       # Authorized use cases
    ],
    "example_row": [
        "EMP001",
        "Example Company (Shanghai) Co., Ltd.",
        "2026-06-15",
        "2",
        "2026-06-15",
        "员工入职管理与人事档案管理",
        "5",
        "工资发放、社保缴纳、考勤管理、绩效评估",
    ],
}

SHEET_BANK = {
    "name": "Bank Info",
    "description": "Salary bank account information",
    "headers": [
        "employee_id",        # Link to Employee Info
        "bank_name",          # Bank name
        "bank_account",       # Account number
        "bank_account_name",  # Account holder name
        "bank_branch",        # Branch name
        "bank_swift_code",    # SWIFT/BIC code (if international)
        "bank_province",      # Province
        "bank_city",          # City
        "bank_attachment",    # Note: attach bank card photo separately
    ],
    "example_row": [
        "EMP001",
        "中国工商银行",
        "0000000000000000000",
        "张三",
        "上海浦东大道支行",
        "ICBKCNBJ",
        "上海",
        "上海市",
        "请在签署时上传银行卡照片附件",
    ],
}

SHEET_ID_DOCS = {
    "name": "ID Documents",
    "description": "Government ID document collection",
    "headers": [
        "employee_id",         # Link to Employee Info
        "id_card_front",       # Path or note: front image
        "id_card_back",        # Path or note: back image
        "passport_number",     # If applicable
        "passport_expiry",     # YYYY-MM-DD
        "work_permit_number",  # For foreign workers
        "work_permit_expiry",  # YYYY-MM-DD
        "visa_type",           # Work / Dependent / etc
        "visa_expiry",         # YYYY-MM-DD
        "drivers_license",     # License number (if collected)
        "id_photo",            # Note: attach recent photo
    ],
    "example_row": [
        "EMP001",
        "请上传身份证正面照片",
        "请上传身份证反面照片",
        "E12345678",
        "2028-06-15",
        "WPE2026001",
        "2027-06-15",
        "工作签证 (Z Visa)",
        "2027-06-15",
        "",
        "请上传一寸白底证件照",
    ],
}

SHEET_ATTACHMENTS = {
    "name": "Attachments",
    "description": "Additional file attachment references",
    "headers": [
        "employee_id",
        "document_type",       # 身份证 / 银行卡 / 学历证明 / 体检报告 / 照片
        "file_path",           # Path to the file
        "file_description",    # Description of the file
        "requires_signature",  # YES / NO
    ],
    "example_row": [
        "EMP001",
        "身份证",
        "attachments/EMP001_idcard_front.jpg",
        "身份证正面",
        "NO",
        "",
        "",
        "",
        "",
    ],
}

ALL_SHEETS: List[Dict[str, Any]] = [
    SHEET_EMPLOYEE,
    SHEET_CONTRACT,
    SHEET_NDA,
    SHEET_BANK,
    SHEET_ID_DOCS,
    SHEET_ATTACHMENTS,
]


def create_template(output_path: Path) -> None:
    """Create the master onboarding data template XLSX."""
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    for sheet_def in ALL_SHEETS:
        ws = wb.create_sheet(title=sheet_def["name"])

        # Row 1: Description
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sheet_def["headers"]))
        desc_cell = ws.cell(row=1, column=1, value=sheet_def["description"])
        desc_cell.font = Font(name="Calibri", italic=True, color="666666", size=10)

        # Row 2: Headers
        _styled_header(ws, sheet_def["headers"], row=2)

        # Row 3: Example data
        example = sheet_def["example_row"]
        for col_idx, val in enumerate(example, 1):
            cell = ws.cell(row=3, column=col_idx, value=val)
            cell.font = Font(name="Calibri", color="999999", size=10, italic=True)

        # Highlight employee_id column (column A) — all sheets link back to Employee Info
        if sheet_def["name"] != "Attachments":
            id_col = ws.cell(row=2, column=1)
            id_col.font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
            id_fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
            id_col.fill = id_fill

        # Freeze panes at row 3 (header + example visible)
        ws.freeze_panes = "A3"

        # Auto width
        _auto_width(ws)

        # Add data validation for employee_id — not empty
        if sheet_def["name"] != "Employee Info":
            from openpyxl.worksheet.datavalidation import DataValidation
            dv = DataValidation(
                type="custom",
                formula1=f"ISNUMBER(MATCH(A3, 'Employee Info'!A:A, 0))",
                allow_blank=True,
                showErrorMessage=True,
                errorTitle="Invalid Employee ID",
                error="This Employee ID must exist in the 'Employee Info' sheet.",
            )
            ws.add_data_validation(dv)
            # Apply to data rows (rows 4-1003 for template)
            for r in range(4, 1004):
                dv.add(ws.cell(row=r, column=1))

    wb.save(output_path)
    print(f"✅ Template created: {output_path}")
    print(f"   Sheets ({len(ALL_SHEETS)}):")
    for s in ALL_SHEETS:
        print(f"     - {s['name']}: {len(s['headers'])} columns")


def main() -> None:
    parser = argparse.ArgumentParser(description="Create onboarding data template XLSX")
    parser.add_argument(
        "--output", "-o",
        default=str(Path(__file__).parent / "onboarding_data_template.xlsx"),
        help="Output XLSX path (default: ./onboarding_data_template.xlsx)",
    )
    args = parser.parse_args()

    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    create_template(out)


if __name__ == "__main__":
    main()
