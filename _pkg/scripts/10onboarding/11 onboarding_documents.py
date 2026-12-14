#!/usr/bin/env python3
"""
Onboarding Document Generator.

Generates PDF documents from onboarding XLSX data for DocuSign template upload.
Documents generated per employee:
  1. 录用通知书 (Offer Letter)
  2. 保密协议 (NDA)
  3. 个人信息授权书 (Personal Info Authorization)
  4. 个人信息采集表 (Personal Info Collection Form)

Usage:
    python onboarding_documents.py --xlsx data.xlsx --output-dir ./docs
    python onboarding_documents.py --xlsx data.xlsx --output-dir ./docs --employee EMP001
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import os
import sys
import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# reportlab for PDF generation
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm, cm
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT, TA_JUSTIFY
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    PageBreak, HRFlowable, Image,
)
from reportlab.lib.colors import HexColor, black, grey

# Try loading XLSX data
try:
    import openpyxl
except ImportError:
    openpyxl = None


# ---------------------------------------------------------------------------
# Style definitions
# ---------------------------------------------------------------------------

styles = getSampleStyleSheet()

TITLE_STYLE = ParagraphStyle(
    "DocTitle",
    parent=styles["Title"],
    fontSize=18,
    leading=22,
    spaceAfter=6 * mm,
    alignment=TA_CENTER,
    textColor=HexColor("#1a1a2e"),
)

SUBTITLE_STYLE = ParagraphStyle(
    "DocSubtitle",
    parent=styles["Normal"],
    fontSize=10,
    leading=14,
    spaceAfter=4 * mm,
    alignment=TA_CENTER,
    textColor=HexColor("#555555"),
)

BODY_STYLE = ParagraphStyle(
    "DocBody",
    parent=styles["Normal"],
    fontSize=11,
    leading=16,
    spaceAfter=3 * mm,
    alignment=TA_JUSTIFY,
)

FIELD_STYLE = ParagraphStyle(
    "FieldValue",
    parent=styles["Normal"],
    fontSize=11,
    leading=16,
    spaceAfter=2 * mm,
    alignment=TA_LEFT,
    leftIndent=10 * mm,
    textColor=HexColor("#222222"),
)

LABEL_STYLE = ParagraphStyle(
    "FieldLabel",
    parent=styles["Normal"],
    fontSize=10,
    leading=14,
    spaceAfter=1 * mm,
    alignment=TA_LEFT,
    textColor=HexColor("#666666"),
)

SIGNATURE_LINE_STYLE = ParagraphStyle(
    "SignatureLine",
    parent=styles["Normal"],
    fontSize=11,
    leading=16,
    spaceAfter=1 * mm,
    alignment=TA_LEFT,
)

FOOTER_STYLE = ParagraphStyle(
    "DocFooter",
    parent=styles["Normal"],
    fontSize=8,
    leading=10,
    textColor=HexColor("#999999"),
    alignment=TA_CENTER,
)


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------

def load_xlsx_data(xlsx_path: Path) -> Dict[str, List[Dict[str, str]]]:
    """Load all sheets from the onboarding XLSX into dict of lists."""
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

        # Find header row (skip description row)
        header_row_idx = None
        for i, row in enumerate(rows):
            if row[0] and str(row[0]).strip() in (
                "employee_id", "employee_name", "position",
            ):
                header_row_idx = i
                break
        if header_row_idx is None:
            continue

        headers = [str(h).strip() if h else "" for h in rows[header_row_idx]]
        data_rows = []
        for row in rows[header_row_idx + 1 :]:
            if row[0] is None or str(row[0]).strip() == "":
                continue
            record = {}
            for col_idx, val in enumerate(row):
                if col_idx < len(headers) and headers[col_idx]:
                    record[headers[col_idx]] = str(val).strip() if val is not None else ""
            if record.get("employee_id"):
                data_rows.append(record)
        result[sheet_name] = data_rows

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
# Document builders
# ---------------------------------------------------------------------------

def build_offer_letter(doc: SimpleDocTemplate, emp: Dict[str, str],
                       contract: Dict[str, str]) -> None:
    """Build 录用通知书 (Offer Letter) pages."""
    story = []
    name = emp.get("employee_name", "__________")
    position = contract.get("position", "__________")
    start_date = contract.get("contract_start_date", "__________")
    salary = contract.get("base_salary", "__________")
    currency = contract.get("salary_currency", "CNY")
    location = contract.get("work_location", "__________")
    dept = contract.get("department", "__________")
    prob_months = contract.get("probation_months", "__________")
    schedule = contract.get("work_schedule", "__________")

    story.append(Paragraph("录用通知书", TITLE_STYLE))
    story.append(Paragraph("Offer Letter", SUBTITLE_STYLE))
    story.append(HRFlowable(width="100%", thickness=1, color=HexColor("#2F5496")))
    story.append(Spacer(1, 5 * mm))

    story.append(Paragraph(f"尊敬的 {name} 先生/女士：", BODY_STYLE))
    story.append(Spacer(1, 2 * mm))

    story.append(Paragraph(
        "感谢您对本公司的信任与支持。经过慎重考虑，我们非常高兴地通知您，"
        "您已被正式录用。具体录用信息如下：",
        BODY_STYLE,
    ))
    story.append(Spacer(1, 3 * mm))

    # Key details table
    detail_data = [
        ["职位 (Position)", position],
        ["部门 (Department)", dept],
        ["工作地点 (Location)", location],
        ["入职日期 (Start Date)", start_date],
        ["试用期 (Probation)", f"{prob_months} 个月"],
        ["月薪 (Monthly Salary)", f"{currency} {salary}"],
        ["工作时间 (Schedule)", schedule],
    ]
    detail_table = Table(
        [[Paragraph(f"<b>{k}</b>", FIELD_STYLE), Paragraph(v, FIELD_STYLE)]
         for k, v in detail_data],
        colWidths=[60 * mm, 100 * mm],
    )
    detail_table.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#CCCCCC")),
        ("BACKGROUND", (0, 0), (0, -1), HexColor("#F2F2F2")),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(detail_table)
    story.append(Spacer(1, 5 * mm))

    story.append(Paragraph(
        "请您于上述入职日期携带以下材料到人力资源部办理入职手续："
        "身份证原件、学历证明原件、一寸免冠照片2张、银行卡信息。",
        BODY_STYLE,
    ))
    story.append(Spacer(1, 3 * mm))

    story.append(Paragraph(
        "如您接受此录用通知，请在本通知书上签字确认并将扫描件回复至本公司。"
        "本录用通知自签署之日起生效。",
        BODY_STYLE,
    ))
    story.append(Spacer(1, 5 * mm))

    # Signature area
    today = datetime.date.today().strftime("%Y年%m月%d日")
    sig_data = [
        ["员工签字: ____________________", "", "日期: " + today],
    ]
    sig_table = Table(sig_data, colWidths=[80 * mm, 20 * mm, 60 * mm])
    sig_table.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("TOPPADDING", (0, 0), (-1, -1), 20),
    ]))
    story.append(sig_table)
    story.append(Spacer(1, 5 * mm))

    # Company stamp
    story.append(Paragraph("公司名称: Example Company", BODY_STYLE))
    story.append(Paragraph(f"日期: {today}", BODY_STYLE))

    doc.build(story)


def build_nda(doc: SimpleDocTemplate, emp: Dict[str, str],
              nda: Dict[str, str]) -> None:
    """Build 保密协议 (NDA) pages."""
    story = []
    name = emp.get("employee_name", "__________")
    company = nda.get("nda_company_name", "Example Company")
    nda_date = nda.get("nda_date", datetime.date.today().strftime("%Y-%m-%d"))
    period = nda.get("nda_disclosure_period", "2")

    story.append(Paragraph("保密协议", TITLE_STYLE))
    story.append(Paragraph("Non-Disclosure Agreement", SUBTITLE_STYLE))
    story.append(HRFlowable(width="100%", thickness=1, color=HexColor("#2F5496")))
    story.append(Spacer(1, 5 * mm))

    story.append(Paragraph(
        f"本保密协议（以下简称\"本协议\"）由以下双方于 {nda_date} 日签署：",
        BODY_STYLE,
    ))
    story.append(Spacer(1, 3 * mm))

    party_data = [
        ["甲方 (Disclosing Party):", company],
        ["地址:", "上海市浦东新区XX路XX号"],
        ["", ""],
        ["乙方 (Receiving Party):", name],
        ["身份证号:", emp.get("id_card_number", "__________")],
    ]
    party_table = Table(
        [[Paragraph(f"<b>{k}</b>", FIELD_STYLE), Paragraph(v, FIELD_STYLE)]
         for k, v in party_data],
        colWidths=[60 * mm, 100 * mm],
    )
    party_table.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.append(party_table)
    story.append(Spacer(1, 5 * mm))

    story.append(Paragraph("鉴于：", BODY_STYLE))
    story.append(Paragraph(
        "乙方因受雇于甲方，可能接触或知悉甲方的商业秘密和保密信息。"
        "为保护甲方的商业秘密和保密信息，双方经协商一致，签订本协议。",
        BODY_STYLE,
    ))
    story.append(Spacer(1, 3 * mm))

    story.append(Paragraph("第一条 保密信息的定义", BODY_STYLE))
    story.append(Paragraph(
        "本协议所称\"保密信息\"是指甲方或其关联公司拥有的、"
        "不为公众所知悉、能为甲方带来经济利益、具有实用性并经甲方采取保密措施的技术信息和经营信息，"
        "包括但不限于：技术资料、财务数据、客户信息、商业计划、人事信息等。",
        BODY_STYLE,
    ))

    story.append(Paragraph(f"第二条 保密期限", BODY_STYLE))
    story.append(Paragraph(
        f"本协议约定的保密义务期限为 {period} 年，自乙方签署本协议之日起计算。"
        "保密期限届满后，乙方仍需对甲方的核心商业秘密承担保密义务。",
        BODY_STYLE,
    ))

    story.append(Paragraph("第三条 乙方的保密义务", BODY_STYLE))
    story.append(Paragraph(
        "1. 乙方不得以任何方式泄露、披露、传授、转让给任何第三方；<br/>"
        "2. 乙方不得使用保密信息从事与甲方相竞争的业务；<br/>"
        "3. 乙方离职时应返还所有含有保密信息的文件和资料；<br/>"
        "4. 如乙方违反本协议，应赔偿甲方因此遭受的全部损失。",
        BODY_STYLE,
    ))

    story.append(Spacer(1, 5 * mm))
    story.append(Paragraph("双方确认已充分理解本协议内容并自愿签署：", BODY_STYLE))
    story.append(Spacer(1, 3 * mm))

    sig_data = [
        ["甲方: " + company, "", "乙方: " + name],
        ["签字: ________________", "", "签字: ________________"],
        [f"日期: {nda_date}", "", f"日期: {nda_date}"],
    ]
    sig_table = Table(sig_data, colWidths=[60 * mm, 20 * mm, 60 * mm])
    sig_table.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("TOPPADDING", (0, 0), (-1, -1), 10),
        ("SPAN", (0, 0), (0, 0)),
        ("SPAN", (2, 0), (2, 0)),
    ]))
    story.append(sig_table)

    doc.build(story)


def build_privacy_authorization(doc: SimpleDocTemplate, emp: Dict[str, str],
                                 nda: Dict[str, str]) -> None:
    """Build 个人信息授权书 (Personal Info Authorization) pages."""
    story = []
    name = emp.get("employee_name", "__________")
    id_card = emp.get("id_card_number", "__________")
    purpose = nda.get("privacy_purpose", "员工入职管理与人事档案管理")
    retention = nda.get("data_retention_years", "5")
    consent_date = nda.get("privacy_consent_date",
                           datetime.date.today().strftime("%Y-%m-%d"))

    story.append(Paragraph("个人信息授权书", TITLE_STYLE))
    story.append(Paragraph("Personal Information Authorization", SUBTITLE_STYLE))
    story.append(HRFlowable(width="100%", thickness=1, color=HexColor("#2F5496")))
    story.append(Spacer(1, 5 * mm))

    story.append(Paragraph(
        f"本人 {name}（身份证号：{id_card}），特此授权 {nda.get('nda_company_name', '本公司')}"
        "（以下简称\"公司\"）在雇佣关系存续期间及结束后，在以下范围内收集、使用、处理本人的个人信息：",
        BODY_STYLE,
    ))
    story.append(Spacer(1, 3 * mm))

    story.append(Paragraph("一、授权范围", BODY_STYLE))
    story.append(Paragraph(
        "1. 个人基本信息：姓名、性别、出生日期、身份证号、联系方式、住址；<br/>"
        "2. 教育背景：学历、学位、毕业院校、专业；<br/>"
        "3. 工作经历：以往工作单位、职位、工作年限；<br/>"
        "4. 银行信息：银行账号、开户行、户名（用于工资发放）；<br/>"
        "5. 证件信息：身份证、护照、工作许可证等复印件及影像资料；<br/>"
        "6. 紧急联系人信息。",
        BODY_STYLE,
    ))

    story.append(Spacer(1, 3 * mm))
    story.append(Paragraph("二、授权用途", BODY_STYLE))
    story.append(Paragraph(
        f"{purpose} 相关的一切合理用途，包括但不限于：办理入职手续、"
        "薪资发放、社保缴纳、税务申报、考勤管理、绩效评估、培训与发展、"
        "人事档案管理、法律合规要求等。",
        BODY_STYLE,
    ))

    story.append(Spacer(1, 3 * mm))
    story.append(Paragraph(f"三、数据保留期限", BODY_STYLE))
    story.append(Paragraph(
        f"公司将在雇佣关系存续期间及雇佣关系终止后 {retention} 年内保留本人的个人信息。"
        "超过保留期限后，公司将对个人信息进行删除或匿名化处理。",
        BODY_STYLE,
    ))

    story.append(Spacer(1, 3 * mm))
    story.append(Paragraph("四、本人声明", BODY_STYLE))
    story.append(Paragraph(
        "本人确认已充分了解上述授权内容，并保证所提供的个人信息真实、准确、完整。"
        "本人知晓有权随时撤回本授权，但撤回前已进行的处理仍然有效。",
        BODY_STYLE,
    ))

    story.append(Spacer(1, 5 * mm))
    sig_data = [
        ["员工签字: ____________________", "", "日期: " + consent_date],
    ]
    sig_table = Table(sig_data, colWidths=[80 * mm, 20 * mm, 60 * mm])
    sig_table.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("TOPPADDING", (0, 0), (-1, -1), 15),
    ]))
    story.append(sig_table)

    doc.build(story)


def build_info_collection_form(doc: SimpleDocTemplate, emp: Dict[str, str],
                                contract: Dict[str, str]) -> None:
    """Build 个人信息采集表 (Personal Info Collection Form) pages."""
    story = []

    story.append(Paragraph("个人信息采集表", TITLE_STYLE))
    story.append(Paragraph("Personal Information Collection Form", SUBTITLE_STYLE))
    story.append(HRFlowable(width="100%", thickness=1, color=HexColor("#2F5496")))
    story.append(Spacer(1, 5 * mm))

    # Build a comprehensive form
    fields = [
        ("基本信息 Basic Information", [
            ("employee_name", "姓名", emp.get("employee_name", "")),
            ("gender", "性别", emp.get("gender", "")),
            ("date_of_birth", "出生日期", emp.get("date_of_birth", "")),
            ("phone", "手机号码", emp.get("phone", "")),
            ("email", "电子邮箱", emp.get("employee_email", "")),
            ("address", "家庭住址", emp.get("address", "")),
            ("id_card_number", "身份证号", emp.get("id_card_number", "")),
            ("nationality", "国籍", emp.get("nationality", "")),
            ("marital_status", "婚姻状况", emp.get("marital_status", "")),
        ]),
        ("教育背景 Education", [
            ("highest_education", "最高学历", emp.get("highest_education", "")),
            ("graduate_school", "毕业院校", emp.get("graduate_school", "")),
            ("graduate_major", "专业", emp.get("graduate_major", "")),
        ]),
        ("入职信息 Employment", [
            ("position", "职位", contract.get("position", "")),
            ("department", "部门", contract.get("department", "")),
            ("contract_start_date", "合同开始日期", contract.get("contract_start_date", "")),
            ("work_location", "工作地点", contract.get("work_location", "")),
        ]),
        ("紧急联系人 Emergency Contact", [
            ("emergency_contact", "联系人姓名", emp.get("emergency_contact", "")),
            ("emergency_phone", "联系电话", emp.get("emergency_phone", "")),
            ("emergency_relation", "关系", emp.get("emergency_relation", "")),
        ]),
    ]

    for section_title, section_fields in fields:
        story.append(Paragraph(f"<b>{section_title}</b>", BODY_STYLE))
        story.append(Spacer(1, 2 * mm))

        form_data = []
        for _field_id, label, value in section_fields:
            display = value if value else "____________________"
            form_data.append([label, display])

        form_table = Table(
            [[Paragraph(f"<b>{k}</b>", LABEL_STYLE),
              Paragraph(v, FIELD_STYLE)]
             for k, v in form_data],
            colWidths=[50 * mm, 100 * mm],
        )
        form_table.setStyle(TableStyle([
            ("ALIGN", (0, 0), (-1, -1), "LEFT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#CCCCCC")),
            ("BACKGROUND", (0, 0), (0, -1), HexColor("#F9F9F9")),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(form_table)
        story.append(Spacer(1, 4 * mm))

    story.append(Spacer(1, 3 * mm))
    today = datetime.date.today().strftime("%Y年%m月%d日")
    story.append(Paragraph(
        f"本人确认以上信息真实准确。    员工签字: ________________    日期: {today}",
        BODY_STYLE,
    ))

    doc.build(story)


def build_bank_info(doc: SimpleDocTemplate, emp: Dict[str, str],
                    nda: Dict[str, str]) -> None:
    """Build 银行账户信息采集 (Bank Account Info Collection) pages."""
    story = []

    story.append(Paragraph("银行账户信息采集", TITLE_STYLE))
    story.append(Paragraph("Bank Account Information Collection", SUBTITLE_STYLE))
    story.append(HRFlowable(width="100%", thickness=1, color=HexColor("#2F5496")))
    story.append(Spacer(1, 5 * mm))

    story.append(Paragraph(
        "请填写本人的银行账户信息，用于薪资发放。",
        BODY_STYLE,
    ))
    story.append(Spacer(1, 5 * mm))

    name = emp.get("employee_name", "__________")
    fields = [
        ("employee_name", "员工姓名", name),
        ("bank_name", "银行名称", emp.get("bank_name", "")),
        ("bank_account", "银行账号", emp.get("bank_account", "")),
        ("bank_account_name", "账户名称", emp.get("bank_account_name", name)),
        ("bank_branch", "开户行支行", emp.get("bank_branch", "")),
    ]

    form_data = []
    for _fid, label, value in fields:
        display = value if value else "____________________"
        form_data.append([label, display])

    form_table = Table(
        [[Paragraph(f"<b>{k}</b>", LABEL_STYLE),
          Paragraph(v, FIELD_STYLE)]
         for k, v in form_data],
        colWidths=[50 * mm, 100 * mm],
    )
    form_table.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#CCCCCC")),
        ("BACKGROUND", (0, 0), (0, -1), HexColor("#F9F9F9")),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.append(form_table)
    story.append(Spacer(1, 5 * mm))

    story.append(Paragraph(
        f"本人确认以上银行账户信息准确无误，并授权公司将薪资发放至上述账户。"
        f"    员工签字: ________________    日期: {datetime.date.today().strftime('%Y年%m月%d日')}",
        BODY_STYLE,
    ))

    doc.build(story)


def build_id_documents(doc: SimpleDocTemplate, emp: Dict[str, str],
                       nda: Dict[str, str]) -> None:
    """Build 证件信息采集 (ID Documents Collection) pages."""
    story = []

    story.append(Paragraph("证件信息采集", TITLE_STYLE))
    story.append(Paragraph("Identification Documents Collection", SUBTITLE_STYLE))
    story.append(HRFlowable(width="100%", thickness=1, color=HexColor("#2F5496")))
    story.append(Spacer(1, 5 * mm))

    story.append(Paragraph(
        "请如实填写以下证件信息，用于入职登记与合规审查。",
        BODY_STYLE,
    ))
    story.append(Spacer(1, 5 * mm))

    name = emp.get("employee_name", "__________")
    fields = [
        ("employee_name", "员工姓名", name),
        ("id_card_type", "证件类型", emp.get("id_card_type", "居民身份证")),
        ("id_card_number", "证件号码", emp.get("id_card_number", "")),
        ("id_card_expiry", "证件有效期至", emp.get("id_card_expiry", "")),
        ("passport_number", "护照号码", emp.get("passport_number", "")),
        ("passport_expiry", "护照有效期至", emp.get("passport_expiry", "")),
        ("work_permit_number", "工作许可证号码", emp.get("work_permit_number", "")),
        ("visa_type", "签证类型", emp.get("visa_type", "")),
    ]

    form_data = []
    for _fid, label, value in fields:
        display = value if value else "____________________"
        form_data.append([label, display])

    form_table = Table(
        [[Paragraph(f"<b>{k}</b>", LABEL_STYLE),
          Paragraph(v, FIELD_STYLE)]
         for k, v in form_data],
        colWidths=[50 * mm, 100 * mm],
    )
    form_table.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#CCCCCC")),
        ("BACKGROUND", (0, 0), (0, -1), HexColor("#F9F9F9")),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.append(form_table)
    story.append(Spacer(1, 5 * mm))

    story.append(Paragraph(
        f"本人确认以上证件信息真实有效。    员工签字: ________________    日期: {datetime.date.today().strftime('%Y年%m月%d日')}",
        BODY_STYLE,
    ))

    doc.build(story)


# ---------------------------------------------------------------------------
# Main orchestrator
# ---------------------------------------------------------------------------

DOCUMENT_BUILDERS: Dict[str, Tuple[str, Any]] = {
    "offer_letter": ("录用通知书", build_offer_letter),
    "nda": ("保密协议", build_nda),
    "privacy_authorization": ("个人信息授权书", build_privacy_authorization),
    "info_collection_form": ("个人信息采集表", build_info_collection_form),
    "bank_info": ("银行账户信息采集", build_bank_info),
    "id_documents": ("证件信息采集", build_id_documents),
}


def generate_employee_documents(
    sheets: Dict[str, List[Dict[str, str]]],
    employee_id: str,
    output_dir: Path,
    doc_types: Optional[List[str]] = None,
) -> Dict[str, Path]:
    """Generate all documents for one employee.

    Returns:
        Dict mapping document type to output file path.
    """
    emp_data = get_employee_data(sheets, employee_id)
    if not emp_data:
        print(f"  ⚠ Employee {employee_id} not found in XLSX data")
        return {}

    emp = emp_data.get("Employee Info", {})
    contract = emp_data.get("Contract Info", {})
    nda_data = emp_data.get("NDA & Authorization", {})

    if not emp:
        print(f"  ⚠ Employee Info not found for {employee_id}")
        return {}

    name_slug = emp.get("employee_name", employee_id).replace(" ", "_")
    emp_dir = output_dir / f"{employee_id}_{name_slug}"
    emp_dir.mkdir(parents=True, exist_ok=True)

    doc_types_to_build = doc_types or list(DOCUMENT_BUILDERS.keys())
    results: Dict[str, Path] = {}

    for doc_key in doc_types_to_build:
        if doc_key not in DOCUMENT_BUILDERS:
            continue
        doc_name, builder = DOCUMENT_BUILDERS[doc_key]
        filename = f"{doc_key}_{employee_id}.pdf"
        filepath = emp_dir / filename

        # Build PDF
        doc = SimpleDocTemplate(
            str(filepath),
            pagesize=A4,
            topMargin=20 * mm,
            bottomMargin=20 * mm,
            leftMargin=20 * mm,
            rightMargin=20 * mm,
        )
        builder(doc, emp, contract if doc_key in ("offer_letter", "info_collection_form") else nda_data)

        results[doc_key] = filepath
        print(f"  ✓ {doc_name}: {filepath}")

    return results


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate onboarding PDF documents")
    parser.add_argument("--xlsx", "-x", required=True, type=Path,
                        help="Path to onboarding data XLSX")
    parser.add_argument("--output-dir", "-o", type=Path, default=Path("./generated_docs"),
                        help="Output directory for generated documents")
    parser.add_argument("--employee", "-e", type=str, default=None,
                        help="Generate for specific employee ID only")
    parser.add_argument("--doc-types", "-t", type=str, nargs="+",
                        choices=list(DOCUMENT_BUILDERS.keys()),
                        default=list(DOCUMENT_BUILDERS.keys()),
                        help="Document types to generate (default: all)")
    args = parser.parse_args()

    if not args.xlsx.exists():
        print(f"ERROR: XLSX not found: {args.xlsx}")
        sys.exit(1)

    print(f"Loading data from: {args.xlsx}")
    sheets = load_xlsx_data(args.xlsx)

    total_employees = 0
    for sheet_name, rows in sheets.items():
        if sheet_name == "Employee Info":
            total_employees = len(rows)
            break

    if total_employees == 0:
        print("ERROR: No employees found in Employee Info sheet")
        sys.exit(1)

    print(f"Found {total_employees} employee(s)")

    if args.employee:
        employee_ids = [args.employee]
    else:
        # Collect all employee IDs from Employee Info sheet
        emp_sheet = sheets.get("Employee Info", [])
        employee_ids = [r["employee_id"] for r in emp_sheet if r.get("employee_id")]

    print(f"Generating documents for {len(employee_ids)} employee(s)...")
    for eid in employee_ids:
        print(f"\n  Employee: {eid}")
        results = generate_employee_documents(sheets, eid, args.output_dir, args.doc_types)
        if results:
            print(f"  → {len(results)} document(s) generated for {eid}")

    print(f"\n✅ Done. Documents in: {args.output_dir.resolve()}")


if __name__ == "__main__":
    main()
