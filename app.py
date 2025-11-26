import os
import traceback
import base64

import pandas as pd
import streamlit as st

from email.message import EmailMessage

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate,
    Table,
    TableStyle,
    Paragraph,
    Spacer,
    Image,
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# ===== Gmail API Imports =====
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from google.auth.transport.requests import Request

# ==========================
# CONFIG SECTION
# ==========================

LOGO_PATH = "apex_logo.png"

# Gmail API Scope
SCOPES = ["https://www.googleapis.com/auth/gmail.send"]

SENDER_EMAIL = "muthu@apexseekers.in"  # Gmail API does not need password

EMAIL_SUBJECT_TEMPLATE = "Payslip for {month} - {name}"
EMAIL_BODY_TEMPLATE = """Dear {name},

Please find attached your salary payslip for the month of {month}.

This is a computer-generated pay slip and does not require a signature or any company seal.

Regards,
HR Team
Apex Seekers Edtech Private Limited
"""

COLUMN_MAP = {
    "emp_id": "EMP_ID",
    "name": "NAME",
    "designation": "DESIGNATION",
    "department": "DEPARTMENT",
    "doj": "DOJ (Date of Joining)",
    "location": "LOCATION",
    "uan": "UAN",
    "pan": "PAN",
    "esic_no": "ESIC",
    "bank_ac_no": "BANK_AC_NO",
    "paid_days": "PAID_DAYS",
    "lop_days": "LOP_DAYS",
    "leave_taken": "LEAVE_TAKEN",
    "bal_leave": "BAL_LEAVE",

    "basic_fixed": "BASIC_FIXED",
    "basic_earned": "BASIC_EARNED",
    "hra_fixed": "HRA_FIXED",
    "hra_earned": "HRA_EARNED",
    "conv_fixed": "CONVEYANCE_FIXED",
    "conv_earned": "CONVEYANCE_EARNED",
    "medical_fixed": "MEDICAL_FIXED",
    "medical_earned": "MEDICAL_EARNED",
    "lta_fixed": "LTA_FIXED",
    "lta_earned": "LTA_EARNED",
    "special_fixed": "SPECIAL_FIXED",
    "special_earned": "SPECIAL_EARNED",

    "pf_amount": "PF_AMOUNT",
    "esic_ded": "ESIC_DED",
    "prof_tax": "PROF_TAX",
    "other_ded": "OTHER_DED",

    "gross_total": "GROSS_TOTAL",
    "deduction_total": "DEDUCTION_TOTAL",
    "net_pay": "NET_PAY",
    "net_pay_words": "NET_PAY_IN_WORDS",

    "email": "EMAIL",
}

# ==========================
# Fonts
# ==========================

# Make sure these TTF files exist in the same folder as app.py
pdfmetrics.registerFont(TTFont("Calibri", "calibri.ttf"))
pdfmetrics.registerFont(TTFont("calibri-bold", "calibrib.ttf"))

# ==========================
# Gmail API Helper
# ==========================

def gmail_service():
    creds = None
    if os.path.exists("token.json"):
        creds = Credentials.from_authorized_user_file("token.json", SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(
                "credentials.json", SCOPES
            )
            creds = flow.run_local_server(port=0)

        with open("token.json", "w") as token:
            token.write(creds.to_json())

    return build("gmail", "v1", credentials=creds)


def send_email_with_attachment(to_email, subject, body_text, attachment_path):
    service = gmail_service()

    msg = EmailMessage()
    msg["To"] = to_email
    msg["From"] = SENDER_EMAIL
    msg["Subject"] = subject
    msg.set_content(body_text)

    # Attach PDF
    with open(attachment_path, "rb") as f:
        file_data = f.read()
        file_name = os.path.basename(attachment_path)

    msg.add_attachment(
        file_data,
        maintype="application",
        subtype="pdf",
        filename=file_name,
    )

    encoded_message = base64.urlsafe_b64encode(msg.as_bytes()).decode()

    send_body = {"raw": encoded_message}

    sent = service.users().messages().send(
        userId="me",
        body=send_body
    ).execute()

    print(f"[INFO] Email sent to {to_email} with attachment {file_name}")


# ==========================
# Excel Helper
# ==========================

def safe_get(row, col_name, default=""):
    try:
        val = row[col_name]
        return "" if pd.isna(val) else val
    except KeyError:
        return default


# ==========================
# PDF Generator
# ==========================

def create_payslip_pdf(employee_data: dict, output_path: str, month_label: str):
    # Ensure output directory exists
    if not os.path.exists(os.path.dirname(output_path)):
        os.makedirs(os.path.dirname(output_path), exist_ok=True)

    # Page border
    def draw_border(canvas, doc_obj):
        canvas.setLineWidth(1)
        margin = 8 * mm
        w, h = A4
        canvas.rect(margin, margin, w - 2 * margin, h - 2 * margin)

    # Portrait A4
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        leftMargin=16 * mm,
        rightMargin=16 * mm,
        topMargin=20 * mm,
        bottomMargin=18 * mm,
    )

    styles = getSampleStyleSheet()

    style_normal = ParagraphStyle(
        "normal10",
        parent=styles["Normal"],
        fontName="Calibri",
        fontSize=10,
        leading=12,
    )
    style_bold = ParagraphStyle(
        "bold10",
        parent=style_normal,
        fontName="calibri-bold",
    )
    style_header = ParagraphStyle(
        "header",
        parent=style_normal,
        fontName="calibri-bold",
        fontSize=14,
        leading=14,
        alignment=1,  # centered
    )
    style_footer = ParagraphStyle(
        "footer",
        parent=style_normal,
        alignment=1,
        fontSize=9,
        leading=11,
    )

    elements = []

    # HEADER WITH LOGO
    if os.path.exists(LOGO_PATH):
        logo = Image(LOGO_PATH, width=30 * mm, height=22 * mm)
    else:
        logo = Spacer(30 * mm, 22 * mm)

    header_text = Paragraph(
        "Apex seekers edtech private limited<br/>"
        "Guna Complex, NewNo.443 &amp; 445, Old No 304 &amp; 305,<br/>"
        "1st Floor, Anna Salai, Teynampet, Chennai - 600 018.<br/>"
        f"(PAYSLIP FOR THE MONTH OF {month_label})",
        style_header,
    )

    header_table = Table(
        [[logo, header_text]],
        colWidths=[32 * mm, doc.width - 32 * mm],
    )
    header_table.setStyle(
        TableStyle(
            [
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]
        )
    )
    elements.append(header_table)
    elements.append(Spacer(1, 8))

    # EMPLOYEE DETAILS
    emp_details_data = [
        ["EMP id", employee_data.get("emp_id", ""), "Name", employee_data.get("name", "")],
        ["Designation", employee_data.get("designation", ""), "Department", employee_data.get("department", "")],
        ["Date of joining", employee_data.get("doj", ""), "Location", employee_data.get("location", "")],
        ["UAN no", employee_data.get("uan", ""), "PAN no", employee_data.get("pan", "")],
        ["ESIC no", employee_data.get("esic_no", ""), "Bank a/c no", employee_data.get("bank_ac_no", "")],
        ["Paid days", employee_data.get("paid_days", ""), "Lop days", employee_data.get("lop_days", "")],
        ["Leave taken", employee_data.get("leave_taken", ""), "Bal leave", employee_data.get("bal_leave", "")],
    ]

    emp_table = Table(
        emp_details_data,
        colWidths=[35 * mm, 55 * mm, 35 * mm, 55 * mm],
    )
    emp_table.setStyle(
        TableStyle(
            [
                ("BOX", (0, 0), (-1, -1), 0.7, colors.black),
                ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.white),
                ("FONT", (0, 0), (-1, -1), "Calibri", 11),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]
        )
    )
    elements.append(emp_table)
    elements.append(Spacer(1, 6))

    # EARNINGS vs DEDUCTIONS
    table_data = [
        ["EARNINGS", "Fixed", "Earned", "DEDUCTIONS", "Amount"],
        [
            "BASIC",
            employee_data.get("basic_fixed", ""),
            employee_data.get("basic_earned", ""),
            "PF AMOUNT",
            employee_data.get("pf_amount", ""),
        ],
        [
            "HRA",
            employee_data.get("hra_fixed", ""),
            employee_data.get("hra_earned", ""),
            "ESIC",
            employee_data.get("esic_ded", ""),
        ],
        [
            "CONVEYANCE ALLOWANCE",
            employee_data.get("conv_fixed", ""),
            employee_data.get("conv_earned", ""),
            "PROFESSIONAL TAX",
            employee_data.get("prof_tax", ""),
        ],
        [
            "MEDICAL REIMBURSE",
            employee_data.get("medical_fixed", ""),
            employee_data.get("medical_earned", ""),
            "OTHER DEDUCTION",
            employee_data.get("other_ded", ""),
        ],
        [
            "LEAVE TRAVEL ALLOWANCE",
            employee_data.get("lta_fixed", ""),
            employee_data.get("lta_earned", ""),
            "",
            "",
        ],
        [
            "SPECIAL ALLOWANCE",
            employee_data.get("special_fixed", ""),
            employee_data.get("special_earned", ""),
            "",
            "",
        ],
        ["INCENTIVE", "", "", "", ""],
        ["CLAIM", "", "", "", ""],
        ["ON DUTY", "", "", "", ""],
        ["OTHER EARNINGS", "", "", "", ""],
    ]

    earnings_col_widths = [
        60 * mm,
        25 * mm,
        25 * mm,
        45 * mm,
        25 * mm,
    ]

    earnings_table = Table(
        table_data,
        colWidths=earnings_col_widths,
    )
    earnings_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.white),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
                ("FONT", (0, 0), (-1, 0), "calibri-bold", 11),

                ("FONT", (0, 1), (-1, -1), "Calibri", 11),

                ("ALIGN", (0, 0), (-1, 0), "CENTER"),
                ("ALIGN", (0, 1), (0, -1), "LEFT"),
                ("ALIGN", (3, 1), (3, -1), "LEFT"),
                ("ALIGN", (1, 1), (2, -1), "CENTER"),
                ("ALIGN", (4, 1), (4, -1), "CENTER"),

                ("BOX", (0, 0), (-1, -1), 0.7, colors.black),
                ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.white),

                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),

                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ]
        )
    )

    elements.append(earnings_table)
    elements.append(Spacer(1, 4))

    # TOTALS
    totals_data = [
        [
            "GROSS TOTAL",
            "",
            employee_data.get("gross_total", ""),
            "DEDUCTION TOTAL",
            employee_data.get("deduction_total", ""),
        ]
    ]

    totals_table = Table(
        totals_data,
        colWidths=earnings_col_widths,
    )
    totals_table.setStyle(
        TableStyle(
            [
                ("BOX", (0, 0), (-1, -1), 0.7, colors.black),
                ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.white),

                ("BACKGROUND", (0, 0), (-1, 0), colors.white),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
                ("FONT", (0, 0), (-1, 0), "calibri-bold", 11),

                ("ALIGN", (0, 0), (0, 0), "LEFT"),
                ("ALIGN", (2, 0), (2, 0), "CENTER"),
                ("ALIGN", (3, 0), (3, 0), "LEFT"),
                ("ALIGN", (4, 0), (4, 0), "CENTER"),

                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]
        )
    )
    elements.append(totals_table)
    elements.append(Spacer(1, 10))

    # NET PAY
    net_pay = employee_data.get("net_pay", "")
    net_pay_words = employee_data.get("net_pay_words", "")

    net_table = Table(
        [["NET PAY", net_pay]],
        colWidths=[40 * mm, doc.width - 40 * mm],
    )
    net_table.setStyle(
        TableStyle(
            [
                ("FONT", (0, 0), (0, 0), "calibri-bold", 11),
                ("FONT", (1, 0), (1, 0), "calibri-bold", 11),
                ("ALIGN", (0, 0), (0, 0), "LEFT"),
                ("ALIGN", (1, 0), (1, 0), "LEFT"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]
        )
    )
    elements.append(net_table)
    elements.append(Spacer(1, 4))

    in_words_para = Paragraph(f"In Words : {net_pay_words}", style_normal)
    elements.append(in_words_para)
    elements.append(Spacer(1, 16))

    footer_text = (
        "This is a computer-generated pay slip and does not require a signature or any company seal."
    )
    elements.append(Paragraph(footer_text, style_footer))

    # Build document with page border
    doc.build(elements, onFirstPage=draw_border, onLaterPages=draw_border)


# ==========================
# CORE PROCESSING FUNCTION
# ==========================

def process_and_send_payslips_from_df(df, month_label, output_dir, send_emails=False, progress_callback=None, log_callback=None):
    missing = [real for real in COLUMN_MAP.values() if real not in df.columns]
    if missing:
        raise ValueError(f"Missing columns in Excel: {missing}")

    total_rows = len(df)
    for idx, row in df.iterrows():
        try:
            emp_data = {key: safe_get(row, col) for key, col in COLUMN_MAP.items()}

            emp_id = str(emp_data["emp_id"])
            name = str(emp_data["name"])
            sanitized_name = "".join(c for c in name if c.isalnum() or c in (" ", "_")).replace(" ", "_")

            filename = f"Payslip_{month_label.replace(' ', '_')}_{emp_id}_{sanitized_name}.pdf"
            save_path = os.path.join(output_dir, filename)

            msg = f"Creating payslip PDF for {name}..."
            print(msg)
            if log_callback:
                log_callback(msg)

            create_payslip_pdf(emp_data, save_path, month_label)

            if send_emails:
                to_email = emp_data["email"]
                subject = EMAIL_SUBJECT_TEMPLATE.format(month=month_label, name=name)
                body = EMAIL_BODY_TEMPLATE.format(month=month_label, name=name)

                msg = f"Sending email to {to_email}..."
                print(msg)
                if log_callback:
                    log_callback(msg)

                send_email_with_attachment(to_email, subject, body, save_path)

        except Exception as e:
            err_msg = f"[ERROR] Failed for row {idx + 1} ({emp_data.get('name', 'unknown')}): {e}"
            print(err_msg)
            traceback.print_exc()
            if log_callback:
                log_callback(err_msg)

        if progress_callback:
            progress_callback((idx + 1) / total_rows)


# ==========================
# STREAMLIT UI
# ==========================

def main():
    st.set_page_config(page_title="Apex Payslip Generator", layout="centered")

    st.title("📄 Apex Payslip Generator & Email Sender")

    st.markdown(
        """
Upload the **Apex_salary.xlsx** file for the month, choose the month and year,
and generate payslip PDFs. Optionally, you can also send them via Gmail.
        """
    )

    uploaded_file = st.file_uploader("Upload Apex_salary.xlsx", type=["xlsx"])

    # Month & Year inputs
    col1, col2 = st.columns(2)
    month = col1.selectbox(
        "Payslip Month",
        [
            "JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE",
            "JULY", "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER",
        ],
        index=9,  # default OCTOBER
    )
    year = col2.number_input("Year", min_value=2000, max_value=2100, value=2025, step=1)
    month_label = f"{month} {int(year)}"

    output_dir = st.text_input("Output directory for PDFs", value="payslips")

    send_emails = st.checkbox(
        "Send emails via Gmail after generating PDFs",
        value=False,
        help="Uses Gmail API with credentials.json and token.json",
    )

    st.markdown("---")
    log_area = st.empty()
    progress_bar = st.progress(0)
    status_text = st.empty()

    if st.button("🚀 Generate Payslips"):
        if not uploaded_file:
            st.error("Please upload an Excel file first.")
            return

        try:
            df = pd.read_excel(uploaded_file)

            # Logging helpers
            logs = []

            def log_callback(msg):
                logs.append(msg)
                log_area.text("\n".join(logs[-15:]))  # show last 15 lines

            def progress_callback(fraction):
                progress_bar.progress(fraction)
                status_text.text(f"Processing... {int(fraction * 100)}%")

            st.info(f"Starting processing for **{month_label}**...")
            process_and_send_payslips_from_df(
                df=df,
                month_label=month_label,
                output_dir=output_dir,
                send_emails=send_emails,
                progress_callback=progress_callback,
                log_callback=log_callback,
            )

            status_text.text("✅ Completed")
            st.success("All payslips processed successfully.")

            if not send_emails:
                st.info("PDFs generated only (emails were not sent).")
            else:
                st.info("PDFs generated and emails sent.")

        except Exception as e:
            st.error(f"Something went wrong: {e}")
            traceback.print_exc()


if __name__ == "__main__":
    main()
