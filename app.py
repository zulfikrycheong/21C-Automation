import base64
from datetime import datetime
import html
import io
import json
import os
import re
import sqlite3
import repo_sync

import docx
from google.oauth2.service_account import Credentials
import gspread
import pypdfium2 as pdfium
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
import streamlit as st
import streamlit.components.v1 as components

try:
    import pytesseract
except ImportError:
    pytesseract = None

st.set_page_config(
    page_title="ChambersOS | Practice Operations",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500;600&display=swap');

        :root {
            --accent: #b8963e;
            --accent-hover: #caa64c;
            --accent-soft: rgba(184, 150, 62, 0.12);
            --border-subtle: rgba(128, 128, 128, 0.22);
            --border-strong: rgba(128, 128, 128, 0.38);
            --text-muted: rgba(128, 128, 128, 0.9);
        }

        html, body, [class*="css"] {
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        }

        [data-testid="stDecoration"] {
            display: none !important;
        }

        header[data-testid="stHeader"] {
            background: transparent !important;
        }

        .block-container {
            padding-top: 1.8rem !important;
            padding-bottom: 3rem !important;
            max-width: 1280px !important;
        }

        .topbar-wrap {
            display: flex;
            align-items: center;
            gap: 1.15rem;
            padding-bottom: 1.15rem;
            border-bottom: 1px solid var(--border-subtle);
            margin-bottom: 1.25rem;
        }

        .logo-badge {
            display: flex;
            align-items: center;
            justify-content: center;
            background: #ffffff;
            border: 1px solid rgba(128, 128, 128, 0.2);
            border-radius: 8px;
            padding: 6px 12px;
            flex-shrink: 0;
        }

        .logo-badge img {
            height: 30px;
            width: auto;
            display: block;
        }

        .brand-eyebrow {
            font-family: 'JetBrains Mono', monospace;
            font-size: 0.68rem;
            font-weight: 500;
            letter-spacing: 0.12em;
            text-transform: uppercase;
            color: var(--accent);
            margin-bottom: 2px;
        }

        .suite-title {
            font-size: 1.45rem;
            font-weight: 700;
            letter-spacing: -0.025em;
            margin: 0;
            line-height: 1.2;
            color: var(--text-color);
        }

        .suite-subtitle {
            font-size: 0.84rem;
            color: var(--text-muted);
            margin-top: 2px;
        }

        .section-eyebrow {
            font-family: 'JetBrains Mono', monospace;
            font-size: 0.68rem;
            font-weight: 500;
            letter-spacing: 0.11em;
            text-transform: uppercase;
            color: var(--text-muted);
            margin-bottom: 0.3rem;
        }

        .section-lead {
            font-size: 0.88rem;
            color: var(--text-muted);
            margin-bottom: 1rem;
        }

        .stTabs [data-baseweb="tab-list"] {
            gap: 24px;
            border-bottom: 1px solid var(--border-subtle);
            padding-bottom: 0px;
            background: transparent !important;
        }

        .stTabs [data-baseweb="tab-highlight"] {
            display: none !important;
        }

        .stTabs [data-baseweb="tab"] {
            height: 42px;
            white-space: nowrap !important;
            border-radius: 0px !important;
            padding: 8px 2px !important;
            font-weight: 500;
            font-size: 0.88rem;
            color: var(--text-muted) !important;
            border: none !important;
            border-bottom: 2px solid transparent !important;
            background: transparent !important;
            outline: none !important;
            box-shadow: none !important;
            transition: color 0.15s ease, border-color 0.15s ease;
        }

        .stTabs [data-baseweb="tab"]:hover {
            color: var(--text-color) !important;
        }

        .stTabs [data-baseweb="tab"]:focus,
        .stTabs [data-baseweb="tab"]:focus-visible,
        .stTabs [data-baseweb="tab"]:active {
            outline: none !important;
            box-shadow: none !important;
            border-top: none !important;
            border-left: none !important;
            border-right: none !important;
        }

        .stTabs [aria-selected="true"] {
            color: var(--text-color) !important;
            font-weight: 600 !important;
            border-bottom: 2px solid var(--accent) !important;
        }

        [data-testid="stFileUploaderDropzone"] {
            padding: 1.5rem !important;
            border-radius: 8px !important;
            background-color: var(--secondary-background-color) !important;
            border: 1px dashed var(--border-strong) !important;
            transition: border-color 0.15s ease;
        }

        [data-testid="stFileUploaderDropzone"]:hover {
            border-color: var(--accent) !important;
        }

        .stButton > button,
        .stDownloadButton > button,
        .stFormSubmitButton > button {
            border-radius: 6px !important;
            font-size: 0.85rem !important;
            font-weight: 500 !important;
            padding: 0.5rem 0.95rem !important;
            border: 1px solid var(--border-strong) !important;
            background-color: var(--secondary-background-color) !important;
            color: var(--text-color) !important;
            box-shadow: none !important;
            transition: border-color 0.15s ease, color 0.15s ease, background-color 0.15s ease !important;
        }

        .stButton > button:hover,
        .stDownloadButton > button:hover,
        .stFormSubmitButton > button:hover {
            border-color: var(--accent) !important;
            color: var(--accent) !important;
        }

        .stButton > button[kind="primary"],
        .stDownloadButton > button[kind="primary"],
        button[data-testid="stBaseButton-primary"],
        button[data-testid="baseButton-primary"] {
            background-color: var(--accent) !important;
            border-color: var(--accent) !important;
            color: #ffffff !important;
            font-weight: 600 !important;
        }

        .stButton > button[kind="primary"]:hover,
        .stDownloadButton > button[kind="primary"]:hover,
        button[data-testid="stBaseButton-primary"]:hover,
        button[data-testid="baseButton-primary"]:hover {
            background-color: var(--accent-hover) !important;
            border-color: var(--accent-hover) !important;
            color: #ffffff !important;
        }

        .stButton > button:focus,
        .stDownloadButton > button:focus,
        .stFormSubmitButton > button:focus {
            outline: none !important;
            box-shadow: none !important;
        }

        [data-testid="stExpander"] {
            background-color: var(--secondary-background-color) !important;
            border: 1px solid var(--border-subtle) !important;
            border-radius: 8px !important;
        }

        [data-testid="stMetric"] {
            background-color: var(--secondary-background-color);
            border: 1px solid var(--border-subtle);
            border-radius: 8px;
            padding: 0.85rem 1.05rem;
        }

        [data-testid="stMetricLabel"] {
            font-family: 'JetBrains Mono', monospace !important;
            font-size: 0.68rem !important;
            text-transform: uppercase !important;
            letter-spacing: 0.09em !important;
            color: var(--text-muted) !important;
        }

        [data-testid="stMetricValue"] {
            font-family: 'JetBrains Mono', monospace !important;
            font-size: 1.4rem !important;
            font-weight: 600 !important;
        }

        .matter-brief {
            background: var(--secondary-background-color);
            border: 1px solid var(--border-subtle);
            border-radius: 8px;
            padding: 1.1rem 1.25rem;
            margin-bottom: 1rem;
        }

        .matter-brief-top {
            display: flex;
            justify-content: space-between;
            align-items: baseline;
            padding-bottom: 0.8rem;
            margin-bottom: 0.8rem;
            border-bottom: 1px solid var(--border-subtle);
        }

        .matter-no-display {
            font-family: 'JetBrains Mono', monospace;
            font-size: 1.3rem;
            font-weight: 600;
            color: var(--text-color);
        }

        .matter-pill {
            font-family: 'JetBrains Mono', monospace;
            font-size: 0.72rem;
            font-weight: 600;
            letter-spacing: 0.08em;
            text-transform: uppercase;
            color: var(--accent);
            background: var(--accent-soft);
            border: 1px solid rgba(184, 150, 62, 0.35);
            padding: 3px 9px;
            border-radius: 4px;
        }

        .brief-grid {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 0.75rem 1rem;
        }

        .brief-label {
            font-family: 'JetBrains Mono', monospace;
            font-size: 0.66rem;
            text-transform: uppercase;
            letter-spacing: 0.09em;
            color: var(--text-muted);
            margin-bottom: 2px;
        }

        .brief-val {
            font-size: 0.86rem;
            font-weight: 500;
            color: var(--text-color);
            word-break: break-word;
        }

        .brief-sub {
            font-family: 'JetBrains Mono', monospace;
            font-size: 0.74rem;
            color: var(--text-muted);
            margin-top: 2px;
        }

        .ledger-row {
            background: var(--secondary-background-color);
            border: 1px solid var(--border-subtle);
            border-left: 2px solid var(--border-strong);
            border-radius: 6px;
            padding: 0.85rem 1.05rem;
            margin-bottom: 0.5rem;
            transition: border-color 0.15s ease;
        }

        .ledger-row:hover {
            border-left-color: var(--accent);
        }

        .ledger-head {
            display: flex;
            justify-content: space-between;
            align-items: center;
            gap: 1rem;
            margin-bottom: 0.3rem;
        }

        .ledger-file {
            font-family: 'JetBrains Mono', monospace;
            font-size: 0.92rem;
            font-weight: 600;
            color: var(--text-color);
        }

        .ledger-carton {
            font-family: 'JetBrains Mono', monospace;
            font-size: 0.73rem;
            font-weight: 600;
            color: var(--accent);
            background: var(--accent-soft);
            border: 1px solid rgba(184, 150, 62, 0.32);
            padding: 2px 9px;
            border-radius: 4px;
            white-space: nowrap;
        }

        .ledger-client {
            font-size: 0.88rem;
            font-weight: 500;
            color: var(--text-color);
            margin-bottom: 0.2rem;
        }

        .ledger-meta {
            display: flex;
            flex-wrap: wrap;
            gap: 0.3rem 1.2rem;
            font-size: 0.78rem;
            color: var(--text-muted);
        }

        .ledger-source {
            font-family: 'JetBrains Mono', monospace;
            font-size: 0.69rem;
            color: var(--text-muted);
            opacity: 0.7;
            margin-top: 0.35rem;
        }

        .divider-hairline {
            border: none;
            border-top: 1px solid var(--border-subtle);
            margin: 1.35rem 0;
        }

        iframe {
            border-radius: 8px;
            border: 1px solid var(--border-subtle);
        }
    </style>
    """,
    unsafe_allow_html=True,
)


def get_logo_markup():
    if not os.path.exists("Company Logo.png"):
        return ""
    with open("Company Logo.png", "rb") as img_file:
        encoded = base64.b64encode(img_file.read()).decode("utf-8")
    return f'<div class="logo-badge"><img src="data:image/png;base64,{encoded}" alt="21 Chambers LLC"/></div>'


st.markdown(
    f"""
    <div class="topbar-wrap">
        {get_logo_markup()}
        <div>
            <div class="brand-eyebrow">21 CHAMBERS LLC // INTERNAL SUITE</div>
            <h1 class="suite-title">ChambersOS</h1>
            <div class="suite-subtitle">Matter Intake Pipeline, Crown Archival Terminal &amp; Warehouse Locator</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

GOOGLE_SHEET_NAME = "21 Chambers LLC Client List"
SHEET_TAB_NAME = datetime.now().strftime("%B %Y")
CURRENT_YEAR = datetime.now().strftime("%Y")


def get_google_sheet():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    if os.path.exists("credentials.json"):
        creds = Credentials.from_service_account_file(
            "credentials.json", scopes=scopes
        )
    else:
        encoded_str = st.secrets["encoded_creds"]
        decoded_bytes = base64.b64decode(encoded_str)
        creds_dict = json.loads(decoded_bytes)
        creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)

    client = gspread.authorize(creds)
    workbook = client.open(GOOGLE_SHEET_NAME)

    try:
        sheet = workbook.worksheet(SHEET_TAB_NAME)
    except gspread.exceptions.WorksheetNotFound:
        template_sheet = workbook.worksheet("Template")
        sheet = workbook.duplicate_sheet(
            source_sheet_id=template_sheet.id,
            new_sheet_name=SHEET_TAB_NAME,
            insert_sheet_index=0,
        )
        headers = [[
            "Index",
            "Date Opened",
            "File / Matter No.",
            "Matter Type",
            "Client Name(s)",
            "Contact Details",
            "Referral Source",
            "Logged to Matrix",
            "Remarks",
        ]]
        sheet.update(range_name="A1:I1", values=headers)

    return sheet


def get_next_matter_number(sheet):
    try:
        vals = sheet.col_values(3)[1:]
        valid = [int(v.strip()) for v in vals if str(v).strip().isdigit()]
    except Exception:
        valid = []

    matter_nos = sheet.col_values(3)
    mx, mx_idx = -1, 1
    for idx, val in enumerate(matter_nos):
        if str(val).strip().isdigit() and int(str(val).strip()) > mx:
            mx = int(str(val).strip())
            mx_idx = idx + 1

    target_row = mx_idx + 1 if mx != -1 else 2
    base_max = mx if mx != -1 else (max(valid) if valid else 20260728)
    next_no = str(base_max + 1)
    next_idx = target_row - 1
    return next_no, target_row, next_idx


def generate_perfect_pdf(
    matter_no, clients_text, contacts_text, matter_type, date_opened
):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=21.24,
        rightMargin=21.24,
        topMargin=36.0,
        bottomMargin=36.0,
    )

    style_normal_20 = ParagraphStyle(
        "Norm20",
        fontName="Times-Roman",
        fontSize=20,
        leading=26,
        alignment=TA_LEFT,
    )
    style_bold_20 = ParagraphStyle(
        "Bold20",
        fontName="Times-Bold",
        fontSize=20,
        leading=26,
        alignment=TA_LEFT,
    )
    style_firm_title = ParagraphStyle(
        "FirmTitle",
        fontName="Times-Bold",
        fontSize=20,
        leading=26,
        alignment=TA_CENTER,
    )
    style_firm_body = ParagraphStyle(
        "FirmBody",
        fontName="Times-Roman",
        fontSize=20,
        leading=26,
        alignment=TA_CENTER,
    )
    style_giant_foot = ParagraphStyle(
        "GiantFoot",
        fontName="Helvetica-Bold",
        fontSize=125,
        leading=132,
        alignment=TA_CENTER,
    )

    story = []

    client_lines = [
        line.strip() for line in clients_text.split("\n") if line.strip()
    ]
    contact_lines = [
        line.strip() for line in contacts_text.split("\n") if line.strip()
    ]

    party_elements = []
    if len(client_lines) > 0:
        party_elements.append(Paragraph(client_lines[0], style_normal_20))
    if len(contact_lines) > 0:
        party_elements.append(Paragraph(contact_lines[0], style_normal_20))

    party_elements.append(Spacer(1, 14))

    if len(client_lines) > 1:
        party_elements.append(Paragraph(client_lines[1], style_normal_20))
    if len(contact_lines) > 1:
        party_elements.append(Paragraph(contact_lines[1], style_normal_20))

    col_w_left = 1.333 * 72
    col_w_right = 6.346 * 72

    top_table = Table(
        [["", party_elements]], colWidths=[col_w_left, col_w_right]
    )
    top_table.setStyle(
        TableStyle([
            ("GRID", (0, 0), (-1, -1), 1.5, colors.black),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ("LEFTPADDING", (0, 0), (-1, -1), 7.2),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ])
    )
    story.append(top_table)
    story.append(Spacer(1, 24))

    story.append(Paragraph("21 CHAMBERS LLC", style_firm_title))
    story.append(Spacer(1, 4))
    story.append(
        Paragraph(
            "2 HAVELOCK ROAD #06-17<br/>HAVELOCK 2<br/>SINGAPORE 059763",
            style_firm_body,
        )
    )
    story.append(Spacer(1, 4))
    story.append(
        Paragraph(
            "TEL: 6224 1848 &nbsp;&nbsp;&nbsp;&nbsp;&nbsp; FAX: 6223 3092",
            style_firm_body,
        )
    )
    story.append(Spacer(1, 40))

    full_matter_name = "Uncontested Divorce"
    if matter_type == "CD":
        full_matter_name = "Contested Divorce"
    elif matter_type == "Annulment":
        full_matter_name = "Annulment"
    elif matter_type == "Variation":
        full_matter_name = "Variation"
    elif matter_type == "Others":
        full_matter_name = "Others"

    file_block_text = (
        f"{matter_no}<br/>Opening date: {date_opened}<br/>Closure date:"
    )

    matrix_rows = [
        [
            Paragraph("SUBJECT<br/>MATTER", style_bold_20),
            Paragraph(full_matter_name, style_normal_20),
        ],
        [
            Paragraph("FILE", style_normal_20),
            Paragraph(file_block_text, style_normal_20),
        ],
        [
            Paragraph("Legal Fee", style_normal_20),
            Paragraph("CASH", style_normal_20),
        ],
        [Paragraph("Remarks", style_normal_20), Paragraph("", style_normal_20)],
    ]

    b_col1 = 1.596 * 72
    b_col2 = 6.083 * 72

    bottom_table = Table(matrix_rows, colWidths=[b_col1, b_col2])
    bottom_table.setStyle(
        TableStyle([
            ("GRID", (0, 0), (-1, -1), 1.5, colors.black),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ("LEFTPADDING", (0, 0), (-1, -1), 7.2),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ])
    )

    locked_block_table = Table(
        [[bottom_table], [Paragraph(matter_no, style_giant_foot)]],
        colWidths=[7.942 * 72],
    )
    locked_block_table.setStyle(
        TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (0, 0), 0),
            ("BOTTOMPADDING", (0, 0), (0, 0), 2),
            ("TOPPADDING", (0, 1), (0, 1), 2),
            ("BOTTOMPADDING", (0, 1), (0, 1), 0),
            ("LEFTPADDING", (0, 0), (-1, -1), 0),
            ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ])
    )

    story.append(locked_block_table)

    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()


def extract_matter_data(doc_path):
    doc = docx.Document(doc_path)
    text_lines = []
    for para in doc.paragraphs:
        if para.text.strip():
            text_lines.append(para.text)
    for table in doc.tables:
        for row in table.rows:
            row_text = [
                cell.text.strip() for cell in row.cells if cell.text.strip()
            ]
            if row_text:
                text_lines.append(" ".join(row_text))

    full_text = "\n".join(text_lines)

    if "uncontested divorce" in full_text.lower():
        matter_type = "UD"
    elif "contested divorce" in full_text.lower():
        matter_type = "CD"
    elif "annulment" in full_text.lower():
        matter_type = "Annulment"
    elif "variation" in full_text.lower():
        matter_type = "Variation"
    else:
        matter_type = "Others"

    app_match = re.search(
        r"Applicant\s*–\s*([^\n\d]+)", full_text, re.IGNORECASE
    )
    res_match = re.search(
        r"Respondent\s*–\s*([^\n\d]+)", full_text, re.IGNORECASE
    )

    applicant_name = (
        re.split(
            r"\s*[-\s–]\s*upload", app_match.group(1), flags=re.IGNORECASE
        )[0]
        .strip()
        .upper()
        if app_match
        else "NIL"
    )
    respondent_name = (
        re.split(
            r"\s*[-\s–]\s*upload", res_match.group(1), flags=re.IGNORECASE
        )[0]
        .strip()
        .upper()
        if res_match
        else "NIL"
    )

    clean_text = full_text.replace("6224 1848", "").replace("6223 3092", "")
    raw_mobiles = re.findall(
        r"\+?\b(?:65|60|1|44)?[ \-]?[89]\d{3}[ \-]?\d{4}\b|\+?60[ \-]?1\d[ \-]?\d{2,3}[ \-]?\d{4}\b|\b01\d[ \-]?\d{2,3}[ \-]?\d{4}\b",
        clean_text,
    )
    mobiles = [re.sub(r"[\s\-+]", "", mob) for mob in raw_mobiles]
    emails = re.findall(
        r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", clean_text
    )

    def format_phone(clean_mob):
        if clean_mob.startswith("01"):
            clean_mob = f"60{clean_mob[1:]}"
        if clean_mob.startswith(("8", "9")) and len(clean_mob) == 8:
            return f"+65 {clean_mob}"
        else:
            return f"+{clean_mob[:2]} {clean_mob[2:]}"

    app_mob = format_phone(mobiles[0]) if len(mobiles) > 0 else "NIL"
    app_email = emails[0] if len(emails) > 0 else "NIL"

    res_mob = format_phone(mobiles[1]) if len(mobiles) > 1 else "NIL"
    res_email = emails[1] if len(emails) > 1 else "NIL"

    referral = "Google Ad"
    if "referral" in full_text.lower():
        ref_match = re.search(
            r"referral\s*[\s,:\-–]\s*(\w+)", full_text, re.IGNORECASE
        )
        if ref_match and "jav" in ref_match.group(1).lower():
            referral = "Javern"
    elif "jav" in full_text.lower():
        referral = "Javern"

    return {
        "matter_type": matter_type,
        "applicant_name": applicant_name,
        "respondent_name": respondent_name,
        "app_mob": app_mob,
        "app_email": app_email,
        "res_mob": res_mob,
        "res_email": res_email,
        "referral": referral,
    }


def extract_jotform_data(pdf_file):
    pdf_file.seek(0)
    pdf_bytes = pdf_file.read()
    pdf_file.seek(0)

    pdf = pdfium.PdfDocument(pdf_bytes)
    pages_text = []
    for page in pdf:
        textpage = page.get_textpage()
        txt = ""
        try:
            txt = textpage.get_text_bounded()
        except Exception:
            txt = ""
        if not txt or not txt.strip():
            try:
                txt = textpage.get_text_range()
            except Exception:
                txt = ""
        pages_text.append(txt or "")

    full_text = (
        "\n".join(pages_text)
        .replace("\r\n", "\n")
        .replace("\r", "\n")
        .replace("\x00", "")
        .replace("\xa0", " ")
    )

    if "as per nric" not in full_text.lower() and "full name" not in full_text.lower():
        if pytesseract is not None:
            try:
                ocr_pages = []
                for idx in range(min(len(pdf), 3)):
                    img = pdf[idx].render(scale=2.2).to_pil()
                    ocr_txt = pytesseract.image_to_string(img, config="--psm 6")
                    ocr_pages.append(ocr_txt)
                full_text = (
                    "\n".join(ocr_pages)
                    .replace("\r\n", "\n")
                    .replace("\r", "\n")
                )
            except Exception:
                pass

    lower_text = full_text.lower()

    if "contested divorce" in lower_text:
        matter_type = "CD"
    elif "annulment" in lower_text:
        matter_type = "Annulment"
    elif "variation" in lower_text:
        matter_type = "Variation"
    elif "divorce client intake" in lower_text or "uncontested divorce" in lower_text or "separation" in lower_text:
        matter_type = "UD"
    else:
        matter_type = "Others"

    app_match = re.search(
        r"Your\s+full\s+name\s+as\s+per\s+NR[I1l]C\s*[:\-–|_]?\s*([^\n]+)",
        full_text,
        re.IGNORECASE,
    )
    res_match = re.search(
        r"Spouse\s+full\s+name\s+as\s+per\s+NR[I1l]C\s*[:\-–|_]?\s*([^\n]+)",
        full_text,
        re.IGNORECASE,
    )

    def _clean_name(match_obj, guard_label):
        if not match_obj:
            return "NIL"
        val = match_obj.group(1).strip(" |:-–_.")
        if not val or guard_label in val.lower():
            return "NIL"
        return val.upper()

    applicant_name = _clean_name(app_match, "occupation")
    respondent_name = _clean_name(res_match, "occupation")

    filtered_lines = [
        line for line in full_text.splitlines()
        if "jotform.com" not in line.lower() and "http" not in line.lower()
    ]
    clean_text = "\n".join(filtered_lines)
    clean_text = clean_text.replace("6224 1848", "").replace("6223 3092", "")

    raw_mobiles = re.findall(
        r"\+?\b(?:65|60|1|44)?[ \-]?[89]\d{3}[ \-]?\d{4}\b|\+?60[ \-]?1\d[ \-]?\d{2,3}[ \-]?\d{4}\b|\b01\d[ \-]?\d{2,3}[ \-]?\d{4}\b",
        clean_text,
    )
    mobiles = [re.sub(r"[\s\-+]", "", mob) for mob in raw_mobiles]

    all_emails = re.findall(
        r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", clean_text
    )
    unique_emails = list(dict.fromkeys(e.lower() for e in all_emails))

    def format_phone(clean_mob):
        if clean_mob.startswith("01"):
            clean_mob = f"60{clean_mob[1:]}"
        if clean_mob.startswith(("8", "9")) and len(clean_mob) == 8:
            return f"+65 {clean_mob}"
        return f"+{clean_mob[:2]} {clean_mob[2:]}"

    app_mob = format_phone(mobiles[0]) if len(mobiles) > 0 else "NIL"
    res_mob = format_phone(mobiles[1]) if len(mobiles) > 1 else "NIL"

    if len(unique_emails) >= 2:
        app_email = unique_emails[0]
        res_email = unique_emails[1]
    elif len(unique_emails) == 1:
        app_email = unique_emails[0]
        res_email = unique_emails[0] if len(all_emails) >= 2 else "NIL"
    else:
        app_email = "NIL"
        res_email = "NIL"

    referral = "Google Ad"
    if "referral" in lower_text:
        ref_match = re.search(
            r"referral\s*[\s,:\-–]\s*(\w+)", full_text, re.IGNORECASE
        )
        if ref_match and "jav" in ref_match.group(1).lower():
            referral = "Javern"
    elif "jav" in lower_text:
        referral = "Javern"

    return {
        "matter_type": matter_type,
        "applicant_name": applicant_name,
        "respondent_name": respondent_name,
        "app_mob": app_mob,
        "app_email": app_email,
        "res_mob": res_mob,
        "res_email": res_email,
        "referral": referral,
    }


def render_pdf_preview(pdf_bytes):
    pdf = pdfium.PdfDocument(pdf_bytes)
    for page in pdf:
        image = page.render(scale=2).to_pil()
        st.image(image, use_container_width=True)


def sync_closed_cartons_from_cloud(db_path):
    paths = repo_sync.list_carton_sync_files()
    conn = sqlite3.connect(db_path, timeout=10)
    cur = conn.cursor()

    already = {}
    try:
        for row in cur.execute("SELECT carton_no, last_updated FROM ingested_cartons"):
            already[row[0]] = row[1] or ""
    except sqlite3.OperationalError:
        cur.execute("""CREATE TABLE IF NOT EXISTS ingested_cartons (
            carton_no TEXT PRIMARY KEY,
            ingested_at TEXT,
            last_updated TEXT
        )""")

    results = []
    for path in paths:
        data = repo_sync.fetch_carton_file(path)
        if not data or data.get("status") != "closed":
            continue

        c_no = data.get("carton_no", "UNKNOWN")
        cloud_updated = data.get("last_updated", "")

        if c_no in already and already[c_no] == cloud_updated:
            continue

        inserted = 0
        for item in data.get("queue", []):
            try:
                cur.execute(
                    """INSERT INTO archive_records
                       (carton_no, file_no, client_name, matter_type, target_metadata, source_file)
                       VALUES (?, ?, ?, ?, ?, ?)""",
                    (c_no, item.get("line1", "-"), item.get("line2", "-"),
                     item.get("line3", "-"), item.get("line4", "-"), path),
                )
                inserted += 1
            except sqlite3.IntegrityError:
                pass

        cur.execute(
            "INSERT OR REPLACE INTO ingested_cartons (carton_no, ingested_at, last_updated) VALUES (?, ?, ?)",
            (c_no, datetime.now().isoformat(), cloud_updated),
        )
        conn.commit()
        if inserted or c_no not in already:
            results.append((c_no, inserted))

    conn.close()
    return results


if "uploader_key" not in st.session_state:
    st.session_state["uploader_key"] = 0
if "processed_data" not in st.session_state:
    st.session_state["processed_data"] = {}
if "pdf_binary_store" not in st.session_state:
    st.session_state["pdf_binary_store"] = {}
if "synced_records" not in st.session_state:
    st.session_state["synced_records"] = set()

with st.sidebar:
    st.markdown('<div class="section-eyebrow">System Configuration</div>', unsafe_allow_html=True)
    with st.expander("Master Sheet Access", expanded=False):
        st.markdown("Share your target Google Sheet with **Editor** permissions to:")
        try:
            if os.path.exists("credentials.json"):
                with open("credentials.json") as f:
                    c_data = json.load(f)
                    svc_email = c_data.get(
                        "client_email",
                        "your-service-account@iam.gserviceaccount.com",
                    )
            else:
                encoded_str = st.secrets["encoded_creds"]
                decoded_bytes = base64.b64decode(encoded_str)
                creds_dict = json.loads(decoded_bytes)
                svc_email = creds_dict.get(
                    "client_email",
                    "your-service-account@iam.gserviceaccount.com",
                )
        except Exception:
            svc_email = "your-service-account@iam.gserviceaccount.com"

        st.code(svc_email, language="text")
        st.caption("Uncheck 'Notify people' before sharing.")

tab_intake, tab_crown, tab_locator = st.tabs([
    "Intake & Cover Sheet",
    "Crown Archival Terminal",
    "Warehouse Locator",
])

with tab_intake:
    st.markdown('<div class="section-eyebrow">Matter Intake</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-lead">Drop an Open File Sheet (.docx) or Jotform Intake Export (.pdf). Format detection, sequence indexing, and vector cover generation run automatically.</div>',
        unsafe_allow_html=True,
    )

    uploaded_file = st.file_uploader(
        "Upload Intake Document",
        type=["docx", "pdf"],
        label_visibility="collapsed",
        key=f"uploader_{st.session_state['uploader_key']}",
    )

    if uploaded_file:
        file_id = uploaded_file.name

        if file_id not in st.session_state["processed_data"]:
            is_pdf = file_id.lower().endswith(".pdf")
            spinner_msg = (
                "Parsing Jotform PDF and synchronizing sequence..."
                if is_pdf
                else "Parsing Open File Sheet and synchronizing sequence..."
            )
            with st.spinner(spinner_msg):
                if is_pdf:
                    extracted = extract_jotform_data(uploaded_file)
                else:
                    extracted = extract_matter_data(uploaded_file)

                sheet = get_google_sheet()
                next_no, target_row, next_idx = get_next_matter_number(sheet)
                today_str = (
                    datetime.now().strftime("%d %B %Y").lstrip("0").upper()
                )

                clients_str = f"APPLICANT - {extracted['applicant_name']}\nRESPONDENT - {extracted['respondent_name']}"
                contacts_str = f"{extracted['app_mob']} {extracted['app_email']}\n{extracted['res_mob']} {extracted['res_email']}".strip()

                initial_pdf = generate_perfect_pdf(
                    next_no,
                    clients_str,
                    contacts_str,
                    extracted["matter_type"],
                    today_str,
                )

                st.session_state["processed_data"][file_id] = {
                    "matter_no": next_no,
                    "target_row": target_row,
                    "next_idx": next_idx,
                    "today_str": today_str,
                    "matter_type": extracted["matter_type"],
                    "applicant_name": extracted["applicant_name"],
                    "respondent_name": extracted["respondent_name"],
                    "app_mob": extracted["app_mob"],
                    "app_email": extracted["app_email"],
                    "res_mob": extracted["res_mob"],
                    "res_email": extracted["res_email"],
                    "referral": extracted["referral"],
                }
                st.session_state["pdf_binary_store"][file_id] = initial_pdf

        active_data = st.session_state["processed_data"][file_id]
        is_synced = file_id in st.session_state["synced_records"]

        st.markdown('<hr class="divider-hairline">', unsafe_allow_html=True)

        col_ctrl, col_prev = st.columns([1.05, 1], gap="large")

        with col_ctrl:
            st.markdown('<div class="section-eyebrow">Extracted Record</div>', unsafe_allow_html=True)
            st.markdown(
                f"""
                <div class="matter-brief">
                    <div class="matter-brief-top">
                        <span class="matter-no-display">{html.escape(str(active_data['matter_no']))}</span>
                        <span class="matter-pill">{html.escape(str(active_data['matter_type']))}</span>
                    </div>
                    <div class="brief-grid">
                        <div>
                            <div class="brief-label">Applicant</div>
                            <div class="brief-val">{html.escape(str(active_data['applicant_name']))}</div>
                            <div class="brief-sub">{html.escape(str(active_data['app_mob']))}</div>
                            <div class="brief-sub">{html.escape(str(active_data['app_email']))}</div>
                        </div>
                        <div>
                            <div class="brief-label">Respondent</div>
                            <div class="brief-val">{html.escape(str(active_data['respondent_name']))}</div>
                            <div class="brief-sub">{html.escape(str(active_data['res_mob']))}</div>
                            <div class="brief-sub">{html.escape(str(active_data['res_email']))}</div>
                        </div>
                        <div>
                            <div class="brief-label">Opening Date</div>
                            <div class="brief-sub">{html.escape(str(active_data['today_str']))}</div>
                        </div>
                        <div>
                            <div class="brief-label">Referral Source</div>
                            <div class="brief-sub">{html.escape(str(active_data['referral']))}</div>
                        </div>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

            c_approve, c_cancel = st.columns([1.3, 1])

            with c_approve:
                if st.button(
                    "Synced to Matrix" if is_synced else "Approve & Sync to Matrix",
                    use_container_width=True,
                    type="primary",
                    disabled=is_synced,
                ):
                    with st.spinner("Logging to Google Sheet Master Matrix..."):
                        sheet = get_google_sheet()
                        cls = f"APPLICANT - {active_data['applicant_name']}\nRESPONDENT - {active_data['respondent_name']}"
                        cnt = f"{active_data['app_mob']} {active_data['app_email']}\n{active_data['res_mob']} {active_data['res_email']}".strip()

                        new_row = [
                            active_data["next_idx"],
                            active_data["today_str"],
                            active_data["matter_no"],
                            active_data["matter_type"],
                            cls,
                            cnt,
                            active_data["referral"],
                            "Yes",
                            "",
                        ]
                        t_row = active_data["target_row"]
                        sheet.update(
                            range_name=f"A{t_row}:I{t_row}", values=[new_row]
                        )

                        st.session_state["synced_records"].add(file_id)
                        st.toast(f"Matrix synchronized: File {active_data['matter_no']}")
                        st.rerun()

            with c_cancel:
                if st.button("Clear Session", use_container_width=True):
                    st.session_state["uploader_key"] += 1
                    st.session_state["processed_data"] = {}
                    st.session_state["pdf_binary_store"] = {}
                    st.session_state["synced_records"] = set()
                    st.rerun()

            if is_synced:
                m_tag = active_data["matter_no"].replace("/", "_").strip()
                st.download_button(
                    label=f"Download Print-Ready Cover ({m_tag}.pdf)",
                    data=st.session_state["pdf_binary_store"][file_id],
                    file_name=f"21Chambers_Cover_{m_tag}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                    type="primary",
                )

            st.write("")
            with st.expander("Modify Matter Parameters", expanded=False):
                with st.form("edit_intake_data_form"):
                    col1, col2 = st.columns(2)

                    with col1:
                        edit_matter_no = st.text_input(
                            "File / Matter No.", value=active_data["matter_no"]
                        )
                        edit_date = st.text_input(
                            "Opening Date", value=active_data["today_str"]
                        )
                        edit_matter_type = st.selectbox(
                            "Matter Classification",
                            options=[
                                "UD",
                                "CD",
                                "Annulment",
                                "Variation",
                                "Others",
                            ],
                            index=[
                                "UD",
                                "CD",
                                "Annulment",
                                "Variation",
                                "Others",
                            ].index(active_data["matter_type"])
                            if active_data["matter_type"]
                            in ["UD", "CD", "Annulment", "Variation", "Others"]
                            else 0,
                        )
                        edit_referral = st.text_input(
                            "Referral Source", value=active_data["referral"]
                        )

                    with col2:
                        edit_app_name = st.text_input(
                            "Applicant Name", value=active_data["applicant_name"]
                        )
                        edit_app_mob = st.text_input(
                            "Applicant Contact Number",
                            value=active_data["app_mob"],
                        )
                        edit_app_email = st.text_input(
                            "Applicant Email", value=active_data["app_email"]
                        )
                        edit_res_name = st.text_input(
                            "Respondent Name", value=active_data["respondent_name"]
                        )
                        edit_res_mob = st.text_input(
                            "Respondent Contact Number",
                            value=active_data["res_mob"],
                        )
                        edit_res_email = st.text_input(
                            "Respondent Email", value=active_data["res_email"]
                        )

                    save_submit = st.form_submit_button(
                        "Save & Regenerate Cover", use_container_width=True
                    )

                if save_submit:
                    active_data.update({
                        "matter_no": edit_matter_no,
                        "today_str": edit_date,
                        "matter_type": edit_matter_type,
                        "referral": edit_referral,
                        "applicant_name": edit_app_name,
                        "app_mob": edit_app_mob,
                        "app_email": edit_app_email,
                        "respondent_name": edit_res_name,
                        "res_mob": edit_res_mob,
                        "res_email": edit_res_email,
                    })

                    cls = f"APPLICANT - {edit_app_name}\nRESPONDENT - {edit_res_name}"
                    cnt = f"{edit_app_mob} {edit_app_email}\n{edit_res_mob} {edit_res_email}".strip()

                    new_pdf_bytes = generate_perfect_pdf(
                        edit_matter_no, cls, cnt, edit_matter_type, edit_date
                    )
                    st.session_state["pdf_binary_store"][file_id] = new_pdf_bytes

                    with st.spinner("Synchronizing revisions to Google Sheets..."):
                        sheet = get_google_sheet()
                        new_row = [
                            active_data["next_idx"],
                            edit_date,
                            edit_matter_no,
                            edit_matter_type,
                            cls,
                            cnt,
                            edit_referral,
                            "Yes",
                            "",
                        ]
                        t_row = active_data["target_row"]
                        sheet.update(
                            range_name=f"A{t_row}:I{t_row}", values=[new_row]
                        )
                        st.session_state["synced_records"].add(file_id)

                    st.toast("Cover sheet regenerated and synced.")
                    st.rerun()

        with col_prev:
            st.markdown('<div class="section-eyebrow">Vector Cover Proof</div>', unsafe_allow_html=True)
            with st.container(border=True):
                render_pdf_preview(st.session_state["pdf_binary_store"][file_id])

    st.markdown('<hr class="divider-hairline">', unsafe_allow_html=True)
    with st.expander("Quick File Closure & Archive Stamp", expanded=False):
        st.caption("4-month priority window search across monthly tabs with automatic Closed Date header patching.")

        with st.form("quick_closure_form"):
            q_c1, q_c2 = st.columns([2, 1])
            with q_c1:
                closure_query = st.text_input("File Number or Client Name", placeholder="e.g. 20260235 or JOHN DOE")
            with q_c2:
                closure_date_input = st.text_input("Closure Date", value=datetime.now().strftime("%d/%m/%Y"))
            stamp_submitted = st.form_submit_button("Locate & Stamp Closed Date", use_container_width=True)

        if stamp_submitted and closure_query.strip():
            with st.spinner("Searching worksheets and stamping closure date..."):
                try:
                    from dateutil.relativedelta import relativedelta

                    scopes = [
                        "https://www.googleapis.com/auth/spreadsheets",
                        "https://www.googleapis.com/auth/drive",
                    ]
                    if os.path.exists("credentials.json"):
                        creds = Credentials.from_service_account_file("credentials.json", scopes=scopes)
                    else:
                        encoded_str = st.secrets["encoded_creds"]
                        decoded_bytes = base64.b64decode(encoded_str)
                        creds_dict = json.loads(decoded_bytes)
                        creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)

                    client = gspread.authorize(creds)
                    workbook = client.open(GOOGLE_SHEET_NAME)

                    q_clean = closure_query.strip().lower()
                    found_match = False

                    template_ws = workbook.worksheet("Template")
                    template_headers = template_ws.row_values(1)

                    all_sheets = workbook.worksheets()
                    sheet_dict = {ws.title.lower(): ws for ws in all_sheets if ws.title.lower() not in ["template", "summary"]}

                    now = datetime.now()
                    target_4m = (now - relativedelta(months=4)).strftime("%B %Y").lower()
                    current_m = now.strftime("%B %Y").lower()

                    priority_sheets = []
                    if target_4m in sheet_dict:
                        priority_sheets.append(sheet_dict[target_4m])
                    if current_m in sheet_dict and sheet_dict[current_m] not in priority_sheets:
                        priority_sheets.append(sheet_dict[current_m])

                    fallback_sheets = [ws for ws in all_sheets if ws not in priority_sheets and ws.title.lower() not in ["template", "summary"]]
                    ordered_sheets = priority_sheets + fallback_sheets

                    def process_sheet(ws):
                        headers = ws.row_values(1)

                        closed_col_idx = None
                        for idx, h_name in enumerate(headers):
                            if "closed date" in h_name.lower():
                                closed_col_idx = idx + 1
                                break

                        if not closed_col_idx:
                            closed_col_idx = len(headers) + 1
                            ws.update_cell(1, closed_col_idx, "Closed Date")

                        all_vals = ws.get_all_values()
                        if len(all_vals) <= 1:
                            return False

                        for r_idx, row_vals in enumerate(all_vals[1:], start=2):
                            file_no_val = str(row_vals[2]).lower() if len(row_vals) > 2 else ""
                            client_val = str(row_vals[4]).lower() if len(row_vals) > 4 else ""

                            if q_clean in file_no_val or q_clean in client_val:
                                ws.update_cell(r_idx, closed_col_idx, closure_date_input)
                                st.success(f"Stamped **{closure_date_input}** on tab **{ws.title}** (Row {r_idx}) for `{closure_query}`")
                                return True
                        return False

                    for ws in ordered_sheets:
                        try:
                            if process_sheet(ws):
                                found_match = True
                                break
                        except Exception:
                            continue

                    if not found_match:
                        st.warning(f"No matching record found for '{closure_query}'.")
                except Exception as e:
                    st.error(f"Closure stamping failed: {e}")

with tab_crown:
    st.markdown('<div class="section-eyebrow">Crown Box Archival Terminal</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-lead">Cloud-synced OCR scanning deck and carton queue manager.</div>',
        unsafe_allow_html=True,
    )

    with open("scanner_ui.html", "r", encoding="utf-8") as f:
        html_content = f.read()

    gh_token = st.secrets.get("github_token", "")
    gh_repo = st.secrets.get("github_repo", "zulfikrycheong/21C-Automation")

    crown_scanner_component = (
        html_content.replace("__GH_TOKEN__", gh_token)
                    .replace("__GH_REPO__", gh_repo)
    )

    components.html(crown_scanner_component, height=1050, scrolling=True)

with tab_locator:
    st.markdown('<div class="section-eyebrow">Warehouse Archive Locator</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-lead">Multi-index lookup across historical firm files, physical Crown cartons, and matter jackets.</div>',
        unsafe_allow_html=True,
    )

    db_path = "crown_base.db"

    if not os.path.exists(db_path):
        st.error("`crown_base.db` not found in repository root.")
    else:
        conn = sqlite3.connect(db_path, timeout=10)
        conn.execute("""CREATE TABLE IF NOT EXISTS ingested_cartons (
            carton_no TEXT PRIMARY KEY,
            ingested_at TEXT,
            last_updated TEXT
        )""")

        conn.execute("""
            DELETE FROM archive_records
            WHERE id NOT IN (
                SELECT MIN(id)
                FROM archive_records
                GROUP BY carton_no, file_no
            )
        """)
        conn.commit()

        conn.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_unique_carton_file ON archive_records(carton_no, file_no)")
        conn.commit()
        conn.close()

        last_check = st.session_state.get("last_cloud_sync_check")
        now_ts = datetime.now().timestamp()
        if last_check is None or (now_ts - last_check) > 120:
            newly = sync_closed_cartons_from_cloud(db_path)
            st.session_state["last_cloud_sync_check"] = now_ts
            for c_no, cnt in newly:
                st.toast(f"Auto-indexed {cnt} matters from carton {c_no}")

        col_metrics, col_actions = st.columns([3, 1.2], vertical_alignment="center")

        try:
            conn = sqlite3.connect(db_path, timeout=10)
            total_records = conn.execute(
                "SELECT COUNT(*) FROM archive_records"
            ).fetchone()[0]
            total_cartons = conn.execute(
                "SELECT COUNT(DISTINCT carton_no) FROM archive_records"
            ).fetchone()[0]
            conn.close()

            with col_metrics:
                cm1, cm2, cm3 = st.columns(3)
                with cm1:
                    st.metric("Indexed Matters", f"{total_records:,}")
                with cm2:
                    st.metric("Physical Cartons", f"{total_cartons:,}")
                with cm3:
                    st.metric("Engine", "SQLite")

            with col_actions:
                if st.button("Sync Closed Cartons", use_container_width=True):
                    with st.spinner("Checking cloud for closed cartons..."):
                        newly = sync_closed_cartons_from_cloud(db_path)
                    st.success(f"Indexed {len(newly)} new carton(s)." if newly else "Archive is up to date.")
                    st.rerun()

                with open(db_path, "rb") as db_file:
                    st.download_button(
                        label="Download Master DB",
                        data=db_file,
                        file_name="crown_base.db",
                        mime="application/x-sqlite3",
                        use_container_width=True,
                    )
        except Exception as e:
            st.warning(f"Metadata read error: {e}")

        st.write("")
        with st.expander("Manual Carton Ingestion (.docx)", expanded=False):
            st.caption("Upload an exported Crown Box Record (.docx) to index its files with duplicate protection.")
            new_box_file = st.file_uploader("Upload exported carton .docx", type=["docx"], key="ingest_box_uploader", label_visibility="collapsed")
            if new_box_file:
                if st.button("Ingest Carton into Archive", type="primary"):
                    try:
                        doc = docx.Document(new_box_file)
                        c_no = "UNKNOWN"
                        if doc.tables and len(doc.tables[0].rows) > 0:
                            header_cell = doc.tables[0].rows[0].cells[0].text
                            c_match = re.search(r"Carton No\.?\s*([\s\S]+?)(?=CARTON DETAILS|$)", header_cell, re.IGNORECASE)
                            c_no = re.sub(r"\s+", " ", c_match.group(1)).strip() if c_match else new_box_file.name.replace(".docx", "")

                        inserted = 0
                        duplicates = 0
                        conn = sqlite3.connect(db_path, timeout=10)
                        cur = conn.cursor()

                        cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_unique_carton_file ON archive_records(carton_no, file_no)")

                        for t in doc.tables:
                            for row in t.rows[1:]:
                                if len(row.cells) >= 2:
                                    txt = row.cells[1].text.strip()
                                    lines = [l.strip() for l in txt.split("\n") if l.strip()]
                                    f_no, cl, mt, mt_data = "-", "-", "-", "-"
                                    for line in lines:
                                        if line.startswith("1."): f_no = re.sub(r"^1\.?\s*", "", line).strip()
                                        elif line.startswith("2."): cl = re.sub(r"^2\.?\s*", "", line).strip()
                                        elif line.startswith("3."): mt = re.sub(r"^3\.?\s*", "", line).strip()
                                        elif line.startswith("4."): mt_data = re.sub(r"^4\.?\s*", "", line).strip()
                                    if f_no != "-" or cl != "-":
                                        try:
                                            cur.execute(
                                                """INSERT INTO archive_records (carton_no, file_no, client_name, matter_type, target_metadata, source_file)
                                                   VALUES (?, ?, ?, ?, ?, ?)""",
                                                (c_no, f_no, cl, mt, mt_data, new_box_file.name)
                                            )
                                            inserted += 1
                                        except sqlite3.IntegrityError:
                                            duplicates += 1

                        conn.commit()
                        conn.close()
                        st.success(f"Indexed {inserted} matters from {c_no} ({duplicates} duplicates skipped).")
                        st.rerun()
                    except Exception as err:
                        st.error(f"Ingestion failed: {err}")

        st.markdown('<hr class="divider-hairline">', unsafe_allow_html=True)

        search_col, filter_col = st.columns([3.2, 1])
        with search_col:
            search_query = st.text_input(
                "Search Archives",
                placeholder="Search by Client Name, File No. (e.g. 201900782), Property Address, or Postal Code...",
                key="archive_search_input",
            )
        with filter_col:
            field_filter = st.selectbox(
                "Scope",
                ["All Fields", "Client Name", "File Number", "Address / Case No"],
            )

        if search_query.strip():
            q = f"%{search_query.strip()}%"
            conn = sqlite3.connect(db_path, timeout=10)

            if field_filter == "Client Name":
                sql = """SELECT carton_no, file_no, client_name, matter_type, target_metadata, source_file 
                         FROM archive_records WHERE client_name LIKE ? ORDER BY id DESC LIMIT 100"""
                params = (q,)
            elif field_filter == "File Number":
                sql = """SELECT carton_no, file_no, client_name, matter_type, target_metadata, source_file 
                         FROM archive_records WHERE file_no LIKE ? ORDER BY id DESC LIMIT 100"""
                params = (q,)
            elif field_filter == "Address / Case No":
                sql = """SELECT carton_no, file_no, client_name, matter_type, target_metadata, source_file 
                         FROM archive_records WHERE target_metadata LIKE ? ORDER BY id DESC LIMIT 100"""
                params = (q,)
            else:
                sql = """SELECT carton_no, file_no, client_name, matter_type, target_metadata, source_file 
                         FROM archive_records 
                         WHERE client_name LIKE ? OR file_no LIKE ? OR target_metadata LIKE ? OR carton_no LIKE ?
                         ORDER BY id DESC LIMIT 100"""
                params = (q, q, q, q)

            results = conn.execute(sql, params).fetchall()
            conn.close()

            if results:
                st.markdown(
                    f'<div class="section-eyebrow">{len(results)} matching record(s)</div>',
                    unsafe_allow_html=True,
                )

                rows_html = []
                for r in results:
                    carton, f_no, client, matter, meta, src = [
                        html.escape(str(val)) if val is not None else "-" for val in r
                    ]
                    meta_chip = f"<span>Location / Case: {meta}</span>" if meta and meta != "-" else ""
                    rows_html.append(
                        f"""
                        <div class="ledger-row">
                            <div class="ledger-head">
                                <span class="ledger-file">{f_no}</span>
                                <span class="ledger-carton">CARTON {carton}</span>
                            </div>
                            <div class="ledger-client">{client}</div>
                            <div class="ledger-meta">
                                <span>Matter: {matter}</span>
                                {meta_chip}
                            </div>
                            <div class="ledger-source">{src}</div>
                        </div>
                        """
                    )
                st.markdown("".join(rows_html), unsafe_allow_html=True)
            else:
                st.info(f"No archive records matched '{search_query.strip()}'.")
