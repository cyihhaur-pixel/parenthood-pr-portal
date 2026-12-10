import base64
import calendar
import html
import imaplib
import io
import json
import os
import random
import re
import smtplib
import ssl
import time
import urllib.request
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone
from difflib import SequenceMatcher
from email.message import EmailMessage
from email.utils import format_datetime, make_msgid
from pathlib import Path
from zoneinfo import ZoneInfo

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st
from google import genai
from google.genai import types
from PIL import Image

# ================= CONFIGURATION =================
TEMPLATE_FILE = "The Parenthood Payment Requisition Form_V5.xlsx"
PETTY_CASH_TEMPLATE_FILE = "petty cash template.xlsx"
SIGNATURE_IMG_FILE = Path("signature.png")
LOG_EXCEL_FILE = Path("My_Submission_Log.xlsx")
PETTY_CASH_EXCEL_FILE = Path("Petty_Cash_Tracker.xlsx")
ROUTING_CONFIG_FILE = Path("Accounts_Email_Routing.json")
OUTPUT_DIR = Path("Generated_PR_Forms")
PETTY_CASH_OUTPUT_DIR = Path("Generated_Petty_Cash")
UPLOAD_ARCHIVE_DIR = Path("Uploaded_Invoices")
OUTPUT_DIR.mkdir(exist_ok=True)
PETTY_CASH_OUTPUT_DIR.mkdir(exist_ok=True)
UPLOAD_ARCHIVE_DIR.mkdir(exist_ok=True)
MAX_PARALLEL_SCANS = 6
MY_TZ = ZoneInfo("Asia/Kuala_Lumpur")
TEST_COMPANY_NAME = "Test Sandbox Sdn Bhd"
LEDGER_TYPE_OPTIONS = ["Monthly Claim", "Long-Term Project"]
# =================================================

st.set_page_config(
    page_title="The Parenthood — Finance & Petty Cash Portal",
    layout="wide",
    initial_sidebar_state="collapsed",
)


def inject_refined_css():
    st.markdown(
        """
        <style>
        .block-container {
            padding-top: 3.6rem !important;
            padding-bottom: 3rem !important;
            max-width: 1140px;
        }
        /* Executive Header Card */
        .portal-header {
            background: linear-gradient(135deg, #0F172A 0%, #1E293B 100%);
            color: #F8FAFC;
            padding: 18px 22px;
            border-radius: 12px;
            border: 1px solid #334155;
            box-shadow: 0 4px 14px rgba(15, 23, 42, 0.14);
            margin-top: 4px;
            margin-bottom: 18px;
            width: 100%;
            box-sizing: border-box;
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            align-items: center;
            gap: 12px;
        }
        .portal-header > div:first-child {
            min-width: 0;
            flex: 1 1 250px;
        }
        .portal-eyebrow {
            font-size: 0.70rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.08em;
            color: #38BDF8;
            margin-bottom: 3px;
        }
        .portal-title {
            font-size: 1.22rem;
            font-weight: 700;
            letter-spacing: -0.02em;
            line-height: 1.25;
            color: #FFFFFF;
            margin: 0;
        }
        .portal-subtitle {
            font-size: 0.82rem;
            line-height: 1.4;
            color: #94A3B8;
            margin-top: 4px;
        }
        .portal-meta {
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
            align-items: center;
        }
        .meta-chip {
            font-size: 0.76rem;
            font-weight: 500;
            color: #E2E8F0;
            background: rgba(255, 255, 255, 0.07);
            border: 1px solid rgba(255, 255, 255, 0.14);
            padding: 4px 11px;
            border-radius: 999px;
        }
        .meta-chip-sync {
            color: #6EE7B7;
            background: rgba(16, 185, 129, 0.14);
            border-color: rgba(16, 185, 129, 0.35);
        }
        .meta-chip-local {
            color: #FCD34D;
            background: rgba(245, 158, 11, 0.14);
            border-color: rgba(245, 158, 11, 0.35);
        }
        /* Section Dividers & Context Bars */
        .section-header {
            margin: 10px 0 12px 0;
            padding-bottom: 6px;
            border-bottom: 1px solid rgba(148, 163, 184, 0.22);
        }
        .section-title {
            font-size: 1.02rem;
            font-weight: 700;
            letter-spacing: -0.01em;
            margin: 0;
        }
        .section-caption {
            font-size: 0.81rem;
            color: #64748B;
            margin-top: 2px;
        }
        .fund-summary-bar {
            font-size: 0.85rem;
            background: rgba(148, 163, 184, 0.07);
            border: 1px solid rgba(148, 163, 184, 0.22);
            border-left: 4px solid #2563EB;
            border-radius: 8px;
            padding: 10px 14px;
            margin-bottom: 14px;
            line-height: 1.45;
        }
        /* KPI Metric Cards */
        div[data-testid="stMetric"] {
            background: rgba(148, 163, 184, 0.04);
            border: 1px solid rgba(148, 163, 184, 0.2);
            border-radius: 10px;
            padding: 12px 15px;
        }
        div[data-testid="stMetric"] label {
            font-size: 0.72rem !important;
            font-weight: 600 !important;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            opacity: 0.72;
        }
        div[data-testid="stMetric"] div[data-testid="stMetricValue"] {
            font-size: 1.26rem !important;
            font-weight: 700 !important;
            letter-spacing: -0.015em;
        }
        /* Clean Segmented Tabs */
        div[data-baseweb="tab-list"] {
            gap: 6px;
            background: rgba(148, 163, 184, 0.08);
            padding: 5px;
            border-radius: 10px;
            border: 1px solid rgba(148, 163, 184, 0.18);
            margin-bottom: 16px;
            overflow-x: auto;
        }
        button[data-baseweb="tab"] {
            border-radius: 7px !important;
            padding: 7px 14px !important;
            font-size: 0.85rem !important;
            font-weight: 600 !important;
        }
        /* Expanders & Buttons */
        div[data-testid="stExpander"] {
            border-radius: 10px !important;
            border: 1px solid rgba(148, 163, 184, 0.22) !important;
            margin-bottom: 10px;
        }
        .stButton > button, .stDownloadButton > button {
            border-radius: 8px !important;
            font-weight: 600 !important;
            padding-top: 0.45rem !important;
            padding-bottom: 0.45rem !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


inject_refined_css()


def render_section_header(title: str, caption: str = ""):
    cap_html = f'<div class="section-caption">{html.escape(caption)}</div>' if caption else ""
    st.markdown(
        f'<div class="section-header"><div class="section-title">{html.escape(title)}</div>{cap_html}</div>',
        unsafe_allow_html=True,
    )


def now_my() -> datetime:
    """Returns current Malaysia local time (UTC+8)."""
    try:
        return datetime.now(MY_TZ)
    except Exception:
        return datetime.now(timezone(timedelta(hours=8)))


def get_secret_val(key: str, default: str = "") -> str:
    try:
        if key in st.secrets:
            return str(st.secrets[key])
    except Exception:
        pass
    return os.getenv(key, default)


def is_test_company(company_name: str) -> bool:
    return str(company_name or "").strip().lower() == TEST_COMPANY_NAME.lower()


def get_gdrive_webhook_url() -> str:
    return get_secret_val("GDRIVE_WEBHOOK_URL", "").strip()


@st.cache_resource
def get_gdrive_client():
    """Returns ('webhook', url) when GDRIVE_WEBHOOK_URL is configured, else (None, None)."""
    url = get_gdrive_webhook_url()
    if url:
        return "webhook", url
    return None, None


def gdrive_upload_file(local_path: Path, subfolder: str = ""):
    url = get_gdrive_webhook_url()
    if not url or not local_path.exists():
        return
    try:
        payload = json.dumps(
            {
                "action": "upload",
                "filename": local_path.name,
                "subfolder": subfolder,
                "base64": base64.b64encode(local_path.read_bytes()).decode("utf-8"),
            }
        ).encode("utf-8")
        req = urllib.request.Request(
            url,
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=45) as resp:
            raw_body = resp.read().decode("utf-8", errors="replace").strip()
            if not raw_body:
                return
            try:
                res = json.loads(raw_body)
            except ValueError:
                return
            if isinstance(res, dict) and res.get("ok") is False:
                st.toast(
                    f"Drive sync warning ({local_path.name}): {res.get('error', 'Unknown error')}"
                )
    except Exception as e:
        st.toast(f"Drive sync note ({local_path.name}): {e}")


def gdrive_delete_file(local_path_str: str, subfolder: str = ""):
    clean_str = _clean_cell_str(local_path_str)
    if not clean_str:
        return
    p = Path(clean_str)
    fname = p.name
    if p.exists():
        try:
            p.unlink()
        except Exception:
            pass

    url = get_gdrive_webhook_url()
    if not url or not fname:
        return
    try:
        payload = json.dumps(
            {
                "action": "delete",
                "filename": fname,
                "subfolder": subfolder,
            }
        ).encode("utf-8")
        req = urllib.request.Request(
            url,
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=30) as resp:
            raw_body = resp.read().decode("utf-8", errors="replace").strip()
            if raw_body:
                try:
                    res = json.loads(raw_body)
                    if isinstance(res, dict) and res.get("ok") is False:
                        st.toast(
                            f"Drive delete warning ({fname}): {res.get('error', 'Not found or unsupported')}"
                        )
                except ValueError:
                    pass
    except Exception as e:
        st.toast(f"Drive delete note ({fname}): {e}")


def gdrive_download_file(filename: str, dest_path: Path, subfolder: str = "") -> bool:
    url = get_gdrive_webhook_url()
    if not url:
        return False
    try:
        payload = json.dumps(
            {
                "action": "download",
                "filename": filename,
                "subfolder": subfolder,
            }
        ).encode("utf-8")
        req = urllib.request.Request(
            url,
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=30) as resp:
            res = json.loads(resp.read().decode("utf-8"))
            if not res.get("ok") or not res.get("base64"):
                return False
            dest_path.parent.mkdir(parents=True, exist_ok=True)
            dest_path.write_bytes(base64.b64decode(res["base64"]))
            return True
    except Exception:
        return False


def ensure_local_file_from_drive(local_path_str: str, subfolder: str) -> Path:
    clean_str = _clean_cell_str(local_path_str)
    if not clean_str:
        return Path("__NO_FILE__")
    p = Path(clean_str)
    if p.exists():
        return p
    if p.name:
        gdrive_download_file(p.name, p, subfolder=subfolder)
    return p


if "gdrive_initial_sync_done" not in st.session_state:
    st.session_state["gdrive_initial_sync_done"] = True
    with st.spinner("Syncing workspace registers..."):
        gdrive_download_file(LOG_EXCEL_FILE.name, LOG_EXCEL_FILE)
        gdrive_download_file(ROUTING_CONFIG_FILE.name, ROUTING_CONFIG_FILE)
        gdrive_download_file(PETTY_CASH_EXCEL_FILE.name, PETTY_CASH_EXCEL_FILE)


@st.cache_data
def load_template_dropdowns(template_path: str):
    if not Path(template_path).exists():
        companies = [
            "Parenthood Venture Sdn Bhd",
            "Parenthood Playground Sdn Bhd",
            "Parenthood TOP Sdn Bhd",
            "Parenthood MM Sdn Bhd",
            "Parenthood My Town Sdn Bhd",
            "Parenthood SP Sdn Bhd",
            "Parenthood Aman Sdn Bhd",
            "Parenthood CT Sdn Bhd",
            "Parenthood YB Sdn Bhd",
            "Parenthood KBM Sdn Bhd",
        ]
        outlets = [
            "Headquarters",
            "Sunway Putra",
            "Sunway Pyramid",
            "Melawati Mall",
            "Mytown Shopping Centre",
            "Central I-City",
            "Lotus's Sg. Petani",
            "Aman Central",
            "Imago, Kota Kinabalu",
            "Boulevard, Kuching",
            "Boulevard, Bintulu",
            "Bintang Megamall, Miri",
            "Toppen Shopping Centre",
            "The Hills, Kuching",
        ]
        priorities = ["1st of the month", "7th of the month", "15th of the month", "Urgent"]
    else:
        wb = openpyxl.load_workbook(template_path, data_only=True)
        ws = wb["Master Data"]
        companies = [
            str(ws.cell(r, 1).value).strip()
            for r in range(4, 101)
            if ws.cell(r, 1).value
        ]
        outlets = [
            str(ws.cell(r, 4).value).strip()
            for r in range(4, 101)
            if ws.cell(r, 4).value
        ]
        priorities = ["1st of the month", "7th of the month", "15th of the month", "Urgent"]

    if TEST_COMPANY_NAME not in companies:
        companies.append(TEST_COMPANY_NAME)
    return companies, outlets, priorities


VALID_COMPANIES, VALID_OUTLETS, VALID_PRIORITIES = load_template_dropdowns(TEMPLATE_FILE)

COMPANY_ALLOWED_OUTLET_TOKENS = {
    "VENTURE": ["Headquarters"],
    "CT": ["Central I-City"],
    "MM": ["Melawati Mall"],
    "PLAYGROUND": ["Sunway Pyramid", "Sunway Putra"],
    "MY TOWN": ["Mytown Shopping Centre"],
    "KBM": [
        "Boulevard, Kuching",
        "Bintang Megamall, Miri",
        "Boulevard, Bintulu",
        "The Hills, Kuching",
    ],
    "AMAN": ["Aman Central"],
    "SP": ["Lotus's Sg. Petani"],
    "YB": ["Imago, Kota Kinabalu"],
    "TOP": ["Toppen Shopping Centre"],
    "TEST SANDBOX": ["Headquarters"],
}

VALID_FINAL_INVOICE_TYPES = {"invoice", "tax invoice", "e-invoice", "einvoice"}

PAYMENT_PERCENT_OPTIONS = [
    "100% (Full Settlement)",
    "50% (Deposit / 1st Tranche)",
    "40% (Progress Payment)",
    "30% (Deposit)",
    "20% (Balance Settlement)",
    "10% (Retention / Final)",
    "Custom %",
]

PCT_CHOICE_MAP = {
    "100% (Full Settlement)": 100.0,
    "50% (Deposit / 1st Tranche)": 50.0,
    "40% (Progress Payment)": 40.0,
    "30% (Deposit)": 30.0,
    "20% (Balance Settlement)": 20.0,
    "10% (Retention / Final)": 10.0,
}

LOG_COLUMNS = [
    "Record_ID",
    "Submitted_Date",
    "Paid_Date",
    "Status",
    "Scan_Engine",
    "Email_Status",
    "Validation_Flags",
    "Soft_Notes",
    "Filename",
    "Source_File_Path",
    "Payment_Receipt_File",
    "Doc_Type",
    "Doc_Date",
    "Paying_Company",
    "Outlet",
    "Payee_Supplier",
    "Doc_No",
    "Subtotal_RM",
    "Discount_RM",
    "Tax_RM",
    "Full_Doc_Total_RM",
    "Payment_Pct",
    "Amount_RM",
    "Priority",
    "Requested_Payment_Date",
    "Requested_By",
    "Approved_By",
    "Remarks",
    "Line_Items_Summary",
    "Excel_Form_File",
]

TEXT_LOG_COLS = [
    "Submitted_Date",
    "Paid_Date",
    "Status",
    "Scan_Engine",
    "Email_Status",
    "Validation_Flags",
    "Soft_Notes",
    "Filename",
    "Source_File_Path",
    "Payment_Receipt_File",
    "Doc_Type",
    "Doc_Date",
    "Paying_Company",
    "Outlet",
    "Payee_Supplier",
    "Doc_No",
    "Priority",
    "Requested_Payment_Date",
    "Requested_By",
    "Approved_By",
    "Remarks",
    "Line_Items_Summary",
    "Excel_Form_File",
]

NUMERIC_LOG_COLS = [
    "Subtotal_RM",
    "Discount_RM",
    "Tax_RM",
    "Full_Doc_Total_RM",
    "Payment_Pct",
    "Amount_RM",
]

ITEM_HISTORY_COLS = [
    "Record_ID",
    "Submitted_Date",
    "Outlet",
    "Payee_Supplier",
    "Item_Description",
    "Quantity",
    "Unit",
    "Unit_Price_RM",
    "Line_Total_RM",
]

PC_FUNDS_COLS = [
    "Fund_ID",
    "Fund_Title",
    "Ledger_Type",
    "Company",
    "Outlet",
    "Period_Label",
    "Period_Date",
    "BF_Balance_RM",
    "Status",
    "Created_Date",
    "Finalized_Date",
    "Export_XLSX",
    "Export_PDF",
    "Merged_Receipts_PDF",
]

PC_ENTRIES_COLS = [
    "Entry_ID",
    "Fund_ID",
    "Entry_Date",
    "Description",
    "RM_In",
    "RM_Out",
    "Filename",
    "Source_File_Path",
    "Scan_Engine",
]


def _clean_cell_str(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s.lower() in ("nan", "none", "nat") else s


def get_fund_cutoff_info(fund_row: dict, ref_dt: datetime) -> tuple[str, int, bool]:
    """Returns (ledger_type, days_left_in_period_month, is_overdue_month)."""
    l_type = _clean_cell_str(fund_row.get("Ledger_Type"))
    if l_type not in LEDGER_TYPE_OPTIONS:
        l_type = "Monthly Claim"

    p_date = parse_dd_mm_yyyy_to_date(_clean_cell_str(fund_row.get("Period_Date")))
    last_day = calendar.monthrange(p_date.year, p_date.month)[1]
    cutoff_date = p_date.replace(day=last_day)
    today_date = ref_dt.date()

    if today_date > cutoff_date:
        return l_type, 0, True
    return l_type, (cutoff_date - today_date).days, False


def normalize_log_dtypes(df_sub: pd.DataFrame) -> pd.DataFrame:
    df_out = df_sub.copy()
    for col in LOG_COLUMNS:
        if col not in df_out.columns:
            if col in NUMERIC_LOG_COLS:
                df_out[col] = 0.0
            elif col == "Record_ID":
                df_out[col] = 0
            else:
                df_out[col] = ""
    for col in TEXT_LOG_COLS:
        df_out[col] = df_out[col].apply(_clean_cell_str).astype(object)
    for col in NUMERIC_LOG_COLS:
        df_out[col] = pd.to_numeric(df_out[col], errors="coerce").fillna(0.0).astype(float)
    if "Record_ID" in df_out.columns:
        df_out["Record_ID"] = pd.to_numeric(df_out["Record_ID"], errors="coerce").fillna(0).astype(int)
    return df_out


@st.cache_data(ttl=30, show_spinner=False)
def _cached_read_routing_json() -> dict:
    default_test_to = get_secret_val(
        "TEST_ACCOUNT_EMAIL",
        get_secret_val("CPANEL_EMAIL_USER", "yih.haur@theparenthood.com.my"),
    ).strip()
    default_map = {comp: {"to": "", "cc": ""} for comp in VALID_COMPANIES}
    default_map[TEST_COMPANY_NAME] = {"to": default_test_to, "cc": ""}

    if not ROUTING_CONFIG_FILE.exists():
        gdrive_download_file(ROUTING_CONFIG_FILE.name, ROUTING_CONFIG_FILE)
    if ROUTING_CONFIG_FILE.exists():
        try:
            saved = json.loads(ROUTING_CONFIG_FILE.read_text(encoding="utf-8"))
            for comp in VALID_COMPANIES:
                if comp in saved and isinstance(saved[comp], dict):
                    saved_to = str(saved[comp].get("to", "")).strip()
                    saved_cc = str(saved[comp].get("cc", "")).strip()
                    if comp == TEST_COMPANY_NAME and not saved_to:
                        saved_to = default_test_to
                    default_map[comp]["to"] = saved_to
                    default_map[comp]["cc"] = saved_cc
        except Exception:
            pass
    return default_map


def load_email_routing() -> dict:
    cached = _cached_read_routing_json()
    return {k: dict(v) for k, v in cached.items()}


def save_email_routing(routing_dict: dict):
    ROUTING_CONFIG_FILE.write_text(
        json.dumps(routing_dict, indent=2), encoding="utf-8"
    )
    gdrive_upload_file(ROUTING_CONFIG_FILE)
    _cached_read_routing_json.clear()


def save_copy_to_cpanel_sent_folder(
    imap_host: str, smtp_user: str, smtp_pass: str, raw_msg_bytes: bytes, is_urgent: bool = False
) -> bool:
    """Appends the outgoing email into your cPanel Webmail Sent folder via IMAP SSL (Port 993)."""
    try:
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        flags = "\\Seen \\Flagged" if is_urgent else "\\Seen"
        with imaplib.IMAP4_SSL(imap_host.strip(), 993, ssl_context=ctx, timeout=15) as imap:
            imap.login(smtp_user.strip(), smtp_pass)
            for folder_name in ["INBOX.Sent", "Sent", "Sent Items", "Sent Messages"]:
                typ, _ = imap.append(
                    folder_name, flags, imaplib.Time2Internaldate(now_my().timestamp()), raw_msg_bytes
                )
                if typ == "OK":
                    return True
    except Exception:
        pass
    return False


def open_cpanel_smtp_connection(
    smtp_host: str, smtp_port: int, smtp_user: str, smtp_pass: str, use_ssl: bool
):
    attempts = [(int(smtp_port), use_ssl)]
    if (587, False) not in attempts:
        attempts.append((587, False))
    if (465, True) not in attempts:
        attempts.append((465, True))

    last_err = ""
    for port_try, ssl_try in attempts:
        try:
            context = ssl.create_default_context()
            context.check_hostname = False
            context.verify_mode = ssl.CERT_NONE
            if ssl_try:
                server = smtplib.SMTP_SSL(
                    smtp_host.strip(), port_try, context=context, timeout=45
                )
                server.ehlo()
                server.login(smtp_user.strip(), smtp_pass)
                return server, port_try
            else:
                server = smtplib.SMTP(smtp_host.strip(), port_try, timeout=45)
                server.ehlo()
                server.starttls(context=context)
                server.ehlo()
                server.login(smtp_user.strip(), smtp_pass)
                return server, port_try
        except Exception as e:
            last_err = f"Port {port_try}: {type(e).__name__} — {e}"
            continue
    raise ConnectionError(last_err)


def send_batch_prs_via_cpanel_smtp(
    smtp_host: str,
    smtp_port: int,
    smtp_user: str,
    smtp_pass: str,
    use_ssl: bool,
    records_list: list[dict],
    routing_map: dict,
    global_cc: str = "",
    save_to_sent_folder: bool = True,
) -> dict[int, tuple[bool, str]]:
    results: dict[int, tuple[bool, str]] = {}
    if not records_list:
        return results

    if not smtp_host or not smtp_user or not smtp_pass:
        for r in records_list:
            results[int(r["Record_ID"])] = (False, "Incomplete cPanel SMTP credentials in sidebar")
        return results

    grouped_by_company: dict[str, list[dict]] = {}
    for r in records_list:
        rid = int(r["Record_ID"])
        comp = str(r.get("Paying_Company", "")).strip()
        to_raw = str(routing_map.get(comp, {}).get("to", "")).strip()
        to_list = [e.strip() for e in to_raw.split(",") if "@" in e]
        if not to_list:
            results[rid] = (False, f"No Accounts email configured for '{comp}' (set in Admin & Benchmarks)")
            continue
        grouped_by_company.setdefault(comp, []).append(r)

    if not grouped_by_company:
        return results

    try:
        server, active_port = open_cpanel_smtp_connection(
            smtp_host, smtp_port, smtp_user, smtp_pass, use_ssl
        )
    except Exception as conn_err:
        for comp_rows in grouped_by_company.values():
            for r in comp_rows:
                results[int(r["Record_ID"])] = (False, f"SMTP Error: {conn_err}")
        return results

    current_my_dt = now_my()
    sent_timestamp = current_my_dt.strftime("%d.%m.%Y %H:%M")

    try:
        for comp, comp_rows in grouped_by_company.items():
            is_test_batch = is_test_company(comp)
            route_entry = routing_map.get(comp, {})
            to_list = [
                e.strip()
                for e in str(route_entry.get("to", "")).split(",")
                if "@" in e
            ]
            cc_raw = ", ".join(
                [c for c in [str(route_entry.get("cc", "")).strip(), global_cc.strip()] if c]
            )
            cc_list = [e.strip() for e in cc_raw.split(",") if "@" in e]

            total_batch_amt = sum(float(r.get("Amount_RM") or 0.0) for r in comp_rows)
            req_by = str(comp_rows[0].get("Requested_By", "Chan Yih Haur"))
            has_urgent = any(
                str(r.get("Priority", "")).strip().lower() == "urgent"
                for r in comp_rows
            )
            test_prefix = "[TEST EMAIL — DO NOT PROCESS] " if is_test_batch else ""
            urgent_prefix = "[URGENT - IMPORTANT] " if has_urgent else ""

            msg = EmailMessage()
            if len(comp_rows) == 1:
                r0 = comp_rows[0]
                msg["Subject"] = (
                    f"{test_prefix}{urgent_prefix}[AUTO-GENERATED] Payment Requisition - {comp} - {r0.get('Payee_Supplier', '')} ({r0.get('Doc_No', '')}) - RM {total_batch_amt:,.2f}"
                )
            else:
                msg["Subject"] = (
                    f"{test_prefix}{urgent_prefix}[AUTO-GENERATED] Payment Requisitions Batch - {comp} - {len(comp_rows)} Item(s) - Total RM {total_batch_amt:,.2f}"
                )

            sender_addr = smtp_user.strip()
            msg["From"] = f"{req_by} <{sender_addr}>" if req_by else sender_addr
            msg["To"] = ", ".join(to_list)
            if cc_list:
                msg["Cc"] = ", ".join(dict.fromkeys(cc_list))
            msg["Date"] = format_datetime(current_my_dt)
            msg["Message-ID"] = make_msgid(
                domain=sender_addr.split("@")[-1] if "@" in sender_addr else "theparenthood.com.my"
            )
            msg["Disposition-Notification-To"] = sender_addr
            if has_urgent:
                msg["X-Priority"] = "1 (Highest)"
                msg["X-MSMail-Priority"] = "High"
                msg["Importance"] = "High"
                msg["Priority"] = "urgent"

            plain_blocks = []
            html_blocks = []

            for idx_no, r in enumerate(comp_rows, start=1):
                amt = float(r.get("Amount_RM") or 0.0)
                full_amt = float(r.get("Full_Doc_Total_RM") or amt)
                pct = float(r.get("Payment_Pct") or 100.0)
                pct_txt = f" [{pct:.0f}% of RM {full_amt:,.2f}]" if pct < 100.0 else ""
                prio_str = str(r.get("Priority", "")).strip()
                pay_dt_str = str(r.get("Requested_Payment_Date", "")).strip()
                is_urgent_item = prio_str.lower() == "urgent"
                is_dup_item = (
                    "duplicate" in str(r.get("Remarks", "")).lower()
                    or "duplicate" in str(r.get("Validation_Flags", "")).lower()
                )
                has_src_doc = bool(_clean_cell_str(r.get("Source_File_Path")))

                prio_plain = (
                    f"URGENT / IMPORTANT (Expected Payment Date: {pay_dt_str})"
                    if is_urgent_item
                    else f"{prio_str} (Target Payment Date: {pay_dt_str})"
                )
                dup_plain = (
                    "\n   WARNING  : Flagged as possible duplicate — please double check before processing."
                    if is_dup_item
                    else ""
                )
                no_doc_plain = (
                    "\n   Attachment: PR Form only (Petty Cash / Manual Claim — no supplier invoice attached)."
                    if not has_src_doc
                    else ""
                )
                plain_blocks.append(
                    f"{idx_no}. Outlet   : {r.get('Outlet', '')}\n"
                    f"   Payee    : {r.get('Payee_Supplier', '')}\n"
                    f"   Doc No.  : {r.get('Doc_No', '')} (Dated: {r.get('Doc_Date', '')})\n"
                    f"   Amount   : RM {amt:,.2f}{pct_txt}\n"
                    f"   Cycle    : {prio_plain}\n"
                    f"   Details  : {r.get('Remarks', '')}{no_doc_plain}{dup_plain}"
                )

                cycle_html = (
                    f'<span style="color:#D32F2F; font-weight:bold;">URGENT &bull; IMPORTANT (Expected Payment Date: {html.escape(pay_dt_str)})</span>'
                    if is_urgent_item
                    else f"{html.escape(prio_str)} (Target Payment Date: {html.escape(pay_dt_str)})"
                )
                no_doc_html_row = (
                    '<tr><td style="padding-right:12px; color:#555;">Supporting:</td>'
                    '<td style="color:#455A64; font-style:italic;">PR Form only (Petty Cash / Manual Claim — no supplier invoice attached).</td></tr>'
                    if not has_src_doc
                    else ""
                )
                dup_html_row = (
                    '<tr><td style="padding-right:12px; color:#B71C1C; font-weight:bold;">Alert:</td>'
                    '<td style="color:#B71C1C; font-weight:bold;">Flagged as possible duplicate — please double check before processing.</td></tr>'
                    if is_dup_item
                    else ""
                )
                card_border = "2px solid #D32F2F" if is_urgent_item else "1px solid #DDDDDD"
                card_bg = "#FFF8F8" if is_urgent_item else "#FAFAFA"

                html_blocks.append(
                    f'<div style="border:{card_border}; background:{card_bg}; border-radius:6px; padding:10px 14px; margin-bottom:10px;">'
                    f'<div style="font-weight:bold; margin-bottom:4px;">{idx_no}. {html.escape(str(r.get("Payee_Supplier", "")))} &mdash; {html.escape(str(r.get("Outlet", "")))}</div>'
                    f'<table style="border-collapse:collapse; font-size:13px; line-height:1.5;">'
                    f'<tr><td style="padding-right:12px; color:#555;">Doc No.:</td><td>{html.escape(str(r.get("Doc_No", "")))} (Dated: {html.escape(str(r.get("Doc_Date", "")))})</td></tr>'
                    f'<tr><td style="padding-right:12px; color:#555;">Amount:</td><td><strong>RM {amt:,.2f}</strong>{html.escape(pct_txt)}</td></tr>'
                    f'<tr><td style="padding-right:12px; color:#555;">Cycle:</td><td>{cycle_html}</td></tr>'
                    f'<tr><td style="padding-right:12px; color:#555;">Details:</td><td>{html.escape(str(r.get("Remarks", "")))}</td></tr>'
                    f'{no_doc_html_row}'
                    f'{dup_html_row}'
                    f'</table>'
                    f'</div>'
                )

            test_plain_banner = (
                "*** TEST EMAIL ONLY (SANDBOX MODE) — DO NOT PROCESS FOR PAYMENT ***\n\n"
                if is_test_batch
                else ""
            )
            urgent_plain_banner = (
                "*** IMPORTANT & URGENT PAYMENT REQUEST INCLUDED ***\n\n"
                if has_urgent
                else ""
            )
            plain_body = (
                f"Dear Accounts Team,\n\n"
                f"{test_plain_banner}"
                f"{urgent_plain_banner}"
                f"Note: This email was generated automatically and the PR form was filled automatically based on requisition details (still under testing). "
                f"Submissions have gone through initial verification (company/outlet mapping, calculation, and duplicate checks). "
                f"If there are any errors, kindly contact me directly. If you require any supporting documents, please reply to this email, and kindly acknowledge upon receipt.\n\n"
                f"Please find attached {len(comp_rows)} Payment Requisition Form(s) (.xlsx) and any available supporting document(s) for {comp} (please note this is a payment requisition submission, **NOT a final payment approval**):\n\n"
                + "\n\n".join(plain_blocks)
                + f"\n\n========================================\n"
                f"Total Requisitions : {len(comp_rows)} item(s)\n"
                f"Total Payable      : RM {total_batch_amt:,.2f}\n"
                f"Submitted By       : {req_by}\n"
                f"Dispatched At      : {sent_timestamp} (MYT)\n"
                f"========================================\n\n"
                f"Best regards,\n"
                f"{req_by}\n"
            )
            msg.set_content(plain_body)

            test_html_banner = (
                '<div style="background:#FFF8E1; border-left:4px solid #F59E0B; color:#92400E; '
                'padding:10px 14px; margin-bottom:14px; font-weight:bold;">'
                'TEST EMAIL ONLY (SANDBOX MODE) — Generated for system verification. Please disregard and do not process payment.'
                '</div>'
                if is_test_batch
                else ""
            )
            urgent_html_banner = (
                '<div style="background:#FFEBEE; border-left:4px solid #D32F2F; color:#B71C1C; '
                'padding:10px 14px; margin-bottom:14px; font-weight:bold;">'
                'IMPORTANT &amp; URGENT PAYMENT REQUEST — High priority processing requested.'
                '</div>'
                if has_urgent
                else ""
            )

            html_body = f"""\
<html>
  <body style="font-family: Calibri, Arial, sans-serif; font-size: 14px; color: #222222; line-height: 1.5;">
    <p>Dear Accounts Team,</p>
    {test_html_banner}
    {urgent_html_banner}
    <p style="background:#F4F6F8; border-left:4px solid #455A64; padding:10px 14px; color:#333333;">
      <strong>Note:</strong> This email was generated automatically and the <strong>PR form was filled automatically based on requisition details</strong> (still under testing). Submissions have gone through initial verification (company/outlet mapping, calculation, and duplicate checks). If there are any errors, kindly contact me directly. If you require any supporting documents, please reply to this email, and <strong>kindly acknowledge upon receipt.</strong>
    </p>
    <p>Please find attached <strong>{len(comp_rows)}</strong> Payment Requisition Form(s) (.xlsx) and any available supporting document(s) for <strong>{html.escape(comp)}</strong> (<em>please note this is a payment requisition submission, <strong>NOT a final payment approval</strong></em>):</p>
    {''.join(html_blocks)}
    <table style="border-collapse:collapse; margin-top:14px; border-top:2px solid #222; border-bottom:2px solid #222; width:100%; max-width:520px; font-size:13px;">
      <tr><td style="padding:5px 8px; color:#555;">Total Requisitions:</td><td style="padding:5px 8px; font-weight:bold;">{len(comp_rows)} item(s)</td></tr>
      <tr><td style="padding:5px 8px; color:#555;">Total Payable:</td><td style="padding:5px 8px; font-weight:bold;">RM {total_batch_amt:,.2f}</td></tr>
      <tr><td style="padding:5px 8px; color:#555;">Submitted By:</td><td style="padding:5px 8px;">{html.escape(req_by)}</td></tr>
      <tr><td style="padding:5px 8px; color:#555;">Dispatched At:</td><td style="padding:5px 8px;">{html.escape(sent_timestamp)} (MYT)</td></tr>
    </table>
    <p style="margin-top:18px;">Best regards,<br><strong>{html.escape(req_by)}</strong></p>
  </body>
</html>
"""
            msg.add_alternative(html_body, subtype="html")

            for r in comp_rows:
                pr_path = ensure_local_file_from_drive(
                    str(r.get("Excel_Form_File", "")), OUTPUT_DIR.name
                )
                if pr_path.exists():
                    msg.add_attachment(
                        pr_path.read_bytes(),
                        maintype="application",
                        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        filename=pr_path.name,
                    )

                raw_src = _clean_cell_str(r.get("Source_File_Path"))
                if raw_src:
                    src_path = ensure_local_file_from_drive(
                        raw_src, UPLOAD_ARCHIVE_DIR.name
                    )
                    if src_path.exists():
                        ext = src_path.suffix.lower()
                        if ext == ".pdf":
                            m_type, s_type = "application", "pdf"
                        elif ext in (".jpg", ".jpeg"):
                            m_type, s_type = "image", "jpeg"
                        elif ext == ".png":
                            m_type, s_type = "image", "png"
                        else:
                            m_type, s_type = "application", "octet-stream"
                        clean_attach_name = str(r.get("Filename") or src_path.name)
                        msg.add_attachment(
                            src_path.read_bytes(),
                            maintype=m_type,
                            subtype=s_type,
                            filename=clean_attach_name,
                        )

            try:
                server.send_message(msg)
                saved_imap = False
                if save_to_sent_folder:
                    saved_imap = save_copy_to_cpanel_sent_folder(
                        smtp_host, sender_addr, smtp_pass, bytes(msg), is_urgent=has_urgent
                    )
                imap_tag = " + Saved to Webmail Sent" if saved_imap else ""
                imp_tag = " [IMPORTANT/URGENT]" if has_urgent else ""
                test_tag = " [TEST — NOT LOGGED]" if is_test_batch else ""
                ok_msg = f"Sent at {sent_timestamp} (MYT) to {', '.join(to_list)}{test_tag}{imp_tag}{imap_tag}"
                for r in comp_rows:
                    results[int(r["Record_ID"])] = (True, ok_msg)
            except Exception as send_err:
                fail_msg = f"SMTP Send Error: {type(send_err).__name__} — {send_err}"
                for r in comp_rows:
                    results[int(r["Record_ID"])] = (False, fail_msg)
    finally:
        try:
            server.quit()
        except Exception:
            pass

    return results


def send_cancelled_pr_via_cpanel_smtp(
    smtp_host: str,
    smtp_port: int,
    smtp_user: str,
    smtp_pass: str,
    use_ssl: bool,
    record_dict: dict,
    routing_map: dict,
    global_cc: str = "",
    cancel_reason: str = "",
    save_to_sent_folder: bool = True,
) -> tuple[bool, str]:
    if not smtp_host or not smtp_user or not smtp_pass:
        return False, "Incomplete cPanel SMTP credentials in sidebar"

    comp = str(record_dict.get("Paying_Company", "")).strip()
    is_test_batch = is_test_company(comp)
    route_entry = routing_map.get(comp, {})
    to_list = [e.strip() for e in str(route_entry.get("to", "")).split(",") if "@" in e]
    if not to_list:
        return False, f"No Accounts email configured for '{comp}' (set in Admin & Benchmarks)"

    cc_raw = ", ".join(
        [c for c in [str(route_entry.get("cc", "")).strip(), global_cc.strip()] if c]
    )
    cc_list = [e.strip() for e in cc_raw.split(",") if "@" in e]

    rid = int(record_dict.get("Record_ID") or 0)
    payee = str(record_dict.get("Payee_Supplier", ""))
    outlet = str(record_dict.get("Outlet", ""))
    doc_no = str(record_dict.get("Doc_No", ""))
    doc_date = str(record_dict.get("Doc_Date", ""))
    amt = float(record_dict.get("Amount_RM") or 0.0)
    req_by = str(record_dict.get("Requested_By") or "Chan Yih Haur")
    reason_clean = _clean_cell_str(cancel_reason) or "Cancelled by requester"

    current_my_dt = now_my()
    sent_timestamp = current_my_dt.strftime("%d.%m.%Y %H:%M")
    test_prefix = "[TEST EMAIL — DO NOT PROCESS] " if is_test_batch else ""

    msg = EmailMessage()
    msg["Subject"] = (
        f"{test_prefix}[AUTO-GENERATED] [CANCELLED] Payment Requisition #{rid} - {comp} - {payee} ({doc_no}) - RM {amt:,.2f}"
    )
    sender_addr = smtp_user.strip()
    msg["From"] = f"{req_by} <{sender_addr}>" if req_by else sender_addr
    msg["To"] = ", ".join(to_list)
    if cc_list:
        msg["Cc"] = ", ".join(dict.fromkeys(cc_list))
    msg["Date"] = format_datetime(current_my_dt)
    msg["Message-ID"] = make_msgid(
        domain=sender_addr.split("@")[-1] if "@" in sender_addr else "theparenthood.com.my"
    )
    msg["Disposition-Notification-To"] = sender_addr

    plain_body = (
        f"Dear Accounts Team,\n\n"
        f"Note: This email was generated automatically by the Payment Requisition Portal. "
        f"If there are any questions, kindly contact me directly, and kindly acknowledge upon receipt.\n\n"
        f"Please be informed that the following Payment Requisition has been CANCELLED and removed from the active register:\n\n"
        f"Record ID  : #{rid}\n"
        f"Company    : {comp}\n"
        f"Outlet     : {outlet}\n"
        f"Payee      : {payee}\n"
        f"Doc No.    : {doc_no} (Dated: {doc_date})\n"
        f"Amount     : RM {amt:,.2f}\n"
        f"Reason     : {reason_clean}\n"
        f"Cancelled  : {sent_timestamp} (MYT) by {req_by}\n\n"
        f"Kindly disregard or cancel this requisition if already received.\n\n"
        f"Best regards,\n"
        f"{req_by}\n"
    )
    msg.set_content(plain_body)

    html_body = f"""\
<html>
  <body style="font-family: Calibri, Arial, sans-serif; font-size: 14px; color: #222222; line-height: 1.5;">
    <p>Dear Accounts Team,</p>
    <p style="background:#F4F6F8; border-left:4px solid #455A64; padding:10px 14px; color:#333333;">
      <strong>Note:</strong> This email was generated automatically by the Payment Requisition Portal. If there are any questions, kindly contact me directly, and <strong>kindly acknowledge upon receipt.</strong>
    </p>
    <div style="background:#FFEBEE; border-left:4px solid #C62828; color:#8E0000; padding:10px 14px; margin-bottom:14px; font-weight:bold;">
      PAYMENT REQUISITION CANCELLED &mdash; Please do not process payment for the item below.
    </div>
    <table style="border-collapse:collapse; font-size:13px; line-height:1.6;">
      <tr><td style="padding-right:14px; color:#555;">Record ID:</td><td><strong>#{rid}</strong></td></tr>
      <tr><td style="padding-right:14px; color:#555;">Company:</td><td>{html.escape(comp)}</td></tr>
      <tr><td style="padding-right:14px; color:#555;">Outlet:</td><td>{html.escape(outlet)}</td></tr>
      <tr><td style="padding-right:14px; color:#555;">Payee:</td><td><strong>{html.escape(payee)}</strong></td></tr>
      <tr><td style="padding-right:14px; color:#555;">Doc No.:</td><td>{html.escape(doc_no)} (Dated: {html.escape(doc_date)})</td></tr>
      <tr><td style="padding-right:14px; color:#555;">Amount:</td><td><strong>RM {amt:,.2f}</strong></td></tr>
      <tr><td style="padding-right:14px; color:#555;">Reason:</td><td>{html.escape(reason_clean)}</td></tr>
      <tr><td style="padding-right:14px; color:#555;">Cancelled At:</td><td>{html.escape(sent_timestamp)} (MYT) by {html.escape(req_by)}</td></tr>
    </table>
    <p style="margin-top:18px;">Best regards,<br><strong>{html.escape(req_by)}</strong></p>
  </body>
</html>
"""
    msg.add_alternative(html_body, subtype="html")

    try:
        server, _ = open_cpanel_smtp_connection(
            smtp_host, smtp_port, smtp_user, smtp_pass, use_ssl
        )
        try:
            server.send_message(msg)
        finally:
            try:
                server.quit()
            except Exception:
                pass

        saved_imap = False
        if save_to_sent_folder:
            saved_imap = save_copy_to_cpanel_sent_folder(
                smtp_host, sender_addr, smtp_pass, bytes(msg), is_urgent=False
            )
        imap_tag = " + Saved to Webmail Sent" if saved_imap else ""
        return True, f"Cancellation sent at {sent_timestamp} (MYT) to {', '.join(to_list)}{imap_tag}"
    except Exception as send_err:
        return False, f"SMTP Send Error: {type(send_err).__name__} — {send_err}"


def execute_cancel_pr(
    df_hist: pd.DataFrame,
    df_items_log: pd.DataFrame,
    target_rid: int,
    cancel_reason: str,
    cpanel_host: str,
    cpanel_port: int,
    cpanel_user: str,
    cpanel_pass: str,
    cpanel_ssl: bool,
    cpanel_global_cc: str,
    save_webmail_sent: bool,
):
    matched_rows = df_hist[df_hist["Record_ID"] == target_rid]
    if matched_rows.empty:
        return False, f"Record #{target_rid} not found."

    rec_dict = matched_rows.iloc[0].to_dict()
    routing_map = load_email_routing()
    email_ok, email_msg = send_cancelled_pr_via_cpanel_smtp(
        cpanel_host,
        int(cpanel_port),
        cpanel_user,
        cpanel_pass,
        cpanel_ssl,
        rec_dict,
        routing_map,
        cpanel_global_cc,
        cancel_reason=cancel_reason,
        save_to_sent_folder=save_webmail_sent,
    )

    gdrive_delete_file(str(rec_dict.get("Excel_Form_File", "")), subfolder=OUTPUT_DIR.name)
    gdrive_delete_file(str(rec_dict.get("Source_File_Path", "")), subfolder=UPLOAD_ARCHIVE_DIR.name)
    gdrive_delete_file(str(rec_dict.get("Payment_Receipt_File", "")), subfolder=UPLOAD_ARCHIVE_DIR.name)

    df_hist_filtered = df_hist[df_hist["Record_ID"] != target_rid].reset_index(drop=True)
    df_items_filtered = (
        df_items_log[df_items_log["Record_ID"] != target_rid].reset_index(drop=True)
        if not df_items_log.empty and "Record_ID" in df_items_log.columns
        else df_items_log
    )

    if "active_batch_ids" in st.session_state:
        st.session_state["active_batch_ids"] = [
            x for x in st.session_state["active_batch_ids"] if int(x) != target_rid
        ]

    saved = save_excel_sheets(df_hist_filtered, df_items_filtered)
    if not saved:
        return False, "Failed to update register workbook."

    return True, f"Cancelled #{target_rid} and removed from register & Drive. ({email_msg if email_ok else 'Email warning: ' + email_msg})"


def render_document_viewer(file_bytes: bytes, filename: str, height: int = 560):
    suffix = Path(filename).suffix.lower()
    if suffix == ".pdf":
        try:
            st.pdf(file_bytes, height=height)
        except Exception:
            b64_pdf = base64.b64encode(file_bytes).decode("utf-8")
            pdf_html = (
                f'<iframe src="data:application/pdf;base64,{b64_pdf}" '
                f'width="100%" height="{height}" style="border: 1px solid #444; border-radius: 6px;"></iframe>'
            )
            st.markdown(pdf_html, unsafe_allow_html=True)
    elif suffix in (".jpg", ".jpeg", ".png"):
        st.image(file_bytes, caption=filename, use_container_width=True)
    else:
        st.warning("Preview not available for this file format.")


def get_next_payment_cycle(ref_date: datetime | None = None) -> tuple[str, str]:
    dt = ref_date or now_my()
    if dt.day <= 15:
        pay_dt = dt.replace(day=15)
    else:
        next_month = dt.month + 1 if dt.month < 12 else 1
        next_year = dt.year if dt.month < 12 else dt.year + 1
        pay_dt = dt.replace(year=next_year, month=next_month, day=15)
    return "15th of the month", pay_dt.strftime("%d.%m.%Y")


def calc_date_for_priority(priority_val: str, fallback_date: str) -> str:
    dt = now_my()
    if priority_val == "Urgent":
        return dt.strftime("%d.%m.%Y")

    day_map = {
        "1st of the month": 1,
        "7th of the month": 7,
        "15th of the month": 15,
    }
    target_day = day_map.get(priority_val)
    if target_day is None:
        return fallback_date

    if dt.day <= target_day:
        pay_dt = dt.replace(day=target_day)
    else:
        next_month = dt.month + 1 if dt.month < 12 else 1
        next_year = dt.year if dt.month < 12 else dt.year + 1
        pay_dt = dt.replace(year=next_year, month=next_month, day=target_day)
    return pay_dt.strftime("%d.%m.%Y")


def parse_dd_mm_yyyy_to_date(date_str: str):
    clean = _clean_cell_str(date_str)
    if clean:
        try:
            return datetime.strptime(re.sub(r"[/\-]", ".", clean), "%d.%m.%Y").date()
        except ValueError:
            pass
    return now_my().date()


def clean_description_text(desc: str) -> str:
    s = re.sub(r"\s+", " ", str(desc or "")).strip()
    s = re.sub(
        r"^(?:being\s+payment\s+for|to\s+supply\s+(?:and\s+install)?|payment\s+for)\s+",
        "",
        s,
        flags=re.IGNORECASE,
    )
    return s[:140].strip() if s else "Items/Services"


def get_company_token(company_name: str) -> str | None:
    if is_test_company(company_name):
        return "TEST SANDBOX"
    c_clean = re.sub(r"[^A-Z0-9]", "", str(company_name).upper())
    token_checks = [
        ("MYTOWN", "MY TOWN"),
        ("PLAYGROUND", "PLAYGROUND"),
        ("VENTURE", "VENTURE"),
        ("AMAN", "AMAN"),
        ("KBM", "KBM"),
        ("TOP", "TOP"),
        ("CT", "CT"),
        ("MM", "MM"),
        ("SP", "SP"),
        ("YB", "YB"),
    ]
    for compact, canonical in token_checks:
        if f"PARENTHOOD{compact}" in c_clean:
            return canonical
    return None


def match_company_by_token(token: str) -> str | None:
    if token.upper() == "TEST SANDBOX":
        return TEST_COMPANY_NAME
    tok_clean = re.sub(r"[^a-z0-9]", "", token.lower())
    for comp in VALID_COMPANIES:
        comp_clean = re.sub(r"[^a-z0-9]", "", comp.lower())
        if f"parenthood{tok_clean}" in comp_clean:
            return comp
    return None


def get_allowed_outlets_for_company(company_name: str) -> list[str]:
    if is_test_company(company_name):
        return VALID_OUTLETS
    tok = get_company_token(company_name)
    if not tok or tok not in COMPANY_ALLOWED_OUTLET_TOKENS:
        return VALID_OUTLETS
    raw_allowed = COMPANY_ALLOWED_OUTLET_TOKENS[tok]
    matched = []
    for target in raw_allowed:
        m = match_best_dropdown(target, VALID_OUTLETS, min_score=0.4)
        if m and m not in matched:
            matched.append(m)
    return matched if matched else VALID_OUTLETS


def get_company_for_outlet(outlet_name: str) -> str | None:
    for tok, outlets in COMPANY_ALLOWED_OUTLET_TOKENS.items():
        if tok == "TEST SANDBOX":
            continue
        for o in outlets:
            m = match_best_dropdown(o, VALID_OUTLETS, min_score=0.4)
            if m == outlet_name or o.lower() == outlet_name.lower():
                return match_company_by_token(tok)
    return None


def detect_parenthood_company_from_text(text: str) -> str | None:
    if not text:
        return None
    collapsed = re.sub(r"\s+", " ", text).upper()
    if "TEST SANDBOX" in collapsed:
        return TEST_COMPANY_NAME
    entity_tokens = [
        "MY TOWN",
        "MYTOWN",
        "PLAYGROUND",
        "VENTURE",
        "AMAN",
        "KBM",
        "TOP",
        "CT",
        "MM",
        "SP",
        "YB",
    ]
    for tok in entity_tokens:
        if re.search(rf"PARENTHOOD\s+{re.escape(tok)}\b", collapsed):
            matched = match_company_by_token(tok)
            if matched:
                return matched
    return None


def parse_filename_clues(filename: str) -> tuple[str | None, str | None]:
    fn = filename.upper()
    inferred_comp = detect_parenthood_company_from_text(fn)
    inferred_outlet = None

    if not inferred_comp:
        comp_code_map = {
            "PVSB": "VENTURE",
            "PPSB": "PLAYGROUND",
            "PTOP": "TOP",
            "PMM": "MM",
            "PMT": "MY TOWN",
            "PSP": "SP",
            "PAMAN": "AMAN",
            "PCT": "CT",
            "PYB": "YB",
            "PKBM": "KBM",
        }
        for key, tok in comp_code_map.items():
            if re.search(rf"(?<![A-Z]){re.escape(key)}(?![A-Z])", fn):
                inferred_comp = match_company_by_token(tok)
                break

    outlet_keywords = [
        ("THE HILLS", "The Hills, Kuching"),
        ("HILLS", "The Hills, Kuching"),
        ("BOULEVARD KUCHING", "Boulevard, Kuching"),
        ("KUCHING", "Boulevard, Kuching"),
        ("BINTULU", "Boulevard, Bintulu"),
        ("BINTANG", "Bintang Megamall, Miri"),
        ("MIRI", "Bintang Megamall, Miri"),
        ("IMAGO", "Imago, Kota Kinabalu"),
        ("KOTA KINABALU", "Imago, Kota Kinabalu"),
        ("TOPPEN", "Toppen Shopping Centre"),
        ("JOHOR", "Toppen Shopping Centre"),
        ("MELAWATI", "Melawati Mall"),
        ("MYTOWN", "Mytown Shopping Centre"),
        ("MY TOWN", "Mytown Shopping Centre"),
        ("PETANI", "Lotus's Sg. Petani"),
        ("AMAN", "Aman Central"),
        ("I-CITY", "Central I-City"),
        ("ICITY", "Central I-City"),
        ("PUTRA", "Sunway Putra"),
        ("PYRAMID", "Sunway Pyramid"),
        ("PUCHONG", "Headquarters"),
        ("HQ", "Headquarters"),
    ]
    for kw, out in outlet_keywords:
        if re.search(rf"(?<![A-Z]){re.escape(kw)}(?![A-Z])", fn) or kw in fn:
            inferred_outlet = match_best_dropdown(out, VALID_OUTLETS, min_score=0.4) or out
            break

    return inferred_comp, inferred_outlet


def detect_outlet_from_text(raw_text: str) -> tuple[str | None, bool]:
    if not raw_text:
        return None, False
    txt = re.sub(r"\s+", " ", raw_text).upper()
    specific_mall_patterns = [
        (r"\bTHE\s+HILLS\b", "The Hills, Kuching"),
        (r"\bBOULEVARD\b.*\bKUCHING\b|\bKUCHING\b.*\bBOULEVARD\b", "Boulevard, Kuching"),
        (r"\bBOULEVARD\b.*\bBINTULU\b|\bBINTULU\b", "Boulevard, Bintulu"),
        (r"\bBINTANG\s+MEGAMALL\b|\bMIRI\b", "Bintang Megamall, Miri"),
        (r"\bIMAGO\b|\bKOTA\s+KINABALU\b", "Imago, Kota Kinabalu"),
        (r"\bTOPPEN\b|\bJOHOR\s+BAHRU\b", "Toppen Shopping Centre"),
        (r"\bMELAWATI\s+MALL\b", "Melawati Mall"),
        (r"\bMYTOWN\b|\bMY\s+TOWN\s+SHOPPING\b", "Mytown Shopping Centre"),
        (r"\bLOTUS'?S\b|\bSG\.?\s*PETANI\b|\bSUNGAI\s+PETANI\b", "Lotus's Sg. Petani"),
        (r"\bAMAN\s+CENTRAL\b|\bALOR\s+SETAR\b", "Aman Central"),
        (r"\bCENTRAL\s+I\-?CITY\b|\bSHAH\s+ALAM\b", "Central I-City"),
        (r"\bSUNWAY\s+PUTRA\b", "Sunway Putra"),
        (r"\bSUNWAY\s+PYRAMID\b|\bSPWF\d+\b", "Sunway Pyramid"),
    ]
    for pat, outlet_name in specific_mall_patterns:
        if re.search(pat, txt):
            matched = match_best_dropdown(outlet_name, VALID_OUTLETS, min_score=0.4)
            return matched or outlet_name, True

    if re.search(r"\bKUCHING\b", txt):
        matched = match_best_dropdown("Boulevard, Kuching", VALID_OUTLETS, min_score=0.4)
        return matched or "Boulevard, Kuching", False

    return None, False


def infer_outlet_from_supplier_history(
    payee: str, allowed_outlets: list[str], df_log: pd.DataFrame
) -> str | None:
    if df_log.empty or not payee or payee.upper() == "MISSING":
        return None
    clean_p = normalize_key(payee)
    if not clean_p:
        return None
    past = df_log[df_log["Status"].isin(["GENERATED", "READY TO GENERATE", "PAID"])]
    matches = []
    for _, row in past.iterrows():
        if normalize_key(row.get("Payee_Supplier", "")) == clean_p:
            out = str(row.get("Outlet", "")).strip()
            if out in allowed_outlets:
                matches.append(out)
    if matches:
        return max(set(matches), key=matches.count)
    return None


def detect_non_invoice_clues(filename: str, raw_text: str = "") -> list[str]:
    alerts = []
    top_lines = [
        ln.strip()
        for ln in raw_text.replace("--- EXTRACTED PDF TEXT (LAYOUT PRESERVED) ---", "").splitlines()
        if ln.strip()
    ][:15]
    header_block = "\n".join(top_lines)

    header_block = re.sub(
        r"(?:Quotation|Quote|Delivery\s*Order|Purchase\s*Order|Your\s*P\.?O\.?|Ref)\s*(?:No\.?|#)?\s*:\s*[^\n]+",
        "",
        header_block,
        flags=re.IGNORECASE,
    )
    combined = f"{Path(filename).stem}\n{header_block}"

    checks = [
        (r"\bDRAFT\b", "Draft Document"),
        (r"\bPROFORMA\b|\bPRO\-FORMA\b", "Proforma Invoice"),
        (r"\bQUOTATION\b|\bQUOTE\b|\bQTN\b", "Quotation"),
        (r"\bESTIMATE\b|\bCOSTING\b", "Estimate / Costing"),
        (r"\bDELIVERY\s*ORDER\b", "Delivery Order (DO)"),
        (r"\bPURCHASE\s*ORDER\b", "Purchase Order (PO)"),
        (r"\bSTATEMENT\s*OF\s*ACCOUNT\b|\bSOA\b", "Statement of Account"),
        (r"\bFOR\s*APPROVAL\s*ONLY\b|\bSAMPLE\b|\bVOID\b|\bCANCELLED\b", "Unfinalized / Void Copy"),
    ]
    for pattern, label in checks:
        if re.search(pattern, combined, re.IGNORECASE):
            if label not in alerts:
                alerts.append(label)
    return alerts


@st.cache_data(ttl=20, show_spinner=False)
def _cached_read_log_sheets() -> tuple[pd.DataFrame, pd.DataFrame]:
    if not LOG_EXCEL_FILE.exists():
        gdrive_download_file(LOG_EXCEL_FILE.name, LOG_EXCEL_FILE)
    if LOG_EXCEL_FILE.exists():
        xls = pd.ExcelFile(LOG_EXCEL_FILE)
        df_sub = (
            pd.read_excel(
                LOG_EXCEL_FILE,
                sheet_name="Submissions",
                dtype={
                    "Doc_No": str,
                    "Doc_Date": str,
                    "Submitted_Date": str,
                    "Paid_Date": str,
                    "Excel_Form_File": str,
                    "Payment_Receipt_File": str,
                },
            )
            if "Submissions" in xls.sheet_names
            else pd.DataFrame(columns=LOG_COLUMNS)
        )
        df_sub = normalize_log_dtypes(df_sub)
        df_items = (
            pd.read_excel(LOG_EXCEL_FILE, sheet_name="Item_Price_History")
            if "Item_Price_History" in xls.sheet_names
            else pd.DataFrame(columns=ITEM_HISTORY_COLS)
        )
        return df_sub, df_items
    return normalize_log_dtypes(pd.DataFrame(columns=LOG_COLUMNS)), pd.DataFrame(columns=ITEM_HISTORY_COLS)


def load_excel_sheets() -> tuple[pd.DataFrame, pd.DataFrame]:
    df_sub, df_items = _cached_read_log_sheets()
    return df_sub.copy(), df_items.copy()


def save_excel_sheets(df_sub: pd.DataFrame, df_items: pd.DataFrame) -> bool:
    try:
        df_clean = normalize_log_dtypes(df_sub)
        if not df_clean.empty:
            df_clean = df_clean[
                ~df_clean["Paying_Company"].apply(is_test_company)
            ].reset_index(drop=True)
        with pd.ExcelWriter(LOG_EXCEL_FILE, engine="openpyxl", mode="w") as writer:
            df_clean.to_excel(writer, sheet_name="Submissions", index=False)
            df_items.to_excel(writer, sheet_name="Item_Price_History", index=False)
        gdrive_upload_file(LOG_EXCEL_FILE)
        _cached_read_log_sheets.clear()
        return True
    except PermissionError:
        st.error(
            f"Cannot save '{LOG_EXCEL_FILE}' because it is currently open in Excel. "
            f"Close the workbook and try again."
        )
        return False


def normalize_key(text: str) -> str:
    s = str(text).lower().strip()
    for suffix in [
        "sdn bhd",
        "sdn. bhd.",
        "enterprise",
        "trading",
        "resources",
        "services",
        "qt:",
        "inv:",
        "no.",
    ]:
        s = s.replace(suffix, "")
    return re.sub(r"[^a-z0-9]", "", s)


def text_similarity(a: str, b: str) -> float:
    clean_a = re.sub(r"\s+", " ", str(a).lower().strip())
    clean_b = re.sub(r"\s+", " ", str(b).lower().strip())
    if not clean_a or not clean_b:
        return 0.0
    return SequenceMatcher(None, clean_a, clean_b).ratio()


def match_best_dropdown(val: str, valid_list: list[str], min_score: float = 0.45) -> str | None:
    if not valid_list or not val or str(val).strip().upper() in ("", "MISSING", "UNKNOWN", "NONE"):
        return None
    clean_v = str(val).strip().lower()
    for item in valid_list:
        if item.lower() == clean_v:
            return item
    best_item = None
    best_score = 0.0
    for item in valid_list:
        score = SequenceMatcher(None, clean_v, item.lower()).ratio()
        if score > best_score:
            best_score = score
            best_item = item
    return best_item if best_score >= min_score else None


def check_duplicates(
    df_log: pd.DataFrame,
    paying_company: str,
    outlet: str,
    payee: str,
    doc_no: str,
    amount: float,
    doc_date: str,
    remarks: str,
) -> list[str]:
    dup_alerts = []
    if df_log.empty or is_test_company(paying_company):
        return dup_alerts

    active_rows = df_log[df_log["Status"].isin(["GENERATED", "READY TO GENERATE", "PAID"])]
    if active_rows.empty:
        return dup_alerts

    clean_payee = normalize_key(payee)
    clean_doc = normalize_key(doc_no)
    clean_company = str(paying_company).strip().lower()
    clean_outlet = str(outlet).strip().lower()

    for _, row in active_rows.iterrows():
        ex_payee = normalize_key(row["Payee_Supplier"])
        ex_doc = normalize_key(row["Doc_No"])
        ex_company = str(row["Paying_Company"]).strip().lower()
        ex_outlet = str(row["Outlet"]).strip().lower()
        ex_amt = float(row.get("Full_Doc_Total_RM") or row["Amount_RM"] or 0.0)
        ex_date = str(row["Doc_Date"]).strip()
        ex_remarks = str(row["Remarks"])

        same_payee = (clean_payee == ex_payee) and bool(clean_payee)
        same_company = clean_company == ex_company
        same_outlet = clean_outlet == ex_outlet
        same_amount = abs(amount - ex_amt) < 0.01
        same_doc_no = (clean_doc == ex_doc) and bool(clean_doc) and doc_no != "MISSING"
        desc_sim = text_similarity(remarks, ex_remarks)

        if same_payee and same_doc_no:
            dup_alerts.append(
                f"Duplicate Document: '{row['Payee_Supplier']}' ({row['Doc_No']}) was already submitted in Record #{row['Record_ID']}"
            )
            break
        if same_company and same_payee and same_amount:
            dup_alerts.append(
                f"Duplicate Payment: '{row['Paying_Company']}' already has RM {amount:.2f} to '{row['Payee_Supplier']}' (Record #{row['Record_ID']})"
            )
            break
        if same_company and same_outlet and desc_sim >= 0.78:
            dup_alerts.append(
                f"Similar Item Already Submitted ({int(desc_sim*100)}% match): '{row['Outlet']}' already has '{ex_remarks}' (Record #{row['Record_ID']})"
            )
            break
        if same_company and same_outlet and same_amount and doc_date.strip() == ex_date:
            dup_alerts.append(
                f"Duplicate Entry: RM {amount:.2f} for {row['Outlet']} on {doc_date} already exists (Record #{row['Record_ID']})"
            )
            break

    return dup_alerts


def reconcile_discounts(data: dict) -> float:
    raw_text = str(data.get("_raw_doc_text", ""))
    has_disc_word = bool(
        re.search(r"\b(?:DISC\.?|DISCOUNT|LESS|REBATE)\b", raw_text, re.IGNORECASE)
    )
    total_disc = float(data.get("total_discount_rm", 0.0) or 0.0)
    line_items = data.get("line_items", []) or []

    sum_line_disc = 0.0
    for item in line_items:
        qty = float(item.get("quantity", 1.0) or 1.0)
        u_price = float(item.get("unit_price_rm", 0.0) or 0.0)
        disc_rm = float(item.get("discount_rm", 0.0) or 0.0)
        l_total = float(item.get("line_total_rm", 0.0) or 0.0)
        gross = round(qty * u_price, 2)

        if disc_rm <= 0 and gross > l_total > 0 and has_disc_word:
            inferred = round(gross - l_total, 2)
            item["discount_rm"] = inferred
            disc_rm = inferred

        sum_line_disc += disc_rm

    if sum_line_disc > 0 and total_disc <= 0:
        total_disc = round(sum_line_disc, 2)
    elif total_disc <= 0 and has_disc_word:
        sub_rm = float(data.get("subtotal_before_tax_rm", 0.0) or 0.0)
        tax_rm = float(data.get("tax_or_sst_rm", 0.0) or 0.0)
        grand_rm = float(data.get("grand_total_payable_rm", 0.0) or 0.0)
        if sub_rm > 0 and (sub_rm + tax_rm) > grand_rm > 0:
            total_disc = round((sub_rm + tax_rm) - grand_rm, 2)

    data["total_discount_rm"] = total_disc
    return total_disc


def check_overpriced_items(
    line_items: list[dict],
    df_item_hist: pd.DataFrame,
    tolerance_pct: float,
    enable_market_check: bool,
) -> list[str]:
    price_alerts = []
    for item in line_items:
        desc = str(item.get("description", ""))
        qty = float(item.get("quantity", 1.0) or 1.0)
        unit = str(item.get("unit", "unit"))
        u_price = float(item.get("unit_price_rm", 0.0) or 0.0)
        disc_rm = float(item.get("discount_rm", 0.0) or 0.0)
        l_total = float(item.get("line_total_rm", 0.0) or 0.0)
        outlier = bool(item.get("ai_market_outlier", False))
        note = str(item.get("ai_market_note", ""))

        effective_unit_price = (
            round(l_total / qty, 2)
            if (disc_rm > 0 and qty > 0 and l_total > 0)
            else u_price
        )

        if not df_item_hist.empty and effective_unit_price > 0:
            matched_prices = []
            for _, h_row in df_item_hist.iterrows():
                sim = text_similarity(desc, str(h_row["Item_Description"]))
                if sim >= 0.75 and float(h_row["Unit_Price_RM"]) > 0:
                    matched_prices.append(
                        (
                            float(h_row["Unit_Price_RM"]),
                            str(h_row["Payee_Supplier"]),
                            str(h_row["Submitted_Date"]),
                        )
                    )
            if matched_prices:
                past_prices = sorted([p[0] for p in matched_prices])
                median_past = past_prices[len(past_prices) // 2]
                pct_jump = ((effective_unit_price - median_past) / median_past) * 100
                if pct_jump > tolerance_pct:
                    ref_sup, ref_dt = matched_prices[-1][1], matched_prices[-1][2]
                    price_alerts.append(
                        f"Higher Than Past Price (+{pct_jump:.0f}%): '{desc}' is RM {effective_unit_price:.2f}/{unit} "
                        f"(previous median: RM {median_past:.2f} from {ref_sup} on {ref_dt})"
                    )

        if enable_market_check and outlier:
            price_alerts.append(
                f"Above Typical Market Rate: '{desc}' at RM {effective_unit_price:.2f}/{unit} ({note})"
            )

        if qty > 0 and u_price > 0 and l_total > 0:
            gross_line = round(qty * u_price, 2)
            net_expected = round(gross_line - disc_rm, 2)
            if abs(net_expected - l_total) > 0.15 and abs(gross_line - l_total) > 0.15:
                disc_txt = f" - RM {disc_rm:.2f} discount" if disc_rm > 0 else ""
                price_alerts.append(
                    f"Line Calculation Mismatch: '{desc}' ({qty} x RM {u_price:.2f}{disc_txt} = RM {net_expected:.2f}, but billed RM {l_total:.2f})"
                )
    return price_alerts


def run_full_validation(
    filename: str,
    data: dict,
    df_log: pd.DataFrame,
    df_item_hist: pd.DataFrame,
    tolerance_pct: float,
    enable_market_check: bool,
    max_age_days: int,
) -> tuple[str, list[str], list[str], str, str, str, str, str, float, str, float]:
    hard_blockers = []
    soft_notes = []

    fn_comp, fn_outlet = parse_filename_clues(filename)
    total_disc_rm = reconcile_discounts(data)
    raw_doc_text = str(data.get("_raw_doc_text", ""))
    payee = str(data.get("payee_supplier", "MISSING")).strip()

    scan_engine = str(data.get("_scan_engine", "AI")).strip()
    if "OFFLINE" in scan_engine.upper():
        hard_blockers.append(
            "Scanned Without AI (Offline Fallback Used) — verify supplier, invoice no., date, and total against original PDF"
        )

    raw_doc_type = str(data.get("document_type", "Unknown")).strip()
    is_draft_flag = bool(data.get("is_draft_or_unfinalized", False))
    local_non_inv = data.get("_local_non_inv_clues", [])
    is_verified_invoice = raw_doc_type.lower() in VALID_FINAL_INVOICE_TYPES

    if is_draft_flag or "Draft Document" in local_non_inv:
        hard_blockers.append(
            "Draft Document — do not release final payment until official Invoice is issued"
        )
        if "draft" not in raw_doc_type.lower():
            raw_doc_type = f"Draft ({raw_doc_type})"

    if not is_verified_invoice:
        hard_blockers.append(
            f"Not an Official Invoice (Detected: {raw_doc_type}) — select Deposit % if paying upfront, or upload final Tax Invoice"
        )
    elif local_non_inv:
        hard_warnings = [
            c
            for c in local_non_inv
            if c in ("Proforma Invoice", "Unfinalized / Void Copy", "Quotation")
        ]
        if hard_warnings:
            hard_blockers.append(
                f"Document Header Warning ({', '.join(hard_warnings)}) — confirm this is a final Invoice"
            )

    raw_billed = str(data.get("raw_billed_to_name", "MISSING")).strip()
    valid_billed = bool(data.get("billed_to_is_valid_parenthood", False))
    text_outlet, is_specific_mall = detect_outlet_from_text(raw_doc_text)
    ai_outlet_raw = str(data.get("outlet", "")).strip()
    ai_outlet_matched = match_best_dropdown(ai_outlet_raw, VALID_OUTLETS)
    ai_explicit = bool(data.get("outlet_explicitly_found", False))
    explicit_doc_outlet = (
        text_outlet if is_specific_mall else (ai_outlet_matched if ai_explicit else None)
    )

    doc_detected_comp = (
        detect_parenthood_company_from_text(raw_billed)
        or detect_parenthood_company_from_text(raw_doc_text)
        or (
            match_best_dropdown(
                str(data.get("matched_paying_company", "")) or raw_billed, VALID_COMPANIES
            )
            if valid_billed and raw_billed.upper() != "MISSING"
            else None
        )
    )

    if doc_detected_comp:
        matched_company = doc_detected_comp
        if fn_comp and fn_comp != matched_company:
            hard_blockers.append(
                f"Company Mismatch: Document shows '{matched_company}', while filename indicates '{fn_comp}'"
            )
    elif fn_comp:
        matched_company = fn_comp
        hard_blockers.append(
            f"Customer / Paying Company Not Found on Document (pre-selected '{matched_company}' from filename) — verify customer details before generating"
        )
    elif explicit_doc_outlet and get_company_for_outlet(explicit_doc_outlet):
        matched_company = get_company_for_outlet(explicit_doc_outlet)
        hard_blockers.append(
            f"Customer / Paying Company Not Found on Document (pre-selected '{matched_company}' from outlet '{explicit_doc_outlet}') — verify customer details before generating"
        )
    elif fn_outlet and get_company_for_outlet(fn_outlet):
        matched_company = get_company_for_outlet(fn_outlet)
        hard_blockers.append(
            f"Customer / Paying Company Not Found on Document (pre-selected '{matched_company}' from filename '{fn_outlet}') — verify customer details before generating"
        )
    else:
        matched_company = VALID_COMPANIES[0]
        hard_blockers.append(
            f"Customer / Paying Company Missing or Invalid ('{raw_billed}') — select the correct Paying Company"
        )

    allowed_outlets = get_allowed_outlets_for_company(matched_company)

    if len(allowed_outlets) == 1:
        expected_outlet = allowed_outlets[0]
        matched_outlet = expected_outlet
        if explicit_doc_outlet and explicit_doc_outlet != expected_outlet:
            hard_blockers.append(
                f"Company-Outlet Mismatch: '{matched_company}' only handles '{expected_outlet}', but document mentions '{explicit_doc_outlet}'"
            )
        elif fn_outlet and fn_outlet != expected_outlet:
            hard_blockers.append(
                f"Company-Outlet Mismatch: '{matched_company}' only handles '{expected_outlet}', while filename says '{fn_outlet}'"
            )
    else:
        if explicit_doc_outlet and explicit_doc_outlet not in allowed_outlets:
            matched_outlet = allowed_outlets[0]
            hard_blockers.append(
                f"Company-Outlet Mismatch: '{matched_company}' only handles {', '.join(allowed_outlets)}, not '{explicit_doc_outlet}'"
            )
        elif explicit_doc_outlet and fn_outlet and explicit_doc_outlet != fn_outlet:
            matched_outlet = explicit_doc_outlet
            hard_blockers.append(
                f"Outlet Conflict: Document specifies '{explicit_doc_outlet}', while filename says '{fn_outlet}'"
            )
        elif explicit_doc_outlet:
            matched_outlet = explicit_doc_outlet
        elif fn_outlet and fn_outlet in allowed_outlets:
            matched_outlet = fn_outlet
            if text_outlet and not is_specific_mall:
                soft_notes.append(
                    f"Outlet matched to '{matched_outlet}' from filename (document shows KBM Kuching billing address)"
                )
        elif fn_outlet and fn_outlet not in allowed_outlets:
            matched_outlet = allowed_outlets[0]
            hard_blockers.append(
                f"Company-Outlet Mismatch: '{matched_company}' only handles {', '.join(allowed_outlets)}, while filename says '{fn_outlet}'"
            )
        else:
            hist_outlet = infer_outlet_from_supplier_history(payee, allowed_outlets, df_log)
            if hist_outlet:
                matched_outlet = hist_outlet
                soft_notes.append(
                    f"Outlet auto-selected as '{matched_outlet}' based on past '{payee}' invoices"
                )
            elif text_outlet and text_outlet in allowed_outlets:
                matched_outlet = text_outlet
                soft_notes.append(
                    f"Defaulted to '{matched_outlet}' (confirm if 'The Hills, Kuching')"
                )
            else:
                matched_outlet = allowed_outlets[0]
                hard_blockers.append(
                    f"Outlet Not Specified — confirm which {matched_company} outlet ({', '.join(allowed_outlets)})"
                )

    if not payee or payee.upper() == "MISSING":
        hard_blockers.append("Supplier Name Missing — enter Payee / Supplier manually")

    inv_no = str(data.get("invoice_or_quotation_no", "MISSING")).strip()
    if not inv_no or inv_no.upper() == "MISSING" or not re.search(r"\d", inv_no):
        hard_blockers.append("Document Number Missing — enter Invoice / Quotation No. manually")

    norm_date = str(data.get("normalized_date_dd_mm_yyyy", "MISSING")).strip()
    raw_date = str(data.get("raw_date_printed", "MISSING")).strip()
    if not norm_date or norm_date.upper() == "MISSING":
        hard_blockers.append("Document Date Missing — enter Doc Date (DD.MM.YYYY)")
    else:
        try:
            clean_d = re.sub(r"[/\-]", ".", norm_date)
            parsed_dt = datetime.strptime(clean_d, "%d.%m.%Y").replace(tzinfo=MY_TZ)
            norm_date = clean_d
            today = now_my()
            if parsed_dt > today + timedelta(days=2):
                hard_blockers.append(f"Future Date Detected ({norm_date}) — verify document date")
            elif (today - parsed_dt).days > max_age_days:
                soft_notes.append(
                    f"Dated {norm_date} ({(today - parsed_dt).days} days old) — ensure not previously paid"
                )
        except ValueError:
            hard_blockers.append(f"Unreadable Date ('{raw_date}') — enter Doc Date as DD.MM.YYYY")

    sub_rm = float(data.get("subtotal_before_tax_rm", 0.0) or 0.0)
    tax_rm = float(data.get("tax_or_sst_rm", 0.0) or 0.0)
    grand_rm = float(data.get("grand_total_payable_rm", 0.0) or 0.0)

    if grand_rm <= 0:
        hard_blockers.append("Total Amount is RM 0.00 — enter the payable amount manually")
    else:
        calc_no_disc = round(sub_rm + tax_rm, 2)
        calc_with_disc = round(sub_rm - total_disc_rm + tax_rm, 2)
        if (
            sub_rm > 0
            and abs(calc_no_disc - grand_rm) > 0.05
            and abs(calc_with_disc - grand_rm) > 0.05
        ):
            disc_str = f" - Discount (RM {total_disc_rm:.2f})" if total_disc_rm > 0 else ""
            hard_blockers.append(
                f"Total Calculation Mismatch: Subtotal (RM {sub_rm:.2f}){disc_str} + Tax (RM {tax_rm:.2f}) != Total (RM {grand_rm:.2f})"
            )

    matched_prio = "15th of the month"

    detected_pct = float(data.get("detected_payment_percentage", 100.0) or 100.0)
    if detected_pct <= 0 or detected_pct > 100:
        detected_pct = 100.0

    item_summary = clean_description_text(str(data.get("item_summary", "Items/Services")))
    is_qt = any(k in raw_doc_type.lower() for k in ["quotation", "proforma", "estimate"])
    is_draft = "draft" in raw_doc_type.lower() or is_draft_flag

    if is_qt:
        doc_no_fmt = f"QT: {inv_no}"
        remarks_fmt = f"QUOTATION ({inv_no}) - {item_summary}"
    elif is_draft:
        doc_no_fmt = f"DRAFT: {inv_no}"
        remarks_fmt = f"DRAFT ({inv_no}) - {item_summary}"
    elif not is_verified_invoice:
        doc_no_fmt = inv_no
        remarks_fmt = f"[{raw_doc_type.upper()}] {item_summary}"
    else:
        doc_no_fmt = inv_no
        remarks_fmt = item_summary

    hard_blockers.extend(
        check_duplicates(
            df_log,
            matched_company,
            matched_outlet,
            payee,
            doc_no_fmt,
            grand_rm,
            norm_date,
            remarks_fmt,
        )
    )
    hard_blockers.extend(
        check_overpriced_items(
            data.get("line_items", []), df_item_hist, tolerance_pct, enable_market_check
        )
    )

    status = "REJECTED" if hard_blockers else "READY TO GENERATE"
    return (
        status,
        hard_blockers,
        soft_notes,
        doc_no_fmt,
        remarks_fmt,
        matched_company,
        matched_outlet,
        matched_prio,
        detected_pct,
        raw_doc_type,
        total_disc_rm,
    )


def merge_source_documents(
    source_paths: list[str],
    out_pdf_name: str,
    out_dir: Path | None = None,
    sync_drive: bool = True,
) -> str:
    """Stitches multiple PDF/JPG/PNG files into a single combined PDF."""
    target_dir = out_dir or UPLOAD_ARCHIVE_DIR
    try:
        from pypdf import PdfReader, PdfWriter
        writer = PdfWriter()
        added = 0
        temp_buffers = []
        for p_str in source_paths:
            p = ensure_local_file_from_drive(_clean_cell_str(p_str), UPLOAD_ARCHIVE_DIR.name)
            if not p.exists():
                continue
            ext = p.suffix.lower()
            if ext == ".pdf":
                reader = PdfReader(str(p))
                for page in reader.pages:
                    writer.add_page(page)
                    added += 1
            elif ext in (".jpg", ".jpeg", ".png"):
                with Image.open(p) as im:
                    rgb = im.convert("RGB")
                    buf = io.BytesIO()
                    rgb.save(buf, format="PDF")
                    buf.seek(0)
                    temp_buffers.append(buf)
                    reader = PdfReader(buf)
                    for page in reader.pages:
                        writer.add_page(page)
                        added += 1
        if added > 0:
            out_p = target_dir / out_pdf_name
            with open(out_p, "wb") as f_out:
                writer.write(f_out)
            if sync_drive:
                gdrive_upload_file(out_p, subfolder=target_dir.name)
            return str(out_p)
    except Exception:
        pass
    return _clean_cell_str(source_paths[0]) if source_paths else ""


def generate_pr_excel(row_dict: dict, sync_drive: bool = True) -> str:
    wb = openpyxl.load_workbook(TEMPLATE_FILE)
    ws = wb["Requisition Form"]

    req_by = _clean_cell_str(row_dict.get("Requested_By")) or "Chan Yih Haur"
    app_by = _clean_cell_str(row_dict.get("Approved_By")) or "DAN YAP / JOE SYA"
    fill_date = (
        _clean_cell_str(row_dict.get("Submitted_Date"))
        or now_my().strftime("%d.%m.%Y")
    )

    ws["B10"] = _clean_cell_str(row_dict.get("Doc_Date"))
    ws["B12"] = _clean_cell_str(row_dict.get("Paying_Company"))
    ws["B14"] = _clean_cell_str(row_dict.get("Outlet"))
    ws["B16"] = _clean_cell_str(row_dict.get("Payee_Supplier"))
    ws["B18"] = float(row_dict.get("Amount_RM") or 0.0)
    ws["B20"] = _clean_cell_str(row_dict.get("Doc_No"))

    remarks_val = _clean_cell_str(row_dict.get("Remarks"))
    ws["B21"] = remarks_val
    ws["B21"].alignment = Alignment(
        horizontal=ws["B21"].alignment.horizontal or "left",
        vertical=ws["B21"].alignment.vertical or "top",
        wrap_text=True,
    )
    approx_chars_per_line = 58
    line_count = max(
        1, (len(remarks_val) + approx_chars_per_line - 1) // approx_chars_per_line
    )
    line_count += remarks_val.count("\n")
    needed_height = max(24, line_count * 16 + 6)
    current_h = ws.row_dimensions[21].height or 24
    if needed_height > current_h:
        ws.row_dimensions[21].height = needed_height

    ws["B25"] = _clean_cell_str(row_dict.get("Requested_Payment_Date"))
    ws["F25"] = _clean_cell_str(row_dict.get("Priority"))
    ws["F27"] = "Submitted"
    ws["B31"] = req_by
    ws["F31"] = app_by

    if _clean_cell_str(ws["B32"].value) == "":
        ws["B32"] = None

    if _clean_cell_str(ws["B36"].value) == "":
        ws["B36"] = fill_date

    if SIGNATURE_IMG_FILE.exists():
        with Image.open(SIGNATURE_IMG_FILE) as pil_sig:
            sig_rgba = pil_sig.convert("RGBA")
            w_img, h_img = sig_rgba.size
            px = sig_rgba.load()

            min_x, min_y, max_x, max_y = w_img, h_img, 0, 0
            for y in range(h_img):
                for x in range(w_img):
                    r, g, b, a = px[x, y]
                    if a > 20 and not (r > 240 and g > 240 and b > 240):
                        if x < min_x:
                            min_x = x
                        if y < min_y:
                            min_y = y
                        if x > max_x:
                            max_x = x
                        if y > max_y:
                            max_y = y

            if max_x >= min_x and max_y >= min_y:
                sig_rgba = sig_rgba.crop((min_x, min_y, max_x + 1, max_y + 1))

            orig_w, orig_h = sig_rgba.size
            max_w = 125
            max_h = 44
            scale = (
                min(max_w / orig_w, max_h / orig_h)
                if orig_w > 0 and orig_h > 0
                else 1.0
            )
            target_w = max(1, round(orig_w * scale))
            target_h = max(1, round(orig_h * scale))

            sig_buf = io.BytesIO()
            sig_rgba.resize((target_w, target_h), Image.Resampling.LANCZOS).save(
                sig_buf, format="PNG"
            )
            sig_buf.seek(0)

        sig_img = XLImage(sig_buf)
        ws.add_image(sig_img, "B33")

    safe_payee = "".join(
        c for c in _clean_cell_str(row_dict.get("Payee_Supplier")) if c.isalnum() or c in (" ", "_", "-")
    ).strip()
    safe_inv = "".join(
        c for c in _clean_cell_str(row_dict.get("Doc_No")) if c.isalnum() or c in ("-", "_")
    ).strip()
    ts = now_my().strftime("%Y%m%d_%H%M%S")
    prefix = "TEST_PR" if is_test_company(str(row_dict.get("Paying_Company", ""))) else "PR"
    out_path = (
        OUTPUT_DIR / f"{prefix}_{row_dict['Record_ID']}_{ts}_{safe_payee}_{safe_inv}.xlsx"
    )
    wb.save(out_path)
    if sync_drive:
        gdrive_upload_file(out_path, subfolder=OUTPUT_DIR.name)
    return str(out_path)


# ================= PETTY CASH & CLAIM TRACKER HELPERS =================
@st.cache_data(ttl=20, show_spinner=False)
def _cached_read_petty_cash_sheets() -> tuple[pd.DataFrame, pd.DataFrame]:
    if not PETTY_CASH_EXCEL_FILE.exists():
        gdrive_download_file(PETTY_CASH_EXCEL_FILE.name, PETTY_CASH_EXCEL_FILE)
    if PETTY_CASH_EXCEL_FILE.exists():
        xls = pd.ExcelFile(PETTY_CASH_EXCEL_FILE)
        df_funds = (
            pd.read_excel(
                PETTY_CASH_EXCEL_FILE,
                sheet_name="Funds",
                dtype={"Period_Date": str, "Created_Date": str, "Finalized_Date": str},
            )
            if "Funds" in xls.sheet_names
            else pd.DataFrame(columns=PC_FUNDS_COLS)
        )
        df_entries = (
            pd.read_excel(
                PETTY_CASH_EXCEL_FILE,
                sheet_name="Entries",
                dtype={"Entry_Date": str},
            )
            if "Entries" in xls.sheet_names
            else pd.DataFrame(columns=PC_ENTRIES_COLS)
        )
    else:
        df_funds = pd.DataFrame(columns=PC_FUNDS_COLS)
        df_entries = pd.DataFrame(columns=PC_ENTRIES_COLS)

    for col in PC_FUNDS_COLS:
        if col not in df_funds.columns:
            if col == "BF_Balance_RM":
                df_funds[col] = 0.0
            elif col == "Fund_ID":
                df_funds[col] = 0
            elif col == "Ledger_Type":
                df_funds[col] = "Monthly Claim"
            else:
                df_funds[col] = ""
    for col in PC_ENTRIES_COLS:
        if col not in df_entries.columns:
            df_entries[col] = 0.0 if col in ("RM_In", "RM_Out") else (0 if col in ("Entry_ID", "Fund_ID") else "")

    if not df_funds.empty:
        df_funds["Fund_ID"] = pd.to_numeric(df_funds["Fund_ID"], errors="coerce").fillna(0).astype(int)
        df_funds["BF_Balance_RM"] = pd.to_numeric(df_funds["BF_Balance_RM"], errors="coerce").fillna(0.0)
        for c in ("Fund_Title", "Ledger_Type", "Company", "Outlet", "Period_Label", "Period_Date", "Status", "Created_Date", "Finalized_Date", "Export_XLSX", "Export_PDF", "Merged_Receipts_PDF"):
            df_funds[c] = df_funds[c].apply(_clean_cell_str).astype(object)
        df_funds["Ledger_Type"] = df_funds["Ledger_Type"].apply(
            lambda x: x if x in LEDGER_TYPE_OPTIONS else "Monthly Claim"
        )

    if not df_entries.empty:
        df_entries["Entry_ID"] = pd.to_numeric(df_entries["Entry_ID"], errors="coerce").fillna(0).astype(int)
        df_entries["Fund_ID"] = pd.to_numeric(df_entries["Fund_ID"], errors="coerce").fillna(0).astype(int)
        df_entries["RM_In"] = pd.to_numeric(df_entries["RM_In"], errors="coerce").fillna(0.0)
        df_entries["RM_Out"] = pd.to_numeric(df_entries["RM_Out"], errors="coerce").fillna(0.0)
        for c in ("Entry_Date", "Description", "Filename", "Source_File_Path", "Scan_Engine"):
            df_entries[c] = df_entries[c].apply(_clean_cell_str).astype(object)

    return df_funds, df_entries


def load_petty_cash_sheets() -> tuple[pd.DataFrame, pd.DataFrame]:
    df_funds, df_entries = _cached_read_petty_cash_sheets()
    return df_funds.copy(), df_entries.copy()


def save_petty_cash_sheets(df_funds: pd.DataFrame, df_entries: pd.DataFrame) -> bool:
    try:
        with pd.ExcelWriter(PETTY_CASH_EXCEL_FILE, engine="openpyxl", mode="w") as writer:
            df_funds.to_excel(writer, sheet_name="Funds", index=False)
            df_entries.to_excel(writer, sheet_name="Entries", index=False)
        gdrive_upload_file(PETTY_CASH_EXCEL_FILE)
        _cached_read_petty_cash_sheets.clear()
        return True
    except PermissionError:
        st.error(f"Cannot save '{PETTY_CASH_EXCEL_FILE}' because it is open in Excel.")
        return False


def generate_petty_cash_claim_excel(
    fund_row: dict, entries_df: pd.DataFrame, sync_drive: bool = True
) -> str:
    """Populates 'petty cash template.xlsx' (sheet 'new') with exact cell mapping."""
    from copy import copy

    if Path(PETTY_CASH_TEMPLATE_FILE).exists():
        wb = openpyxl.load_workbook(PETTY_CASH_TEMPLATE_FILE)
        ws = wb["new"] if "new" in wb.sheetnames else wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "new"

    comp_upper = _clean_cell_str(fund_row.get("Company")).upper() or "PARENTHOOD VENTURE SDN BHD"
    outlet_upper = _clean_cell_str(fund_row.get("Outlet")).upper()
    period_dt = parse_dd_mm_yyyy_to_date(_clean_cell_str(fund_row.get("Period_Date")))
    bf_val = float(fund_row.get("BF_Balance_RM") or 0.0)

    ws["A1"] = comp_upper
    ws["A3"] = "PETTY CASH CLAIM FORM - TECHNICIAN"
    ws["B5"] = datetime(period_dt.year, period_dt.month, period_dt.day)
    ws["E5"] = outlet_upper
    ws["B8"] = "B/F"
    ws["E8"] = bf_val

    for r in range(9, 43):
        ws.cell(r, 1).value = None
        ws.cell(r, 2).value = None
        ws.cell(r, 3).value = None
        ws.cell(r, 4).value = None
        ws.cell(r, 5).value = f"=+E{r-1}+C{r}-D{r}"

    n_items = len(entries_df)
    last_data_row = max(42, 8 + n_items)

    if last_data_row > 42:
        extra_rows = last_data_row - 42
        ws.insert_rows(43, amount=extra_rows)
        for r in range(43, last_data_row + 1):
            ws.row_dimensions[r].height = 18.0
            for c in range(1, 6):
                src_c = ws.cell(42, c)
                dst_c = ws.cell(r, c)
                if src_c.has_style:
                    dst_c.font = copy(src_c.font)
                    dst_c.border = copy(src_c.border)
                    dst_c.alignment = copy(src_c.alignment)
                    dst_c.number_format = src_c.number_format
            ws.cell(r, 5).value = f"=+E{r-1}+C{r}-D{r}"

    for idx_i, (_, er) in enumerate(entries_df.iterrows(), start=9):
        ed_date = parse_dd_mm_yyyy_to_date(_clean_cell_str(er.get("Entry_Date")))
        ws.cell(idx_i, 1).value = datetime(ed_date.year, ed_date.month, ed_date.day)
        ws.cell(idx_i, 2).value = _clean_cell_str(er.get("Description"))
        rm_in = float(er.get("RM_In") or 0.0)
        rm_out = float(er.get("RM_Out") or 0.0)
        ws.cell(idx_i, 3).value = rm_in if rm_in > 0 else None
        ws.cell(idx_i, 4).value = rm_out if rm_out > 0 else None
        ws.cell(idx_i, 5).value = f"=+E{idx_i-1}+C{idx_i}-D{idx_i}"

    total_row = last_data_row + 1
    ws.cell(total_row, 2).value = "TOTAL BALANCE"
    ws.cell(total_row, 3).value = f"=SUM(C8:C{last_data_row})"
    ws.cell(total_row, 4).value = f"=SUM(D8:D{last_data_row})"
    ws.cell(total_row, 5).value = f"=+C{total_row}-D{total_row}+E8"

    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    safe_title = "".join(
        c for c in _clean_cell_str(fund_row.get("Fund_Title")) if c.isalnum() or c in (" ", "_", "-")
    ).strip().replace(" ", "_")
    ts = now_my().strftime("%Y%m%d_%H%M%S")
    out_xlsx = PETTY_CASH_OUTPUT_DIR / f"PettyCash_{fund_row['Fund_ID']}_{safe_title}_{ts}.xlsx"
    wb.save(out_xlsx)
    if sync_drive:
        gdrive_upload_file(out_xlsx, subfolder=PETTY_CASH_OUTPUT_DIR.name)
    return str(out_xlsx)


def generate_petty_cash_claim_pdf(
    fund_row: dict, entries_df: pd.DataFrame, sync_drive: bool = True
) -> str:
    """Renders a clean portrait A4 PDF matching 'petty cash template.xlsx'."""
    from fpdf import FPDF

    def _pdf_safe(txt: str) -> str:
        return str(txt or "").encode("latin-1", "replace").decode("latin-1")

    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=14)
    pdf.add_page()

    comp_upper = _pdf_safe(_clean_cell_str(fund_row.get("Company")).upper())
    outlet_upper = _pdf_safe(_clean_cell_str(fund_row.get("Outlet")).upper())
    period_label = _pdf_safe(_clean_cell_str(fund_row.get("Period_Label")) or _clean_cell_str(fund_row.get("Period_Date")))
    bf_val = float(fund_row.get("BF_Balance_RM") or 0.0)

    pdf.set_font("Helvetica", "B", 13)
    pdf.cell(0, 7, comp_upper, ln=True)
    pdf.set_font("Helvetica", "B", 12)
    pdf.cell(0, 7, "PETTY CASH CLAIM FORM - TECHNICIAN", ln=True)
    pdf.ln(3)

    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(24, 6, "MONTH :", border=0)
    pdf.set_font("Helvetica", "", 10)
    pdf.cell(75, 6, period_label, border=0)
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(22, 6, "OUTLET :", border=0)
    pdf.set_font("Helvetica", "", 10)
    pdf.cell(0, 6, outlet_upper, ln=True)
    pdf.ln(3)

    col_w = [25, 89, 24, 24, 28]
    headers = ["DATE", "DESCRIPTION", "RM (IN)", "RM (OUT)", "BALANCE"]
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_fill_color(235, 238, 242)
    for w, h in zip(col_w, headers):
        align = "R" if "RM" in h or h == "BALANCE" else ("C" if h == "DATE" else "L")
        pdf.cell(w, 7, h, border=1, align=align, fill=True)
    pdf.ln()

    pdf.set_font("Helvetica", "B", 9.5)
    pdf.cell(col_w[0], 6.5, "", border=1)
    pdf.cell(col_w[1], 6.5, "B/F", border=1)
    pdf.cell(col_w[2], 6.5, "-", border=1, align="R")
    pdf.cell(col_w[3], 6.5, "-", border=1, align="R")
    pdf.cell(col_w[4], 6.5, f"{bf_val:,.2f}", border=1, align="R")
    pdf.ln()

    running_bal = bf_val
    total_in = 0.0
    total_out = 0.0
    pdf.set_font("Helvetica", "", 9)

    for _, er in entries_df.iterrows():
        dt_str = _pdf_safe(_clean_cell_str(er.get("Entry_Date")))
        desc_str = _pdf_safe(_clean_cell_str(er.get("Description")))[:54]
        rm_in = float(er.get("RM_In") or 0.0)
        rm_out = float(er.get("RM_Out") or 0.0)
        total_in += rm_in
        total_out += rm_out
        running_bal = round(running_bal + rm_in - rm_out, 2)

        pdf.cell(col_w[0], 6.5, dt_str, border=1, align="C")
        pdf.cell(col_w[1], 6.5, desc_str, border=1, align="L")
        pdf.cell(col_w[2], 6.5, f"{rm_in:,.2f}" if rm_in > 0 else "-", border=1, align="R")
        pdf.cell(col_w[3], 6.5, f"{rm_out:,.2f}" if rm_out > 0 else "-", border=1, align="R")
        pdf.cell(col_w[4], 6.5, f"{running_bal:,.2f}", border=1, align="R")
        pdf.ln()

    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_fill_color(242, 242, 242)
    pdf.cell(col_w[0], 7, "", border=1, fill=True)
    pdf.cell(col_w[1], 7, "TOTAL BALANCE", border=1, fill=True)
    pdf.cell(col_w[2], 7, f"{total_in:,.2f}" if total_in > 0 else "-", border=1, align="R", fill=True)
    pdf.cell(col_w[3], 7, f"{total_out:,.2f}" if total_out > 0 else "-", border=1, align="R", fill=True)
    pdf.cell(col_w[4], 7, f"{running_bal:,.2f}", border=1, align="R", fill=True)
    pdf.ln(14)

    pdf.set_font("Helvetica", "", 9.5)
    pdf.cell(95, 6, "Prepared By: ________________________", border=0)
    pdf.cell(0, 6, "Approved By: ________________________", ln=True)
    pdf.cell(95, 6, f"Date: {now_my().strftime('%d.%m.%Y')}", border=0)
    pdf.cell(0, 6, "Date:", ln=True)

    safe_title = "".join(
        c for c in _clean_cell_str(fund_row.get("Fund_Title")) if c.isalnum() or c in (" ", "_", "-")
    ).strip().replace(" ", "_")
    ts = now_my().strftime("%Y%m%d_%H%M%S")
    out_pdf = PETTY_CASH_OUTPUT_DIR / f"PettyCash_{fund_row['Fund_ID']}_{safe_title}_{ts}.pdf"
    pdf.output(str(out_pdf))
    if sync_drive:
        gdrive_upload_file(out_pdf, subfolder=PETTY_CASH_OUTPUT_DIR.name)
    return str(out_pdf)


def build_approval_listing_excel(
    df_records: pd.DataFrame, requester: str, approver: str, batch_label: str
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Payment Approval Listing"

    font_title = Font(name="Calibri", size=14, bold=True, color="000000")
    font_sub = Font(name="Calibri", size=10, italic=True, color="333333")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_body = Font(name="Calibri", size=10, color="000000")
    font_bold = Font(name="Calibri", size=10, bold=True, color="000000")
    font_urgent = Font(name="Calibri", size=10, bold=True, color="B71C1C")

    fill_hdr = PatternFill(start_color="1F1F1F", end_color="1F1F1F", fill_type="solid")
    fill_total = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
    fill_urgent = PatternFill(start_color="FFEBEE", end_color="FFEBEE", fill_type="solid")

    thin = Side(border_style="thin", color="888888")
    double_bottom = Side(border_style="double", color="000000")
    top_thin = Side(border_style="thin", color="000000")

    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_total = Border(left=thin, right=thin, top=top_thin, bottom=double_bottom)

    urgent_mask = (
        df_records["Priority"].astype(str).str.strip().str.lower() == "urgent"
    )
    urgent_count = int(urgent_mask.sum())
    urgent_total = float(df_records.loc[urgent_mask, "Amount_RM"].fillna(0.0).sum())
    urgent_sub_txt = (
        f"   |   URGENT ITEMS: {urgent_count} (RM {urgent_total:,.2f})"
        if urgent_count > 0
        else ""
    )

    ws["A1"] = "PAYMENT REQUISITION APPROVAL LISTING"
    ws["A1"].font = font_title
    ws["A2"] = (
        f"Batch / Filter: {batch_label}   |   Date: {now_my().strftime('%d.%m.%Y')}   |   Total Items: {len(df_records)}{urgent_sub_txt}"
    )
    ws["A2"].font = font_urgent if urgent_count > 0 else font_sub

    headers = [
        "No.",
        "Company",
        "Outlet",
        "Payee / Supplier",
        "Doc / Inv No.",
        "Doc Date",
        "Description",
        "Payment %",
        "Amount (RM)",
        "Payment Cycle / Due",
        "Approval Status",
    ]
    header_row = 4
    for col_idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=h_text)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.border = border_cell
        cell.alignment = Alignment(
            horizontal="center" if col_idx in (1, 6, 8, 9, 10, 11) else "left",
            vertical="center",
            wrap_text=True,
        )
    ws.row_dimensions[header_row].height = 24

    sorted_df = df_records.sort_values(
        by=["Paying_Company", "Outlet", "Record_ID"], ascending=[True, True, True]
    )

    curr_row = header_row + 1
    for seq_no, (_, r) in enumerate(sorted_df.iterrows(), start=1):
        pct_val = float(r.get("Payment_Pct") or 100.0)
        amt_val = float(r.get("Amount_RM") or 0.0)
        prio_str = _clean_cell_str(r.get("Priority"))
        pay_dt_str = _clean_cell_str(r.get("Requested_Payment_Date"))
        is_urg = prio_str.lower() == "urgent"
        cycle_display = (
            f"URGENT (Pay: {pay_dt_str})"
            if is_urg and pay_dt_str
            else ("URGENT" if is_urg else (f"{prio_str} ({pay_dt_str})" if pay_dt_str else prio_str))
        )

        vals = [
            seq_no,
            str(r.get("Paying_Company", "")),
            str(r.get("Outlet", "")),
            str(r.get("Payee_Supplier", "")),
            str(r.get("Doc_No", "")),
            str(r.get("Doc_Date", "")),
            str(r.get("Remarks", "")),
            f"{pct_val:.0f}%",
            amt_val,
            cycle_display,
            "[   ] Approved   [   ] Hold",
        ]
        for col_idx, val in enumerate(vals, start=1):
            c = ws.cell(row=curr_row, column=col_idx, value=val)
            c.font = font_urgent if (is_urg and col_idx in (9, 10)) else font_body
            if is_urg:
                c.fill = fill_urgent
            c.border = border_cell
            if col_idx == 9:
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx in (1, 6, 8, 10, 11):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[curr_row].height = 24 if is_urg else 22
        curr_row += 1

    total_row = curr_row
    ws.cell(row=total_row, column=1, value="").border = border_total
    for col_idx in range(2, 9):
        c = ws.cell(row=total_row, column=col_idx, value="")
        c.fill = fill_total
        c.border = border_total
    ws.cell(row=total_row, column=7, value="GRAND TOTAL PAYABLE (RM)").font = font_bold
    ws.cell(row=total_row, column=7).alignment = Alignment(horizontal="right", vertical="center")

    tot_cell = ws.cell(
        row=total_row,
        column=9,
        value=f"=SUM(I{header_row + 1}:I{total_row - 1})" if len(sorted_df) > 0 else 0.0,
    )
    tot_cell.font = font_bold
    tot_cell.fill = fill_total
    tot_cell.border = border_total
    tot_cell.number_format = "#,##0.00"
    tot_cell.alignment = Alignment(horizontal="right", vertical="center")

    for col_idx in (10, 11):
        c = ws.cell(row=total_row, column=col_idx, value="")
        c.fill = fill_total
        c.border = border_total
    ws.row_dimensions[total_row].height = 24

    sig_start = total_row + 3
    ws.cell(row=sig_start, column=2, value="Prepared & Verified By:").font = font_bold
    ws.cell(row=sig_start, column=7, value="Approved By:").font = font_bold

    ws.cell(row=sig_start + 3, column=2, value="____________________________").font = font_body
    ws.cell(row=sig_start + 3, column=7, value="____________________________").font = font_body

    ws.cell(row=sig_start + 4, column=2, value=f"Name: {requester}").font = font_bold
    ws.cell(row=sig_start + 4, column=7, value=f"Name: {approver}").font = font_bold

    ws.cell(row=sig_start + 5, column=2, value=f"Date: {now_my().strftime('%d.%m.%Y')}").font = font_body
    ws.cell(row=sig_start + 5, column=7, value="Date:").font = font_body

    col_widths = {
        1: 6,
        2: 30,
        3: 22,
        4: 30,
        5: 16,
        6: 13,
        7: 42,
        8: 11,
        9: 16,
        10: 24,
        11: 22,
    }
    for col_idx, width in col_widths.items():
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    out_buf = io.BytesIO()
    wb.save(out_buf)
    return out_buf.getvalue()


def build_approval_text_summary(df_records: pd.DataFrame, batch_label: str) -> str:
    sorted_df = df_records.sort_values(
        by=["Paying_Company", "Outlet", "Record_ID"], ascending=[True, True, True]
    )
    grand_total = float(sorted_df["Amount_RM"].fillna(0.0).sum())
    urgent_mask = (
        sorted_df["Priority"].astype(str).str.strip().str.lower() == "urgent"
    )
    urgent_count = int(urgent_mask.sum())
    urgent_total = float(sorted_df.loc[urgent_mask, "Amount_RM"].fillna(0.0).sum())

    lines = [
        f"PAYMENT REQUISITION APPROVAL LISTING ({batch_label})",
        f"Items: {len(sorted_df)} | Grand Total: RM {grand_total:,.2f}",
    ]
    if urgent_count > 0:
        lines.append(f"URGENT: {urgent_count} item(s) | RM {urgent_total:,.2f}")
    lines.append("------------------------------------")

    seq = 1
    for comp, grp in sorted_df.groupby("Paying_Company", sort=False):
        comp_sum = float(grp["Amount_RM"].fillna(0.0).sum())
        lines.append(f"\n[{comp} — RM {comp_sum:,.2f}]")
        for _, r in grp.iterrows():
            amt = float(r.get("Amount_RM") or 0.0)
            pct = float(r.get("Payment_Pct") or 100.0)
            pct_str = f" ({pct:.0f}%)" if pct < 100.0 else ""
            prio_str = _clean_cell_str(r.get("Priority"))
            pay_dt_str = _clean_cell_str(r.get("Requested_Payment_Date"))
            urg_part = (
                f" | URGENT (Pay: {pay_dt_str})"
                if prio_str.lower() == "urgent"
                else ""
            )
            lines.append(
                f"\n{seq}. {r.get('Payee_Supplier', '')} ({r.get('Outlet', '')})\n"
                f"   RM {amt:,.2f}{pct_str}{urg_part}\n"
                f"   {r.get('Remarks', '')} ({r.get('Doc_No', '')})"
            )
            seq += 1

    lines.append("\n------------------------------------")
    lines.append(f"GRAND TOTAL: RM {grand_total:,.2f}")
    return "\n".join(lines)


@st.cache_data(ttl=3600)
def discover_active_models(api_key: str) -> list[str]:
    models = ["gemini-3-flash-preview", "gemini-3.8-flash"]
    try:
        client = genai.Client(api_key=api_key, http_options={"timeout": 8000})
        for m in client.models.list():
            m_name = m.name.replace("models/", "")
            if (
                "gemini" in m_name
                and ("flash" in m_name or "pro" in m_name)
                and not any(
                    bad in m_name
                    for bad in [
                        "live",
                        "omni",
                        "2.0",
                        "2.5",
                        "1.5",
                        "1.0",
                        "image",
                        "audio",
                        "tts",
                        "embedding",
                        "robotics",
                        "computer-use",
                    ]
                )
                and m_name not in models
            ):
                models.append(m_name)
    except Exception:
        pass
    return models


def call_groq_text_engine(groq_key: str, text_content: str, prompt: str) -> dict | None:
    if not groq_key:
        return None
    for groq_model in ["llama-3.3-70b-versatile", "llama-3.1-8b-instant"]:
        try:
            payload = json.dumps(
                {
                    "model": groq_model,
                    "temperature": 0.0,
                    "response_format": {"type": "json_object"},
                    "messages": [
                        {
                            "role": "system",
                            "content": "Return ONLY a valid JSON object matching the exact requested keys.",
                        },
                        {"role": "user", "content": f"{prompt}\n\n{text_content}"},
                    ],
                }
            ).encode("utf-8")

            req = urllib.request.Request(
                "https://api.groq.com/openai/v1/chat/completions",
                data=payload,
                headers={
                    "Authorization": f"Bearer {groq_key.strip()}",
                    "Content-Type": "application/json",
                    "User-Agent": "Mozilla/5.0",
                },
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=15) as resp:
                body = json.loads(resp.read().decode("utf-8"))
                raw_json = body["choices"][0]["message"]["content"].strip()
                if raw_json.startswith("```"):
                    raw_json = re.sub(
                        r"^```(?:json)?\s*|\s*```$", "", raw_json, flags=re.DOTALL
                    )
                parsed = json.loads(raw_json)
                if isinstance(parsed, list) and parsed:
                    parsed = parsed[0]
                if isinstance(parsed, dict) and parsed.get("payee_supplier"):
                    return parsed
        except Exception:
            continue
    return None


def offline_regex_fallback(filename: str, text_content: str) -> dict:
    fn_comp, fn_outlet = parse_filename_clues(filename)
    txt = text_content.replace("--- EXTRACTED PDF TEXT (LAYOUT PRESERVED) ---", "").strip()
    lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]

    supplier = lines[0][:80] if lines else "MISSING"

    doc_no = "MISSING"
    inv_patterns = [
        r"(?:TAX\s*INVOICE|INVOICE|QUOTATION|INV|QT|REF|DOC)\s*(?:NO\.?|NUMBER|#|:)\s*[:\-]?\s*(?=[A-Z0-9\-\/]*\d)([A-Z0-9\-\/]{3,25})",
        r"\b(?:INV|QT|IV|R)[\-\/]?\d{3,12}\b",
    ]
    for pat in inv_patterns:
        m = re.search(pat, txt, re.IGNORECASE)
        if m:
            doc_no = (m.group(1) if m.lastindex else m.group(0)).strip()
            break

    if doc_no == "MISSING":
        fn_code = re.search(r"\b([A-Z]{1,5}[\-\/]?\d{3,10})\b", filename, re.IGNORECASE)
        if fn_code:
            doc_no = fn_code.group(1).upper()

    local_clues = detect_non_invoice_clues(filename, txt)
    is_draft = "Draft Document" in local_clues
    top_header = "\n".join(lines[:15])
    if is_draft:
        doc_type = "Draft"
    elif re.search(r"\bTAX\s*INVOICE\b", top_header, re.IGNORECASE):
        doc_type = "Tax Invoice"
    elif re.search(r"\bINVOICE\b", top_header, re.IGNORECASE):
        doc_type = "Invoice"
    elif local_clues:
        doc_type = local_clues[0]
    else:
        doc_type = "Unknown"

    date_match = re.search(r"\b(\d{1,2})[/\-\.](\d{1,2})[/\-\.](20\d{2})\b", txt)
    norm_date = (
        f"{int(date_match.group(1)):02d}.{int(date_match.group(2)):02d}.{date_match.group(3)}"
        if date_match
        else "MISSING"
    )

    amounts = [
        float(m.replace(",", ""))
        for m in re.findall(
            r"(?:RM|TOTAL|PAYABLE|NETT)\s*[:\-]?\s*(\d{1,3}(?:,\d{3})*\.\d{2})",
            txt,
            re.IGNORECASE,
        )
    ]
    grand_total = max(amounts) if amounts else 0.0

    text_outlet, is_spec = detect_outlet_from_text(txt)
    detected_comp = detect_parenthood_company_from_text(txt) or fn_comp
    return {
        "document_type": doc_type,
        "is_draft_or_unfinalized": is_draft,
        "raw_billed_to_name": detected_comp or "MISSING",
        "billed_to_is_valid_parenthood": bool(detected_comp),
        "matched_paying_company": detected_comp or VALID_COMPANIES[0],
        "outlet": text_outlet or fn_outlet or "",
        "outlet_explicitly_found": is_spec,
        "raw_date_printed": norm_date,
        "normalized_date_dd_mm_yyyy": norm_date,
        "payee_supplier": supplier,
        "invoice_or_quotation_no": doc_no,
        "subtotal_before_tax_rm": grand_total,
        "total_discount_rm": 0.0,
        "tax_or_sst_rm": 0.0,
        "grand_total_payable_rm": grand_total,
        "detected_payment_percentage": 100.0,
        "item_summary": f"Offline parsed: {Path(filename).stem}",
        "line_items": [],
        "_local_non_inv_clues": local_clues,
        "_raw_doc_text": txt,
        "_scan_engine": "OFFLINE REGEX (No AI)",
    }


def prepare_document_part(raw_bytes: bytes, suffix: str) -> tuple[types.Part | str, str]:
    mime_map = {
        ".pdf": "application/pdf",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".png": "image/png",
    }
    mime_type = mime_map.get(suffix, "application/pdf")

    if suffix == ".pdf":
        try:
            from pypdf import PdfReader

            reader = PdfReader(io.BytesIO(raw_bytes))
            pages_text = []
            for page in reader.pages:
                try:
                    t = page.extract_text(extraction_mode="layout") or ""
                except TypeError:
                    t = page.extract_text() or ""
                pages_text.append(t)
            extracted_text = "\n\n".join(pages_text).strip()
            if len(extracted_text) >= 80:
                kb_size = max(1, round(len(extracted_text.encode("utf-8")) / 1024))
                return (
                    f"--- EXTRACTED PDF TEXT (LAYOUT PRESERVED) ---\n{extracted_text}",
                    f"{kb_size} KB text",
                )
        except Exception:
            pass

    elif suffix in (".jpg", ".jpeg", ".png"):
        try:
            img = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
            if max(img.size) > 1400:
                img.thumbnail((1400, 1400))
                buf = io.BytesIO()
                img.save(buf, format="JPEG", quality=80)
                raw_bytes = buf.getvalue()
                mime_type = "image/jpeg"
        except Exception:
            pass

    size_mb = round(len(raw_bytes) / (1024 * 1024), 2)
    return types.Part.from_bytes(data=raw_bytes, mime_type=mime_type), f"{size_mb} MB"


def scan_single_file_worker(
    idx_order: int,
    filename: str,
    raw_bytes: bytes,
    api_keys_list: list[str],
    groq_key: str,
    valid_companies: list[str],
    valid_outlets: list[str],
) -> tuple[int, str, bytes, dict | None, str | None]:
    suffix = Path(filename).suffix.lower()
    doc_part, size_label = prepare_document_part(raw_bytes, suffix)
    raw_text_str = doc_part if isinstance(doc_part, str) else ""
    fn_comp, fn_outlet = parse_filename_clues(filename)
    local_non_inv_clues = detect_non_invoice_clues(filename, raw_text_str)

    hint_line = ""
    if fn_comp or fn_outlet:
        hint_line = f"Filename Clues (verify against document): Company='{fn_comp or 'Unknown'}', Outlet='{fn_outlet or 'Unknown'}'\n"

    prompt = (
        f"You are a strict senior Malaysian accounts payable auditor for 'Parenthood Venture Sdn Bhd' (indoor playground chain).\n"
        f"Filename: '{filename}'\n"
        f"{hint_line}"
        f"Valid Paying Companies: {valid_companies}\n"
        f"Valid Outlets: {valid_outlets}\n"
        f"STRICT COMPANY <-> OUTLET OWNERSHIP MAP:\n"
        f"- Parenthood Venture Sdn Bhd -> Headquarters ONLY\n"
        f"- Parenthood CT Sdn Bhd -> Central I-City ONLY\n"
        f"- Parenthood MM Sdn Bhd -> Melawati Mall ONLY\n"
        f"- Parenthood Playground Sdn Bhd -> Sunway Pyramid, Sunway Putra ONLY\n"
        f"- Parenthood My Town Sdn Bhd -> Mytown Shopping Centre ONLY\n"
        f"- Parenthood KBM Sdn Bhd -> Boulevard, Kuching | Bintang Megamall, Miri | Boulevard, Bintulu | The Hills, Kuching ONLY\n"
        f"- Parenthood Aman Sdn Bhd -> Aman Central ONLY\n"
        f"- Parenthood SP Sdn Bhd -> Lotus's Sg. Petani ONLY\n"
        f"- Parenthood YB Sdn Bhd -> Imago, Kota Kinabalu ONLY\n"
        f"- Parenthood TOP Sdn Bhd -> Toppen Shopping Centre ONLY\n\n"
        f"DOCUMENT CLASSIFICATION RULES:\n"
        f"- Look at the MAIN TOP HEADING of the document ONLY: 'Invoice', 'Tax Invoice', 'e-Invoice', 'Quotation', 'Proforma Invoice', 'Draft', 'Delivery Order', 'Purchase Order', 'Statement of Account', 'Estimate', 'Receipt', or 'Unknown'.\n"
        f"- If the top heading says 'Invoice' or 'Tax Invoice', document_type MUST be 'Invoice' or 'Tax Invoice' even if 'Quotation No:' or 'Delivery Order:' appears in a reference field.\n"
        f"- If ANY watermark/label says 'DRAFT', 'SAMPLE', 'FOR APPROVAL ONLY', or 'UNFINALIZED', set document_type='Draft' and is_draft_or_unfinalized=true.\n"
        f"PAYING COMPANY vs. OUTLET RULES:\n"
        f"- Look across ALL customer/recipient labels on the document (such as 'Bill To:', 'Name:', 'To:', 'Customer:', 'Sold To:', 'Client:', 'Attn:') and anywhere on the document body for a Parenthood Sdn Bhd company name.\n"
        f"- Put ONLY the Parenthood Sdn Bhd company name actually printed on the document into raw_billed_to_name (e.g. 'PARENTHOOD KBM SDN BHD' -> 'Parenthood KBM Sdn Bhd').\n"
        f"- If NO Parenthood company name is printed anywhere on the document (for example 'BILL TO:' or 'NAME:' is blank), set raw_billed_to_name='MISSING' and billed_to_is_valid_parenthood=false (NEVER copy a company or outlet from the filename into raw_billed_to_name).\n"
        f"- Set outlet_explicitly_found=true ONLY if a specific mall/outlet is explicitly named on the document. If only a generic city like 'KUCHING SARAWAK' is printed under the company box with NO mall name, set outlet='' and outlet_explicitly_found=false.\n\n"
        f"Return ONLY valid JSON with these exact keys:\n"
        f'{{"document_type": "Invoice|Tax Invoice|e-Invoice|Quotation|Proforma Invoice|Draft|Delivery Order|Purchase Order|Statement of Account|Estimate|Receipt|Unknown", '
        f'"is_draft_or_unfinalized": false, '
        f'"raw_billed_to_name": "exact Billed To / Customer company name printed on document, or MISSING", '
        f'"billed_to_is_valid_parenthood": true, '
        f'"matched_paying_company": "exact match from Valid Paying Companies", '
        f'"outlet": "exact match from Valid Outlets ONLY if a mall/outlet is named on the document, else empty string", '
        f'"outlet_explicitly_found": false, '
        f'"raw_date_printed": "exact date printed or MISSING", '
        f'"normalized_date_dd_mm_yyyy": "DD.MM.YYYY or MISSING", '
        f'"payee_supplier": "supplier company name from top letterhead or MISSING", '
        f'"invoice_or_quotation_no": "ONLY the alphanumeric document code (e.g. R-2020, TWT4077, IV26043 — NEVER just the word INV or QT; ignore PO/DO) or MISSING", '
        f'"subtotal_before_tax_rm": 0.0, '
        f'"total_discount_rm": 0.0, '
        f'"tax_or_sst_rm": 0.0, '
        f'"grand_total_payable_rm": 0.0, '
        f'"detected_payment_percentage": 100.0, '
        f'"item_summary": "concise 6-12 word description of work/goods", '
        f'"line_items": [{{"description": "", "quantity": 1.0, "unit": "unit", "unit_price_rm": 0.0, "discount_rm": 0.0, "line_total_rm": 0.0, "ai_market_outlier": false, "ai_market_note": ""}}]}}\n'
        f"STRICT EXTRACTION RULES:\n"
        f"1. Malaysian dates are DD/MM/YYYY -> DD.MM.YYYY.\n"
        f"2. DISCOUNTS: Check BOTH line-item columns ('DISC.', 'Disc', 'Discount', '%') AND summary lines ('Less Discount', 'Trade Discount', 'Rebate'). Extract 'discount_rm' and 'total_discount_rm' as positive numbers and put the NET discounted amount into 'line_total_rm' and 'grand_total_payable_rm'.\n"
        f"3. Never put gross/undiscounted subtotal into grand_total_payable_rm."
    )

    if isinstance(doc_part, str) and groq_key:
        parsed = call_groq_text_engine(groq_key, doc_part, prompt)
        if parsed:
            parsed["_local_non_inv_clues"] = local_non_inv_clues
            parsed["_raw_doc_text"] = raw_text_str
            parsed["_scan_engine"] = "Groq AI"
            return idx_order, filename, raw_bytes, parsed, None

    for key_item in api_keys_list:
        models_to_try = discover_active_models(key_item)
        client = genai.Client(
            api_key=key_item,
            http_options={
                "timeout": 18000,
                "retry_options": {"attempts": 1},
            },
        )
        for target_model in models_to_try:
            try:
                resp = client.models.generate_content(
                    model=target_model,
                    contents=[doc_part, prompt],
                    config={
                        "response_mime_type": "application/json",
                        "temperature": 0.0,
                    },
                )
                raw_json = resp.text.strip()
                if raw_json.startswith("```"):
                    raw_json = re.sub(
                        r"^```(?:json)?\s*|\s*```$", "", raw_json, flags=re.DOTALL
                    )
                parsed = json.loads(raw_json)
                if isinstance(parsed, list) and parsed:
                    parsed = parsed[0]
                parsed["_local_non_inv_clues"] = local_non_inv_clues
                parsed["_raw_doc_text"] = raw_text_str
                parsed["_scan_engine"] = f"Gemini AI ({target_model})"
                return idx_order, filename, raw_bytes, parsed, None
            except Exception as e:
                err_str = str(e)
                if any(k in err_str for k in ["429", "RESOURCE_EXHAUSTED", "404", "NOT_FOUND"]):
                    continue
                time.sleep(0.4 + random.uniform(0.1, 0.5))
                continue

    if isinstance(doc_part, str):
        return idx_order, filename, raw_bytes, offline_regex_fallback(filename, doc_part), None

    return (
        idx_order,
        filename,
        raw_bytes,
        None,
        f"Image/scanned PDF vision quota reached ({size_label}). Add another comma-separated Vision key in the sidebar.",
    )


def execute_batch_generation_and_email(
    df_cur: pd.DataFrame,
    df_items_cur: pd.DataFrame,
    target_rows: pd.DataFrame,
    today_str: str,
    default_pay_date: str,
    auto_sync_pay_date: bool,
    auto_send_email: bool,
    cpanel_host: str,
    cpanel_port: int,
    cpanel_user: str,
    cpanel_pass: str,
    cpanel_ssl: bool,
    cpanel_global_cc: str,
    save_webmail_sent: bool,
):
    df_cur = normalize_log_dtypes(df_cur)
    routing_map = load_email_routing()
    new_hist_rows = []
    generated_records = []
    gen_failed_ids = set()
    test_record_ids = set()
    batch_errors = []

    for idx, r in target_rows.iterrows():
        rid = int(r["Record_ID"])
        is_rej = r["Status"] == "REJECTED"
        prev_flags = str(r.get("Validation_Flags") or "")

        ed_comp = st.session_state.get(f"c_{rid}", r["Paying_Company"])
        ed_out = st.session_state.get(f"o_{rid}", r["Outlet"])
        ed_no = st.session_state.get(f"n_{rid}", str(r["Doc_No"]))
        ed_full_total = float(
            st.session_state.get(
                f"ft_{rid}",
                float(r.get("Full_Doc_Total_RM") or r.get("Amount_RM") or 0.0),
            )
        )

        pct_choice = st.session_state.get(f"pct_sel_{rid}", "100% (Full Settlement)")
        if pct_choice == "Custom %":
            active_pct = float(st.session_state.get(f"cust_pct_{rid}", 50.0))
        else:
            active_pct = PCT_CHOICE_MAP.get(pct_choice, 100.0)

        calc_payable = round(ed_full_total * (active_pct / 100.0), 2)
        amt_key = f"a_{rid}_{active_pct}"
        ed_amt = float(st.session_state.get(amt_key, calc_payable))
        ed_prio = st.session_state.get(f"p_{rid}", r["Priority"])
        ed_payee = st.session_state.get(f"s_{rid}", str(r["Payee_Supplier"]))
        ed_date = st.session_state.get(f"d_{rid}", str(r["Doc_Date"]))

        base_remark = str(r["Remarks"])
        if active_pct < 100.0 and f"[{active_pct:.0f}%" not in base_remark:
            default_rem = f"[{active_pct:.0f}% PAYMENT of RM {ed_full_total:,.2f}] {base_remark}"
        else:
            default_rem = base_remark
        ed_rem = st.session_state.get(f"r_{rid}_{active_pct}", default_rem)

        if ed_prio == "Urgent" and f"urg_dt_{rid}" in st.session_state:
            urg_picked = st.session_state[f"urg_dt_{rid}"]
            final_pay_date = (
                urg_picked.strftime("%d.%m.%Y")
                if hasattr(urg_picked, "strftime")
                else str(urg_picked)
            )
        elif auto_sync_pay_date:
            final_pay_date = calc_date_for_priority(ed_prio, default_pay_date)
        else:
            final_pay_date = default_pay_date

        is_test_row = is_test_company(str(ed_comp))

        df_cur.at[idx, "Paying_Company"] = str(ed_comp)
        df_cur.at[idx, "Outlet"] = str(ed_out)
        df_cur.at[idx, "Payee_Supplier"] = str(ed_payee)
        df_cur.at[idx, "Doc_No"] = str(ed_no)
        df_cur.at[idx, "Full_Doc_Total_RM"] = float(ed_full_total)
        df_cur.at[idx, "Payment_Pct"] = float(active_pct)
        df_cur.at[idx, "Amount_RM"] = float(ed_amt)
        df_cur.at[idx, "Doc_Date"] = str(ed_date)
        df_cur.at[idx, "Priority"] = str(ed_prio)
        df_cur.at[idx, "Requested_Payment_Date"] = str(final_pay_date)
        df_cur.at[idx, "Remarks"] = str(ed_rem)

        try:
            excel_path = generate_pr_excel(df_cur.loc[idx].to_dict(), sync_drive=not is_test_row)
            df_cur.at[idx, "Submitted_Date"] = str(today_str)
            df_cur.at[idx, "Status"] = "GENERATED"
            df_cur.at[idx, "Excel_Form_File"] = str(excel_path)
            if is_rej:
                df_cur.at[idx, "Validation_Flags"] = (
                    f"Verified & batch-approved ({prev_flags})"
                )
            if is_test_row:
                test_record_ids.add(rid)
            elif (
                "pending_line_items" in st.session_state
                and rid in st.session_state["pending_line_items"]
            ):
                new_hist_rows.extend(st.session_state["pending_line_items"][rid])
            generated_records.append(df_cur.loc[idx].to_dict())
        except Exception as gen_err:
            gen_failed_ids.add(rid)
            df_cur.at[idx, "Status"] = "REJECTED"
            df_cur.at[idx, "Validation_Flags"] = f"Form Generation Failed: {gen_err}"
            batch_errors.append(
                f"#{rid} ({ed_payee}): Voucher generation failed — {gen_err}"
            )

    email_notices = []
    if auto_send_email and generated_records:
        batch_res = send_batch_prs_via_cpanel_smtp(
            cpanel_host,
            int(cpanel_port),
            cpanel_user,
            cpanel_pass,
            cpanel_ssl,
            generated_records,
            routing_map,
            cpanel_global_cc,
            save_webmail_sent,
        )
        for rec in generated_records:
            rid = int(rec["Record_ID"])
            ok, msg = batch_res.get(rid, (False, "Not processed"))
            row_idx = df_cur[df_cur["Record_ID"] == rid].index[0]
            df_cur.at[row_idx, "Email_Status"] = (
                f"SENT ({msg})" if ok else f"FAILED ({msg})"
            )
            email_notices.append(
                (ok, f"#{rid} [{rec['Paying_Company']}] ({rec['Payee_Supplier']}): {msg}")
            )
            if not ok:
                batch_errors.append(
                    f"#{rid} [{rec['Paying_Company']}] ({rec['Payee_Supplier']}): Dispatch failed — {msg}"
                )
    else:
        for rec in generated_records:
            rid = int(rec["Record_ID"])
            row_idx = df_cur[df_cur["Record_ID"] == rid].index[0]
            df_cur.at[row_idx, "Email_Status"] = "SKIPPED"

    if test_record_ids:
        df_cur = df_cur[~df_cur["Record_ID"].isin(test_record_ids)].reset_index(drop=True)

    df_items_updated = pd.concat(
        [df_items_cur, pd.DataFrame(new_hist_rows)], ignore_index=True
    )
    if save_excel_sheets(df_cur, df_items_updated):
        st.session_state["last_email_notices"] = email_notices
        st.session_state["last_batch_errors"] = batch_errors

        remaining_after = df_cur[
            df_cur["Record_ID"].isin(st.session_state.get("active_batch_ids", []))
            & df_cur["Status"].isin(["READY TO GENERATE", "REJECTED"])
        ]
        if remaining_after.empty and not gen_failed_ids:
            st.session_state["active_batch_ids"] = []
            st.session_state["hide_pending_queue"] = False
            st.session_state["uploader_key"] = st.session_state.get("uploader_key", 0) + 1
        st.rerun()


# ================= SIDEBAR CONTROLS =================
st.sidebar.header("Portal Configuration")
with st.sidebar.expander("Signatories & Settlement Cycle", expanded=True):
    default_requester = st.text_input("Prepared / Requested By", value="Chan Yih Haur")
    default_approver = st.text_input("Authorized / Approved By", value="DAN YAP / JOE SYA")
    DEFAULT_PRIORITY, AUTO_NEXT_PAY_DATE = get_next_payment_cycle()
    default_pay_date = st.text_input(
        "Default Settlement Date (DD.MM.YYYY)", value=AUTO_NEXT_PAY_DATE
    )
    auto_sync_pay_date = st.checkbox(
        "Auto-Sync Date on Cycle Change", value=True
    )

with st.sidebar.expander("cPanel SMTP Dispatch", expanded=False):
    auto_send_email = st.checkbox(
        "Auto-Dispatch Requisitions to Accounts", value=True
    )
    save_webmail_sent = st.checkbox(
        "Archive Copy in Webmail 'Sent' Folder", value=True
    )
    cpanel_host = st.text_input(
        "SMTP Host",
        value=get_secret_val("CPANEL_SMTP_HOST", "mail.theparenthood.com.my"),
    )
    cpanel_port = st.number_input(
        "SMTP Port", min_value=25, max_value=2525, value=587
    )
    cpanel_ssl = st.checkbox("Use Direct SSL (Port 465)", value=False)
    cpanel_user = st.text_input(
        "Sender Email",
        value=get_secret_val("CPANEL_EMAIL_USER", "yih.haur@theparenthood.com.my"),
    )
    cpanel_pass = st.text_input(
        "Email Password",
        value=get_secret_val("CPANEL_EMAIL_PASS", ""),
        type="password",
    )
    cpanel_global_cc = st.text_input(
        "Always CC (comma-separated)",
        value=get_secret_val("CPANEL_GLOBAL_CC", ""),
    )
    if st.button("Verify SMTP Connection", use_container_width=True):
        if not cpanel_host or not cpanel_user or not cpanel_pass:
            st.error("Enter SMTP Host, Sender Email, and Password first.")
        else:
            with st.spinner("Testing SMTP connection..."):
                try:
                    srv, used_port = open_cpanel_smtp_connection(
                        cpanel_host, int(cpanel_port), cpanel_user, cpanel_pass, cpanel_ssl
                    )
                    srv.quit()
                    st.success(f"Connected (Port {used_port}).")
                except Exception as smtp_err:
                    st.error(f"Connection failed: {smtp_err}")

with st.sidebar.expander("AI Keys & Audit Thresholds", expanded=False):
    api_key_raw = st.text_input(
        "Primary Vision/OCR Key(s)",
        value=get_secret_val("GEMINI_API_KEY", ""),
        type="password",
    )
    groq_api_key = st.text_input(
        "Secondary Text Engine Key",
        value=get_secret_val("GROQ_API_KEY", ""),
        type="password",
    )
    price_tolerance = st.slider(
        "Unit Rate Variance Alert (%)", min_value=5, max_value=50, value=20
    )
    max_doc_age_days = st.number_input(
        "Invoice Aging Alert (Days)", min_value=15, max_value=365, value=60
    )
    enable_market_check = st.checkbox(
        "Flag Suspect Market Rates", value=True
    )

gdrive_srv, gdrive_fid = get_gdrive_client()
current_my_now = now_my()
today_str = current_my_now.strftime("%d.%m.%Y")

drive_chip_class = "meta-chip-sync" if (gdrive_srv and gdrive_fid) else "meta-chip-local"
drive_chip_label = "Drive Synced" if (gdrive_srv and gdrive_fid) else "Local Storage"

st.markdown(
    f"""
    <div class="portal-header">
        <div>
            <div class="portal-eyebrow">Parenthood Venture Sdn Bhd</div>
            <div class="portal-title">Finance &amp; Petty Cash Portal</div>
            <div class="portal-subtitle">Payment Requisition Audit, Accounts Dispatch &amp; Claim Ledger</div>
        </div>
        <div class="portal-meta">
            <span class="meta-chip">{current_my_now.strftime('%d %b %Y, %H:%M')} MYT</span>
            <span class="meta-chip">Cycle: {DEFAULT_PRIORITY} ({default_pay_date})</span>
            <span class="meta-chip {drive_chip_class}">{drive_chip_label}</span>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

tab_upload, tab_log, tab_petty_cash, tab_admin = st.tabs(
    [
        "Requisitions",
        "Register & Approvals",
        "Petty Cash & Claims",
        "Admin & Benchmarks",
    ]
)

# ================= TAB 1: REQUISITIONS =================
with tab_upload:
    render_section_header(
        "Invoice & Quotation Audit",
        f"Validates entity-outlet ownership, tax/discount math, duplicates, and >{price_tolerance}% unit rate variances.",
    )

    if "uploader_key" not in st.session_state:
        st.session_state["uploader_key"] = 0

    uploaded_files = st.file_uploader(
        "Upload Supplier Documents (PDF / JPG / PNG)",
        type=["pdf", "jpg", "jpeg", "png"],
        accept_multiple_files=True,
        key=f"inv_uploader_{st.session_state['uploader_key']}",
    )

    if st.button("Audit & Validate Batch", type="primary", disabled=not uploaded_files, use_container_width=True):
        keys_list = [k.strip() for k in api_key_raw.split(",") if k.strip()]
        if not keys_list and not groq_api_key.strip():
            st.error("Enter at least one API Key in the left sidebar first.")
        elif not Path(TEMPLATE_FILE).exists():
            st.error(f"Template '{TEMPLATE_FILE}' not found in the application folder.")
        else:
            df_log, df_items = load_excel_sheets()
            next_id = int(df_log["Record_ID"].max()) + 1 if not df_log.empty else 1

            total_files = len(uploaded_files)
            file_jobs = [(i, uf.name, uf.read()) for i, uf in enumerate(uploaded_files)]
            scan_results = []
            failed_files = []
            completed_count = 0
            t0 = time.time()

            with st.status(
                f"Auditing {total_files} document(s)...",
                expanded=True,
            ) as ai_status:
                progress = st.progress(0)

                with ThreadPoolExecutor(max_workers=MAX_PARALLEL_SCANS) as executor:
                    futures = [
                        executor.submit(
                            scan_single_file_worker,
                            idx_order,
                            fname,
                            fbytes,
                            keys_list,
                            groq_api_key.strip(),
                            VALID_COMPANIES,
                            VALID_OUTLETS,
                        )
                        for idx_order, fname, fbytes in file_jobs
                    ]
                    for fut in as_completed(futures):
                        idx_order, fname, fbytes, parsed_dict, err_msg = fut.result()
                        completed_count += 1
                        progress.progress(completed_count / total_files)
                        elapsed = round(time.time() - t0, 1)
                        ai_status.update(
                            label=f"Auditing... ({completed_count}/{total_files}, {elapsed}s)",
                            state="running",
                        )
                        engine_tag = (
                            parsed_dict.get("_scan_engine", "AI")
                            if parsed_dict
                            else "Failed"
                        )
                        st.write(
                            f"**{fname}** — {engine_tag} ({completed_count}/{total_files})"
                        )
                        if parsed_dict is not None:
                            scan_results.append((idx_order, fname, fbytes, parsed_dict))
                        else:
                            failed_files.append((fname, err_msg))

                total_sec = round(time.time() - t0, 1)
                ai_status.update(
                    label=f"Audited {len(scan_results)}/{total_files} document(s) in {total_sec}s",
                    state="complete",
                    expanded=False,
                )

            scan_results.sort(key=lambda x: x[0])
            new_sub_rows = []
            current_batch_ids = []
            if "pending_line_items" not in st.session_state:
                st.session_state["pending_line_items"] = {}
            if "uploaded_doc_bytes" not in st.session_state:
                st.session_state["uploaded_doc_bytes"] = {}

            for _, fname, fbytes, extracted in scan_results:
                combined_log = normalize_log_dtypes(
                    pd.concat([df_log, pd.DataFrame(new_sub_rows)], ignore_index=True)
                )
                (
                    status,
                    hard_blockers,
                    soft_notes,
                    doc_no_fmt,
                    remarks_fmt,
                    matched_comp,
                    matched_out,
                    matched_prio,
                    detected_pct,
                    classified_doc_type,
                    total_disc_rm,
                ) = run_full_validation(
                    fname,
                    extracted,
                    combined_log,
                    df_items,
                    price_tolerance,
                    enable_market_check,
                    int(max_doc_age_days),
                )

                safe_orig_name = f"INV_{next_id}_{Path(fname).name}"
                saved_src_path = UPLOAD_ARCHIVE_DIR / safe_orig_name
                saved_src_path.write_bytes(fbytes)
                if not is_test_company(matched_comp):
                    gdrive_upload_file(saved_src_path, subfolder=UPLOAD_ARCHIVE_DIR.name)
                st.session_state["uploaded_doc_bytes"][next_id] = (fname, fbytes)

                full_total_rm = float(
                    extracted.get("grand_total_payable_rm", 0.0) or 0.0
                )
                payable_rm = round(full_total_rm * (detected_pct / 100.0), 2)

                line_items = extracted.get("line_items", []) or []
                summary_parts = []
                for it in line_items:
                    qty = float(it.get("quantity", 1) or 1)
                    unit = it.get("unit", "unit")
                    up = float(it.get("unit_price_rm", 0) or 0)
                    disc = float(it.get("discount_rm", 0) or 0)
                    lt = float(it.get("line_total_rm", 0) or 0)
                    disc_tag = f" - RM{disc:.2f} disc = RM{lt:.2f}" if disc > 0 else ""
                    summary_parts.append(
                        f"{it.get('description', '')} ({qty} {unit} @ RM{up:.2f}{disc_tag})"
                    )
                if not summary_parts and total_disc_rm > 0:
                    summary_parts.append(f"Total Discount Applied: RM {total_disc_rm:.2f}")
                items_summary_str = " | ".join(summary_parts)

                row_data = {
                    "Record_ID": next_id,
                    "Submitted_Date": "",
                    "Paid_Date": "",
                    "Status": status,
                    "Scan_Engine": str(extracted.get("_scan_engine", "AI")),
                    "Email_Status": "PENDING",
                    "Validation_Flags": "; ".join(hard_blockers)
                    if hard_blockers
                    else "Passed all checks",
                    "Soft_Notes": "; ".join(soft_notes) if soft_notes else "",
                    "Filename": fname,
                    "Source_File_Path": str(saved_src_path),
                    "Payment_Receipt_File": "",
                    "Doc_Type": classified_doc_type,
                    "Doc_Date": str(
                        extracted.get("normalized_date_dd_mm_yyyy", "MISSING")
                    ),
                    "Paying_Company": matched_comp,
                    "Outlet": matched_out,
                    "Payee_Supplier": str(extracted.get("payee_supplier", "MISSING")),
                    "Doc_No": doc_no_fmt,
                    "Subtotal_RM": float(
                        extracted.get("subtotal_before_tax_rm", 0.0) or 0.0
                    ),
                    "Discount_RM": total_disc_rm,
                    "Tax_RM": float(extracted.get("tax_or_sst_rm", 0.0) or 0.0),
                    "Full_Doc_Total_RM": full_total_rm,
                    "Payment_Pct": detected_pct,
                    "Amount_RM": payable_rm,
                    "Priority": matched_prio,
                    "Requested_Payment_Date": default_pay_date,
                    "Requested_By": default_requester,
                    "Approved_By": default_approver,
                    "Remarks": remarks_fmt,
                    "Line_Items_Summary": items_summary_str,
                    "Excel_Form_File": "",
                }

                hist_rows = []
                for it in line_items:
                    qty = float(it.get("quantity", 1.0) or 1.0)
                    up = float(it.get("unit_price_rm", 0.0) or 0.0)
                    disc = float(it.get("discount_rm", 0.0) or 0.0)
                    lt = float(it.get("line_total_rm", 0.0) or 0.0)
                    net_up = round(lt / qty, 2) if (disc > 0 and qty > 0 and lt > 0) else up
                    hist_rows.append(
                        {
                            "Record_ID": next_id,
                            "Submitted_Date": today_str,
                            "Outlet": matched_out,
                            "Payee_Supplier": str(
                                extracted.get("payee_supplier", "MISSING")
                            ),
                            "Item_Description": str(it.get("description", "")),
                            "Quantity": qty,
                            "Unit": str(it.get("unit", "unit")),
                            "Unit_Price_RM": net_up,
                            "Line_Total_RM": lt,
                        }
                    )
                st.session_state["pending_line_items"][next_id] = hist_rows

                new_sub_rows.append(row_data)
                current_batch_ids.append(next_id)
                next_id += 1

            st.session_state["active_batch_ids"] = current_batch_ids
            st.session_state["hide_pending_queue"] = False

            if new_sub_rows:
                with st.spinner("Saving audit results..."):
                    df_log_updated = normalize_log_dtypes(
                        pd.concat([df_log, pd.DataFrame(new_sub_rows)], ignore_index=True)
                    )
                    save_excel_sheets(df_log_updated, df_items)

            for fname, err_msg in failed_files:
                st.error(f"Could not audit **{fname}**: {err_msg}")

    with st.expander("Non-Invoice / Reimbursement Requisition", expanded=False):
        mc1, mc2 = st.columns(2)
        pc_comp = mc1.selectbox(
            "Paying Entity",
            VALID_COMPANIES,
            index=0,
            key="pc_comp",
        )
        pc_out = mc2.selectbox(
            "Outlet",
            VALID_OUTLETS,
            index=0,
            key="pc_out",
        )

        if is_test_company(pc_comp):
            st.info(
                f"**Sandbox Test Mode:** Selecting **{TEST_COMPANY_NAME}** sends a `[TEST EMAIL — DO NOT PROCESS]` email with the PR form attached, without saving any record."
            )

        pc_allowed = get_allowed_outlets_for_company(pc_comp)
        if pc_out not in pc_allowed:
            st.warning(
                f"Entity-Outlet Mismatch: **{pc_comp}** maps to **{', '.join(pc_allowed)}**."
            )

        mc3, mc4 = st.columns(2)
        pc_payee = mc3.text_input(
            "Payee / Claimant",
            value=default_requester,
            key="pc_payee",
        )
        default_pc_ref = f"PC-{now_my().strftime('%Y%m%d')}-01"
        pc_doc_no = mc4.text_input(
            "Voucher / Reference No.",
            value=default_pc_ref,
            key="pc_doc_no",
        )

        mc5, mc6 = st.columns(2)
        pc_doc_date = mc5.text_input(
            "Voucher Date (DD.MM.YYYY)",
            value=today_str,
            key="pc_doc_date",
        )
        pc_amount = mc6.number_input(
            "Net Payable (RM)",
            min_value=0.0,
            value=0.0,
            step=10.0,
            key="pc_amount",
        )

        mc7, mc8 = st.columns(2)
        pc_prio = mc7.selectbox(
            "Settlement Cycle",
            VALID_PRIORITIES,
            index=VALID_PRIORITIES.index("15th of the month"),
            key="pc_prio",
        )
        pc_remarks = mc8.text_input(
            "Particulars / Remarks",
            placeholder="e.g. Outlet maintenance consumables",
            key="pc_remarks",
        )

        if pc_prio == "Urgent":
            pc_urg_dt = st.date_input(
                "Target Settlement Date",
                value=now_my().date(),
                format="DD/MM/YYYY",
                key="pc_urg_dt",
            )

        pc_btn_label = "Issue & Dispatch PR" if auto_send_email else "Issue PR Voucher"
        if st.button(pc_btn_label, type="primary", key="create_pc_btn", use_container_width=True):
            if not Path(TEMPLATE_FILE).exists():
                st.error(f"Template '{TEMPLATE_FILE}' not found in the application folder.")
            elif not _clean_cell_str(pc_payee):
                st.error("Enter Payee / Claimant first.")
            elif not _clean_cell_str(pc_doc_no):
                st.error("Enter Voucher / Reference No. first.")
            elif float(pc_amount) <= 0:
                st.error("Enter a Net Payable amount greater than RM 0.00.")
            elif not _clean_cell_str(pc_remarks):
                st.error("Enter Particulars / Remarks first.")
            else:
                with st.spinner("Generating PR voucher and dispatching..."):
                    df_log_pc, df_items_pc = load_excel_sheets()
                    new_pc_id = (
                        int(df_log_pc["Record_ID"].max()) + 1 if not df_log_pc.empty else 1
                    )

                    if pc_prio == "Urgent" and "pc_urg_dt" in st.session_state:
                        picked_dt = st.session_state["pc_urg_dt"]
                        pc_pay_date = (
                            picked_dt.strftime("%d.%m.%Y")
                            if hasattr(picked_dt, "strftime")
                            else str(picked_dt)
                        )
                    elif auto_sync_pay_date:
                        pc_pay_date = calc_date_for_priority(pc_prio, default_pay_date)
                    else:
                        pc_pay_date = default_pay_date

                    is_pc_test = is_test_company(pc_comp)
                    pc_row = {
                        "Record_ID": new_pc_id,
                        "Submitted_Date": today_str,
                        "Paid_Date": "",
                        "Status": "GENERATED",
                        "Scan_Engine": "Manual (No Invoice)",
                        "Email_Status": "PENDING",
                        "Validation_Flags": "Passed all checks (Petty Cash / No Invoice)",
                        "Soft_Notes": "No supplier invoice attached (Petty Cash / Manual Claim)",
                        "Filename": "No Invoice (Petty Cash)",
                        "Source_File_Path": "",
                        "Payment_Receipt_File": "",
                        "Doc_Type": "Petty Cash / Manual Claim",
                        "Doc_Date": _clean_cell_str(pc_doc_date),
                        "Paying_Company": pc_comp,
                        "Outlet": pc_out,
                        "Payee_Supplier": _clean_cell_str(pc_payee),
                        "Doc_No": _clean_cell_str(pc_doc_no),
                        "Subtotal_RM": float(pc_amount),
                        "Discount_RM": 0.0,
                        "Tax_RM": 0.0,
                        "Full_Doc_Total_RM": float(pc_amount),
                        "Payment_Pct": 100.0,
                        "Amount_RM": float(pc_amount),
                        "Priority": pc_prio,
                        "Requested_Payment_Date": pc_pay_date,
                        "Requested_By": default_requester,
                        "Approved_By": default_approver,
                        "Remarks": _clean_cell_str(pc_remarks),
                        "Line_Items_Summary": _clean_cell_str(pc_remarks),
                        "Excel_Form_File": "",
                    }

                    try:
                        pc_excel_path = generate_pr_excel(pc_row, sync_drive=not is_pc_test)
                        pc_row["Excel_Form_File"] = str(pc_excel_path)

                        email_notices_pc = []
                        batch_errors_pc = []
                        if auto_send_email:
                            routing_map = load_email_routing()
                            res_map = send_batch_prs_via_cpanel_smtp(
                                cpanel_host,
                                int(cpanel_port),
                                cpanel_user,
                                cpanel_pass,
                                cpanel_ssl,
                                [pc_row],
                                routing_map,
                                cpanel_global_cc,
                                save_webmail_sent,
                            )
                            ok, msg = res_map.get(new_pc_id, (False, "Not processed"))
                            pc_row["Email_Status"] = (
                                f"SENT ({msg})" if ok else f"FAILED ({msg})"
                            )
                            email_notices_pc.append(
                                (ok, f"#{new_pc_id} [{pc_comp}] ({pc_payee}): {msg}")
                            )
                            if not ok:
                                batch_errors_pc.append(
                                    f"#{new_pc_id} [{pc_comp}] ({pc_payee}): Dispatch failed — {msg}"
                                )
                        else:
                            pc_row["Email_Status"] = "SKIPPED"

                        if is_pc_test:
                            st.session_state["last_email_notices"] = email_notices_pc
                            st.session_state["last_batch_errors"] = batch_errors_pc
                            st.rerun()
                        else:
                            df_log_pc_updated = normalize_log_dtypes(
                                pd.concat([df_log_pc, pd.DataFrame([pc_row])], ignore_index=True)
                            )
                            if save_excel_sheets(df_log_pc_updated, df_items_pc):
                                st.session_state["last_email_notices"] = email_notices_pc
                                st.session_state["last_batch_errors"] = batch_errors_pc
                                st.rerun()
                    except Exception as pc_err:
                        st.error(f"Could not generate requisition voucher: {pc_err}")

    df_cur, df_items_cur = load_excel_sheets()
    active_ids = st.session_state.get("active_batch_ids", [])

    if not df_cur.empty:
        if active_ids:
            pending_queue = df_cur[
                df_cur["Record_ID"].isin(active_ids)
                & df_cur["Status"].isin(["READY TO GENERATE", "REJECTED"])
            ]
        elif not st.session_state.get("hide_pending_queue", False):
            pending_queue = df_cur[
                df_cur["Status"].isin(["READY TO GENERATE", "REJECTED"])
            ]
        else:
            pending_queue = pd.DataFrame()
    else:
        pending_queue = pd.DataFrame()

    if pending_queue.empty and not df_cur.empty:
        ungenerated_cnt = int(
            df_cur["Status"].isin(["READY TO GENERATE", "REJECTED"]).sum()
        )
        if ungenerated_cnt > 0:
            if st.button(
                f"Resume {ungenerated_cnt} Pending Requisition(s)",
                key="resume_pending_btn",
                use_container_width=True,
            ):
                st.session_state["hide_pending_queue"] = False
                st.session_state["active_batch_ids"] = (
                    df_cur[df_cur["Status"].isin(["READY TO GENERATE", "REJECTED"])]["Record_ID"]
                    .astype(int)
                    .tolist()
                )
                st.rerun()

    if not pending_queue.empty:
        ready_cnt = int((pending_queue["Status"] == "READY TO GENERATE").sum())
        review_cnt = int((pending_queue["Status"] == "REJECTED").sum())
        q_total_rm = float(pending_queue["Amount_RM"].fillna(0.0).sum())

        render_section_header(
            "Pending Approval Queue",
            f"{len(pending_queue)} voucher(s) • {ready_cnt} verified • {review_cnt} exception(s)",
        )

        qm1, qm2, qm3 = st.columns([2, 2, 1])
        qm1.metric("Pending Vouchers", f"{len(pending_queue)}")
        qm2.metric("Net Payable Total", f"RM {q_total_rm:,.2f}")
        with qm3:
            st.write("")
            if st.button("Clear View", use_container_width=True):
                st.session_state["active_batch_ids"] = []
                st.session_state["hide_pending_queue"] = True
                st.session_state["uploader_key"] = st.session_state.get("uploader_key", 0) + 1
                st.rerun()

        total_remaining = len(pending_queue)
        top_batch_label = (
            f"Approve, Issue & Dispatch All ({total_remaining})"
            if auto_send_email
            else f"Approve & Issue All ({total_remaining})"
        )
        if st.button(top_batch_label, type="primary", key="batch_gen_top", use_container_width=True):
            with st.spinner(f"Issuing and dispatching {total_remaining} requisition(s)..."):
                execute_batch_generation_and_email(
                    df_cur,
                    df_items_cur,
                    pending_queue,
                    today_str,
                    default_pay_date,
                    auto_sync_pay_date,
                    auto_send_email,
                    cpanel_host,
                    int(cpanel_port),
                    cpanel_user,
                    cpanel_pass,
                    cpanel_ssl,
                    cpanel_global_cc,
                    save_webmail_sent,
                )

        for idx, r in pending_queue.iterrows():
            rid = int(r["Record_ID"])
            is_rej = r["Status"] == "REJECTED"
            doc_type_label = str(r.get("Doc_Type", "Invoice")).upper()
            badge = f"EXCEPTION • {doc_type_label}" if is_rej else f"VERIFIED • {doc_type_label}"
            full_doc_val = float(
                r.get("Full_Doc_Total_RM") or r.get("Amount_RM") or 0.0
            )
            disc_val = float(r.get("Discount_RM") or 0.0)
            disc_badge = f" | Disc RM {disc_val:.2f}" if disc_val > 0 else ""
            header = f"[{badge}] #{rid} — {r['Payee_Supplier']} | RM {full_doc_val:,.2f}{disc_badge}"

            with st.expander(header, expanded=is_rej):
                if is_rej:
                    flag_items = [
                        f.strip()
                        for f in str(r["Validation_Flags"]).split(";")
                        if f.strip()
                    ]
                    bullets_md = "\n".join([f"- {item}" for item in flag_items])
                    st.error(f"**Audit Exceptions:**\n{bullets_md}")

                soft_note_str = str(r.get("Soft_Notes", "")).strip()
                if soft_note_str and soft_note_str.lower() != "nan":
                    note_items = [
                        n.strip() for n in soft_note_str.split(";") if n.strip()
                    ]
                    st.caption(f"Audit Notes: {' • '.join(note_items)}")

                st.caption(
                    f"Source: **{r['Filename']}** • {r.get('Scan_Engine', 'AI')}"
                )

                if st.toggle(f"Inspect Source Document (#{rid})", key=f"view_inv_{rid}"):
                    doc_bytes = None
                    if (
                        "uploaded_doc_bytes" in st.session_state
                        and rid in st.session_state["uploaded_doc_bytes"]
                    ):
                        _, doc_bytes = st.session_state["uploaded_doc_bytes"][rid]
                    else:
                        with st.spinner("Loading document preview..."):
                            src_p = ensure_local_file_from_drive(
                                str(r.get("Source_File_Path", "")), UPLOAD_ARCHIVE_DIR.name
                            )
                            if src_p.exists():
                                doc_bytes = src_p.read_bytes()

                    if doc_bytes:
                        render_document_viewer(doc_bytes, str(r["Filename"]), height=520)
                    else:
                        st.warning("Original document not found in cache.")

                c1, c2 = st.columns(2)
                comp_i = (
                    VALID_COMPANIES.index(r["Paying_Company"])
                    if r["Paying_Company"] in VALID_COMPANIES
                    else 0
                )
                out_i = (
                    VALID_OUTLETS.index(r["Outlet"])
                    if r["Outlet"] in VALID_OUTLETS
                    else 0
                )
                prio_i = (
                    VALID_PRIORITIES.index(r["Priority"])
                    if r["Priority"] in VALID_PRIORITIES
                    else VALID_PRIORITIES.index("15th of the month")
                )

                new_comp = c1.selectbox(
                    "Paying Entity",
                    VALID_COMPANIES,
                    index=comp_i,
                    key=f"c_{rid}",
                )
                new_out = c2.selectbox(
                    "Outlet",
                    VALID_OUTLETS,
                    index=out_i,
                    key=f"o_{rid}",
                )

                if is_test_company(new_comp):
                    st.info(
                        f"**Sandbox Test Mode:** Selecting **{TEST_COMPANY_NAME}** sends a `[TEST EMAIL — DO NOT PROCESS]` email with attachments, without saving any record."
                    )

                allowed_for_sel = get_allowed_outlets_for_company(new_comp)
                if new_out not in allowed_for_sel:
                    st.warning(
                        f"Entity-Outlet Mismatch: **{new_comp}** maps to **{', '.join(allowed_for_sel)}**."
                    )

                c3, c4 = st.columns(2)
                new_payee = c3.text_input(
                    "Supplier / Payee",
                    value=str(r["Payee_Supplier"]),
                    key=f"s_{rid}",
                )
                new_no = c4.text_input(
                    "Document / Invoice No.",
                    value=str(r["Doc_No"]),
                    key=f"n_{rid}",
                )

                c5, c6 = st.columns(2)
                new_date = c5.text_input(
                    "Document Date (DD.MM.YYYY)",
                    value=str(r["Doc_Date"]),
                    key=f"d_{rid}",
                )
                new_full_total = float(
                    c6.number_input(
                        "Invoice / Gross Total (RM)",
                        value=full_doc_val,
                        key=f"ft_{rid}",
                    )
                )

                p1, p2 = st.columns(2)
                pct_choice = p1.selectbox(
                    "Payment Tranche (%)",
                    PAYMENT_PERCENT_OPTIONS,
                    index=0,
                    key=f"pct_sel_{rid}",
                )

                if pct_choice == "Custom %":
                    active_pct = float(
                        p2.number_input(
                            "Custom Tranche %",
                            min_value=1.0,
                            max_value=100.0,
                            value=50.0,
                            step=5.0,
                            key=f"cust_pct_{rid}",
                        )
                    )
                    new_prio = st.selectbox(
                        "Settlement Cycle",
                        VALID_PRIORITIES,
                        index=prio_i,
                        key=f"p_{rid}",
                    )
                else:
                    active_pct = PCT_CHOICE_MAP[pct_choice]
                    new_prio = p2.selectbox(
                        "Settlement Cycle",
                        VALID_PRIORITIES,
                        index=prio_i,
                        key=f"p_{rid}",
                    )

                calc_payable = round(new_full_total * (active_pct / 100.0), 2)
                amt_widget_key = f"a_{rid}_{active_pct}"
                rem_widget_key = f"r_{rid}_{active_pct}"
                tranche_sig = (round(active_pct, 4), round(new_full_total, 2))
                base_remark = str(r["Remarks"])
                auto_rem = (
                    f"[{active_pct:.0f}% PAYMENT of RM {new_full_total:,.2f}] {base_remark}"
                    if active_pct < 100.0 and f"[{active_pct:.0f}%" not in base_remark
                    else base_remark
                )

                if st.session_state.get(f"pct_state_{rid}") != tranche_sig:
                    st.session_state[f"pct_state_{rid}"] = tranche_sig
                    st.session_state[amt_widget_key] = calc_payable
                    st.session_state[rem_widget_key] = auto_rem
                elif amt_widget_key not in st.session_state:
                    st.session_state[amt_widget_key] = calc_payable

                p3, p4 = st.columns(2)
                new_amt = p3.number_input(
                    "Net Payable (RM)",
                    key=amt_widget_key,
                )
                new_rem = p4.text_input(
                    "Particulars / Remarks",
                    value=auto_rem,
                    key=rem_widget_key,
                )

                if new_prio == "Urgent":
                    default_urg_date = parse_dd_mm_yyyy_to_date(
                        str(r.get("Requested_Payment_Date", ""))
                    )
                    st.date_input(
                        "Target Settlement Date",
                        value=default_urg_date,
                        format="DD/MM/YYYY",
                        key=f"urg_dt_{rid}",
                    )

                b1, b2 = st.columns(2)
                single_btn_txt = "Approve & Dispatch" if auto_send_email else "Approve & Issue"
                if b1.button(single_btn_txt, key=f"gen_{rid}", type="primary", use_container_width=True):
                    with st.spinner(f"Issuing and dispatching #{rid}..."):
                        execute_batch_generation_and_email(
                            df_cur,
                            df_items_cur,
                            df_cur.loc[[idx]],
                            today_str,
                            default_pay_date,
                            auto_sync_pay_date,
                            auto_send_email,
                            cpanel_host,
                            int(cpanel_port),
                            cpanel_user,
                            cpanel_pass,
                            cpanel_ssl,
                            cpanel_global_cc,
                            save_webmail_sent,
                        )

                if b2.button("Void / Archive", key=f"rej_{rid}", use_container_width=True):
                    with st.spinner("Archiving voucher..."):
                        df_cur.at[idx, "Status"] = "REJECTED (ARCHIVED)"
                        rem_after_rej = df_cur[
                            df_cur["Record_ID"].isin(active_ids)
                            & df_cur["Status"].isin(["READY TO GENERATE", "REJECTED"])
                        ]
                        if rem_after_rej.empty:
                            st.session_state["active_batch_ids"] = []
                            st.session_state["uploader_key"] = st.session_state.get("uploader_key", 0) + 1
                        if save_excel_sheets(df_cur, df_items_cur):
                            st.rerun()

    if st.session_state.get("last_batch_errors"):
        err_lines = "\n".join([f"- {e}" for e in st.session_state["last_batch_errors"]])
        st.error(f"**Dispatch / Processing Exceptions:**\n{err_lines}")
        st.session_state["last_batch_errors"] = []

    if st.session_state.get("last_email_notices"):
        for ok, notice_txt in st.session_state["last_email_notices"]:
            if ok:
                st.success(f"Dispatched — {notice_txt}")
            else:
                st.warning(f"Voucher Issued (Dispatch Pending) — {notice_txt}")
        st.session_state["last_email_notices"] = []

# ================= TAB 2: REGISTER & APPROVALS =================
with tab_log:
    df_hist, df_items_log = load_excel_sheets()

    if df_hist.empty:
        st.info("No requisition entries in the register yet.")
    else:
        render_section_header(
            "Requisition Register",
            "Filter submitted vouchers, record payment receipts, download approval packs, inspect documents, or cancel PRs.",
        )

        s_col1, s_col2 = st.columns([4, 1])
        smart_query = s_col1.text_input(
            "Search Register",
            placeholder="Supplier, doc no., outlet, entity, paid, particulars, amount...",
            key="tab2_smart_search",
            label_visibility="collapsed",
        )
        show_all_cols = s_col2.checkbox("Full Columns", value=False, key="tab2_full_cols")

        f1, f2, f3 = st.columns(3)
        all_statuses = sorted(df_hist["Status"].dropna().unique().tolist())
        default_statuses = (
            [s for s in ["GENERATED", "PAID"] if s in all_statuses]
            if any(s in all_statuses for s in ["GENERATED", "PAID"])
            else all_statuses
        )
        sel_status = f1.multiselect("Status", all_statuses, default=default_statuses)
        sel_company = f2.multiselect(
            "Paying Entity", sorted(df_hist["Paying_Company"].dropna().unique().tolist())
        )
        sub_dates = sorted(
            [d for d in df_hist["Submitted_Date"].dropna().unique().tolist() if str(d).strip()],
            reverse=True,
        )
        sel_sub_date = f3.multiselect(
            "Posting Date", sub_dates, default=[today_str] if today_str in sub_dates else []
        )

        view = df_hist.sort_values(by="Record_ID", ascending=False)
        if sel_status:
            view = view[view["Status"].isin(sel_status)]
        if sel_company:
            view = view[view["Paying_Company"].isin(sel_company)]
        if sel_sub_date:
            view = view[view["Submitted_Date"].astype(str).isin(sel_sub_date)]

        if smart_query.strip():
            tokens = [t.lower() for t in smart_query.strip().split() if t]
            searchable_cols = [
                "Record_ID",
                "Status",
                "Scan_Engine",
                "Email_Status",
                "Validation_Flags",
                "Soft_Notes",
                "Filename",
                "Payment_Receipt_File",
                "Paid_Date",
                "Doc_Type",
                "Doc_Date",
                "Submitted_Date",
                "Paying_Company",
                "Outlet",
                "Payee_Supplier",
                "Doc_No",
                "Amount_RM",
                "Full_Doc_Total_RM",
                "Priority",
                "Requested_Payment_Date",
                "Requested_By",
                "Approved_By",
                "Remarks",
                "Line_Items_Summary",
            ]
            existing_search_cols = [c for c in searchable_cols if c in view.columns]
            combined_blob = (
                view[existing_search_cols]
                .astype(str)
                .agg(" ".join, axis=1)
                .str.lower()
            )
            mask = pd.Series(True, index=view.index)
            for tok in tokens:
                mask = mask & combined_blob.str.contains(re.escape(tok), na=False)
            view = view[mask]

        paid_cnt = int((view["Status"] == "PAID").sum())
        unpaid_cnt = int((view["Status"] == "GENERATED").sum())
        k1, k2, k3 = st.columns(3)
        k1.metric("Filtered Vouchers", f"{len(view)}")
        k2.metric("Total Net Payable", f"RM {float(view['Amount_RM'].fillna(0.0).sum()):,.2f}")
        k3.metric("Paid / Unpaid", f"{paid_cnt} / {unpaid_cnt}")

        display_view = view.copy()
        display_view["Payment_Receipt"] = display_view["Payment_Receipt_File"].apply(
            lambda p: Path(_clean_cell_str(p)).name if _clean_cell_str(p) else ""
        )

        compact_cols = [
            "Record_ID",
            "Status",
            "Paying_Company",
            "Payee_Supplier",
            "Doc_No",
            "Amount_RM",
            "Requested_Payment_Date",
            "Paid_Date",
        ]
        full_cols = [
            "Record_ID",
            "Status",
            "Paid_Date",
            "Payment_Receipt",
            "Email_Status",
            "Submitted_Date",
            "Doc_Date",
            "Paying_Company",
            "Outlet",
            "Payee_Supplier",
            "Doc_No",
            "Amount_RM",
            "Priority",
            "Requested_Payment_Date",
            "Remarks",
        ]
        st.dataframe(
            display_view[full_cols if show_all_cols else compact_cols],
            use_container_width=True,
            hide_index=True,
        )

        render_section_header("Voucher Actions & Exports")
        action_mode = st.radio(
            "Select Action",
            [
                "Mark PAID & Receipt",
                "Documents & Viewer",
                "Exports & Approval Pack",
                "Accounts Dispatch",
                "Consolidate / Re-Issue",
                "Cancel PR",
            ],
            horizontal=True,
            label_visibility="collapsed",
            key="tab2_action_mode",
        )

        if action_mode == "Mark PAID & Receipt":
            paid_candidates = df_hist[
                ~df_hist["Status"].astype(str).str.contains("ARCHIVED", case=False, na=False)
            ].sort_values(by="Record_ID", ascending=False)
            if paid_candidates.empty:
                st.info("No active vouchers available.")
            else:
                pay_map = {
                    f"#{int(r['Record_ID'])} [{r['Status']}] — {r['Payee_Supplier']} ({r['Doc_No']}) — RM {float(r['Amount_RM']):,.2f}": int(
                        r["Record_ID"]
                    )
                    for _, r in paid_candidates.iterrows()
                }
                chosen_pay_lbl = st.selectbox(
                    "Select Voucher",
                    options=list(pay_map.keys()),
                    key="tab2_pay_rec_select",
                )
                chosen_pay_id = pay_map[chosen_pay_lbl]
                cur_pay_row = df_hist[df_hist["Record_ID"] == chosen_pay_id].iloc[0]

                pr_c1, pr_c2 = st.columns(2)
                paid_dt_input = pr_c1.text_input(
                    "Payment Date (DD.MM.YYYY)",
                    value=_clean_cell_str(cur_pay_row.get("Paid_Date")) or today_str,
                    key=f"tab2_paid_dt_{chosen_pay_id}",
                )
                pay_receipt_up = pr_c2.file_uploader(
                    "Payment Receipt (PDF / JPG / PNG)",
                    type=["pdf", "jpg", "jpeg", "png"],
                    key=f"tab2_pay_file_{chosen_pay_id}",
                )

                existing_pay_file = _clean_cell_str(cur_pay_row.get("Payment_Receipt_File"))
                if existing_pay_file:
                    st.caption(f"Saved receipt on file: **{Path(existing_pay_file).name}**")

                if st.button(
                    "Mark as PAID & Save Receipt",
                    type="primary",
                    key=f"tab2_mark_paid_btn_{chosen_pay_id}",
                    use_container_width=True,
                ):
                    with st.spinner("Uploading payment receipt and updating status to PAID..."):
                        t_idx = df_hist[df_hist["Record_ID"] == chosen_pay_id].index[0]
                        saved_pay_path = existing_pay_file
                        if pay_receipt_up is not None:
                            r_bytes = pay_receipt_up.getvalue()
                            safe_pay_name = f"PAID_{chosen_pay_id}_{now_my().strftime('%Y%m%d_%H%M%S')}_{Path(pay_receipt_up.name).name}"
                            dest_pay = UPLOAD_ARCHIVE_DIR / safe_pay_name
                            dest_pay.write_bytes(r_bytes)
                            gdrive_upload_file(dest_pay, subfolder=UPLOAD_ARCHIVE_DIR.name)
                            saved_pay_path = str(dest_pay)

                        if not saved_pay_path:
                            st.error("Upload a payment receipt file first.")
                        else:
                            df_hist.at[t_idx, "Status"] = "PAID"
                            df_hist.at[t_idx, "Paid_Date"] = _clean_cell_str(paid_dt_input) or today_str
                            df_hist.at[t_idx, "Payment_Receipt_File"] = saved_pay_path
                            if save_excel_sheets(df_hist, df_items_log):
                                st.success(
                                    f"Record #{chosen_pay_id} marked as PAID ({df_hist.at[t_idx, 'Paid_Date']}) with receipt saved."
                                )
                                st.rerun()

        elif action_mode == "Documents & Viewer":
            if view.empty:
                st.info("No records match current filters.")
            else:
                record_options = [
                    f"#{int(r['Record_ID'])} [{r['Status']}] — {r['Payee_Supplier']} ({r['Doc_No']}) | {r['Filename']}"
                    for _, r in view.iterrows()
                ]
                chosen_rec = st.selectbox("Voucher Record", record_options)
                chosen_id = int(chosen_rec.split("—")[0].replace("#", "").split()[0].strip())
                rec_row = view[view["Record_ID"] == chosen_id].iloc[0]

                fp_single = ensure_local_file_from_drive(
                    str(rec_row.get("Excel_Form_File", "")), OUTPUT_DIR.name
                )
                if fp_single.exists():
                    st.download_button(
                        label=f"Download PR Voucher ({fp_single.name})",
                        data=fp_single.read_bytes(),
                        file_name=fp_single.name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"dl_single_{chosen_id}",
                        use_container_width=True,
                    )

                raw_src = _clean_cell_str(rec_row.get("Source_File_Path"))
                raw_pay_rcpt = _clean_cell_str(rec_row.get("Payment_Receipt_File"))
                paid_dt_val = _clean_cell_str(rec_row.get("Paid_Date"))

                doc_choices = []
                if raw_pay_rcpt:
                    doc_choices.append("Payment Receipt")
                if raw_src:
                    doc_choices.append("Supplier Invoice / Source Document")

                if doc_choices:
                    selected_doc_kind = st.radio(
                        "Document to View / Download",
                        options=doc_choices,
                        horizontal=True,
                        key=f"doc_kind_{chosen_id}",
                    )
                    if selected_doc_kind == "Payment Receipt":
                        with st.spinner("Retrieving payment receipt..."):
                            p_file = ensure_local_file_from_drive(
                                raw_pay_rcpt, UPLOAD_ARCHIVE_DIR.name
                            )
                        if p_file.exists():
                            p_bytes = p_file.read_bytes()
                            dt_note = f" (Paid: {paid_dt_val})" if paid_dt_val else ""
                            st.download_button(
                                label=f"Download Payment Receipt ({p_file.name}){dt_note}",
                                data=p_bytes,
                                file_name=p_file.name,
                                mime="application/octet-stream",
                                key=f"dl_pay_rcpt_{chosen_id}",
                                use_container_width=True,
                            )
                            render_document_viewer(p_bytes, p_file.name, height=560)
                        else:
                            st.warning("Payment receipt file could not be retrieved.")
                    else:
                        with st.spinner("Retrieving source document..."):
                            s_file = ensure_local_file_from_drive(
                                raw_src, UPLOAD_ARCHIVE_DIR.name
                            )
                        if s_file.exists():
                            s_bytes = s_file.read_bytes()
                            st.download_button(
                                label=f"Download Source Document ({s_file.name})",
                                data=s_bytes,
                                file_name=s_file.name,
                                mime="application/octet-stream",
                                key=f"dl_src_doc_{chosen_id}",
                                use_container_width=True,
                            )
                            render_document_viewer(s_bytes, str(rec_row["Filename"]), height=560)
                        else:
                            st.info("Source invoice file not found.")
                else:
                    st.info("No supporting invoice or payment receipt attached for this record.")

        elif action_mode == "Exports & Approval Pack":
            if view.empty:
                st.info("No records match current filters.")
            else:
                batch_desc = (
                    ", ".join(sel_sub_date)
                    if sel_sub_date
                    else f"Filtered Vouchers ({now_my().strftime('%d.%m.%Y')})"
                )
                approval_xlsx_bytes = build_approval_listing_excel(
                    view, default_requester, default_approver, batch_desc
                )

                dl1, dl2, dl3 = st.columns(3)
                dl1.download_button(
                    label="Approval Listing (.XLSX)",
                    data=approval_xlsx_bytes,
                    file_name=f"Payment_Approval_Listing_{now_my().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )

                zip_ready_rows = view[view["Excel_Form_File"].apply(lambda x: bool(_clean_cell_str(x)))]
                if not zip_ready_rows.empty:
                    zip_buf = io.BytesIO()
                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        for _, row in zip_ready_rows.iterrows():
                            fp = ensure_local_file_from_drive(
                                str(row["Excel_Form_File"]), OUTPUT_DIR.name
                            )
                            if fp.exists():
                                zf.write(fp, arcname=fp.name)
                    dl2.download_button(
                        label=f"PR Vouchers (.ZIP • {len(zip_ready_rows)})",
                        data=zip_buf.getvalue(),
                        file_name=f"Parenthood_PR_Forms_{now_my().strftime('%Y%m%d')}.zip",
                        mime="application/zip",
                        use_container_width=True,
                    )

                if LOG_EXCEL_FILE.exists():
                    with open(LOG_EXCEL_FILE, "rb") as f_log:
                        dl3.download_button(
                            label="Requisition Register (.XLSX)",
                            data=f_log.read(),
                            file_name=f"My_Submission_Log_{now_my().strftime('%Y%m%d')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )

                summary_text = build_approval_text_summary(view, batch_desc)
                st.code(summary_text, language=None)

        elif action_mode == "Accounts Dispatch":
            gen_forms = view[view["Status"].isin(["GENERATED", "PAID"])]
            if gen_forms.empty:
                st.info("No issued vouchers in current filter.")
            else:
                rec_map = {
                    f"#{int(r['Record_ID'])} [{r['Status']}] — {r['Paying_Company']} | {r['Payee_Supplier']} ({r['Doc_No']}) — RM {float(r['Amount_RM']):,.2f} [{r.get('Email_Status', '')}]": int(
                        r["Record_ID"]
                    )
                    for _, r in gen_forms.iterrows()
                }
                unsent_defaults = [
                    lbl
                    for lbl, rid in rec_map.items()
                    if not str(
                        gen_forms[gen_forms["Record_ID"] == rid]["Email_Status"].iloc[0]
                    ).startswith("SENT")
                ]
                chosen_labels = st.multiselect(
                    "Select Voucher(s) for Accounts Dispatch",
                    options=list(rec_map.keys()),
                    default=unsent_defaults if unsent_defaults else list(rec_map.keys())[:1],
                )
                if st.button(
                    f"Dispatch {len(chosen_labels)} Voucher(s)",
                    key="batch_resend_email_btn",
                    type="primary",
                    disabled=not chosen_labels,
                    use_container_width=True,
                ):
                    with st.spinner(f"Dispatching {len(chosen_labels)} voucher(s) via cPanel SMTP..."):
                        routing_map = load_email_routing()
                        selected_ids = [rec_map[lbl] for lbl in chosen_labels]
                        target_records = [
                            df_hist[df_hist["Record_ID"] == rid].iloc[0].to_dict()
                            for rid in selected_ids
                        ]
                        batch_res = send_batch_prs_via_cpanel_smtp(
                            cpanel_host,
                            int(cpanel_port),
                            cpanel_user,
                            cpanel_pass,
                            cpanel_ssl,
                            target_records,
                            routing_map,
                            cpanel_global_cc,
                            save_webmail_sent,
                        )
                        _, df_items_tmp = load_excel_sheets()
                        for rid, (ok, msg) in batch_res.items():
                            t_idx = df_hist[df_hist["Record_ID"] == rid].index[0]
                            df_hist.at[t_idx, "Email_Status"] = (
                                f"SENT ({msg})" if ok else f"FAILED ({msg})"
                            )
                            if ok:
                                st.success(f"#{rid}: {msg}")
                            else:
                                st.error(f"#{rid}: {msg}")
                        save_excel_sheets(df_hist, df_items_tmp)

        elif action_mode == "Consolidate / Re-Issue":
            sub_tool = st.radio(
                "Tool",
                ["Consolidate Vouchers into One PR", "Re-Issue PR Vouchers"],
                horizontal=True,
                key="tab2_sub_tool",
            )
            if sub_tool == "Consolidate Vouchers into One PR":
                merge_candidates = df_hist[
                    ~df_hist["Status"].astype(str).str.contains("ARCHIVED", case=False, na=False)
                ].sort_values(by="Record_ID", ascending=False)
                if len(merge_candidates) < 2:
                    st.info("Need at least 2 active vouchers to consolidate.")
                else:
                    merge_map = {
                        f"#{int(r['Record_ID'])} [{r['Status']}] — {r['Paying_Company']} | {r['Payee_Supplier']} ({r['Doc_No']}) — RM {float(r['Amount_RM']):,.2f}": int(
                            r["Record_ID"]
                        )
                        for _, r in merge_candidates.iterrows()
                    }
                    chosen_merge_labels = st.multiselect(
                        "Select 2 or more vouchers to consolidate",
                        options=list(merge_map.keys()),
                        key="tab2_merge_select",
                    )

                    default_merged_payee = ""
                    if len(chosen_merge_labels) >= 1:
                        first_rid = merge_map[chosen_merge_labels[0]]
                        first_rows = df_hist[df_hist["Record_ID"] == first_rid]
                        if not first_rows.empty:
                            default_merged_payee = _clean_cell_str(first_rows.iloc[0]["Payee_Supplier"])

                    custom_merge_payee = st.text_input(
                        "Consolidated Supplier / Payee",
                        value=default_merged_payee,
                        key="tab2_merge_payee_input",
                    )
                    m_chk1, m_chk2 = st.columns(2)
                    gen_merged_now = m_chk1.checkbox(
                        "Issue consolidated PR voucher",
                        value=True,
                        key="tab2_merge_gen_now",
                    )
                    email_merged_now = m_chk2.checkbox(
                        "Dispatch to Accounts now",
                        value=False,
                        key="tab2_merge_email_now",
                    )

                    if st.button(
                        f"Consolidate {len(chosen_merge_labels)} Voucher(s)",
                        type="primary",
                        disabled=len(chosen_merge_labels) < 2,
                        key="tab2_merge_btn",
                        use_container_width=True,
                    ):
                        with st.spinner("Consolidating vouchers and generating PR..."):
                            sel_merge_ids = [merge_map[lbl] for lbl in chosen_merge_labels]
                            rows_to_merge = df_hist[df_hist["Record_ID"].isin(sel_merge_ids)].sort_values(
                                by="Record_ID", ascending=True
                            )
                            if len(rows_to_merge) < 2:
                                st.error("Select at least 2 valid vouchers to consolidate.")
                            else:
                                _, df_items_m = load_excel_sheets()
                                primary_idx = rows_to_merge.index[0]
                                primary_rid = int(rows_to_merge.iloc[0]["Record_ID"])
                                secondary_indices = list(rows_to_merge.index[1:])

                                final_merged_payee = (
                                    _clean_cell_str(custom_merge_payee)
                                    or _clean_cell_str(rows_to_merge.iloc[0]["Payee_Supplier"])
                                )

                                sum_sub = round(
                                    sum(float(x.get("Subtotal_RM") or 0.0) for _, x in rows_to_merge.iterrows()), 2
                                )
                                sum_disc = round(
                                    sum(float(x.get("Discount_RM") or 0.0) for _, x in rows_to_merge.iterrows()), 2
                                )
                                sum_tax = round(
                                    sum(float(x.get("Tax_RM") or 0.0) for _, x in rows_to_merge.iterrows()), 2
                                )
                                sum_full_total = round(
                                    sum(
                                        float(x.get("Full_Doc_Total_RM") or x.get("Amount_RM") or 0.0)
                                        for _, x in rows_to_merge.iterrows()
                                    ),
                                    2,
                                )
                                sum_amt = round(
                                    sum(float(x.get("Amount_RM") or 0.0) for _, x in rows_to_merge.iterrows()), 2
                                )

                                doc_nos = []
                                remarks_list = []
                                filenames_list = []
                                line_summaries = []
                                src_paths_list = []
                                for _, mr in rows_to_merge.iterrows():
                                    d_no = _clean_cell_str(mr.get("Doc_No"))
                                    if d_no and d_no not in doc_nos:
                                        doc_nos.append(d_no)
                                    rem_s = _clean_cell_str(mr.get("Remarks"))
                                    if rem_s and rem_s not in remarks_list:
                                        remarks_list.append(rem_s)
                                    fn_s = _clean_cell_str(mr.get("Filename"))
                                    if fn_s and fn_s not in filenames_list:
                                        filenames_list.append(fn_s)
                                    ls_s = _clean_cell_str(mr.get("Line_Items_Summary"))
                                    if ls_s and ls_s not in line_summaries:
                                        line_summaries.append(ls_s)
                                    sp_s = _clean_cell_str(mr.get("Source_File_Path"))
                                    if sp_s:
                                        src_paths_list.append(sp_s)

                                merged_id_list_str = ", ".join(
                                    f"#{int(x['Record_ID'])}" for _, x in rows_to_merge.iterrows()
                                )
                                df_hist.at[primary_idx, "Payee_Supplier"] = final_merged_payee
                                df_hist.at[primary_idx, "Doc_No"] = " & ".join(doc_nos) if doc_nos else _clean_cell_str(rows_to_merge.iloc[0]["Doc_No"])
                                df_hist.at[primary_idx, "Subtotal_RM"] = sum_sub
                                df_hist.at[primary_idx, "Discount_RM"] = sum_disc
                                df_hist.at[primary_idx, "Tax_RM"] = sum_tax
                                df_hist.at[primary_idx, "Full_Doc_Total_RM"] = sum_full_total
                                df_hist.at[primary_idx, "Payment_Pct"] = 100.0
                                df_hist.at[primary_idx, "Amount_RM"] = sum_amt
                                df_hist.at[primary_idx, "Remarks"] = (
                                    " + ".join(remarks_list) if remarks_list else _clean_cell_str(rows_to_merge.iloc[0]["Remarks"])
                                )
                                if len(src_paths_list) >= 2:
                                    merged_doc_path = merge_source_documents(
                                        src_paths_list,
                                        f"MERGED_{primary_rid}_{now_my().strftime('%Y%m%d_%H%M%S')}.pdf",
                                        out_dir=UPLOAD_ARCHIVE_DIR,
                                    )
                                    if merged_doc_path:
                                        df_hist.at[primary_idx, "Source_File_Path"] = merged_doc_path
                                        df_hist.at[primary_idx, "Filename"] = Path(merged_doc_path).name
                                elif filenames_list:
                                    df_hist.at[primary_idx, "Filename"] = " + ".join(filenames_list)

                                if line_summaries:
                                    df_hist.at[primary_idx, "Line_Items_Summary"] = " | ".join(line_summaries)
                                if not _clean_cell_str(df_hist.at[primary_idx, "Requested_Payment_Date"]):
                                    df_hist.at[primary_idx, "Requested_Payment_Date"] = default_pay_date
                                if not _clean_cell_str(df_hist.at[primary_idx, "Requested_By"]):
                                    df_hist.at[primary_idx, "Requested_By"] = default_requester
                                if not _clean_cell_str(df_hist.at[primary_idx, "Approved_By"]):
                                    df_hist.at[primary_idx, "Approved_By"] = default_approver

                                for s_idx in secondary_indices:
                                    df_hist.at[s_idx, "Status"] = "MERGED (ARCHIVED)"
                                    df_hist.at[s_idx, "Amount_RM"] = 0.0
                                    df_hist.at[s_idx, "Full_Doc_Total_RM"] = 0.0
                                    df_hist.at[s_idx, "Validation_Flags"] = f"Merged into Record #{primary_rid} ({merged_id_list_str})"

                                merged_rec_dict = df_hist.loc[primary_idx].to_dict()
                                if gen_merged_now:
                                    try:
                                        new_pr_path = generate_pr_excel(merged_rec_dict)
                                        df_hist.at[primary_idx, "Submitted_Date"] = today_str
                                        df_hist.at[primary_idx, "Status"] = "GENERATED"
                                        df_hist.at[primary_idx, "Excel_Form_File"] = str(new_pr_path)
                                        df_hist.at[primary_idx, "Validation_Flags"] = (
                                            f"Combined from {merged_id_list_str}"
                                        )
                                        merged_rec_dict = df_hist.loc[primary_idx].to_dict()

                                        if email_merged_now:
                                            routing_map = load_email_routing()
                                            res_m = send_batch_prs_via_cpanel_smtp(
                                                cpanel_host,
                                                int(cpanel_port),
                                                cpanel_user,
                                                cpanel_pass,
                                                cpanel_ssl,
                                                [merged_rec_dict],
                                                routing_map,
                                                cpanel_global_cc,
                                                save_webmail_sent,
                                            )
                                            ok_m, msg_m = res_m.get(primary_rid, (False, "Not processed"))
                                            df_hist.at[primary_idx, "Email_Status"] = (
                                                f"SENT ({msg_m})" if ok_m else f"FAILED ({msg_m})"
                                            )
                                    except Exception as m_err:
                                        st.error(f"Consolidated entries saved, but PR voucher generation failed: {m_err}")
                                else:
                                    df_hist.at[primary_idx, "Status"] = "READY TO GENERATE"
                                    df_hist.at[primary_idx, "Validation_Flags"] = (
                                        f"Combined from {merged_id_list_str}"
                                    )

                                if save_excel_sheets(df_hist, df_items_m):
                                    st.success(
                                        f"Consolidated {merged_id_list_str} into Record #{primary_rid} (RM {sum_amt:,.2f})."
                                    )
                                    st.rerun()
            else:
                if view.empty:
                    st.info("No records match current filters.")
                else:
                    regen_map = {
                        f"#{int(r['Record_ID'])} [{r['Status']}] — {r['Paying_Company']} | {r['Payee_Supplier']} ({r['Doc_No']}) — RM {float(r['Amount_RM']):,.2f}": int(
                            r["Record_ID"]
                        )
                        for _, r in view.iterrows()
                    }
                    chosen_regen = st.multiselect(
                        "Select Voucher(s)",
                        options=list(regen_map.keys()),
                    )
                    send_on_regen = st.checkbox(
                        "Dispatch to Accounts after issuing",
                        value=False,
                        key="send_on_regen_chk",
                    )
                    if st.button(
                        f"Issue {len(chosen_regen)} Voucher(s)",
                        key="tab2_regen_btn",
                        type="primary",
                        disabled=not chosen_regen,
                        use_container_width=True,
                    ):
                        with st.spinner(f"Issuing {len(chosen_regen)} PR voucher(s)..."):
                            _, df_items_tmp = load_excel_sheets()
                            regen_records = []
                            for lbl in chosen_regen:
                                rid = regen_map[lbl]
                                t_idx = df_hist[df_hist["Record_ID"] == rid].index[0]
                                row_dict = df_hist.loc[t_idx].to_dict()
                                if not _clean_cell_str(row_dict.get("Submitted_Date")):
                                    df_hist.at[t_idx, "Submitted_Date"] = today_str
                                    row_dict["Submitted_Date"] = today_str
                                if not _clean_cell_str(row_dict.get("Requested_Payment_Date")):
                                    df_hist.at[t_idx, "Requested_Payment_Date"] = default_pay_date
                                    row_dict["Requested_Payment_Date"] = default_pay_date
                                new_xlsx = generate_pr_excel(row_dict)
                                if _clean_cell_str(df_hist.at[t_idx, "Status"]).upper() != "PAID":
                                    df_hist.at[t_idx, "Status"] = "GENERATED"
                                df_hist.at[t_idx, "Excel_Form_File"] = str(new_xlsx)
                                regen_records.append(df_hist.loc[t_idx].to_dict())

                            if send_on_regen and regen_records:
                                routing_map = load_email_routing()
                                batch_res = send_batch_prs_via_cpanel_smtp(
                                    cpanel_host,
                                    int(cpanel_port),
                                    cpanel_user,
                                    cpanel_pass,
                                    cpanel_ssl,
                                    regen_records,
                                    routing_map,
                                    cpanel_global_cc,
                                    save_webmail_sent,
                                )
                                for rec in regen_records:
                                    rid = int(rec["Record_ID"])
                                    ok, msg = batch_res.get(rid, (False, "Not processed"))
                                    t_idx = df_hist[df_hist["Record_ID"] == rid].index[0]
                                    df_hist.at[t_idx, "Email_Status"] = (
                                        f"SENT ({msg})" if ok else f"FAILED ({msg})"
                                    )

                            if save_excel_sheets(df_hist, df_items_tmp):
                                st.success(f"Issued {len(chosen_regen)} PR voucher(s).")
                                st.rerun()

        elif action_mode == "Cancel PR":
            cancel_candidates = df_hist.sort_values(by="Record_ID", ascending=False)
            if cancel_candidates.empty:
                st.info("No records available to cancel.")
            else:
                st.warning(
                    "Cancelling a PR removes its row from the register, deletes its local/Drive files, and emails Accounts that the PR is cancelled."
                )
                cancel_map = {
                    f"#{int(r['Record_ID'])} [{r['Status']}] — {r['Paying_Company']} | {r['Payee_Supplier']} ({r['Doc_No']}) — RM {float(r['Amount_RM']):,.2f}": int(
                        r["Record_ID"]
                    )
                    for _, r in cancel_candidates.iterrows()
                }
                chosen_cancel_lbl = st.selectbox(
                    "Select PR to Cancel",
                    options=list(cancel_map.keys()),
                    key="tab2_cancel_pr_select",
                )
                cancel_reason_val = st.text_input(
                    "Cancellation Reason (Optional)",
                    placeholder="e.g. Duplicate submission / Wrong amount / Order cancelled",
                    key="tab2_cancel_pr_reason",
                )
                if st.button(
                    "Cancel PR & Notify Accounts",
                    type="primary",
                    key="tab2_cancel_pr_btn",
                    use_container_width=True,
                ):
                    with st.spinner("Cancelling PR, deleting files, and notifying Accounts..."):
                        ok_c, msg_c = execute_cancel_pr(
                            df_hist,
                            df_items_log,
                            cancel_map[chosen_cancel_lbl],
                            cancel_reason_val,
                            cpanel_host,
                            int(cpanel_port),
                            cpanel_user,
                            cpanel_pass,
                            cpanel_ssl,
                            cpanel_global_cc,
                            save_webmail_sent,
                        )
                        if ok_c:
                            st.success(msg_c)
                            st.rerun()
                        else:
                            st.error(msg_c)

# ================= TAB 3: PETTY CASH & CLAIMS =================
with tab_petty_cash:
    df_funds, df_entries = load_petty_cash_sheets()

    with st.expander("Open New Petty Cash / Monthly Claim Period", expanded=df_funds.empty):
        st.caption(
            "**Monthly Claim** reminds you before month-end cut-off (leave B/F at `0.00`). **Long-Term Project** stays open across months without month-end alerts."
        )
        nf1, nf2 = st.columns(2)
        new_fund_title = nf1.text_input(
            "Fund / Claim Period Name",
            placeholder="e.g. Monthly Claim - Dec 2026 / Project Float",
            key="pc_new_fund_title",
        )
        new_fund_type = nf2.selectbox(
            "Ledger Mode",
            LEDGER_TYPE_OPTIONS,
            index=0,
            key="pc_new_fund_type",
        )

        nf3, nf4 = st.columns(2)
        new_fund_out = nf3.selectbox(
            "Outlet",
            VALID_OUTLETS,
            index=0,
            key="pc_new_fund_outlet",
        )
        auto_comp_for_out = get_company_for_outlet(new_fund_out) or VALID_COMPANIES[0]
        comp_def_idx = VALID_COMPANIES.index(auto_comp_for_out) if auto_comp_for_out in VALID_COMPANIES else 0
        new_fund_comp = nf4.selectbox(
            "Paying Entity",
            VALID_COMPANIES,
            index=comp_def_idx,
            key="pc_new_fund_comp",
        )

        nf5, nf6, nf7 = st.columns(3)
        new_fund_period = nf5.text_input(
            "Accounting Period",
            value=now_my().strftime("%b %Y"),
            key="pc_new_fund_period",
        )
        new_fund_date = nf6.text_input(
            "Period Date (DD.MM.YYYY)",
            value=today_str,
            key="pc_new_fund_date",
        )
        new_fund_bf = nf7.number_input(
            "Opening Balance B/F (RM)",
            value=0.0,
            step=50.0,
            key="pc_new_fund_bf",
        )

        if st.button("Open Fund Period", type="primary", key="pc_create_fund_btn", use_container_width=True):
            if not _clean_cell_str(new_fund_title):
                st.error("Enter a Fund / Claim Period Name first.")
            else:
                with st.spinner("Opening period..."):
                    next_fid = int(df_funds["Fund_ID"].max()) + 1 if not df_funds.empty else 1
                    new_f_row = {
                        "Fund_ID": next_fid,
                        "Fund_Title": _clean_cell_str(new_fund_title),
                        "Ledger_Type": new_fund_type,
                        "Company": new_fund_comp,
                        "Outlet": new_fund_out,
                        "Period_Label": _clean_cell_str(new_fund_period) or now_my().strftime("%b %Y"),
                        "Period_Date": _clean_cell_str(new_fund_date) or today_str,
                        "BF_Balance_RM": float(new_fund_bf),
                        "Status": "OPEN",
                        "Created_Date": today_str,
                        "Finalized_Date": "",
                        "Export_XLSX": "",
                        "Export_PDF": "",
                        "Merged_Receipts_PDF": "",
                    }
                    df_funds_up = pd.concat([df_funds, pd.DataFrame([new_f_row])], ignore_index=True)
                    if save_petty_cash_sheets(df_funds_up, df_entries):
                        st.success(f"Opened '{new_fund_title}' ({new_fund_type}, B/F: RM {float(new_fund_bf):,.2f}).")
                        st.rerun()

    if not df_funds.empty:
        render_section_header("Petty Cash & Claim Ledger")
        df_funds_sorted = df_funds.sort_values(by="Fund_ID", ascending=False)
        fund_options = {
            f"#{int(r['Fund_ID'])} [{r['Status']}] — {r['Fund_Title']} ({_clean_cell_str(r.get('Ledger_Type')) or 'Monthly Claim'})": int(
                r["Fund_ID"]
            )
            for _, r in df_funds_sorted.iterrows()
        }
        selected_fund_lbl = st.selectbox(
            "Active Fund / Claim Period",
            options=list(fund_options.keys()),
            key="pc_active_fund_sel",
        )
        sel_fid = fund_options[selected_fund_lbl]
        f_idx = df_funds[df_funds["Fund_ID"] == sel_fid].index[0]
        cur_fund = df_funds.loc[f_idx].to_dict()
        is_open = _clean_cell_str(cur_fund.get("Status")).upper() == "OPEN"
        is_pc_test_fund = is_test_company(_clean_cell_str(cur_fund.get("Company")))

        cur_ledger_type, rem_days, is_overdue_month = get_fund_cutoff_info(cur_fund, current_my_now)

        st.markdown(
            f'<div class="fund-summary-bar">'
            f'<strong>{_clean_cell_str(cur_fund.get("Company"))}</strong> &middot; '
            f'<strong>{_clean_cell_str(cur_fund.get("Outlet"))}</strong> &middot; '
            f'Mode: <strong>{cur_ledger_type}</strong> &middot; '
            f'Period: <strong>{_clean_cell_str(cur_fund.get("Period_Label"))}</strong> ({_clean_cell_str(cur_fund.get("Period_Date"))}) &middot; '
            f'Status: <strong>{_clean_cell_str(cur_fund.get("Status"))}</strong>'
            f'</div>',
            unsafe_allow_html=True,
        )

        if is_open:
            if cur_ledger_type == "Monthly Claim":
                if is_overdue_month:
                    st.warning(
                        f"**Month-End Cut-Off Passed:** This **Monthly Claim** ({_clean_cell_str(cur_fund.get('Period_Label'))}) is past month-end. Close & export your claim pack when ready."
                    )
                elif rem_days <= 5:
                    st.warning(
                        f"**Month-End Cut-Off Reminder:** **{rem_days} day(s)** remaining before month-end cut-off for **{_clean_cell_str(cur_fund.get('Period_Label'))}**. Submit & close before month-end."
                    )
                else:
                    st.info(
                        f"**Monthly Claim Cut-Off:** **{rem_days} day(s)** remaining until month-end ({_clean_cell_str(cur_fund.get('Period_Label'))})."
                    )
            else:
                st.caption(
                    "Long-Term Project Petty Cash — stays active across months with no month-end cut-off lock."
                )

        fund_entries = df_entries[df_entries["Fund_ID"] == sel_fid].copy()
        bf_amt = float(cur_fund.get("BF_Balance_RM") or 0.0)
        tot_in = float(fund_entries["RM_In"].sum()) if not fund_entries.empty else 0.0
        tot_out = float(fund_entries["RM_Out"].sum()) if not fund_entries.empty else 0.0
        closing_bal = round(bf_amt + tot_in - tot_out, 2)

        row_m1, row_m2 = st.columns(2)
        row_m1.metric("B/F Opening", f"RM {bf_amt:,.2f}")
        row_m2.metric("Float / Cash In", f"RM {tot_in:,.2f}")

        row_m3, row_m4 = st.columns(2)
        row_m3.metric("Claims / Out", f"RM {tot_out:,.2f}")
        row_m4.metric("Closing Balance (C/F)", f"RM {closing_bal:,.2f}")

        if is_open:
            with st.expander("Period Settings (Opening Balance B/F & Ledger Mode)", expanded=False):
                ub1, ub2 = st.columns(2)
                edit_bf = ub1.number_input(
                    "Opening Balance B/F (RM)",
                    value=bf_amt,
                    step=50.0,
                    key=f"pc_edit_bf_{sel_fid}",
                )
                ltype_idx = (
                    LEDGER_TYPE_OPTIONS.index(cur_ledger_type)
                    if cur_ledger_type in LEDGER_TYPE_OPTIONS
                    else 0
                )
                edit_ltype = ub2.selectbox(
                    "Ledger Mode",
                    LEDGER_TYPE_OPTIONS,
                    index=ltype_idx,
                    key=f"pc_edit_ltype_{sel_fid}",
                )

                ub3, ub4 = st.columns(2)
                edit_period = ub3.text_input(
                    "Accounting Period",
                    value=_clean_cell_str(cur_fund.get("Period_Label")),
                    key=f"pc_edit_per_{sel_fid}",
                )
                edit_pdate = ub4.text_input(
                    "Period Date (DD.MM.YYYY)",
                    value=_clean_cell_str(cur_fund.get("Period_Date")),
                    key=f"pc_edit_pdt_{sel_fid}",
                )
                if st.button("Save Period Settings", key=f"pc_save_bf_{sel_fid}", use_container_width=True):
                    with st.spinner("Updating period settings..."):
                        df_funds.at[f_idx, "BF_Balance_RM"] = float(edit_bf)
                        df_funds.at[f_idx, "Ledger_Type"] = edit_ltype
                        df_funds.at[f_idx, "Period_Label"] = _clean_cell_str(edit_period)
                        df_funds.at[f_idx, "Period_Date"] = _clean_cell_str(edit_pdate)
                        if save_petty_cash_sheets(df_funds, df_entries):
                            st.success("Period settings updated.")
                            st.rerun()

            render_section_header("Post Ledger Entry")
            up_nonce = st.session_state.get(f"pc_up_nonce_{sel_fid}", 0)
            use_cam = st.checkbox(
                "Enable Camera Capture",
                value=False,
                key=f"pc_cam_toggle_{sel_fid}_{up_nonce}",
            )
            cam_photo = (
                st.camera_input("Capture Receipt", key=f"pc_cam_{sel_fid}_{up_nonce}")
                if use_cam
                else None
            )
            up_receipt = st.file_uploader(
                "Attach Receipt / Voucher (Auto-Scans)",
                type=["pdf", "jpg", "jpeg", "png"],
                key=f"pc_up_{sel_fid}_{up_nonce}",
            )

            receipt_source = cam_photo or up_receipt
            if receipt_source is not None:
                r_bytes = receipt_source.getvalue()
                r_name = getattr(
                    receipt_source,
                    "name",
                    f"Snap_{now_my().strftime('%Y%m%d_%H%M%S')}.jpg",
                )
                file_sig = f"{sel_fid}:{up_nonce}:{r_name}:{len(r_bytes)}"
                if st.session_state.get(f"pc_last_auto_sig_{sel_fid}") != file_sig:
                    st.session_state[f"pc_last_auto_sig_{sel_fid}"] = file_sig
                    keys_list = [k.strip() for k in api_key_raw.split(",") if k.strip()]
                    if not keys_list and not groq_api_key.strip():
                        st.error("Enter at least one API Key in the sidebar first.")
                    else:
                        with st.spinner("Scanning receipt..."):
                            _, _, _, parsed_rcpt, err_rcpt = scan_single_file_worker(
                                0,
                                r_name,
                                r_bytes,
                                keys_list,
                                groq_api_key.strip(),
                                VALID_COMPANIES,
                                VALID_OUTLETS,
                            )
                        if parsed_rcpt:
                            reconcile_discounts(parsed_rcpt)
                            prev_seq = int(
                                st.session_state.get(f"pc_draft_{sel_fid}", {}).get("scan_seq", 0)
                            )
                            st.session_state[f"pc_draft_{sel_fid}"] = {
                                "scan_seq": prev_seq + 1,
                                "mode": "Expense Claim (- RM OUT)",
                                "date": _clean_cell_str(parsed_rcpt.get("normalized_date_dd_mm_yyyy"))
                                if _clean_cell_str(parsed_rcpt.get("normalized_date_dd_mm_yyyy")).upper() != "MISSING"
                                else today_str,
                                "desc": f"{_clean_cell_str(parsed_rcpt.get('payee_supplier'))} - {clean_description_text(str(parsed_rcpt.get('item_summary', '')))}".strip(" -"),
                                "rm_in": 0.0,
                                "rm_out": float(parsed_rcpt.get("grand_total_payable_rm") or 0.0),
                                "filename": r_name,
                                "bytes": r_bytes,
                                "engine": str(parsed_rcpt.get("_scan_engine", "AI")),
                            }
                            st.rerun()
                        else:
                            st.error(f"Receipt scan failed: {err_rcpt}")

            draft_data = st.session_state.get(f"pc_draft_{sel_fid}", {})
            draft_nonce = f"{draft_data.get('filename', 'manual')}_{draft_data.get('scan_seq', 0)}"
            default_mode = draft_data.get("mode", "Expense Claim (- RM OUT)")
            entry_mode = st.radio(
                "Posting Type",
                ["Expense Claim (- RM OUT)", "Reimbursement / Top-Up (+ RM IN)"],
                index=0 if default_mode.startswith("Expense") else 1,
                horizontal=True,
                key=f"pc_entry_mode_{sel_fid}_{draft_nonce}",
            )

            e1, e2 = st.columns(2)
            in_date = e1.text_input(
                "Posting Date (DD.MM.YYYY)",
                value=draft_data.get("date", today_str),
                key=f"pc_in_dt_{sel_fid}_{draft_nonce}",
            )
            if entry_mode.startswith("Expense"):
                prefill_amt = float(draft_data.get("rm_out", 0.0) or 0.0)
                in_amt = e2.number_input(
                    "RM (OUT)",
                    min_value=0.0,
                    value=prefill_amt,
                    step=5.0,
                    key=f"pc_in_amt_out_{sel_fid}_{draft_nonce}",
                )
                in_rm_in, in_rm_out = 0.0, float(in_amt)
            else:
                prefill_amt = float(draft_data.get("rm_in", 0.0) or 0.0)
                in_amt = e2.number_input(
                    "RM (IN)",
                    min_value=0.0,
                    value=prefill_amt,
                    step=10.0,
                    key=f"pc_in_amt_in_{sel_fid}_{draft_nonce}",
                )
                in_rm_in, in_rm_out = float(in_amt), 0.0

            in_desc = st.text_input(
                "Particulars / Description",
                value=draft_data.get("desc", ""),
                placeholder="Supplier & particulars or float replenishment",
                key=f"pc_in_desc_{sel_fid}_{draft_nonce}",
            )

            if st.button("Post Entry", type="primary", key=f"pc_add_entry_btn_{sel_fid}", use_container_width=True):
                if not _clean_cell_str(in_desc):
                    st.error("Enter Particulars / Description first.")
                elif float(in_rm_in) <= 0 and float(in_rm_out) <= 0:
                    st.error("Enter an amount greater than RM 0.00.")
                else:
                    with st.spinner("Posting entry to ledger..."):
                        next_eid = int(df_entries["Entry_ID"].max()) + 1 if not df_entries.empty else 1
                        saved_rcpt_path = ""
                        rcpt_fname = draft_data.get("filename", "")
                        if draft_data.get("bytes"):
                            safe_r_name = f"PC_{sel_fid}_{next_eid}_{Path(rcpt_fname).name}"
                            dest_r = UPLOAD_ARCHIVE_DIR / safe_r_name
                            dest_r.write_bytes(draft_data["bytes"])
                            if not is_pc_test_fund:
                                gdrive_upload_file(dest_r, subfolder=UPLOAD_ARCHIVE_DIR.name)
                            saved_rcpt_path = str(dest_r)

                        new_e_row = {
                            "Entry_ID": next_eid,
                            "Fund_ID": sel_fid,
                            "Entry_Date": _clean_cell_str(in_date) or today_str,
                            "Description": _clean_cell_str(in_desc),
                            "RM_In": float(in_rm_in),
                            "RM_Out": float(in_rm_out),
                            "Filename": rcpt_fname,
                            "Source_File_Path": saved_rcpt_path,
                            "Scan_Engine": draft_data.get("engine", "Manual"),
                        }
                        df_entries_up = pd.concat([df_entries, pd.DataFrame([new_e_row])], ignore_index=True)
                        if save_petty_cash_sheets(df_funds, df_entries_up):
                            st.session_state.pop(f"pc_draft_{sel_fid}", None)
                            st.session_state.pop(f"pc_last_auto_sig_{sel_fid}", None)
                            st.session_state[f"pc_up_nonce_{sel_fid}"] = up_nonce + 1
                            st.success("Ledger entry posted.")
                            st.rerun()

        render_section_header("Statement Ledger")
        if fund_entries.empty:
            st.info(f"No postings yet. Opening Balance B/F is **RM {bf_amt:,.2f}**.")
        else:
            ledger_rows = [
                {
                    "ID": 0,
                    "Date": _clean_cell_str(cur_fund.get("Period_Date")),
                    "Description": "B/F",
                    "RM (IN)": 0.0,
                    "RM (OUT)": 0.0,
                    "BALANCE": bf_amt,
                    "Receipt": "",
                }
            ]
            run_b = bf_amt
            for _, er in fund_entries.iterrows():
                r_in = float(er.get("RM_In") or 0.0)
                r_out = float(er.get("RM_Out") or 0.0)
                run_b = round(run_b + r_in - r_out, 2)
                ledger_rows.append(
                    {
                        "ID": int(er["Entry_ID"]),
                        "Date": _clean_cell_str(er.get("Entry_Date")),
                        "Description": _clean_cell_str(er.get("Description")),
                        "RM (IN)": r_in,
                        "RM (OUT)": r_out,
                        "BALANCE": run_b,
                        "Receipt": _clean_cell_str(er.get("Filename")),
                    }
                )
            st.dataframe(pd.DataFrame(ledger_rows), use_container_width=True, hide_index=True)

            if is_open:
                with st.expander("Reverse / Remove Entry", expanded=False):
                    del_opts = {
                        f"#{int(r['Entry_ID'])} — {r['Entry_Date']} | {r['Description']} (Out: RM {float(r['RM_Out']):,.2f} / In: RM {float(r['RM_In']):,.2f})": int(
                            r["Entry_ID"]
                        )
                        for _, r in fund_entries.iterrows()
                    }
                    del_sel = st.selectbox(
                        "Ledger Entry",
                        options=["(None)"] + list(del_opts.keys()),
                        key=f"pc_del_sel_{sel_fid}",
                    )
                    if del_sel != "(None)" and st.button("Remove Entry", key=f"pc_del_btn_{sel_fid}", use_container_width=True):
                        with st.spinner("Removing entry..."):
                            del_eid = del_opts[del_sel]
                            df_entries_up = df_entries[df_entries["Entry_ID"] != del_eid]
                            if save_petty_cash_sheets(df_funds, df_entries_up):
                                st.success("Entry removed.")
                                st.rerun()

        render_section_header("Period Close & Export")
        default_carry = cur_ledger_type == "Long-Term Project"
        carry_next = st.checkbox(
            f"Carry Closing Balance C/F (RM {closing_bal:,.2f}) forward as next B/F",
            value=default_carry,
            key=f"pc_carry_chk_{sel_fid}_{cur_ledger_type}",
        )

        fin_btn_lbl = (
            "Close Period & Export Pack (.XLSX + .PDF + Receipts)"
            if is_open
            else "Re-Export Claim Pack (.XLSX + .PDF + Receipts)"
        )
        if st.button(fin_btn_lbl, type="primary", key=f"pc_finalize_btn_{sel_fid}", use_container_width=True):
            with st.spinner("Generating XLSX, PDF claim schedule, and merged receipts..."):
                try:
                    sync_pc_drive = not is_pc_test_fund
                    xlsx_out_path = generate_petty_cash_claim_excel(
                        cur_fund, fund_entries, sync_drive=sync_pc_drive
                    )
                    pdf_out_path = generate_petty_cash_claim_pdf(
                        cur_fund, fund_entries, sync_drive=sync_pc_drive
                    )

                    rcpt_paths = [
                        _clean_cell_str(er.get("Source_File_Path"))
                        for _, er in fund_entries.iterrows()
                        if _clean_cell_str(er.get("Source_File_Path"))
                    ]
                    merged_rcpt_path = ""
                    if rcpt_paths:
                        safe_t = "".join(
                            c for c in _clean_cell_str(cur_fund.get("Fund_Title")) if c.isalnum() or c in (" ", "_", "-")
                        ).strip().replace(" ", "_")
                        merged_rcpt_path = merge_source_documents(
                            rcpt_paths,
                            f"Receipts_{sel_fid}_{safe_t}_{now_my().strftime('%Y%m%d_%H%M%S')}.pdf",
                            out_dir=PETTY_CASH_OUTPUT_DIR,
                            sync_drive=sync_pc_drive,
                        )

                    df_funds.at[f_idx, "Status"] = "FINALIZED"
                    df_funds.at[f_idx, "Finalized_Date"] = today_str
                    df_funds.at[f_idx, "Export_XLSX"] = str(xlsx_out_path)
                    df_funds.at[f_idx, "Export_PDF"] = str(pdf_out_path)
                    df_funds.at[f_idx, "Merged_Receipts_PDF"] = str(merged_rcpt_path)

                    if is_open and carry_next:
                        next_fid = int(df_funds["Fund_ID"].max()) + 1
                        next_f_row = {
                            "Fund_ID": next_fid,
                            "Fund_Title": f"{_clean_cell_str(cur_fund.get('Outlet'))} Petty Cash ({now_my().strftime('%d.%m.%Y')})",
                            "Ledger_Type": cur_ledger_type,
                            "Company": _clean_cell_str(cur_fund.get("Company")),
                            "Outlet": _clean_cell_str(cur_fund.get("Outlet")),
                            "Period_Label": now_my().strftime("%b %Y"),
                            "Period_Date": today_str,
                            "BF_Balance_RM": float(closing_bal),
                            "Status": "OPEN",
                            "Created_Date": today_str,
                            "Finalized_Date": "",
                            "Export_XLSX": "",
                            "Export_PDF": "",
                            "Merged_Receipts_PDF": "",
                        }
                        df_funds = pd.concat([df_funds, pd.DataFrame([next_f_row])], ignore_index=True)

                    if save_petty_cash_sheets(df_funds, df_entries):
                        st.success("Period closed and synced to Google Drive.")
                        st.rerun()
                except Exception as fin_err:
                    st.error(f"Export failed: {fin_err}")

        exp_xlsx_p = ensure_local_file_from_drive(
            _clean_cell_str(cur_fund.get("Export_XLSX")), PETTY_CASH_OUTPUT_DIR.name
        )
        exp_pdf_p = ensure_local_file_from_drive(
            _clean_cell_str(cur_fund.get("Export_PDF")), PETTY_CASH_OUTPUT_DIR.name
        )
        exp_rcpt_p = ensure_local_file_from_drive(
            _clean_cell_str(cur_fund.get("Merged_Receipts_PDF")), PETTY_CASH_OUTPUT_DIR.name
        )

        if exp_xlsx_p.exists() or exp_pdf_p.exists() or exp_rcpt_p.exists():
            d1, d2, d3 = st.columns(3)
            if exp_xlsx_p.exists():
                d1.download_button(
                    label="Claim Schedule (.XLSX)",
                    data=exp_xlsx_p.read_bytes(),
                    file_name=exp_xlsx_p.name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    key=f"dl_pc_xlsx_{sel_fid}",
                    use_container_width=True,
                )
            if exp_pdf_p.exists():
                d2.download_button(
                    label="Claim Schedule (.PDF)",
                    data=exp_pdf_p.read_bytes(),
                    file_name=exp_pdf_p.name,
                    mime="application/pdf",
                    key=f"dl_pc_pdf_{sel_fid}",
                    use_container_width=True,
                )
            if exp_rcpt_p.exists():
                d3.download_button(
                    label="Receipts Bundle (.PDF)",
                    data=exp_rcpt_p.read_bytes(),
                    file_name=exp_rcpt_p.name,
                    mime="application/pdf",
                    key=f"dl_pc_rcpt_{sel_fid}",
                    use_container_width=True,
                )

# ================= TAB 4: ADMIN & BENCHMARKS =================
with tab_admin:
    admin_section = st.radio(
        "Section",
        ["Entity Accounts Routing", "Unit Rate Benchmark History"],
        horizontal=True,
        label_visibility="collapsed",
        key="tab4_admin_section",
    )

    if admin_section == "Entity Accounts Routing":
        render_section_header(
            "Entity Accounts Routing",
            f"Assign Accounts PIC recipients per entity. {TEST_COMPANY_NAME} sends [TEST EMAIL — DO NOT PROCESS] emails without logging records.",
        )
        routing_data = load_email_routing()
        updated_routing = {}

        # Pin Test Sandbox Sdn Bhd first for quick access
        ordered_companies = [TEST_COMPANY_NAME] + [
            c for c in VALID_COMPANIES if not is_test_company(c)
        ]

        for i, comp in enumerate(ordered_companies):
            allowed_str = (
                "Sandbox Test Entity (No Record Saved)"
                if is_test_company(comp)
                else ", ".join(get_allowed_outlets_for_company(comp))
            )
            st.markdown(f"**{comp}** — _{allowed_str}_")
            c_to, c_cc = st.columns(2)
            to_val = c_to.text_input(
                "To (Test Inbox)" if is_test_company(comp) else "To (Accounts PIC)",
                value=routing_data.get(comp, {}).get("to", ""),
                key=f"route_to_{i}",
                placeholder="accounts@theparenthood.com.my",
            )
            cc_val = c_cc.text_input(
                "CC",
                value=routing_data.get(comp, {}).get("cc", ""),
                key=f"route_cc_{i}",
                placeholder="finance@theparenthood.com.my",
            )
            updated_routing[comp] = {"to": to_val.strip(), "cc": cc_val.strip()}

        if st.button("Save Routing Rules", type="primary", use_container_width=True):
            with st.spinner("Saving email routing rules..."):
                save_email_routing(updated_routing)
                st.success("Routing rules saved.")

    else:
        render_section_header(
            "Unit Rate Benchmark History",
            "Historical line-item rates logged automatically from verified requisitions.",
        )
        _, df_prices = load_excel_sheets()
        if df_prices.empty:
            st.info("Unit rates are logged automatically as requisitions are issued.")
        else:
            search_item = st.text_input(
                "Filter Line Item",
                placeholder="e.g. RCCB, CAT6, LED, Chemical wash",
            )
            p_view = df_prices.sort_values(by="Record_ID", ascending=False)
            if search_item:
                p_view = p_view[
                    p_view["Item_Description"]
                    .astype(str)
                    .str.contains(search_item, case=False, na=False)
                ]
            st.dataframe(p_view, use_container_width=True, hide_index=True)
