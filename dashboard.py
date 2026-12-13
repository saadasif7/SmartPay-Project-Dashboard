import streamlit as st
import plotly.express as px
from datetime import datetime
import requests
from utils.excel_reader import load_data, get_weather
from utils.voice import listen
import streamlit.components.v1 as components
from rapidfuzz import process, fuzz
from io import BytesIO
import pandas as pd
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Image
from utils.pdf_report import generate_executive_pdf
import os
import json
import base64
import io
import requests
import streamlit as st
import streamlit.components.v1 as components
from PIL import Image
from pathlib import Path
from zoneinfo import ZoneInfo
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table as PDFTable,
    TableStyle,
    PageBreak,
    Image as PDFImage
)
from reportlab.lib.units import inch





# =====================================================
# DAILY ISSUES - PERSISTENT GITHUB STORAGE
# =====================================================

DAILY_ISSUES_REPO = "saadasif7/SmartPay-Project-Dashboard"
DAILY_ISSUES_BRANCH = "main"
DAILY_ISSUES_PATH = "data/daily_issues.json"


# =====================================================
# DAILY ISSUES - CORE COLUMNS
# =====================================================

DAILY_ISSUES_CORE_COLUMNS = [
    "Issue",
    "Update",
    "End / Pending With",
    "Team Member",
    "Status"
]


# =====================================================
# GET GITHUB TOKEN
# =====================================================

def get_github_token():

    try:
        token = st.secrets.get(
            "GITHUB_TOKEN",
            ""
        )
    except Exception:
        token = ""

    return str(token).strip()


# =====================================================
# GITHUB HEADERS
# =====================================================

def github_headers():

    token = get_github_token()

    return {
        "Accept": "application/vnd.github+json",
        "Authorization": f"Bearer {token}",
        "X-GitHub-Api-Version": "2026-03-10",
        "Content-Type": "application/json"
    }


# =====================================================
# EMPTY DAILY ISSUES DATAFRAME
# =====================================================

def empty_daily_issues_df():

    return pd.DataFrame(
        columns=DAILY_ISSUES_CORE_COLUMNS
    )


# =====================================================
# NORMALIZE DAILY ISSUES DATA
# =====================================================

def normalize_daily_issues_df(df):

    if df is None:
        df = empty_daily_issues_df()

    df = df.copy()

    # -------------------------------------------------
    # Ensure Core Columns Exist
    # -------------------------------------------------

    for col in DAILY_ISSUES_CORE_COLUMNS:

        if col not in df.columns:

            if col == "Status":
                df[col] = "Active"
            else:
                df[col] = ""

    # -------------------------------------------------
    # Keep Core Columns First
    # -------------------------------------------------

    extra_columns = [
        col
        for col in df.columns
        if col not in DAILY_ISSUES_CORE_COLUMNS
    ]

    df = df[
        DAILY_ISSUES_CORE_COLUMNS +
        extra_columns
    ]

    # -------------------------------------------------
    # Fill Missing Values
    # -------------------------------------------------

    df = df.fillna("")

    # -------------------------------------------------
    # Normalize Status
    # -------------------------------------------------

    def normalize_status(value):

        value = str(value).strip().lower()

        if value == "closed":
            return "Closed"

        return "Active"

    df["Status"] = df["Status"].apply(
        normalize_status
    )

    # -------------------------------------------------
    # Convert All Values to String
    # -------------------------------------------------

    df = df.astype(str)

    # -------------------------------------------------
    # Remove Completely Blank Rows
    # -------------------------------------------------

    df = df[
        df.apply(
            lambda row:
            any(
                str(value).strip()
                for value in row
            ),
            axis=1
        )
    ].reset_index(
        drop=True
    )

    return df


# =====================================================
# LOAD DAILY ISSUES FROM GITHUB
# =====================================================

def load_daily_issues_from_github():

    token = get_github_token()

    # -------------------------------------------------
    # Token Missing
    # -------------------------------------------------

    if not token:

        return empty_daily_issues_df()

    url = (
        f"https://api.github.com/repos/"
        f"{DAILY_ISSUES_REPO}/contents/"
        f"{DAILY_ISSUES_PATH}"
    )

    try:

        # -------------------------------------------------
        # GET FILE FROM GITHUB
        # -------------------------------------------------

        response = requests.get(
            url,
            headers=github_headers(),
            params={
                "ref": DAILY_ISSUES_BRANCH
            },
            timeout=20
        )

        # -------------------------------------------------
        # File Does Not Exist
        # -------------------------------------------------

        if response.status_code == 404:

            return empty_daily_issues_df()

        # -------------------------------------------------
        # Raise Other Errors
        # -------------------------------------------------

        response.raise_for_status()

        result = response.json()

        # -------------------------------------------------
        # Get Encoded Content
        # -------------------------------------------------

        encoded_content = result.get(
            "content",
            ""
        ).replace(
            "\n",
            ""
        )

        if not encoded_content:

            return empty_daily_issues_df()

        # -------------------------------------------------
        # Decode Base64
        # -------------------------------------------------

        decoded_content = base64.b64decode(
            encoded_content
        ).decode(
            "utf-8"
        )

        # -------------------------------------------------
        # Parse JSON
        # -------------------------------------------------

        data = json.loads(
            decoded_content
        )

        if not isinstance(data, list):

            data = []

        # -------------------------------------------------
        # Convert to DataFrame
        # -------------------------------------------------

        daily_df = pd.DataFrame(data)

        # -------------------------------------------------
        # Normalize
        # -------------------------------------------------

        daily_df = normalize_daily_issues_df(
            daily_df
        )

        return daily_df

    except Exception as e:

        st.error(
            f"Daily Issues load error: {e}"
        )

        return empty_daily_issues_df()


# =====================================================
# SAVE DAILY ISSUES TO GITHUB
# =====================================================

def save_daily_issues_to_github(edited_df):

    token = get_github_token()

    # -------------------------------------------------
    # TOKEN CHECK
    # -------------------------------------------------

    if not token:

        return False, (
            "GITHUB_TOKEN is not configured. "
            "Please add it in Streamlit Secrets."
        )

    url = (
        f"https://api.github.com/repos/"
        f"{DAILY_ISSUES_REPO}/contents/"
        f"{DAILY_ISSUES_PATH}"
    )

    try:

        # =================================================
        # GET CURRENT FILE SHA
        # =================================================

        get_response = requests.get(
            url,
            headers=github_headers(),
            params={
                "ref": DAILY_ISSUES_BRANCH
            },
            timeout=20
        )

        sha = None

        if get_response.status_code == 200:

            sha = get_response.json().get(
                "sha"
            )

        elif get_response.status_code != 404:

            get_response.raise_for_status()

        # =================================================
        # PREPARE DATA
        # =================================================

        clean_df = edited_df.copy()

        # -------------------------------------------------
        # Ensure Core Columns Exist
        # -------------------------------------------------

        for col in DAILY_ISSUES_CORE_COLUMNS:

            if col not in clean_df.columns:

                if col == "Status":
                    clean_df[col] = "Active"

                else:
                    clean_df[col] = ""

        # -------------------------------------------------
        # Preserve Extra Columns
        # -------------------------------------------------

        extra_columns = [
            col
            for col in clean_df.columns
            if col not in DAILY_ISSUES_CORE_COLUMNS
        ]

        final_columns = (
            DAILY_ISSUES_CORE_COLUMNS +
            extra_columns
        )

        clean_df = clean_df[
            final_columns
        ]

        # -------------------------------------------------
        # Fill Empty Values
        # -------------------------------------------------

        clean_df = clean_df.fillna("")

        # -------------------------------------------------
        # Normalize Status
        # -------------------------------------------------

        clean_df["Status"] = clean_df[
            "Status"
        ].apply(
            lambda value:
            "Closed"
            if str(value).strip().lower() == "closed"
            else "Active"
        )

        # -------------------------------------------------
        # Convert Everything to String
        # -------------------------------------------------

        clean_df = clean_df.astype(str)

        # =================================================
        # REMOVE COMPLETELY BLANK ROWS
        # =================================================

        clean_df = clean_df[
            clean_df.apply(
                lambda row:
                any(
                    str(value).strip()
                    for value in row
                ),
                axis=1
            )
        ].reset_index(
            drop=True
        )

        # =================================================
        # CONVERT DATA TO JSON
        # =================================================

        data = clean_df.to_dict(
            orient="records"
        )

        json_content = json.dumps(
            data,
            ensure_ascii=False,
            indent=2
        )

        # =================================================
        # BASE64 ENCODE
        # =================================================

        encoded_content = base64.b64encode(
            json_content.encode(
                "utf-8"
            )
        ).decode(
            "utf-8"
        )

        # =================================================
        # GITHUB UPDATE PAYLOAD
        # =================================================

        payload = {
            "message": (
                "Update Daily Issues "
                "from SmartPay Dashboard"
            ),
            "content": encoded_content,
            "branch": DAILY_ISSUES_BRANCH
        }

        # -------------------------------------------------
        # Existing File -> SHA Required
        # -------------------------------------------------

        if sha:

            payload["sha"] = sha

        # =================================================
        # CREATE / UPDATE FILE
        # =================================================

        response = requests.put(
            url,
            headers=github_headers(),
            json=payload,
            timeout=30
        )

        response.raise_for_status()

        return True, (
            "Daily Issues saved successfully."
        )

    except requests.exceptions.HTTPError as e:

        try:
            error_details = response.json()

            message = error_details.get(
                "message",
                str(e)
            )

        except Exception:

            message = str(e)

        return False, (
            f"GitHub save error: {message}"
        )

    except Exception as e:

        return False, str(e)

# =====================================================
# EMBEDDED BACKGROUND IMAGES (base64, self-contained)
# =====================================================

HEADER_BG_B64 = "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"
SIDEBAR_BG_B64 = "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"


def speak(text):

    text = str(text).replace('"', '\\"')

    components.html(
        f"""
        <script>

        window.speechSynthesis.cancel();

        var msg = new SpeechSynthesisUtterance("{text}");

        msg.lang = "en-US";
        msg.rate = 0.95;
        msg.pitch = 1;
        msg.volume = 1;

        window.speechSynthesis.speak(msg);

        </script>
        """,
        height=0,
    )

# =====================================================
# Normalize Voice
# =====================================================

def normalize_voice(text):

    if not text:
        return ""

    text = str(text).lower().strip()

    aliases = {

        # ==========================
        # Staff
        # ==========================

        "sada asif": "saad asif",
        "sad asif": "saad asif",
        "saada asif": "saad asif",
        "saad asifa": "saad asif",
        "saad asif": "saad asif",

        "show all projects": "all",
        "show all": "all",
        "all projects": "all",

        "afzal": "afzal",

        "adnan": "adnan",
        "adnan younis": "adnan younis",

        "mobashir": "mubashir",
        "mubashar": "mubashir",
        "mubashir": "mubashir",

        "bhawan": "bhawan",
        "bawan": "bhawan",
        "bhavan": "bhawan",

        "ayesha": "ayesha",

        # ==========================
        # Status
        # ==========================

        "life": "live",
        "live": "live",

        "uat": "uat",
        "sit": "sit",

        "scoping": "under scoping",
        "under scoping": "under scoping",

        "development": "under development",
        "under development": "under development",

        "process": "in process",
        "in process": "in process",

        # ==========================
        # Projects
        # ==========================

        "swap": "swap",
        "swaps": "swap",

        "ata": "cnic screening -ata",

        "siem": "siem intergration",
        "cm": "siem intergration",

        "soap": "discontinuation of soap to rest",

        "token": "tokinization on smartpay",
        "tokenization": "tokinization on smartpay",

        "estamping": "e-stamping",
        "e stamping": "e-stamping",

        "outward": "outward clearing",

        "gbm": "gbm",

        "optimization": "optimization",

        "rf": "rf account on smartpay",
        "show live projects": "live",
        "live projects": "live",
        "only live": "live",

        "show uat projects": "uat",
        "uat projects": "uat",

        "show sit projects": "sit",
        "sit projects": "sit",

        "show development projects": "under development",
        "under development": "under development",

        "show all projects": "all",
        "all projects": "all",
         # =====================================
        # Voice Commands
        # =====================================

        "show all projects": "all",
        "show all": "all",
        "all projects": "all",
        "all": "all",

        "show live projects": "live",
        "live projects": "live",
        "only live": "live",

        "show uat projects": "uat",
        "uat projects": "uat",

        "show sit projects": "sit",
        "sit projects": "sit",

        "show development projects": "under development",
        "development projects": "under development",

        # ==========================
        # Commands
        # ==========================

        "show all projects": "all",
        "show all": "all",
        "all projects": "all",
        "all": "all",
    }

    if text in aliases:
        return aliases[text]
        # Partial Match
    for key, value in aliases.items():
        if key in text:
            return value

    return text

# =====================================================
# Page Settings
# =====================================================

st.set_page_config(
    page_title="SmartPay Project Dashboard",
    page_icon="💳",
    layout="wide"
)

st.markdown("""
<style>

/* =====================================================
   HIDE SIDEBAR COLLAPSE ICON
===================================================== */

[data-testid="stSidebarCollapseButton"],
[data-testid="stSidebarCollapsedControl"],
[data-testid="baseButton-headerNoPadding"] {
    display:none !important;
    visibility:hidden !important;
}


/* =====================================================
   MAIN APP - SOFT LIGHT GREEN
===================================================== */

.stApp {
    background:
        linear-gradient(
            180deg,
            #EDF7F2 0%,
            #F1F9F5 45%,
            #EAF5EF 100%
        ) !important;
}


/* =====================================================
   MAIN CONTENT
===================================================== */

.block-container {
    padding-top:2.5rem !important;
}


/* =====================================================
   HEADINGS
===================================================== */

h1,
h2,
h3,
h4,
h5,
h6,
[data-testid="stHeading"],
[data-testid="stHeading"] * {
    color:#006747 !important;
    font-weight:700 !important;
}


/* =====================================================
   NORMAL TEXT
===================================================== */

p,
span {
    color:inherit !important;
}


/* =====================================================
   FIELD LABELS
===================================================== */

label,
label p,
[data-testid="stWidgetLabel"],
[data-testid="stWidgetLabel"] p {
    color:#006747 !important;
    font-weight:bold !important;
    font-size:16px !important;
}


/* =====================================================
   SIDEBAR
===================================================== */

section[data-testid="stSidebar"] {
    background:
        linear-gradient(
            180deg,
            #004B34,
            #006747,
            #008A5A
        ) !important;

    border-right:3px solid #D4AF37;
}

section[data-testid="stSidebar"] * {
    color:white !important;
    font-family:"Segoe UI",sans-serif !important;
}


/* =====================================================
   SIDEBAR NAVIGATION TITLE
===================================================== */

section[data-testid="stSidebar"] label {
    color:#FFD700 !important;
    font-size:18px !important;
    font-weight:700 !important;
}


/* =====================================================
   RADIO BUTTONS
===================================================== */

div[role="radiogroup"] label {
    background:rgba(255,255,255,.08);
    margin-bottom:8px;
    padding:10px;
    border-radius:10px;
    transition:.3s;
}

div[role="radiogroup"] label:hover {
    background:rgba(255,255,255,.20);
}


/* =====================================================
   SELECTED PAGE
===================================================== */

div[role="radiogroup"] label[data-selected="true"] {
    background:white !important;
    color:#006747 !important;
    font-weight:bold !important;
    border-left:5px solid #FFD700;
}


/* =====================================================
   KPI CARDS
===================================================== */

div[data-testid="metric-container"] {
    background:#FFFFFF !important;

    border-left:6px solid #006747 !important;

    border-radius:12px !important;

    padding:18px !important;

    box-shadow:
        0 3px 12px
        rgba(0,103,71,.10);

    border-top:1px solid #DDEBE4 !important;
    border-right:1px solid #DDEBE4 !important;
    border-bottom:1px solid #DDEBE4 !important;
}


/* =====================================================
   KPI LABEL
===================================================== */

[data-testid="stMetricLabel"] {
    color:#006747 !important;
    font-weight:bold !important;
}


/* =====================================================
   KPI VALUE
===================================================== */

[data-testid="stMetricValue"] {
    color:#222222 !important;
    font-size:34px !important;
    font-weight:700 !important;
}


/* =====================================================
   KPI DELTA
===================================================== */

[data-testid="stMetricDelta"] {
    color:#006747 !important;
}


/* =====================================================
   BUTTONS
===================================================== */

.stButton > button {
    background:#006747 !important;

    color:white !important;

    border:none !important;

    border-radius:8px !important;

    font-weight:bold !important;

    box-shadow:
        0 2px 6px
        rgba(0,103,71,.12);
}

.stButton > button:hover {
    background:#008A5A !important;

    box-shadow:
        0 4px 10px
        rgba(0,103,71,.18);
}


/* =====================================================
   TEXT INPUT
===================================================== */

.stTextInput input {
    background:#FFFFFF !important;

    color:#222222 !important;

    border:2px solid #006747 !important;

    border-radius:8px !important;

    box-shadow:
        0 1px 5px
        rgba(0,103,71,.05);
}


/* =====================================================
   SELECT BOX
===================================================== */

div[data-baseweb="select"] > div {
    background:#FFFFFF !important;

    color:#222222 !important;

    border:2px solid #006747 !important;

    border-radius:8px !important;

    box-shadow:
        0 1px 5px
        rgba(0,103,71,.05);
}


/* =====================================================
   DATAFRAME
===================================================== */

[data-testid="stDataFrame"] {
    background:#FFFFFF !important;

    border:2px solid #006747 !important;

    border-radius:10px !important;

    box-shadow:
        0 3px 12px
        rgba(0,103,71,.08);
}


/* =====================================================
   ALERT BOXES
===================================================== */

[data-testid="stAlert"] {
    border-radius:10px !important;
}

[data-testid="stAlert"] * {
    color:#222222 !important;
}


/* =====================================================
   MOBILE RESPONSIVE
===================================================== */

@media (max-width:768px) {

    .block-container {
        padding-top:1rem !important;
        padding-left:.7rem !important;
        padding-right:.7rem !important;
        max-width:100% !important;
    }

    h1,
    h2,
    h3,
    h4,
    h5,
    h6 {
        line-height:1.15 !important;
    }

    p {
        line-height:1.25 !important;
    }

    label,
    label p,
    [data-testid="stWidgetLabel"],
    [data-testid="stWidgetLabel"] p {
        font-size:13px !important;
        line-height:1.15 !important;
        margin-bottom:2px !important;
    }

    .stTextInput input {
        height:38px !important;
        font-size:13px !important;
    }

    div[data-baseweb="select"] > div {
        min-height:38px !important;
        font-size:13px !important;
    }

    div[data-testid="metric-container"] {
        padding:10px !important;
        border-left-width:4px !important;
        border-radius:9px !important;
    }

    [data-testid="stMetricLabel"] {
        font-size:11px !important;
        line-height:1.1 !important;
    }

    [data-testid="stMetricValue"] {
        font-size:24px !important;
        line-height:1.1 !important;
    }

    [data-testid="stMetricDelta"] {
        font-size:10px !important;
    }

    .stButton > button {
        min-height:36px !important;
        padding:5px 8px !important;
        font-size:12px !important;
        line-height:1.15 !important;
    }

    [data-testid="stDataFrame"] {
        width:100% !important;
        overflow-x:auto !important;
    }

    [data-testid="stAlert"] {
        padding:8px !important;
        font-size:12px !important;
    }
}


/* =====================================================
   VERY SMALL MOBILE
===================================================== */

@media (max-width:480px) {

    .block-container {
        padding-top:.7rem !important;
        padding-left:.45rem !important;
        padding-right:.45rem !important;
    }

    [data-testid="stMetricValue"] {
        font-size:21px !important;
    }

    [data-testid="stMetricLabel"] {
        font-size:10px !important;
    }

    .stButton > button {
        font-size:11px !important;
        padding:4px 6px !important;
    }

    .stTextInput input {
        font-size:12px !important;
    }

    div[data-baseweb="select"] > div {
        font-size:12px !important;
    }
}

</style>
""", unsafe_allow_html=True)

# =====================================================
# SHARED RESPONSIVE LAYER
# One consistent size for KPI cards / member cards on every page,
# and phone-friendly cards + scrollable tables.
#
# Naming rule used by this layer:
#   container key ending in  _kpis   -> big KPI cards (96px)
#   container key ending in  _chips  -> small member/category cards
#   team_overview_kpis (Dashboard / Projects) is treated as chips
#   HTML table wrapper  *-table-wrapper  -> scrolls sideways on phones
# =====================================================

st.markdown("""
<style>

/* ---------- 1. KPI cards: identical size on every page ---------- */

div[class*="st-key-"][class*="_kpis"]:not([class*="team_overview"])
div[data-testid="stButton"] button {
    height:96px !important;
    min-height:96px !important;
    box-sizing:border-box !important;
    overflow:hidden !important;
}

div[class*="st-key-"][class*="_kpis"]:not([class*="team_overview"])
div[data-testid="stButton"] button p {
    overflow-wrap:break-word !important;
    word-break:normal !important;
}

/* ---------- 2. Member / category cards: equal grid ---------- */

div[class*="st-key-"][class*="team_overview_kpis"]
div[data-testid="stHorizontalBlock"],
div[class*="st-key-"][class*="_chips"]
div[data-testid="stHorizontalBlock"] {
    display:grid !important;
    grid-template-columns:repeat(auto-fill, minmax(135px, 1fr)) !important;
    gap:8px !important;
    width:100% !important;
}

div[class*="st-key-"][class*="team_overview_kpis"]
div[data-testid="stColumn"],
div[class*="st-key-"][class*="team_overview_kpis"]
div[data-testid="column"],
div[class*="st-key-"][class*="_chips"]
div[data-testid="stColumn"],
div[class*="st-key-"][class*="_chips"]
div[data-testid="column"] {
    width:auto !important;
    min-width:0 !important;
    flex:none !important;
}

div[class*="st-key-"][class*="team_overview_kpis"]
div[data-testid="stButton"] button,
div[class*="st-key-"][class*="_chips"]
div[data-testid="stButton"] button {
    height:64px !important;
    min-height:64px !important;
    box-sizing:border-box !important;
    padding:6px 6px !important;
    overflow:hidden !important;
}

div[class*="st-key-"][class*="team_overview_kpis"]
div[data-testid="stButton"] button p,
div[class*="st-key-"][class*="_chips"]
div[data-testid="stButton"] button p {
    line-height:1.2 !important;
    overflow-wrap:anywhere !important;
}

/* ---------- 3. Tables: never cut off, scroll sideways ---------- */

[class*="table-wrapper"],
.vip-summary-wrapper {
    max-width:100% !important;
    overflow-x:auto !important;
    -webkit-overflow-scrolling:touch;
}

/* ---------- 4. Tablet + phone ---------- */

@media (max-width:768px) {

    div[class*="st-key-"][class*="_kpis"]:not([class*="team_overview"])
    div[data-testid="stHorizontalBlock"] {
        flex-wrap:wrap !important;
        gap:8px !important;
    }

    div[class*="st-key-"][class*="_kpis"]:not([class*="team_overview"])
    div[data-testid="stColumn"],
    div[class*="st-key-"][class*="_kpis"]:not([class*="team_overview"])
    div[data-testid="column"] {
        flex:1 1 calc(50% - 8px) !important;
        min-width:calc(50% - 8px) !important;
        width:calc(50% - 8px) !important;
    }

    div[class*="st-key-"][class*="_kpis"]:not([class*="team_overview"])
    div[data-testid="stButton"] button {
        height:82px !important;
        min-height:82px !important;
        padding:6px 4px !important;
    }

    div[class*="st-key-"][class*="_kpis"]:not([class*="team_overview"])
    div[data-testid="stButton"] button p {
        font-size:11.5px !important;
    }

    div[class*="st-key-"][class*="team_overview_kpis"]
    div[data-testid="stHorizontalBlock"],
    div[class*="st-key-"][class*="_chips"]
    div[data-testid="stHorizontalBlock"] {
        grid-template-columns:repeat(auto-fill, minmax(104px, 1fr)) !important;
        gap:6px !important;
    }

    div[class*="st-key-"][class*="team_overview_kpis"]
    div[data-testid="stButton"] button,
    div[class*="st-key-"][class*="_chips"]
    div[data-testid="stButton"] button {
        height:60px !important;
        min-height:60px !important;
    }

    div[class*="st-key-"][class*="team_overview_kpis"]
    div[data-testid="stButton"] button p,
    div[class*="st-key-"][class*="_chips"]
    div[data-testid="stButton"] button p {
        font-size:10.5px !important;
    }

    [class*="table-wrapper"] table,
    .vip-summary-wrapper table {
        min-width:640px;
        font-size:12px !important;
    }

    [class*="table-wrapper"] th,
    [class*="table-wrapper"] td,
    .vip-summary-wrapper th,
    .vip-summary-wrapper td {
        padding:9px 8px !important;
    }

    [data-testid="stMarkdownContainer"] h2 {
        font-size:20px !important;
    }
}

@media (max-width:480px) {

    div[class*="st-key-"][class*="team_overview_kpis"]
    div[data-testid="stHorizontalBlock"],
    div[class*="st-key-"][class*="_chips"]
    div[data-testid="stHorizontalBlock"] {
        grid-template-columns:repeat(2, minmax(0, 1fr)) !important;
    }

    [data-testid="stMarkdownContainer"] h2 {
        font-size:18px !important;
    }
}

</style>
""", unsafe_allow_html=True)


# =====================================================================
# ★★★  NEW MODULES (added)  ★★★
#   1. Secure login & user management
#   2. Deadlines & Project Calendar
#   3. AI Assistant (free, runs on your own dashboard data)
#
# Everything below is self-contained. Names are prefixed "sp_" / "SP_"
# so nothing clashes with the existing dashboard code.
# =====================================================================

import hashlib as _hashlib
import hmac as _hmac
import secrets as _pysecrets
import threading as _threading
import time as _time
import re as _re
import html as _html
import calendar as _pycal
import urllib.parse as _urlq


# =====================================================
# CONFIGURATION
# =====================================================

SP_USERS_PATH = "data/users.json"          # path inside the GitHub repo
SP_USERS_LOCAL = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "data",
    "users.json"
)                                          # used only when no GITHUB_TOKEN
SP_PBKDF2_ITERS = 390_000                  # password hashing cost
SP_MAX_FAILS = 5                           # failed logins before lock-out
SP_LOCK_SECONDS = 300                      # lock-out length (5 minutes)
SP_USERNAME_RE = _re.compile(r"^[a-z0-9._-]{3,32}$")


class SPStoreError(Exception):
    """User store could not be read / written."""


class SPSetupError(Exception):
    """Required secrets are missing."""


# =====================================================
# SMALL HELPERS
# =====================================================

def sp_secret(name, default=""):

    try:
        value = st.secrets.get(name, default)
    except Exception:
        value = default

    if value is None:
        return default

    return str(value).strip()


def sp_now_iso():

    return pd.Timestamp.now(
        tz="Asia/Karachi"
    ).strftime("%Y-%m-%d %H:%M")


def sp_today():

    return pd.Timestamp.now(
        tz="Asia/Karachi"
    ).tz_localize(None).normalize()


def sp_idle_minutes():

    try:
        return max(5, int(sp_secret("SESSION_TIMEOUT_MIN", "30")))
    except Exception:
        return 30


# =====================================================
# USER STORE  (GitHub file when GITHUB_TOKEN exists,
#              otherwise a local JSON file)
# =====================================================

def sp_users_url():

    return (
        f"https://api.github.com/repos/"
        f"{DAILY_ISSUES_REPO}/contents/{SP_USERS_PATH}"
    )


def sp_store_read():
    """Return (users_dict_or_None, sha_or_None). None = file missing."""

    token = get_github_token()

    if token:

        try:
            response = requests.get(
                sp_users_url(),
                headers=github_headers(),
                params={"ref": DAILY_ISSUES_BRANCH},
                timeout=15
            )
        except Exception as e:
            raise SPStoreError(f"Cannot reach GitHub: {e}")

        if response.status_code == 404:
            return None, None

        if response.status_code != 200:
            raise SPStoreError(
                f"GitHub returned status {response.status_code}"
            )

        try:
            result = response.json()
            raw = base64.b64decode(
                result.get("content", "").replace("\n", "")
            ).decode("utf-8")
            data = json.loads(raw)
        except Exception as e:
            raise SPStoreError(f"User file is unreadable: {e}")

        return data.get("users", {}), result.get("sha")

    # ---------------- local file ----------------

    if not os.path.exists(SP_USERS_LOCAL):
        return None, None

    try:
        with open(SP_USERS_LOCAL, "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception as e:
        raise SPStoreError(f"User file is unreadable: {e}")

    return data.get("users", {}), None


def sp_store_write(users, sha):

    text = json.dumps(
        {"version": 1, "users": users},
        indent=2,
        sort_keys=True
    )

    token = get_github_token()

    if token:

        body = {
            "message": "Update dashboard users",
            "content": base64.b64encode(
                text.encode("utf-8")
            ).decode("ascii"),
            "branch": DAILY_ISSUES_BRANCH
        }

        if sha:
            body["sha"] = sha

        try:
            response = requests.put(
                sp_users_url(),
                headers=github_headers(),
                json=body,
                timeout=20
            )
        except Exception as e:
            raise SPStoreError(f"Cannot reach GitHub: {e}")

        if response.status_code not in (200, 201):
            raise SPStoreError(
                f"GitHub refused the save (status {response.status_code}). "
                "Please try again."
            )

        return

    # ---------------- local file ----------------

    os.makedirs(os.path.dirname(SP_USERS_LOCAL), exist_ok=True)
    tmp = SP_USERS_LOCAL + ".tmp"

    with open(tmp, "w", encoding="utf-8") as f:
        f.write(text)

    try:
        os.chmod(tmp, 0o600)
    except Exception:
        pass

    os.replace(tmp, SP_USERS_LOCAL)


@st.cache_data(ttl=30, show_spinner=False)
def sp_users_cached():

    users, _sha = sp_store_read()

    return users


def sp_mutate_users(change_fn):
    """Read fresh -> apply change_fn(users) -> save. Raises ValueError."""

    users, sha = sp_store_read()
    users = users or {}

    change_fn(users)

    sp_store_write(users, sha)
    sp_users_cached.clear()


# =====================================================
# PASSWORDS
# =====================================================

def sp_hash_password(password, salt=None, iters=SP_PBKDF2_ITERS):

    salt = salt or os.urandom(16)

    digest = _hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt,
        iters
    )

    return {
        "salt": salt.hex(),
        "hash": digest.hex(),
        "iters": iters
    }


def sp_verify_password(password, record):

    try:
        digest = _hashlib.pbkdf2_hmac(
            "sha256",
            password.encode("utf-8"),
            bytes.fromhex(record["salt"]),
            int(record["iters"])
        )
        return _hmac.compare_digest(
            digest.hex(),
            str(record["hash"])
        )
    except Exception:
        return False


def sp_password_problem(password, username=""):
    """Return a message if the password is weak, else ''."""

    if len(password) < 10:
        return "Password must be at least 10 characters."

    if len(password) > 128:
        return "Password is too long (max 128 characters)."

    if not _re.search(r"[A-Za-z]", password) \
            or not _re.search(r"\d", password):
        return "Password must contain letters and numbers."

    if username and username.lower() in password.lower():
        return "Password must not contain the username."

    return ""


def sp_generate_password():

    alphabet = (
        "ABCDEFGHJKLMNPQRSTUVWXYZ"
        "abcdefghijkmnpqrstuvwxyz"
        "23456789"
    )

    while True:
        pw = "".join(
            _pysecrets.choice(alphabet) for _ in range(12)
        )
        if sp_password_problem(pw) == "":
            return pw


def sp_make_user(full_name, password, role, must_change):

    record = {
        "full_name": full_name.strip()[:60],
        "role": role,
        "active": True,
        "must_change": bool(must_change),
        "created": sp_now_iso(),
        "updated": sp_now_iso()
    }

    record.update(sp_hash_password(password))

    return record


# =====================================================
# FIRST-RUN ADMIN (from Streamlit secrets)
# =====================================================

def sp_ensure_admin():
    """Make sure at least one ACTIVE admin exists. Returns users dict."""

    users = sp_users_cached()

    def has_admin(u):
        return any(
            rec.get("role") == "admin" and rec.get("active")
            for rec in (u or {}).values()
        )

    if has_admin(users):
        return users

    admin_user = sp_secret("ADMIN_USERNAME", "admin").lower()
    admin_pass = sp_secret("ADMIN_PASSWORD")

    if not SP_USERNAME_RE.match(admin_user) or not admin_pass:
        raise SPSetupError(
            "ADMIN_USERNAME / ADMIN_PASSWORD are missing in secrets."
        )

    problem = sp_password_problem(admin_pass, admin_user)

    if problem:
        raise SPSetupError(f"ADMIN_PASSWORD is too weak: {problem}")

    fresh, sha = sp_store_read()
    fresh = fresh or {}

    if not has_admin(fresh):

        fresh[admin_user] = sp_make_user(
            "Administrator",
            admin_pass,
            "admin",
            False
        )

        sp_store_write(fresh, sha)

    sp_users_cached.clear()

    return sp_users_cached()


# =====================================================
# BRUTE-FORCE PROTECTION (in server memory)
# =====================================================

@st.cache_resource
def sp_attempt_registry():

    return {"lock": _threading.Lock(), "data": {}}


def sp_lock_remaining(username):

    reg = sp_attempt_registry()

    with reg["lock"]:
        entry = reg["data"].get(username[:64])

        if not entry:
            return 0

        left = int(entry["until"] - _time.time())

        return left if left > 0 else 0


def sp_register_failure(username):

    reg = sp_attempt_registry()
    key = username[:64]
    now = _time.time()

    with reg["lock"]:

        if len(reg["data"]) > 5000:
            reg["data"] = {
                k: v for k, v in reg["data"].items()
                if v["until"] > now or v["count"] > 0
            }

        entry = reg["data"].setdefault(
            key,
            {"count": 0, "until": 0, "last": now}
        )

        # forget old failures after the lock window
        if now - entry["last"] > SP_LOCK_SECONDS:
            entry["count"] = 0

        entry["count"] += 1
        entry["last"] = now

        if entry["count"] >= SP_MAX_FAILS:
            entry["until"] = now + SP_LOCK_SECONDS
            entry["count"] = 0


def sp_clear_failures(username):

    reg = sp_attempt_registry()

    with reg["lock"]:
        reg["data"].pop(username[:64], None)


# =====================================================
# LOGIN / SESSION
# =====================================================

SP_DUMMY_RECORD = None


def sp_try_login(username, password):
    """Return (ok, message)."""

    global SP_DUMMY_RECORD

    username = (username or "").strip().lower()

    if not username or not password:
        return False, "Enter your username and password."

    wait = sp_lock_remaining(username)

    if wait:
        return False, (
            f"Too many failed attempts. "
            f"Try again in {max(1, wait // 60 + 1)} minute(s)."
        )

    users = sp_users_cached() or {}
    record = users.get(username)

    if record is None:
        # same work as a real check -> no timing clues
        if SP_DUMMY_RECORD is None:
            SP_DUMMY_RECORD = sp_hash_password("not-a-real-password")
        sp_verify_password(password, SP_DUMMY_RECORD)
        ok = False
    else:
        ok = sp_verify_password(password, record) \
            and bool(record.get("active"))

    if not ok:
        sp_register_failure(username)
        return False, (
            "Invalid username or password, "
            "or the account is deactivated."
        )

    sp_clear_failures(username)

    st.session_state["sp_auth"] = {
        "username": username,
        "last_seen": _time.time()
    }

    return True, ""


def sp_logout(message=""):

    st.session_state.clear()

    if message:
        st.session_state["sp_flash_login"] = message

    st.rerun()


def sp_current_user():
    """Validated user for this session, or None."""

    auth = st.session_state.get("sp_auth")

    if not auth:
        return None

    now = _time.time()

    if now - auth.get("last_seen", 0) > sp_idle_minutes() * 60:
        st.session_state.clear()
        st.session_state["sp_flash_login"] = (
            "You were signed out after a period of inactivity."
        )
        return None

    record = (sp_users_cached() or {}).get(auth["username"])

    if not record or not record.get("active"):
        st.session_state.clear()
        st.session_state["sp_flash_login"] = (
            "Your account is no longer active."
        )
        return None

    auth["last_seen"] = now

    return {
        "username": auth["username"],
        "full_name": record.get("full_name", ""),
        "role": record.get("role", "user"),
        "must_change": bool(record.get("must_change"))
    }


# =====================================================
# LOGIN PAGE
# =====================================================

def sp_auth_css():

    st.markdown("""
    <style>
/* ---------- hide Streamlit toolbar (Fork / GitHub / menu / Manage app) ---------- */
[data-testid*="oolbar"],[class*="stToolbar"],header[data-testid="stHeader"] a[href*="github.com"],[data-testid="stAppDeployButton"],[data-testid="stMainMenu"],
[data-testid="stDecoration"],[data-testid="manage-app-button"],.stAppDeployButton,
#MainMenu,div[class*="viewerBadge"],a[href*="streamlit.io/cloud"]{display:none !important;visibility:hidden !important;}
[data-testid="stToolbarActions"],[data-testid="stAppToolbar"],header[data-testid="stHeader"]{display:none !important;height:0 !important;min-height:0 !important;}
    .sp-login-title{
        text-align:center;color:#006747;font-size:26px;
        font-weight:800;margin:6px 0 0 0;
        font-family:Segoe UI,Arial,sans-serif;
    }
    .sp-login-sub{
        text-align:center;color:#6B7280;font-size:12px;
        letter-spacing:1.4px;font-weight:700;margin-bottom:12px;
    }
    .sp-login-note{
        text-align:center;color:#6B7280;font-size:11px;margin-top:10px;
    }
    </style>
    """, unsafe_allow_html=True)


def sp_render_login():

    sp_auth_css()

    left, mid, right = st.columns([1, 1.25, 1])

    with mid:

        st.markdown("<div style='height:40px'></div>",
                    unsafe_allow_html=True)

        if os.path.exists("smartpay_logo/smartpay_logo.png"):
            st.image("smartpay_logo/smartpay_logo.png", width=220)

        st.markdown(
            "<div class='sp-login-title'>🏦 SmartPay Dashboard</div>"
            "<div class='sp-login-sub'>SECURE SIGN IN</div>",
            unsafe_allow_html=True
        )

        flash = st.session_state.pop("sp_flash_login", "")

        if flash:
            st.info(flash)

        with st.form("sp_login_form", clear_on_submit=True):

            username = st.text_input(
                "Username",
                key="sp_login_user",
                autocomplete="username"
            )

            password = st.text_input(
                "Password",
                type="password",
                key="sp_login_pw",
                autocomplete="current-password"
            )

            submitted = st.form_submit_button(
                "Sign in",
                use_container_width=True
            )

        if submitted:

            ok, message = sp_try_login(username, password)

            if ok:
                st.rerun()
            else:
                st.error(message)

        st.markdown(
            "<div class='sp-login-note'>Authorised NBP users only. "
            "Contact the dashboard administrator for access.</div>",
            unsafe_allow_html=True
        )


def sp_render_force_change(user):

    sp_auth_css()

    left, mid, right = st.columns([1, 1.25, 1])

    with mid:

        st.markdown(
            "<div style='height:40px'></div>"
            "<div class='sp-login-title'>🔑 Set a new password</div>"
            "<div class='sp-login-sub'>REQUIRED BEFORE CONTINUING</div>",
            unsafe_allow_html=True
        )

        sp_password_change_form(user, "sp_force", forced=True)

        if st.button("Sign out", key="sp_force_logout"):
            sp_logout()


def sp_password_change_form(user, key, forced=False):

    with st.form(f"{key}_form", clear_on_submit=True):

        current = st.text_input(
            "Current password",
            type="password",
            key=f"{key}_cur"
        )

        new1 = st.text_input(
            "New password (min 10 characters, letters + numbers)",
            type="password",
            key=f"{key}_new1"
        )

        new2 = st.text_input(
            "Confirm new password",
            type="password",
            key=f"{key}_new2"
        )

        go = st.form_submit_button(
            "Update password",
            use_container_width=True
        )

    if not go:
        return

    users = sp_users_cached() or {}
    record = users.get(user["username"])

    if not record or not sp_verify_password(current, record):
        st.error("Current password is incorrect.")
        return

    if new1 != new2:
        st.error("The new passwords do not match.")
        return

    if new1 == current:
        st.error("The new password must be different.")
        return

    problem = sp_password_problem(new1, user["username"])

    if problem:
        st.error(problem)
        return

    def change(all_users):

        rec = all_users.get(user["username"])

        if not rec:
            raise ValueError("Account not found.")

        rec.update(sp_hash_password(new1))
        rec["must_change"] = False
        rec["updated"] = sp_now_iso()

    try:
        sp_mutate_users(change)
    except (ValueError, SPStoreError) as e:
        st.error(str(e))
        return

    st.success("Password updated.")

    if forced:
        st.rerun()


# =====================================================
# GATE - call once, before any data is loaded
# =====================================================

def sp_require_login():

    # Running with plain `python dashboard.py` cannot work - explain clearly
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        if get_script_run_ctx() is None:
            print("\nThis is a Streamlit app. Start it with:\n"
                  "    streamlit run dashboard.py\n")
            raise SystemExit(1)
    except ImportError:
        pass

    try:
        sp_ensure_admin()

    except SPSetupError as e:

        sp_auth_css()
        st.error("🔒 Login is not configured yet.")
        st.markdown(
            f"{e}\n\nAdd these to **Settings → Secrets** "
            "(or `.streamlit/secrets.toml`):\n"
            "```toml\n"
            "ADMIN_USERNAME = \"admin\"\n"
            "ADMIN_PASSWORD = \"choose-a-strong-password-123\"\n"
            "```"
        )
        st.stop()

    except SPStoreError as e:

        st.error(
            "🔒 The user store is temporarily unavailable, "
            "so sign-in is disabled for safety. "
            f"Please try again shortly. ({e})"
        )
        st.stop()

    user = sp_current_user()

    if user is None:
        sp_render_login()
        st.stop()

    if user["must_change"]:
        sp_render_force_change(user)
        st.stop()

    return user


# =====================================================
# USER BAR  -  full-width top bar (name, role, password, logout)
# =====================================================

def sp_initials(user):

    words = (user["full_name"] or user["username"]).replace(".", " ") \
        .replace("_", " ").replace("-", " ").split()

    if len(words) >= 2:
        return (words[0][0] + words[1][0]).upper()

    return (words[0][:2] if words else "U").upper()


def sp_render_user_bar(user):

    is_admin = user["role"] == "admin"
    full = user["full_name"] or user["username"]
    name = _html.escape(full)
    first = _html.escape(full.split()[0]) if full.split() else name
    role = "Administrator" if is_admin else "User"
    chip_bg, chip_fg = ("#FFF1BF", "#7A5600") if is_admin \
        else ("#DDF5E9", "#006747")

    st.html("""
<style>
/* Full-width white bar at the top: from the sidebar edge to the right edge */
.st-key-sp_userbar{position:fixed !important;top:0;left:0;right:0;height:60px;
  z-index:99985;background:#FFFFFF;border-bottom:1px solid #D7E8DE;
  box-shadow:0 2px 10px rgba(0,103,71,.08);
  padding:0 28px 0 284px;display:flex !important;flex-direction:column;
  justify-content:center;margin:0 !important;box-sizing:border-box;}
.st-key-sp_userbar > div{width:100%;}
.st-key-sp_userbar [data-testid="stHorizontalBlock"]{gap:.6rem !important;
  flex-wrap:nowrap !important;align-items:center;}
.st-key-sp_userbar [data-testid="stVerticalBlock"]{gap:0 !important;}

/* buttons: strong selectors so no page can restyle them */
html body .st-key-sp_userbar button{min-height:36px !important;height:36px !important;
  border-radius:10px !important;border:1px solid #CFE6DA !important;
  background:#F4FAF7 !important;background-image:none !important;
  box-shadow:none !important;transform:none !important;padding:0 12px !important;}
html body .st-key-sp_userbar button *{font-size:13px !important;font-weight:700 !important;
  color:#006747 !important;margin:0 !important;line-height:1 !important;opacity:1 !important;}
html body .st-key-sp_userbar button:hover{background:#E3F3EA !important;
  background-image:none !important;border-color:#006747 !important;}
html body .st-key-sp_userbar .st-key-sp_signout button{background:#FEF2F2 !important;
  background-image:none !important;border:1px solid #FECACA !important;}
html body .st-key-sp_userbar .st-key-sp_signout button *{color:#B91C1C !important;}
html body .st-key-sp_userbar .st-key-sp_signout button:hover{background:#FEE2E2 !important;
  background-image:none !important;border-color:#DC2626 !important;}

@media (max-width:900px){.st-key-sp_userbar{padding:0 12px 0 56px;}}
</style>
""")

    with st.container(key="sp_userbar"):

        c0, c1, c2, c3 = st.columns(
            [4.2, 3.4, 2.1, 1.8], vertical_alignment="center"
        )

        with c0:
            st.html(
                "<div style=\"font-family:'Segoe UI',Arial,sans-serif;"
                "line-height:1.25;\">"
                f"<div style=\"font-size:15px;font-weight:800;color:#006747;\">"
                f"Welcome back, {first} 👋</div>"
                "<div style=\"font-size:11px;color:#6B7280;font-weight:600;"
                "letter-spacing:.5px;\">SMARTPAY PROJECT DASHBOARD</div></div>"
            )

        with c1:
            st.html(
                "<div style=\"display:flex;align-items:center;gap:10px;"
                "font-family:'Segoe UI',Arial,sans-serif;justify-content:flex-end;\">"
                "<div style=\"min-width:0;line-height:1.2;text-align:right;\">"
                "<div style=\"font-size:14px;font-weight:800;color:#0F2A22;"
                "white-space:nowrap;overflow:hidden;text-overflow:ellipsis;\">"
                f"{name}</div>"
                f"<span style=\"background:{chip_bg};color:{chip_fg};"
                "font-size:11px;font-weight:700;border-radius:20px;"
                "padding:1px 9px;display:inline-block;margin-top:2px;\">"
                f"{'👑 ' if is_admin else '👤 '}{role}</span></div>"
                "<div style=\"width:38px;height:38px;border-radius:50%;"
                "background:linear-gradient(135deg,#34D399,#006747);"
                "color:#fff;font-weight:800;font-size:13px;display:flex;"
                "align-items:center;justify-content:center;flex:none;"
                "border:2px solid #fff;box-shadow:0 2px 6px rgba(0,103,71,.35);\">"
                f"{_html.escape(sp_initials(user))}</div></div>"
            )

        with c2:
            with st.popover("🔑 Password", use_container_width=True):
                st.markdown("**Change my password**")
                sp_password_change_form(user, "sp_self")

        with c3:
            if st.button("🚪 Logout", key="sp_signout",
                         use_container_width=True):
                sp_logout()


# =====================================================================
# PROJECT DATE LOGIC (shared by Calendar page and AI Assistant)
# =====================================================================

SP_DONE = {"LIVE", "BAU"}                          # no deadline pending
SP_UAT_OR_LATER = {"UAT", "IS REVIEW", "CMC", "LIVE", "BAU"}
SP_COMPLETED = {"LIVE"}                            # counted as "completed"

SP_ADDED_NAMES = (
    "date", "date added", "added date", "created date", "created",
    "start date", "received date", "request date"
)
SP_LIVE_NAMES = (
    "live date", "go live date", "go-live date", "golive date",
    "production date", "deployment date", "planned live date"
)


# ---------------------------------------------------------------------
# STAGE DATE COLUMNS
# One Excel column per stage:  Under Scoping Date | Received on UAT Date |
# UAT Completion Date | IS Review Date | CMC Date | Live Date | Deadline
# ---------------------------------------------------------------------

SP_STAGE_NAMES = {
    "_scope": (
        "under scoping date", "scoping date", "scope date"
    ),
    "_uat": (
        "received on uat date", "received on uat", "uat received date",
        "uat start date", "uat date"
    ),
    "_uat_done": (
        "uat completion date", "uat completed date",
        "uat complete date", "uat completion", "uat end date"
    ),
    "_isr": (
        "is review date", "is review"
    ),
    "_cmc": (
        "cmc date", "cmc"
    ),
    "_deadline": (
        "deadline / due date", "deadline/due date", "deadline",
        "due date", "deadline date"
    ),
}

# order + label of the stages shown inside the "Stage Dates" table column
SP_STAGE_ORDER = (
    ("_scope", "Under Scoping"),
    ("_uat", "Received on UAT"),
    ("_uat_done", "UAT Completed"),
    ("_isr", "IS Review"),
    ("_cmc", "CMC"),
    ("_live", "Live"),
    ("_deadline", "Deadline"),
)

# cell values that mean "no date yet"
SP_NOT_A_DATE = {"", "nan", "nat", "none", "tbd", "tba", "-", "n/a", "na"}


def sp_parse_date(value):
    """One cell -> Timestamp or NaT.

    Text such as 30-12-2026 is read as DAY-MONTH-YEAR (Pakistan style).
    Real Excel dates and ISO text (2026-12-30) are read as they are.
    """

    try:
        if value is None or pd.isna(value):
            return pd.NaT
    except (TypeError, ValueError):
        return pd.NaT

    if isinstance(value, str):

        text = value.strip()

        if text.lower() in SP_NOT_A_DATE:
            return pd.NaT

        iso = _re.match(r"^\d{4}-\d{1,2}-\d{1,2}", text) is not None

        try:
            import warnings as _warnings

            with _warnings.catch_warnings():
                _warnings.simplefilter("ignore")
                out = pd.to_datetime(text, errors="coerce", dayfirst=not iso)
        except (TypeError, ValueError, OverflowError):
            return pd.NaT

        return out.normalize() if pd.notna(out) else pd.NaT

    if pd.api.types.is_number(value):
        return pd.NaT

    try:
        out = pd.Timestamp(value)
    except (TypeError, ValueError, OverflowError):
        return pd.NaT

    if pd.isna(out):
        return pd.NaT

    if out.tzinfo is not None:
        out = out.tz_localize(None)

    return out.normalize()


def sp_to_dt(series):

    return pd.Series(
        [sp_parse_date(v) for v in series],
        index=series.index,
        dtype="datetime64[ns]"
    )


def sp_find_date_columns(columns):
    """{'_scope': 'Under Scoping Date', '_uat': ..., '_live': ...}"""

    names = {
        c: _re.sub(r"\s+", " ", str(c)).strip().lower() for c in columns
    }

    found = {}

    for key, wanted in SP_STAGE_NAMES.items():

        for w in wanted:

            hit = next((c for c, n in names.items() if n == w), None)

            if hit is not None:
                found[key] = hit
                break

    # old sheets: any "... UAT ... date" column that is not the completion
    if "_uat" not in found:

        hit = next(
            (c for c, n in names.items()
             if "uat" in n and "date" in n and "complet" not in n),
            None
        )

        if hit is not None:
            found["_uat"] = hit

    live = next(
        (c for c, n in names.items() if n in SP_LIVE_NAMES), None
    ) or next(
        (c for c, n in names.items() if "live" in n and "date" in n),
        None
    )

    if live is not None:
        found["_live"] = live

    added = next(
        (c for c, n in names.items() if n in SP_ADDED_NAMES), None
    )

    if added is not None:
        found["_added"] = added

    return found


def sp_date_text(value):
    """Cell -> (text to show, 'date' | 'text' | 'empty', Timestamp)."""

    ts = sp_parse_date(value)

    if pd.notna(ts):
        return ts.strftime("%d-%m-%Y"), "date", ts

    try:
        raw = "" if value is None or pd.isna(value) else str(value).strip()
    except (TypeError, ValueError):
        raw = ""

    if raw.lower() in SP_NOT_A_DATE:
        return "", "empty", pd.NaT

    return raw, "text", pd.NaT


def sp_note_chip_html(text):
    """BAU / On Hold / ... as one small tag."""

    low = text.strip().lower()

    if low == "bau":
        css = "date-chip date-chip-bau"
    elif "hold" in low:
        css = "date-chip date-chip-hold"
    else:
        css = "date-chip"

    return f'<span class="{css}">{sp_esc(text.strip())}</span>'


def sp_stage_timeline_html(row, cols, status="", today=None):
    """Every date of one project (stages, Live, Deadline) stacked inside
    ONE table cell. Empty / TBD dates are left out."""

    items = []

    for key, label in SP_STAGE_ORDER:

        col = cols.get(key)

        if col is None:
            continue

        text, kind, ts = sp_date_text(row[col])

        if kind == "empty":
            continue

        items.append([key, label, text, kind, ts])

    # every filled cell says the same word (BAU / On Hold ...): show just
    # that word as a tag instead of a list of identical lines
    if items and all(it[3] == "text" for it in items) \
            and len({it[2].strip().lower() for it in items}) == 1:
        return sp_note_chip_html(items[0][2])

    by_key = {it[0]: it for it in items}

    # Live and Deadline both say the same text (BAU / On hold): 1 line
    live, dead = by_key.get("_live"), by_key.get("_deadline")

    if live and dead and live[3] == "text" and dead[3] == "text" \
            and live[2].lower() == dead[2].lower():
        live[1] = "Live / Deadline"
        items.remove(dead)

    lines = []

    for key, label, text, kind, ts in items:

        val_css = "stage-val"
        flag = ""

        if kind == "text":
            val_css += " stage-note"

        if key == "_deadline" and kind == "date" and today is not None \
                and str(status).strip().upper() not in SP_DONE:

            n = int((ts - today).days)

            if n < 0:
                val_css += " date-late"
                flag = f'<span class="stage-flag date-late">{-n}d overdue</span>'

            elif n == 0:
                val_css += " date-soon"
                flag = '<span class="stage-flag date-soon">due today</span>'

            elif n <= 7:
                val_css += " date-soon"
                flag = f'<span class="stage-flag date-soon">in {n}d</span>'

        lines.append(
            '<div class="stage-line">'
            f'<span class="stage-dot stage-{key[1:]}"></span>'
            f'<span class="stage-lbl">{sp_esc(label)}{flag}</span>'
            f'<span class="{val_css}">{sp_esc(text)}</span>'
            '</div>'
        )

    if not lines:
        return '<span class="date-tbd">TBD</span>'

    return '<div class="stage-dates">' + "".join(lines) + "</div>"


def sp_build_project_table(display_df):
    """Project Details table:

    Allocation | Category | Status | Mandate | Project Dates | Update

    ALL dates (Under Scoping, Received on UAT, UAT Completed, IS Review,
    CMC, Live and Deadline) are stacked in the single "Project Dates"
    column so the table stays narrow.
    """

    cols = sp_find_date_columns(display_df.columns)
    today = sp_today()

    out = pd.DataFrame(index=display_df.index)

    for c in ("Allocation", "Category", "Status", "Mandate"):
        if c in display_df.columns:
            out[c] = display_df[c]

    status = (
        display_df["Status"] if "Status" in display_df.columns
        else pd.Series("", index=display_df.index)
    )

    if any(k in cols for k, _ in SP_STAGE_ORDER):
        out["Project Dates"] = [
            sp_stage_timeline_html(r, cols, s, today)
            for (_, r), s in zip(display_df.iterrows(), status)
        ]

    # the legacy "Date" column (if any) is NOT swallowed by the date logic
    consumed = {v for k, v in cols.items() if k != "_added"}
    consumed |= set(out.columns) | {"Update"}

    for c in display_df.columns:
        if c not in consumed:
            out[c] = display_df[c]

    if "Update" in display_df.columns:
        out["Update"] = display_df["Update"]

    return out


def sp_split_members(value):

    parts = _re.split(r"[,/&;+\n]|\band\b", str(value), flags=_re.I)

    skip = {"", "nan", "none", "-", "n/a", "na", "tbd", "nat"}

    return [
        x.strip() for x in parts
        if x.strip().lower() not in skip
    ]


def sp_project_frame(df):
    """Normalised copy of the project data with parsed dates."""

    p = df.copy().reset_index(drop=True)

    for col in ("Mandate", "Allocation", "Category", "Status", "Update"):

        if col not in p.columns:
            p[col] = ""

        p[col] = (
            p[col].fillna("").astype(str).str.strip()
            .replace({"nan": "", "NaT": "", "None": ""})
        )

    p["_status"] = p["Status"].str.upper()

    cols = sp_find_date_columns(p.columns)

    empty = pd.Series(pd.NaT, index=p.index, dtype="datetime64[ns]")

    for key in (
        "_added", "_live", "_uat", "_uat_done",
        "_scope", "_isr", "_cmc", "_deadline"
    ):
        p[key] = sp_to_dt(p[cols[key]]) if key in cols else empty

    # no "date added" column -> the day scoping started is the day the
    # project was added (used by "New projects" in the monthly report)
    added_is_scope = "_added" not in cols and "_scope" in cols

    if added_is_scope:
        p["_added"] = p["_scope"]

    p["_members"] = p["Allocation"].apply(sp_split_members)

    p.attrs["has_uat"] = "_uat" in cols
    p.attrs["uat_col"] = cols.get("_uat")
    p.attrs["live_col"] = cols.get("_live")
    p.attrs["added_col"] = cols.get("_added")
    p.attrs["added_is_scope"] = added_is_scope
    p.attrs["has_deadline"] = "_deadline" in cols

    return p


def sp_filter_member(p, member):

    if not member:
        return p

    m = member.strip().lower()

    mask = p["_members"].apply(
        lambda names: any(n.lower() == m for n in names)
    )

    return p[mask]


def sp_fmt_date(value):

    if pd.isna(value):
        return ""

    return value.strftime("%d %b %Y")


def sp_view(p, extra=None):
    """Display table for a set of projects."""

    out = pd.DataFrame({
        "Project": p["Mandate"],
        "Team Member": p["Allocation"],
        "Category": p["Category"],
        "Status": p["Status"],
        "Added": p["_added"].apply(sp_fmt_date),
        "UAT Date": p["_uat"].apply(sp_fmt_date),
        "Live Date": p["_live"].apply(sp_fmt_date),
    })

    if p.attrs.get("has_deadline", False):
        out["Deadline"] = p["_deadline"].apply(sp_fmt_date)

    if not p.attrs.get("has_uat", True) and "UAT Date" in out:
        out = out.drop(columns=["UAT Date"])

    if extra:
        for name, series in extra.items():
            out[name] = series

    return out.reset_index(drop=True)


def sp_pending(p):

    return p[~p["_status"].isin(SP_DONE)]


def sp_upcoming_uat(p, today, days):

    if not p.attrs.get("has_uat", False):
        return p.iloc[0:0]

    end = today + pd.Timedelta(days=days)
    pend = sp_pending(p)

    m = pend[
        pend["_uat"].notna()
        & (pend["_uat"] >= today)
        & (pend["_uat"] <= end)
    ]

    return m.sort_values("_uat")


def sp_upcoming_live(p, today, days):

    end = today + pd.Timedelta(days=days)
    pend = sp_pending(p)

    m = pend[
        pend["_live"].notna()
        & (pend["_live"] >= today)
        & (pend["_live"] <= end)
    ]

    return m.sort_values("_live")


def sp_overdue(p, today):
    """Rows: one per overdue milestone."""

    pend = sp_pending(p)
    rows = []

    late_live = pend[pend["_live"].notna() & (pend["_live"] < today)]

    for _, r in late_live.iterrows():
        rows.append({
            "Project": r["Mandate"],
            "Team Member": r["Allocation"],
            "Status": r["Status"],
            "Overdue Milestone": "Production go-live",
            "Due Date": sp_fmt_date(r["_live"]),
            "Days Overdue": int((today - r["_live"]).days)
        })

    if p.attrs.get("has_uat", False):

        late_uat = pend[
            pend["_uat"].notna()
            & (pend["_uat"] < today)
            & ~pend["_status"].isin(SP_UAT_OR_LATER)
        ]

        for _, r in late_uat.iterrows():
            rows.append({
                "Project": r["Mandate"],
                "Team Member": r["Allocation"],
                "Status": r["Status"],
                "Overdue Milestone": "UAT start",
                "Due Date": sp_fmt_date(r["_uat"]),
                "Days Overdue": int((today - r["_uat"]).days)
            })

    if p.attrs.get("has_deadline", False):

        late_dl = pend[
            pend["_deadline"].notna()
            & (pend["_deadline"] < today)
            & (pend["_deadline"] != pend["_live"])
        ]

        for _, r in late_dl.iterrows():
            rows.append({
                "Project": r["Mandate"],
                "Team Member": r["Allocation"],
                "Status": r["Status"],
                "Overdue Milestone": "Deadline",
                "Due Date": sp_fmt_date(r["_deadline"]),
                "Days Overdue": int((today - r["_deadline"]).days)
            })

    cols = [
        "Project", "Team Member", "Status",
        "Overdue Milestone", "Due Date", "Days Overdue"
    ]

    out = pd.DataFrame(rows, columns=cols)

    return out.sort_values(
        "Days Overdue", ascending=False
    ).reset_index(drop=True)


def sp_in_month(series, y, m):

    return series.notna() & (series.dt.year == y) & (series.dt.month == m)


def sp_completed_in_month(p, y, m):

    done = p[p["_status"].isin(SP_COMPLETED)]

    return done[sp_in_month(done["_live"], y, m)].sort_values("_live")


def sp_added_in_month(p, y, m):

    return p[sp_in_month(p["_added"], y, m)].sort_values("_added")


def sp_month_series(p, today, months=12):

    rows = []

    for i in range(months - 1, -1, -1):

        ts = today - pd.DateOffset(months=i)

        rows.append({
            "Month": ts.strftime("%b %Y"),
            "Completed (LIVE)": len(
                sp_completed_in_month(p, ts.year, ts.month)
            ),
            "New Projects": len(
                sp_added_in_month(p, ts.year, ts.month)
            ),
        })

    return pd.DataFrame(rows)


def sp_month_events(p, y, m, today):
    """{day: [(kind, label, full_name)]} for the calendar grid."""

    events = {}

    def add(day, kind, label, full):
        events.setdefault(int(day), []).append((kind, label, full))

    for _, r in p.iterrows():

        name = r["Mandate"]

        if pd.notna(r["_added"]) and r["_added"].year == y \
                and r["_added"].month == m:
            add(r["_added"].day, "new", name, f"New: {name}")

        if pd.notna(r["_uat"]) and r["_uat"].year == y \
                and r["_uat"].month == m \
                and r["_status"] not in SP_DONE:
            add(r["_uat"].day, "uat", name, f"UAT: {name}")

        if pd.notna(r["_live"]) and r["_live"].year == y \
                and r["_live"].month == m:

            if r["_status"] in SP_COMPLETED:
                add(r["_live"].day, "done", name, f"Went LIVE: {name}")

            elif r["_status"] not in SP_DONE:

                if r["_live"] < today:
                    add(r["_live"].day, "late", name,
                        f"OVERDUE go-live: {name}")
                else:
                    add(r["_live"].day, "live", name,
                        f"Planned go-live: {name}")

    return events


def sp_month_summary_text(p, y, m, today):

    month_label = f"{_pycal.month_name[m]} {y}"

    done = sp_completed_in_month(p, y, m)
    new = sp_added_in_month(p, y, m)

    planned = p[
        sp_in_month(p["_live"], y, m)
        & ~p["_status"].isin(SP_DONE)
    ]

    uat = p[
        sp_in_month(p["_uat"], y, m) & ~p["_status"].isin(SP_DONE)
    ] if p.attrs.get("has_uat") else p.iloc[0:0]

    late = sp_overdue(p, today)

    counts = p["Status"].replace("", "Unspecified").value_counts()

    def names(frame, date_col):
        if frame.empty:
            return "  - None"
        return "\n".join(
            f"  - {r['Mandate']} ({r['Allocation'] or 'unassigned'}) "
            f"- {sp_fmt_date(r[date_col])}"
            for _, r in frame.iterrows()
        )

    lines = [
        f"SMARTPAY PROJECT SUMMARY - {month_label}",
        f"Prepared: {sp_fmt_date(today)}",
        "",
        f"Portfolio now: {len(p)} projects",
        "  " + " | ".join(f"{k}: {v}" for k, v in counts.items()),
        "",
        f"Completed (went LIVE) in {month_label}: {len(done)}",
        names(done, "_live"),
        "",
        f"New projects added in {month_label}: {len(new)}",
        names(new, "_added"),
        "",
        f"Planned go-lives still pending in {month_label}: {len(planned)}",
        names(planned, "_live"),
    ]

    if p.attrs.get("has_uat"):
        lines += [
            "",
            f"UAT scheduled in {month_label}: {len(uat)}",
            names(uat, "_uat"),
        ]

    lines += [
        "",
        f"Overdue milestones as of today: {len(late)}",
    ]

    if late.empty:
        lines.append("  - None")
    else:
        for _, r in late.head(10).iterrows():
            lines.append(
                f"  - {r['Project']} ({r['Team Member'] or 'unassigned'})"
                f" - {r['Overdue Milestone']} was due {r['Due Date']} "
                f"({r['Days Overdue']} days late)"
            )

    return "\n".join(lines)




# =====================================================================
# CALENDAR PAGE  (simple, card based)
# =====================================================================

SP_CHIP = {
    "scope":    ("#F5D0FE", "#86198F", "🟣 Under Scoping"),
    "uat":      ("#FEF3C7", "#92400E", "🟡 Received on UAT"),
    "uatdone":  ("#FFEDD5", "#9A3412", "🟠 UAT completed"),
    "isr":      ("#CCFBF1", "#115E59", "🔷 IS Review"),
    "cmc":      ("#E0E7FF", "#3730A3", "🟦 CMC"),
    "live":     ("#DCFCE7", "#166534", "🟢 Go-live"),
    "done":     ("#006747", "#FFFFFF", "✅ Went LIVE"),
    "deadline": ("#1E293B", "#FFFFFF", "🏁 Deadline"),
    "new":      ("#DBEAFE", "#1E40AF", "🆕 New project"),
    "late":     ("#FEE2E2", "#B91C1C", "🔴 Overdue"),
}

SP_FONT = "font-family:Segoe UI,Arial,sans-serif;"


def sp_esc(value):

    return _html.escape(str(value), quote=True)


def sp_rel_days(d, today):

    n = int((d - today).days)

    if n == 0:
        return "Today"
    if n == 1:
        return "Tomorrow"
    if n > 1:
        return f"in {n} days"
    if n == -1:
        return "1 day late"

    return f"{-n} days late"


def sp_event_cards(items, today, empty_text):
    """items: list of dict(kind, date, project, member, status)."""

    if not items:
        return (
            f"<div style='{SP_FONT}background:#F0FDF4;border:1px dashed "
            f"#86EFAC;border-radius:12px;padding:14px;color:#166534;"
            f"font-size:14px;'>{sp_esc(empty_text)}</div>"
        )

    html = f"<div style='{SP_FONT}'>"

    for it in items:

        bg, fg, label = SP_CHIP[it["kind"]]
        d = it["date"]

        rel_color = "#B91C1C" if d < today and it["kind"] == "late" \
            else "#6B7280"

        html += (
            "<div style='display:flex;align-items:center;gap:14px;"
            "background:#FFFFFF;border:1px solid #DDE5E1;"
            "border-radius:14px;padding:10px 14px;margin-bottom:8px;"
            "box-shadow:0 2px 8px rgba(0,103,71,.05);'>"

            "<div style='min-width:54px;text-align:center;"
            "background:#E8F5EF;border-radius:10px;padding:5px 0;'>"
            f"<div style='font-size:21px;font-weight:800;color:#006747;"
            f"line-height:1;'>{d.day}</div>"
            f"<div style='font-size:10px;font-weight:700;color:#6B7280;"
            f"letter-spacing:.8px;'>{d.strftime('%b').upper()}</div></div>"

            "<div style='flex:1;min-width:0;'>"
            f"<div style='font-size:15px;font-weight:700;color:#0F2A22;"
            f"white-space:nowrap;overflow:hidden;text-overflow:ellipsis;'>"
            f"{sp_esc(it['project'])}</div>"
            f"<div style='font-size:12px;color:#6B7280;margin-top:2px;'>"
            f"👤 {sp_esc(it['member'] or 'Unassigned')}"
            f" &nbsp;•&nbsp; {sp_esc(it['status'] or 'No status')}"
            + (f" &nbsp;•&nbsp; {sp_esc(it['what'])}"
               if it.get("what") else "")
            + "</div>"
            "</div>"

            "<div style='text-align:right;'>"
            f"<div style='background:{bg};color:{fg};font-size:12px;"
            f"font-weight:700;border-radius:20px;padding:3px 11px;"
            f"display:inline-block;'>{label}</div>"
            f"<div style='font-size:12px;font-weight:600;"
            f"color:{rel_color};margin-top:3px;'>"
            f"{sp_rel_text(d, today, it['kind'])}</div></div>"
            "</div>"
        )

    return html + "</div>"


def sp_collect_events(p, today):
    """Every future / overdue milestone of projects that are not finished."""

    items = []

    for _, r in sp_pending(p).iterrows():

        base = {
            "project": r["Mandate"],
            "member": r["Allocation"],
            "status": r["Status"],
        }

        if p.attrs.get("has_uat") and pd.notna(r["_uat"]) \
                and r["_status"] not in SP_UAT_OR_LATER:
            kind = "late" if r["_uat"] < today else "uat"
            items.append({**base, "kind": kind, "date": r["_uat"],
                          "what": "UAT"})

        elif p.attrs.get("has_uat") and pd.notna(r["_uat"]) \
                and r["_uat"] >= today:
            items.append({**base, "kind": "uat", "date": r["_uat"],
                          "what": "UAT"})

        if pd.notna(r["_live"]):
            kind = "late" if r["_live"] < today else "live"
            items.append({**base, "kind": kind, "date": r["_live"],
                          "what": "Go-live"})

    items.sort(key=lambda x: x["date"])

    return items


def sp_month_event_list(p, y, m, today):

    events = sp_month_events(p, y, m, today)
    out = []

    # rebuild with full details
    for _, r in p.iterrows():

        base = {"project": r["Mandate"], "member": r["Allocation"],
                "status": r["Status"]}

        def inside(d):
            return pd.notna(d) and d.year == y and d.month == m

        if inside(r["_added"]):
            out.append({**base, "kind": "new", "date": r["_added"]})

        if inside(r["_uat"]) and r["_status"] not in SP_DONE:
            out.append({**base, "kind": "uat", "date": r["_uat"]})

        if inside(r["_live"]):
            if r["_status"] in SP_COMPLETED:
                out.append({**base, "kind": "done", "date": r["_live"]})
            elif r["_status"] not in SP_DONE:
                out.append({
                    **base,
                    "kind": "late" if r["_live"] < today else "live",
                    "date": r["_live"]
                })

    out.sort(key=lambda x: x["date"])

    return out, events


def sp_calendar_html(events, y, m, today):

    weeks = _pycal.Calendar(firstweekday=0).monthdayscalendar(y, m)

    head = "".join(
        f"<th style='padding:8px 4px;background:#006747;color:#fff;"
        f"font-size:12px;letter-spacing:.8px;'>{d}</th>"
        for d in ("MON", "TUE", "WED", "THU", "FRI", "SAT", "SUN")
    )

    body = ""

    for week in weeks:

        body += "<tr>"

        for idx, day in enumerate(week):

            if day == 0:
                body += (
                    "<td style='background:#F3F4F6;border:1px solid "
                    "#E5E7EB;height:104px;'></td>"
                )
                continue

            is_today = (
                today.year == y and today.month == m and today.day == day
            )

            bg = "#FFFBEB" if is_today else (
                "#F8FAFC" if idx >= 5 else "#FFFFFF"
            )

            border = "2px solid #F5B300" if is_today \
                else "1px solid #E5E7EB"

            num_style = (
                "background:#006747;color:#fff;" if is_today
                else "color:#374151;"
            )

            cell = (
                f"<div style='display:inline-block;min-width:22px;"
                f"text-align:center;border-radius:11px;font-size:12px;"
                f"font-weight:800;padding:1px 4px;margin-bottom:3px;"
                f"{num_style}'>{day}</div>"
            )

            items = events.get(day, [])

            for kind, label, full in items[:3]:

                bgc, fg, tag = SP_CHIP[kind]
                short = sp_esc(
                    label if len(label) <= 17 else label[:16] + "…"
                )

                cell += (
                    f"<div title='{sp_esc(full)}' "
                    f"style='background:{bgc};color:{fg};font-size:11px;"
                    f"font-weight:600;border-radius:6px;padding:2px 5px;"
                    f"margin-bottom:2px;white-space:nowrap;"
                    f"overflow:hidden;text-overflow:ellipsis;'>"
                    f"{short}</div>"
                )

            if len(items) > 3:
                cell += (
                    f"<div style='font-size:11px;color:#6B7280;"
                    f"font-weight:600;'>+{len(items) - 3} more</div>"
                )

            body += (
                f"<td style='vertical-align:top;border:{border};"
                f"background:{bg};height:104px;padding:4px;'>{cell}</td>"
            )

        body += "</tr>"

    return (
        f"<div style='overflow-x:auto;{SP_FONT}'>"
        "<table style='border-collapse:separate;border-spacing:0;"
        "width:100%;min-width:700px;table-layout:fixed;"
        "border-radius:12px;overflow:hidden;'>"
        f"<tr>{head}</tr>{body}</table></div>"
    )


def sp_legend_html():

    chips = "".join(
        f"<span style='background:{bg};color:{fg};font-size:12px;"
        f"font-weight:700;border-radius:20px;padding:3px 11px;"
        f"margin:0 6px 6px 0;display:inline-block;'>{label}</span>"
        for bg, fg, label in SP_CHIP.values()
    )

    return f"<div style='{SP_FONT}margin:2px 0 10px 0;'>{chips}</div>"


def sp_kpi(label, value, color="#006747", sub="", icon=""):

    return (
        f"<div style='background:#FFFFFF;border-radius:16px;"
        f"padding:12px 14px;border:1px solid #DDE5E1;"
        f"border-left:6px solid {color};{SP_FONT}"
        f"box-shadow:0 4px 12px rgba(0,103,71,.07);'>"
        f"<div style='color:#6B7280;font-size:12px;font-weight:700;"
        f"letter-spacing:.4px;'>{icon} {sp_esc(label)}</div>"
        f"<div style='color:{color};font-size:32px;font-weight:800;"
        f"line-height:1.15;'>{value}</div>"
        f"<div style='color:#6B7280;font-size:12px;'>{sp_esc(sub)}</div>"
        "</div>"
    )


def sp_section(title, hint="", color="#006747"):

    st.html(
        f"<div style='{SP_FONT}margin-top:8px;'>"
        f"<div style='color:{color};font-size:20px;font-weight:800;'>"
        f"{title}</div>"
        + (f"<div style='color:#6B7280;font-size:13px;'>{sp_esc(hint)}</div>"
           if hint else "")
        + "</div>"
    )


def sp_month_picker(prefix, today, years):
    """◀ Month Year ▶  + Today. Returns (year, month)."""

    key = f"{prefix}_ym"

    if key not in st.session_state:
        st.session_state[key] = (today.year, today.month)

    y, m = st.session_state[key]

    c1, c2, c3, c4 = st.columns([1, 4, 1, 2])

    with c1:
        if st.button("◀", key=f"{prefix}_prev", use_container_width=True):
            y, m = (y - 1, 12) if m == 1 else (y, m - 1)

    with c3:
        if st.button("▶", key=f"{prefix}_next", use_container_width=True):
            y, m = (y + 1, 1) if m == 12 else (y, m + 1)

    with c4:
        if st.button("📍 This month", key=f"{prefix}_today",
                     use_container_width=True):
            y, m = today.year, today.month

    st.session_state[key] = (y, m)

    with c2:
        st.html(
            f"<div style='{SP_FONT}text-align:center;font-size:24px;"
            f"font-weight:800;color:#006747;padding-top:2px;'>"
            f"{_pycal.month_name[m]} {y}</div>"
        )

    return y, m


# ---------------------------------------------------------------------
# CALENDAR  -  month / week / year views built from every stage date
# ---------------------------------------------------------------------

# most important first: decides the colour of a day with several events
SP_KIND_PRIORITY = (
    "late", "deadline", "done", "live", "cmc", "isr",
    "uatdone", "uat", "scope", "new"
)

SP_DUE_WHAT = {
    "UAT": "Received on UAT",
    "Go-live": "Go-live",
    "Deadline": "Deadline",
}


def sp_kind_rank(kind):

    return (
        SP_KIND_PRIORITY.index(kind)
        if kind in SP_KIND_PRIORITY else 99
    )


def sp_rel_text(d, today, kind):
    """'in 3 days' / 'Today' / '5 days late' (overdue) / '5 days ago'."""

    n = int((d - today).days)

    if kind != "late" and n < 0:
        return "Yesterday" if n == -1 else f"{-n} days ago"

    return sp_rel_days(d, today)


def sp_cal_events(p, today, member=None):
    """Every dated milestone of every project, oldest first.

    dict(kind, date, project, member, status, what, pending)
    """

    if member:
        p = sp_filter_member(p, member)

    out = []

    for _, r in p.iterrows():

        status = r["_status"]
        pending = status not in SP_DONE

        base = {
            "project": r["Mandate"],
            "member": r["Allocation"],
            "status": r["Status"],
            "pending": pending,
        }

        def add(kind, date, what):
            if pd.notna(date):
                out.append({**base, "kind": kind, "date": date,
                            "what": what})

        if not p.attrs.get("added_is_scope"):
            add("new", r["_added"], "Added")

        add("scope", r["_scope"], "Under Scoping")

        uat = r["_uat"]

        if pd.notna(uat):
            missed = uat < today and status not in SP_UAT_OR_LATER
            add("late" if missed else "uat", uat, "Received on UAT")

        add("uatdone", r["_uat_done"], "UAT completed")
        add("isr", r["_isr"], "IS Review")
        add("cmc", r["_cmc"], "CMC")

        live = r["_live"]

        if pd.notna(live):

            if status in SP_COMPLETED:
                add("done", live, "Went LIVE")

            elif pending:
                add("late" if live < today else "live", live, "Go-live")

        dl = r["_deadline"]

        if pd.notna(dl) and pending \
                and not (pd.notna(live) and dl == live):
            add("late" if dl < today else "deadline", dl, "Deadline")

    out.sort(key=lambda e: (e["date"], str(e["project"])))

    return out


def sp_upcoming_deadline(p, today, days):
    """Pending projects whose DEADLINE (not go-live) falls in the window."""

    if not p.attrs.get("has_deadline", False):
        return p.iloc[0:0]

    end = today + pd.Timedelta(days=days)
    pend = sp_pending(p)

    m = pend[
        pend["_deadline"].notna()
        & (pend["_deadline"] >= today)
        & (pend["_deadline"] <= end)
        & (pend["_deadline"] != pend["_live"])
    ]

    return m.sort_values("_deadline")


def sp_cal_range(events, start, end):

    return [e for e in events if start <= e["date"] <= end]


def sp_cal_tag(e):
    """'🔴 Overdue · Deadline' for overdue items, plain label otherwise."""

    label = SP_CHIP[e["kind"]][2]

    if e["kind"] == "late":
        return f"{label} · {e['what']}"

    return label


def sp_cal_legend(events, kinds):
    """Legend chips that also show how many events each type has."""

    counts = {}

    for e in events:
        counts[e["kind"]] = counts.get(e["kind"], 0) + 1

    chips = ""

    for k in kinds:

        bg, fg, label = SP_CHIP[k]
        n = counts.get(k, 0)

        chips += (
            f"<span style='background:{bg};color:{fg};font-size:12px;"
            f"font-weight:700;border-radius:20px;padding:3px 11px;"
            f"margin:0 6px 6px 0;display:inline-block;"
            f"opacity:{1 if n else .45};'>{label} · {n}</span>"
        )

    return f"<div style='{SP_FONT}margin:2px 0 10px 0;'>{chips}</div>"


def sp_cal_month_html(events, y, m, today):

    by_day = {}

    for e in events:
        d = e["date"]
        if d.year == y and d.month == m:
            by_day.setdefault(d.day, []).append(e)

    weeks = _pycal.Calendar(firstweekday=0).monthdayscalendar(y, m)

    head = "".join(
        f"<th style='padding:8px 4px;background:#006747;color:#fff;"
        f"font-size:12px;letter-spacing:.8px;'>{d}</th>"
        for d in ("MON", "TUE", "WED", "THU", "FRI", "SAT", "SUN")
    )

    body = ""

    for week in weeks:

        body += "<tr>"

        for idx, day in enumerate(week):

            if day == 0:
                body += (
                    "<td style='background:#F3F4F6;border:1px solid "
                    "#E5E7EB;height:112px;'></td>"
                )
                continue

            is_today = (
                today.year == y and today.month == m and today.day == day
            )

            bg = "#FFFBEB" if is_today else (
                "#F8FAFC" if idx >= 5 else "#FFFFFF"
            )

            border = "2px solid #F5B300" if is_today \
                else "1px solid #E5E7EB"

            num_style = (
                "background:#006747;color:#fff;" if is_today
                else "color:#374151;"
            )

            cell = (
                f"<div style='display:inline-block;min-width:22px;"
                f"text-align:center;border-radius:11px;font-size:12px;"
                f"font-weight:800;padding:1px 4px;margin-bottom:3px;"
                f"{num_style}'>{day}</div>"
            )

            items = sorted(
                by_day.get(day, []), key=lambda e: sp_kind_rank(e["kind"])
            )

            for e in items[:3]:

                bgc, fg, tag = SP_CHIP[e["kind"]]
                icon = tag.split(" ", 1)[0]
                name = e["project"]

                short = sp_esc(name if len(name) <= 14 else name[:13] + "…")

                tip = sp_esc(
                    f"{e['what']}: {name}"
                    + (f" ({e['member']})" if e["member"] else "")
                )

                cell += (
                    f"<div title='{tip}' "
                    f"style='background:{bgc};color:{fg};font-size:11px;"
                    f"font-weight:600;border-radius:6px;padding:2px 5px;"
                    f"margin-bottom:2px;white-space:nowrap;"
                    f"overflow:hidden;text-overflow:ellipsis;'>"
                    f"{icon} {short}</div>"
                )

            if len(items) > 3:

                rest = "&#10;".join(
                    sp_esc(f"{e['what']}: {e['project']}")
                    for e in items[3:]
                )

                cell += (
                    f"<div title=\"{rest}\" style='font-size:11px;"
                    f"color:#6B7280;font-weight:600;'>"
                    f"+{len(items) - 3} more</div>"
                )

            body += (
                f"<td style='vertical-align:top;border:{border};"
                f"background:{bg};height:112px;padding:4px;'>{cell}</td>"
            )

        body += "</tr>"

    return (
        f"<div style='overflow-x:auto;{SP_FONT}'>"
        "<table style='border-collapse:separate;border-spacing:0;"
        "width:100%;min-width:700px;table-layout:fixed;"
        "border-radius:12px;overflow:hidden;'>"
        f"<tr>{head}</tr>{body}</table></div>"
    )


def sp_cal_week_html(events, start, today):
    """7 columns (Mon-Sun), every event shown in full - nothing is cut."""

    head = ""
    body = ""

    for i in range(7):

        d = start + pd.Timedelta(days=i)
        is_today = d == today

        head += (
            f"<th style='padding:8px 6px;"
            f"background:{'#F5B300' if is_today else '#006747'};"
            f"color:{'#1F2937' if is_today else '#FFFFFF'};"
            f"text-align:center;'>"
            f"<div style='font-size:11px;letter-spacing:.8px;'>"
            f"{d.strftime('%a').upper()}</div>"
            f"<div style='font-size:20px;font-weight:800;"
            f"line-height:1.1;'>{d.day}</div>"
            f"<div style='font-size:11px;opacity:.85;'>"
            f"{d.strftime('%b')}</div></th>"
        )

        items = sorted(
            [e for e in events if e["date"] == d],
            key=lambda e: sp_kind_rank(e["kind"])
        )

        cell = ""

        for e in items:

            bgc, fg, _tag = SP_CHIP[e["kind"]]

            cell += (
                f"<div style='background:{bgc};color:{fg};"
                f"border-radius:9px;padding:7px 8px;margin-bottom:6px;'>"
                f"<div style='font-size:10.5px;font-weight:800;"
                f"opacity:.92;'>{sp_esc(sp_cal_tag(e))}</div>"
                f"<div style='font-size:12.5px;font-weight:700;"
                f"line-height:1.25;word-break:break-word;margin-top:2px;'>"
                f"{sp_esc(e['project'])}</div>"
                f"<div style='font-size:11px;opacity:.85;margin-top:2px;'>"
                f"👤 {sp_esc(e['member'] or 'Unassigned')}</div></div>"
            )

        if not cell:
            cell = (
                "<div style='color:#CBD5E1;text-align:center;"
                "font-size:20px;padding-top:34px;'>·</div>"
            )

        bg = "#FFFBEB" if is_today else (
            "#F8FAFC" if i >= 5 else "#FFFFFF"
        )

        border = "2px solid #F5B300" if is_today else "1px solid #E5E7EB"

        body += (
            f"<td style='vertical-align:top;border:{border};"
            f"background:{bg};padding:6px;height:200px;'>{cell}</td>"
        )

    return (
        f"<div style='overflow-x:auto;{SP_FONT}'>"
        "<table style='border-collapse:separate;border-spacing:0;"
        "width:100%;min-width:860px;table-layout:fixed;"
        "border-radius:12px;overflow:hidden;'>"
        f"<tr>{head}</tr><tr>{body}</tr></table></div>"
    )


def sp_cal_year_html(events, year, today):
    """12 small month calendars. A coloured day has at least one event;
    hover a day to see what is on it."""

    by_day = {}

    for e in events:
        d = e["date"]
        if d.year == year:
            by_day.setdefault((d.month, d.day), []).append(e)

    cards = ""

    for m in range(1, 13):

        weeks = _pycal.Calendar(firstweekday=0).monthdayscalendar(year, m)

        total = sum(len(v) for (mm, _d), v in by_day.items() if mm == m)

        is_now = today.year == year and today.month == m

        head = "".join(
            f"<th style='font-size:10px;color:#6B7280;font-weight:700;"
            f"padding:2px 0;'>{d}</th>"
            for d in ("M", "T", "W", "T", "F", "S", "S")
        )

        rows = ""

        for week in weeks:

            rows += "<tr>"

            for day in week:

                if day == 0:
                    rows += "<td></td>"
                    continue

                items = sorted(
                    by_day.get((m, day), []),
                    key=lambda e: sp_kind_rank(e["kind"])
                )

                ring = (
                    "outline:2px solid #F5B300;outline-offset:-2px;"
                    if (is_now and today.day == day) else ""
                )

                if items:

                    bgc, fg, _tag = SP_CHIP[items[0]["kind"]]

                    tip = "&#10;".join(
                        sp_esc(
                            f"{SP_CHIP[e['kind']][2].split(' ', 1)[0]} "
                            f"{e['what']}: {e['project']}"
                        )
                        for e in items
                    )

                    rows += (
                        f"<td title=\"{day} {_pycal.month_abbr[m]}&#10;{tip}\" "
                        f"style='background:{bgc};color:{fg};"
                        f"font-weight:800;font-size:12px;height:28px;"
                        f"text-align:center;border-radius:7px;"
                        f"cursor:default;{ring}'>{day}</td>"
                    )

                else:

                    rows += (
                        f"<td style='color:#4B5563;font-size:12px;"
                        f"height:28px;text-align:center;{ring}'>"
                        f"{day}</td>"
                    )

            rows += "</tr>"

        badge = (
            f"<span style='background:#E8F5EF;color:#006747;"
            f"font-size:11px;font-weight:800;border-radius:20px;"
            f"padding:1px 9px;'>{total} event{'s' if total != 1 else ''}</span>"
            if total else
            "<span style='color:#9CA3AF;font-size:11px;'>no events</span>"
        )

        cards += (
            f"<div style='background:#FFFFFF;"
            f"border:{'2px solid #006747' if is_now else '1px solid #DDE5E1'};"
            f"border-radius:14px;padding:10px 12px;"
            f"box-shadow:0 2px 8px rgba(0,103,71,.05);'>"
            f"<div style='display:flex;justify-content:space-between;"
            f"align-items:center;margin-bottom:6px;'>"
            f"<span style='font-size:15px;font-weight:800;color:#006747;'>"
            f"{_pycal.month_name[m]}</span>{badge}</div>"
            f"<table style='width:100%;border-collapse:separate;"
            f"border-spacing:2px;table-layout:fixed;'>"
            f"<tr>{head}</tr>{rows}</table></div>"
        )

    return (
        f"<div style='{SP_FONT}display:grid;"
        "grid-template-columns:repeat(auto-fill,minmax(235px,1fr));"
        f"gap:14px;'>{cards}</div>"
    )


def _sp_cal_jump(anchor_key, jump_key):

    value = st.session_state.get(jump_key)

    if value:
        st.session_state[anchor_key] = value


def sp_cal_shift(anchor, view, step):

    ts = pd.Timestamp(anchor)

    if view == "Week":
        ts = ts + pd.Timedelta(days=7 * step)
    elif view == "Year":
        ts = ts + pd.DateOffset(years=step)
    else:
        ts = ts + pd.DateOffset(months=step)

    return ts.date()


def sp_cal_title(anchor, view):

    ts = pd.Timestamp(anchor)

    if view == "Year":
        return str(ts.year)

    if view == "Week":

        start = ts - pd.Timedelta(days=ts.weekday())
        end = start + pd.Timedelta(days=6)

        if start.year == end.year:
            return f"{start.strftime('%d %b')} – {end.strftime('%d %b %Y')}"

        return (
            f"{start.strftime('%d %b %Y')} – {end.strftime('%d %b %Y')}"
        )

    return f"{_pycal.month_name[ts.month]} {ts.year}"


def sp_cal_nav(today, view, prefix="sp_cal"):
    """◀  title  ▶  | Today | jump to date.  Returns the anchor date.
    One anchor is shared by Month / Week / Year, so switching view keeps
    you in the same place.  Each prefix keeps its own anchor."""

    key = f"{prefix}_anchor"
    noun = {"Week": "week", "Month": "month", "Year": "year"}[view]

    if key not in st.session_state:
        st.session_state[key] = today.date()

    anchor = st.session_state[key]

    c1, c2, c3, c4, c5 = st.columns([1, 5, 1, 2, 3])

    with c1:
        if st.button("◀", key=f"{prefix}_prev", width="stretch",
                     help=f"Previous {noun}"):
            anchor = sp_cal_shift(anchor, view, -1)

    with c3:
        if st.button("▶", key=f"{prefix}_next", width="stretch",
                     help=f"Next {noun}"):
            anchor = sp_cal_shift(anchor, view, 1)

    with c4:
        if st.button("📍 Today", key=f"{prefix}_today", width="stretch",
                     help="Come back to today"):
            anchor = today.date()

    st.session_state[key] = anchor

    with c2:
        st.html(
            f"<div style='{SP_FONT}text-align:center;font-size:24px;"
            f"font-weight:800;color:#006747;padding-top:2px;'>"
            f"{sp_cal_title(anchor, view)}</div>"
        )

    with c5:

        jump_key = f"{prefix}_jump_{anchor.isoformat()}"

        st.date_input(
            "Jump to date",
            value=anchor,
            key=jump_key,
            format="DD/MM/YYYY",
            on_change=_sp_cal_jump,
            args=(key, jump_key),
            label_visibility="collapsed",
            help="Pick any date to jump straight to it"
        )

    return st.session_state[key]


# ---------------------------------------------------------------------
# FILTERS  (search / team member / quick presets)
# ---------------------------------------------------------------------

SP_KIND_COLOR = {
    "scope": "#A21CAF", "uat": "#F59E0B", "uatdone": "#EA580C",
    "isr": "#0D9488", "cmc": "#4F46E5", "live": "#16A34A",
    "done": "#006747", "deadline": "#1E293B", "new": "#2563EB",
    "late": "#DC2626",
}

# quick filters: label + a test applied to each event
SP_PRESETS = {
    "all": ("Everything", None),
    "risk": ("⚠️ Overdue & deadlines",
             lambda e: e["kind"] in ("late", "deadline")),
    "live": ("🟢 Go-lives",
             lambda e: e["what"] in ("Go-live", "Went LIVE")),
    "uat": ("🧪 UAT",
            lambda e: e["what"] in ("Received on UAT", "UAT completed")),
    "approvals": ("✅ IS Review & CMC",
                  lambda e: e["what"] in ("IS Review", "CMC")),
    "custom": ("🎛️ Choose myself…", None),
}

SP_VIEW_HELP = {
    "Month": "Full month grid. Hover a coloured chip to see the full "
             "project name.",
    "Week": "One week, day by day. Every event is shown in full.",
    "Year": "All 12 months at a glance. Coloured days have events - "
            "hover a day for details.",
}


def sp_kind_name(kind):
    """'🟡 Received on UAT' -> 'Received on UAT' (no emoji, for charts)."""

    return SP_CHIP[kind][2].split(" ", 1)[1]


def sp_cal_reset_filters():

    st.session_state["sp_cal_search"] = ""
    st.session_state["sp_cal_member"] = "All"
    st.session_state["sp_cal_preset"] = "all"
    st.session_state.pop("sp_cal_kinds", None)


def sp_cal_visible(events, text, preset, kinds):
    """Apply the search box, the quick filter and the custom kinds."""

    text = (text or "").strip().lower()
    test = SP_PRESETS[preset][1]

    out = []

    for e in events:

        if preset == "custom" and e["kind"] not in kinds:
            continue

        if test is not None and not test(e):
            continue

        if text and text not in e["project"].lower() \
                and text not in (e["member"] or "").lower():
            continue

        out.append(e)

    return out


# ---------------------------------------------------------------------
# REPORTS  (weekly / monthly / yearly / multi-year)
# ---------------------------------------------------------------------

def sp_period_range(view, anchor):

    a = pd.Timestamp(anchor)

    if view == "Week":
        start = a - pd.Timedelta(days=a.weekday())
        return start, start + pd.Timedelta(days=6)

    if view == "Year":
        return pd.Timestamp(a.year, 1, 1), pd.Timestamp(a.year, 12, 31)

    return (
        pd.Timestamp(a.year, a.month, 1),
        pd.Timestamp(a.year, a.month, _pycal.monthrange(a.year, a.month)[1])
    )


def sp_prev_range(view, start):

    if view == "Week":
        s = start - pd.Timedelta(days=7)
        return s, s + pd.Timedelta(days=6)

    if view == "Year":
        return (
            pd.Timestamp(start.year - 1, 1, 1),
            pd.Timestamp(start.year - 1, 12, 31)
        )

    return sp_period_range("Month", (start - pd.Timedelta(days=1)).date())


def sp_report_counts(p, events, start, end):
    """Numbers for one period."""

    rng = [e for e in events if start <= e["date"] <= end]

    def n(what):
        return sum(1 for e in rng if e["what"] == what)

    added = p["_added"]

    return {
        "live": n("Went LIVE"),
        "new": int(((added >= start) & (added <= end)).sum()),
        "pending": n("Go-live"),
        "uat": n("Received on UAT"),
        "uatdone": n("UAT completed"),
        "isr": n("IS Review"),
        "cmc": n("CMC"),
        "late": sum(1 for e in rng if e["kind"] == "late"),
    }


def sp_delta_text(now, before, noun):

    d = now - before

    if d > 0:
        return f"▲ {d} more than last {noun}"

    if d < 0:
        return f"▼ {-d} fewer than last {noun}"

    return f"same as last {noun}"


def sp_report_sections(rng, added_is_scope):
    """[(title, events)] for the lists inside a report."""

    def pick(fn):
        return [e for e in rng if fn(e)]

    new_what = "Under Scoping" if added_is_scope else "Added"

    secs = [
        ("✅ Went LIVE", pick(lambda e: e["what"] == "Went LIVE")),
        ("🆕 New projects", pick(lambda e: e["what"] == new_what)),
    ]

    if not added_is_scope:
        secs.append(
            ("🟣 Started scoping",
             pick(lambda e: e["what"] == "Under Scoping"))
        )

    secs += [
        ("🟡 Received on UAT",
         pick(lambda e: e["what"] == "Received on UAT")),
        ("🟠 UAT completed",
         pick(lambda e: e["what"] == "UAT completed")),
        ("🔷 IS Review", pick(lambda e: e["what"] == "IS Review")),
        ("🟦 CMC", pick(lambda e: e["what"] == "CMC")),
        ("⏳ Go-live planned, not live yet",
         pick(lambda e: e["what"] == "Go-live")),
        ("🏁 Deadlines still open",
         pick(lambda e: e["what"] == "Deadline")),
        ("🔴 Overdue", pick(lambda e: e["kind"] == "late")),
    ]

    return secs


def sp_member_table(rng, added_is_scope):
    """Who did what in the period."""

    new_what = "Under Scoping" if added_is_scope else "Added"

    cols = {
        "Went LIVE": "Went LIVE", new_what: "New projects",
        "Received on UAT": "Received on UAT", "IS Review": "IS Review",
        "CMC": "CMC",
    }

    rows = {}

    for e in rng:

        label = cols.get(e["what"])

        if label is None:
            continue

        for name in (sp_split_members(e["member"]) or ["Unassigned"]):

            r = rows.setdefault(name, {
                "Team member": name, "New projects": 0,
                "Received on UAT": 0, "IS Review": 0, "CMC": 0,
                "Went LIVE": 0
            })

            r[label] += 1

    out = pd.DataFrame(list(rows.values()))

    if out.empty:
        return out

    out["Total"] = out[
        ["New projects", "Received on UAT", "IS Review", "CMC", "Went LIVE"]
    ].sum(axis=1)

    return out.sort_values(
        ["Total", "Team member"], ascending=[False, True]
    ).reset_index(drop=True)


def sp_df_excel(df, sheet="Report"):
    """DataFrame -> .xlsx bytes (for the download buttons)."""

    buf = BytesIO()

    with pd.ExcelWriter(
        buf, engine="openpyxl", datetime_format="DD-MM-YYYY"
    ) as xw:

        df.to_excel(xw, index=False, sheet_name=sheet)
        ws = xw.sheets[sheet]

        for i, col in enumerate(df.columns, start=1):
            width = max(
                [len(str(col))] + [len(str(v)) for v in df[col].head(300)]
            ) + 2
            ws.column_dimensions[get_column_letter(i)].width = min(width, 60)

    return buf.getvalue()


def sp_events_frame(rng):

    return pd.DataFrame([
        {
            "Date": e["date"],
            "Stage": e["what"],
            "Project": e["project"],
            "Team member": e["member"],
            "Status": e["status"],
        }
        for e in rng
    ], columns=["Date", "Stage", "Project", "Team member", "Status"])


def sp_period_summary_text(p, rng, label, today, added_is_scope):
    """Plain-text status update for the chosen period."""

    # "LIVE" and "Live" are the same status: count them together
    status = p["Status"].replace("", "Unspecified")
    key = status.str.lower()
    shown = status.groupby(key).agg(lambda s: s.value_counts().index[0])
    counts = key.value_counts().rename(index=shown.to_dict())

    lines = [
        f"SMARTPAY PROJECT SUMMARY - {label}",
        f"Prepared: {sp_fmt_date(today)}",
        "",
        f"Projects in scope: {len(p)}",
        "  " + " | ".join(f"{k}: {v}" for k, v in counts.items()),
        ""
    ]

    for title, items in sp_report_sections(rng, added_is_scope):

        if not items:
            continue

        lines.append(f"{title.split(' ', 1)[1]}: {len(items)}")

        for e in items:
            lines.append(
                f"  - {e['project']} ({e['member'] or 'unassigned'}) "
                f"- {sp_fmt_date(e['date'])}"
            )

        lines.append("")

    od = sp_overdue(p, today)

    if len(od):

        lines.append(f"OVERDUE TODAY: {len(od)}")

        for _, r in od.head(10).iterrows():
            lines.append(
                f"  - {r['Project']} ({r['Team Member'] or 'unassigned'}) "
                f"- {r['Overdue Milestone']} {r['Due Date']}, "
                f"{r['Days Overdue']} days late"
            )

    return "\n".join(lines).strip() + "\n"


def sp_report_chart(rng, period, start):
    """Stacked bars: how many events of each type, per day / month."""

    if not rng:
        return None

    if period == "Year":
        order = [_pycal.month_abbr[m] for m in range(1, 13)]

        def bucket(e):
            return _pycal.month_abbr[e["date"].month]

    elif period == "Month":
        last = _pycal.monthrange(start.year, start.month)[1]
        order = [str(d) for d in range(1, last + 1)]

        def bucket(e):
            return str(e["date"].day)

    else:
        order = [
            (start + pd.Timedelta(days=i)).strftime("%a %d")
            for i in range(7)
        ]

        def bucket(e):
            return e["date"].strftime("%a %d")

    df = pd.DataFrame([
        {"Period": bucket(e), "Type": sp_kind_name(e["kind"])}
        for e in rng
    ])

    df = df.groupby(["Period", "Type"]).size().reset_index(name="Events")

    fig = px.bar(
        df, x="Period", y="Events", color="Type", barmode="stack",
        category_orders={"Period": order},
        color_discrete_map={
            sp_kind_name(k): c for k, c in SP_KIND_COLOR.items()
        }
    )

    fig.update_layout(
        height=320, margin=dict(l=10, r=10, t=10, b=10),
        legend_title_text="", xaxis_title="", yaxis_title="Events"
    )

    return fig


def sp_render_multi_year(pm, events, today, years):
    """Year-by-year comparison."""

    chosen = st.multiselect(
        "Years to compare",
        years,
        default=years[-6:],
        key="sp_rpt_years",
        help="Pick the years you want side by side."
    )

    if not chosen:
        st.info("Pick at least one year to compare.")
        return

    chosen = sorted(chosen)

    rows = []

    for y in chosen:

        c = sp_report_counts(
            pm, events, pd.Timestamp(y, 1, 1), pd.Timestamp(y, 12, 31)
        )

        rows.append({
            "Year": str(y),
            "New projects": c["new"],
            "Received on UAT": c["uat"],
            "UAT completed": c["uatdone"],
            "IS Review": c["isr"],
            "CMC": c["cmc"],
            "Went LIVE": c["live"],
            "Go-live pending": c["pending"],
            "Overdue": c["late"],
        })

    table = pd.DataFrame(rows)

    best = table.loc[table["Went LIVE"].idxmax()]

    k1, k2, k3, k4 = st.columns(4)

    with k1:
        st.html(sp_kpi("YEARS", len(chosen), "#6B7280",
                       f"{chosen[0]} to {chosen[-1]}", "📚"))
    with k2:
        st.html(sp_kpi("WENT LIVE", int(table["Went LIVE"].sum()),
                       "#006747", "in these years", "✅"))
    with k3:
        st.html(sp_kpi("NEW PROJECTS", int(table["New projects"].sum()),
                       "#2563EB", "in these years", "🆕"))
    with k4:
        st.html(sp_kpi(
            "BEST YEAR",
            best["Year"] if best["Went LIVE"] else "–",
            "#F59E0B",
            f"{int(best['Went LIVE'])} go-lives" if best["Went LIVE"]
            else "no go-lives yet", "🏆"))

    sp_section("📊 Year by year", "Each bar is the number of projects that "
               "reached that step in the year.")

    long = table.melt(
        id_vars="Year",
        value_vars=["New projects", "Received on UAT", "IS Review",
                    "CMC", "Went LIVE"],
        var_name="Step", value_name="Projects"
    )

    fig = px.bar(
        long, x="Year", y="Projects", color="Step", barmode="group",
        color_discrete_map={
            "New projects": "#2563EB", "Received on UAT": "#F59E0B",
            "IS Review": "#0D9488", "CMC": "#4F46E5",
            "Went LIVE": "#006747"
        }
    )

    fig.update_layout(
        height=330, margin=dict(l=10, r=10, t=10, b=10),
        legend_title_text="", xaxis_title="", yaxis_title="Projects"
    )

    st.plotly_chart(fig, width="stretch")

    sp_section("📈 Go-lives by month, year against year",
               "See which months are busy.")

    month_rows = []

    for e in events:
        if e["what"] == "Went LIVE" and e["date"].year in chosen:
            month_rows.append({
                "Month": _pycal.month_abbr[e["date"].month],
                "Year": str(e["date"].year)
            })

    if month_rows:

        md = pd.DataFrame(month_rows).groupby(
            ["Month", "Year"]
        ).size().reset_index(name="Went LIVE")

        fig2 = px.bar(
            md, x="Month", y="Went LIVE", color="Year", barmode="group",
            category_orders={
                "Month": [_pycal.month_abbr[m] for m in range(1, 13)]
            }
        )

        fig2.update_layout(
            height=300, margin=dict(l=10, r=10, t=10, b=10),
            legend_title_text="", xaxis_title="", yaxis_title="Went LIVE"
        )

        st.plotly_chart(fig2, width="stretch")

    else:
        st.caption("No go-lives recorded in these years.")

    sp_section("🧾 Numbers")

    st.dataframe(table, hide_index=True, width="stretch")

    st.download_button(
        "⬇ Download year comparison (.xlsx)",
        sp_df_excel(table, "Years"),
        "SmartPay_Years_Comparison.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="sp_rpt_dl_years",
        width="stretch"
    )


def sp_render_report(p, today, years, members):

    c1, c2 = st.columns([3, 2])

    with c1:
        period = st.radio(
            "Report type",
            ["Week", "Month", "Year", "Multi"],
            horizontal=True,
            key="sp_rpt_period",
            format_func=lambda v: {
                "Week": "🗓️ Weekly", "Month": "📅 Monthly",
                "Year": "📆 Yearly", "Multi": "📚 Multi-year"
            }[v]
        )

    with c2:
        member = st.selectbox(
            "Team member", ["All"] + members, key="sp_rpt_member"
        )

    pm = p if member == "All" else sp_filter_member(p, member)
    events = sp_cal_events(p, today, None if member == "All" else member)

    if period == "Multi":
        sp_render_multi_year(pm, events, today, years)
        return

    noun = {"Week": "week", "Month": "month", "Year": "year"}[period]

    anchor = sp_cal_nav(today, period, "sp_rpt")
    start, end = sp_period_range(period, anchor)
    pstart, pend = sp_prev_range(period, start)

    label = sp_cal_title(anchor, period)
    if period == "Week":
        label = "Week " + label

    now = sp_report_counts(pm, events, start, end)
    before = sp_report_counts(pm, events, pstart, pend)

    def kpi(title, key, color, icon):
        st.html(sp_kpi(
            title, now[key], color,
            sp_delta_text(now[key], before[key], noun), icon
        ))

    a, b, c = st.columns(3)

    with a:
        kpi("WENT LIVE", "live", "#006747", "✅")
    with b:
        kpi("NEW PROJECTS", "new", "#2563EB", "🆕")
    with c:
        kpi("GO-LIVE PENDING", "pending", "#F59E0B", "⏳")

    d, e_, f, g = st.columns(4)

    with d:
        kpi("RECEIVED ON UAT", "uat", "#D97706", "🟡")
    with e_:
        kpi("IS REVIEW", "isr", "#0D9488", "🔷")
    with f:
        kpi("CMC", "cmc", "#4F46E5", "🟦")
    with g:
        kpi("OVERDUE", "late", "#DC2626", "🔴")

    rng = [e for e in events if start <= e["date"] <= end]

    sp_section(
        f"📊 What happened - {label}",
        "Every dated step in this period, by type."
    )

    fig = sp_report_chart(rng, period, start)

    if fig is None:
        st.info(f"No dates fall in this {noun}. Use ◀ ▶ to look at another "
                f"{noun}.")
    else:
        st.plotly_chart(fig, width="stretch")

    members_tbl = sp_member_table(rng, p.attrs.get("added_is_scope", False))

    if not members_tbl.empty:

        sp_section("👥 By team member")

        st.dataframe(members_tbl, hide_index=True, width="stretch")

    sp_section("📋 Project lists", "Open a section to see the projects.")

    empty = []

    for title, items in sp_report_sections(
        rng, p.attrs.get("added_is_scope", False)
    ):

        if not items:
            empty.append(title.split(" ", 1)[1])
            continue

        with st.expander(f"{title}  ({len(items)})",
                         expanded=title.startswith("✅")):
            st.html(sp_event_cards(items, today, ""))

    if empty:
        st.caption("Nothing in this period for: " + ", ".join(empty) + ".")

    sp_section(
        "📝 Ready-to-send status update",
        "Copy this into an email, or download it."
    )

    summary = sp_period_summary_text(
        pm, rng, label, today, p.attrs.get("added_is_scope", False)
    )

    st.code(summary, language=None)

    safe = label.replace(" ", "_").replace("–", "to")

    d1, d2 = st.columns(2)

    with d1:
        st.download_button(
            "⬇ Download summary (.txt)",
            summary,
            f"SmartPay_Summary_{safe}.txt",
            "text/plain",
            key="sp_rpt_dl_txt",
            width="stretch"
        )

    with d2:
        st.download_button(
            "⬇ Download all dates in this period (.xlsx)",
            sp_df_excel(sp_events_frame(rng), "Dates"),
            f"SmartPay_Dates_{safe}.xlsx",
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet",
            key="sp_rpt_dl_xlsx",
            width="stretch"
        )


# ---------------------------------------------------------------------
# THE PAGE
# ---------------------------------------------------------------------

def sp_render_calendar_page(projects_df):

    render_header(
        'SMARTPAY PROJECT MANAGEMENT',
        '📅 Project Calendar',
        'See what is due, what is late, and what happened each week, '
        'month and year.',
        'CALENDAR'
    )

    p = sp_project_frame(projects_df)
    today = sp_today()

    overdue = sp_overdue(p, today)
    due7 = len(sp_upcoming_live(p, today, 7)) \
        + len(sp_upcoming_uat(p, today, 7)) \
        + len(sp_upcoming_deadline(p, today, 7))
    uat30 = len(sp_upcoming_uat(p, today, 30))
    live30 = len(sp_upcoming_live(p, today, 30))

    k1, k2, k3, k4 = st.columns(4)

    with k1:
        st.html(sp_kpi("OVERDUE", len(overdue), "#DC2626",
                       "need attention now", "🔴"))
    with k2:
        st.html(sp_kpi("THIS WEEK", due7, "#F59E0B",
                       "due in next 7 days", "⏰"))
    with k3:
        st.html(sp_kpi(
            "UAT SOON",
            uat30 if p.attrs.get("has_uat") else "–",
            "#2563EB",
            "next 30 days" if p.attrs.get("has_uat")
            else "add 'Received on UAT Date' column", "🟡"))
    with k4:
        st.html(sp_kpi("GO-LIVE SOON", live30, "#006747",
                       "next 30 days", "🟢"))

    if not p.attrs.get("has_uat"):
        st.info(
            "💡 UAT dates are not in your project sheet yet. Add a column "
            "named **Received on UAT Date** in projects.xlsx and UAT dates "
            "will appear here automatically."
        )

    years = sorted({
        int(y) for y in pd.concat([
            p["_added"], p["_live"], p["_uat"], p["_deadline"],
            p["_scope"], p["_cmc"], p["_isr"], p["_uat_done"]
        ]).dropna().dt.year.unique()
    } | {today.year})

    members = sorted(
        {n for names in p["_members"] for n in names},
        key=str.lower
    )

    tab_cal, tab_due, tab_rep = st.tabs([
        "📅 Calendar", "📌 What's due", "📊 Reports"
    ])

    # ------------------------------------------------------------
    # CALENDAR  (Month / Week / Year)
    # ------------------------------------------------------------

    with tab_cal:

        v1, v2 = st.columns([3, 4])

        with v1:
            view = st.radio(
                "View",
                ["Month", "Week", "Year"],
                horizontal=True,
                key="sp_cal_view",
                format_func=lambda v: {
                    "Month": "📅 Month", "Week": "🗓️ Week",
                    "Year": "📆 Year"
                }[v],
                label_visibility="collapsed"
            )

        with v2:
            st.caption(SP_VIEW_HELP[view])

        anchor = sp_cal_nav(today, view)
        a = pd.Timestamp(anchor)

        kind_options = [
            k for k in SP_CHIP
            if not (k == "new" and p.attrs.get("added_is_scope"))
        ]

        f1, f2, f3, f4 = st.columns([3, 2, 2, 1])

        with f1:
            text = st.text_input(
                "Search",
                placeholder="Project or person name…",
                key="sp_cal_search"
            )

        with f2:
            member = st.selectbox(
                "Team member", ["All"] + members, key="sp_cal_member"
            )

        with f3:
            preset = st.selectbox(
                "Show",
                list(SP_PRESETS),
                format_func=lambda k: SP_PRESETS[k][0],
                key="sp_cal_preset"
            )

        with f4:
            st.html("<div style='height:1.65rem'></div>")
            st.button(
                "↺ Reset", key="sp_cal_reset", width="stretch",
                on_click=sp_cal_reset_filters,
                help="Clear the search and filters"
            )

        kinds = kind_options

        if preset == "custom":
            kinds = st.multiselect(
                "Types to show",
                kind_options,
                default=kind_options,
                format_func=lambda k: SP_CHIP[k][2],
                key="sp_cal_kinds"
            )

        events = sp_cal_visible(
            sp_cal_events(p, today, None if member == "All" else member),
            text, preset, kinds
        )

        legend_kinds = [
            k for k in kind_options if any(e["kind"] == k for e in events)
        ]

        if view == "Month":

            y, m = a.year, a.month
            start = pd.Timestamp(y, m, 1)
            end = pd.Timestamp(y, m, _pycal.monthrange(y, m)[1])
            shown = sp_cal_range(events, start, end)

            st.html(sp_cal_legend(shown, legend_kinds))
            st.html(sp_cal_month_html(shown, y, m, today))

            sp_section(
                f"📋 Everything in {_pycal.month_name[m]} {y} "
                f"({len(shown)})",
                "Same events as the calendar, in a readable list."
            )
            st.html(sp_event_cards(
                shown, today,
                "No events in this month. Try ◀ ▶, or press ↺ Reset."
            ))

        elif view == "Week":

            start = a - pd.Timedelta(days=a.weekday())
            end = start + pd.Timedelta(days=6)
            shown = sp_cal_range(events, start, end)

            st.html(sp_cal_legend(shown, legend_kinds))
            st.html(sp_cal_week_html(shown, start, today))

            sp_section(
                f"📋 Everything in this week ({len(shown)})",
                f"{start.strftime('%d %b')} – {end.strftime('%d %b %Y')}"
            )
            st.html(sp_event_cards(
                shown, today,
                "No events in this week. Try ◀ ▶, or press ↺ Reset."
            ))

        else:

            y = a.year
            shown = sp_cal_range(
                events, pd.Timestamp(y, 1, 1), pd.Timestamp(y, 12, 31)
            )

            st.html(sp_cal_legend(shown, legend_kinds))
            st.html(sp_cal_year_html(shown, y, today))

            sp_section(
                f"📋 Month by month - {y} ({len(shown)})",
                "Open a month to see every event in it."
            )

            for mth in range(1, 13):

                items = [e for e in shown if e["date"].month == mth]

                if not items:
                    continue

                with st.expander(
                    f"{_pycal.month_name[mth]} {y}  ({len(items)})",
                    expanded=(y == today.year and mth == today.month)
                ):
                    st.html(sp_event_cards(items, today, ""))

    # ------------------------------------------------------------
    # WHAT'S DUE
    # ------------------------------------------------------------

    with tab_due:

        st.caption(
            "Your to-do list: what is already late, and what is coming up."
        )

        c1, c2, c3 = st.columns([3, 2, 2])

        with c1:
            show = st.radio(
                "Show",
                ["Everything", "Overdue", "UAT", "Go-live", "Deadline"],
                horizontal=True,
                key="sp_due_show"
            )

        with c2:
            window = st.selectbox(
                "Look ahead",
                [7, 14, 30, 60, 90],
                index=2,
                format_func=lambda d: f"Next {d} days",
                key="sp_due_window"
            )

        with c3:
            due_member = st.selectbox(
                "Team member", ["All"] + members, key="sp_due_member"
            )

        end = today + pd.Timedelta(days=window)
        all_events = sp_cal_events(
            p, today, None if due_member == "All" else due_member
        )

        late_items = [e for e in all_events if e["kind"] == "late"]
        soon = [
            e for e in all_events
            if e["kind"] in ("uat", "live", "deadline")
            and e["pending"] and today <= e["date"] <= end
        ]

        wanted = SP_DUE_WHAT.get(show)

        if wanted:
            late_items = [e for e in late_items if e["what"] == wanted]
            soon = [e for e in soon if e["what"] == wanted]

        elif show == "Overdue":
            soon = []

        sp_section(
            f"🔴 Overdue ({len(late_items)})",
            "These dates have passed and the project is not LIVE yet.",
            "#DC2626"
        )
        st.html(sp_event_cards(
            late_items[:40], today, "🎉 Nothing is overdue."
        ))

        if show != "Overdue":
            sp_section(
                f"🗓️ Coming up in the next {window} days ({len(soon)})",
                "Earliest first.", "#006747"
            )
            st.html(sp_event_cards(
                soon[:60], today,
                f"Nothing scheduled in the next {window} days."
            ))

    # ------------------------------------------------------------
    # REPORTS  (weekly / monthly / yearly / multi-year)
    # ------------------------------------------------------------

    with tab_rep:
        sp_render_report(p, today, years, members)



# =====================================================================
# AI ASSISTANT  -  free, runs entirely on the dashboard's own data
# =====================================================================
#  * Default engine: rule-based language understanding + pandas.
#    No API, no subscription, and no data leaves the server.
#  * Optional: add GROQ_API_KEY to secrets to let a free external LLM
#    answer open-ended questions (OFF by default - see page toggle).
# =====================================================================

SP_FILLER = set("""
a an the of for to in on at is are was were be been do does did me my show
give tell what whats which who whom how many much list all any about with
and or please can you could i we us our their them it this that there from
by as into than then also pls get need want know have has having currently
current now today status update details detail info information
""".split())

SP_DOMAIN = set("""
project projects team member members workload assigned assign allocation
summary summarise summarize report overview total count number data
dashboard issue issues crpl paysys smartpay uat live bau scoping
development sit cmc review
""".split())

SP_MONTH_LOOKUP = {}

for _i in range(1, 13):
    SP_MONTH_LOOKUP[_pycal.month_name[_i].lower()] = _i
    SP_MONTH_LOOKUP[_pycal.month_abbr[_i].lower()] = _i

SP_MONTH_LOOKUP["sept"] = 9


# -------------------------------------------------
# generic helpers
# -------------------------------------------------

def sp_norm(text):

    t = _re.sub(r"[^a-z0-9/&\-\s\.']", " ", str(text).lower())

    return _re.sub(r"\s+", " ", t).strip()


def sp_has(q, *phrases):

    return any(
        _re.search(r"(?<![a-z0-9])" + _re.escape(ph) + r"(?![a-z0-9])", q)
        for ph in phrases
    )


def sp_md_table(frame, max_rows=25):

    if frame is None or len(frame) == 0:
        return "_No records._"

    f = frame.head(max_rows).fillna("").astype(str)
    cols = list(f.columns)

    def cell(v):
        v = str(v).replace("|", "/").replace("\n", " ").replace("$", "\\$")
        return v if len(v) <= 90 else v[:89] + "…"

    lines = [
        "| " + " | ".join(cols) + " |",
        "|" + "|".join(["---"] * len(cols)) + "|"
    ]

    for _, r in f.iterrows():
        lines.append("| " + " | ".join(cell(v) for v in r) + " |")

    if len(frame) > max_rows:
        lines.append(f"\n_Showing {max_rows} of {len(frame)} records._")

    return "\n".join(lines)


def sp_counts_table(series, label):

    c = series.replace("", "Unspecified").value_counts()

    return pd.DataFrame({label: c.index, "Count": c.values})


def sp_parse_month(q, today):
    """Return (year, month) if the question names a month, else None."""

    if sp_has(q, "last month", "previous month"):
        ts = today - pd.DateOffset(months=1)
        return ts.year, ts.month

    if sp_has(q, "next month"):
        ts = today + pd.DateOffset(months=1)
        return ts.year, ts.month

    if sp_has(q, "this month", "current month", "month to date"):
        return today.year, today.month

    m = _re.search(
        r"(?<![a-z])(" + "|".join(SP_MONTH_LOOKUP) + r")(?![a-z])"
        r"(?:\s+(20\d\d))?",
        q
    )

    if m:
        return (
            int(m.group(2)) if m.group(2) else today.year,
            SP_MONTH_LOOKUP[m.group(1)]
        )

    return None


# -------------------------------------------------
# data loaders for the other sheets (cached)
# -------------------------------------------------

def sp_read_sheet(path, sheet, needs):

    raw = pd.read_excel(path, sheet_name=sheet, header=None)

    header_row = None

    for i in range(min(20, len(raw))):

        row = " ".join(
            str(x).lower() for x in raw.iloc[i] if pd.notna(x)
        )

        if all(n in row for n in needs):
            header_row = i
            break

    if header_row is None:
        return pd.DataFrame()

    out = pd.read_excel(path, sheet_name=sheet, header=header_row)
    out.columns = [str(c).strip() for c in out.columns]

    return out.dropna(how="all").reset_index(drop=True).fillna("")


def sp_data_path(name):

    return os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "data", name
    )


@st.cache_data(ttl=300, show_spinner=False)
def sp_load_crpl():

    try:
        return sp_read_sheet(
            sp_data_path("CRPL_All_Data_Exactly_20.xlsx"),
            "CRPL", ["crf no", "crf name"]
        )
    except Exception:
        return pd.DataFrame()


@st.cache_data(ttl=300, show_spinner=False)
def sp_load_paysys():

    try:
        path = sp_data_path(
            "PAYSYS_Weekly_Project_Update_04-Sep-2026.xlsx"
        )
        sheet = pd.ExcelFile(path).sheet_names[0]
        return sp_read_sheet(path, sheet, ["uat/live", "paysys response"])
    except Exception:
        return pd.DataFrame()


@st.cache_data(ttl=300, show_spinner=False)
def sp_load_is():

    try:
        out = sp_read_sheet(
            sp_data_path("IS Issues.xlsx"),
            pd.ExcelFile(sp_data_path("IS Issues.xlsx")).sheet_names[0],
            ["application name", "severity", "issues description"]
        )

        for col in ("Application Name", "Severity",
                    "Issues Description", "Status of Issue"):
            if col not in out.columns:
                out[col] = ""
            out[col] = (
                out[col].astype(str).str.replace(r"\s+", " ", regex=True)
                .str.strip()
            )

        out["Severity"] = out["Severity"].str.upper()

        out["Status of Issue"] = out["Status of Issue"].replace({
            "FIXED": "Fixed",
            "UNDER REVALIDATION": "Under Revalidation",
            "UNDER RE-VALIDATION": "Under Revalidation",
            "FIXATION IN PROGRESS": "Fixation in Progress"
        })

        return out

    except Exception:
        return pd.DataFrame()


@st.cache_data(ttl=120, show_spinner=False)
def sp_load_daily():

    try:
        return load_daily_issues_from_github()
    except Exception:
        return pd.DataFrame()


# -------------------------------------------------
# context + entity detection
# -------------------------------------------------

def sp_build_ctx(projects_df):

    p = sp_project_frame(projects_df)

    members = sorted({m for names in p["_members"] for m in names})

    return {
        "p": p,
        "today": sp_today(),
        "members": members,
        "statuses": sorted(
            {s for s in p["_status"] if s}
        )
    }


def sp_detect_members(q, members):

    found = []

    for name in members:

        low = name.lower()
        first = low.split()[0] if low.split() else low

        if sp_has(q, low):
            found.append(name)
            continue

        if len(first) >= 3 and sp_has(q, first):
            found.append(name)

    if found:
        return found[:4]

    # typo tolerance on first names
    words = [
        w for w in _re.findall(r"[a-z]{4,}", q)
        if w not in SP_FILLER and w not in SP_DOMAIN
        and w not in SP_MONTH_LOOKUP
    ]

    for name in members:

        first = name.lower().split()[0] if name.split() else ""

        if len(first) < 4:
            continue

        for w in words:
            if fuzz.ratio(w, first) >= 86:
                found.append(name)
                break

    return found[:4]


def sp_detect_statuses(q, statuses):

    wanted = []

    alias = {
        "scoping": ["SCOPING", "UNDER SCOPING"],
        "development": ["UNDER DEVELOPMENT", "DEVELOPMENT"],
        "developing": ["UNDER DEVELOPMENT", "DEVELOPMENT"],
        "in process": ["IN PROCESS", "INPROCESS"],
        "in progress": ["IN PROCESS", "INPROCESS"],
        "is review": ["IS REVIEW"],
        "review": ["IS REVIEW"],
    }

    for s in statuses:
        if sp_has(q, s.lower()):
            wanted.append(s)

    for key, vals in alias.items():
        if sp_has(q, key):
            wanted += [v for v in vals if v in statuses]

    return list(dict.fromkeys(wanted))


# -------------------------------------------------
# answer builders
# -------------------------------------------------

def sp_active(p):

    return p[~p["_status"].isin(SP_DONE)]


def sp_ans_overview(ctx):

    p, today = ctx["p"], ctx["today"]

    counts = p["_status"].value_counts()

    def n(s):
        return int(counts.get(s, 0))

    lines = [
        f"### SmartPay portfolio - {sp_fmt_date(today)}",
        f"- **Total projects:** {len(p)}",
        f"- **Active (not LIVE / BAU):** {len(sp_active(p))}",
        f"- **LIVE:** {n('LIVE')}  |  **UAT:** {n('UAT')}  |  **BAU:** {n('BAU')}",
        "",
        sp_md_table(sp_counts_table(p["Status"], "Status"))
    ]

    cats = sp_counts_table(p["Category"], "Category")

    if len(cats) > 1:
        lines += ["", "**By category**", sp_md_table(cats, 12)]

    return "\n".join(lines)


def sp_ans_status(ctx, wanted, member_names=None):

    p = ctx["p"]

    sub = p[p["_status"].isin(wanted)]

    if member_names:
        sub = sub[sub["_members"].apply(
            lambda ns: any(n in ns for n in member_names)
        )]

    out = [f"**{len(sub)} project(s) with status {' / '.join(wanted)}**"]

    if member_names:
        out[0] += f" for {', '.join(member_names)}"

    if len(sub):
        view = sp_view(sub)
        keep = [c for c in ("Project", "Team Member", "Category",
                            "Status", "Live Date") if c in view.columns]
        out += ["", sp_md_table(view[keep], 30)]

    return "\n".join(out)


def sp_workload_table(p, today):

    rows = []

    members = sorted({m for ns in p["_members"] for m in ns})

    late = sp_overdue(p, today)

    for m in members:

        mine = sp_filter_member(p, m)

        rows.append({
            "Team Member": m,
            "Total": len(mine),
            "Active": len(sp_active(mine)),
            "UAT": int((mine["_status"] == "UAT").sum()),
            "LIVE": int((mine["_status"] == "LIVE").sum()),
            "BAU": int((mine["_status"] == "BAU").sum()),
            "Overdue": int(late["Team Member"].apply(
                lambda s: m in sp_split_members(s)
            ).sum()) if len(late) else 0
        })

    out = pd.DataFrame(rows)

    if out.empty:
        return out

    return out.sort_values(
        ["Active", "Total"], ascending=False
    ).reset_index(drop=True)


def sp_ans_workload(ctx):

    p, today = ctx["p"], ctx["today"]

    table = sp_workload_table(p, today)

    if table.empty:
        return "No team allocation data is available."

    avg = table["Active"].mean()
    top = table.iloc[0]

    return (
        f"### Team workload\n"
        f"**{top['Team Member']}** carries the most active projects "
        f"({top['Active']}). Team average is **{avg:.1f}** active "
        f"projects per member.\n\n{sp_md_table(table, 30)}"
    )


def sp_ans_member(ctx, name, wanted=None):

    p, today = ctx["p"], ctx["today"]

    mine = sp_filter_member(p, name)

    if wanted:
        mine = mine[mine["_status"].isin(wanted)]

    table = sp_workload_table(p, today)
    row = table[table["Team Member"] == name]

    lines = [f"### {name}"]

    if not row.empty:

        r = row.iloc[0]
        rank = int(row.index[0]) + 1
        avg = table["Active"].mean()

        verdict = (
            "above" if r["Active"] > avg
            else "below" if r["Active"] < avg else "at"
        )

        lines += [
            f"- **Assigned projects:** {r['Total']}  "
            f"(**active:** {r['Active']}, UAT: {r['UAT']}, "
            f"LIVE: {r['LIVE']}, BAU: {r['BAU']})",
            f"- **Workload:** {verdict} the team average "
            f"({avg:.1f} active); rank {rank} of {len(table)} by active load.",
            f"- **Overdue milestones:** {r['Overdue']}",
        ]

    if mine.empty:
        lines.append("\nNo matching projects.")
    else:
        view = sp_view(mine)
        keep = [c for c in ("Project", "Category", "Status", "Live Date")
                if c in view.columns]
        lines += ["", sp_md_table(view[keep], 30)]

    return "\n".join(lines)


def sp_ans_project(ctx, matches):

    p = ctx["p"]
    out = []

    for idx in matches[:3]:

        r = p.iloc[idx]

        out.append(
            f"### {r['Mandate']}\n"
            f"- **Status:** {r['Status'] or 'n/a'}\n"
            f"- **Team member:** {r['Allocation'] or 'unassigned'}\n"
            f"- **Category:** {r['Category'] or 'n/a'}\n"
            f"- **Added:** {sp_fmt_date(r['_added']) or 'n/a'}\n"
            + (f"- **UAT date:** {sp_fmt_date(r['_uat']) or 'n/a'}\n"
               if p.attrs.get("has_uat") else "")
            + f"- **Go-live date:** {sp_fmt_date(r['_live']) or 'TBD / BAU'}\n"
            f"- **Latest update:** {r['Update'] or 'No update recorded'}"
        )

    return "\n\n".join(out)


def sp_ans_overdue(ctx, member_names=None):

    p, today = ctx["p"], ctx["today"]

    late = sp_overdue(p, today)

    if member_names and len(late):
        late = late[late["Team Member"].apply(
            lambda s: any(n in sp_split_members(s) for n in member_names)
        )]

    if late.empty:
        return "✅ No overdue projects" + (
            f" for {', '.join(member_names)}." if member_names else "."
        )

    return (
        f"### 🔴 {len(late)} overdue milestone(s) "
        f"(as of {sp_fmt_date(today)})\n\n{sp_md_table(late, 30)}"
    )


def sp_ans_upcoming(ctx, q, member_names=None):

    p, today = ctx["p"], ctx["today"]

    days = 30

    m = _re.search(r"(\d+)\s*(day|days|week|weeks)", q)

    if m:
        days = int(m.group(1)) * (7 if m.group(2).startswith("week") else 1)
    elif sp_has(q, "next week", "this week"):
        days = 7
    elif sp_has(q, "this month"):
        days = max(1, (today + pd.offsets.MonthEnd(0) - today).days)

    if member_names:
        p = p[p["_members"].apply(
            lambda ns: any(n in ns for n in member_names)
        )]
        p.attrs.update(ctx["p"].attrs)

    want_uat = sp_has(q, "uat")
    want_live = sp_has(q, "deploy", "deployment", "deployments",
                       "production", "go live", "golive", "go-live",
                       "go lives", "go-lives", "golives", "live")

    show_uat = want_uat or not want_live
    show_live = want_live or not want_uat

    out = [f"### Upcoming deadlines - next {days} days"]

    if show_uat:

        if not ctx["p"].attrs.get("has_uat"):
            out.append(
                "**UAT dates:** the project sheet has no *UAT Date* "
                "column yet - add one to projects.xlsx to enable this."
            )
        else:
            u = sp_upcoming_uat(p, today, days)
            out += [f"\n**UAT ({len(u)})**", sp_md_table(sp_view(u), 20)]

    if show_live:
        lv = sp_upcoming_live(p, today, days)
        out += [
            f"\n**Planned production deployments ({len(lv)})**",
            sp_md_table(sp_view(lv), 20)
        ]

    return "\n".join(out)


def sp_ans_month(ctx, y, m, what):

    p, today = ctx["p"], ctx["today"]
    label = f"{_pycal.month_name[m]} {y}"

    if what == "done":
        d = sp_completed_in_month(p, y, m)
        return (
            f"### ✅ Completed in {label}: {len(d)}\n\n"
            f"{sp_md_table(sp_view(d), 30)}"
        )

    if what == "new":
        d = sp_added_in_month(p, y, m)
        return (
            f"### 🆕 Added in {label}: {len(d)}\n\n"
            f"{sp_md_table(sp_view(d), 30)}"
        )

    return "```\n" + sp_month_summary_text(p, y, m, today) + "\n```"


def sp_ans_is(ctx, q):

    d = sp_load_is()

    if d.empty:
        return "IS Issues data could not be loaded (data/IS Issues.xlsx)."

    sev = [s for s in ("CRITICAL", "HIGH", "MEDIUM", "LOW")
           if sp_has(q, s.lower())]

    stat = [s for s in ("Fixed", "Under Revalidation",
                        "Fixation in Progress")
            if sp_has(q, s.lower(), s.lower().replace("under ", "under re-"))]

    sub = d

    if sev:
        sub = sub[sub["Severity"].isin(sev)]

    if stat:
        sub = sub[sub["Status of Issue"].isin(stat)]

    if sp_has(q, "open", "pending", "unresolved", "outstanding"):
        sub = sub[sub["Status of Issue"] != "Fixed"]

    out = [
        f"### 🔐 IS Issues - {len(sub)} of {len(d)} records",
        "**By severity**",
        sp_md_table(sp_counts_table(sub["Severity"], "Severity")),
        "",
        "**By status**",
        sp_md_table(sp_counts_table(sub["Status of Issue"], "Status")),
    ]

    if sev or stat or sp_has(q, "open", "pending", "list", "show"):
        out += ["", sp_md_table(
            sub[["Application Name", "Severity", "Status of Issue",
                 "Issues Description"]], 15
        )]

    return "\n".join(out)


def sp_ans_crpl(ctx, q):

    d = sp_load_crpl()

    if d.empty:
        return "CRPL data could not be loaded."

    out = [
        f"### CRPL - {len(d)} records",
        sp_md_table(sp_counts_table(d["Stage"], "Stage"))
        if "Stage" in d.columns else ""
    ]

    qq = " ".join(
        w for w in q.split()
        if w not in SP_FILLER and w not in SP_DOMAIN
    )

    if qq and "CRF Name" in d.columns:

        hits = process.extract(
            qq, d["CRF Name"].astype(str).tolist(),
            scorer=fuzz.token_set_ratio, score_cutoff=80, limit=5
        )

        if hits:
            idx = [h[2] for h in hits]
            cols = [c for c in ("CRF No", "CRF Name", "Stage",
                                "CRPL Remarks", "NBP Remarks")
                    if c in d.columns]
            out += ["", "**Matching CRFs**", sp_md_table(d.iloc[idx][cols])]

    return "\n".join(x for x in out if x != "")


def sp_ans_paysys(ctx, q):

    d = sp_load_paysys()

    if d.empty:
        return "PAYSYS data could not be loaded."

    out = [
        f"### PAYSYS - {len(d)} records",
        sp_md_table(sp_counts_table(d["UAT/Live"], "UAT / Live"))
        if "UAT/Live" in d.columns else ""
    ]

    qq = " ".join(
        w for w in q.split()
        if w not in SP_FILLER and w not in SP_DOMAIN
    )

    if qq and "Project / Issue" in d.columns:

        hits = process.extract(
            qq, d["Project / Issue"].astype(str).tolist(),
            scorer=fuzz.token_set_ratio, score_cutoff=80, limit=5
        )

        if hits:
            idx = [h[2] for h in hits]
            cols = [c for c in ("Project / Issue", "UAT/Live",
                                "PAYSYS Response",
                                "NBP Remarks / Action Required",
                                "Last Update Date") if c in d.columns]
            out += ["", "**Matching items**",
                    sp_md_table(d.iloc[idx][cols])]

    return "\n".join(x for x in out if x != "")


def sp_ans_daily(ctx):

    d = sp_load_daily()

    if d is None or d.empty:
        return "No Daily Issues are available."

    active = d[d["Status"] == "Active"]

    return (
        f"### Daily Issues - {len(active)} active, "
        f"{len(d) - len(active)} closed\n\n"
        f"{sp_md_table(active[['Issue', 'Team Member', 'End / Pending With']], 20)}"
    )


def sp_management_update(ctx):

    p, today = ctx["p"], ctx["today"]

    counts = p["_status"].value_counts()
    late = sp_overdue(p, today)
    table = sp_workload_table(p, today)

    done = sp_completed_in_month(p, today.year, today.month)
    new = sp_added_in_month(p, today.year, today.month)
    live30 = sp_upcoming_live(p, today, 30)

    lines = [
        f"## 📋 Management Update - {sp_fmt_date(today)}",
        "",
        "**Portfolio**",
        f"- {len(p)} projects in total; {len(sp_active(p))} active, "
        f"{int(counts.get('LIVE', 0))} LIVE, "
        f"{int(counts.get('UAT', 0))} in UAT, "
        f"{int(counts.get('BAU', 0))} BAU.",
        "",
        sp_md_table(sp_counts_table(p["Status"], "Status")),
        "",
        "**This month**",
        f"- Completed (LIVE): {len(done)}"
        + (": " + ", ".join(done["Mandate"].head(5)) if len(done) else ""),
        f"- New projects: {len(new)}"
        + (": " + ", ".join(new["Mandate"].head(5)) if len(new) else ""),
        f"- Go-lives planned in the next 30 days: {len(live30)}"
        + (": " + ", ".join(live30["Mandate"].head(5))
           if len(live30) else ""),
        "",
        "**Attention required**",
    ]

    if late.empty:
        lines.append("- No overdue milestones.")
    else:
        lines.append(f"- {len(late)} overdue milestone(s):")
        for _, r in late.head(5).iterrows():
            lines.append(
                f"  - {r['Project']} ({r['Team Member'] or 'unassigned'})"
                f" - {r['Overdue Milestone']}, {r['Days Overdue']} days late"
            )

    if not table.empty:
        top = table.head(3)
        lines += ["", "**Highest workload**"] + [
            f"- {r['Team Member']}: {r['Active']} active "
            f"({r['Total']} total)" for _, r in top.iterrows()
        ]

    is_df = sp_load_is()

    if not is_df.empty:
        open_hi = is_df[
            (is_df["Status of Issue"] != "Fixed")
            & is_df["Severity"].isin(["CRITICAL", "HIGH"])
        ]
        lines += [
            "", "**Information security**",
            f"- {len(is_df)} IS issues logged; "
            f"{int((is_df['Status of Issue'] != 'Fixed').sum())} not yet "
            f"fixed ({len(open_hi)} Critical/High)."
        ]

    crpl, pay = sp_load_crpl(), sp_load_paysys()

    if not crpl.empty or not pay.empty:
        lines += [
            "", "**Vendors**",
            f"- CRPL: {len(crpl)} records  |  PAYSYS: {len(pay)} records."
        ]

    return "\n".join(lines)


SP_GREETING = (
    "Hi! 👋 I'm your **SmartPay Assistant**. Ask me about projects, "
    "team workload, deadlines, CRPL, PAYSYS or IS issues - or anything else."
)

SP_HELP = """### 🤖 What you can ask me
- **Counts & status** - "How many projects are LIVE?", "Show UAT projects", "BAU projects"
- **Team** - "What is Ali working on?", "Who has the highest workload?"
- **Deadlines** - "Overdue projects", "Upcoming UAT", "Go-lives next 30 days"
- **Calendar** - "Projects completed in October", "New projects this month"
- **Vendors & security** - "CRPL summary", "PAYSYS status", "Open critical IS issues"
- **Reports** - "Management update", "Summary for last month"
- **Any project** - type its name for the full details

I answer from the live dashboard data, so numbers always match the pages."""


# -------------------------------------------------
# the router
# -------------------------------------------------

def sp_answer(question, ctx, history=None):

    q = sp_norm(question)
    p, today = ctx["p"], ctx["today"]

    if not q:
        return SP_HELP

    if sp_has(q, "help", "what can you do", "how to use", "commands"):
        return SP_HELP

    if len(q.split()) <= 3 and sp_has(
            q, "hello", "hi", "hey", "salam", "assalam o alaikum",
            "good morning", "good evening", "thanks", "thank you"):
        if not sp_llm_provider():
            return SP_GREETING

    # clear "general" requests go straight to the AI model
    if sp_llm_provider() and (
        sp_has(q, "explain", "meaning of", "define",
               "difference between", "how to", "how do i", "write",
               "draft", "translate", "tell me a", "joke",
               "who was", "capital of")
        or len(q.split()) > 18
    ):
        ans = sp_llm_answer(question, ctx, history)
        if ans:
            return ans

    # a project named in full always wins over keyword intents
    named = [
        i for i, name in enumerate(p["Mandate"])
        if len(name) >= 5 and sp_has(q, sp_norm(name))
    ]

    if named:
        return sp_ans_project(ctx, named)

    members = sp_detect_members(q, ctx["members"])
    statuses = sp_detect_statuses(q, ctx["statuses"])
    month = sp_parse_month(q, today)

    # anything that is not about the dashboard data -> AI model (if set up)
    if sp_llm_provider() and not members and not statuses and not month:

        data_words = {
            "project", "projects", "status", "team", "workload", "uat",
            "live", "bau", "crpl", "crf", "paysys", "issue", "issues",
            "overdue", "deadline", "deadlines", "summary", "update",
            "report", "calendar", "member", "members", "allocation",
            "dashboard", "smartpay", "go-live", "golive", "deployment",
            "scoping", "sit", "cmc", "upcoming", "delayed", "completed",
            "assigned", "total", "count"
        }

        qq0 = " ".join(
            w for w in q.split()
            if w not in SP_FILLER and w not in SP_DOMAIN
        )

        hit = qq0 and process.extract(
            qq0, p["Mandate"].tolist(), scorer=fuzz.token_set_ratio,
            score_cutoff=82, limit=1
        )

        if not (set(q.split()) & data_words) and not hit:
            ans = sp_llm_answer(question, ctx, history)
            if ans:
                return ans

    # ---- reports & summaries ------------------------------------
    if sp_has(q, "management update", "management summary",
              "executive summary", "weekly update", "status report",
              "management report", "brief", "overall summary"):
        return sp_management_update(ctx)

    # ---- deadlines ----------------------------------------------
    if sp_has(q, "overdue", "delayed", "late", "behind schedule",
              "missed deadline", "past due"):
        return sp_ans_overdue(ctx, members)

    if sp_has(q, "completed", "complete", "delivered", "went live",
              "finished", "done", "closed out", "gone live"):
        y, m = month or (today.year, today.month)
        return sp_ans_month(ctx, y, m, "done")

    if sp_has(q, "new", "newly", "added", "recently added") \
            and "issue" not in q:
        y, m = month or (today.year, today.month)
        return sp_ans_month(ctx, y, m, "new")

    if sp_has(q, "upcoming", "deadline", "deadlines", "due", "next week",
              "coming up", "schedule", "scheduled", "planned",
              "uat date", "uat dates", "deployment", "deployments", "deploy",
              "go live", "go-live", "golive", "go lives", "go-lives",
              "golives", "production date", "production dates") \
            or _re.search(r"next \d+ (day|days|week|weeks)", q):
        return sp_ans_upcoming(ctx, q, members)

    if month and sp_has(q, "summary", "summarise", "summarize", "report",
                        "update", "status", "month", "calendar"):
        return sp_ans_month(ctx, month[0], month[1], "summary")

    # ---- other data sources -------------------------------------
    if sp_has(q, "is issue", "is issues", "information security",
              "infosec", "security issue", "security issues",
              "severity", "critical", "vulnerability", "vulnerabilities") \
            and not sp_has(q, "is review"):
        return sp_ans_is(ctx, q)

    if sp_has(q, "crpl", "crf"):
        return sp_ans_crpl(ctx, q)

    if sp_has(q, "paysys"):
        return sp_ans_paysys(ctx, q)

    if sp_has(q, "daily issue", "daily issues"):
        return sp_ans_daily(ctx)

    # ---- team ----------------------------------------------------
    if members:
        return "\n\n---\n\n".join(
            sp_ans_member(ctx, m, statuses or None) for m in members[:3]
        )

    if sp_has(q, "workload", "busiest", "most projects", "highest workload",
              "who has", "who is working", "team members", "team",
              "allocation", "ranking", "capacity", "overloaded"):
        return sp_ans_workload(ctx)

    # ---- statuses & totals --------------------------------------
    if statuses:
        return sp_ans_status(ctx, statuses)

    if sp_has(q, "total", "how many", "count", "number of", "overview",
              "summary", "summarise", "summarize", "portfolio",
              "all projects", "dashboard"):
        return sp_ans_overview(ctx)

    # ---- project lookup -----------------------------------------
    qq = " ".join(
        w for w in q.split()
        if w not in SP_FILLER and w not in SP_DOMAIN
    )

    if len(qq) >= 3:

        hits = process.extract(
            qq, p["Mandate"].tolist(),
            scorer=fuzz.token_set_ratio, score_cutoff=82, limit=3
        )

        if hits:
            return sp_ans_project(ctx, [h[2] for h in hits])

        # ---- keyword search over every text column --------------
        tokens = [w for w in qq.split() if len(w) >= 3]

        if tokens:

            blob = (
                p["Mandate"] + " " + p["Allocation"] + " "
                + p["Category"] + " " + p["Status"] + " " + p["Update"]
            ).str.lower()

            score = sum(
                blob.str.contains(_re.escape(t), regex=True).astype(int)
                for t in tokens
            )

            found = p[score == len(tokens)]

            if found.empty:
                found = p[score > 0].assign(_s=score[score > 0]) \
                    .sort_values("_s", ascending=False).head(10)

            if not found.empty:
                return (
                    f"I found **{len(found)}** project(s) mentioning "
                    f"*{qq}*:\n\n{sp_md_table(sp_view(found), 15)}"
                )

    # ---- last resort: the AI model (if a free key is configured) ---
    ans = sp_llm_answer(question, ctx, history)

    if ans:
        return ans

    hint = "" if sp_llm_provider() else (
        "\n\n_Tip: ask your administrator to connect the free AI key "
        "so I can answer any kind of question._"
    )

    return (
        "I couldn't find anything matching that in the dashboard data. "
        "Try a project name, a team member, a status (LIVE, UAT, BAU), "
        "or ask for a *management update*." + hint
    )


# =====================================================================
# AI MODEL (optional free key)  -  lets the assistant answer ANYTHING
# =====================================================================
#  Add ONE of these to Streamlit secrets (both have free tiers):
#      GROQ_API_KEY   = "gsk_..."      (console.groq.com)
#      GEMINI_API_KEY = "AIza..."      (aistudio.google.com)
#  Optional:  GROQ_MODEL / GEMINI_MODEL   - if a model name is retired
#             AI_SEND_DATA = "true"       - also let the AI read project data
# =====================================================================

def sp_llm_provider():

    if sp_secret("GROQ_API_KEY"):
        return "groq"

    if sp_secret("GEMINI_API_KEY"):
        return "gemini"

    return ""


def sp_llm_system_prompt(ctx):

    text = (
        "You are 'SmartPay Assistant', a friendly and knowledgeable AI "
        "assistant inside the National Bank of Pakistan SmartPay Project "
        "Dashboard. You can help with ANY topic: general knowledge, "
        "explanations, writing and emails, translation, banking, "
        "payments, coding and more. Reply in the same language the user "
        "writes in (English, Urdu or Roman Urdu). Be concise and clear. "
        "Never invent facts about the bank's projects."
    )

    if sp_secret("AI_SEND_DATA").lower() in ("1", "true", "yes"):

        p = ctx["p"]
        rows = sp_view(p)
        rows["Update"] = p["Update"].str.slice(0, 120)

        text += (
            f"\n\nDASHBOARD DATA (today is {sp_fmt_date(ctx['today'])}; "
            f"{len(p)} projects; status counts "
            f"{p['_status'].value_counts().to_dict()}). Use it for any "
            "question about projects:\n" + rows.head(200).to_csv(index=False)
        )

    else:
        text += (
            " You do NOT have access to the dashboard's project data; if "
            "asked about specific projects, say the dashboard search can "
            "answer that."
        )

    return text


def sp_llm_answer(question, ctx, history=None):
    """Return the model's answer, an error text starting with ⚠️, or None."""

    provider = sp_llm_provider()

    if not provider:
        return None

    turns = []

    for m in (history or [])[-8:]:
        content = str(m["content"])[:900]
        turns.append((m["role"], content))

    # the current question is already the last history item
    if not turns or turns[-1][0] != "user":
        turns.append(("user", question))

    system = sp_llm_system_prompt(ctx)

    try:

        if provider == "groq":

            r = requests.post(
                "https://api.groq.com/openai/v1/chat/completions",
                headers={
                    "Authorization": f"Bearer {sp_secret('GROQ_API_KEY')}"
                },
                json={
                    "model": sp_secret(
                        "GROQ_MODEL", "llama-3.3-70b-versatile"
                    ),
                    "temperature": 0.4,
                    "max_tokens": 900,
                    "messages": [{"role": "system", "content": system}] + [
                        {"role": role, "content": content}
                        for role, content in turns
                    ]
                },
                timeout=40
            )

            if r.status_code == 200:
                return r.json()["choices"][0]["message"]["content"].strip()

        else:

            model = sp_secret("GEMINI_MODEL", "gemini-2.0-flash")

            r = requests.post(
                "https://generativelanguage.googleapis.com/v1beta/models/"
                f"{model}:generateContent",
                headers={"x-goog-api-key": sp_secret("GEMINI_API_KEY")},
                json={
                    "system_instruction": {"parts": [{"text": system}]},
                    "contents": [
                        {
                            "role": "user" if role == "user" else "model",
                            "parts": [{"text": content}]
                        } for role, content in turns
                    ],
                    "generationConfig": {
                        "temperature": 0.4,
                        "maxOutputTokens": 900
                    }
                },
                timeout=40
            )

            if r.status_code == 200:
                parts = r.json()["candidates"][0]["content"]["parts"]
                return "".join(x.get("text", "") for x in parts).strip()

        reasons = {
            400: "the request was rejected - the model name may be outdated "
                 "(set GROQ_MODEL / GEMINI_MODEL in secrets)",
            401: "the API key is not valid",
            403: "the API key is not allowed to use this model",
            404: "the model name was not found (set GROQ_MODEL / "
                 "GEMINI_MODEL in secrets)",
            429: "the free usage limit was reached - try again in a minute",
        }

        return (
            "⚠️ The AI service could not answer: "
            + reasons.get(r.status_code, f"error {r.status_code}")
        )

    except Exception:
        return (
            "⚠️ I couldn't reach the AI service right now "
            "(network problem). Please try again."
        )


# =====================================================================
# FLOATING CARTOON ASSISTANT  (bottom-right of every page)
# =====================================================================

SP_BOT_SVG = (
    "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'>"
    "<defs><linearGradient id='g' x1='0' y1='0' x2='1' y2='1'>"
    "<stop offset='0' stop-color='#34D399'/>"
    "<stop offset='1' stop-color='#006747'/></linearGradient></defs>"
    "<circle cx='50' cy='50' r='50' fill='url(#g)'/>"
    "<line x1='50' y1='15' x2='50' y2='26' stroke='#fff' stroke-width='3' "
    "stroke-linecap='round'/>"
    "<circle cx='50' cy='11' r='5' fill='#FFD700'/>"
    "<circle cx='19' cy='52' r='6' fill='#fff'/>"
    "<circle cx='81' cy='52' r='6' fill='#fff'/>"
    "<rect x='22' y='27' width='56' height='48' rx='20' fill='#fff'/>"
    "<ellipse cx='39' cy='48' rx='6' ry='7' fill='#013D2B'>"
    "<animate attributeName='ry' values='7;7;1;7;7' "
    "keyTimes='0;0.9;0.93;0.96;1' dur='4s' repeatCount='indefinite'/>"
    "</ellipse>"
    "<ellipse cx='61' cy='48' rx='6' ry='7' fill='#013D2B'>"
    "<animate attributeName='ry' values='7;7;1;7;7' "
    "keyTimes='0;0.9;0.93;0.96;1' dur='4s' repeatCount='indefinite'/>"
    "</ellipse>"
    "<circle cx='41' cy='45' r='2' fill='#fff'/>"
    "<circle cx='63' cy='45' r='2' fill='#fff'/>"
    "<circle cx='31' cy='60' r='4' fill='#FDA4AF' opacity='.85'/>"
    "<circle cx='69' cy='60' r='4' fill='#FDA4AF' opacity='.85'/>"
    "<path d='M41 62 Q50 71 59 62' stroke='#013D2B' stroke-width='3.2' "
    "fill='none' stroke-linecap='round'/>"
    "</svg>"
)


def sp_inject_global_css():

    bot = "data:image/svg+xml;utf8," + _urlq.quote(SP_BOT_SVG)

    st.html(f"""
<style>
/* ---------- hide Streamlit toolbar (Fork / GitHub / menu / Manage app) ---------- */
[data-testid*="oolbar"],[class*="stToolbar"],header[data-testid="stHeader"] a[href*="github.com"],[data-testid="stAppDeployButton"],[data-testid="stMainMenu"],
[data-testid="stDecoration"],[data-testid="manage-app-button"],.stAppDeployButton,
#MainMenu,div[class*="viewerBadge"],a[href*="streamlit.io/cloud"]{{display:none !important;visibility:hidden !important;}}
[data-testid="stToolbarActions"],[data-testid="stAppToolbar"],header[data-testid="stHeader"]{{display:none !important;height:0 !important;min-height:0 !important;}}
/* ---------- floating assistant ---------- */
.st-key-sp_bot{{position:fixed !important;right:22px;bottom:22px;
  width:66px;height:66px;z-index:99990;}}
.st-key-sp_bot::before{{content:"Hi! Ask me anything 👋";position:absolute;
  right:78px;bottom:16px;background:#fff;color:#006747;font:700 12px "Segoe UI",Arial,sans-serif;
  padding:8px 12px;border-radius:14px 14px 4px 14px;white-space:nowrap;
  box-shadow:0 6px 18px rgba(0,0,0,.18);animation:spFade 9s forwards;
  pointer-events:none;}}
@keyframes spFade{{0%,80%{{opacity:1}}100%{{opacity:0;visibility:hidden}}}}
@keyframes spBob{{0%,100%{{transform:translateY(0)}}50%{{transform:translateY(-4px)}}}}
.st-key-sp_bot [data-testid="stPopover"]{{width:66px;}}
.st-key-sp_bot [data-testid="stPopover"] button{{width:66px !important;height:66px !important;
  min-height:66px !important;padding:0 !important;border-radius:50% !important;
  border:3px solid #fff !important;background:url("{bot}") center/cover no-repeat !important;
  box-shadow:0 8px 22px rgba(0,60,40,.45) !important;animation:spBob 3s ease-in-out infinite;}}
.st-key-sp_bot [data-testid="stPopover"] button *{{opacity:0 !important;}}
.st-key-sp_bot [data-testid="stPopover"] button:hover{{transform:scale(1.07);}}

/* hide (x) button - only visible while the mouse is over the assistant */
.st-key-sp_bot_x{{position:absolute !important;top:-10px;right:-10px;z-index:5;
  opacity:0;transition:opacity .15s;width:24px;}}
.st-key-sp_bot:hover .st-key-sp_bot_x,.st-key-sp_bot_x:hover{{opacity:1;}}
@media (hover:none){{.st-key-sp_bot_x{{opacity:.85;}}}}
.st-key-sp_bot_x button{{width:24px !important;height:24px !important;min-height:24px !important;
  padding:0 !important;border-radius:50% !important;background:#fff !important;
  border:1px solid #D1D5DB !important;box-shadow:0 2px 6px rgba(0,0,0,.25) !important;}}
.st-key-sp_bot_x button p{{font-size:12px !important;line-height:1 !important;color:#374151 !important;margin:0 !important;}}

/* small tab that brings the assistant back */
.st-key-sp_bot_show{{position:fixed !important;right:0;bottom:90px;z-index:99990;width:34px;}}
.st-key-sp_bot_show button{{width:34px !important;min-height:38px !important;height:38px !important;
  padding:0 !important;border-radius:12px 0 0 12px !important;background:#006747 !important;
  border:none !important;opacity:.75;box-shadow:0 3px 10px rgba(0,0,0,.3) !important;}}
.st-key-sp_bot_show button:hover{{opacity:1;}}

/* chat window */
[data-testid="stPopoverBody"]:has(.sp-botmark){{width:420px;max-width:92vw;border-radius:18px;}}
.sp-bothead{{background:linear-gradient(135deg,#006747,#10B981);color:#fff;border-radius:14px;
  padding:10px 14px;font:700 15px "Segoe UI",Arial,sans-serif;display:flex;align-items:center;gap:8px;}}
.sp-bothead small{{display:block;font-weight:500;font-size:11px;opacity:.9;}}
.sp-bothead .dot{{width:9px;height:9px;border-radius:50%;background:#A7F3D0;box-shadow:0 0 0 3px rgba(255,255,255,.25);}}

/* ---------- compact sidebar menu (fits every screen) ---------- */
section[data-testid="stSidebar"] > div:first-child:first-child{{overflow-y:auto !important;overflow-x:hidden !important;
  scrollbar-width:thin;scrollbar-color:rgba(255,255,255,.35) transparent;}}
section[data-testid="stSidebar"] > div:first-child:first-child::-webkit-scrollbar{{width:5px;}}
section[data-testid="stSidebar"] > div:first-child:first-child::-webkit-scrollbar-thumb{{background:rgba(255,255,255,.35);border-radius:4px;}}

section[data-testid="stSidebar"] div[role="radiogroup"] label{{
  padding:4px 12px !important;margin-bottom:2px !important;min-height:26px !important;}}
section[data-testid="stSidebar"] div[role="radiogroup"] label p{{
  font-size:13px !important;line-height:1.15 !important;margin:0 !important;}}
section[data-testid="stSidebar"] div[role="radiogroup"]{{padding:3px !important;}}
</style>
""")


@st.fragment
def sp_chat_fragment(projects_df):
    """The chat window. Reruns on its own, so the popover stays open."""

    ctx = sp_build_ctx(projects_df)
    history = st.session_state.setdefault("sp_chat", [])

    status = (
        "AI connected · ask me anything" if sp_llm_provider()
        else "Data mode · AI key not set (general questions off)"
    )

    st.markdown(
        "<div class='sp-botmark'></div>"
        "<div class='sp-bothead'><span class='dot'></span><div>"
        f"SmartPay Assistant<small>{status}</small>"
        "</div></div>",
        unsafe_allow_html=True
    )

    box = st.container(height=330, border=False)

    chips = {
        "📋 Management update": "Management update",
        "🔴 Overdue": "Overdue projects",
        "👥 Workload": "Who has the highest workload?",
        "❓ What can I ask?": "help",
    }

    if not history:
        cols = st.columns(2)
        for i, (label, prompt) in enumerate(chips.items()):
            with cols[i % 2]:
                if st.button(label, key=f"sp_chip_{i}",
                             use_container_width=True):
                    st.session_state["sp_pending_q"] = prompt

    with st.form("sp_chat_form", clear_on_submit=True):

        c1, c2 = st.columns([5, 1])

        with c1:
            typed = st.text_input(
                "Message",
                placeholder="Type your question…",
                label_visibility="collapsed"
            )

        with c2:
            sent = st.form_submit_button("➤")

    question = (typed.strip() if sent and typed else "") \
        or st.session_state.pop("sp_pending_q", "")

    if question:

        history.append({"role": "user", "content": question})

        with box:
            with st.spinner("Thinking…"):
                try:
                    answer = sp_answer(question, ctx, history)
                except Exception as e:
                    answer = (
                        "Sorry, something went wrong. Please rephrase "
                        f"and try again. ({type(e).__name__})"
                    )

        history.append({"role": "assistant", "content": answer})
        del history[:-40]

    with box:

        if not history:
            with st.chat_message("assistant", avatar="🤖"):
                st.markdown(SP_GREETING)

        for msg in history:
            with st.chat_message(
                msg["role"],
                avatar="🤖" if msg["role"] == "assistant" else "🧑"
            ):
                st.markdown(msg["content"])

    if history and st.button("🧹 New chat", key="sp_clear_chat"):
        st.session_state["sp_chat"] = []
        st.rerun(scope="fragment")


def sp_render_floating_bot(projects_df):

    sp_inject_global_css()

    if st.session_state.get("sp_bot_hidden"):

        with st.container(key="sp_bot_show"):
            if st.button("🤖", key="sp_bot_show_btn",
                         help="Show assistant"):
                st.session_state["sp_bot_hidden"] = False
                st.rerun()

        return

    with st.container(key="sp_bot"):

        with st.container(key="sp_bot_x"):
            if st.button("✕", key="sp_bot_hide_btn",
                         help="Hide assistant"):
                st.session_state["sp_bot_hidden"] = True
                st.rerun()

        with st.popover("🤖"):
            sp_chat_fragment(projects_df)


def sp_render_overlay(user, projects_df):
    """User bar + floating assistant inside ONE zero-height container, so
    they add no blank space to the page layout."""

    with st.container(key="sp_overlay"):

        st.html(
            "<style>.st-key-sp_overlay{gap:0 !important;height:0 !important;"
            "min-height:0 !important;margin:0 !important;padding:0 !important;"
            "overflow:visible !important;}"
            ".st-key-sp_overlay [data-testid='stVerticalBlock']"
            "{gap:0 !important;}</style>"
        )

        sp_render_user_bar(user)
        sp_render_floating_bot(projects_df)


# =====================================================================
# USER MANAGEMENT PAGE (administrators only)
# =====================================================================

def sp_active_admin_count(users, excluding=None):

    return sum(
        1 for name, rec in users.items()
        if name != excluding
        and rec.get("role") == "admin"
        and rec.get("active")
    )


def sp_render_user_admin(user):

    # server-side check - the menu entry alone is not trusted
    if user["role"] != "admin":
        st.error("⛔ Administrator access required.")
        st.stop()

    render_header(
        'SMARTPAY PROJECT MANAGEMENT',
        '👥 User Management',
        'Create accounts, reset passwords and deactivate users.',
        'ADMINISTRATION'
    )

    users = sp_users_cached() or {}

    # one-time display of a generated password
    flash = st.session_state.pop("sp_flash_pw", None)

    if flash:
        st.success(flash["message"])

        if flash.get("password"):
            st.code(flash["password"], language=None)
            st.caption(
                "Copy this password now and share it privately. "
                "It is not stored and cannot be shown again. "
                "The user must change it at first sign-in."
            )

    if not get_github_token():
        st.warning(
            "No GITHUB_TOKEN found: users are saved to a local file, "
            "which is erased when Streamlit Cloud restarts the app. "
            "Add GITHUB_TOKEN to secrets for permanent storage."
        )

    tab_list, tab_add, tab_edit = st.tabs([
        "📋 All Users", "➕ Add User", "✏️ Edit / Deactivate"
    ])

    # -------------------------------------------------
    # LIST
    # -------------------------------------------------

    with tab_list:

        rows = [{
            "Username": name,
            "Full Name": rec.get("full_name", ""),
            "Role": "Admin" if rec.get("role") == "admin" else "User",
            "Status": "Active" if rec.get("active") else "Deactivated",
            "Must Change Password": "Yes" if rec.get("must_change") else "No",
            "Created": rec.get("created", ""),
            "Updated": rec.get("updated", ""),
        } for name, rec in sorted(users.items())]

        st.dataframe(
            pd.DataFrame(rows), width="stretch", hide_index=True
        )

        st.caption(
            f"{sum(1 for r in users.values() if r.get('active'))} active "
            f"of {len(users)} accounts. Password hashes are never shown."
        )

    # -------------------------------------------------
    # ADD
    # -------------------------------------------------

    with tab_add:

        with st.form("sp_add_user_form", clear_on_submit=True):

            c1, c2 = st.columns(2)

            with c1:
                new_name = st.text_input(
                    "Username (3-32: letters, numbers . _ -)"
                )
                new_full = st.text_input("Full name")

            with c2:
                new_role = st.selectbox(
                    "Role", ["user", "admin"],
                    format_func=lambda r: (
                        "User - dashboard access" if r == "user"
                        else "Admin - can manage users"
                    )
                )
                new_pw = st.text_input(
                    "Temporary password (leave blank to auto-generate)",
                    type="password"
                )

            create = st.form_submit_button(
                "Create user", use_container_width=True
            )

        if create:

            uname = new_name.strip().lower()
            password = new_pw or sp_generate_password()
            problem = sp_password_problem(password, uname)

            if not SP_USERNAME_RE.match(uname):
                st.error(
                    "Username must be 3-32 characters: "
                    "a-z, 0-9, dot, underscore or hyphen."
                )
            elif problem:
                st.error(problem)
            else:

                def add(all_users):
                    if uname in all_users:
                        raise ValueError(
                            f"The username '{uname}' already exists."
                        )
                    all_users[uname] = sp_make_user(
                        new_full, password, new_role, True
                    )

                try:
                    sp_mutate_users(add)
                    st.session_state["sp_flash_pw"] = {
                        "message": f"✅ User '{uname}' created.",
                        "password": password
                    }
                    st.rerun()
                except (ValueError, SPStoreError) as e:
                    st.error(str(e))

    # -------------------------------------------------
    # EDIT / DEACTIVATE
    # -------------------------------------------------

    with tab_edit:

        if not users:
            st.info("No users yet.")
        else:

            target = st.selectbox(
                "Select user",
                sorted(users),
                format_func=lambda n: (
                    f"{n}  ({'active' if users[n].get('active') else 'deactivated'})"
                ),
                key="sp_edit_target"
            )

            rec = users[target]
            is_self = target == user["username"]

            with st.form(f"sp_edit_form_{target}"):

                c1, c2 = st.columns(2)

                with c1:
                    e_full = st.text_input(
                        "Full name", value=rec.get("full_name", "")
                    )
                    e_role = st.selectbox(
                        "Role", ["user", "admin"],
                        index=1 if rec.get("role") == "admin" else 0,
                        disabled=is_self
                    )

                with c2:
                    e_active = st.checkbox(
                        "Account active",
                        value=bool(rec.get("active")),
                        disabled=is_self,
                        help="Untick to deactivate. Deactivated users "
                             "are blocked at their next action."
                    )
                    e_pw = st.text_input(
                        "Reset password (blank = keep; type 'auto' to generate)",
                        type="password"
                    )

                save = st.form_submit_button(
                    "Save changes", use_container_width=True
                )

            if is_self:
                st.caption(
                    "You cannot change your own role or deactivate "
                    "yourself. Use the account menu (top-right) to "
                    "change your password."
                )

            if save:

                new_pw = ""
                error = ""

                if e_pw.strip().lower() == "auto":
                    new_pw = sp_generate_password()
                elif e_pw:
                    new_pw = e_pw
                    error = sp_password_problem(new_pw, target)

                if error:
                    st.error(error)
                else:

                    def edit(all_users):

                        r = all_users.get(target)

                        if not r:
                            raise ValueError("User not found.")

                        role = "admin" if is_self else e_role
                        active = True if is_self else bool(e_active)

                        # never leave the system without an admin
                        if (r.get("role") == "admin" and r.get("active")) \
                                and not (role == "admin" and active) \
                                and sp_active_admin_count(
                                    all_users, excluding=target) == 0:
                            raise ValueError(
                                "At least one active admin must remain."
                            )

                        r["full_name"] = e_full.strip()[:60]
                        r["role"] = role
                        r["active"] = active
                        r["updated"] = sp_now_iso()

                        if new_pw:
                            r.update(sp_hash_password(new_pw))
                            r["must_change"] = True

                    try:
                        sp_mutate_users(edit)

                        if e_pw.strip().lower() == "auto":
                            st.session_state["sp_flash_pw"] = {
                                "message": f"✅ New password set for '{target}'.",
                                "password": new_pw
                            }
                        else:
                            st.session_state["sp_flash_pw"] = {
                                "message": f"✅ '{target}' updated.",
                                "password": None
                            } if not new_pw else {
                                "message": f"✅ Password reset for '{target}'.",
                                "password": None
                            }

                        st.rerun()

                    except (ValueError, SPStoreError) as e:
                        st.error(str(e))


# =====================================================
# LOGIN GATE - nothing below runs unless the user is signed in
# =====================================================
SP_USER = sp_require_login()


# =====================================================
# Load Data
# =====================================================
df = load_data()

# Clean Status
df["Status"] = (
    df["Status"]
    .astype(str)
    .str.strip()
    .replace({
        "Under development": "Under Development",
        "InProcess": "In Process",
        "LIVE ": "LIVE"
    })
)

# Pristine copy of the project data for Calendar / AI Assistant
SP_PROJECTS_DF = df.copy()

# =====================================================
# SIDEBAR - SMARTPAY PREMIUM GREEN THEME
# =====================================================

_sidebar_css = """
<style>

/* =====================================================
   SIDEBAR BACKGROUND - FIXED WIDTH
===================================================== */

section[data-testid="stSidebar"] {

    width:250px !important;
    min-width:250px !important;
    max-width:250px !important;
    flex:0 0 250px !important;

    background:
        linear-gradient(
            180deg,
            rgba(1,46,33,.78) 0%,
            rgba(0,75,52,.55) 40%,
            rgba(0,103,71,.42) 75%,
            rgba(0,60,42,.62) 100%
        ),
        url("data:image/jpeg;base64,SIDEBAR_BG_PLACEHOLDER") !important;

    background-size: cover !important;
    background-position: 40% center !important;
    background-repeat: no-repeat !important;
    background-blend-mode: normal !important;

    overflow:hidden !important;

    border-right:
        1px solid
        rgba(255,255,255,.08) !important;
}


/* =====================================================
   SIDEBAR MAIN CONTENT - FIXED WIDTH
===================================================== */

section[data-testid="stSidebar"]
> div:first-child {

    width:250px !important;
    min-width:250px !important;
    max-width:250px !important;

    height:100vh !important;

    overflow:hidden !important;

    padding-top:0 !important;
}

section[data-testid="stSidebar"]
[data-testid="stVerticalBlock"] {

    width:100% !important;
    max-width:100% !important;

    padding-top:0 !important;
}


/* =====================================================
   LOGO - TOP POSITION (WHITE ROUNDED CARD)
===================================================== */

section[data-testid="stSidebar"]
[data-testid="stImage"] {

    background:white !important;
    border-radius:12px !important;
    padding:10px 12px !important;
    margin:12px auto 6px auto !important;
    width:94% !important;
    box-shadow:0 4px 12px rgba(0,0,0,.18) !important;
    box-sizing:border-box !important;
}

section[data-testid="stSidebar"] img {

    max-height:80px !important;

    width:auto !important;

    object-fit:contain !important;

    display:block !important;

    margin:0 auto !important;

    filter:none !important;
}


/* =====================================================
   SIDEBAR HEADINGS
===================================================== */

section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3,
section[data-testid="stSidebar"] p {

    color:white !important;
}


/* =====================================================
   SMARTPAY BRAND TITLE
===================================================== */

.sidebar-brand {

    text-align:center !important;

    margin-top:-4px !important;

    margin-bottom:4px !important;
}

.sidebar-title {

    color:white !important;

    font-family:
        "Segoe UI",
        Arial,
        sans-serif !important;

    font-size:18px !important;

    font-weight:800 !important;

    letter-spacing:.4px !important;

    line-height:1.1 !important;
}

.sidebar-subtitle {

    color:#D1FAE5 !important;

    font-family:
        "Segoe UI",
        Arial,
        sans-serif !important;

    font-size:9px !important;

    font-weight:500 !important;

    letter-spacing:.8px !important;

    margin-top:2px !important;
}

.sidebar-brand-line {

    width:38px !important;

    height:2px !important;

    background:#FFD700 !important;

    border-radius:10px !important;

    margin:4px auto 2px auto !important;
}


/* =====================================================
   NAVIGATION GROUP
===================================================== */

section[data-testid="stSidebar"]
div[role="radiogroup"] {

    width:100% !important;

    max-width:100% !important;

    margin-top:3px !important;

    margin-bottom:0 !important;

    padding:4px !important;

    background:
        rgba(0,0,0,.10) !important;

    border:
        1px solid
        rgba(255,255,255,.08) !important;

    border-radius:13px !important;

    box-sizing:border-box !important;
}


/* =====================================================
   NAVIGATION BUTTONS
===================================================== */

section[data-testid="stSidebar"]
div[role="radiogroup"] label {

    width:100% !important;

    max-width:100% !important;

    background:transparent !important;

    border:
        1px solid
        transparent !important;

    border-radius:999px !important;

    padding:6px 14px !important;

    margin-bottom:3px !important;

    min-height:28px !important;

    color:#F4FFFA !important;

    font-family:
        "Segoe UI",
        Arial,
        sans-serif !important;

    font-size:12.5px !important;

    font-weight:600 !important;

    line-height:1.1 !important;

    transition:
        background .2s ease,
        transform .2s ease,
        border .2s ease !important;

    white-space:nowrap !important;

    overflow:hidden !important;

    text-overflow:ellipsis !important;

    box-sizing:border-box !important;
}


/* =====================================================
   LAST BUTTON
===================================================== */

section[data-testid="stSidebar"]
div[role="radiogroup"]
label:last-child {

    margin-bottom:0 !important;
}


/* =====================================================
   HOVER
===================================================== */

section[data-testid="stSidebar"]
div[role="radiogroup"]
label:hover {

    background:
        linear-gradient(
            90deg,
            rgba(32,164,100,.30),
            rgba(32,164,100,.12)
        ) !important;

    border:
        1px solid
        rgba(255,255,255,.10) !important;

    transform:translateX(2px) !important;
}


/* =====================================================
   SELECTED PAGE
===================================================== */

section[data-testid="stSidebar"]
div[role="radiogroup"]
label:has(input:checked) {

    background:
        linear-gradient(
            90deg,
            #0FA968,
            #008A5A
        ) !important;

    color:white !important;

    border:
        1.5px solid
        #FFD700 !important;

    box-shadow:
        0 4px 12px
        rgba(0,0,0,.18) !important;

    font-weight:700 !important;
}




/* =====================================================
   HIDE RADIO CIRCLE
===================================================== */

section[data-testid="stSidebar"]
div[role="radiogroup"] input {

    display:none !important;
}


/* =====================================================
   SIDEBAR DIVIDERS
===================================================== */

section[data-testid="stSidebar"] hr {

    border:none !important;

    border-top:
        1px solid
        rgba(255,255,255,.12) !important;

    margin-top:4px !important;

    margin-bottom:4px !important;
}


/* =====================================================
   CREATED BY
===================================================== */

.sidebar-created-by {

    text-align:center !important;

    color:#D1FAE5 !important;

    font-family:
        "Segoe UI",
        Arial,
        sans-serif !important;

    font-size:11px !important;

    font-weight:600 !important;

    letter-spacing:.2px !important;

    margin-top:6px !important;

    margin-bottom:3px !important;

    white-space:nowrap !important;
}


/* =====================================================
   MOBILE - FIXED 215px
===================================================== */

@media (max-width:768px) {

    section[data-testid="stSidebar"] {

        width:215px !important;
        min-width:215px !important;
        max-width:215px !important;
        flex:0 0 215px !important;

        overflow:hidden !important;
    }

    section[data-testid="stSidebar"]
    > div:first-child {

        width:215px !important;
        min-width:215px !important;
        max-width:215px !important;

        height:100vh !important;

        overflow-y:hidden !important;
        overflow-x:hidden !important;

        padding-top:0 !important;
    }

    section[data-testid="stSidebar"] img {

        max-height:90px !important;

        margin-top:-15px !important;

        margin-bottom:-5px !important;
    }

    section[data-testid="stSidebar"]
    div[role="radiogroup"] label {

        padding:5px 8px !important;

        margin-bottom:2px !important;

        min-height:28px !important;

        font-size:12px !important;
    }

    .sidebar-title {
        font-size:20px !important;
    }

    .sidebar-subtitle {
        font-size:11px !important;
    }

    .sidebar-created-by {

        font-size:10px !important;

        margin-top:6px !important;
    }
}


/* =====================================================
   VERY SMALL MOBILE - FIXED 200px
===================================================== */

@media (max-width:480px) {

    section[data-testid="stSidebar"] {

        width:200px !important;
        min-width:200px !important;
        max-width:200px !important;
        flex:0 0 200px !important;
    }

    section[data-testid="stSidebar"]
    > div:first-child {

        width:200px !important;
        min-width:200px !important;
        max-width:200px !important;
    }

    section[data-testid="stSidebar"] img {

        max-height:75px !important;

        margin-top:-12px !important;

        margin-bottom:-4px !important;
    }

    section[data-testid="stSidebar"]
    div[role="radiogroup"] label {

        padding:4px 7px !important;

        margin-bottom:2px !important;

        min-height:26px !important;

        font-size:11px !important;
    }

    .sidebar-title {
        font-size:18px !important;
    }

    .sidebar-subtitle {
        font-size:10px !important;
    }

    .sidebar-created-by {
        font-size:9px !important;
    }
}

</style>
""".replace("SIDEBAR_BG_PLACEHOLDER", SIDEBAR_BG_B64)

st.markdown(_sidebar_css, unsafe_allow_html=True)



# =====================================================
# SIDEBAR LOGO - TOP
# =====================================================

st.sidebar.image(
    "smartpay_logo/smartpay_logo.png",
    use_container_width=True
)

# =====================================================
# SMARTPAY TITLE - BELOW LOGO
# =====================================================

st.sidebar.markdown(
    """
    <div class="sidebar-brand">
        <div class="sidebar-title">🏦 SmartPay</div>
        <div class="sidebar-subtitle">PROJECT DASHBOARD</div>
        <div class="sidebar-brand-line"></div>
    </div>
    """,
    unsafe_allow_html=True
)

# =====================================================
# FULL SCREEN BUTTON - CENTER
# =====================================================

with st.sidebar:
    components.html(
        """
        <div style="
            display:flex;
            justify-content:center;
            align-items:center;
            margin:0;
            padding:0;
        ">
            <button id="smartpay-fs-btn" title="Full Screen" style="
                display:flex;
                align-items:center;
                justify-content:center;
                gap:7px;
                width:auto;
                height:28px;
                padding:2px 10px;
                background:transparent;
                color:white;
                border:none;
                outline:none;
                box-shadow:none;
                font-family:Arial,sans-serif;
                font-size:12px;
                font-weight:600;
                cursor:pointer;
            ">
                <span>⛶</span>
                <span id="smartpay-fs-text">Full Screen</span>
            </button>
        </div>

        <script>
        (() => {
            const doc = window.parent.document;
            const btn = document.getElementById("smartpay-fs-btn");
            const label = document.getElementById("smartpay-fs-text");

            function updateLabel() {
                label.textContent = doc.fullscreenElement
                    ? "Exit Full Screen"
                    : "Full Screen";
            }

            btn.addEventListener("click", async () => {
                try {
                    if (!doc.fullscreenElement) {
                        await doc.documentElement.requestFullscreen();
                    } else {
                        await doc.exitFullscreen();
                    }
                } catch (e) {
                    alert("Press F11 to enter or exit full screen.");
                }
            });

            doc.addEventListener("fullscreenchange", updateLabel);
            updateLabel();
        })();
        </script>
        """,
        height=30,
    )

# =====================================================
# NAVIGATION
# =====================================================

if "navigate_to" in st.session_state:
    st.session_state["page_navigation"] = (
        st.session_state["navigate_to"]
    )
    del st.session_state["navigate_to"]

SP_MENU = [
    "Dashboard",
    "Projects",
    "IS Issues",
    "SmartPay Data",
    "Daily Issues",
    "Project Timeline",
    "Analytics",
    "BAU Monitoring",
    "CRPL",
    "PAYSYS",
    "Export",
    "Calendar"
]

# User Management is added ONLY for administrators
if SP_USER["role"] == "admin":
    SP_MENU.append("User Management")

page = st.sidebar.radio(
    "Menu",
    SP_MENU,
    label_visibility="collapsed",
    key="page_navigation"
)


# =====================================================
# SIDEBAR FOOTER
# =====================================================

st.sidebar.markdown("---")

st.sidebar.markdown(
    """
    <div class="sidebar-created-by"
         style="
            text-align:center;
            color:#D4AF37;
            font-weight:600;
            font-size:12px;
            padding:10px 2px;
        ">
        ✦ Created by Muhammad Saad Asif ✦
    </div>
    """,
    unsafe_allow_html=True
)
# ==========================================
# PAGE CHANGE DETECTION
# ==========================================

if "previous_page" not in st.session_state:
    st.session_state.previous_page = page
    st.session_state.page_changed = False

elif st.session_state.previous_page != page:

    # Search / filter reset
    for key in [
        "project_search",
        "project",
        "search",
        "search_project",
        "selected_project",
        "selected_member"
    ]:
        st.session_state.pop(key, None)

    # Mark page changed
    st.session_state.previous_page = page
    st.session_state.page_changed = True

else:
    st.session_state.page_changed = False
# =====================================================
# FORCE MAIN PAGE TO TOP AFTER NAVIGATION
# =====================================================

def scroll_main_to_top(nonce: str, duration_ms: int = 1200):
    components.html(
        f"""
        <script>
        (() => {{
            // nonce: {nonce}  <-- forces a fresh iframe on every page change
            const doc = window.parent.document;
            const START = Date.now();
            let userTookOver = false;

            function targets() {{
                const sels = [
                    'section.stMain',
                    '[data-testid="stMain"]',
                    'section.main',
                    '[data-testid="stAppViewContainer"] > section'
                ];
                const found = new Set();
                sels.forEach(s => doc.querySelectorAll(s).forEach(el => found.add(el)));
                return [...found];
            }}

            function toTop() {{
                targets().forEach(el => {{ el.scrollTop = 0; }});
                doc.documentElement.scrollTop = 0;
                doc.body.scrollTop = 0;
            }}

            // Bail out the moment the user scrolls, so we never fight them
            ['wheel', 'touchstart', 'keydown'].forEach(ev =>
                doc.addEventListener(ev, () => {{ userTookOver = true; }},
                                     {{ once: true, passive: true }})
            );

            function clamp() {{
                if (userTookOver) return;
                toTop();
                if (Date.now() - START < {duration_ms}) {{
                    window.requestAnimationFrame(clamp);
                }}
            }}

            toTop();
            clamp();
        }})();
        </script>
        """,
        height=0,
    )


if st.session_state.get("page_changed", False):
    st.session_state["scroll_nonce"] = st.session_state.get("scroll_nonce", 0) + 1
    scroll_main_to_top(f"{page}-{st.session_state['scroll_nonce']}")

def render_header(eyebrow, title, subtitle, badge, gap="0.9rem"):
    _now = datetime.now(
        ZoneInfo("Asia/Karachi")
    ).strftime("%b %d, %Y  •  %I:%M %p")

    st.markdown(f"""
<style>.block-container [data-testid="stVerticalBlock"]{{gap:{gap} !important;}}@media (min-width:769px){{html body .block-container{{padding-top:max(0px, calc(78px - 5 * {gap})) !important;}}}}.block-container [data-testid="stMarkdownContainer"] h2{{padding-top:0 !important;padding-bottom:0 !important;margin-top:12px !important;margin-bottom:8px !important;}}.block-container [data-testid="stMarkdownContainer"] h3{{padding-top:0 !important;padding-bottom:0 !important;}}</style>
<div style="position:relative;overflow:hidden;display:flex;align-items:center;background:linear-gradient(90deg, rgba(1,30,22,.72) 0%, rgba(1,30,22,.55) 35%, rgba(1,30,22,.12) 65%, rgba(1,30,22,0) 100%), url('data:image/jpeg;base64,{HEADER_BG_B64}');background-size:cover;background-position:center 55%;background-repeat:no-repeat;border-radius:16px;padding:16px 22px;border:1px solid rgba(255,255,255,.15);box-shadow:0 7px 18px rgba(0,0,0,.12);box-sizing:border-box;margin-bottom:10px;">
<div style="position:relative;width:100%;display:flex;justify-content:space-between;align-items:flex-start;flex-wrap:wrap;gap:14px;">
<div>
<div style="color:#FFFFFF;font-size:12px;font-weight:800;letter-spacing:1.8px;margin-bottom:5px;text-shadow:0 1px 4px rgba(0,0,0,.85);">{eyebrow}</div>
<div style="color:white;font-size:29px;font-weight:800;line-height:1.15;margin:0;text-shadow:0 2px 8px rgba(0,0,0,.35);">{title}</div>
<div style="margin-top:5px;color:#FFFFFF;font-size:14px;font-weight:600;text-shadow:0 1px 4px rgba(0,0,0,.85);">{subtitle}</div>
<div style="margin-top:10px;display:inline-block;background:rgba(0,0,0,.45);border:1px solid rgba(255,215,0,.7);color:#FFE066;padding:4px 12px;border-radius:20px;font-size:10px;font-weight:800;letter-spacing:.4px;text-shadow:0 1px 3px rgba(0,0,0,.6);">● {badge}</div>
</div>
<div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;">
<div style="background:rgba(0,0,0,.35);backdrop-filter:blur(6px);border:1px solid rgba(255,255,255,.35);border-radius:12px;padding:8px 14px;display:flex;align-items:center;gap:8px;">
<span style="font-size:14px;">📅</span>
<div style="color:#FFFFFF;font-size:12px;font-weight:700;white-space:nowrap;">{_now}</div>
</div>
<div style="background:rgba(0,0,0,.35);backdrop-filter:blur(6px);border:1px solid rgba(255,255,255,.35);border-radius:50%;width:34px;height:34px;display:flex;align-items:center;justify-content:center;position:relative;">
<span style="font-size:15px;">🔔</span>
<span style="position:absolute;top:5px;right:6px;width:7px;height:7px;background:#FF4D4D;border-radius:50%;border:1.5px solid #013D2B;"></span>
</div>
<div style="background:linear-gradient(135deg,#FFD700,#F5B300);color:#013D2B;font-weight:800;font-size:11px;letter-spacing:.3px;width:34px;height:34px;border-radius:50%;display:flex;align-items:center;justify-content:center;border:1px solid rgba(255,255,255,.4);">DBG</div>
</div>
</div>
</div>
""", unsafe_allow_html=True)

# User bar (top) + floating assistant (bottom-right) - one zero-height block
sp_render_overlay(SP_USER, SP_PROJECTS_DF)

# =====================================================
# DASHBOARD
# =====================================================

if page == "Dashboard":

    # ==========================================
    # TITLE - PREMIUM HEADER
    # ==========================================

    render_header(
        "NATIONAL BANK OF PAKISTAN",
        "💳 SmartPay Project Dashboard",
        "Digital Banking Group &nbsp;|&nbsp; Powering Digital Payments",
        "LIVE DASHBOARD",
        gap="0.55rem"
    )

    # =====================================================
    # KPI - VIP ENTERPRISE CLICKABLE CARDS
    # =====================================================

    status = df["Status"].astype(str).str.upper().str.strip()

    total_projects = len(df)

    scoping_projects = len(
        df[status.isin(["SCOPING", "UNDER SCOPING"])]
    )

    uat_projects = len(
        df[status == "UAT"]
    )

    review_projects = len(
        df[status == "IS REVIEW"]
    )

    cmc_projects = len(
        df[status == "CMC"]
    )

    live_projects = len(
        df[status == "LIVE"]
    )

    bau_projects = len(
        df[status == "BAU"]
    )


    # =====================================================
    # KPI NAVIGATION FUNCTION
    # =====================================================

    def navigate_to_projects(status_filter):

        # Clear any previous team navigation
        st.session_state.pop(
            "selected_team_project",
            None
        )

        # Set fresh project filter
        st.session_state["project_status_filter"] = status_filter

        # Set destination
        st.session_state["navigate_to"] = "Projects"

        # Tell scroll system that page changed
        st.session_state["page_changed"] = True

        # Navigate
        st.rerun()


    # =====================================================
    # VIP CARD CSS
    # =====================================================

    st.markdown("""
    <style>

    /* =========================================
    KPI CARD CONTAINER
    ========================================= */

    .st-key-dashboard_kpis div[data-testid="stButton"] {
        width:100% !important;
    }


    /* =========================================
    BASE KPI CARD
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stButton"] button {

        width:100% !important;

        min-height:96px !important;

        height:96px !important;

        background:#FFFFFF !important;

        border:1px solid #E5E7EB !important;

        border-radius:16px !important;

        padding:10px 6px !important;

        box-shadow:
            0 6px 16px rgba(0,0,0,.08) !important;

        color:#111827 !important;

        font-size:13px !important;

        font-weight:600 !important;

        font-family:
            "Segoe UI",
            Arial,
            sans-serif !important;

        line-height:1.2 !important;

        white-space:pre-line !important;

        text-align:center !important;

        display:flex !important;

        align-items:center !important;

        justify-content:center !important;

        transition:all .2s ease !important;
    }


    /* =========================================
    BUTTON TEXT
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stButton"] button p {

        font-family:
            "Segoe UI",
            Arial,
            sans-serif !important;

        font-size:13px !important;

        font-weight:650 !important;

        line-height:1.3 !important;

        white-space:pre-line !important;

        text-align:center !important;

        display:block !important;

        width:100% !important;

        margin:0 !important;

        padding:0 !important;

        color:#111827 !important;
    }


    /* =========================================
    HOVER
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stButton"] button:hover {

        background:#F8FAFC !important;

        transform:translateY(-2px) !important;

        box-shadow:
            0 10px 22px rgba(0,0,0,.11) !important;
    }


    /* =========================================
    FOCUS / CLICKED STATE
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stButton"] button:focus {

        outline:none !important;

        min-height:96px !important;

        height:96px !important;

        background:#EAF5F0 !important;

        border:2px solid #006747 !important;

        box-shadow:
            0 0 0 3px rgba(0,103,71,0.12),
            0 10px 22px rgba(0,103,71,0.16) !important;

        color:#006747 !important;

        transform:translateY(-2px) !important;
    }


    .st-key-dashboard_kpis
    div[data-testid="stButton"] button:focus p {

        color:#006747 !important;

        font-weight:750 !important;
    }


    /* =========================================
    CARD 1 - TOTAL
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(1)
    div[data-testid="stButton"] button {

        border-top:6px solid #006747 !important;
    }


    /* =========================================
    CARD 2 - SCOPING
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(2)
    div[data-testid="stButton"] button {

        border-top:6px solid #8E24AA !important;
    }


    /* =========================================
    CARD 3 - UAT
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(3)
    div[data-testid="stButton"] button {

        border-top:6px solid #F9A825 !important;
    }


    /* =========================================
    CARD 4 - IS REVIEW
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(4)
    div[data-testid="stButton"] button {

        border-top:6px solid #00ACC1 !important;
    }


    /* =========================================
    CARD 5 - CMC
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(5)
    div[data-testid="stButton"] button {

        border-top:6px solid #3949AB !important;
    }


    /* =========================================
    CARD 6 - LIVE
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(6)
    div[data-testid="stButton"] button {

        border-top:6px solid #00C853 !important;
    }


    /* =========================================
    CARD 7 - BAU
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(7)
    div[data-testid="stButton"] button {

        border-top:6px solid #607D8B !important;
    }


    /* =========================================
    REMOVE EXTRA GAP
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stVerticalBlock"] {

        gap:0 !important;
    }


    /* =========================================
    COLUMN SPACING
    ========================================= */

    .st-key-dashboard_kpis
    div[data-testid="stHorizontalBlock"] {

        gap:10px !important;

        align-items:stretch !important;
    }

    </style>
    """, unsafe_allow_html=True)


    # =====================================================
    # CLICKABLE KPI CARDS
    # =====================================================

    with st.container(key="dashboard_kpis"):

        c1, c2, c3, c4, c5, c6, c7 = st.columns(
            [1.2, 1.1, 1.0, 1.1, 1.0, 1.0, 1.0]
        )


        # -----------------------------------------
        # TOTAL PROJECTS
        # -----------------------------------------

        with c1:

            if st.button(
                f"TOTAL PROJECTS\n{total_projects}",
                key="dashboard_total",
                use_container_width=True
            ):

                navigate_to_projects("All")


        # -----------------------------------------
        # SCOPING
        # -----------------------------------------

        with c2:

            if st.button(
                f"SCOPING\n{scoping_projects}",
                key="dashboard_scoping",
                use_container_width=True
            ):

                navigate_to_projects("SCOPING")


        # -----------------------------------------
        # UAT
        # -----------------------------------------

        with c3:

            if st.button(
                f"UAT\n{uat_projects}",
                key="dashboard_uat",
                use_container_width=True
            ):

                navigate_to_projects("UAT")


        # -----------------------------------------
        # IS REVIEW
        # -----------------------------------------

        with c4:

            if st.button(
                f"IS REVIEW\n{review_projects}",
                key="dashboard_review",
                use_container_width=True
            ):

                navigate_to_projects("IS REVIEW")


        # -----------------------------------------
        # CMC
        # -----------------------------------------

        with c5:

            if st.button(
                f"CMC\n{cmc_projects}",
                key="dashboard_cmc",
                use_container_width=True
            ):

                navigate_to_projects("CMC")


        # -----------------------------------------
        # LIVE
        # -----------------------------------------

        with c6:

            if st.button(
                f"LIVE\n{live_projects}",
                key="dashboard_live",
                use_container_width=True
            ):

                navigate_to_projects("LIVE")


        # -----------------------------------------
        # BAU
        # -----------------------------------------

        with c7:

            if st.button(
                f"BAU\n{bau_projects}",
                key="dashboard_bau",
                use_container_width=True
            ):

                navigate_to_projects("BAU")
    

    # =====================================================

    # SMART SEARCH - GLOBAL VIP SEARCH
    # =====================================================

    st.html("""
    <div style="
        color:#006747;
        font-size:24px;
        font-weight:700;
        margin-top:0;
        margin-bottom:0;
        font-family:Segoe UI,Arial,sans-serif;">
        🔍 Smart Search
    </div>
    """)


    # =====================================================
    # GLOBAL SEARCH INPUT
    # =====================================================

    global_search = st.text_input(
        "Search",
        placeholder="🔍 Search Projects, CRPL, PAYSYS, person name, issue, project name...",
        label_visibility="collapsed",
        key="global_smart_search"
    )


    # =====================================================
    # LOAD SEARCH DATA
    # =====================================================

    smartpay_search_df = df.copy()

    crpl_search_df = pd.DataFrame()
    paysys_search_df = pd.DataFrame()


    # =====================================================
    # LOAD CRPL
    # =====================================================

    try:

        crpl_file_search = os.path.join(
            os.path.dirname(__file__),
            "data",
            "CRPL_All_Data_Exactly_20.xlsx"
        )

        crpl_raw_search = pd.read_excel(
            crpl_file_search,
            sheet_name="CRPL",
            header=None
        )

        crpl_header_row = None

        for i in range(
            min(20, len(crpl_raw_search))
        ):

            row = " ".join(
                str(x).lower()
                for x in crpl_raw_search.iloc[i]
                if pd.notna(x)
            )

            if (
                "crf no" in row
                and "crf name" in row
            ):

                crpl_header_row = i
                break


        if crpl_header_row is not None:

            crpl_search_df = pd.read_excel(
                crpl_file_search,
                sheet_name="CRPL",
                header=crpl_header_row
            )

            crpl_search_df.columns = [
                str(x).strip()
                for x in crpl_search_df.columns
            ]

            crpl_search_df = (
                crpl_search_df
                .dropna(how="all")
                .reset_index(drop=True)
            )

    except Exception:

        crpl_search_df = pd.DataFrame()


    # =====================================================
    # LOAD PAYSYS
    # =====================================================

    try:

        paysys_file_search = os.path.join(
            os.path.dirname(__file__),
            "data",
            "PAYSYS_Weekly_Project_Update_04-Sep-2026.xlsx"
        )

        paysys_excel_search = pd.ExcelFile(
            paysys_file_search
        )

        paysys_sheet_search = (
            paysys_excel_search.sheet_names[0]
        )

        paysys_raw_search = pd.read_excel(
            paysys_file_search,
            sheet_name=paysys_sheet_search,
            header=None
        )

        paysys_header_row = None

        for i in range(
            min(20, len(paysys_raw_search))
        ):

            row = " ".join(
                str(x).lower()
                for x in paysys_raw_search.iloc[i]
                if pd.notna(x)
            )

            if (
                "uat/live" in row
                and "paysys response" in row
            ):

                paysys_header_row = i
                break


        if paysys_header_row is not None:

            paysys_search_df = pd.read_excel(
                paysys_file_search,
                sheet_name=paysys_sheet_search,
                header=paysys_header_row
            )

            paysys_search_df.columns = [
                str(x).strip()
                for x in paysys_search_df.columns
            ]

            paysys_search_df = (
                paysys_search_df
                .dropna(how="all")
                .reset_index(drop=True)
            )

    except Exception:

        paysys_search_df = pd.DataFrame()


    # =====================================================
    # SEARCH FUNCTION
    # =====================================================

    def global_search_dataframe(
        dataframe,
        query,
        source_keywords
    ):

        if dataframe.empty:
            return dataframe.copy()

        query_clean = str(
            query
        ).strip().lower()

        # ---------------------------------------------
        # SOURCE SEARCH
        # ---------------------------------------------

        if query_clean in source_keywords:

            return dataframe.copy()


        # ---------------------------------------------
        # SEARCH ALL COLUMNS
        # ---------------------------------------------

        search_mask = pd.Series(
            False,
            index=dataframe.index
        )

        for col in dataframe.columns:

            search_mask = (
                search_mask
                |
                dataframe[col]
                .astype(str)
                .str.contains(
                    query,
                    case=False,
                    na=False,
                    regex=False
                )
            )

        return dataframe[
            search_mask
        ].copy()


    # =====================================================
    # VIP TABLE FUNCTION
    # =====================================================

    def show_global_search_table(
        dataframe,
        source
    ):

        if dataframe.empty:
            return


        display_df = dataframe.copy()


        # =================================================
        # SOURCE-SPECIFIC STYLING
        # =================================================

        if source == "Projects":

            if "Mandate" in display_df.columns:

                display_df["Mandate"] = (
                    display_df["Mandate"]
                    .apply(
                        lambda x:
                        f'<span class="global-project-name">'
                        f'{x}</span>'
                    )
                )

            if "Status" in display_df.columns:

                def project_status_badge(
                    value
                ):

                    value = str(value).strip()

                    upper = value.upper()

                    if upper == "LIVE":

                        css = "global-stage-live"

                    elif upper == "UAT":

                        css = "global-stage-uat"

                    elif upper == "CMC":

                        css = "global-stage-cmc"

                    elif upper == "IS REVIEW":

                        css = "global-stage-review"

                    elif upper in [
                        "SCOPING",
                        "UNDER SCOPING"
                    ]:

                        css = "global-stage-scoping"

                    elif upper == "BAU":

                        css = "global-stage-bau"

                    else:

                        css = "global-stage-default"

                    return (
                        f'<span class="global-stage-badge '
                        f'{css}">{value}</span>'
                    )

                display_df["Status"] = (
                    display_df["Status"]
                    .apply(project_status_badge)
                )


        elif source == "CRPL":

            if "CRF Name" in display_df.columns:

                display_df["CRF Name"] = (
                    display_df["CRF Name"]
                    .apply(
                        lambda x:
                        f'<span class="global-project-name">'
                        f'{x}</span>'
                    )
                )

            if "Stage" in display_df.columns:

                def crpl_stage_badge(
                    value
                ):

                    value = str(value).strip()

                    upper = value.upper()

                    if upper == "HOLD":

                        css = "global-stage-hold"

                    elif upper == "WIP":

                        css = "global-stage-wip"

                    elif upper == "UAT":

                        css = "global-stage-uat"

                    elif upper in [
                        "LIVE",
                        "PRODUCTION",
                        "LIVE / PRODUCTION",
                        "LIVE/PRODUCTION"
                    ]:

                        css = "global-stage-live"

                    else:

                        css = "global-stage-default"

                    return (
                        f'<span class="global-stage-badge '
                        f'{css}">{value}</span>'
                    )

                display_df["Stage"] = (
                    display_df["Stage"]
                    .apply(crpl_stage_badge)
                )


        elif source == "PAYSYS":

            if "Project / Issue" in display_df.columns:

                display_df["Project / Issue"] = (
                    display_df["Project / Issue"]
                    .apply(
                        lambda x:
                        f'<span class="global-project-name">'
                        f'{x}</span>'
                    )
                )

            if "UAT/Live" in display_df.columns:

                def paysys_stage_badge(
                    value
                ):

                    value = str(value).strip()

                    upper = value.upper()

                    if upper == "UAT":

                        css = "global-stage-uat"

                    elif upper in [
                        "LIVE",
                        "PRODUCTION",
                        "LIVE / PRODUCTION",
                        "LIVE/PRODUCTION"
                    ]:

                        css = "global-stage-live"

                    else:

                        css = "global-stage-default"

                    return (
                        f'<span class="global-stage-badge '
                        f'{css}">{value}</span>'
                    )

                display_df["UAT/Live"] = (
                    display_df["UAT/Live"]
                    .apply(paysys_stage_badge)
                )


        # =================================================
        # HTML TABLE
        # =================================================

        table_html = display_df.to_html(
            index=False,
            escape=False,
            classes="global-search-table"
        )


        # =================================================
        # SOURCE TITLE
        # =================================================

        source_icon = {

            "Projects": "📁",
            "CRPL": "🏦",
            "PAYSYS": "💳"

        }.get(
            source,
            "📋"
        )


        st.html(
            f"""
            <div class="global-search-source-title">
                {source_icon} {source}
                <span>
                    {len(dataframe)} result(s)
                </span>
            </div>

            <div class="global-search-table-wrapper">
                {table_html}
            </div>
            """
        )


    # =====================================================
    # GLOBAL SEARCH CSS
    # =====================================================

    st.html("""
    <style>

    .global-search-source-title {
        color:#006747;
        font-size:18px;
        font-weight:700;
        margin-top:10px;
        margin-bottom:5px;
        font-family:Segoe UI,Arial,sans-serif;
    }

    .global-search-source-title span {
        color:#6B7280;
        font-size:11px;
        font-weight:600;
        margin-left:7px;
    }


    .global-search-table-wrapper {
        background:#FFFFFF;
        border:1px solid #DDE5E1;
        border-radius:16px;
        padding:6px;
        box-shadow:0 6px 20px rgba(0,103,71,0.08);
        overflow:hidden;
        margin-bottom:10px;
    }


    .global-search-table {
        width:100%;
        border-collapse:separate;
        border-spacing:0;
        font-size:13px;
        table-layout:fixed;
    }


    .global-search-table thead th {
        background:#006747;
        color:#FFFFFF;
        font-weight:700;
        padding:11px 10px;
        text-align:left;
    }


    .global-search-table thead th:first-child {
        border-top-left-radius:10px;
    }


    .global-search-table thead th:last-child {
        border-top-right-radius:10px;
    }


    .global-search-table tbody td {
        padding:10px;
        color:#1F2937;
        border-bottom:1px solid #E5E7EB;
        background:#FFFFFF;

        white-space:normal !important;
        word-wrap:break-word !important;
        overflow-wrap:anywhere !important;
        vertical-align:top;
        line-height:1.45;
    }


    .global-search-table tbody tr:nth-child(even) td {
        background:#F8FAFC;
    }


    .global-search-table tbody tr:hover td {
        background:#ECFDF5;
    }


    .global-project-name {
        color:#006747 !important;
        font-weight:700;
    }


    .global-stage-badge {
        display:inline-block;
        padding:4px 9px;
        border-radius:16px;
        font-size:10px;
        font-weight:800;
        white-space:nowrap;
    }


    .global-stage-live {
        background:#DCFCE7;
        color:#166534;
    }


    .global-stage-uat {
        background:#FEF3C7;
        color:#92400E;
    }


    .global-stage-wip {
        background:#DBEAFE;
        color:#1E40AF;
    }


    .global-stage-hold {
        background:#FEE2E2;
        color:#991B1B;
    }


    .global-stage-cmc {
        background:#EDE9FE;
        color:#5B21B6;
    }


    .global-stage-review {
        background:#E0F2FE;
        color:#075985;
    }


    .global-stage-scoping {
        background:#F3F4F6;
        color:#374151;
    }


    .global-stage-bau {
        background:#E0F2FE;
        color:#075985;
    }


    .global-stage-default {
        background:#F3F4F6;
        color:#374151;
    }

    </style>
    """)


    # =====================================================
    # PERFORM GLOBAL SEARCH
    # =====================================================

    if global_search:

        projects_result = global_search_dataframe(
            smartpay_search_df,
            global_search,
            {
                "project",
                "projects",
                "smartpay",
                "smartpay projects"
            }
        )


        crpl_result = global_search_dataframe(
            crpl_search_df,
            global_search,
            {
                "crpl"
            }
        )


        paysys_result = global_search_dataframe(
            paysys_search_df,
            global_search,
            {
                "paysys"
            }
        )


        total_results = (
            len(projects_result)
            + len(crpl_result)
            + len(paysys_result)
        )


        # =================================================
        # SEARCH SUMMARY
        # =================================================

        if total_results == 0:

            st.html("""
            <div style="
                background:#FEF2F2;
                border:1px solid #FECACA;
                border-left:4px solid #DC2626;
                border-radius:10px;
                padding:9px 12px;
                margin-top:7px;
                color:#991B1B;
                font-size:13px;
                font-weight:600;
                font-family:Segoe UI,Arial,sans-serif;">
                ❌ No matching records found.
            </div>
            """)

        else:

            st.html(
                f"""
                <div style="
                    background:#ECFDF5;
                    border:1px solid #A7F3D0;
                    border-left:4px solid #006747;
                    border-radius:10px;
                    padding:9px 12px;
                    margin-top:7px;
                    margin-bottom:6px;
                    color:#006747;
                    font-size:13px;
                    font-weight:700;
                    font-family:Segoe UI,Arial,sans-serif;">
                    ✅ {total_results} matching record(s) found
                </div>
                """
            )


            # =============================================
            # PROJECTS RESULTS
            # =============================================

            if not projects_result.empty:

                show_global_search_table(
                    projects_result,
                    "Projects"
                )


            # =============================================
            # CRPL RESULTS
            # =============================================

            if not crpl_result.empty:

                show_global_search_table(
                    crpl_result,
                    "CRPL"
                )


            # =============================================
            # PAYSYS RESULTS
            # =============================================

            if not paysys_result.empty:

                show_global_search_table(
                    paysys_result,
                    "PAYSYS"
                )


    # =====================================================
    # TEAM OVERVIEW - DYNAMIC CLICKABLE KPI CARDS
    # =====================================================

    st.html("""
    <div style="
        color:#006747;
        font-size:26px;
        font-weight:700;
        margin-top:0;
        margin-bottom:0;
        font-family:Segoe UI,Arial,sans-serif;">
        👥 Team Overview
    </div>
    """)


    # =====================================================
    # DYNAMIC TEAM DATA
    # =====================================================

    allocation = (
        df["Allocation"]
        .dropna()
        .astype(str)
        .str.strip()
    )

    allocation = allocation[
        allocation != ""
    ].value_counts().reset_index()

    allocation.columns = [
        "Allocation",
        "Projects"
    ]


    # =====================================================
    # TEAM CARD CSS - COMPACT SINGLE LINE
    # =====================================================

    st.html("""
    <style>

    .st-key-team_overview_kpis
    div[data-testid="stButton"] {
        width:100%;
    }

    .st-key-team_overview_kpis
    div[data-testid="stButton"] button {

        width:100% !important;
        min-height:58px !important;
        height:58px !important;

        background:linear-gradient(
            135deg,
            #013D2B,
            #006747,
            #008A5A
        ) !important;

        border:1px solid rgba(255,255,255,.15) !important;
        border-radius:10px !important;

        padding:5px 4px !important;

        box-shadow:
            0 3px 8px rgba(0,103,71,.15) !important;

        color:white !important;

        font-family:"Segoe UI",Arial,sans-serif !important;

        font-size:11px !important;
        font-weight:700 !important;

        line-height:1.15 !important;

        white-space:pre-line !important;

        text-align:center !important;

        transition:all .2s ease !important;
    }

    .st-key-team_overview_kpis
    div[data-testid="stButton"] button:hover {

        background:linear-gradient(
            135deg,
            #006747,
            #008A5A
        ) !important;

        transform:translateY(-1px);

        box-shadow:
            0 5px 12px rgba(0,103,71,.22) !important;
    }

    .st-key-team_overview_kpis
    div[data-testid="stButton"] button:focus {

        outline:none !important;

        background:#006747 !important;

        border:2px solid #FFD700 !important;

        box-shadow:
            0 0 0 2px rgba(255,215,0,.12) !important;

        color:white !important;
    }

    .st-key-team_overview_kpis
    div[data-testid="stButton"] button p {

        font-size:11px !important;
        font-weight:700 !important;
        line-height:1.2 !important;

        color:white !important;

        white-space:pre-line !important;
        text-align:center !important;
    }

    .st-key-team_overview_kpis
    div[data-testid="stHorizontalBlock"] {

        gap:4px !important;
    }

    .st-key-team_overview_kpis
    div[data-testid="stVerticalBlock"] {

        gap:0 !important;
    }

    </style>
    """)


    # =====================================================
    # DYNAMIC TEAM KPI CARDS
    # =====================================================

    with st.container(key="team_overview_kpis"):

        cols = st.columns(
            len(allocation),
            gap="small"
        )

        for i, row in allocation.iterrows():

            member = str(
                row["Allocation"]
            ).strip()

            project_count = int(
                row["Projects"]
            )

            with cols[i]:

                if st.button(
                    f"👤 {member}\n{project_count} Projects",
                    key=f"team_member_{i}",
                    use_container_width=True
                ):

                    # -----------------------------------------
                    # CLEAR OLD NAVIGATION STATES
                    # -----------------------------------------

                    st.session_state.pop(
                        "navigate_to",
                        None
                    )

                    st.session_state.pop(
                        "project_status_filter",
                        None
                    )

                    st.session_state.pop(
                        "selected_team_project",
                        None
                    )


                    # -----------------------------------------
                    # SET FRESH TEAM FILTER
                    # -----------------------------------------

                    st.session_state[
                        "selected_team_project"
                    ] = member


                    # -----------------------------------------
                    # SET DESTINATION
                    # -----------------------------------------

                    st.session_state[
                        "navigate_to"
                    ] = "Projects"


                    # -----------------------------------------
                    # MARK PAGE CHANGE
                    # -----------------------------------------

                    st.session_state[
                        "page_changed"
                    ] = True


                    # -----------------------------------------
                    # NAVIGATE
                    # -----------------------------------------

                    st.rerun()


    # =====================================================
    # TEAM SUMMARY - VIP
    # =====================================================

    st.html("""
    <div style="color:#006747;font-size:26px;font-weight:700;margin-top:0;margin-bottom:0;font-family:Segoe UI,Arial,sans-serif;">
    📋 Team Summary
    </div>
    """)

    # =====================================================
    # CREATE SUMMARY
    # =====================================================

    summary = (
        df.groupby("Allocation")
        .agg(
            Total=("Mandate", "count"),

            Scoping=("Status", lambda x:
                x.astype(str)
                .str.strip()
                .str.upper()
                .isin([
                    "SCOPING",
                    "UNDER SCOPING"
                ])
                .sum()
            ),

            Development=("Status", lambda x:
                x.astype(str)
                .str.strip()
                .str.upper()
                .isin([
                    "DEVELOPMENT",
                    "UNDER DEVELOPMENT",
                    "SIT"
                ])
                .sum()
            ),

            UAT=("Status", lambda x:
                (
                    x.astype(str)
                    .str.strip()
                    .str.upper()
                    == "UAT"
                ).sum()
            ),

            IS_Review=("Status", lambda x:
                (
                    x.astype(str)
                    .str.strip()
                    .str.upper()
                    == "IS REVIEW"
                ).sum()
            ),

            CMC=("Status", lambda x:
                (
                    x.astype(str)
                    .str.strip()
                    .str.upper()
                    == "CMC"
                ).sum()
            ),

            Live=("Status", lambda x:
                (
                    x.astype(str)
                    .str.strip()
                    .str.upper()
                    == "LIVE"
                ).sum()
            )
        )
        .reset_index()
    )


    # =====================================================
    # RENAME COLUMN
    # =====================================================

    summary.rename(
        columns={
            "IS_Review": "IS Review"
        },
        inplace=True
    )


    # =====================================================
    # EXACT COLUMN ORDER
    # =====================================================

    summary = summary[
        [
            "Allocation",
            "Total",
            "Scoping",
            "UAT",
            "IS Review",
            "CMC",
            "Live"
        ]
    ]


    # =====================================================
    # COMPACT VIP TABLE CSS
    # =====================================================

    st.markdown("""
    <style>

    .vip-summary-wrapper {
        background:#FFFFFF;
        border:1px solid #DDE5E1;
        border-radius:12px;
        padding:3px;
        box-shadow:0 5px 15px rgba(0,103,71,0.07);
        overflow:hidden;
    }

    .vip-summary-table {
        width:100%;
        border-collapse:separate;
        border-spacing:0;
        font-size:12px;
    }

    .vip-summary-table thead th {
        background:linear-gradient(135deg,#013D2B,#006747,#008A5A);
        color:#FFFFFF;
        padding:9px 10px;
        font-weight:700;
        text-align:left;
        white-space:nowrap;
    }

    .vip-summary-table thead th:first-child {
        border-top-left-radius:9px;
    }

    .vip-summary-table thead th:last-child {
        border-top-right-radius:9px;
    }

    .vip-summary-table tbody td {
        padding:8px 10px;
        color:#1F2937;
        border-bottom:1px solid #E5E7EB;
        background:#FFFFFF;
        white-space:nowrap;
    }

    .vip-summary-table tbody tr:nth-child(even) td {
        background:#F8FAFC;
    }

    .vip-summary-table tbody tr:hover td {
        background:#ECFDF5;
    }

    .team-name {
        color:#006747 !important;
        font-weight:800;
    }

    .total-count {
        background:#F0FDF4;
        color:#006747 !important;
        font-weight:800;
        padding:3px 7px;
        border-radius:15px;
    }

    .scoping-count {
        background:#FFF7ED;
        color:#C2410C !important;
        font-weight:800;
        padding:3px 7px;
        border-radius:15px;
    }

    .uat-count {
        background:#FEF3C7;
        color:#92400E !important;
        font-weight:800;
        padding:3px 7px;
        border-radius:15px;
    }

    .review-count {
        background:#E0F2FE;
        color:#0369A1 !important;
        font-weight:800;
        padding:3px 7px;
        border-radius:15px;
    }

    .cmc-count {
        background:#F3E8FF;
        color:#7E22CE !important;
        font-weight:800;
        padding:3px 7px;
        border-radius:15px;
    }

    .live-count {
        background:#DCFCE7;
        color:#166534 !important;
        font-weight:800;
        padding:3px 7px;
        border-radius:15px;
    }

    </style>
    """, unsafe_allow_html=True)


    # =====================================================
    # FORMAT SUMMARY
    # =====================================================

    summary_display = summary.copy()

    summary_display["Allocation"] = summary_display[
        "Allocation"
    ].apply(
        lambda x:
        f'<span class="team-name">👤 {x}</span>'
    )

    summary_display["Total"] = summary_display[
        "Total"
    ].apply(
        lambda x:
        f'<span class="total-count">{x}</span>'
    )

    summary_display["Scoping"] = summary_display[
        "Scoping"
    ].apply(
        lambda x:
        f'<span class="scoping-count">🟠 {x}</span>'
    )

    summary_display["UAT"] = summary_display[
        "UAT"
    ].apply(
        lambda x:
        f'<span class="uat-count">🟡 {x}</span>'
    )

    summary_display["IS Review"] = summary_display[
        "IS Review"
    ].apply(
        lambda x:
        f'<span class="review-count">🔷 {x}</span>'
    )

    summary_display["CMC"] = summary_display[
        "CMC"
    ].apply(
        lambda x:
        f'<span class="cmc-count">🟣 {x}</span>'
    )

    summary_display["Live"] = summary_display[
        "Live"
    ].apply(
        lambda x:
        f'<span class="live-count">🟢 {x}</span>'
    )


    # =====================================================
    # CREATE HTML TABLE
    # =====================================================

    summary_html = summary_display.to_html(
        index=False,
        escape=False,
        classes="vip-summary-table"
    )


    # =====================================================
    # DISPLAY VIP TABLE
    # =====================================================

    st.markdown(
        f"""
    <div class="vip-summary-wrapper">
    {summary_html}
    </div>
    """,
        unsafe_allow_html=True
    )

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    
# =====================================================
# PROJECTS
# =====================================================

elif page == "Projects":

    project_file = os.path.join(
        os.path.dirname(__file__),
        "data",
        "projects.xlsx"
    )

   # =====================================================
    # COMPACT HEADER
    # =====================================================

    render_header('SMARTPAY PROJECT MANAGEMENT', '📁 Project Portfolio', 'SmartPay Project Management System', 'PROJECT MANAGEMENT')


    # =====================================================
    # FILTERS - COMPACT
    # =====================================================

    st.markdown("""
    <h2 style="color:#006747;font-size:22px;font-weight:700;margin-top:2px;margin-bottom:5px;padding-top:0;">
    🎯 Filters
    </h2>
    """, unsafe_allow_html=True)


    # =====================================================
    # TEAM CARD → PROJECTS FILTER
    # =====================================================

    selected_team_project = st.session_state.pop(
        "selected_team_project",
        ""
    )

    if selected_team_project:
        st.session_state["project_filter_allocation"] = selected_team_project


    # =====================================================
    # FILTER COLUMNS
    # =====================================================

    c1, c2, c3, c4 = st.columns(4)


    with c1:

        search = st.text_input(
            "Search Project",
            placeholder="🔍 Search Project...",
            key="project_filter_search"
        )


    with c2:

        allocation = st.selectbox(
            "Team Member",
            ["All"] + sorted(
                df["Allocation"]
                .dropna()
                .unique()
            ),
            key="project_filter_allocation"
        )


    with c3:

        status = st.selectbox(
            "Status",
            ["All"] + sorted(
                df["Status"]
                .dropna()
                .unique()
            ),
            key="project_filter_status"
        )


    with c4:

        category = st.selectbox(
            "Category",
            ["All"] + sorted(
                df["Category"]
                .dropna()
                .unique()
            ),
            key="project_filter_category"
        )


    # =====================================================
    # FILTERING
    # =====================================================

    filtered_df = df.copy()


    if search:

        filtered_df = filtered_df[
            filtered_df["Mandate"]
            .astype(str)
            .str.contains(
                search,
                case=False,
                na=False
            )
        ]


    if allocation != "All":

        filtered_df = filtered_df[
            filtered_df["Allocation"] == allocation
        ]


    if status != "All":

        filtered_df = filtered_df[
            filtered_df["Status"] == status
        ]


    if category != "All":

        filtered_df = filtered_df[
            filtered_df["Category"] == category
        ]


    # =====================================================
    # COMPACT SUMMARY
    # =====================================================

    left, right = st.columns([5, 1])


    with left:

        st.markdown(
            f"""
    <div style="background:#E8F5E9;padding:7px 12px;border-radius:9px;color:#006747;font-size:13px;font-weight:700;margin-top:3px;">
    📌 Showing <b>{len(filtered_df)}</b> Project(s)
    </div>
    """,
            unsafe_allow_html=True
        )


    with right:

        csv = filtered_df.to_csv(
            index=False
        ).encode("utf-8")

        st.download_button(
            "⬇ Download CSV",
            csv,
            "Projects.csv",
            "text/csv",
            width="stretch"
        )
    # =====================================================
    # VIP CLICKABLE KPI CARDS - COMPACT
    # =====================================================

    # -----------------------------------------
    # STATUS CLEAN
    # -----------------------------------------

    status_clean = (
        filtered_df["Status"]
        .astype(str)
        .str.strip()
        .str.upper()
    )


    # -----------------------------------------
    # COUNTS
    # -----------------------------------------

    all_count = len(filtered_df)

    scoping_count = status_clean.isin(
        ["SCOPING", "UNDER SCOPING"]
    ).sum()

    uat_count = (
        status_clean == "UAT"
    ).sum()

    review_count = (
        status_clean == "IS REVIEW"
    ).sum()

    cmc_count = (
        status_clean == "CMC"
    ).sum()

    live_count = (
        status_clean == "LIVE"
    ).sum()

    bau_count = (
        status_clean == "BAU"
    ).sum()


    # =====================================================
    # COMPACT KPI CARD CSS
    # =====================================================

    st.markdown("""
    <style>

    .st-key-status_kpis div[data-testid="stButton"] {
        width:100% !important;
    }

    .st-key-status_kpis
    div[data-testid="stButton"] button {

        width:100% !important;

        min-height:96px !important;
        height:96px !important;

        background:#FFFFFF !important;

        border:1px solid #E5E7EB !important;
        border-radius:16px !important;

        padding:10px 6px !important;

        box-shadow:
            0 6px 16px rgba(0,0,0,.07) !important;

        color:#111827 !important;

        font-size:13px !important;
        font-weight:650 !important;

        font-family:
            "Segoe UI",
            Arial,
            sans-serif !important;

        line-height:1.3 !important;

        white-space:pre-line !important;

        text-align:center !important;

        display:flex !important;
        align-items:center !important;
        justify-content:center !important;

        transition:all .2s ease !important;
    }


    .st-key-status_kpis
    div[data-testid="stButton"] button p {

        font-family:
            "Segoe UI",
            Arial,
            sans-serif !important;

        font-size:13px !important;

        font-weight:650 !important;

        line-height:1.3 !important;

        white-space:pre-line !important;

        text-align:center !important;

        display:block !important;

        width:100% !important;

        margin:0 !important;
        padding:0 !important;

        color:#111827 !important;
    }


    .st-key-status_kpis
    div[data-testid="stButton"] button:hover {

        background:#F8FAFC !important;

        transform:translateY(-2px) !important;

        box-shadow:
            0 10px 22px rgba(0,0,0,.11) !important;
    }


    .st-key-status_kpis
    div[data-testid="stButton"] button:focus {

        outline:none !important;

        min-height:96px !important;
        height:96px !important;

        background:#EAF5F0 !important;

        border:2px solid #006747 !important;

        box-shadow:
            0 0 0 3px rgba(0,103,71,0.12),
            0 10px 22px rgba(0,103,71,0.16) !important;

        color:#006747 !important;

        transform:translateY(-2px) !important;
    }


    /* ALL */
    .st-key-status_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(1)
    div[data-testid="stButton"] button {
        border-top:6px solid #006747 !important;
    }


    /* SCOPING */
    .st-key-status_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(2)
    div[data-testid="stButton"] button {
        border-top:6px solid #8E24AA !important;
    }


    /* UAT */
    .st-key-status_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(3)
    div[data-testid="stButton"] button {
        border-top:6px solid #F9A825 !important;
    }


    /* IS REVIEW */
    .st-key-status_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(4)
    div[data-testid="stButton"] button {
        border-top:6px solid #00ACC1 !important;
    }


    /* CMC */
    .st-key-status_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(5)
    div[data-testid="stButton"] button {
        border-top:6px solid #3949AB !important;
    }


    /* LIVE */
    .st-key-status_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(6)
    div[data-testid="stButton"] button {
        border-top:6px solid #00C853 !important;
    }


    /* BAU */
    .st-key-status_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(7)
    div[data-testid="stButton"] button {
        border-top:6px solid #607D8B !important;
    }


    /* REMOVE EXTRA GAPS */
    .st-key-status_kpis
    div[data-testid="stVerticalBlock"] {
        gap:0 !important;
    }


    /* COLUMN SPACING */
    .st-key-status_kpis
    div[data-testid="stHorizontalBlock"] {
        gap:8px !important;
        align-items:stretch !important;
    }

    </style>
    """, unsafe_allow_html=True)


    # =====================================================
    # KPI CARD CONTAINER
    # =====================================================

    with st.container(key="status_kpis"):

        c1, c2, c3, c4, c5, c6, c7 = st.columns(7)


        # -----------------------------------------
        # ALL
        # -----------------------------------------

        with c1:

            if st.button(
                f"ALL\n{all_count}",
                key="kpi_all",
                use_container_width=True
            ):

                st.session_state["project_status_filter"] = "ALL"
                st.rerun()


        # -----------------------------------------
        # SCOPING
        # -----------------------------------------

        with c2:

            if st.button(
                f"SCOPING\n{scoping_count}",
                key="kpi_scoping",
                use_container_width=True
            ):

                st.session_state["project_status_filter"] = "SCOPING"
                st.rerun()


        # -----------------------------------------
        # UAT
        # -----------------------------------------

        with c3:

            if st.button(
                f"UAT\n{uat_count}",
                key="kpi_uat",
                use_container_width=True
            ):

                st.session_state["project_status_filter"] = "UAT"
                st.rerun()


        # -----------------------------------------
        # IS REVIEW
        # -----------------------------------------

        with c4:

            if st.button(
                f"IS REVIEW\n{review_count}",
                key="kpi_review",
                use_container_width=True
            ):

                st.session_state["project_status_filter"] = "IS REVIEW"
                st.rerun()


        # -----------------------------------------
        # CMC
        # -----------------------------------------

        with c5:

            if st.button(
                f"CMC\n{cmc_count}",
                key="kpi_cmc",
                use_container_width=True
            ):

                st.session_state["project_status_filter"] = "CMC"
                st.rerun()


        # -----------------------------------------
        # LIVE
        # -----------------------------------------

        with c6:

            if st.button(
                f"LIVE\n{live_count}",
                key="kpi_live",
                use_container_width=True
            ):

                st.session_state["project_status_filter"] = "LIVE"
                st.rerun()


        # -----------------------------------------
        # BAU
        # -----------------------------------------

        with c7:

            if st.button(
                f"BAU\n{bau_count}",
                key="kpi_bau",
                use_container_width=True
            ):

                st.session_state["project_status_filter"] = "BAU"
                st.rerun()


    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    # =====================================================
    # TEAM OVERVIEW - COMPACT CLICKABLE CARDS
    # =====================================================

    with st.container(key="team_overview_kpis"):

        allocation = (
            df["Allocation"]
            .dropna()
            .astype(str)
            .str.strip()
            .value_counts()
        )

        total_cards = len(allocation) + 1

        cols = st.columns(total_cards, gap="small")

        # -------------------------
        # ALL BUTTON
        # -------------------------
        with cols[0]:

            if st.button(
                f"📊 ALL\n{len(df)} Projects",
                key="team_all_btn",
                use_container_width=True
            ):

                st.session_state.pop(
                    "selected_team_project",
                    None
                )

                st.session_state.pop(
                    "project_filter_allocation",
                    None
                )

                st.session_state.pop(
                    "project_status_filter",
                    None
                )

                st.session_state["navigate_to"] = "Projects"
                st.session_state["page_changed"] = True

                st.rerun()

        # -------------------------
        # TEAM MEMBER BUTTONS
        # -------------------------
        for i, (member, count) in enumerate(
            allocation.items(),
            start=1
        ):

            with cols[i]:

                if st.button(
                    f"👤 {member}\n{count} Projects",
                    key=f"team_member_{i}",
                    use_container_width=True
                ):

                    st.session_state.pop(
                        "navigate_to",
                        None
                    )

                    st.session_state.pop(
                        "project_status_filter",
                        None
                    )

                    st.session_state.pop(
                        "selected_team_project",
                        None
                    )

                    st.session_state[
                        "selected_team_project"
                    ] = member

                    st.session_state[
                        "navigate_to"
                    ] = "Projects"

                    st.session_state[
                        "page_changed"
                    ] = True

                    st.rerun()


    st.html("""

    <style>

    /* =====================================================
    TEAM OVERVIEW
    ===================================================== */

    div[data-testid="stVerticalBlock"]:has(
        div[data-testid="stHorizontalBlock"]
    ) {
        margin-top: 0px !important;
        margin-bottom: 0px !important;
    }


    /* =====================================================
    TEAM KPI ROW
    ===================================================== */

    div[data-testid="stHorizontalBlock"] {
        gap: 4px !important;
        margin-top: 0px !important;
        margin-bottom: 0px !important;
    }


    /* =====================================================
    KPI BUTTON
    ===================================================== */

    div[data-testid="stButton"] > button {

        width: 100% !important;

        min-height: 52px !important;
        height: 52px !important;

        background: linear-gradient(
            135deg,
            #013D2B,
            #006747,
            #008A5A
        ) !important;

        border: 1px solid rgba(255,255,255,.35) !important;

        border-radius: 9px !important;

        padding: 4px 5px !important;

        box-shadow:
            0 2px 6px rgba(0,103,71,.14) !important;

        color: white !important;

        font-family:
            Segoe UI,
            Arial,
            sans-serif !important;

        font-size: 10px !important;

        font-weight: 700 !important;

        line-height: 1.15 !important;

        white-space: pre-line !important;

        text-align: center !important;

        margin: 0px !important;
    }


    /* =====================================================
    KPI TEXT
    ===================================================== */

    div[data-testid="stButton"] > button p {

        width: 100% !important;

        margin: 0 !important;

        padding: 0 !important;

        color: white !important;

        font-size: 10px !important;

        font-weight: 700 !important;

        line-height: 1.15 !important;

        white-space: pre-line !important;

        overflow-wrap: anywhere !important;

        word-break: normal !important;

        text-align: center !important;
    }


    /* =====================================================
    HOVER
    ===================================================== */

    div[data-testid="stButton"] > button:hover {

        background: linear-gradient(
            135deg,
            #006747,
            #008A5A
        ) !important;

        transform: translateY(-1px);

        box-shadow:
            0 3px 7px rgba(0,103,71,.20) !important;
    }


    /* =====================================================
    FOCUS
    ===================================================== */

    div[data-testid="stButton"] > button:focus {

        background: #006747 !important;

        border-color: #FFD700 !important;
    }


    /* =====================================================
    MOBILE
    ===================================================== */

    @media screen and (max-width: 768px) {

        /* Make the KPI row horizontally scrollable */
        div[data-testid="stHorizontalBlock"] {

            display: flex !important;

            flex-direction: row !important;

            flex-wrap: nowrap !important;

            overflow-x: auto !important;

            overflow-y: hidden !important;

            width: 100% !important;

            max-width: 100% !important;

            gap: 6px !important;

            padding: 0 0 6px 0 !important;

            margin: 0 !important;

            -webkit-overflow-scrolling: touch !important;

            scrollbar-width: thin !important;
        }


        /* IMPORTANT:
        Force every Streamlit column
        to keep its own width.
        */

        div[data-testid="stHorizontalBlock"]
        > div[data-testid="column"] {

            flex-grow: 0 !important;

            flex-shrink: 0 !important;

            flex-basis: 76px !important;

            width: 76px !important;

            min-width: 76px !important;

            max-width: 76px !important;

            padding: 0 !important;

            margin: 0 !important;
        }


        /* Button width */
        div[data-testid="stHorizontalBlock"]
        > div[data-testid="column"]
        div[data-testid="stButton"] > button {

            width: 76px !important;

            min-width: 76px !important;

            max-width: 76px !important;

            height: 58px !important;

            min-height: 58px !important;

            max-height: 58px !important;

            padding: 4px 3px !important;

            font-size: 9px !important;

            line-height: 1.15 !important;

            white-space: pre-line !important;

            overflow: hidden !important;
        }


        /* Text */
        div[data-testid="stHorizontalBlock"]
        > div[data-testid="column"]
        div[data-testid="stButton"] > button p {

            width: 100% !important;

            font-size: 9px !important;

            line-height: 1.15 !important;

            font-weight: 700 !important;

            white-space: pre-line !important;

            overflow-wrap: anywhere !important;

            word-break: normal !important;

            text-align: center !important;

            overflow: hidden !important;

            margin: 0 !important;

            padding: 0 !important;
        }

    }


    /* =====================================================
    SMALL MOBILE
    ===================================================== */

    @media screen and (max-width: 400px) {

        div[data-testid="stHorizontalBlock"]
        > div[data-testid="column"] {

            flex-basis: 72px !important;

            width: 72px !important;

            min-width: 72px !important;

            max-width: 72px !important;
        }


        div[data-testid="stHorizontalBlock"]
        > div[data-testid="column"]
        div[data-testid="stButton"] > button {

            width: 72px !important;

            min-width: 72px !important;

            max-width: 72px !important;

            height: 58px !important;

            min-height: 58px !important;

            font-size: 8.5px !important;
        }


        div[data-testid="stHorizontalBlock"]
        > div[data-testid="column"]
        div[data-testid="stButton"] > button p {

            font-size: 8.5px !important;

            line-height: 1.15 !important;
        }

    }

    </style>
    """)
    
    # =====================================================
    # APPLY KPI STATUS FILTER TO EXISTING TABLE
    # =====================================================

    selected_status = st.session_state.get(
        "project_status_filter",
        "ALL"
    )

    status_upper = (
        filtered_df["Status"]
        .astype(str)
        .str.strip()
        .str.upper()
    )


    if selected_status == "SCOPING":

        filtered_df = filtered_df[
            status_upper.isin([
                "SCOPING",
                "UNDER SCOPING"
            ])
        ].copy()


    elif selected_status == "DEVELOPMENT":

        filtered_df = filtered_df[
            status_upper.isin([
                "DEVELOPMENT",
                "UNDER DEVELOPMENT",
                "SIT"
            ])
        ].copy()


    elif selected_status == "UAT":

        filtered_df = filtered_df[
            status_upper == "UAT"
        ].copy()


    elif selected_status == "IS REVIEW":

        filtered_df = filtered_df[
            status_upper == "IS REVIEW"
        ].copy()


    elif selected_status == "CMC":

        filtered_df = filtered_df[
            status_upper == "CMC"
        ].copy()


    elif selected_status == "LIVE":

        filtered_df = filtered_df[
            status_upper == "LIVE"
        ].copy()


    elif selected_status == "BAU":

        filtered_df = filtered_df[
            status_upper == "BAU"
        ].copy()
    # =====================================================
    # =====================================================
    # PROJECT TABLE - VIP STYLE
    # =====================================================

    st.markdown("""
    <h2 style="color:#006747;font-size:26px;font-weight:700;margin-top:18px;margin-bottom:9px;">
    📋 Project Details
    </h2>
    """, unsafe_allow_html=True)


    # =====================================================
    # VIP TABLE CSS
    # =====================================================

    st.markdown("""
    <style>

    .project-table-wrapper {
        background:#FFFFFF;
        border:1px solid #DDE5E1;
        border-radius:16px;
        padding:6px;
        box-shadow:0 6px 20px rgba(0,103,71,0.08);
        overflow:hidden;
    }

    .project-table {
        width:100%;
        border-collapse:separate;
        border-spacing:0;
        font-size:14px;
    }

    .project-table thead th {
        background:linear-gradient(135deg,#013D2B,#006747,#008A5A);
        color:#FFFFFF;
        font-weight:700;
        padding:14px 12px;
        text-align:left;
        border:none;
    }

    .project-table thead th:first-child {
        border-top-left-radius:11px;
    }

    .project-table thead th:last-child {
        border-top-right-radius:11px;
    }

    .project-table tbody td {
        padding:13px 12px;
        color:#1F2937;
        border-bottom:1px solid #E5E7EB;
        background:#FFFFFF;
    }

    .project-table tbody tr:nth-child(even) td {
        background:#F8FAFC;
    }

    .project-table tbody tr:hover td {
        background:#ECFDF5;
    }

    .project-name {
        font-weight:700;
        color:#006747 !important;
    }

    .status-badge {
        display:inline-block;
        padding:5px 11px;
        border-radius:20px;
        font-size:11px;
        font-weight:800;
        white-space:nowrap;
    }

    .status-live {
        background:#DCFCE7;
        color:#166534;
    }

    .status-uat {
        background:#FEF3C7;
        color:#92400E;
    }

    .status-development {
        background:#DBEAFE;
        color:#1E40AF;
    }

    .status-review {
        background:#CCFBF1;
        color:#115E59;
    }

    .status-cmc {
        background:#EDE9FE;
        color:#5B21B6;
    }

    .status-scoping {
        background:#F3E8FF;
        color:#7E22CE;
    }

    .status-default {
        background:#F3F4F6;
        color:#374151;
    }

    /* ---------- stage dates (one stacked column) ---------- */

    .stage-dates {
        display:flex;
        flex-direction:column;
        gap:3px;
        min-width:190px;
    }

    .stage-line {
        display:flex;
        align-items:center;
        gap:6px;
        font-size:12px;
        line-height:1.25;
        white-space:nowrap;
    }

    .stage-dot {
        width:8px;
        height:8px;
        border-radius:50%;
        flex:none;
        background:#9CA3AF;
    }

    .stage-scope    { background:#A21CAF; }
    .stage-uat      { background:#F59E0B; }
    .stage-uat_done { background:#EA580C; }
    .stage-isr      { background:#0D9488; }
    .stage-cmc      { background:#4F46E5; }
    .stage-live     { background:#16A34A; }
    .stage-deadline { background:#1E293B; }

    .stage-lbl {
        color:#6B7280;
        font-weight:600;
        flex:1;
    }

    .stage-val {
        color:#111827;
        font-weight:700;
        font-variant-numeric:tabular-nums;
    }

    .date-tbd {
        color:#9CA3AF;
        font-weight:600;
    }

    .stage-note {
        font-style:italic;
    }

    .stage-flag {
        font-size:10px;
        font-weight:800;
        margin-left:4px;
    }

    .date-late { color:#B91C1C; }
    .date-soon { color:#B45309; }

    .date-chip {
        display:inline-block;
        padding:3px 14px;
        border-radius:999px;
        font-size:12px;
        font-weight:800;
        letter-spacing:.3px;
        background:#F3F4F6;
        color:#374151;
    }

    .date-chip-bau  { background:#E0F2FE; color:#075985; }
    .date-chip-hold { background:#FEF3C7; color:#92400E; }

    </style>
    """, unsafe_allow_html=True)


    # =====================================================
    # CREATE VIP TABLE
    # =====================================================

    display_df = filtered_df.copy()


    # =====================================================
    # DATE FORMAT
    # =====================================================

    if "Date" in display_df.columns:

        display_df["Date"] = pd.to_datetime(
            display_df["Date"],
            errors="coerce"
        ).dt.strftime("%Y-%m-%d")


    # =====================================================
    # DATE COLUMNS
    # Stage Dates (scoping / UAT / IS review / CMC) are stacked in ONE
    # column; Live Date and Deadline keep their own columns.
    # =====================================================

    display_df = sp_build_project_table(display_df)


    # =====================================================
    # STATUS BADGE
    # =====================================================

    def status_badge(status):

        status = str(status).strip()
        status_upper = status.upper()

        if status_upper == "LIVE":
            css = "status-live"

        elif status_upper == "UAT":
            css = "status-uat"

        elif status_upper in [
            "DEVELOPMENT",
            "UNDER DEVELOPMENT",
            "SIT"
        ]:
            css = "status-development"

        elif status_upper == "IS REVIEW":
            css = "status-review"

        elif status_upper == "CMC":
            css = "status-cmc"

        elif status_upper in [
            "SCOPING",
            "UNDER SCOPING"
        ]:
            css = "status-scoping"

        else:
            css = "status-default"

        return f'<span class="status-badge {css}">{status}</span>'


    if "Status" in display_df.columns:

        display_df["Status"] = display_df[
            "Status"
        ].apply(status_badge)


    # =====================================================
    # PROJECT / MANDATE HIGHLIGHT
    # =====================================================

    if "Mandate" in display_df.columns:

        display_df["Mandate"] = display_df[
            "Mandate"
        ].apply(
            lambda x:
            f'<span class="project-name">📁 {x}</span>'
        )


    # =====================================================
    # HTML TABLE
    # =====================================================

    table_html = display_df.to_html(
        index=False,
        escape=False,
        classes="project-table"
    )


    st.markdown(
        f"""
    <div class="project-table-wrapper">
    {table_html}
    </div>
    """,
        unsafe_allow_html=True
    )


    # =====================================================
    # EDIT PROJECTS
    # =====================================================

    st.markdown(
        "<div style='height:6px;'></div>",
        unsafe_allow_html=True
    )


    if "project_edit_mode" not in st.session_state:
        st.session_state["project_edit_mode"] = False


    # =====================================================
    # EDIT BUTTON
    # =====================================================

    if not st.session_state["project_edit_mode"]:

        if st.button(
            "✏️ Edit Projects",
            key="project_edit_button",
            use_container_width=True
        ):

            st.session_state["project_edit_mode"] = True
            st.rerun()


    # =====================================================
    # EDITOR
    # =====================================================

    if st.session_state["project_edit_mode"]:

        st.markdown("""
    <h2 style="color:#006747;font-size:24px;font-weight:700;margin-top:14px;margin-bottom:8px;">
    ✏️ Edit Projects
    </h2>
    """, unsafe_allow_html=True)

        st.info(
            "✏️ Edit project data or add new projects."
        )


        # =================================================
        # EDITABLE PROJECT TABLE
        # =================================================

        edited_df = st.data_editor(
            df,
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            height=550,
            key="project_editor"
        )


        # =================================================
        # SAVE / CLOSE
        # =================================================

        save_col, close_col = st.columns(2)


        # =================================================
        # SAVE
        # =================================================

        with save_col:

            if st.button(
                "💾 Save Changes",
                type="primary",
                key="project_save",
                use_container_width=True
            ):

                try:

                    edited_df = edited_df.fillna("")

                    edited_df.to_excel(
                        project_file,
                        index=False
                    )

                    st.success(
                        "✅ Project data saved successfully!"
                    )

                    st.session_state[
                        "project_edit_mode"
                    ] = False

                    if "project_editor" in st.session_state:
                        del st.session_state["project_editor"]

                    st.rerun()

                except Exception as e:

                    st.error(
                        f"Save error: {e}"
                    )


        # =================================================
        # CLOSE
        # =================================================

        with close_col:

            if st.button(
                "❌ Close Editor",
                key="project_close_editor",
                use_container_width=True
            ):

                st.session_state[
                    "project_edit_mode"
                ] = False

                if "project_editor" in st.session_state:
                    del st.session_state["project_editor"]

                st.rerun()
# =====================================================
# DAILY ISSUES
# =====================================================

elif page == "Daily Issues":

    # =================================================
    # HEADER
    # =================================================

    render_header(
        "SMARTPAY DAILY OPERATIONS",
        "📝 Daily Issues",
        "Daily Issues, Updates & Ownership Tracking",
        "DAILY ISSUE MANAGEMENT"
    )


    # =================================================
    # LOAD DATA
    # =================================================

    daily_issues_df = (
        load_daily_issues_from_github()
    )


    required_daily_columns = [
        "Issue",
        "Update",
        "End / Pending With",
        "Team Member",
        "Status"
    ]


    for col in required_daily_columns:

        if col not in daily_issues_df.columns:

            if col == "Status":

                daily_issues_df[col] = "Active"

            else:

                daily_issues_df[col] = ""


    # =================================================
    # STATUS CLEAN
    # =================================================

    daily_issues_df["Status"] = (
        daily_issues_df["Status"]
        .fillna("Active")
        .astype(str)
        .str.strip()
        .replace({
            "ACTIVE": "Active",
            "active": "Active",
            "CLOSED": "Closed",
            "closed": "Closed",
            "Close": "Closed",
            "close": "Closed"
        })
    )


    daily_issues_df.loc[
        ~daily_issues_df["Status"].isin(
            ["Active", "Closed"]
        ),
        "Status"
    ] = "Active"


    # =================================================
    # COLUMN ORDER
    # =================================================

    extra_columns = [
        col
        for col in daily_issues_df.columns
        if col not in required_daily_columns
    ]


    daily_issues_df = (
        daily_issues_df[
            required_daily_columns
            + extra_columns
        ]
        .fillna("")
    )


    # =================================================
    # DAILY ISSUES CSS
    # =================================================

    st.markdown("""
<style>

/* ==========================================
   KPI CONTAINER
   ========================================== */

.st-key-daily_issue_kpis
div[data-testid="stButton"] {

    width:100% !important;
}


/* ==========================================
   KPI CARDS
   ========================================== */

.st-key-daily_issue_kpis
div[data-testid="stButton"]
button {

    width:100% !important;

    min-height:96px !important;
    height:96px !important;

    background:#FFFFFF !important;

    border:1px solid #E5E7EB !important;

    border-radius:16px !important;

    padding:10px 6px !important;

    box-shadow:
        0 6px 16px
        rgba(0,0,0,.07) !important;

    color:#111827 !important;

    font-family:
        "Segoe UI",
        Arial,
        sans-serif !important;

    font-size:13px !important;

    font-weight:650 !important;

    line-height:1.3 !important;

    white-space:pre-line !important;

    text-align:center !important;

    display:flex !important;

    align-items:center !important;

    justify-content:center !important;

    transition:all .2s ease !important;
}


/* ==========================================
   BUTTON TEXT
   ========================================== */

.st-key-daily_issue_kpis
div[data-testid="stButton"]
button p {

    font-family:
        "Segoe UI",
        Arial,
        sans-serif !important;

    font-size:13px !important;

    font-weight:700 !important;

    line-height:1.3 !important;

    white-space:pre-line !important;

    text-align:center !important;

    display:block !important;

    width:100% !important;

    margin:0 !important;

    padding:0 !important;

    color:#111827 !important;
}


/* ==========================================
   HOVER
   ========================================== */

.st-key-daily_issue_kpis
div[data-testid="stButton"]
button:hover {

    background:#F8FAFC !important;

    transform:translateY(-2px) !important;

    box-shadow:
        0 10px 22px
        rgba(0,0,0,.11) !important;
}


/* ==========================================
   ALL
   ========================================== */

.st-key-daily_issue_kpis
div[data-testid="stHorizontalBlock"]
div[data-testid="stColumn"]:nth-child(1)
div[data-testid="stButton"]
button {

    border-top:5px solid #006747 !important;
}


/* ==========================================
   ACTIVE
   ========================================== */

.st-key-daily_issue_kpis
div[data-testid="stHorizontalBlock"]
div[data-testid="stColumn"]:nth-child(2)
div[data-testid="stButton"]
button {

    border-top:5px solid #00A86B !important;
}


/* ==========================================
   CLOSED
   ========================================== */

.st-key-daily_issue_kpis
div[data-testid="stHorizontalBlock"]
div[data-testid="stColumn"]:nth-child(3)
div[data-testid="stButton"]
button {

    border-top:5px solid #D32F2F !important;
}


/* ==========================================
   COLUMN GAP
   ========================================== */

.st-key-daily_issue_kpis
div[data-testid="stHorizontalBlock"] {

    gap:8px !important;
}


/* ==========================================
   TABLE
   ========================================== */

.daily-issues-table-wrapper {

    background:#FFFFFF;

    border:1px solid #DDE5E1;

    border-radius:16px;

    padding:6px;

    box-shadow:
        0 6px 20px
        rgba(0,103,71,.08);

    overflow:auto;

    margin-top:5px;

    margin-bottom:10px;
}


.daily-issues-table {

    width:100%;

    border-collapse:separate;

    border-spacing:0;

    font-size:14px;

    table-layout:fixed;

    font-family:
        "Segoe UI",
        Arial,
        sans-serif;
}


.daily-issues-table thead th {

    background:
        linear-gradient(
            135deg,
            #013D2B,
            #006747,
            #008A5A
        );

    color:#FFFFFF;

    font-weight:700;

    padding:14px 12px;

    text-align:left;

    border-bottom:1px solid
        rgba(255,255,255,.20);

    line-height:1.6;
}


.daily-issues-table thead th:first-child {

    border-top-left-radius:10px;
}


.daily-issues-table thead th:last-child {

    border-top-right-radius:10px;
}


.daily-issues-table tbody td {

    padding:13px 12px;

    color:#1F2937;

    border-bottom:1px solid #E5E7EB;

    background:#FFFFFF;

    vertical-align:top;

    line-height:1.6;

    white-space:normal;

    word-wrap:break-word;

    overflow-wrap:anywhere;
}


.daily-issues-table tbody tr:nth-child(even) td {

    background:#F8FAFC;
}


.daily-issues-table tbody tr:hover td {

    background:#ECFDF5;
}


.daily-issue-name {

    color:#006747;

    font-weight:700;
}


.daily-pending-badge {

    display:inline-block;

    padding:4px 9px;

    border-radius:16px;

    background:#FEF3C7;

    color:#92400E;

    font-size:11px;

    font-weight:800;

    white-space:nowrap;
}


.daily-member-badge {

    display:inline-block;

    padding:4px 9px;

    border-radius:16px;

    background:#DCFCE7;

    color:#166534;

    font-size:11px;

    font-weight:800;

    white-space:nowrap;
}


.daily-status-active {

    display:inline-block;

    padding:4px 10px;

    border-radius:16px;

    background:#DCFCE7;

    color:#166534;

    font-size:11px;

    font-weight:800;

    white-space:nowrap;
}


.daily-status-closed {

    display:inline-block;

    padding:4px 10px;

    border-radius:16px;

    background:#FEE2E2;

    color:#991B1B;

    font-size:11px;

    font-weight:800;

    white-space:nowrap;
}


.daily-edit-info {

    background:#ECFDF5;

    border:1px solid #B7E4C7;

    border-left:5px solid #006747;

    border-radius:10px;

    padding:9px 12px;

    color:#006747;

    font-size:13px;

    font-weight:600;

    margin-bottom:8px;
}

</style>
""", unsafe_allow_html=True)


    # =================================================
    # KPI COUNTS
    # =================================================

    daily_status = (
        daily_issues_df["Status"]
        .astype(str)
        .str.strip()
        .str.lower()
    )


    total_daily_issues = len(
        daily_issues_df
    )


    active_daily_issues = (
        daily_status == "active"
    ).sum()


    closed_daily_issues = (
        daily_status == "closed"
    ).sum()


    # =================================================
    # KPI CARD STATE
    # =================================================

    if (
        "daily_issue_stage"
        not in st.session_state
    ):

        st.session_state[
            "daily_issue_stage"
        ] = "All"


    # =================================================
    # CLICKABLE KPI CARDS
    # =================================================

    with st.container(
        key="daily_issue_kpis"
    ):

        c1, c2, c3 = st.columns(3)


        # ---------------------------------------------
        # ALL
        # ---------------------------------------------

        with c1:

            if st.button(
                f"ALL\n{total_daily_issues}",
                key="daily_issue_all",
                use_container_width=True
            ):

                st.session_state[
                    "daily_issue_stage"
                ] = "All"

                st.rerun()


        # ---------------------------------------------
        # ACTIVE
        # ---------------------------------------------

        with c2:

            if st.button(
                f"ACTIVE ISSUES\n{active_daily_issues}",
                key="daily_issue_active",
                use_container_width=True
            ):

                st.session_state[
                    "daily_issue_stage"
                ] = "Active"

                st.rerun()


        # ---------------------------------------------
        # CLOSED
        # ---------------------------------------------

        with c3:

            if st.button(
                f"CLOSED ISSUES\n{closed_daily_issues}",
                key="daily_issue_closed",
                use_container_width=True
            ):

                st.session_state[
                    "daily_issue_stage"
                ] = "Closed"

                st.rerun()


    # =================================================
    # APPLY KPI FILTER
    # =================================================

    selected_daily_card = (
        st.session_state.get(
            "daily_issue_stage",
            "All"
        )
    )


    filtered_daily_df = (
        daily_issues_df.copy()
    )


    if selected_daily_card != "All":

        filtered_daily_df = (
            filtered_daily_df[
                filtered_daily_df["Status"]
                .astype(str)
                .str.strip()
                .str.lower()
                ==
                selected_daily_card.lower()
            ]
        )


    st.markdown(
        "<div style='height:8px;'></div>",
        unsafe_allow_html=True
    )


    # =================================================
    # TABLE DISPLAY
    # =================================================

    display_daily_df = (
        filtered_daily_df.copy()
    )


    if not display_daily_df.empty:

        display_daily_df["Issue"] = (
            display_daily_df["Issue"]
            .apply(
                lambda x:
                f'<span class="daily-issue-name">'
                f'{x}</span>'
            )
        )


        display_daily_df[
            "End / Pending With"
        ] = (
            display_daily_df[
                "End / Pending With"
            ]
            .apply(
                lambda x:
                (
                    f'<span class="daily-pending-badge">'
                    f'{x}</span>'
                    if str(x).strip()
                    else ""
                )
            )
        )


        display_daily_df[
            "Team Member"
        ] = (
            display_daily_df[
                "Team Member"
            ]
            .apply(
                lambda x:
                (
                    f'<span class="daily-member-badge">'
                    f'{x}</span>'
                    if str(x).strip()
                    else ""
                )
            )
        )


        # ---------------------------------------------
        # STATUS BADGE
        # ---------------------------------------------

        display_daily_df[
            "Status"
        ] = (
            display_daily_df[
                "Status"
            ]
            .apply(
                lambda x:
                (
                    '<span class="daily-status-closed">'
                    'Closed'
                    '</span>'
                    if str(x).strip().lower()
                    == "closed"
                    else
                    '<span class="daily-status-active">'
                    'Active'
                    '</span>'
                )
            )
        )


        table_html = (
            display_daily_df
            .to_html(
                index=False,
                escape=False,
                classes="daily-issues-table"
            )
        )


        st.markdown(
            f"""
<div class="daily-issues-table-wrapper">
{table_html}
</div>
""",
            unsafe_allow_html=True
        )

    else:

        st.info(
            f"No {selected_daily_card.lower()} "
            "Daily Issues available."
        )


    # =================================================
    # EDIT MODE STATE
    # =================================================

    if (
        "daily_issues_edit_mode"
        not in st.session_state
    ):

        st.session_state[
            "daily_issues_edit_mode"
        ] = False


    # =================================================
    # EDIT BUTTON
    # =================================================

    if not st.session_state[
        "daily_issues_edit_mode"
    ]:

        if st.button(
            "✏️ Edit Daily Issues",
            key="daily_issues_edit_button",
            use_container_width=True
        ):

            st.session_state[
                "daily_issues_edit_mode"
            ] = True

            st.rerun()


    # =================================================
    # EDITOR
    # =================================================

    if st.session_state[
        "daily_issues_edit_mode"
    ]:

        st.markdown(
            """
<div class="daily-edit-info">
✏️ Edit existing issues, add/delete rows,
or manage columns below.
<br>
💾 Click <b>Save Changes</b> after editing.
</div>
""",
            unsafe_allow_html=True
        )


        # =================================================
        # COLUMN MANAGEMENT
        # =================================================

        st.markdown(
            """
<h3 style="
color:#006747;
font-size:19px;
font-weight:700;
margin-top:10px;
margin-bottom:6px;">
⚙️ Manage Columns
</h3>
""",
            unsafe_allow_html=True
        )


        field_col1, field_col2 = st.columns(
            [3, 1]
        )


        # ---------------------------------------------
        # ADD FIELD
        # ---------------------------------------------

        with field_col1:

            new_daily_field = st.text_input(
                "New Column Name",
                placeholder="e.g. Vendor Update",
                key="daily_new_field_input"
            )


        with field_col2:

            st.markdown(
                "<div style='height:26px;'></div>",
                unsafe_allow_html=True
            )


            if st.button(
                "➕ Add Column",
                key="daily_add_field",
                use_container_width=True
            ):

                field_name = (
                    new_daily_field
                    .strip()
                )


                if not field_name:

                    st.warning(
                        "⚠️ Please enter a column name."
                    )

                elif (
                    field_name
                    in daily_issues_df.columns
                ):

                    st.warning(
                        "⚠️ This column already exists."
                    )

                else:

                    daily_issues_df[
                        field_name
                    ] = ""


                    # Save current extra-column
                    # structure in session

                    current_extra = [
                        col
                        for col
                        in daily_issues_df.columns
                        if col
                        not in required_daily_columns
                    ]


                    st.session_state[
                        "daily_extra_columns"
                    ] = current_extra


                    st.success(
                        f"✅ '{field_name}' "
                        "column added."
                    )

                    st.rerun()


        # ---------------------------------------------
        # REMOVE FIELD
        # ---------------------------------------------

        current_extra_columns = [
            col
            for col
            in daily_issues_df.columns
            if col
            not in required_daily_columns
        ]


        if current_extra_columns:

            remove_col1, remove_col2 = st.columns(
                [3, 1]
            )


            with remove_col1:

                remove_daily_field = st.selectbox(
                    "Remove Column",
                    current_extra_columns,
                    key="daily_remove_field_select"
                )


            with remove_col2:

                st.markdown(
                    "<div style='height:26px;'></div>",
                    unsafe_allow_html=True
                )


                if st.button(
                    "🗑 Remove Column",
                    key="daily_remove_field",
                    use_container_width=True
                ):

                    daily_issues_df = (
                        daily_issues_df
                        .drop(
                            columns=[
                                remove_daily_field
                            ]
                        )
                    )


                    remaining_extra = [
                        col
                        for col
                        in daily_issues_df.columns
                        if col
                        not in required_daily_columns
                    ]


                    st.session_state[
                        "daily_extra_columns"
                    ] = remaining_extra


                    st.success(
                        f"✅ '{remove_daily_field}' "
                        "column removed."
                    )

                    st.rerun()


        else:

            st.info(
                "No extra columns available to remove. "
                "Core columns are protected."
            )


        # =================================================
        # RESTORE SESSION EXTRA COLUMNS
        # =================================================

        session_extra = (
            st.session_state.get(
                "daily_extra_columns",
                []
            )
        )


        for col in session_extra:

            if col not in daily_issues_df.columns:

                daily_issues_df[col] = ""


        final_extra_columns = [
            col
            for col in daily_issues_df.columns
            if col not in required_daily_columns
        ]


        daily_issues_df = (
            daily_issues_df[
                required_daily_columns
                + final_extra_columns
            ]
        )


        # =================================================
        # EDITABLE TABLE
        # =================================================

        edited_daily_df = st.data_editor(

            daily_issues_df,

            use_container_width=True,

            hide_index=True,

            num_rows="dynamic",

            height=500,

            disabled=[],

            column_config={

                "Status":
                    st.column_config.SelectboxColumn(
                        "Status",
                        options=[
                            "Active",
                            "Closed"
                        ],
                        required=True
                    )
            },

            key="daily_issues_editor"
        )


        # =================================================
        # SAVE / CLOSE
        # =================================================

        save_col, close_col = st.columns(2)


        # =================================================
        # SAVE
        # =================================================

        with save_col:

            if st.button(
                "💾 Save Changes",
                type="primary",
                key="daily_issues_save",
                use_container_width=True
            ):

                try:

                    edited_daily_df = (
                        edited_daily_df
                        .fillna("")
                    )


                    success, message = (
                        save_daily_issues_to_github(
                            edited_daily_df
                        )
                    )


                    if success:

                        st.success(
                            "✅ Daily Issues saved "
                            "successfully to GitHub."
                        )


                        st.session_state[
                            "daily_issues_edit_mode"
                        ] = False


                        if (
                            "daily_issues_editor"
                            in st.session_state
                        ):

                            del st.session_state[
                                "daily_issues_editor"
                            ]


                        st.rerun()


                    else:

                        st.error(
                            f"❌ Daily Issues save failed: "
                            f"{message}"
                        )


                except Exception as e:

                    st.error(
                        f"❌ Save error: {e}"
                    )


        # =================================================
        # CLOSE
        # =================================================

        with close_col:

            if st.button(
                "❌ Close Editor",
                key="daily_issues_close",
                use_container_width=True
            ):

                st.session_state[
                    "daily_issues_edit_mode"
                ] = False


                if (
                    "daily_issues_editor"
                    in st.session_state
                ):

                    del st.session_state[
                        "daily_issues_editor"
                    ]


                st.rerun()


# =====================================================
# ANALYTICS
# Delivery-project insights (BAU charts now live on the BAU page)
# =====================================================

elif page == "Analytics":

    import html as html_lib

    # ==========================================
    # DATA
    # ==========================================

    status_upper = (
        df["Status"]
        .astype(str)
        .str.strip()
        .str.upper()
    )

    analytics_source_df = df[status_upper != "BAU"].copy()

    bau_project_count = int((status_upper == "BAU").sum())

    # ==========================================
    # HEADER
    # ==========================================

    render_header(
        "SMARTPAY ANALYTICS",
        "📊 Analytics Dashboard",
        "SmartPay Project Insights & Team Performance",
        "ANALYTICS & INSIGHTS"
    )

    # ==========================================
    # KPI NUMBERS
    # ==========================================

    total_projects = len(df)
    live_projects = int((status_upper == "LIVE").sum())
    uat_projects = int((status_upper == "UAT").sum())
    team_members = int(df["Allocation"].nunique())

    live_percent = (
        round((live_projects / total_projects) * 100, 1)
        if total_projects else 0
    )

    uat_percent = (
        round((uat_projects / total_projects) * 100, 1)
        if total_projects else 0
    )

    # ==========================================
    # CSS
    # ==========================================

    st.markdown("""
    <style>

    .an-title {
        color:#006747;
        font-size:21px;
        font-weight:750;
        margin:6px 0 2px;
        overflow-wrap:anywhere;
    }

    .an-note {
        color:#64748B;
        font-size:12.5px;
        margin-bottom:6px;
    }

    .an-kpi-grid {
        display:grid;
        grid-template-columns:repeat(4, minmax(0, 1fr));
        gap:12px;
        margin-bottom:6px;
    }

    .an-kpi {
        box-sizing:border-box;
        min-height:104px;
        display:flex;
        flex-direction:column;
        justify-content:center;
        align-items:center;
        text-align:center;
        padding:12px 8px;
        background:#FFFFFF;
        border:1px solid #E5E7EB;
        border-top:5px solid #006747;
        border-radius:14px;
        box-shadow:0 5px 14px rgba(0,0,0,.06);
    }

    .an-kpi-title {
        color:#6B7280;
        font-size:12px;
        font-weight:700;
        line-height:1.2;
    }

    .an-kpi-value {
        color:#006747;
        font-size:30px;
        font-weight:800;
        line-height:1.05;
        margin-top:6px;
    }

    .an-kpi-sub {
        color:#9CA3AF;
        font-size:11px;
        margin-top:4px;
        line-height:1.2;
    }

    [class*="st-key-an_panel"] {
        background:#FFFFFF;
        border:1px solid #DDE5E1;
        border-radius:16px;
        padding:12px 14px 6px;
        box-shadow:0 5px 16px rgba(0,103,71,.06);
        margin-bottom:6px;
    }

    .an-card-grid {
        display:grid;
        grid-template-columns:repeat(auto-fill, minmax(260px, 1fr));
        gap:10px;
    }

    .an-project-card {
        box-sizing:border-box;
        background:#FFFFFF;
        border:1px solid #DDE5E1;
        border-radius:14px;
        padding:12px 14px;
        box-shadow:0 4px 12px rgba(0,103,71,.06);
    }

    .an-project-head {
        display:flex;
        justify-content:space-between;
        align-items:flex-start;
        gap:10px;
        margin-bottom:9px;
    }

    .an-project-name {
        color:#006747;
        font-size:14px;
        font-weight:750;
        line-height:1.3;
        flex:1;
        min-width:0;
        overflow-wrap:anywhere;
    }

    .an-pill {
        padding:4px 9px;
        border-radius:14px;
        font-size:9px;
        font-weight:800;
        white-space:nowrap;
        flex-shrink:0;
    }

    .an-progress-track {
        width:100%;
        height:6px;
        background:#E5E7EB;
        border-radius:10px;
        overflow:hidden;
    }

    .an-progress-bar {
        height:100%;
        background:linear-gradient(90deg,#013D2B,#006747,#008A5A);
        border-radius:10px;
    }

    .an-steps {
        display:flex;
        justify-content:space-between;
        margin-top:9px;
    }

    .an-step {
        flex:1;
        text-align:center;
        min-width:0;
    }

    .an-dot {
        width:8px;
        height:8px;
        border-radius:50%;
        margin:auto;
    }

    .an-step-label {
        margin-top:4px;
        font-size:8px;
        font-weight:700;
        white-space:nowrap;
    }

    @media (max-width:700px) {
        .an-kpi-grid { grid-template-columns:repeat(2, minmax(0, 1fr)); gap:10px; }
        .an-kpi { min-height:92px; }
        .an-kpi-value { font-size:26px; }
        .an-title { font-size:18px; }
        [class*="st-key-an_panel"] { padding:10px 8px 4px; }
        .an-card-grid { grid-template-columns:1fr; }
    }

    </style>
    """, unsafe_allow_html=True)

    # ==========================================
    # KPI CARDS
    # ==========================================

    def an_kpi(title, value, sub, color):
        return (
            f'<div class="an-kpi" style="border-top-color:{color};">'
            f'<div class="an-kpi-title">{html_lib.escape(str(title))}</div>'
            f'<div class="an-kpi-value" style="color:{color};">'
            f'{html_lib.escape(str(value))}</div>'
            f'<div class="an-kpi-sub">{html_lib.escape(str(sub))}</div>'
            f'</div>'
        )

    st.html(
        '<div class="an-kpi-grid">'
        + an_kpi(
            "Total Projects",
            total_projects,
            f"{total_projects - bau_project_count} delivery • "
            f"{bau_project_count} BAU",
            "#006747"
        )
        + an_kpi(
            "Live %",
            f"{live_percent}%",
            f"{live_projects} live project(s)",
            "#008A5A"
        )
        + an_kpi(
            "UAT %",
            f"{uat_percent}%",
            f"{uat_projects} in UAT",
            "#20A464"
        )
        + an_kpi(
            "Team Members",
            team_members,
            "with allocated projects",
            "#4CAF7A"
        )
        + '</div>'
    )

    # ==========================================
    # FILTERS
    # ==========================================

    st.markdown(
        '<div class="an-title">🎯 Analytics Filters</div>',
        unsafe_allow_html=True
    )

    f1, f2 = st.columns(2)

    with f1:
        selected_allocation = st.selectbox(
            "👤 Team Member",
            ["All"] + sorted(
                analytics_source_df["Allocation"].dropna().unique()
            ),
            key="an_member_filter"
        )

    with f2:
        selected_status = st.selectbox(
            "📌 Status",
            ["All"] + sorted(
                analytics_source_df["Status"].dropna().unique()
            ),
            key="an_status_filter"
        )

    analytics_df = analytics_source_df.copy()

    if selected_allocation != "All":
        analytics_df = analytics_df[
            analytics_df["Allocation"] == selected_allocation
        ]

    if selected_status != "All":
        analytics_df = analytics_df[
            analytics_df["Status"] == selected_status
        ]

    analytics_df["Status"] = (
        analytics_df["Status"]
        .astype(str)
        .str.upper()
        .str.strip()
    )

    # ==========================================
    # THEME
    # ==========================================

    status_order = [
        "LIVE",
        "UAT",
        "IS REVIEW",
        "CMC",
        "UNDER SCOPING"
    ]

    color_map = {
        "LIVE": "#006747",
        "UAT": "#008A5A",
        "IS REVIEW": "#20A464",
        "CMC": "#4CAF7A",
        "UNDER SCOPING": "#8BC9A8"
    }

    green_scale = [
        "#D1FAE5", "#8BC9A8", "#4CAF7A",
        "#20A464", "#008A5A", "#006747"
    ]

    chart_config = {"displayModeBar": False}

    def an_style(fig, height, legend=False):
        fig.update_layout(
            height=height,
            template="plotly_white",
            plot_bgcolor="white",
            paper_bgcolor="white",
            coloraxis_showscale=False,
            showlegend=legend,
            font=dict(color="#111827", size=11),
            margin=dict(l=10, r=14, t=10, b=10)
        )
        return fig

    # ==========================================
    # ROW 1: PROJECT STATUS + TEAM PERFORMANCE
    # ==========================================

    row1_left, row1_right = st.columns(2)

    with row1_left:
        with st.container(key="an_panel_status"):

            st.markdown(
                '<div class="an-title">📈 Project Status</div>',
                unsafe_allow_html=True
            )

            status_count = (
                analytics_df["Status"]
                .value_counts()
                .reindex(status_order, fill_value=0)
                .reset_index()
            )

            status_count.columns = ["Status", "Projects"]

            fig_status = px.bar(
                status_count,
                x="Status",
                y="Projects",
                text="Projects",
                color="Status",
                color_discrete_map=color_map
            )

            an_style(fig_status, 340)

            fig_status.update_xaxes(
                title="",
                showgrid=False,
                zeroline=False,
                tickfont=dict(color="#374151", size=10)
            )

            fig_status.update_yaxes(
                title="Projects",
                title_font=dict(color="#006747", size=11),
                gridcolor="#DDE5E1",
                zeroline=False,
                tickfont=dict(color="#374151", size=10)
            )

            fig_status.update_traces(
                textposition="outside",
                textfont=dict(color="#006747", size=11),
                marker_line_width=0,
                cliponaxis=False
            )

            st.plotly_chart(
                fig_status,
                width="stretch",
                config=chart_config
            )

    with row1_right:
        with st.container(key="an_panel_team"):

            st.markdown(
                '<div class="an-title">👥 Team Performance</div>',
                unsafe_allow_html=True
            )

            allocation_count = (
                analytics_df["Allocation"]
                .value_counts()
                .reset_index()
            )

            allocation_count.columns = ["Allocation", "Projects"]

            allocation_count = allocation_count.sort_values(
                "Projects",
                ascending=True
            )

            fig_team = px.bar(
                allocation_count,
                x="Projects",
                y="Allocation",
                orientation="h",
                text="Projects",
                color="Projects",
                color_continuous_scale=green_scale
            )

            an_style(
                fig_team,
                max(340, 34 * len(allocation_count) + 70)
            )

            fig_team.update_xaxes(
                title="Projects",
                title_font=dict(color="#006747", size=11),
                gridcolor="#DDE5E1",
                zeroline=False,
                tickfont=dict(color="#374151", size=10)
            )

            fig_team.update_yaxes(
                title="",
                showgrid=False,
                tickfont=dict(color="#374151", size=10),
                automargin=True
            )

            fig_team.update_traces(
                textposition="outside",
                textfont=dict(color="#006747", size=11),
                marker_line_width=0,
                cliponaxis=False
            )

            st.plotly_chart(
                fig_team,
                width="stretch",
                config=chart_config
            )

    # ==========================================
    # ROW 2: STATUS BY MEMBER + CATEGORY MIX
    # ==========================================

    has_category_chart = (
        "Category" in analytics_df.columns
        and analytics_df["Category"]
        .fillna("")
        .astype(str)
        .str.strip()
        .ne("")
        .any()
    )

    if has_category_chart:
        row2_left, row2_right = st.columns([3, 2])
    else:
        row2_left = st.container()
        row2_right = None

    with row2_left:
        with st.container(key="an_panel_stacked"):

            st.markdown(
                '<div class="an-title">🧩 Status by Team Member</div>',
                unsafe_allow_html=True
            )

            stacked = (
                analytics_df
                .groupby(["Allocation", "Status"])
                .size()
                .reset_index(name="Projects")
            )

            if stacked.empty:
                st.info("No projects match the selected filters.")

            else:
                member_order = (
                    stacked.groupby("Allocation")["Projects"]
                    .sum()
                    .sort_values(ascending=True)
                    .index
                    .tolist()
                )

                fig_stacked = px.bar(
                    stacked,
                    x="Projects",
                    y="Allocation",
                    color="Status",
                    orientation="h",
                    text="Projects",
                    color_discrete_map=color_map,
                    category_orders={
                        "Allocation": member_order,
                        "Status": status_order
                    }
                )

                an_style(
                    fig_stacked,
                    max(320, 34 * len(member_order) + 110),
                    legend=True
                )

                fig_stacked.update_layout(
                    barmode="stack",
                    legend=dict(
                        orientation="h",
                        yanchor="bottom",
                        y=1.0,
                        xanchor="left",
                        x=0,
                        font=dict(color="#374151", size=10),
                        title_text=""
                    )
                )

                fig_stacked.update_xaxes(
                    title="Projects",
                    title_font=dict(color="#006747", size=11),
                    gridcolor="#DDE5E1",
                    zeroline=False,
                    tickfont=dict(color="#374151", size=10)
                )

                fig_stacked.update_yaxes(
                    title="",
                    showgrid=False,
                    tickfont=dict(color="#374151", size=10),
                    automargin=True
                )

                fig_stacked.update_traces(
                    textfont=dict(color="white", size=10),
                    marker_line_width=0
                )

                st.plotly_chart(
                    fig_stacked,
                    width="stretch",
                    config=chart_config
                )

    if row2_right is not None:
        with row2_right:
            with st.container(key="an_panel_category"):

                st.markdown(
                    '<div class="an-title">📂 Category Mix</div>',
                    unsafe_allow_html=True
                )

                category_count = (
                    analytics_df["Category"]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                    .replace("", pd.NA)
                    .dropna()
                    .value_counts()
                    .reset_index()
                )

                category_count.columns = ["Category", "Projects"]

                if category_count.empty:
                    st.info("No category data for these filters.")

                else:
                    fig_category = px.pie(
                        category_count,
                        names="Category",
                        values="Projects",
                        hole=0.55,
                        color_discrete_sequence=[
                            "#006747", "#20A464", "#4CAF7A",
                            "#8BC9A8", "#F59E0B", "#8E24AA", "#DC2626"
                        ]
                    )

                    an_style(fig_category, 340, legend=True)

                    fig_category.update_layout(
                        legend=dict(
                            orientation="h",
                            yanchor="top",
                            y=-0.02,
                            font=dict(color="#374151", size=10)
                        )
                    )

                    fig_category.update_traces(
                        textfont=dict(color="white", size=11),
                        marker_line=dict(color="white", width=2)
                    )

                    st.plotly_chart(
                        fig_category,
                        width="stretch",
                        config=chart_config
                    )

    # ==========================================
    # PERSON ANALYTICS
    # ==========================================

    if selected_allocation != "All":

        person_df = analytics_df[
            analytics_df["Allocation"] == selected_allocation
        ].copy()

        st.markdown(
            f'<div class="an-title">🥧 {html_lib.escape(str(selected_allocation))}</div>',
            unsafe_allow_html=True
        )

        person_status = (
            person_df["Status"]
            .value_counts()
            .reindex(status_order, fill_value=0)
            .reset_index()
        )

        person_status.columns = ["Status", "Projects"]

        pie_col, progress_col = st.columns([1, 1.6])

        with pie_col:
            with st.container(key="an_panel_person"):

                fig_person = px.pie(
                    person_status,
                    names="Status",
                    values="Projects",
                    hole=0.55,
                    color="Status",
                    color_discrete_map=color_map
                )

                an_style(fig_person, 330, legend=True)

                fig_person.update_layout(
                    legend=dict(
                        orientation="h",
                        yanchor="top",
                        y=-0.02,
                        font=dict(color="#374151", size=10)
                    )
                )

                fig_person.update_traces(
                    textfont=dict(color="white", size=11),
                    marker_line=dict(color="white", width=2)
                )

                st.plotly_chart(
                    fig_person,
                    width="stretch",
                    config=chart_config
                )

        with progress_col:

            st.markdown(
                '<div class="an-title">📊 Project Status Progress</div>',
                unsafe_allow_html=True
            )

            status_stages = ["SCOPING", "UAT", "IS REVIEW", "CMC", "LIVE"]

            status_progress = {
                "SCOPING": 1,
                "UNDER SCOPING": 1,
                "UAT": 2,
                "IS REVIEW": 3,
                "CMC": 4,
                "LIVE": 5
            }

            status_colors = {
                "LIVE": ("#DCFCE7", "#166534"),
                "UAT": ("#D1FAE5", "#006747"),
                "CMC": ("#B7E4C7", "#087443"),
                "IS REVIEW": ("#C6F6D5", "#15803D"),
                "SCOPING": ("#E8F5E9", "#2E7D5B"),
                "UNDER SCOPING": ("#E8F5E9", "#2E7D5B")
            }

            project_df = person_df[
                person_df["Status"] != "BAU"
            ].copy()

            if project_df.empty:
                st.info("No delivery projects for this member.")

            else:
                cards_html = '<div class="an-card-grid">'

                for _, row in project_df.iterrows():

                    project_name = html_lib.escape(
                        str(row["Mandate"]).strip()
                    )

                    current_status = str(row["Status"]).strip().upper()
                    current_stage = status_progress.get(current_status, 1)
                    progress_percent = int((current_stage / 5) * 100)

                    pill_bg, pill_color = status_colors.get(
                        current_status,
                        ("#F3F4F6", "#374151")
                    )

                    steps_html = ""

                    for number, stage in enumerate(status_stages, start=1):
                        reached = number <= current_stage

                        steps_html += (
                            f'<div class="an-step">'
                            f'<div class="an-dot" style="background:'
                            f'{"#006747" if reached else "#D1D5DB"};"></div>'
                            f'<div class="an-step-label" style="color:'
                            f'{"#006747" if reached else "#9CA3AF"};">'
                            f'{stage}</div></div>'
                        )

                    cards_html += (
                        f'<div class="an-project-card">'
                        f'<div class="an-project-head">'
                        f'<div class="an-project-name">📁 {project_name}</div>'
                        f'<div class="an-pill" style="background:{pill_bg};'
                        f'color:{pill_color};">'
                        f'{html_lib.escape(current_status)}</div>'
                        f'</div>'
                        f'<div class="an-progress-track">'
                        f'<div class="an-progress-bar" '
                        f'style="width:{progress_percent}%;"></div></div>'
                        f'<div class="an-steps">{steps_html}</div>'
                        f'</div>'
                    )

                cards_html += '</div>'

                st.html(cards_html)

        # ---- project details table -------------------------
        st.markdown(
            '<div class="an-title">📋 Project Details</div>',
            unsafe_allow_html=True
        )

        display_person_df = person_df.copy()

        for col in list(dict.fromkeys(
            ["Date", "Live Date",
             *sp_find_date_columns(display_person_df.columns).values()]
        )):

            if col in display_person_df.columns:

                original = display_person_df[col].copy()

                parsed = sp_to_dt(original)

                formatted = parsed.dt.strftime("%Y-%m-%d")

                # Keep text values such as BAU
                display_person_df[col] = formatted.where(
                    parsed.notna(),
                    original.astype(str)
                )

                display_person_df[col] = (
                    display_person_df[col]
                    .replace(["nan", "NaT", "", "None"], "TBD")
                    .fillna("TBD")
                )

        st.dataframe(
            display_person_df,
            width="stretch",
            hide_index=True
        )


## =====================================================
# PROJECT TIMELINE
# =====================================================

elif page == "Project Timeline":

    # ==========================================
    # TIMELINE DATA
    # ==========================================

    timeline_df = df[
        df["Status"]
        .astype(str)
        .str.strip()
        .str.upper()
        != "BAU"
    ].copy()

    # ==========================================
    # HEADER
    # ==========================================

    render_header('SMARTPAY PROJECT MANAGEMENT', '📅 Project Timeline', 'Track the current progress of SmartPay projects across every delivery stage.', 'PROJECT TIMELINE')
    # ==========================================
    # LEGEND
    # ==========================================

    st.html("""
    <div style="background:#FFFFFF;border-radius:12px;padding:8px 12px;border:1px solid #DDE5E1;box-shadow:0 4px 12px rgba(0,103,71,.06);margin-bottom:7px;font-family:Segoe UI,Arial,sans-serif;">
    <div style="color:#006747;font-size:13px;font-weight:700;margin-bottom:5px;">Timeline Status</div>
    <div style="display:flex;align-items:center;gap:18px;flex-wrap:wrap;font-size:11px;font-weight:600;">
    <div><span style="display:inline-block;width:9px;height:9px;background:#16A34A;border-radius:50%;margin-right:5px;"></span><span style="color:#374151;">Completed</span></div>
    <div><span style="display:inline-block;width:9px;height:9px;background:#F59E0B;border-radius:50%;margin-right:5px;"></span><span style="color:#374151;">Current Stage</span></div>
    <div><span style="display:inline-block;width:9px;height:9px;background:#D1D5DB;border-radius:50%;margin-right:5px;"></span><span style="color:#374151;">Pending</span></div>
    </div>
    </div>
    """)


    # ==========================================
    # SEARCH
    # ==========================================

    st.html("""
    <div style="color:#006747;font-size:22px;font-weight:700;margin-top:2px;margin-bottom:3px;font-family:Segoe UI,Arial,sans-serif;">
    🔎 Find Project Timeline
    </div>
    """)


    search_type = st.radio(
        "Search By",
        ["Project", "Team Member"],
        horizontal=True,
        label_visibility="visible"
    )


    st.markdown(
        "<div style='height:1px;'></div>",
        unsafe_allow_html=True
    )


    if search_type == "Project":

        selected = st.selectbox(
            "Select Project",
            ["All Projects"] + sorted(
                timeline_df["Mandate"]
                .dropna()
                .astype(str)
                .unique()
            ),
            key="timeline_project_select"
        )

    else:

        selected = st.selectbox(
            "Select Team Member",
            ["All Members"] + sorted(
                timeline_df["Allocation"]
                .dropna()
                .astype(str)
                .unique()
            ),
            key="timeline_member_select"
        )


    # ==========================================
    # STAGES
    # ==========================================

    stages = [
        "SCOPING",
        "DEVELOPMENT",
        "UAT",
        "IS REVIEW",
        "CMC",
        "LIVE"
    ]
    # ==========================================
    # TIMELINE FUNCTION - ONE BOX PER PROJECT
    # ==========================================

    def show_timeline(project):

        current = str(
            project["Status"]
        ).upper().strip()


        # ==========================================
        # STATUS MAPPING
        # ==========================================

        if current in [
            "SIT",
            "UNDER DEVELOPMENT",
            "DEVELOPMENT"
        ]:
            current = "DEVELOPMENT"

        elif current in [
            "UNDER SCOPING",
            "SCOPING"
        ]:
            current = "SCOPING"

        elif current not in stages:
            current = "SCOPING"


        current_index = stages.index(current)


        # ==========================================
        # PROJECT BOX
        # ==========================================

        project_html = f"""
    <div style="background:#FFFFFF;border:1px solid #D5E3DD;border-radius:14px;padding:10px;margin-bottom:8px;box-shadow:0 4px 12px rgba(0,103,71,.07);font-family:Segoe UI,Arial,sans-serif;">

    <div style="color:#6B7280;font-size:9px;font-weight:600;letter-spacing:1px;margin-bottom:2px;">
    PROJECT TIMELINE
    </div>

    <div style="color:#006747;font-size:16px;font-weight:750;line-height:1.25;word-break:break-word;margin-bottom:7px;">
    📌 {project["Mandate"]}
    </div>


    <!-- TIMELINE -->

    <div style="background:#F9FBFD;border:1px solid #E5E7EB;border-radius:11px;padding:10px 8px;overflow-x:auto;margin-bottom:7px;">

    <div style="display:flex;align-items:flex-start;min-width:580px;">
    """


        # ==========================================
        # TIMELINE STAGES
        # ==========================================

        for i, stage in enumerate(stages):

            if i < current_index:
                color = "#16A34A"
                symbol = "✓"

            elif i == current_index:
                color = "#F59E0B"
                symbol = "●"

            else:
                color = "#D1D5DB"
                symbol = "○"


            connector = ""

            if i < len(stages) - 1:

                if i < current_index:
                    line_color = "#16A34A"
                else:
                    line_color = "#D1D5DB"


                connector = f"""
    <div style="flex:1;height:3px;background:{line_color};margin-top:13px;"></div>
    """


            project_html += f"""
    <div style="width:74px;text-align:center;flex-shrink:0;">

    <div style="width:26px;height:26px;border-radius:50%;background:{color};color:white;margin:auto;line-height:26px;font-size:12px;font-weight:700;box-shadow:0 3px 7px rgba(0,0,0,.10);">
    {symbol}
    </div>

    <div style="margin-top:4px;color:#374151;font-size:9px;font-weight:700;white-space:nowrap;">
    {stage}
    </div>

    </div>

    {connector}
    """


        # ==========================================
        # PROJECT INFORMATION
        # ==========================================

        project_html += f"""
    </div>
    </div>


    <div style="display:flex;gap:7px;width:100%;">

    <div style="flex:1;background:#F9FBFD;border:1px solid #E5E7EB;border-radius:9px;padding:7px 9px;min-height:50px;">

    <div style="color:#6B7280;font-size:8px;font-weight:600;">
    PROJECT
    </div>

    <div style="color:#111827;font-size:11px;font-weight:700;line-height:1.2;margin-top:3px;">
    {project["Mandate"]}
    </div>

    </div>


    <div style="flex:1;background:#F9FBFD;border:1px solid #E5E7EB;border-radius:9px;padding:7px 9px;min-height:50px;">

    <div style="color:#6B7280;font-size:8px;font-weight:600;">
    OWNER
    </div>

    <div style="color:#006747;font-size:11px;font-weight:700;margin-top:3px;">
    {project["Allocation"]}
    </div>

    </div>


    <div style="flex:1;background:#F9FBFD;border:1px solid #E5E7EB;border-radius:9px;padding:7px 9px;min-height:50px;">

    <div style="color:#92400E;font-size:8px;font-weight:600;">
    CURRENT STAGE
    </div>

    <div style="color:#F59E0B;font-size:11px;font-weight:700;margin-top:3px;">
    {current}
    </div>

    </div>

    </div>

    </div>
    """


        st.html(project_html)


    # ==========================================
    # DISPLAY PROJECTS
    # ==========================================

    if search_type == "Project":

        if selected == "All Projects":

            for _, project in timeline_df.iterrows():
                show_timeline(project)

        else:

            selected_project = timeline_df[
                timeline_df["Mandate"].astype(str)
                == selected
            ]

            if not selected_project.empty:
                show_timeline(
                    selected_project.iloc[0]
                )


    else:

        if selected == "All Members":

            for _, project in timeline_df.iterrows():
                show_timeline(project)

        else:

            member_df = timeline_df[
                timeline_df["Allocation"].astype(str)
                == selected
            ]

            st.success(
                f"{selected} is handling "
                f"{len(member_df)} project(s)."
            )

            for _, project in member_df.iterrows():
                show_timeline(project)
# # =====================================================
# # TEAM PERFORMANCE
# # =====================================================

# elif page == "Team Performance":

#     # ==========================================
#     # HEADER
#     # ==========================================

#     st.html("""
#     <div style="
#         background:linear-gradient(180deg,#ffffff,#f8fbff);
#         border-radius:24px;
#         padding:28px;
#         border:1px solid #E5E7EB;
#         box-shadow:0 14px 35px rgba(0,0,0,.10);
#         margin-bottom:20px;
#         font-family:Segoe UI,Arial,sans-serif;">

#         <div style="
#             color:#006747;
#             font-size:14px;
#             font-weight:700;
#             letter-spacing:2px;
#             margin-bottom:8px;">
#             SMARTPAY PROJECT MANAGEMENT
#         </div>

#         <div style="
#             color:#006747;
#             font-size:40px;
#             font-weight:700;">
#             Team Performance
#         </div>

#         <div style="
#             color:#6B7280;
#             font-size:17px;
#             margin-top:10px;">
#             Monitor team workload, project distribution and delivery progress.
#         </div>

#     </div>
#     """)

#     st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)


#     # ==========================================
#     # TEAM MEMBER FILTER
#     # ==========================================

#     st.markdown("""
#     <h2 style="
#         color:#006747;
#         font-size:28px;
#         margin-bottom:12px;">
#         👤 Team Member
#     </h2>
#     """, unsafe_allow_html=True)

#     member = st.selectbox(
#         "Select Team Member",
#         ["All"] + sorted(
#             df["Allocation"]
#             .dropna()
#             .astype(str)
#             .unique()
#         )
#     )

#     team_df = df.copy()

#     if member != "All":
#         team_df = team_df[
#             team_df["Allocation"].astype(str) == member
#         ]


#     # ==========================================
#     # CLEAN STATUS
#     # ==========================================

#     team_df["Status_Clean"] = (
#         team_df["Status"]
#         .astype(str)
#         .str.upper()
#         .str.strip()
#         .replace({
#             "SIT": "UNDER DEVELOPMENT",
#             "DEVELOPMENT": "UNDER DEVELOPMENT",
#             "SCOPING": "UNDER SCOPING",
#             "IS  REVIEW": "IS REVIEW"
#         })
#     )

#     status = team_df["Status_Clean"]


#     # ==========================================
#     # KPI VALUES
#     # ==========================================

#     total = len(team_df)
#     live = len(team_df[status == "LIVE"])
#     uat = len(team_df[status == "UAT"])
#     development = len(team_df[status == "UNDER DEVELOPMENT"])
#     review = len(team_df[status == "IS REVIEW"])
#     cmc = len(team_df[status == "CMC"])
#     scoping = len(team_df[status == "UNDER SCOPING"])


#     # ==========================
#     # KPI CARDS
#     # ==========================

#     k1, k2, k3, k4, k5, k6, k7 = st.columns(7)

#     with k1:
#         st.metric("Total", total)

#     with k2:
#         st.metric("Live", live)

#     with k3:
#         st.metric("UAT", uat)

#     with k4:
#         st.metric("Development", development)

#     with k5:
#         st.metric("IS Review", review)

#     with k6:
#         st.metric("CMC", cmc)

#     with k7:
#         st.metric("Scoping", scoping)

#     st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

#     # ==========================================
#     # PROJECT STATUS DISTRIBUTION
#     # ==========================================

#     st.markdown("""
#     <h2 style="
#         color:#006747;
#         font-size:30px;">
#         📊 Project Status Distribution
#     </h2>
#     """, unsafe_allow_html=True)


#     status_order = [
#         "LIVE",
#         "UAT",
#         "UNDER DEVELOPMENT",
#         "IS REVIEW",
#         "CMC",
#         "UNDER SCOPING"
#     ]


#     color_map = {
#         "LIVE": "#00C853",
#         "UAT": "#F9A825",
#         "UNDER DEVELOPMENT": "#FF9800",
#         "IS REVIEW": "#00ACC1",
#         "CMC": "#3949AB",
#         "UNDER SCOPING": "#8E24AA"
#     }


#     status_df = (
#         team_df["Status_Clean"]
#         .value_counts()
#         .reindex(status_order, fill_value=0)
#         .reset_index()
#     )

#     status_df.columns = [
#         "Status",
#         "Projects"
#     ]


#     fig1 = px.bar(
#         status_df,
#         x="Status",
#         y="Projects",
#         text="Projects",
#         color="Status",
#         color_discrete_map=color_map
#     )


#     # ==========================================
#     # CHART DESIGN + DARK MODE FIX
#     # ==========================================

#     fig1.update_layout(
#         height=500,

#         plot_bgcolor="white",
#         paper_bgcolor="white",

#         showlegend=False,

#         font=dict(
#             color="#111827",
#             family="Segoe UI, Arial"
#         ),

#         xaxis=dict(
#             title="",
#             tickangle=0,
#             tickfont=dict(
#                 size=11,
#                 color="#111827"
#             ),
#             automargin=True
#         ),

#         yaxis=dict(
#             title="Projects",
#             title_font=dict(
#                 color="#111827"
#             ),
#             tickfont=dict(
#                 color="#111827"
#             ),
#             gridcolor="#E5E7EB"
#         ),

#         margin=dict(
#             l=30,
#             r=30,
#             t=30,
#             b=100
#         )
#     )


#     fig1.update_traces(
#         textposition="outside",
#         textfont=dict(
#             color="#111827",
#             size=13
#         ),
#         marker_line_width=0
#     )


#     st.plotly_chart(
#         fig1,
#         width="stretch"
#     )


#     st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)


#     # ==========================================
#     # TEAM WORKLOAD
#     # ==========================================

#     if member == "All":

#         st.markdown("""
#         <h2 style="
#             color:#006747;
#             font-size:30px;">
#             👥 Team Workload
#         </h2>
#         """, unsafe_allow_html=True)


#         allocation_df = (
#             df["Allocation"]
#             .value_counts()
#             .reset_index()
#         )

#         allocation_df.columns = [
#             "Allocation",
#             "Projects"
#         ]


#         fig2 = px.bar(
#             allocation_df,
#             x="Allocation",
#             y="Projects",
#             text="Projects",
#             color="Projects",
#             color_continuous_scale="Greens"
#         )


#         fig2.update_layout(
#             height=500,
#             plot_bgcolor="white",
#             paper_bgcolor="white",

#             font=dict(
#                 color="#111827",
#                 family="Segoe UI, Arial"
#             ),

#             coloraxis_showscale=False,

#             xaxis=dict(
#                 title="",
#                 tickfont=dict(
#                     color="#111827"
#                 )
#             ),

#             yaxis=dict(
#                 title="Projects",
#                 title_font=dict(
#                     color="#111827"
#                 ),
#                 tickfont=dict(
#                     color="#111827"
#                 ),
#                 gridcolor="#E5E7EB"
#             ),

#             margin=dict(
#                 l=20,
#                 r=20,
#                 t=25,
#                 b=30
#             )
#         )


#         fig2.update_traces(
#             textposition="outside",
#             textfont=dict(
#                 color="#111827",
#                 size=13
#             ),
#             marker_line_width=0
#         )


#         st.plotly_chart(
#             fig2,
#             width="stretch"
#         )


#     else:

#         # ==========================================
#         # SELECTED MEMBER PROJECTS - VIP
#         # ==========================================

#         st.markdown(f"""
#         <h2 style="
#         color:#006747;
#         font-size:30px;
#         font-weight:700;
#         margin-top:25px;
#         margin-bottom:15px;">
#         📋 {member} — Project Portfolio
#         </h2>
#         """, unsafe_allow_html=True)


#         # ==========================================
#         # PREPARE MEMBER DATA
#         # ==========================================

#         member_display_df = team_df[
#             [
#                 "Mandate",
#                 "Status",
#                 "Allocation"
#             ]
#         ].copy()


#         # ==========================================
#         # STATUS BADGE
#         # ==========================================

#         def member_status_badge(status):

#             status = str(status).strip()
#             status_upper = status.upper()

#             if status_upper == "LIVE":
#                 css = "status-live"

#             elif status_upper == "UAT":
#                 css = "status-uat"

#             elif status_upper in [
#                 "DEVELOPMENT",
#                 "UNDER DEVELOPMENT",
#                 "SIT"
#             ]:
#                 css = "status-development"

#             elif status_upper == "IS REVIEW":
#                 css = "status-review"

#             elif status_upper == "CMC":
#                 css = "status-cmc"

#             elif status_upper in [
#                 "SCOPING",
#                 "UNDER SCOPING"
#             ]:
#                 css = "status-scoping"

#             else:
#                 css = "status-default"

#             return f'<span class="status-badge {css}">{status}</span>'


#         # ==========================================
#         # APPLY VIP FORMATTING
#         # ==========================================

#         member_display_df["Status"] = (
#             member_display_df["Status"]
#             .apply(member_status_badge)
#         )


#         member_display_df["Mandate"] = (
#             member_display_df["Mandate"]
#             .apply(
#                 lambda x:
#                 f'<span class="project-name">📁 {x}</span>'
#             )
#         )


#         # ==========================================
#         # CREATE VIP HTML TABLE
#         # ==========================================

#         member_table_html = member_display_df.to_html(
#             index=False,
#             escape=False,
#             classes="project-table"
#         )


#         st.markdown(
#             f"""
#             <div class="project-table-wrapper">
#                 {member_table_html}
#             </div>
#             """,
#             unsafe_allow_html=True
#         )


#         st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)


#     # ==========================================
#     # TOP WORKLOAD
#     # ==========================================

#     st.markdown("""
#     <h2 style="
#         color:#006747;
#         font-size:30px;">
#         🏆 Team Workload Leader
#     </h2>
#     """, unsafe_allow_html=True)


#     top = (
#         df["Allocation"]
#         .value_counts()
#         .reset_index()
#     )

#     top.columns = [
#         "Member",
#         "Projects"
#     ]


#     if not top.empty:

#         winner = top.iloc[0]


#         st.html(f"""
#         <div style="
#             background:linear-gradient(
#                 135deg,
#                 #ffffff,
#                 #f1f8f5
#             );
#             border-radius:22px;
#             padding:24px;
#             border:1px solid #D1FAE5;
#             border-left:7px solid #006747;
#             box-shadow:0 10px 28px rgba(0,0,0,.08);
#             font-family:Segoe UI,Arial,sans-serif;">

#             <div style="
#                 color:#6B7280;
#                 font-size:13px;
#                 font-weight:600;
#                 text-transform:uppercase;
#                 letter-spacing:1px;">
#                 Highest Project Workload
#             </div>

#             <div style="
#                 color:#006747;
#                 font-size:28px;
#                 font-weight:700;
#                 margin-top:8px;">
#                 🏆 {winner["Member"]}
#             </div>

#             <div style="
#                 color:#111827;
#                 font-size:17px;
#                 margin-top:5px;">
#                 Currently handling
#                 <b>{winner["Projects"]}</b>
#                 project(s)
#             </div>

#         </div>
#         """)
# # =====================================================
# # VOICE SEARCH
# # =====================================================

# elif page == "Voice Search":

#     # ==========================================
#     # VIP HEADER
#     # ==========================================

#     st.html("""
#     <div style="
#         background:linear-gradient(135deg,#ffffff,#f4fbf8);
#         border-radius:24px;
#         padding:30px;
#         border:1px solid #DDEBE5;
#         box-shadow:0 14px 35px rgba(0,0,0,.10);
#         margin-bottom:22px;
#         font-family:Segoe UI,Arial,sans-serif;">

#         <div style="
#             color:#006747;
#             font-size:14px;
#             font-weight:700;
#             letter-spacing:2px;
#             margin-bottom:8px;">
#             SMARTPAY INTELLIGENT SEARCH
#         </div>

#         <div style="
#             color:#006747;
#             font-size:40px;
#             font-weight:700;">
#             🎤 Voice Search
#         </div>

#         <div style="
#             color:#6B7280;
#             font-size:17px;
#             margin-top:10px;">
#             Find SmartPay projects instantly using your voice.
#         </div>

#     </div>
#     """)

#     # ==========================================
#     # HOW TO SEARCH
#     # ==========================================

#     st.html("""
#     <div style="
#         background:white;
#         border-radius:20px;
#         padding:22px;
#         border:1px solid #E5E7EB;
#         box-shadow:0 8px 22px rgba(0,0,0,.06);
#         margin-bottom:22px;">

#         <div style="
#             color:#006747;
#             font-size:18px;
#             font-weight:700;
#             margin-bottom:8px;">
#             🎙️ How to Search
#         </div>

#         <div style="
#             color:#4B5563;
#             font-size:15px;
#             line-height:1.7;">
#             Speak a <b>Project Name</b>, <b>Team Member</b>,
#             <b>Status</b>, <b>Category</b> or say
#             <b>"Show All Projects"</b>.
#         </div>

#     </div>
#     """)

#     # ==========================================
#     # VOICE COMMAND GUIDE
#     # ==========================================

#     st.markdown("""
#     <h2 style="
#         color:#006747;
#         font-size:28px;
#         margin-bottom:15px;">
#         💡 Voice Commands
#     </h2>
#     """, unsafe_allow_html=True)

#     vc1, vc2, vc3, vc4 = st.columns(4)

#     with vc1:

#         st.html("""
#         <div style="
#             background:#F0FDF4;
#             border:1px solid #BBF7D0;
#             border-radius:18px;
#             padding:20px;
#             min-height:125px;">

#             <div style="font-size:25px;">
#                 🟢
#             </div>

#             <div style="
#                 color:#166534;
#                 font-weight:700;
#                 margin-top:8px;">
#                 Live Projects
#             </div>

#             <div style="
#                 color:#6B7280;
#                 font-size:13px;
#                 margin-top:5px;">
#                 Say: <b>Live</b>
#             </div>

#         </div>
#         """)

#     with vc2:

#         st.html("""
#         <div style="
#             background:#FFFBEB;
#             border:1px solid #FDE68A;
#             border-radius:18px;
#             padding:20px;
#             min-height:125px;">

#             <div style="font-size:25px;">
#                 🟡
#             </div>

#             <div style="
#                 color:#92400E;
#                 font-weight:700;
#                 margin-top:8px;">
#                 UAT Projects
#             </div>

#             <div style="
#                 color:#6B7280;
#                 font-size:13px;
#                 margin-top:5px;">
#                 Say: <b>UAT</b>
#             </div>

#         </div>
#         """)

#     with vc3:

#         st.html("""
#         <div style="
#             background:#EFF6FF;
#             border:1px solid #BFDBFE;
#             border-radius:18px;
#             padding:20px;
#             min-height:125px;">

#             <div style="font-size:25px;">
#                 🔎
#             </div>

#             <div style="
#                 color:#1D4ED8;
#                 font-weight:700;
#                 margin-top:8px;">
#                 Project Search
#             </div>

#             <div style="
#                 color:#6B7280;
#                 font-size:13px;
#                 margin-top:5px;">
#                 Say the <b>project name</b>
#             </div>

#         </div>
#         """)

#     with vc4:

#         st.html("""
#         <div style="
#             background:#F5F3FF;
#             border:1px solid #DDD6FE;
#             border-radius:18px;
#             padding:20px;
#             min-height:125px;">

#             <div style="font-size:25px;">
#                 👥
#             </div>

#             <div style="
#                 color:#5B21B6;
#                 font-weight:700;
#                 margin-top:8px;">
#                 Team Search
#             </div>

#             <div style="
#                 color:#6B7280;
#                 font-size:13px;
#                 margin-top:5px;">
#                 Say the <b>team member</b>
#             </div>

#         </div>
#         """)

#     st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

#     # ==========================================
#     # MICROPHONE AREA
#     # ==========================================

#     st.html("""
#     <div style="
#         background:linear-gradient(135deg,#006747,#00875A);
#         border-radius:22px;
#         padding:25px;
#         text-align:center;
#         color:white;
#         box-shadow:0 12px 30px rgba(0,103,71,.20);
#         margin-bottom:20px;">

#         <div style="
#             font-size:42px;">
#             🎤
#         </div>

#         <div style="
#             font-size:22px;
#             font-weight:700;
#             margin-top:8px;">
#             Speak Your Command
#         </div>

#         <div style="
#             font-size:14px;
#             opacity:.9;
#             margin-top:6px;">
#             Use your microphone to search SmartPay projects
#         </div>

#     </div>
#     """)

#     # =====================================================
#     # ORIGINAL VOICE CODE — DO NOT CHANGE
#     # =====================================================

#     voice_text = listen()

#     st.write("Raw Voice :", repr(voice_text))

#     voice_text = normalize_voice(str(voice_text))

#     st.write("Normalized :", voice_text)

#     if voice_text:

#         voice_text = voice_text.lower().strip()

#         st.success(
#             f"🎤 You said: {voice_text}"
#         )

#         speak(
#             f"You said {voice_text}"
#         )

#         # =========================================
#         # SMART COMMANDS
#         # =========================================

#         if voice_text == "all":

#             result = df.copy()

#         elif voice_text == "live":

#             result = df[
#                 df["Status"]
#                 .astype(str)
#                 .str.lower() == "live"
#             ]

#         elif voice_text == "uat":

#             result = df[
#                 df["Status"]
#                 .astype(str)
#                 .str.lower() == "uat"
#             ]

#         elif voice_text == "sit":

#             result = df[
#                 df["Status"]
#                 .astype(str)
#                 .str.lower() == "sit"
#             ]

#         elif voice_text == "under development":

#             result = df[
#                 df["Status"]
#                 .astype(str)
#                 .str.lower() == "under development"
#             ]

#         else:

#             search_cols = [
#                 "Mandate",
#                 "Allocation",
#                 "Status",
#                 "Category",
#                 "Update"
#             ]

#             result = df[
#                 df.apply(
#                     lambda row: any(
#                         voice_text in str(
#                             row[col]
#                         ).lower()
#                         for col in search_cols
#                     ),
#                     axis=1
#                 )
#             ]

#             # =========================================
#             # FUZZY SEARCH
#             # =========================================

#             if result.empty:

#                 search_values = []

#                 for col in search_cols:

#                     search_values.extend(
#                         df[col]
#                         .dropna()
#                         .astype(str)
#                         .tolist()
#                     )

#                 match = process.extractOne(
#                     voice_text,
#                     search_values,
#                     scorer=fuzz.token_sort_ratio
#                 )

#                 if match and match[1] >= 70:

#                     matched = match[0].lower()

#                     result = df[
#                         df.apply(
#                             lambda row: any(
#                                 matched in str(
#                                     row[col]
#                                 ).lower()
#                                 for col in search_cols
#                             ),
#                             axis=1
#                         )
#                     ]

#         # =========================================
#         # RESULT
#         # =========================================

#         if result.empty:

#             st.error(
#                 "❌ No Project Found"
#             )

#             speak(
#                 "Sorry. No matching project found."
#             )

#         else:

#             st.success(
#                 f"✅ {len(result)} Project(s) Found"
#             )

#             st.metric(
#                 "Total Results",
#                 len(result)
#             )

#             # =========================================
#             # SINGLE RESULT
#             # =========================================

#             if len(result) == 1:

#                 first = result.iloc[0]

#                 status = str(
#                     first["Status"]
#                 ).upper()

#                 if status == "LIVE":

#                     badge = "#16A34A"

#                 elif status == "UAT":

#                     badge = "#F59E0B"

#                 elif status == "SIT":

#                     badge = "#2563EB"

#                 else:

#                     badge = "#6B7280"

#                 st.markdown(
#                     f"""
#                     <div style="
#                     background:white;
#                     border-radius:18px;
#                     padding:25px;
#                     border-left:8px solid {badge};
#                     box-shadow:0 8px 18px rgba(0,0,0,.08);
#                     margin-bottom:20px;">

#                     <h2 style="
#                     color:#006747;
#                     margin-top:0;">
#                     {first['Mandate']}
#                     </h2>

#                     <table style="
#                     width:100%;
#                     font-size:16px;">

#                     <tr>
#                     <td><b>Status</b></td>
#                     <td>{first['Status']}</td>
#                     </tr>

#                     <tr>
#                     <td><b>Owner</b></td>
#                     <td>{first['Allocation']}</td>
#                     </tr>

#                     <tr>
#                     <td><b>Category</b></td>
#                     <td>{first['Category']}</td>
#                     </tr>

#                     <tr>
#                     <td><b>Latest Update</b></td>
#                     <td>{first['Update']}</td>
#                     </tr>

#                     </table>

#                     </div>
#                     """,
#                     unsafe_allow_html=True
#                 )

#                 response = (
#                     f"{first['Mandate']} is currently "
#                     f"{first['Status']} and allocated to "
#                     f"{first['Allocation']}. "
#                     f"Latest update is "
#                     f"{first['Update']}."
#                 )

#             # =========================================
#             # MULTIPLE RESULTS
#             # =========================================

#             else:

#                 st.dataframe(
#                     result,
#                     use_container_width=True,
#                     hide_index=True
#                 )

#                 st.markdown(
#                     "### 📋 Projects Found"
#                 )

#                 c1, c2, c3 = st.columns(3)

#                 with c1:

#                     st.metric(
#                         "Projects",
#                         len(result)
#                     )

#                 with c2:

#                     st.metric(
#                         "Owners",
#                         result["Allocation"].nunique()
#                     )

#                 with c3:

#                     st.metric(
#                         "Live",
#                         len(
#                             result[
#                                 result["Status"]
#                                 .astype(str)
#                                 .str.upper() == "LIVE"
#                             ]
#                         )
#                     )

#                 for _, row in result.iterrows():

#                     st.markdown(
#                         f"""
#                         <div style="
#                         background:white;
#                         padding:18px;
#                         border-radius:15px;
#                         margin-bottom:12px;
#                         border:1px solid #E5E7EB;
#                         box-shadow:0 4px 10px rgba(0,0,0,.06);">

#                         <h4 style="
#                         color:#006747;
#                         margin:0;">
#                         {row['Mandate']}
#                         </h4>

#                         <p style="
#                         margin-top:8px;">

#                         <b>Owner:</b>
#                         {row['Allocation']}<br>

#                         <b>Status:</b>
#                         {row['Status']}<br>

#                         <b>Category:</b>
#                         {row['Category']}

#                         </p>

#                         </div>
#                         """,
#                         unsafe_allow_html=True
#                     )

#                 names = ", ".join(
#                     result["Mandate"]
#                     .astype(str)
#                     .tolist()
#                 )

#                 response = (
#                     f"{len(result)} projects found. "
#                     f"The projects are {names}."
#                 )

#             # =========================================
#             # VOICE RESPONSE
#             # =========================================

#             st.info(response)

#             speak(response)



# =====================================================
# SMARTPAY DATA
# Multi-image upload (GitHub storage) + gallery + zoom viewer
# =====================================================

elif page == "SmartPay Data":

    import re
    import html as html_lib
    from PIL import Image as PILImage, ImageOps

    render_header(
        "SMARTPAY",
        "SmartPay Data",
        "SmartPay Transaction Analytics Dashboard",
        "POWER BI"
    )

    # -------------------------------------------------
    # GITHUB CONFIGURATION
    # Images are stored in data/smartpay_data/ (many files).
    # The old single file data/smartpay_data.jpg is still shown
    # in the gallery, so nothing already saved is lost.
    # -------------------------------------------------
    GITHUB_REPO = "saadasif7/SmartPay-Project-Dashboard"
    GITHUB_BRANCH = "main"
    GITHUB_IMAGE_DIR = "data/smartpay_data"
    GITHUB_LEGACY_PATH = "data/smartpay_data.jpg"

    GITHUB_TOKEN = st.secrets.get("GITHUB_TOKEN", "")

    GITHUB_CONTENTS_URL = (
        f"https://api.github.com/repos/{GITHUB_REPO}/contents"
    )

    GITHUB_HEADERS = {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28"
    }

    MAX_FILES_PER_SAVE = 10
    MAX_IMAGE_BYTES = 900_000

    # -------------------------------------------------
    # SESSION STATE
    # -------------------------------------------------
    if "smartpay_uploader_n" not in st.session_state:
        st.session_state["smartpay_uploader_n"] = 0

    if "smartpay_flash" not in st.session_state:
        st.session_state["smartpay_flash"] = None

    # -------------------------------------------------
    # STYLING
    # -------------------------------------------------
    st.markdown("""
    <style>

    .sp-section-title {
        color: #006747;
        font-size: 22px;
        font-weight: 750;
        margin: 4px 0 2px;
    }

    .sp-section-note {
        color: #64748B;
        font-size: 13px;
        margin-bottom: 10px;
        line-height: 1.4;
    }

    .st-key-sp_upload_panel,
    .st-key-sp_viewer_panel {
        background: #FFFFFF;
        border: 1px solid #DDE5E1;
        border-radius: 16px;
        padding: 16px 18px;
        box-shadow: 0 6px 20px rgba(0,103,71,.07);
    }

    .st-key-sp_upload_panel div[data-testid="stFileUploader"] section {
        border: 2px dashed #8BC9A8;
        background: #F3FAF6;
        border-radius: 12px;
    }

    .st-key-sp_upload_panel div[data-testid="stFileUploader"] section:hover {
        border-color: #006747;
        background: #EAF5F0;
    }

    .sp-thumb-name {
        font-size: 12px;
        font-weight: 700;
        color: #1F2937;
        margin-top: 2px;
        overflow-wrap: anywhere;
    }

    .sp-thumb-meta {
        font-size: 11px;
        color: #64748B;
        margin-bottom: 8px;
    }

    .sp-current-title {
        color: #006747;
        font-weight: 750;
        font-size: 15px;
        overflow-wrap: anywhere;
        margin: 2px 0 8px;
    }

    .sp-current-meta {
        color: #64748B;
        font-size: 12px;
        font-weight: 500;
    }

    .st-key-sp_viewer_panel div[data-testid="stButton"] button {
        min-height: 40px !important;
    }

    @media (max-width: 700px) {
        .st-key-sp_upload_panel,
        .st-key-sp_viewer_panel {
            padding: 12px 10px;
            border-radius: 13px;
        }
        .sp-section-title { font-size: 19px; }
    }

    </style>
    """, unsafe_allow_html=True)

    # -------------------------------------------------
    # GITHUB HELPERS
    # -------------------------------------------------
    def sp_parse_name(name):
        """
        Saved names look like  20261018123500_01__Process-Flow.jpg
        Returns (batch, index, title, uploaded_at_text).
        """
        stem = os.path.splitext(name)[0]
        match = re.match(r"^(\d{14})_(\d{2})__(.+)$", stem)

        if not match:
            title = stem.replace("-", " ").replace("_", " ").strip()
            return 0, 0, title or name, ""

        batch, index, slug = match.groups()
        title = slug.replace("-", " ").replace("_", " ").strip()

        try:
            uploaded_at = datetime.strptime(
                batch, "%Y%m%d%H%M%S"
            ).strftime("%d %b %Y, %I:%M %p")
        except ValueError:
            uploaded_at = ""

        return int(batch), int(index), title or name, uploaded_at

    @st.cache_data(ttl=45, show_spinner=False)
    def sp_list_images(token, branch):
        headers = {
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github+json"
        }

        items = []

        response = requests.get(
            f"{GITHUB_CONTENTS_URL}/{GITHUB_IMAGE_DIR}",
            headers=headers,
            params={"ref": branch},
            timeout=30
        )

        if response.status_code == 200:
            for entry in response.json():
                name = str(entry.get("name", ""))

                if (
                    entry.get("type") == "file"
                    and name.lower().endswith((".jpg", ".jpeg", ".png"))
                ):
                    batch, index, title, uploaded_at = sp_parse_name(name)

                    items.append({
                        "path": entry["path"],
                        "sha": entry["sha"],
                        "size": int(entry.get("size", 0)),
                        "title": title,
                        "uploaded_at": uploaded_at,
                        "sort": (-batch, index)
                    })

        elif response.status_code != 404:
            response.raise_for_status()

        items.sort(key=lambda item: item["sort"])

        legacy = requests.get(
            f"{GITHUB_CONTENTS_URL}/{GITHUB_LEGACY_PATH}",
            headers=headers,
            params={"ref": branch},
            timeout=30
        )

        if legacy.status_code == 200:
            info = legacy.json()

            items.append({
                "path": info["path"],
                "sha": info["sha"],
                "size": int(info.get("size", 0)),
                "title": "SmartPay Dashboard (previous image)",
                "uploaded_at": "",
                "sort": (0, 0)
            })

        elif legacy.status_code != 404:
            legacy.raise_for_status()

        return items

    @st.cache_data(ttl=3600, max_entries=24, show_spinner=False)
    def sp_download_image(path, sha, token, branch):
        # `sha` is part of the cache key: a changed image = a new key.
        headers = {
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github.raw+json"
        }

        response = requests.get(
            f"{GITHUB_CONTENTS_URL}/{path}",
            headers=headers,
            params={"ref": branch},
            timeout=60
        )

        response.raise_for_status()
        return response.content

    def sp_current_sha(path):
        response = requests.get(
            f"{GITHUB_CONTENTS_URL}/{path}",
            headers=GITHUB_HEADERS,
            params={"ref": GITHUB_BRANCH},
            timeout=30
        )

        if response.status_code == 200:
            return response.json().get("sha")

        if response.status_code == 404:
            return None

        raise RuntimeError(
            f"GitHub {response.status_code}: {response.text[:200]}"
        )

    def sp_put(path, content, message, sha=None):
        payload = {
            "message": message,
            "content": base64.b64encode(content).decode("utf-8"),
            "branch": GITHUB_BRANCH
        }

        if sha:
            payload["sha"] = sha

        response = requests.put(
            f"{GITHUB_CONTENTS_URL}/{path}",
            headers=GITHUB_HEADERS,
            json=payload,
            timeout=90
        )

        if response.status_code not in (200, 201):
            raise RuntimeError(
                f"GitHub {response.status_code}: {response.text[:200]}"
            )

    def sp_delete(path, sha):
        response = requests.delete(
            f"{GITHUB_CONTENTS_URL}/{path}",
            headers=GITHUB_HEADERS,
            json={
                "message": "Delete SmartPay dashboard screenshot",
                "sha": sha,
                "branch": GITHUB_BRANCH
            },
            timeout=60
        )

        if response.status_code != 200:
            raise RuntimeError(
                f"GitHub {response.status_code}: {response.text[:200]}"
            )

    # -------------------------------------------------
    # IMAGE HELPERS
    # -------------------------------------------------
    def sp_prepare_image(raw_bytes):
        """Fix rotation, flatten transparency, compress to JPEG."""
        image = PILImage.open(io.BytesIO(raw_bytes))
        image = ImageOps.exif_transpose(image)

        if image.mode in ("RGBA", "LA", "P"):
            image = image.convert("RGBA")
            background = PILImage.new("RGB", image.size, (255, 255, 255))
            background.paste(image, mask=image.split()[-1])
            image = background
        else:
            image = image.convert("RGB")

        for max_side in (2400, 2000, 1600, 1280):
            work = image.copy()
            work.thumbnail((max_side, max_side))

            for quality in (90, 85, 80, 75, 70, 62):
                buffer = io.BytesIO()

                work.save(
                    buffer,
                    format="JPEG",
                    quality=quality,
                    optimize=True
                )

                data = buffer.getvalue()

                if len(data) < MAX_IMAGE_BYTES:
                    return data

        return None

    def sp_slug(filename):
        stem = os.path.splitext(filename)[0]
        slug = re.sub(r"[^A-Za-z0-9]+", "-", stem).strip("-")
        return (slug[:40] or "image")

    def sp_kb(size):
        return f"{size / 1024:.0f} KB" if size < 1_048_576 else f"{size / 1_048_576:.1f} MB"

    # -------------------------------------------------
    # CALLBACKS
    # -------------------------------------------------
    def sp_step(delta, paths):
        current = st.session_state.get("smartpay_selected_path")

        if current not in paths:
            return

        new_index = max(0, min(len(paths) - 1, paths.index(current) + delta))
        st.session_state["smartpay_selected_path"] = paths[new_index]

    def sp_select(path):
        st.session_state["smartpay_selected_path"] = path

    def sp_clear_uploader():
        st.session_state["smartpay_uploader_n"] += 1

    # -------------------------------------------------
    # INTERACTIVE IMAGE VIEWER
    # wheel / pinch zoom, drag, double-click, fit, full screen
    # -------------------------------------------------
    def render_smartpay_image_viewer(image_bytes, title):

        encoded_image = base64.b64encode(image_bytes).decode("utf-8")

        file_name = sp_slug(title) + ".jpg"

        viewer_html = r"""
        <!DOCTYPE html>
        <html>
        <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1">

        <style>
            * { box-sizing: border-box; }

            html, body {
                margin: 0;
                padding: 0;
                height: 100%;
                font-family: "Segoe UI", Arial, sans-serif;
                background: transparent;
            }

            #app {
                display: flex;
                flex-direction: column;
                height: 100%;
                border-radius: 14px;
                overflow: hidden;
                border: 1px solid #cbd5d0;
                background: #e7ece9;
            }

            #toolbar {
                display: flex;
                align-items: center;
                gap: 6px;
                padding: 8px 10px;
                background: linear-gradient(135deg, #013D2B, #006747, #008A5A);
                flex-wrap: wrap;
            }

            #title {
                flex: 1 1 140px;
                min-width: 0;
                color: #ffffff;
                font-size: 13px;
                font-weight: 700;
                white-space: nowrap;
                overflow: hidden;
                text-overflow: ellipsis;
            }

            .group {
                display: flex;
                align-items: center;
                gap: 5px;
                background: rgba(255,255,255,.12);
                border-radius: 10px;
                padding: 3px;
            }

            button.tool, a.tool {
                display: inline-flex;
                align-items: center;
                justify-content: center;
                gap: 5px;
                min-width: 34px;
                height: 32px;
                padding: 0 10px;
                border: none;
                border-radius: 8px;
                background: #ffffff;
                color: #004B34;
                font-size: 12.5px;
                font-weight: 700;
                cursor: pointer;
                text-decoration: none;
                font-family: inherit;
                white-space: nowrap;
            }

            button.tool:hover, a.tool:hover { background: #dcefe6; }
            button.tool:active, a.tool:active { transform: scale(.96); }

            #zoomRange {
                width: 110px;
                accent-color: #FFD700;
                cursor: pointer;
            }

            #zoomLabel {
                min-width: 48px;
                text-align: center;
                color: #ffffff;
                font-size: 12.5px;
                font-weight: 700;
            }

            #viewer {
                position: relative;
                flex: 1 1 auto;
                min-height: 260px;
                overflow: hidden;
                background:
                    linear-gradient(45deg, #dfe6e2 25%, transparent 25%) 0 0 / 22px 22px,
                    linear-gradient(-45deg, #dfe6e2 25%, transparent 25%) 0 0 / 22px 22px,
                    #e9eeeb;
                cursor: grab;
                touch-action: pan-y;
                user-select: none;
            }

            #viewer.zoomed { touch-action: none; }
            #viewer.dragging { cursor: grabbing; }

            #picture {
                position: absolute;
                left: 50%;
                top: 50%;
                display: block;
                max-width: none;
                max-height: none;
                width: auto;
                height: auto;
                transform-origin: center center;
                pointer-events: none;
                user-select: none;
                -webkit-user-drag: none;
                box-shadow: 0 8px 28px rgba(0,0,0,.25);
                background: #ffffff;
            }

            #hint {
                position: absolute;
                left: 50%;
                bottom: 12px;
                transform: translateX(-50%);
                max-width: 92%;
                padding: 6px 12px;
                border-radius: 20px;
                background: rgba(0,0,0,.62);
                color: #ffffff;
                font-size: 12px;
                pointer-events: none;
                transition: opacity .5s;
                text-align: center;
            }

            #app:fullscreen { border-radius: 0; border: none; }

            @media (max-width: 640px) {
                #toolbar { padding: 6px; gap: 5px; }
                .lbl { display: none; }
                button.tool, a.tool { min-width: 34px; padding: 0 8px; }
                #zoomRange { width: 80px; }
                #title { flex-basis: 100%; }
            }
        </style>
        </head>

        <body>

        <div id="app">

            <div id="toolbar">

                <div id="title">IMAGE_TITLE</div>

                <div class="group">
                    <button class="tool" onclick="zoomBy(0.8)" title="Zoom out">−</button>
                    <input id="zoomRange" type="range" min="0" max="1000" value="500"
                           oninput="sliderZoom(this.value)" title="Zoom">
                    <button class="tool" onclick="zoomBy(1.25)" title="Zoom in">+</button>
                    <span id="zoomLabel">100%</span>
                </div>

                <div class="group">
                    <button class="tool" onclick="fitToScreen()" title="Fit whole image">⤢<span class="lbl">Fit</span></button>
                    <button class="tool" onclick="fitWidth()" title="Fit to width">↔<span class="lbl">Width</span></button>
                    <button class="tool" onclick="actualSize()" title="Actual size (100%)">1:1</button>
                </div>

                <div class="group">
                    <a class="tool" href="data:image/jpeg;base64,IMAGE_BASE64"
                       download="DOWNLOAD_NAME" title="Download image">⬇<span class="lbl">Save</span></a>
                    <button class="tool" onclick="toggleFullscreen()" title="Full screen">⛶<span class="lbl">Full</span></button>
                </div>

            </div>

            <div id="viewer">
                <img id="picture"
                     src="data:image/jpeg;base64,IMAGE_BASE64"
                     draggable="false" alt="IMAGE_TITLE">
                <div id="hint">Scroll or pinch to zoom • Drag to move • Double-click to zoom in</div>
            </div>

        </div>

        <script>
            const app = document.getElementById("app");
            const viewer = document.getElementById("viewer");
            const picture = document.getElementById("picture");
            const zoomLabel = document.getElementById("zoomLabel");
            const zoomRange = document.getElementById("zoomRange");
            const hint = document.getElementById("hint");

            const MIN_SCALE = 0.05;
            const MAX_SCALE = 8;

            let scale = 1;
            let fitScale = 1;
            let offsetX = 0;
            let offsetY = 0;

            const pointers = new Map();
            let dragStartX = 0;
            let dragStartY = 0;
            let pinchStartDistance = 0;
            let pinchStartScale = 1;

            setTimeout(function () { hint.style.opacity = "0"; }, 4500);

            function clampScale(value) {
                return Math.max(MIN_SCALE, Math.min(MAX_SCALE, value));
            }

            function clampOffsets() {
                if (!picture.naturalWidth) return;

                const w = picture.naturalWidth * scale;
                const h = picture.naturalHeight * scale;
                const keep = 80;

                const limitX = w / 2 + viewer.clientWidth / 2 - keep;
                const limitY = h / 2 + viewer.clientHeight / 2 - keep;

                offsetX = Math.max(-limitX, Math.min(limitX, offsetX));
                offsetY = Math.max(-limitY, Math.min(limitY, offsetY));
            }

            function draw() {
                clampOffsets();

                picture.style.transform =
                    "translate(calc(-50% + " + offsetX + "px), calc(-50% + " +
                    offsetY + "px)) scale(" + scale + ")";

                zoomLabel.textContent = Math.round(scale * 100) + "%";

                const ratio = Math.log(scale / MIN_SCALE) / Math.log(MAX_SCALE / MIN_SCALE);
                zoomRange.value = Math.round(ratio * 1000);

                viewer.classList.toggle("zoomed", scale > fitScale * 1.02);
            }

            function computeFit() {
                if (!picture.naturalWidth) return;

                fitScale = clampScale(Math.min(
                    (viewer.clientWidth * 0.96) / picture.naturalWidth,
                    (viewer.clientHeight * 0.96) / picture.naturalHeight
                ));
            }

            function fitToScreen() {
                computeFit();
                scale = fitScale;
                offsetX = 0;
                offsetY = 0;
                draw();
            }

            function fitWidth() {
                if (!picture.naturalWidth) return;

                computeFit();
                scale = clampScale((viewer.clientWidth * 0.98) / picture.naturalWidth);

                offsetX = 0;
                offsetY = (picture.naturalHeight * scale - viewer.clientHeight) / 2;
                draw();
            }

            function actualSize() {
                computeFit();
                scale = 1;
                offsetX = 0;
                offsetY = 0;
                draw();
            }

            function zoomAtPoint(localX, localY, newScale) {
                newScale = clampScale(newScale);

                const ratio = newScale / scale;
                const pointX = localX - viewer.clientWidth / 2;
                const pointY = localY - viewer.clientHeight / 2;

                offsetX = pointX - (pointX - offsetX) * ratio;
                offsetY = pointY - (pointY - offsetY) * ratio;

                scale = newScale;
                draw();
            }

            function zoomBy(factor) {
                zoomAtPoint(viewer.clientWidth / 2, viewer.clientHeight / 2, scale * factor);
            }

            function sliderZoom(value) {
                const ratio = Number(value) / 1000;
                const target = MIN_SCALE * Math.pow(MAX_SCALE / MIN_SCALE, ratio);

                zoomAtPoint(viewer.clientWidth / 2, viewer.clientHeight / 2, target);
            }

            viewer.addEventListener("wheel", function (event) {
                event.preventDefault();

                const rect = viewer.getBoundingClientRect();

                zoomAtPoint(
                    event.clientX - rect.left,
                    event.clientY - rect.top,
                    scale * (event.deltaY < 0 ? 1.12 : 0.89)
                );
            }, { passive: false });

            viewer.addEventListener("dblclick", function (event) {
                const rect = viewer.getBoundingClientRect();

                if (scale > fitScale * 1.5) {
                    fitToScreen();
                } else {
                    zoomAtPoint(
                        event.clientX - rect.left,
                        event.clientY - rect.top,
                        Math.max(scale * 2.2, 1)
                    );
                }
            });

            function pointerDistance() {
                const list = Array.from(pointers.values());
                return Math.hypot(list[0].x - list[1].x, list[0].y - list[1].y);
            }

            function pointerCenter() {
                const list = Array.from(pointers.values());
                const rect = viewer.getBoundingClientRect();

                return {
                    x: (list[0].x + list[1].x) / 2 - rect.left,
                    y: (list[0].y + list[1].y) / 2 - rect.top
                };
            }

            viewer.addEventListener("pointerdown", function (event) {
                pointers.set(event.pointerId, { x: event.clientX, y: event.clientY });

                if (pointers.size === 1) {
                    dragStartX = event.clientX - offsetX;
                    dragStartY = event.clientY - offsetY;
                    viewer.classList.add("dragging");
                } else if (pointers.size === 2) {
                    pinchStartDistance = pointerDistance();
                    pinchStartScale = scale;
                }

                try { viewer.setPointerCapture(event.pointerId); } catch (error) {}
            });

            viewer.addEventListener("pointermove", function (event) {
                if (!pointers.has(event.pointerId)) return;

                pointers.set(event.pointerId, { x: event.clientX, y: event.clientY });

                if (pointers.size === 2) {
                    const center = pointerCenter();

                    zoomAtPoint(
                        center.x,
                        center.y,
                        pinchStartScale * (pointerDistance() / pinchStartDistance)
                    );
                } else if (pointers.size === 1) {
                    // A finger on a not-zoomed image scrolls the page instead
                    if (event.pointerType === "touch" && scale <= fitScale * 1.02) return;

                    offsetX = event.clientX - dragStartX;
                    offsetY = event.clientY - dragStartY;
                    draw();
                }
            });

            function endPointer(event) {
                pointers.delete(event.pointerId);

                if (pointers.size === 1) {
                    const remaining = Array.from(pointers.values())[0];
                    dragStartX = remaining.x - offsetX;
                    dragStartY = remaining.y - offsetY;
                }

                if (pointers.size === 0) {
                    viewer.classList.remove("dragging");
                }
            }

            viewer.addEventListener("pointerup", endPointer);
            viewer.addEventListener("pointercancel", endPointer);

            async function toggleFullscreen() {
                try {
                    if (!document.fullscreenElement) {
                        await app.requestFullscreen();
                    } else {
                        await document.exitFullscreen();
                    }
                } catch (error) {
                    hint.textContent = "Full screen is not supported on this device.";
                    hint.style.opacity = "1";
                    setTimeout(function () { hint.style.opacity = "0"; }, 3000);
                }
            }

            document.addEventListener("fullscreenchange", function () {
                setTimeout(fitToScreen, 150);
            });

            window.addEventListener("resize", function () {
                const wasFit = Math.abs(scale - fitScale) < 0.001;
                computeFit();

                if (wasFit) {
                    scale = fitScale;
                    offsetX = 0;
                    offsetY = 0;
                }

                draw();
            });

            document.addEventListener("keydown", function (event) {
                if (event.key === "+" || event.key === "=") zoomBy(1.25);
                else if (event.key === "-") zoomBy(0.8);
                else if (event.key === "0") fitToScreen();
                else if (event.key === "ArrowLeft") { offsetX += 60; draw(); }
                else if (event.key === "ArrowRight") { offsetX -= 60; draw(); }
                else if (event.key === "ArrowUp") { offsetY += 60; draw(); }
                else if (event.key === "ArrowDown") { offsetY -= 60; draw(); }
            });

            picture.addEventListener("load", fitToScreen);

            if (picture.complete && picture.naturalWidth) {
                fitToScreen();
            }
        </script>

        </body>
        </html>
        """

        viewer_html = (
            viewer_html
            .replace("IMAGE_BASE64", encoded_image)
            .replace("IMAGE_TITLE", html_lib.escape(title))
            .replace("DOWNLOAD_NAME", html_lib.escape(file_name))
        )

        components.html(
            viewer_html,
            height=720,
            scrolling=False
        )

    # -------------------------------------------------
    # FLASH MESSAGE (survives the rerun after saving)
    # -------------------------------------------------
    flash = st.session_state.get("smartpay_flash")

    if flash:
        st.session_state["smartpay_flash"] = None
        kind, message = flash

        if kind == "success":
            st.success(message)
        elif kind == "warning":
            st.warning(message)
        else:
            st.error(message)

    if not GITHUB_TOKEN:
        st.warning(
            "GITHUB_TOKEN is not configured in Streamlit Secrets. "
            "GitHub upload and loading are unavailable."
        )

    # -------------------------------------------------
    # LOAD SAVED IMAGE LIST
    # -------------------------------------------------
    saved_images = []

    if GITHUB_TOKEN:
        try:
            saved_images = sp_list_images(GITHUB_TOKEN, GITHUB_BRANCH)
        except Exception as error:
            st.error(f"Unable to load the saved images: {error}")

    saved_paths = [item["path"] for item in saved_images]
    saved_lookup = {item["path"]: item for item in saved_images}

    # -------------------------------------------------
    # UPLOAD SECTION
    # -------------------------------------------------
    with st.container(key="sp_upload_panel"):

        st.markdown(
            '<div class="sp-section-title">📤 Upload Power BI Screenshots</div>'
            '<div class="sp-section-note">'
            'Select one or many images. They are previewed here first, '
            'compressed automatically and saved to GitHub. After saving, '
            'the selection clears itself and the images appear in the '
            'viewer below.'
            '</div>',
            unsafe_allow_html=True
        )

        uploaded_files = st.file_uploader(
            "Choose dashboard images",
            type=["png", "jpg", "jpeg"],
            accept_multiple_files=True,
            key=f"smartpay_uploader_{st.session_state['smartpay_uploader_n']}"
        )

        valid_files = []

        if uploaded_files:

            if len(uploaded_files) > MAX_FILES_PER_SAVE:
                st.error(
                    f"Please select at most {MAX_FILES_PER_SAVE} images "
                    f"at a time ({len(uploaded_files)} selected)."
                )

            st.markdown(
                f'<div class="sp-section-note">'
                f'<b>{len(uploaded_files)}</b> image(s) selected — preview:'
                f'</div>',
                unsafe_allow_html=True
            )

            preview_cols = st.columns(4)

            for number, uploaded in enumerate(uploaded_files):

                with preview_cols[number % 4]:

                    try:
                        raw = uploaded.getvalue()
                        preview = PILImage.open(io.BytesIO(raw))
                        preview = ImageOps.exif_transpose(preview)
                        preview.thumbnail((420, 420))

                        st.image(preview, use_container_width=True)

                        st.markdown(
                            f'<div class="sp-thumb-name">'
                            f'{html_lib.escape(uploaded.name)}</div>'
                            f'<div class="sp-thumb-meta">'
                            f'{sp_kb(len(raw))}</div>',
                            unsafe_allow_html=True
                        )

                        valid_files.append(uploaded)

                    except Exception:
                        st.error(f"Cannot read {uploaded.name}")

        replace_selected = False

        if (
            len(valid_files) == 1
            and saved_paths
            and st.session_state.get("smartpay_selected_path") in saved_lookup
        ):
            target = saved_lookup[st.session_state["smartpay_selected_path"]]

            replace_selected = st.checkbox(
                f"Replace the image currently shown in the viewer "
                f"({target['title']}) instead of adding a new one",
                key="smartpay_replace_selected"
            )

        too_many = len(valid_files) > MAX_FILES_PER_SAVE

        save_col, clear_col = st.columns([3, 1])

        with save_col:
            save_clicked = st.button(
                (
                    f"💾 Save {len(valid_files)} image(s) to GitHub"
                    if valid_files else
                    "💾 Save to GitHub"
                ),
                type="primary",
                use_container_width=True,
                key="smartpay_save_github",
                disabled=(
                    not valid_files
                    or too_many
                    or not bool(GITHUB_TOKEN)
                )
            )

        with clear_col:
            st.button(
                "✖ Clear",
                use_container_width=True,
                key="smartpay_clear_selection",
                disabled=not uploaded_files,
                on_click=sp_clear_uploader
            )

        if save_clicked:

            progress = st.progress(0.0, text="Saving images to GitHub...")

            saved_ok = []
            failed = []

            batch_stamp = datetime.now(
                ZoneInfo("Asia/Karachi")
            ).strftime("%Y%m%d%H%M%S")

            for number, uploaded in enumerate(valid_files, start=1):

                try:
                    content = sp_prepare_image(uploaded.getvalue())

                    if content is None:
                        raise RuntimeError(
                            "still too large after compression"
                        )

                    if replace_selected:
                        path = target["path"]
                        sha = sp_current_sha(path)
                        message = "Replace SmartPay dashboard screenshot"
                    else:
                        path = (
                            f"{GITHUB_IMAGE_DIR}/{batch_stamp}_"
                            f"{number:02d}__{sp_slug(uploaded.name)}.jpg"
                        )
                        sha = None
                        message = "Add SmartPay dashboard screenshot"

                    sp_put(path, content, message, sha)
                    saved_ok.append(path)

                except Exception as error:
                    failed.append(f"{uploaded.name} ({error})")

                progress.progress(
                    number / len(valid_files),
                    text=f"Saved {number} of {len(valid_files)}..."
                )

            progress.empty()

            if saved_ok:
                sp_list_images.clear()
                sp_download_image.clear()

                st.session_state["smartpay_selected_path"] = saved_ok[0]
                st.session_state["smartpay_uploader_n"] += 1
                st.session_state.pop("smartpay_replace_selected", None)

            if saved_ok and not failed:
                st.session_state["smartpay_flash"] = (
                    "success",
                    f"{len(saved_ok)} image(s) saved to GitHub."
                )

            elif saved_ok and failed:
                st.session_state["smartpay_flash"] = (
                    "warning",
                    f"{len(saved_ok)} saved, {len(failed)} failed — "
                    "please upload these again: " + "; ".join(failed)
                )

            else:
                st.session_state["smartpay_flash"] = (
                    "error",
                    "Nothing was saved: " + "; ".join(failed)
                )

            st.rerun()

    st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

    # -------------------------------------------------
    # VIEWER SECTION
    # -------------------------------------------------
    with st.container(key="sp_viewer_panel"):

        st.markdown(
            '<div class="sp-section-title">'
            '📊 SmartPay Transaction Dashboard</div>',
            unsafe_allow_html=True
        )

        if not GITHUB_TOKEN:
            st.info(
                "Configure GITHUB_TOKEN in Streamlit Secrets to "
                "load the saved dashboard images."
            )

        elif not saved_images:
            st.info(
                "No screenshot has been saved yet. "
                "Upload one or more screenshots above and save them."
            )

        else:
            # Keep the selection valid (newest image by default)
            if st.session_state.get("smartpay_selected_path") not in saved_paths:
                st.session_state["smartpay_selected_path"] = saved_paths[0]

            nav_prev, nav_select, nav_next = st.columns([1, 6, 1])

            with nav_prev:
                st.button(
                    "◀",
                    key="smartpay_prev",
                    use_container_width=True,
                    help="Previous image",
                    on_click=sp_step,
                    args=(-1, saved_paths),
                    disabled=len(saved_paths) < 2
                )

            with nav_select:
                selected_path = st.selectbox(
                    "Select screenshot",
                    saved_paths,
                    format_func=lambda p: (
                        f"{saved_paths.index(p) + 1}. {saved_lookup[p]['title']}"
                        + (
                            f"  —  {saved_lookup[p]['uploaded_at']}"
                            if saved_lookup[p]["uploaded_at"] else ""
                        )
                    ),
                    key="smartpay_selected_path",
                    label_visibility="collapsed"
                )

            with nav_next:
                st.button(
                    "▶",
                    key="smartpay_next",
                    use_container_width=True,
                    help="Next image",
                    on_click=sp_step,
                    args=(1, saved_paths),
                    disabled=len(saved_paths) < 2
                )

            current = saved_lookup[selected_path]

            st.markdown(
                f'<div class="sp-current-title">'
                f'{html_lib.escape(current["title"])} '
                f'<span class="sp-current-meta">'
                f'&nbsp;•&nbsp; image {saved_paths.index(selected_path) + 1} '
                f'of {len(saved_paths)} '
                f'&nbsp;•&nbsp; {sp_kb(current["size"])}'
                + (
                    f' &nbsp;•&nbsp; {html_lib.escape(current["uploaded_at"])}'
                    if current["uploaded_at"] else ""
                )
                + '</span></div>',
                unsafe_allow_html=True
            )

            try:
                with st.spinner("Loading image..."):
                    image_bytes = sp_download_image(
                        current["path"],
                        current["sha"],
                        GITHUB_TOKEN,
                        GITHUB_BRANCH
                    )

                render_smartpay_image_viewer(image_bytes, current["title"])

            except Exception as error:
                st.error(f"Unable to load the saved GitHub image: {error}")

            # ---- gallery of all images -------------------------
            if len(saved_paths) > 1:

                show_gallery = st.toggle(
                    "Show all screenshots as gallery",
                    key="smartpay_show_gallery"
                )

                if show_gallery:

                    gallery_cols = st.columns(3)

                    for number, path in enumerate(saved_paths):
                        item = saved_lookup[path]

                        with gallery_cols[number % 3]:
                            try:
                                thumb_bytes = sp_download_image(
                                    item["path"],
                                    item["sha"],
                                    GITHUB_TOKEN,
                                    GITHUB_BRANCH
                                )

                                st.image(
                                    thumb_bytes,
                                    use_container_width=True
                                )

                            except Exception:
                                st.caption("Preview unavailable")

                            st.markdown(
                                f'<div class="sp-thumb-name">'
                                f'{html_lib.escape(item["title"])}</div>',
                                unsafe_allow_html=True
                            )

                            st.button(
                                "👁 View",
                                key=f"smartpay_view_{number}",
                                use_container_width=True,
                                on_click=sp_select,
                                args=(path,)
                            )

            # ---- delete ----------------------------------------
            with st.expander("🗑 Delete this image"):

                st.caption(
                    f"This removes “{current['title']}” from GitHub "
                    "for every user. It cannot be undone from here."
                )

                confirm_delete = st.checkbox(
                    "Yes, delete this image",
                    key=f"smartpay_confirm_delete_{current['sha'][:10]}"
                )

                if st.button(
                    "Delete image",
                    key="smartpay_delete_button",
                    disabled=not confirm_delete,
                    use_container_width=True
                ):
                    try:
                        sp_delete(
                            current["path"],
                            sp_current_sha(current["path"])
                        )

                        sp_list_images.clear()
                        sp_download_image.clear()

                        st.session_state.pop("smartpay_selected_path", None)

                        st.session_state["smartpay_flash"] = (
                            "success",
                            f"“{current['title']}” deleted."
                        )

                        st.rerun()

                    except Exception as error:
                        st.error(f"Unable to delete the image: {error}")


# =====================================================
# BAU MONITORING
# Clickable KPI / member / category cards + table + charts + edit
# =====================================================

elif page == "BAU Monitoring":

    import html as html_lib

    project_file = os.path.join(
        os.path.dirname(__file__),
        "data",
        "projects.xlsx"
    )

    # =================================================
    # BAU DATA
    # =================================================

    bau_df = df[
        df["Status"]
        .astype(str)
        .str.strip()
        .str.upper()
        == "BAU"
    ].copy()

    for _column in ["Mandate", "Allocation", "Category", "Update"]:
        if _column not in bau_df.columns:
            bau_df[_column] = ""

    def bau_clean(series):
        return (
            series
            .fillna("")
            .astype(str)
            .str.strip()
            .replace({"nan": "", "None": "", "NaT": ""})
        )

    bau_df["Allocation"] = bau_clean(bau_df["Allocation"])
    bau_df["Category"] = bau_clean(bau_df["Category"])
    bau_df["Update"] = bau_clean(bau_df["Update"])
    bau_df["Mandate"] = bau_clean(bau_df["Mandate"])

    has_category = bool(
        (bau_df["Category"] != "").any()
    )

    bau_df["_has_update"] = bau_df["Update"] != ""

    # =================================================
    # HEADER
    # =================================================

    render_header(
        "SMARTPAY BUSINESS AS USUAL",
        "🏦 BAU Monitoring",
        "Live Business Operations Monitoring, ownership and ongoing updates.",
        "BUSINESS AS USUAL"
    )

    # =================================================
    # FILTER OPTIONS + SESSION STATE
    # (cards and dropdowns share the SAME keys, so they always agree)
    # =================================================

    member_options = ["All"] + sorted(
        [m for m in bau_df["Allocation"].unique() if m],
        key=str.casefold
    )

    category_options = ["All"] + sorted(
        [c for c in bau_df["Category"].unique() if c],
        key=str.casefold
    )

    update_options = ["All", "With Update", "No Update"]

    bau_defaults = {
        "bau_member_filter": "All",
        "bau_category_filter": "All",
        "bau_update_filter": "All",
        "bau_project_search": "",
        "bau_edit_mode": False
    }

    for _key, _value in bau_defaults.items():
        if _key not in st.session_state:
            st.session_state[_key] = _value

    if st.session_state["bau_member_filter"] not in member_options:
        st.session_state["bau_member_filter"] = "All"

    if st.session_state["bau_category_filter"] not in category_options:
        st.session_state["bau_category_filter"] = "All"

    if st.session_state["bau_update_filter"] not in update_options:
        st.session_state["bau_update_filter"] = "All"

    # =================================================
    # CALLBACKS  (clicking the same card again clears it)
    # =================================================

    def bau_toggle(key, value):
        st.session_state[key] = (
            "All" if st.session_state.get(key) == value else value
        )

    def bau_reset_filters():
        st.session_state["bau_member_filter"] = "All"
        st.session_state["bau_category_filter"] = "All"
        st.session_state["bau_update_filter"] = "All"
        st.session_state["bau_project_search"] = ""

    # =================================================
    # CSS
    # =================================================

    st.markdown("""
    <style>

    .bau-heading {
        color:#006747;
        font-size:22px;
        font-weight:750;
        margin:16px 0 4px;
    }

    .bau-subtitle {
        color:#64748B;
        font-size:13px;
        margin-bottom:10px;
        line-height:1.4;
    }

    /* ---------- KPI cards ---------- */

    .st-key-bau_kpis div[data-testid="stHorizontalBlock"] {
        gap:10px !important;
        align-items:stretch !important;
    }

    .st-key-bau_kpis div[data-testid="stColumn"],
    .st-key-bau_kpis div[data-testid="column"] {
        min-width:0 !important;
    }

    .st-key-bau_kpis div[data-testid="stButton"] {
        width:100% !important;
    }

    .st-key-bau_kpis div[data-testid="stButton"] button {
        box-sizing:border-box !important;
        width:100% !important;
        height:96px !important;
        min-height:96px !important;
        padding:9px 6px !important;
        border:1px solid #E5E7EB !important;
        border-top:5px solid #006747 !important;
        border-radius:14px !important;
        background:#FFFFFF !important;
        color:#111827 !important;
        box-shadow:0 5px 14px rgba(0,0,0,.07) !important;
        display:flex !important;
        align-items:center !important;
        justify-content:center !important;
        text-align:center !important;
        font-family:"Segoe UI",Arial,sans-serif !important;
    }

    .st-key-bau_kpis div[data-testid="stButton"] button p {
        margin:0 !important;
        width:100% !important;
        white-space:pre-line !important;
        text-align:center !important;
        font-size:12px !important;
        font-weight:700 !important;
        line-height:1.3 !important;
        color:inherit !important;
    }

    .st-key-bau_kpis div[data-testid="stButton"] button:hover {
        background:#F0F8F4 !important;
        transform:translateY(-2px);
        box-shadow:0 8px 18px rgba(0,103,71,.13) !important;
    }

    /* ---------- member / category chips ---------- */

    .st-key-bau_member_chips div[data-testid="stButton"],
    .st-key-bau_category_chips div[data-testid="stButton"] {
        width:100% !important;
    }

    .st-key-bau_member_chips div[data-testid="stButton"] button,
    .st-key-bau_category_chips div[data-testid="stButton"] button {
        box-sizing:border-box !important;
        width:100% !important;
        border-radius:12px !important;
        display:flex !important;
        align-items:center !important;
        justify-content:center !important;
        text-align:center !important;
        font-family:"Segoe UI",Arial,sans-serif !important;
        transition:all .18s ease !important;
    }

    .st-key-bau_member_chips div[data-testid="stButton"] button p,
    .st-key-bau_category_chips div[data-testid="stButton"] button p {
        margin:0 !important;
        width:100% !important;
        white-space:pre-line !important;
        text-align:center !important;
        font-size:12px !important;
        font-weight:700 !important;
        line-height:1.25 !important;
        overflow-wrap:anywhere;
    }

    .st-key-bau_member_chips div[data-testid="stButton"] button {
        background:linear-gradient(135deg,#013D2B,#006747,#008A5A) !important;
        border:2px solid transparent !important;
        color:#FFFFFF !important;
        box-shadow:0 3px 8px rgba(0,103,71,.18) !important;
    }

    .st-key-bau_member_chips div[data-testid="stButton"] button p {
        color:#FFFFFF !important;
    }

    .st-key-bau_category_chips div[data-testid="stButton"] button {
        background:#FFFFFF !important;
        border:1.5px solid #BFD9CC !important;
        color:#006747 !important;
        box-shadow:0 3px 8px rgba(0,103,71,.07) !important;
    }

    .st-key-bau_category_chips div[data-testid="stButton"] button p {
        color:#006747 !important;
    }

    .st-key-bau_member_chips div[data-testid="stButton"] button:hover,
    .st-key-bau_category_chips div[data-testid="stButton"] button:hover {
        transform:translateY(-2px);
        box-shadow:0 7px 15px rgba(0,103,71,.2) !important;
    }

    /* ---------- table ---------- */

    .bau-table-wrapper {
        width:100%;
        box-sizing:border-box;
        background:#FFFFFF;
        border:1px solid #DDE5E1;
        border-radius:16px;
        padding:6px;
        box-shadow:0 6px 20px rgba(0,103,71,.08);
        overflow-x:auto;
    }

    .bau-table {
        width:100%;
        border-collapse:separate;
        border-spacing:0;
        font-size:13.5px;
    }

    .bau-table thead th {
        background:linear-gradient(135deg,#013D2B,#006747,#008A5A);
        color:#FFFFFF;
        padding:13px 12px;
        font-weight:700;
        text-align:left;
        border:none;
        white-space:nowrap;
    }

    .bau-table thead th:first-child { border-top-left-radius:11px; }
    .bau-table thead th:last-child  { border-top-right-radius:11px; }

    .bau-table tbody td {
        padding:12px;
        color:#1F2937;
        border-bottom:1px solid #E5E7EB;
        background:#FFFFFF;
        vertical-align:top;
        line-height:1.5;
        overflow-wrap:anywhere;
    }

    .bau-table tbody tr:nth-child(even) td { background:#F8FAFC; }
    .bau-table tbody tr:hover td { background:#ECFDF5; }

    .bau-project-name { color:#006747; font-weight:700; }

    .bau-owner {
        display:inline-block;
        padding:4px 10px;
        border-radius:20px;
        background:#E6F4EC;
        color:#006747;
        font-size:12px;
        font-weight:700;
        white-space:nowrap;
    }

    .bau-category {
        display:inline-block;
        padding:4px 10px;
        border-radius:20px;
        background:#EEF2FF;
        color:#3730A3;
        font-size:12px;
        font-weight:700;
    }

    .bau-muted { color:#9CA3AF; font-style:italic; }

    .bau-result-bar {
        background:#EAF5F0;
        padding:10px 12px;
        border-radius:9px;
        color:#006747;
        font-size:13px;
        font-weight:700;
        overflow-wrap:anywhere;
    }

    @media (max-width:700px) {
        .bau-heading { font-size:19px; }
        .bau-table { font-size:12.5px; }
    }

    </style>
    """, unsafe_allow_html=True)

    # =================================================
    # KPI NUMBERS (static: counted on ALL BAU projects)
    # =================================================

    total_bau = len(bau_df)
    updated_bau = int(bau_df["_has_update"].sum())
    pending_bau = total_bau - updated_bau

    # =================================================
    # APPLY FILTERS
    # =================================================

    selected_member = st.session_state["bau_member_filter"]
    selected_category = st.session_state["bau_category_filter"]
    selected_update = st.session_state["bau_update_filter"]
    search_text = st.session_state["bau_project_search"]

    filtered_bau_df = bau_df.copy()

    if selected_member != "All":
        filtered_bau_df = filtered_bau_df[
            filtered_bau_df["Allocation"] == selected_member
        ]

    if selected_category != "All":
        filtered_bau_df = filtered_bau_df[
            filtered_bau_df["Category"] == selected_category
        ]

    if selected_update == "With Update":
        filtered_bau_df = filtered_bau_df[filtered_bau_df["_has_update"]]

    elif selected_update == "No Update":
        filtered_bau_df = filtered_bau_df[~filtered_bau_df["_has_update"]]

    if search_text:
        search_mask = pd.Series(False, index=filtered_bau_df.index)

        for _column in ["Mandate", "Allocation", "Category", "Update"]:
            search_mask |= filtered_bau_df[_column].str.contains(
                search_text,
                case=False,
                na=False,
                regex=False
            )

        filtered_bau_df = filtered_bau_df[search_mask]

    no_filters = (
        selected_member == "All"
        and selected_category == "All"
        and selected_update == "All"
        and not search_text
    )

    # =================================================
    # KPI CARDS  (all clickable)
    # =================================================

    kpi_cards = [
        ("TOTAL BAU\nPROJECTS", total_bau, "total", "#006747",
         bau_reset_filters, (), no_filters),
        ("UPDATED\nPROJECTS", updated_bau, "updated", "#16A34A",
         bau_toggle, ("bau_update_filter", "With Update"),
         selected_update == "With Update"),
        ("PENDING\nUPDATE", pending_bau, "pending", "#F59E0B",
         bau_toggle, ("bau_update_filter", "No Update"),
         selected_update == "No Update"),
        ("SHOWING\nNOW", len(filtered_bau_df), "showing",
         "#8E24AA", bau_reset_filters, (), False),
    ]

    kpi_css = []

    for label, count, suffix, accent, callback, args, selected in kpi_cards:
        selector = (
            f'.st-key-bau_kpis .st-key-bau_card_{suffix} '
            f'div[data-testid="stButton"] button'
        )

        rule = f"border-top-color:{accent} !important;"

        if selected:
            rule += (
                "background:#E3F3EA !important;"
                "border-left-color:#006747 !important;"
                "border-right-color:#006747 !important;"
                "border-bottom-color:#006747 !important;"
                "box-shadow:0 0 0 2px rgba(0,103,71,.30),"
                "0 7px 16px rgba(0,103,71,.16) !important;"
            )

        kpi_css.append(f"{selector}{{{rule}}}")

    st.markdown(
        "<style>" + "".join(kpi_css) + "</style>",
        unsafe_allow_html=True
    )

    with st.container(key="bau_kpis"):
        kpi_cols = st.columns(len(kpi_cards))

        for col, (label, count, suffix, accent, callback, args, selected) in zip(
            kpi_cols, kpi_cards
        ):
            with col:
                st.button(
                    f"{label}\n{count}",
                    key=f"bau_card_{suffix}",
                    use_container_width=True,
                    on_click=callback,
                    args=args
                )

    # =================================================
    # MEMBER CARDS  (click = filter, click again = clear)
    # =================================================

    member_counts = (
        bau_df[bau_df["Allocation"] != ""]
        .groupby("Allocation")
        .size()
        .sort_values(ascending=False)
    )

    if not member_counts.empty:

        st.markdown(
            '<div class="bau-heading">👥 Team Members</div>'
            '<div class="bau-subtitle">Click a member to filter the table. '
            'Click again to clear.</div>',
            unsafe_allow_html=True
        )

        chip_css = []

        with st.container(key="bau_member_chips"):
            chip_cols = st.columns(len(member_counts))

            for index, (member, count) in enumerate(member_counts.items()):

                if selected_member == member:
                    chip_css.append(
                        f'.st-key-bau_member_chips .st-key-bau_member_{index} '
                        f'div[data-testid="stButton"] button'
                        f'{{border-color:#FFD700 !important;'
                        f'box-shadow:0 0 0 3px rgba(255,215,0,.40),'
                        f'0 6px 14px rgba(0,103,71,.28) !important;}}'
                    )

                with chip_cols[index]:
                    st.button(
                        f"👤 {member}\n{count} Projects",
                        key=f"bau_member_{index}",
                        use_container_width=True,
                        on_click=bau_toggle,
                        args=("bau_member_filter", member)
                    )

        if chip_css:
            st.markdown(
                "<style>" + "".join(chip_css) + "</style>",
                unsafe_allow_html=True
            )

    # =================================================
    # CATEGORY CARDS
    # =================================================

    if has_category:

        category_counts = (
            bau_df[bau_df["Category"] != ""]
            .groupby("Category")
            .size()
            .sort_values(ascending=False)
        )

        st.markdown(
            '<div class="bau-heading">📂 Categories</div>',
            unsafe_allow_html=True
        )

        category_css = []

        with st.container(key="bau_category_chips"):
            category_cols = st.columns(len(category_counts))

            for index, (category, count) in enumerate(category_counts.items()):

                if selected_category == category:
                    category_css.append(
                        f'.st-key-bau_category_chips .st-key-bau_category_{index} '
                        f'div[data-testid="stButton"] button'
                        f'{{background:#006747 !important;'
                        f'border-color:#006747 !important;'
                        f'box-shadow:0 0 0 3px rgba(0,103,71,.25) !important;}}'
                        f'.st-key-bau_category_chips .st-key-bau_category_{index} '
                        f'div[data-testid="stButton"] button p'
                        f'{{color:#FFFFFF !important;}}'
                    )

                with category_cols[index]:
                    st.button(
                        f"📂 {category}\n{count} Projects",
                        key=f"bau_category_{index}",
                        use_container_width=True,
                        on_click=bau_toggle,
                        args=("bau_category_filter", category)
                    )

        if category_css:
            st.markdown(
                "<style>" + "".join(category_css) + "</style>",
                unsafe_allow_html=True
            )

    # =================================================
    # FILTER CONTROLS  (same keys the cards write to)
    # =================================================

    st.markdown(
        '<div class="bau-heading">🎯 Filters</div>',
        unsafe_allow_html=True
    )

    f1, f2, f3, f4 = st.columns([1, 1, 1, 1.4])

    with f1:
        st.selectbox(
            "👤 Team Member",
            member_options,
            key="bau_member_filter"
        )

    with f2:
        st.selectbox(
            "📂 Category",
            category_options,
            key="bau_category_filter"
        )

    with f3:
        st.selectbox(
            "🔄 Update",
            update_options,
            key="bau_update_filter"
        )

    with f4:
        st.text_input(
            "🔍 Search",
            placeholder="Search project, owner, category, update...",
            key="bau_project_search"
        )

    # =================================================
    # RESULT BAR + CSV
    # =================================================

    st.markdown(
        '<div class="bau-heading">📋 BAU Project Portfolio</div>',
        unsafe_allow_html=True
    )

    table_columns = [
        c for c in ["Mandate", "Allocation", "Category", "Update"]
        if c in filtered_bau_df.columns
        and (c != "Category" or has_category)
    ]

    left, right = st.columns([5, 1])

    with left:
        st.markdown(
            f'<div class="bau-result-bar">'
            f'Showing {len(filtered_bau_df)} of {total_bau} BAU project(s)'
            f' &nbsp;|&nbsp; Member: {html_lib.escape(selected_member)}'
            f' &nbsp;|&nbsp; Category: {html_lib.escape(selected_category)}'
            f' &nbsp;|&nbsp; Update: {html_lib.escape(selected_update)}'
            f'</div>',
            unsafe_allow_html=True
        )

    with right:
        st.download_button(
            "⬇ CSV",
            data=filtered_bau_df[table_columns]
            .to_csv(index=False)
            .encode("utf-8-sig"),
            file_name="BAU_Projects.csv",
            mime="text/csv",
            use_container_width=True
        )

    # =================================================
    # TABLE
    # =================================================

    if filtered_bau_df.empty:

        st.info("No BAU projects match the selected filters.")

    else:

        display_bau = filtered_bau_df[table_columns].copy()

        def bau_text(value):
            return html_lib.escape(str(value)).replace("\n", "<br>")

        display_bau["Mandate"] = display_bau["Mandate"].apply(
            lambda x: f'<span class="bau-project-name">📁 {bau_text(x)}</span>'
        )

        display_bau["Allocation"] = display_bau["Allocation"].apply(
            lambda x: (
                f'<span class="bau-owner">👤 {bau_text(x)}</span>'
                if x else '<span class="bau-muted">Unassigned</span>'
            )
        )

        if "Category" in display_bau.columns:
            display_bau["Category"] = display_bau["Category"].apply(
                lambda x: (
                    f'<span class="bau-category">{bau_text(x)}</span>'
                    if x else '<span class="bau-muted">—</span>'
                )
            )

        display_bau["Update"] = display_bau["Update"].apply(
            lambda x: (
                bau_text(x) if x
                else '<span class="bau-muted">No update yet</span>'
            )
        )

        bau_table_html = display_bau.to_html(
            index=False,
            escape=False,
            classes="bau-table"
        )

        st.markdown(
            f'<div class="bau-table-wrapper">{bau_table_html}</div>',
            unsafe_allow_html=True
        )

    # =================================================
    # BAU CHARTS  (moved here from the Analytics page)
    # =================================================

    if not bau_df.empty:

        st.markdown(
            '<div class="bau-heading">📊 BAU Insights</div>'
            '<div class="bau-subtitle">Charts show all BAU projects '
            '(they do not change with the filters).</div>',
            unsafe_allow_html=True
        )

        green_scale = [
            "#D1FAE5", "#8BC9A8", "#4CAF7A",
            "#20A464", "#008A5A", "#006747"
        ]

        chart_left, chart_right = st.columns(2)

        # ---- BAU projects by owner -------------------------
        with chart_left:

            owner_chart_df = (
                bau_df[bau_df["Allocation"] != ""]
                .groupby("Allocation")
                .size()
                .reset_index(name="Projects")
                .sort_values("Projects", ascending=False)
            )

            if not owner_chart_df.empty:

                st.markdown(
                    '<div class="bau-subtitle" style="font-weight:700;'
                    'color:#006747;margin-bottom:2px;">'
                    '👥 BAU Projects by Owner</div>',
                    unsafe_allow_html=True
                )

                fig_owner = px.bar(
                    owner_chart_df,
                    x="Allocation",
                    y="Projects",
                    text="Projects",
                    color="Projects",
                    color_continuous_scale=green_scale
                )

                fig_owner.update_traces(
                    textposition="outside",
                    marker_line_width=0,
                    textfont=dict(color="#006747", size=11)
                )

                fig_owner.update_layout(
                    height=340,
                    template="plotly_white",
                    plot_bgcolor="white",
                    paper_bgcolor="white",
                    coloraxis_showscale=False,
                    font=dict(color="#111827", size=11),
                    xaxis=dict(
                        title="",
                        showgrid=False,
                        zeroline=False,
                        tickfont=dict(color="#374151", size=10),
                        automargin=True
                    ),
                    yaxis=dict(
                        title="BAU Projects",
                        title_font=dict(color="#006747", size=11),
                        gridcolor="#DDE5E1",
                        zeroline=False,
                        tickfont=dict(color="#374151", size=10)
                    ),
                    margin=dict(l=35, r=10, t=18, b=40)
                )

                st.plotly_chart(
                    fig_owner,
                    width="stretch",
                    config={"displayModeBar": False}
                )

        # ---- BAU projects by category ----------------------
        with chart_right:

            if has_category:

                category_chart_df = (
                    bau_df[bau_df["Category"] != ""]
                    .groupby("Category")
                    .size()
                    .reset_index(name="Projects")
                    .sort_values("Projects", ascending=False)
                )

                st.markdown(
                    '<div class="bau-subtitle" style="font-weight:700;'
                    'color:#006747;margin-bottom:2px;">'
                    '📂 BAU Projects by Category</div>',
                    unsafe_allow_html=True
                )

                fig_category = px.pie(
                    category_chart_df,
                    names="Category",
                    values="Projects",
                    hole=0.55,
                    color_discrete_sequence=[
                        "#006747", "#20A464", "#4CAF7A",
                        "#8BC9A8", "#F59E0B", "#8E24AA", "#DC2626"
                    ]
                )

                fig_category.update_traces(
                    textfont=dict(color="white", size=11),
                    marker_line=dict(color="white", width=2)
                )

                fig_category.update_layout(
                    height=340,
                    template="plotly_white",
                    paper_bgcolor="white",
                    font=dict(color="#111827", size=11),
                    legend=dict(
                        font=dict(color="#374151", size=10),
                        orientation="h",
                        yanchor="top",
                        y=-0.02
                    ),
                    margin=dict(l=10, r=10, t=18, b=10)
                )

                st.plotly_chart(
                    fig_category,
                    width="stretch",
                    config={"displayModeBar": False}
                )

            else:

                # No categories: show update coverage instead
                coverage_df = pd.DataFrame({
                    "State": ["With Update", "No Update"],
                    "Projects": [updated_bau, pending_bau]
                })

                st.markdown(
                    '<div class="bau-subtitle" style="font-weight:700;'
                    'color:#006747;margin-bottom:2px;">'
                    '🔄 Update Coverage</div>',
                    unsafe_allow_html=True
                )

                fig_cov = px.pie(
                    coverage_df,
                    names="State",
                    values="Projects",
                    hole=0.55,
                    color="State",
                    color_discrete_map={
                        "With Update": "#006747",
                        "No Update": "#F59E0B"
                    }
                )

                fig_cov.update_layout(
                    height=340,
                    template="plotly_white",
                    paper_bgcolor="white",
                    margin=dict(l=10, r=10, t=18, b=10)
                )

                st.plotly_chart(
                    fig_cov,
                    width="stretch",
                    config={"displayModeBar": False}
                )

    # =================================================
    # EDIT / SAVE  (same behaviour as the Projects page)
    # Only BAU rows are shown. Saving merges them back into the
    # full projects.xlsx, so other projects are never touched.
    # =================================================

    def bau_merge_edits(base_df, bau_source, edited_df):
        """Merge edited BAU rows back into the complete project table."""
        edited = edited_df.copy()

        rid = pd.to_numeric(edited["_rid"], errors="coerce")
        edited = edited.drop(columns=["_rid"])

        is_existing = rid.notna()
        existing = edited[is_existing]
        existing_ids = rid[is_existing].astype(int).tolist()

        new_rows = edited[~is_existing].copy().astype(object)

        # drop completely empty new rows
        if not new_rows.empty:
            has_content = (
                new_rows.fillna("")
                .astype(str)
                .apply(lambda column: column.str.strip() != "")
                .any(axis=1)
            )
            new_rows = new_rows[has_content]

        kept = set(existing_ids)
        deleted_ids = [i for i in bau_source["_rid"].tolist() if i not in kept]

        result = base_df.drop(index=deleted_ids).astype(object)
        columns = list(edited.columns)

        if existing_ids:
            result.loc[existing_ids, columns] = (
                existing[columns].astype(object).values
            )

        if not new_rows.empty:
            if "Status" in new_rows.columns:
                blank = new_rows["Status"].fillna("").astype(str).str.strip() == ""
                new_rows.loc[blank, "Status"] = "BAU"

            result = pd.concat(
                [result, new_rows[columns].astype(object)],
                ignore_index=True
            )

        return result[list(base_df.columns)]

    st.markdown("---")

    if not st.session_state["bau_edit_mode"]:

        if st.button(
            "✏️ Edit BAU Projects",
            key="bau_edit_button",
            use_container_width=True
        ):
            st.session_state["bau_edit_mode"] = True
            st.rerun()

    if st.session_state["bau_edit_mode"]:

        st.markdown(
            '<div class="bau-heading">✏️ Edit BAU Projects</div>',
            unsafe_allow_html=True
        )

        st.info(
            "Edit BAU rows, add new ones at the bottom or delete rows. "
            "Other projects are not changed."
        )

        base_df = df.reset_index(drop=True)

        bau_source = base_df[
            base_df["Status"].astype(str).str.strip().str.upper() == "BAU"
        ].copy()

        bau_source.insert(0, "_rid", bau_source.index)

        edited_df = st.data_editor(
            bau_source,
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            height=520,
            disabled=["_rid"],
            column_config={"_rid": None},
            key="bau_editor"
        )

        save_col, close_col = st.columns(2)

        with save_col:
            if st.button(
                "💾 Save Changes",
                type="primary",
                key="bau_save",
                use_container_width=True
            ):
                try:
                    merged = bau_merge_edits(base_df, bau_source, edited_df)
                    merged = merged.fillna("")

                    merged.to_excel(project_file, index=False)

                    st.session_state["bau_edit_mode"] = False
                    st.session_state.pop("bau_editor", None)

                    st.rerun()

                except Exception as error:
                    st.error(f"Save error: {error}")

        with close_col:
            if st.button(
                "❌ Close Editor",
                key="bau_close_editor",
                use_container_width=True
            ):
                st.session_state["bau_edit_mode"] = False
                st.session_state.pop("bau_editor", None)
                st.rerun()


# =====================================================
# IS ISSUES - SMARTPAY DASHBOARD
# Main KPIs + Application Summary + Filtered Detail Table
# =====================================================

elif page == "IS Issues":

    import os
    import html
    import pandas as pd
    import streamlit as st

    # =====================================================
    # LOAD EXCEL
    # =====================================================

    file = os.path.join(
        os.path.dirname(__file__),
        "data",
        "IS Issues.xlsx"
    )

    try:
        excel = pd.ExcelFile(file)
        sheet_name = excel.sheet_names[0]
        raw = pd.read_excel(file, sheet_name=sheet_name, header=None)

        header_row = None

        for i in range(min(20, len(raw))):
            row_text = " ".join(
                str(v).lower()
                for v in raw.iloc[i]
                if pd.notna(v)
            )

            if (
                "application name" in row_text
                and "severity" in row_text
                and "issues description" in row_text
            ):
                header_row = i
                break

        if header_row is None:
            st.error("Could not find the IS Issues header row.")
            st.stop()

        df = pd.read_excel(
            file,
            sheet_name=sheet_name,
            header=header_row
        )

    except Exception as e:
        st.error(f"Unable to load IS Issues.xlsx: {e}")
        st.stop()

    # =====================================================
    # REQUIRED COLUMNS
    # =====================================================

    required_columns = [
        "Application Name",
        "Severity",
        "Issues Description",
        "Status of Issue",
        "DBG Remarks"
    ]

    df.columns = [str(c).strip() for c in df.columns]

    for column in required_columns:
        if column not in df.columns:
            df[column] = ""

    df = df[required_columns].copy()
    df = df.dropna(how="all").fillna("")

    for column in required_columns:
        df[column] = (
            df[column]
            .astype(str)
            .str.replace(r"\s+", " ", regex=True)
            .str.strip()
            .replace({"nan": "", "None": ""})
        )

    df["Application Name"] = df["Application Name"].replace(
        "", "Uncategorized"
    )

    df["Severity"] = df["Severity"].str.upper().str.strip()

    df["Status of Issue"] = (
        df["Status of Issue"]
        .str.replace(r"\s+", " ", regex=True)
        .str.strip()
    )

    # Normalize equivalent status spellings for consistent counting.
    df["Status of Issue"] = df["Status of Issue"].replace(
        {
            "FIXED": "Fixed",
            "UNDER REVALIDATION": "Under Revalidation",
            "UNDER RE-VALIDATION": "Under Revalidation",
            "FIXATION IN PROGRESS": "Fixation in Progress"
        }
    )

    # =====================================================
    # HEADER
    # =====================================================

    render_header(
        "INFORMATION SECURITY MONITORING",
        "🔐 IS Issues",
        "Information Security Issues & Fixation Tracking",
        "SECURITY ISSUE MONITORING"
    )

    # =====================================================
    # SESSION STATE
    #
    # Filters live in ONE place only:
    #   is_issue_status_filter    -> All / Fixed / Under Revalidation /
    #                                Fixation in Progress
    #   is_issue_severity_filter  -> All / CRITICAL / HIGH / MEDIUM / LOW
    #
    # The KPI cards and the two dropdowns both read and write these
    # keys, so they can never disagree with each other.
    # =====================================================

    STATUS_OPTIONS = [
        "All",
        "Fixed",
        "Under Revalidation",
        "Fixation in Progress"
    ]

    SEVERITY_OPTIONS = ["All", "CRITICAL", "HIGH", "MEDIUM", "LOW"]

    # status name -> (card label, css suffix, key used by get_issue_counts)
    STATUS_META = {
        "Fixed": ("FIXED", "fixed", "FIXED"),
        "Under Revalidation": (
            "UNDER\nREVALIDATION",
            "revalidation",
            "UNDER REVALIDATION"
        ),
        "Fixation in Progress": (
            "FIXATION\nIN PROGRESS",
            "progress",
            "FIXATION IN PROGRESS"
        ),
    }

    CARD_ACCENT = {
        "all": "#006747",
        "fixed": "#16A34A",
        "revalidation": "#8E24AA",
        "progress": "#F9A825",
        "critical": "#7F1D1D",
        "high": "#DC2626",
        "medium": "#F59E0B",
        "low": "#059669",
    }

    defaults = {
        "is_issue_view": "summary",
        "is_issue_application": "All",
        "is_issue_search": "",
        "is_issue_severity_filter": "All",
        "is_issue_status_filter": "All",
        "is_issue_scroll_top": False,
        "is_issues_edit_mode": False
    }

    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value

    # =====================================================
    # CALLBACKS
    # (callbacks run BEFORE the rerun, so no st.rerun() is needed
    #  and widget keys can be changed safely)
    # =====================================================

    def is_go_to_details(application="All", status="All"):
        st.session_state["is_issue_view"] = "details"
        st.session_state["is_issue_application"] = application
        st.session_state["is_issue_status_filter"] = status
        st.session_state["is_issue_severity_filter"] = "All"
        st.session_state["is_issue_search"] = ""
        st.session_state["is_issue_scroll_top"] = True

    def is_go_to_summary():
        st.session_state["is_issue_view"] = "summary"
        st.session_state["is_issue_application"] = "All"
        st.session_state["is_issue_status_filter"] = "All"
        st.session_state["is_issue_severity_filter"] = "All"
        st.session_state["is_issue_search"] = ""
        st.session_state["is_issue_scroll_top"] = True

    def is_toggle_status(status):
        current = st.session_state.get("is_issue_status_filter", "All")
        st.session_state["is_issue_status_filter"] = (
            "All" if current == status else status
        )

    def is_toggle_severity(severity):
        current = st.session_state.get("is_issue_severity_filter", "All")
        st.session_state["is_issue_severity_filter"] = (
            "All" if current == severity else severity
        )

    def is_clear_severity():
        st.session_state["is_issue_severity_filter"] = "All"

    # =====================================================
    # COUNTS
    # =====================================================

    def get_issue_counts(data):
        severity = data["Severity"].astype(str).str.upper().str.strip()

        status = (
            data["Status of Issue"]
            .astype(str)
            .str.upper()
            .str.replace(r"\s+", " ", regex=True)
            .str.strip()
        )

        return {
            "All": len(data),
            "FIXED": int((status == "FIXED").sum()),
            "UNDER REVALIDATION": int(
                (status == "UNDER REVALIDATION").sum()
            ),
            "FIXATION IN PROGRESS": int(
                (status == "FIXATION IN PROGRESS").sum()
            ),
            "CRITICAL": int((severity == "CRITICAL").sum()),
            "HIGH": int((severity == "HIGH").sum()),
            "MEDIUM": int((severity == "MEDIUM").sum()),
            "LOW": int((severity == "LOW").sum())
        }

    # =====================================================
    # CSS
    # =====================================================

    st.markdown("""
    <style>

    /* ---------- KPI cards (main page + detail page) ---------- */

    .st-key-is_main_kpis,
    .st-key-is_detail_kpis {
        width: 100%;
    }

    .st-key-is_main_kpis div[data-testid="stHorizontalBlock"],
    .st-key-is_detail_kpis div[data-testid="stHorizontalBlock"] {
        gap: 10px !important;
        align-items: stretch !important;
    }

    .st-key-is_main_kpis div[data-testid="stColumn"],
    .st-key-is_detail_kpis div[data-testid="stColumn"] {
        min-width: 0 !important;
    }

    .st-key-is_main_kpis div[data-testid="stButton"],
    .st-key-is_detail_kpis div[data-testid="stButton"] {
        width: 100% !important;
    }

    .st-key-is_main_kpis div[data-testid="stButton"] button,
    .st-key-is_detail_kpis div[data-testid="stButton"] button {
        box-sizing: border-box !important;
        width: 100% !important;
        height: 96px !important;
        min-height: 96px !important;
        padding: 9px 5px !important;
        border: 1px solid #E5E7EB !important;
        border-top: 5px solid #006747 !important;
        border-radius: 13px !important;
        background: #FFFFFF !important;
        color: #111827 !important;
        box-shadow: 0 4px 12px rgba(0,0,0,.07) !important;
        display: flex !important;
        align-items: center !important;
        justify-content: center !important;
        text-align: center !important;
        font-family: "Segoe UI", Arial, sans-serif !important;
        font-size: 12px !important;
        font-weight: 700 !important;
    }

    .st-key-is_main_kpis div[data-testid="stButton"] button p,
    .st-key-is_detail_kpis div[data-testid="stButton"] button p {
        margin: 0 !important;
        padding: 0 !important;
        width: 100% !important;
        white-space: pre-line !important;
        overflow-wrap: break-word !important;
        word-break: normal !important;
        text-align: center !important;
        line-height: 1.3 !important;
        font-size: 12px !important;
        font-weight: 700 !important;
        color: inherit !important;
    }

    .st-key-is_main_kpis div[data-testid="stButton"] button:hover,
    .st-key-is_detail_kpis div[data-testid="stButton"] button:hover {
        background: #F0F8F4 !important;
        transform: translateY(-2px);
        box-shadow: 0 7px 16px rgba(0,103,71,.12) !important;
    }

    /* ---------- headings ---------- */

    .is-summary-heading {
        color: #006747;
        font-size: 22px;
        font-weight: 750;
        margin: 14px 0 4px;
        overflow-wrap: anywhere;
    }

    .is-summary-subtitle {
        color: #64748B;
        font-size: 13px;
        margin-bottom: 12px;
        overflow-wrap: anywhere;
    }

    /* ---------- SUMMARY TABLE ----------
       Header row and every application row use exactly the same
       box model (1px border + 8px padding + 6px gap), and every
       count column has the same width, so all boxes are equal. */

    .st-key-is_summary_head div[data-testid="stHorizontalBlock"],
    [class*="st-key-is_summary_row_"] div[data-testid="stHorizontalBlock"] {
        box-sizing: border-box !important;
        width: 100% !important;
        gap: 6px !important;
        align-items: center !important;
        padding: 8px !important;
        border: 1px solid transparent !important;
        border-radius: 12px !important;
    }

    .st-key-is_summary_head div[data-testid="stHorizontalBlock"] {
        padding-top: 0 !important;
        padding-bottom: 0 !important;
    }

    [class*="st-key-is_summary_row_"] div[data-testid="stHorizontalBlock"] {
        background: #FFFFFF;
        border-color: #DDE5E1 !important;
        box-shadow: 0 3px 9px rgba(0,103,71,.05);
    }

    .st-key-is_summary_head div[data-testid="stColumn"],
    [class*="st-key-is_summary_row_"] div[data-testid="stColumn"] {
        min-width: 0 !important;
    }

    .is-summary-header {
        box-sizing: border-box;
        width: 100%;
        height: 44px;
        display: flex;
        align-items: center;
        justify-content: center;
        background: linear-gradient(135deg,#013D2B,#006747,#008A5A);
        color: #FFFFFF;
        border-radius: 8px;
        padding: 4px 2px;
        text-align: center;
        font-size: 9px;
        line-height: 1.2;
        font-weight: 800;
        white-space: normal;
        overflow-wrap: break-word;
        word-break: normal;
    }

    .is-count-box {
        box-sizing: border-box;
        width: 100%;
        height: 64px;
        padding: 5px 2px;
        text-align: center;
        border: 1px solid #E2E8F0;
        border-radius: 8px;
        display: flex;
        flex-direction: column;
        align-items: center;
        justify-content: center;
        gap: 3px;
        overflow: hidden;
        background: #F8FAFC;
    }

    .is-count-number {
        font-size: 17px;
        line-height: 1.1;
        font-weight: 800;
        color: #1F2937;
    }

    .is-count-label {
        font-size: 8.5px;
        line-height: 1.2;
        font-weight: 800;
        color: #64748B;
        white-space: normal;
        overflow-wrap: break-word;
        word-break: normal;
    }

    .is-count-critical   { color:#991B1B; background:#FEF2F2; }
    .is-count-high       { color:#B91C1C; background:#FFF1F2; }
    .is-count-medium     { color:#92400E; background:#FFFBEB; }
    .is-count-low        { color:#047857; background:#ECFDF5; }
    .is-count-fixed      { color:#166534; background:#DCFCE7; }
    .is-count-revalidation { color:#5B21B6; background:#EDE9FE; }
    .is-count-progress   { color:#92400E; background:#FEF3C7; }

    /* application name button: same height as the count boxes,
       full name visible (up to 3 lines, full text in tooltip) */

    [class*="st-key-is_summary_row_"] div[data-testid="stButton"] {
        width: 100% !important;
    }

    [class*="st-key-is_summary_row_"] div[data-testid="stButton"] button {
        box-sizing: border-box !important;
        width: 100% !important;
        height: 64px !important;
        min-height: 64px !important;
        padding: 6px 10px !important;
        background: #F0F8F4 !important;
        color: #006747 !important;
        border: 1px solid #C8DED3 !important;
        border-radius: 8px !important;
        display: flex !important;
        align-items: center !important;
        justify-content: flex-start !important;
        text-align: left !important;
    }

    [class*="st-key-is_summary_row_"] div[data-testid="stButton"] button div {
        width: 100% !important;
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: clip !important;
    }

    [class*="st-key-is_summary_row_"] div[data-testid="stButton"] button p {
        margin: 0 !important;
        padding: 0 !important;
        text-align: left !important;
        font-size: 12.5px !important;
        font-weight: 700 !important;
        line-height: 1.25 !important;
        white-space: normal !important;
        overflow-wrap: break-word !important;
        word-break: normal !important;
        display: -webkit-box !important;
        -webkit-box-orient: vertical !important;
        -webkit-line-clamp: 3 !important;
        overflow: hidden !important;
        text-overflow: ellipsis !important;
    }

    [class*="st-key-is_summary_row_"] div[data-testid="stButton"] button:hover {
        background: #E0F0E8 !important;
        border-color: #006747 !important;
    }

    /* ---------- issue table ---------- */

    .is-issues-table-wrapper {
        width: 100%;
        box-sizing: border-box;
        background: #FFFFFF;
        border: 1px solid #DDE5E1;
        border-radius: 14px;
        padding: 6px;
        box-shadow: 0 6px 20px rgba(0,103,71,.08);
        overflow-x: auto;
    }

    .is-issues-table {
        width: 100%;
        min-width: 720px;
        border-collapse: separate;
        border-spacing: 0;
        font-size: 13px;
        table-layout: fixed;
    }

    .is-issues-table thead th {
        background: linear-gradient(135deg,#013D2B,#006747,#008A5A);
        color: #FFFFFF;
        font-weight: 700;
        padding: 13px 10px;
        text-align: left;
        overflow-wrap: anywhere;
    }

    .is-issues-table tbody td {
        padding: 12px 10px;
        color: #1F2937;
        border-bottom: 1px solid #E5E7EB;
        overflow-wrap: anywhere;
        word-break: normal;
        vertical-align: top;
        line-height: 1.55;
    }

    .is-issues-table tbody tr:nth-child(even) td { background: #F8FAFC; }
    .is-issues-table tbody tr:hover td { background: #ECFDF5; }

    .severity-badge,
    .issue-status {
        display: inline-block;
        padding: 5px 8px;
        border-radius: 20px;
        font-size: 11px;
        font-weight: 800;
        overflow-wrap: anywhere;
    }

    .severity-critical { background:#7F1D1D; color:white !important; }
    .severity-high     { background:#FEE2E2; color:#B91C1C !important; }
    .severity-medium   { background:#FEF3C7; color:#92400E !important; }
    .severity-low      { background:#D1FAE5; color:#087443 !important; }

    .issue-fixed        { background:#DCFCE7; color:#166534 !important; }
    .issue-revalidation { background:#EDE9FE; color:#5B21B6 !important; }
    .issue-progress     { background:#FEF3C7; color:#92400E !important; }

    /* ---------- responsive ---------- */

    @media (max-width: 1200px) {
        .is-count-label  { font-size: 7.5px; }
        .is-summary-header { font-size: 8px; }
    }

    @media (max-width: 700px) {

        .st-key-is_main_kpis div[data-testid="stHorizontalBlock"],
        .st-key-is_detail_kpis div[data-testid="stHorizontalBlock"] {
            flex-wrap: wrap !important;
        }

        .st-key-is_main_kpis div[data-testid="stColumn"],
        .st-key-is_detail_kpis div[data-testid="stColumn"] {
            min-width: calc(50% - 8px) !important;
            flex: 1 1 calc(50% - 8px) !important;
        }

        .st-key-is_main_kpis div[data-testid="stButton"] button,
        .st-key-is_detail_kpis div[data-testid="stButton"] button {
            height: 82px !important;
            min-height: 82px !important;
            font-size: 11px !important;
        }

        /* header is redundant on phones: every box carries its label */
        .st-key-is_summary_head {
            display: none !important;
        }

        [class*="st-key-is_summary_row_"] div[data-testid="stHorizontalBlock"] {
            flex-wrap: wrap !important;
        }

        [class*="st-key-is_summary_row_"] div[data-testid="stColumn"] {
            min-width: calc(25% - 6px) !important;
            flex: 1 1 calc(25% - 6px) !important;
        }

        [class*="st-key-is_summary_row_"] div[data-testid="stColumn"]:first-child {
            min-width: 100% !important;
            flex: 1 1 100% !important;
        }

        .is-count-label { font-size: 7px; }
        .is-summary-heading { font-size: 19px; }
    }

    </style>
    """, unsafe_allow_html=True)

    # =====================================================
    # KPI CARDS
    #
    # Main page   : 4 status cards (ALL / FIXED / UNDER REVALIDATION /
    #               FIXATION IN PROGRESS) -> open the detail page.
    #
    # Detail page : status = All  -> 8 cards
    #               status = X    -> ALL + X + 4 severity cards
    #
    #   * Status card   -> selects that status (click again = back to All)
    #   * Severity card -> selects that severity inside the status
    #                      (click again = back to All)
    #   * ALL card      -> shows everything inside the current status
    #
    # Card numbers are always counted inside the selected application
    # and selected status, so they NEVER drop to zero just because you
    # picked a severity.
    # =====================================================

    def render_issue_kpis(data, container_key, key_prefix, main_page=False):

        base_counts = get_issue_counts(data)

        if main_page:
            status = "All"
            severity = "All"
        else:
            status = st.session_state.get("is_issue_status_filter", "All")
            severity = st.session_state.get("is_issue_severity_filter", "All")

            if status not in STATUS_META:
                status = "All"

            if severity not in SEVERITY_OPTIONS:
                severity = "All"

        # Data inside the selected status (used for severity counts)
        if status == "All":
            scope = data
        else:
            scope = data[
                data["Status of Issue"]
                .astype(str)
                .str.strip()
                .str.upper()
                == STATUS_META[status][2]
            ]

        scope_counts = get_issue_counts(scope)

        def status_card(name, count):
            label, suffix, _ = STATUS_META[name]
            return (label, "status", name, count, suffix)

        severity_cards = [
            ("CRITICAL", "severity", "CRITICAL", scope_counts["CRITICAL"], "critical"),
            ("HIGH", "severity", "HIGH", scope_counts["HIGH"], "high"),
            ("MEDIUM", "severity", "MEDIUM", scope_counts["MEDIUM"], "medium"),
            ("LOW", "severity", "LOW", scope_counts["LOW"], "low"),
        ]

        all_status_cards = [
            status_card(name, base_counts[meta[2]])
            for name, meta in STATUS_META.items()
        ]

        if main_page:
            cards = [
                ("ALL", "status", "All", base_counts["All"], "all")
            ] + all_status_cards

        elif status == "All":
            cards = [
                ("ALL", "all", "All", scope_counts["All"], "all")
            ] + all_status_cards + severity_cards

        else:
            cards = [
                ("ALL", "all", "All", scope_counts["All"], "all"),
                status_card(status, scope_counts["All"])
            ] + severity_cards

        def is_selected(kind, value):
            if main_page:
                return False
            if kind == "all":
                return severity == "All"
            if kind == "status":
                return status == value
            return severity == value

        # Per-card accent colour + highlight for the selected cards
        css_rules = []

        for label, kind, value, count, suffix in cards:
            selector = (
                f'.st-key-{container_key} .st-key-{key_prefix}_{suffix} '
                f'div[data-testid="stButton"] button'
            )

            rule = f"border-top-color:{CARD_ACCENT[suffix]} !important;"

            if is_selected(kind, value):
                rule += (
                    "background:#E3F3EA !important;"
                    "border-left-color:#006747 !important;"
                    "border-right-color:#006747 !important;"
                    "border-bottom-color:#006747 !important;"
                    "box-shadow:0 0 0 2px rgba(0,103,71,.30),"
                    "0 7px 16px rgba(0,103,71,.16) !important;"
                )

            css_rules.append(f"{selector}{{{rule}}}")

        st.markdown(
            "<style>" + "".join(css_rules) + "</style>",
            unsafe_allow_html=True
        )

        with st.container(key=container_key):
            cols = st.columns(len(cards))

            for col, (label, kind, value, count, suffix) in zip(cols, cards):
                with col:
                    button_label = f"{label}\n{count}"
                    button_key = f"{key_prefix}_{suffix}"

                    if main_page:
                        st.button(
                            button_label,
                            key=button_key,
                            use_container_width=True,
                            on_click=is_go_to_details,
                            kwargs={"application": "All", "status": value}
                        )

                    elif kind == "all":
                        st.button(
                            button_label,
                            key=button_key,
                            use_container_width=True,
                            on_click=is_clear_severity
                        )

                    elif kind == "status":
                        st.button(
                            button_label,
                            key=button_key,
                            use_container_width=True,
                            on_click=is_toggle_status,
                            args=(value,)
                        )

                    else:
                        st.button(
                            button_label,
                            key=button_key,
                            use_container_width=True,
                            on_click=is_toggle_severity,
                            args=(value,)
                        )

    # =====================================================
    # SUMMARY VIEW
    # =====================================================

    if st.session_state["is_issue_view"] == "summary":

        render_issue_kpis(
            df.copy(),
            "is_main_kpis",
            "is_main",
            main_page=True
        )

        st.markdown(
            '<div class="is-summary-heading">📊 Issue Summary</div>',
            unsafe_allow_html=True
        )

        st.markdown(
            '<div class="is-summary-subtitle">'
            'Each application has eight issue counts. Click an application '
            'to open its details.'
            '</div>',
            unsafe_allow_html=True
        )

        st.button(
            "📋 All Issues — View Every Category",
            key="is_open_all_issues",
            type="primary",
            use_container_width=True,
            on_click=is_go_to_details,
            kwargs={"application": "All", "status": "All"}
        )

        group_names = sorted(
            df["Application Name"].dropna().unique().tolist(),
            key=str.casefold
        )

        # One wide name column + 8 EQUAL count columns
        widths = [2.6, 1, 1, 1, 1, 1, 1, 1, 1]

        headers = [
            "ISSUE NAME",
            "ALL",
            "FIXED",
            "UNDER REVALIDATION",
            "FIXATION IN PROGRESS",
            "CRITICAL",
            "HIGH",
            "MEDIUM",
            "LOW"
        ]

        with st.container(key="is_summary_head", border=False):
            header_cols = st.columns(widths)

            for col, label in zip(header_cols, headers):
                with col:
                    st.markdown(
                        f'<div class="is-summary-header">{label}</div>',
                        unsafe_allow_html=True
                    )

        summary_specs = [
            ("All", ""),
            ("FIXED", "is-count-fixed"),
            ("UNDER REVALIDATION", "is-count-revalidation"),
            ("FIXATION IN PROGRESS", "is-count-progress"),
            ("CRITICAL", "is-count-critical"),
            ("HIGH", "is-count-high"),
            ("MEDIUM", "is-count-medium"),
            ("LOW", "is-count-low")
        ]

        for index, app_name in enumerate(group_names):

            group_df = df[
                df["Application Name"] == app_name
            ].copy()

            counts = get_issue_counts(group_df)

            with st.container(
                key=f"is_summary_row_{index}",
                border=False
            ):
                row = st.columns(widths)

                with row[0]:
                    st.button(
                        f"📂 {app_name}",
                        key=f"is_group_{index}",
                        use_container_width=True,
                        help=app_name,
                        on_click=is_go_to_details,
                        kwargs={"application": app_name, "status": "All"}
                    )

                for j, (count_key, css_class) in enumerate(summary_specs):
                    with row[j + 1]:
                        st.markdown(
                            f'<div class="is-count-box {css_class}">'
                            f'<div class="is-count-number">{counts[count_key]}</div>'
                            f'<div class="is-count-label">{html.escape(count_key.upper())}</div>'
                            f'</div>',
                            unsafe_allow_html=True
                        )

    # =====================================================
    # DETAIL VIEW
    # =====================================================

    else:

        selected_app = st.session_state["is_issue_application"]

        back_col, title_col = st.columns([1.5, 4])

        with back_col:
            st.button(
                "← Back to Summary",
                key="is_issue_back",
                use_container_width=True,
                on_click=is_go_to_summary
            )

        with title_col:
            title_text = "All Issues" if selected_app == "All" else selected_app

            st.markdown(
                f'<div class="is-summary-heading">📋 {html.escape(title_text)}</div>',
                unsafe_allow_html=True
            )

        if selected_app == "All":
            detail_base_df = df.copy()
        else:
            detail_base_df = df[
                df["Application Name"] == selected_app
            ].copy()

        st.markdown(
            '<div class="is-summary-subtitle">'
            'Click a status card, then a severity card, to narrow the table. '
            'ALL shows everything inside the selected status. '
            'Counts are based on the selected application.'
            '</div>',
            unsafe_allow_html=True
        )

        render_issue_kpis(
            detail_base_df,
            "is_detail_kpis",
            "is_detail",
            main_page=False
        )

        # =================================================
        # FILTER CONTROLS  (same keys the KPI cards write to)
        # =================================================

        f1, f2, f3 = st.columns(3)

        with f1:
            search = st.text_input(
                "Search Issues",
                placeholder="Search application, description, remarks...",
                key="is_issue_search"
            )

        with f2:
            severity_filter = st.selectbox(
                "Severity Filter",
                SEVERITY_OPTIONS,
                key="is_issue_severity_filter"
            )

        with f3:
            status_filter = st.selectbox(
                "Status Filter",
                STATUS_OPTIONS,
                key="is_issue_status_filter"
            )

        # =================================================
        # FILTER TABLE
        # =================================================

        filtered_df = detail_base_df.copy()

        if status_filter != "All":
            filtered_df = filtered_df[
                filtered_df["Status of Issue"].str.upper()
                == status_filter.upper()
            ]

        if severity_filter != "All":
            filtered_df = filtered_df[
                filtered_df["Severity"].str.upper() == severity_filter
            ]

        if search:
            search_mask = pd.Series(False, index=filtered_df.index)

            for col in required_columns:
                search_mask |= filtered_df[col].astype(str).str.contains(
                    search,
                    case=False,
                    na=False,
                    regex=False
                )

            filtered_df = filtered_df[search_mask]

        # =================================================
        # RESULT COUNT + CSV
        # =================================================

        left, right = st.columns([5, 1])

        with left:
            st.markdown(
                f"""
                <div style="
                    background:#EAF5F0;
                    padding:10px 12px;
                    border-radius:9px;
                    color:#006747;
                    font-size:13px;
                    font-weight:700;
                    overflow-wrap:anywhere;">
                    Showing {len(filtered_df)} issue(s)
                    &nbsp; | &nbsp; Status: {html.escape(status_filter)}
                    &nbsp; | &nbsp; Severity: {html.escape(severity_filter)}
                </div>
                """,
                unsafe_allow_html=True
            )

        with right:
            st.download_button(
                "⬇ CSV",
                data=filtered_df.to_csv(index=False).encode("utf-8-sig"),
                file_name="IS_Issues.csv",
                mime="text/csv",
                use_container_width=True
            )

        st.markdown(
            '<div class="is-summary-heading">📋 Issue Details</div>',
            unsafe_allow_html=True
        )

        # =================================================
        # TABLE BADGES
        # =================================================

        def safe_text(value):
            return html.escape(str(value), quote=True)

        def severity_badge(value):
            value = str(value).strip()

            css = {
                "CRITICAL": "severity-critical",
                "HIGH": "severity-high",
                "MEDIUM": "severity-medium",
                "LOW": "severity-low"
            }.get(value.upper(), "")

            return (
                f'<span class="severity-badge {css}">'
                f'{safe_text(value)}</span>'
            )

        def status_badge(value):
            value = str(value).strip()
            upper = value.upper()

            if upper == "FIXED":
                css = "issue-fixed"
            elif upper == "UNDER REVALIDATION":
                css = "issue-revalidation"
            elif upper == "FIXATION IN PROGRESS":
                css = "issue-progress"
            else:
                css = ""

            return (
                f'<span class="issue-status {css}">'
                f'{safe_text(value)}</span>'
            )

        if filtered_df.empty:
            st.info("No issues match the selected filters.")

        else:
            display_df = filtered_df.copy()

            display_df["Application Name"] = display_df[
                "Application Name"
            ].apply(
                lambda x: (
                    '<strong style="color:#006747;">'
                    + safe_text(x)
                    + '</strong>'
                )
            )

            display_df["Severity"] = display_df["Severity"].apply(
                severity_badge
            )

            display_df["Status of Issue"] = display_df[
                "Status of Issue"
            ].apply(status_badge)

            table_html = display_df.to_html(
                index=False,
                escape=False,
                classes="is-issues-table"
            )

            st.markdown(
                f'<div class="is-issues-table-wrapper">'
                f'{table_html}</div>',
                unsafe_allow_html=True
            )

    # =====================================================
    # EDIT / SAVE
    # =====================================================

    st.markdown("---")

    if not st.session_state["is_issues_edit_mode"]:

        if st.button(
            "✏️ Edit IS Issues",
            key="is_issues_edit_button",
            use_container_width=True
        ):
            st.session_state["is_issues_edit_mode"] = True
            st.rerun()

    if st.session_state["is_issues_edit_mode"]:

        st.markdown("### ✏️ Edit IS Issues")

        edited_df = st.data_editor(
            df.copy(),
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            height=500,
            column_config={
                "Severity": st.column_config.SelectboxColumn(
                    "Severity",
                    options=["CRITICAL", "HIGH", "MEDIUM", "LOW"]
                ),
                "Status of Issue": st.column_config.SelectboxColumn(
                    "Status of Issue",
                    options=[
                        "Fixed",
                        "Under Revalidation",
                        "Fixation in Progress"
                    ]
                )
            },
            key="is_issues_editor"
        )

        save_col, close_col = st.columns(2)

        with save_col:
            if st.button(
                "💾 Save Changes",
                key="is_issues_save",
                type="primary",
                use_container_width=True
            ):
                try:
                    from openpyxl import load_workbook

                    edited_df = edited_df[required_columns].fillna("")

                    workbook = load_workbook(file)
                    worksheet = workbook[sheet_name]

                    # Clear old data but preserve rows above the header.
                    for row_num in range(
                        header_row + 2,
                        worksheet.max_row + 1
                    ):
                        for cell in worksheet[row_num]:
                            cell.value = None

                    # Preserve the original header position.
                    for col_num, column_name in enumerate(
                        required_columns,
                        start=1
                    ):
                        worksheet.cell(
                            row=header_row + 1,
                            column=col_num
                        ).value = column_name

                    for row_num, row_values in enumerate(
                        edited_df.itertuples(index=False, name=None),
                        start=header_row + 2
                    ):
                        for col_num, value in enumerate(
                            row_values,
                            start=1
                        ):
                            worksheet.cell(
                                row=row_num,
                                column=col_num
                            ).value = value

                    workbook.save(file)

                    st.success("IS Issues saved successfully.")

                    st.session_state["is_issues_edit_mode"] = False
                    st.session_state.pop("is_issues_editor", None)
                    st.rerun()

                except Exception as e:
                    st.error(f"Unable to save changes: {e}")

        with close_col:
            if st.button(
                "❌ Close Editor",
                key="is_issues_close_editor",
                use_container_width=True
            ):
                st.session_state["is_issues_edit_mode"] = False
                st.session_state.pop("is_issues_editor", None)
                st.rerun()

    # =====================================================
    # SCROLL TO TOP
    # Runs only when the view changed (summary <-> details),
    # exactly like the other pages open from the top.
    # =====================================================

    if st.session_state.get("is_issue_scroll_top", False):
        st.session_state["is_issue_scroll_top"] = False
        st.session_state["is_issue_scroll_nonce"] = (
            st.session_state.get("is_issue_scroll_nonce", 0) + 1
        )
        scroll_main_to_top(
            f"is-issues-{st.session_state['is_issue_scroll_nonce']}"
        )

# =====================================================
# CRPL
# =====================================================

elif page == "CRPL":

    import os
    import pandas as pd

    # =====================================================
    # LOAD CRPL FILE
    # =====================================================

    file = os.path.join(
        os.path.dirname(__file__),
        "data",
        "CRPL_All_Data_Exactly_20.xlsx"
    )

    try:

        raw = pd.read_excel(
            file,
            sheet_name="CRPL",
            header=None
        )

        header_row = None

        for i in range(min(20, len(raw))):

            row = " ".join(
                str(x).lower()
                for x in raw.iloc[i]
                if pd.notna(x)
            )

            if "crf no" in row and "crf name" in row:
                header_row = i
                break

        if header_row is None:

            st.error("CRPL header row not found.")
            st.dataframe(raw.head(20))
            st.stop()

        df = pd.read_excel(
            file,
            sheet_name="CRPL",
            header=header_row
        )

        df.columns = [
            str(x).strip()
            for x in df.columns
        ]

        df = df.dropna(
            how="all"
        ).reset_index(drop=True)

    except Exception as e:

        st.error(f"CRPL file error: {e}")
        st.stop()

    # =====================================================
    # REQUIRED COLUMNS
    # =====================================================

    columns = [
        "CRF No",
        "CRF Name",
        "Stage",
        "CRPL Remarks",
        "NBP Remarks"
    ]

    for col in columns:

        if col not in df.columns:
            df[col] = ""

    df = df[columns].fillna("")

    # =====================================================
    # HEADER
    # =====================================================

    render_header('CRPL MONITORING', '🏦 CRPL', 'CRPL Issues &amp; Progress Tracking', 'CRPL MONITORING')

    # =====================================================
    # FILTERS
    # =====================================================

    st.html("""
    <div style="
    color:#006747;
    font-size:22px;
    font-weight:700;
    margin-top:0;
    margin-bottom:5px;
    font-family:Segoe UI,Arial,sans-serif;">
    🎯 Filters
    </div>
    """)


    c1, c2 = st.columns(2)


    with c1:

        search = st.text_input(
            "Search CRF",
            placeholder="🔍 Search CRF No or CRF Name...",
            key="crpl_search"
        )


    with c2:

        stage_filter = st.selectbox(
            "Stage",
            [
                "All",
                "HOLD",
                "WIP",
                "LIVE",
                "UAT"
            ],
            key="crpl_stage_filter"
        )


    # =====================================================
    # FILTER DATA
    # =====================================================

    filtered_df = df.copy()


    if search:

        filtered_df = filtered_df[
            filtered_df["CRF No"]
            .astype(str)
            .str.contains(
                search,
                case=False,
                na=False
            )
            |
            filtered_df["CRF Name"]
            .astype(str)
            .str.contains(
                search,
                case=False,
                na=False
            )
        ]


    if stage_filter != "All":

        if stage_filter == "LIVE":

            filtered_df = filtered_df[
                filtered_df["Stage"]
                .astype(str)
                .str.upper()
                .isin([
                    "LIVE",
                    "PRODUCTION",
                    "LIVE / PRODUCTION",
                    "LIVE/PRODUCTION"
                ])
            ]

        else:

            filtered_df = filtered_df[
                filtered_df["Stage"]
                .astype(str)
                .str.upper()
                == stage_filter
            ]
    # =====================================================
    # KPI COUNTS
    # =====================================================

    stage = (
        df["Stage"]
        .astype(str)
        .str.strip()
        .str.upper()
    )

    hold_count = (
        stage == "HOLD"
    ).sum()

    wip_count = (
        stage == "WIP"
    ).sum()

    uat_count = (
        stage == "UAT"
    ).sum()

    live_count = stage.isin([
        "LIVE",
        "PRODUCTION",
        "LIVE / PRODUCTION",
        "LIVE/PRODUCTION"
    ]).sum()

    # =====================================================
    # VIP CLICKABLE KPI CARDS
    # =====================================================

    st.markdown("""
    <style>

    /* =====================================================
    KPI CARD CONTAINER
    ===================================================== */

    .st-key-crpl_kpis div[data-testid="stButton"] {
        width:100%;
    }


    /* =====================================================
    BASE CARD
    ===================================================== */

    .st-key-crpl_kpis div[data-testid="stButton"] button {

        width:100% !important;
        min-height:88px !important;

        background:#FFFFFF !important;

        border:1px solid #E5E7EB !important;
        border-radius:14px !important;

        padding:10px 6px !important;

        box-shadow:
            0 4px 12px rgba(0,0,0,.06) !important;

        color:#111827 !important;

        font-size:13px !important;
        font-weight:700 !important;

        font-family:
            "Segoe UI",
            Arial,
            sans-serif !important;

        line-height:1.25 !important;

        white-space:pre-line !important;

        text-align:center !important;

        transition:all .2s ease !important;
    }


    /* =====================================================
    HOVER
    ===================================================== */

    .st-key-crpl_kpis div[data-testid="stButton"] button:hover {

        background:#F8FAFC !important;

        color:#111827 !important;

        transform:translateY(-2px);

        box-shadow:
            0 8px 18px rgba(0,0,0,.10) !important;
    }

    .st-key-crpl_kpis
    div[data-testid="stButton"] button:hover p {

        color:#111827 !important;
    }


    /* =====================================================
    SELECTED CARD
    ===================================================== */

    .st-key-crpl_kpis
    div[data-testid="stButton"] button:focus {

        outline:none !important;

        background:#EAF5F0 !important;

        border:2px solid #006747 !important;

        box-shadow:
            0 0 0 3px rgba(0,103,71,0.12),
            0 8px 18px rgba(0,103,71,0.15) !important;

        color:#006747 !important;
    }

    .st-key-crpl_kpis
    div[data-testid="stButton"] button:focus p {

        color:#006747 !important;

        font-weight:700 !important;
    }


    /* =====================================================
    ALL
    ===================================================== */

    .st-key-crpl_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(1)
    div[data-testid="stButton"] button {

        border-top:5px solid #006747 !important;
    }


    /* =====================================================
    HOLD
    ===================================================== */

    .st-key-crpl_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(2)
    div[data-testid="stButton"] button {

        border-top:5px solid #607D8B !important;
    }


    /* =====================================================
    WIP
    ===================================================== */

    .st-key-crpl_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(3)
    div[data-testid="stButton"] button {

        border-top:5px solid #FF9800 !important;
    }


    /* =====================================================
    LIVE
    ===================================================== */

    .st-key-crpl_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(4)
    div[data-testid="stButton"] button {

        border-top:5px solid #00C853 !important;
    }


    /* =====================================================
    UAT
    ===================================================== */

    .st-key-crpl_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(5)
    div[data-testid="stButton"] button {

        border-top:5px solid #F9A825 !important;
    }


    /* =====================================================
    BUTTON TEXT
    ===================================================== */

    .st-key-crpl_kpis
    div[data-testid="stButton"] button p {

        font-family:
            "Segoe UI",
            Arial,
            sans-serif !important;

        font-size:13px !important;

        font-weight:700 !important;

        line-height:1.3 !important;

        color:#111827 !important;
    }


    /* =====================================================
    REMOVE EXTRA GAPS
    ===================================================== */

    .st-key-crpl_kpis
    div[data-testid="stVerticalBlock"] {

        gap:0 !important;
    }


    /* =====================================================
    COLUMN SPACING
    ===================================================== */

    .st-key-crpl_kpis
    div[data-testid="stHorizontalBlock"] {

        gap:8px !important;
    }

    </style>
    """, unsafe_allow_html=True)


    # =====================================================
    # KPI CARD CONTAINER
    # =====================================================

    with st.container(key="crpl_kpis"):

        c1, c2, c3, c4, c5 = st.columns(5)


        # ALL
        with c1:

            if st.button(
                f"ALL\n{len(df)}",
                key="crpl_all",
                use_container_width=True
            ):
                st.session_state["crpl_stage"] = "All"
                st.rerun()


        # HOLD
        with c2:

            if st.button(
                f"HOLD\n{hold_count}",
                key="crpl_hold",
                use_container_width=True
            ):
                st.session_state["crpl_stage"] = "HOLD"
                st.rerun()


        # WIP
        with c3:

            if st.button(
                f"WIP\n{wip_count}",
                key="crpl_wip",
                use_container_width=True
            ):
                st.session_state["crpl_stage"] = "WIP"
                st.rerun()


        # LIVE
        with c4:

            if st.button(
                f"LIVE\n{live_count}",
                key="crpl_live",
                use_container_width=True
            ):
                st.session_state["crpl_stage"] = "LIVE"
                st.rerun()


        # UAT
        with c5:

            if st.button(
                f"UAT\n{uat_count}",
                key="crpl_uat",
                use_container_width=True
            ):
                st.session_state["crpl_stage"] = "UAT"
                st.rerun()


    st.markdown(
        "<div style='height:8px;'></div>",
        unsafe_allow_html=True
    )
    # =====================================================
    # CARD FILTER
    # =====================================================

    selected_card = st.session_state.get(
        "crpl_stage",
        "All"
    )

    if selected_card != "All":

        if selected_card == "LIVE":

            filtered_df = filtered_df[
                filtered_df["Stage"]
                .astype(str)
                .str.upper()
                .isin([
                    "LIVE",
                    "PRODUCTION",
                    "LIVE / PRODUCTION",
                    "LIVE/PRODUCTION"
                ])
            ]

        else:

            filtered_df = filtered_df[
                filtered_df["Stage"]
                .astype(str)
                .str.upper()
                == selected_card
            ]


    # =====================================================
    # TABLE TITLE
    # =====================================================

    st.html("""
    <div style="
    color:#006747;
    font-size:24px;
    font-weight:700;
    margin-top:2px;
    margin-bottom:5px;
    font-family:Segoe UI,Arial,sans-serif;">
    📋 CRPL Details
    </div>
    """)


    # =====================================================
    # VIP TABLE CSS - GREEN THEME
    # =====================================================

    st.markdown("""
    <style>

    .crpl-table-wrapper {
        background:#FFFFFF;
        border:1px solid #DDE5E1;
        border-radius:16px;
        padding:6px;
        box-shadow:0 6px 20px rgba(0,103,71,.08);
        overflow-x:auto;
    }

    .crpl-table {
        width:100%;
        border-collapse:separate;
        border-spacing:0;
        font-size:14px;
        table-layout:fixed;
    }

    .crpl-table thead th {
        background:linear-gradient(135deg,#013D2B,#006747,#008A5A);
        color:#FFFFFF;
        font-weight:700;
        padding:14px 12px;
        text-align:left;
        border:none;
    }

    .crpl-table thead th:first-child {
        border-top-left-radius:11px;
    }

    .crpl-table thead th:last-child {
        border-top-right-radius:11px;
    }

    .crpl-table tbody td {
        padding:13px 12px;
        color:#1F2937;
        border-bottom:1px solid #E5E7EB;
        background:#FFFFFF;
        white-space:normal !important;
        word-wrap:break-word !important;
        overflow-wrap:anywhere !important;
        vertical-align:top;
        line-height:1.6;
    }

    .crpl-table tbody tr:nth-child(even) td {
        background:#F8FAFC;
    }

    .crpl-table tbody tr:hover td {
        background:#ECFDF5;
    }

    .crf-name {
        font-weight:700;
        color:#006747 !important;
    }

    .stage-badge {
        display:inline-block;
        padding:5px 11px;
        border-radius:20px;
        font-size:11px;
        font-weight:800;
        white-space:nowrap;
    }

    .stage-hold {
        background:#E8F5E9;
        color:#006747;
    }

    .stage-wip {
        background:#D1FAE5;
        color:#087443;
    }

    .stage-uat {
        background:#B7E4C7;
        color:#087443;
    }

    .stage-live {
        background:#DCFCE7;
        color:#166534;
    }

    .stage-default {
        background:#F0FDF4;
        color:#2E7D5B;
    }


    /* =====================================================
    EDITOR
    ===================================================== */

    .crpl-edit-info {
        background:#ECFDF5;
        border:1px solid #B7E4C7;
        border-left:5px solid #006747;
        border-radius:10px;
        padding:9px 12px;
        color:#006747;
        font-size:13px;
        font-weight:600;
        margin-bottom:8px;
    }


    /* =====================================================
    ADD FIELD BOX
    ===================================================== */

    .crpl-field-box {
        background:#FFFFFF;
        border:1px solid #DDE5E1;
        border-radius:12px;
        padding:10px 12px;
        box-shadow:0 4px 12px rgba(0,103,71,.06);
        margin-bottom:8px;
    }

    </style>
    """, unsafe_allow_html=True)


    # =====================================================
    # TABLE DATA
    # =====================================================

    display_df = filtered_df.copy()


    # =====================================================
    # CRF NAME
    # =====================================================

    display_df["CRF Name"] = display_df[
        "CRF Name"
    ].apply(
        lambda x:
        f'<span class="crf-name">{x}</span>'
    )


    # =====================================================
    # STAGE BADGE
    # =====================================================

    def stage_badge(value):

        value = str(value).strip()
        upper = value.upper()

        if upper == "HOLD":

            css = "stage-hold"

        elif upper == "WIP":

            css = "stage-wip"

        elif upper == "UAT":

            css = "stage-uat"

        elif upper in [
            "LIVE",
            "PRODUCTION",
            "LIVE / PRODUCTION",
            "LIVE/PRODUCTION"
        ]:

            css = "stage-live"

        else:

            css = "stage-default"

        return (
            f'<span class="stage-badge {css}">'
            f'{value}'
            f'</span>'
        )


    display_df["Stage"] = display_df[
        "Stage"
    ].apply(stage_badge)


    # =====================================================
    # HTML TABLE
    # =====================================================

    table_html = display_df.to_html(
        index=False,
        escape=False,
        classes="crpl-table"
    )


    st.markdown(
        f"""
    <div class="crpl-table-wrapper">
    {table_html}
    </div>
    """,
        unsafe_allow_html=True
    )


    # =====================================================
    # EDIT CRPL BUTTON
    # =====================================================

    st.markdown(
        "<div style='height:4px;'></div>",
        unsafe_allow_html=True
    )


    if "crpl_edit_mode" not in st.session_state:

        st.session_state["crpl_edit_mode"] = False


    if "crpl_new_field" not in st.session_state:

        st.session_state["crpl_new_field"] = ""


    # =====================================================
    # EDIT BUTTON
    # =====================================================

    if not st.session_state["crpl_edit_mode"]:

        if st.button(
            "✏️ Edit CRPL",
            key="crpl_edit_button",
            type="secondary",
            use_container_width=True
        ):

            st.session_state["crpl_edit_mode"] = True

            st.rerun()


    # =====================================================
    # EDIT MODE
    # =====================================================

    if st.session_state["crpl_edit_mode"]:

        st.markdown("""
    <h2 style="
    color:#006747;
    font-size:24px;
    font-weight:700;
    margin-top:14px;
    margin-bottom:8px;">
    ✏️ Edit CRPL
    </h2>
    """, unsafe_allow_html=True)


        st.markdown("""
    <div class="crpl-edit-info">
    ✏️ Edit existing records, add new records, or create a new field/column.
    </div>
    """, unsafe_allow_html=True)


        # =================================================
        # ADD NEW FIELD
        # =================================================

        st.markdown("""
    <h3 style="
    color:#006747;
    font-size:19px;
    font-weight:700;
    margin-top:10px;
    margin-bottom:6px;">
    ➕ Add New Field
    </h3>
    """, unsafe_allow_html=True)


        field_col1, field_col2 = st.columns([3, 1])


        with field_col1:

            new_field = st.text_input(
                "New Field Name",
                placeholder="e.g. Vendor Remarks",
                key="crpl_new_field_input"
            )


        with field_col2:

            st.markdown(
                "<div style='height:26px;'></div>",
                unsafe_allow_html=True
            )

            if st.button(
                "➕ Add Field",
                key="crpl_add_field",
                use_container_width=True
            ):

                if new_field.strip():

                    new_field = new_field.strip()


                    if new_field not in df.columns:

                        df[new_field] = ""


                        # Save new field in session
                        st.session_state[
                            "crpl_added_fields"
                        ] = df.columns.tolist()


                        st.success(
                            f"✅ '{new_field}' field added!"
                        )

                        st.rerun()

                    else:

                        st.warning(
                            "⚠️ This field already exists."
                        )

                else:

                    st.warning(
                        "⚠️ Please enter a field name."
                    )


        # =================================================
        # GET CURRENT DATA
        # =================================================

        edit_df = df.copy()


        # =================================================
        # APPLY SEARCH FILTER
        # =================================================

        if search:

            search_mask = pd.Series(
                False,
                index=edit_df.index
            )


            for col in edit_df.columns:

                search_mask = (
                    search_mask
                    |
                    edit_df[col]
                    .astype(str)
                    .str.contains(
                        search,
                        case=False,
                        na=False
                    )
                )


            edit_df = edit_df[
                search_mask
            ]


        # =================================================
        # APPLY STAGE FILTER
        # =================================================

        if stage_filter != "All":

            if stage_filter == "LIVE":

                edit_df = edit_df[
                    edit_df["Stage"]
                    .astype(str)
                    .str.upper()
                    .isin([
                        "LIVE",
                        "PRODUCTION",
                        "LIVE / PRODUCTION",
                        "LIVE/PRODUCTION"
                    ])
                ]

            else:

                edit_df = edit_df[
                    edit_df["Stage"]
                    .astype(str)
                    .str.upper()
                    == stage_filter
                ]


        # =================================================
        # APPLY KPI CARD FILTER
        # =================================================

        selected_card = st.session_state.get(
            "crpl_stage",
            "All"
        )


        if selected_card != "All":

            if selected_card == "LIVE":

                edit_df = edit_df[
                    edit_df["Stage"]
                    .astype(str)
                    .str.upper()
                    .isin([
                        "LIVE",
                        "PRODUCTION",
                        "LIVE / PRODUCTION",
                        "LIVE/PRODUCTION"
                    ])
                ]

            else:

                edit_df = edit_df[
                    edit_df["Stage"]
                    .astype(str)
                    .str.upper()
                    == selected_card
                ]


        # =================================================
        # EDITABLE TABLE
        # =================================================

        edited_df = st.data_editor(
            edit_df,
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            height=500,
            key="crpl_editor"
        )


        # =================================================
        # SAVE / CLOSE
        # =================================================

        save_col, close_col = st.columns(2)


        # =================================================
        # SAVE CHANGES
        # =================================================

        with save_col:

            if st.button(
                "💾 Save Changes",
                type="primary",
                key="crpl_save",
                use_container_width=True
            ):

                try:

                    # -----------------------------------------
                    # READ ORIGINAL EXCEL
                    # -----------------------------------------

                    original = pd.read_excel(
                        file,
                        sheet_name="CRPL",
                        header=header_row
                    )


                    original.columns = [
                        str(x).strip()
                        for x in original.columns
                    ]


                    original = original.fillna("")


                    # -----------------------------------------
                    # EXISTING COLUMNS
                    # -----------------------------------------

                    for col in edited_df.columns:

                        if col not in original.columns:

                            original[col] = ""


                    # -----------------------------------------
                    # UPDATE EXISTING / FILTERED ROWS
                    # -----------------------------------------

                    for idx in edited_df.index:

                        if idx < len(original):

                            for col in edited_df.columns:

                                original.loc[
                                    idx,
                                    col
                                ] = edited_df.loc[
                                    idx,
                                    col
                                ]


                    # -----------------------------------------
                    # HANDLE NEW ROWS
                    # -----------------------------------------

                    original_indexes = set(
                        original.index
                    )


                    for idx in edited_df.index:

                        if idx not in original_indexes:

                            new_row = {}

                            for col in edited_df.columns:

                                new_row[col] = edited_df.loc[
                                    idx,
                                    col
                                ]


                            original = pd.concat(
                                [
                                    original,
                                    pd.DataFrame([new_row])
                                ],
                                ignore_index=True
                            )


                    # -----------------------------------------
                    # SAVE TO EXCEL
                    # -----------------------------------------

                    with pd.ExcelWriter(
                        file,
                        engine="openpyxl",
                        mode="a",
                        if_sheet_exists="replace"
                    ) as writer:

                        original.to_excel(
                            writer,
                            sheet_name="CRPL",
                            index=False
                        )


                    # -----------------------------------------
                    # SUCCESS
                    # -----------------------------------------

                    st.success(
                        "✅ CRPL changes, new rows and new fields saved successfully!"
                    )


                    st.session_state[
                        "crpl_edit_mode"
                    ] = False


                    if "crpl_editor" in st.session_state:

                        del st.session_state[
                            "crpl_editor"
                        ]


                    st.rerun()


                except Exception as e:

                    st.error(
                        f"Save error: {e}"
                    )


        # =================================================
        # CLOSE EDITOR
        # =================================================

        with close_col:

            if st.button(
                "❌ Close Editor",
                key="crpl_close_editor",
                use_container_width=True
            ):

                st.session_state[
                    "crpl_edit_mode"
                ] = False


                if "crpl_editor" in st.session_state:

                    del st.session_state[
                        "crpl_editor"
                    ]


                st.rerun()
# =====================================================
# PAYSYS
# =====================================================

elif page == "PAYSYS":

    import os
    import pandas as pd

    # =====================================================
    # LOAD PAYSYS FILE
    # =====================================================

    file = os.path.join(
        os.path.dirname(__file__),
        "data",
        "PAYSYS_Weekly_Project_Update_04-Sep-2026.xlsx"
    )

    try:

        excel_file = pd.ExcelFile(file)

        sheet_name = excel_file.sheet_names[0]

        raw = pd.read_excel(
            file,
            sheet_name=sheet_name,
            header=None
        )

        header_row = None

        for i in range(min(20, len(raw))):

            row = " ".join(
                str(x).lower()
                for x in raw.iloc[i]
                if pd.notna(x)
            )

            if (
                "uat/live" in row
                and "paysys response" in row
            ):
                header_row = i
                break

        if header_row is None:

            st.error("PAYSYS header row not found.")
            st.dataframe(raw.head(20))
            st.stop()

        df = pd.read_excel(
            file,
            sheet_name=sheet_name,
            header=header_row
        )

        df.columns = [
            str(x).strip()
            for x in df.columns
        ]

        df = df.dropna(
            how="all"
        ).reset_index(drop=True)

    except Exception as e:

        st.error(
            f"PAYSYS file error: {e}"
        )

        st.stop()


    # =====================================================
    # REQUIRED COLUMNS
    # =====================================================

    # =====================================================
    # REQUIRED COLUMNS
    # =====================================================

    columns = [
        "Project / Issue",
        "UAT/Live",
        "Current NBP Remarks",
        "PAYSYS Response",
        "NBP Remarks / Action Required",
        "Last Update Date"
    ]

    for col in columns:

        if col not in df.columns:
            df[col] = ""

    df = df[columns].fillna("")


    # =====================================================
    # HEADER
    # =====================================================

    render_header('PAYSYS MONITORING', '💳 PAYSYS', 'PAYSYS Issues &amp; Progress Tracking', 'PAYSYS MONITORING')


    # =====================================================
    # FILTERS
    # =====================================================

    st.html("""
    <div style="
    color:#006747;
    font-size:22px;
    font-weight:700;
    margin-top:0;
    margin-bottom:5px;
    font-family:Segoe UI,Arial,sans-serif;">
    🎯 Filters
    </div>
    """)


    c1, c2 = st.columns(2)


    with c1:

        search = st.text_input(
            "Search PAYSYS",
            placeholder="🔍 Search PAYSYS remarks, response or status...",
            key="paysys_search"
        )


    with c2:

        stage_filter = st.selectbox(
            "Stage",
            [
                "All",
                "UAT",
                "LIVE"
            ],
            key="paysys_stage_filter"
        )


    # =====================================================
    # FILTER DATA
    # =====================================================

    filtered_df = df.copy()


    if search:

        search_columns = [
            "UAT/Live",
            "Current NBP Remarks",
            "PAYSYS Response",
            "NBP Remarks / Action Required",
            "Last Update Date"
        ]

        search_mask = pd.Series(
            False,
            index=filtered_df.index
        )

        for col in search_columns:

            search_mask = (
                search_mask
                |
                filtered_df[col]
                .astype(str)
                .str.contains(
                    search,
                    case=False,
                    na=False
                )
            )

        filtered_df = filtered_df[
            search_mask
        ]


    if stage_filter != "All":

        filtered_df = filtered_df[
            filtered_df["UAT/Live"]
            .astype(str)
            .str.strip()
            .str.upper()
            == stage_filter
        ]

   # =====================================================
    # =====================================================
    # KPI COUNTS
    # =====================================================

    stage = (
        df["UAT/Live"]
        .astype(str)
        .str.strip()
        .str.upper()
    )

    uat_count = (
        stage == "UAT"
    ).sum()

    live_count = (
        stage.isin([
            "LIVE",
            "PRODUCTION"
        ])
    ).sum()


    # =====================================================
    # VIP CLICKABLE KPI CARDS
    # =====================================================

    st.markdown("""
    <style>

    /* =====================================================
    KPI CARD CONTAINER
    ===================================================== */

    .st-key-paysys_kpis div[data-testid="stButton"] {
        width:100%;
    }


    /* =====================================================
    BASE CARD
    ===================================================== */

    .st-key-paysys_kpis div[data-testid="stButton"] button {

        width:100% !important;
        min-height:88px !important;

        background:#FFFFFF !important;

        border:1px solid #E5E7EB !important;
        border-radius:14px !important;

        padding:10px 6px !important;

        box-shadow:
            0 4px 12px rgba(0,0,0,.06) !important;

        color:#111827 !important;

        font-size:13px !important;
        font-weight:700 !important;

        font-family:
            "Segoe UI",
            Arial,
            sans-serif !important;

        line-height:1.25 !important;

        white-space:pre-line !important;

        text-align:center !important;

        transition:all .2s ease !important;
    }


    /* =====================================================
    HOVER
    ===================================================== */

    .st-key-paysys_kpis div[data-testid="stButton"] button:hover {

        background:#F8FAFC !important;

        color:#111827 !important;

        transform:translateY(-2px);

        box-shadow:
            0 8px 18px rgba(0,0,0,.10) !important;
    }


    .st-key-paysys_kpis
    div[data-testid="stButton"] button:hover p {

        color:#111827 !important;
    }


    /* =====================================================
    SELECTED / FOCUSED CARD
    ===================================================== */

    .st-key-paysys_kpis
    div[data-testid="stButton"] button:focus {

        outline:none !important;

        background:#EAF5F0 !important;

        border:2px solid #006747 !important;

        box-shadow:
            0 0 0 3px rgba(0,103,71,0.12),
            0 8px 18px rgba(0,103,71,0.15) !important;

        color:#006747 !important;
    }


    .st-key-paysys_kpis
    div[data-testid="stButton"] button:focus p {

        color:#006747 !important;

        font-weight:700 !important;
    }


    /* =====================================================
    ALL
    ===================================================== */

    .st-key-paysys_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(1)
    div[data-testid="stButton"] button {

        border-top:5px solid #006747 !important;
    }


    /* =====================================================
    UAT
    ===================================================== */

    .st-key-paysys_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(2)
    div[data-testid="stButton"] button {

        border-top:5px solid #F9A825 !important;
    }


    /* =====================================================
    LIVE
    ===================================================== */

    .st-key-paysys_kpis
    div[data-testid="stHorizontalBlock"]:nth-child(1)
    div[data-testid="stColumn"]:nth-child(3)
    div[data-testid="stButton"] button {

        border-top:5px solid #00C853 !important;
    }


    /* =====================================================
    BUTTON TEXT
    ===================================================== */

    .st-key-paysys_kpis
    div[data-testid="stButton"] button p {

        font-family:
            "Segoe UI",
            Arial,
            sans-serif !important;

        font-size:13px !important;

        font-weight:700 !important;

        line-height:1.3 !important;

        color:#111827 !important;
    }


    /* =====================================================
    COLUMN SPACING
    ===================================================== */

    .st-key-paysys_kpis
    div[data-testid="stHorizontalBlock"] {

        gap:8px !important;
    }


    /* =====================================================
    REMOVE EXTRA GAPS
    ===================================================== */

    .st-key-paysys_kpis
    div[data-testid="stVerticalBlock"] {

        gap:0 !important;
    }

    </style>
    """, unsafe_allow_html=True)


    # =====================================================
    # KPI CARD CONTAINER
    # =====================================================

    with st.container(key="paysys_kpis"):

        c1, c2, c3 = st.columns(3)


        # =================================================
        # ALL
        # =================================================

        with c1:

            if st.button(
                f"ALL\n{len(df)}",
                key="paysys_all",
                use_container_width=True
            ):

                st.session_state["paysys_stage"] = "All"

                st.rerun()


        # =================================================
        # UAT
        # =================================================

        with c2:

            if st.button(
                f"UAT\n{uat_count}",
                key="paysys_uat",
                use_container_width=True
            ):

                st.session_state["paysys_stage"] = "UAT"

                st.rerun()


        # =================================================
        # LIVE
        # =================================================

        with c3:

            if st.button(
                f"LIVE\n{live_count}",
                key="paysys_live",
                use_container_width=True
            ):

                st.session_state["paysys_stage"] = "LIVE"

                st.rerun()


    st.markdown(
        "<div style='height:2px;'></div>",
        unsafe_allow_html=True
    )


    # =====================================================
    # CARD FILTER
    # =====================================================

    selected_card = st.session_state.get(
        "paysys_stage",
        "All"
    )


    if selected_card != "All":

        if selected_card == "LIVE":

            filtered_df = filtered_df[
                filtered_df["UAT/Live"]
                .astype(str)
                .str.strip()
                .str.upper()
                .isin([
                    "LIVE",
                    "PRODUCTION"
                ])
            ]

        else:

            filtered_df = filtered_df[
                filtered_df["UAT/Live"]
                .astype(str)
                .str.strip()
                .str.upper()
                == selected_card
            ]


    # =====================================================
    # TABLE TITLE
    # =====================================================

    st.html("""
    <div style="
    color:#006747;
    font-size:24px;
    font-weight:700;
    margin-top:2px;
    margin-bottom:3px;
    font-family:Segoe UI,Arial,sans-serif;">
    📋 PAYSYS Details
    </div>
    """)


    # =====================================================
    # VIP TABLE CSS - GREEN THEME
    # =====================================================

    st.markdown("""
    <style>

    .paysys-table-wrapper {
        background:#FFFFFF;
        border:1px solid #DDE5E1;
        border-radius:16px;
        padding:6px;
        box-shadow:0 6px 20px rgba(0,103,71,.08);
        overflow:hidden;
    }

    .paysys-table {
        width:100%;
        border-collapse:separate;
        border-spacing:0;
        font-size:14px;
        table-layout:fixed;
    }

    .paysys-table thead th {
        background:linear-gradient(135deg,#013D2B,#006747,#008A5A);
        color:#FFFFFF;
        font-weight:700;
        padding:14px 12px;
        text-align:left;
    }

    .paysys-table thead th:first-child {
        border-top-left-radius:11px;
    }

    .paysys-table thead th:last-child {
        border-top-right-radius:11px;
    }

    .paysys-table tbody td {
        padding:13px 12px;
        color:#1F2937;
        border-bottom:1px solid #E5E7EB;
        background:#FFFFFF;
        white-space:normal !important;
        word-wrap:break-word !important;
        overflow-wrap:anywhere !important;
        vertical-align:top;
        line-height:1.6;
    }

    .paysys-table tbody tr:nth-child(even) td {
        background:#F8FAFC;
    }

    .paysys-table tbody tr:hover td {
        background:#ECFDF5;
    }

    .paysys-name {
        font-weight:700;
        color:#006747 !important;
    }

    .stage-badge {
        display:inline-block;
        padding:5px 11px;
        border-radius:20px;
        font-size:11px;
        font-weight:800;
        white-space:nowrap;
    }

    .stage-uat {
        background:#D1FAE5;
        color:#087443;
    }

    .stage-live {
        background:#DCFCE7;
        color:#166534;
    }

    .stage-default {
        background:#F0FDF4;
        color:#2E7D5B;
    }


    /* =====================================================
    PAYSYS KPI / ACTION BUTTONS
    ===================================================== */

    div.stButton > button {
        background:#006747 !important;
        color:white !important;
        border:1px solid #006747 !important;
        border-radius:10px !important;
        font-weight:700 !important;
    }

    div.stButton > button:hover {
        background:#008A5A !important;
        color:white !important;
        border-color:#008A5A !important;
    }

    </style>
    """, unsafe_allow_html=True)


    # =====================================================
    # TABLE DATA
    # =====================================================

    display_df = filtered_df.copy()


    # =====================================================
    # STAGE BADGE
    # =====================================================

    def stage_badge(value):

        value = str(value).strip()

        upper = value.upper()

        if upper == "UAT":

            css = "stage-uat"

        elif upper in [
            "LIVE",
            "PRODUCTION"
        ]:

            css = "stage-live"

        else:

            css = "stage-default"

        return (
            f'<span class="stage-badge {css}">'
            f'{value}'
            f'</span>'
        )


    display_df["UAT/Live"] = (
        display_df["UAT/Live"]
        .apply(stage_badge)
    )


    # =====================================================
    # HTML TABLE
    # =====================================================

    table_html = display_df.to_html(
        index=False,
        escape=False,
        classes="paysys-table"
    )


    st.markdown(
        f"""
    <div class="paysys-table-wrapper">
    {table_html}
    </div>
    """,
        unsafe_allow_html=True
    )


    # =====================================================
    # EDIT PAYSYS BUTTON
    # =====================================================

    st.markdown(
        "<div style='height:4px;'></div>",
        unsafe_allow_html=True
    )


    if "paysys_edit_mode" not in st.session_state:

        st.session_state[
            "paysys_edit_mode"
        ] = False


    # =====================================================
    # EDIT BUTTON
    # =====================================================

    if not st.session_state["paysys_edit_mode"]:

        if st.button(
            "✏️ Edit PAYSYS",
            key="paysys_edit_button",
            type="secondary",
            use_container_width=True
        ):

            st.session_state[
                "paysys_edit_mode"
            ] = True

            st.rerun()


    # =====================================================
    # EDITOR
    # =====================================================

    if st.session_state["paysys_edit_mode"]:

        st.markdown("""
    <h2 style="
    color:#006747;
    font-size:24px;
    font-weight:700;
    margin-top:14px;
    margin-bottom:8px;">
    ✏️ Edit PAYSYS
    </h2>
    """, unsafe_allow_html=True)


        st.markdown("""
    <div style="background:#ECFDF5;border:1px solid #B7E4C7;border-left:5px solid #006747;border-radius:10px;padding:9px 12px;color:#006747;font-size:13px;font-weight:600;margin-bottom:8px;">
    ✏️ Edit existing records, add new records, or create a new field/column.
    </div>
    """, unsafe_allow_html=True)


        # =================================================
        # ADD NEW FIELD
        # =================================================

        st.markdown("""
    <h3 style="
    color:#006747;
    font-size:19px;
    font-weight:700;
    margin-top:10px;
    margin-bottom:6px;">
    ➕ Add New Field
    </h3>
    """, unsafe_allow_html=True)


        field_col1, field_col2 = st.columns([3, 1])


        with field_col1:

            new_field = st.text_input(
                "New Field Name",
                placeholder="e.g. Vendor Remarks",
                key="paysys_new_field_input"
            )


        with field_col2:

            st.markdown(
                "<div style='height:26px;'></div>",
                unsafe_allow_html=True
            )

            if st.button(
                "➕ Add Field",
                key="paysys_add_field",
                use_container_width=True
            ):

                if new_field.strip():

                    new_field = new_field.strip()


                    if new_field not in df.columns:

                        df[new_field] = ""


                        st.session_state[
                            "paysys_added_fields"
                        ] = df.columns.tolist()


                        st.success(
                            f"✅ '{new_field}' field added!"
                        )

                        st.rerun()

                    else:

                        st.warning(
                            "⚠️ This field already exists."
                        )

                else:

                    st.warning(
                        "⚠️ Please enter a field name."
                    )


        # =================================================
        # GET CURRENT DATA
        # =================================================

        edit_df = df.copy()


        # =================================================
        # APPLY SEARCH FILTER
        # =================================================

        if search:

            search_mask = pd.Series(
                False,
                index=edit_df.index
            )


            for col in edit_df.columns:

                search_mask = (
                    search_mask
                    |
                    edit_df[col]
                    .astype(str)
                    .str.contains(
                        search,
                        case=False,
                        na=False
                    )
                )


            edit_df = edit_df[
                search_mask
            ]


        # =================================================
        # APPLY STAGE FILTER
        # =================================================

        if stage_filter != "All":

            if stage_filter == "LIVE":

                edit_df = edit_df[
                    edit_df["UAT/Live"]
                    .astype(str)
                    .str.upper()
                    .isin([
                        "LIVE",
                        "PRODUCTION"
                    ])
                ]

            else:

                edit_df = edit_df[
                    edit_df["UAT/Live"]
                    .astype(str)
                    .str.upper()
                    == stage_filter
                ]


        # =================================================
        # APPLY KPI CARD FILTER
        # =================================================

        selected_card = st.session_state.get(
            "paysys_stage",
            "All"
        )


        if selected_card != "All":

            if selected_card == "LIVE":

                edit_df = edit_df[
                    edit_df["UAT/Live"]
                    .astype(str)
                    .str.upper()
                    .isin([
                        "LIVE",
                        "PRODUCTION"
                    ])
                ]

            else:

                edit_df = edit_df[
                    edit_df["UAT/Live"]
                    .astype(str)
                    .str.upper()
                    == selected_card
                ]


        # =================================================
        # EDITABLE TABLE
        # =================================================

        edited_df = st.data_editor(
            edit_df,
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            height=500,
            disabled=[],
            key="paysys_editor"
        )


        # =================================================
        # SAVE / CLOSE BUTTONS
        # =================================================

        save_col, close_col = st.columns(2)


        # =================================================
        # SAVE CHANGES
        # =================================================

        with save_col:

            if st.button(
                "💾 Save Changes",
                type="primary",
                key="paysys_save",
                use_container_width=True
            ):

                try:

                    # -----------------------------------------
                    # READ ORIGINAL EXCEL
                    # -----------------------------------------

                    original = pd.read_excel(
                        file,
                        sheet_name=sheet_name,
                        header=header_row
                    )


                    original.columns = [
                        str(x).strip()
                        for x in original.columns
                    ]


                    original = original.fillna("")


                    # -----------------------------------------
                    # ADD NEW COLUMNS
                    # -----------------------------------------

                    for col in edited_df.columns:

                        if col not in original.columns:

                            original[col] = ""


                    # -----------------------------------------
                    # UPDATE EXISTING ROWS
                    # -----------------------------------------

                    for idx in edited_df.index:

                        if idx < len(original):

                            for col in edited_df.columns:

                                original.loc[
                                    idx,
                                    col
                                ] = edited_df.loc[
                                    idx,
                                    col
                                ]


                    # -----------------------------------------
                    # SAVE EXCEL
                    # -----------------------------------------

                    with pd.ExcelWriter(
                        file,
                        engine="openpyxl",
                        mode="a",
                        if_sheet_exists="replace"
                    ) as writer:

                        original.to_excel(
                            writer,
                            sheet_name=sheet_name,
                            index=False
                        )


                    # -----------------------------------------
                    # SUCCESS
                    # -----------------------------------------

                    st.success(
                        "✅ PAYSYS changes, new rows and "
                        "new fields saved successfully!"
                    )


                    st.session_state[
                        "paysys_edit_mode"
                    ] = False


                    if "paysys_editor" in st.session_state:

                        del st.session_state[
                            "paysys_editor"
                        ]


                    st.rerun()


                except Exception as e:

                    st.error(
                        f"Save error: {e}"
                    )


        # =================================================
        # CLOSE EDITOR
        # =================================================

        with close_col:

            if st.button(
                "❌ Close Editor",
                key="paysys_close_editor",
                use_container_width=True
            ):

                st.session_state[
                    "paysys_edit_mode"
                ] = False


                if "paysys_editor" in st.session_state:

                    del st.session_state[
                        "paysys_editor"
                    ]


                st.rerun()
# =====================================================
# EXPORT
# =====================================================

elif page == "Export":

    # ==========================================
    # HEADER
    # ==========================================

    render_header('SMARTPAY PROJECT MANAGEMENT', '📑 Executive Report Center', 'Generate, preview and download SmartPay project reports.', 'REPORT CENTER')

   # ==========================================
    # REPORT INFORMATION
    # ==========================================

    st.html("""
    <div style="background:#FFFFFF;border-radius:14px;padding:12px 16px;border:1px solid #DDE5E1;box-shadow:0 4px 12px rgba(0,103,71,.06);margin-bottom:8px;font-family:Segoe UI,Arial,sans-serif;">

    <div style="color:#006747;font-size:18px;font-weight:700;margin-bottom:8px;">
    📋 Report Includes
    </div>

    <div style="color:#374151;font-size:13px;line-height:1.7;">

    <span style="color:#006747;font-weight:700;">✅</span> Dashboard Summary<br>
    <span style="color:#006747;font-weight:700;">✅</span> KPI Overview<br>
    <span style="color:#006747;font-weight:700;">✅</span> Project Details<br>
    <span style="color:#006747;font-weight:700;">✅</span> Team Performance<br>
    <span style="color:#006747;font-weight:700;">✅</span> Analytics Summary<br>
    <span style="color:#006747;font-weight:700;">✅</span> Project Timeline

    </div>

    </div>
    """)


    # ==========================================
    # GENERATED DATE
    # ==========================================

    generated_time = datetime.now().strftime(
        "%d %B %Y  |  %I:%M %p"
    )

    st.html(f"""
    <div style="background:#ECFDF5;border:1px solid #B7E4C7;border-radius:12px;padding:9px 14px;margin-bottom:8px;font-family:Segoe UI,Arial,sans-serif;">

    <div style="color:#006747;font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:1px;">
    Generated On
    </div>

    <div style="color:#006747;font-size:15px;font-weight:700;margin-top:3px;">
    {generated_time}
    </div>

    </div>
    """)


    # ==========================================
    # EXPORT OPTIONS
    # ==========================================

    st.html("""
    <div style="color:#006747;font-size:24px;font-weight:700;margin-top:2px;margin-bottom:5px;font-family:Segoe UI,Arial,sans-serif;">
    📤 Export Reports
    </div>
    """)


    # ==========================================
    # LOAD ALL DATA
    # ==========================================

    # ------------------------------------------
    # SMARTPAY PROJECT DATA
    # ------------------------------------------

    projects_export_df = df.copy()


    # ------------------------------------------
    # CRPL DATA
    # ------------------------------------------

    crpl_file = os.path.join(
        os.path.dirname(__file__),
        "data",
        "CRPL_All_Data_Exactly_20.xlsx"
    )

    try:

        crpl_export_df = pd.read_excel(
            crpl_file,
            sheet_name="CRPL"
        )

    except Exception:

        crpl_export_df = pd.DataFrame()


    # ------------------------------------------
    # PAYSYS DATA
    # ------------------------------------------

    paysys_file = os.path.join(
        os.path.dirname(__file__),
        "data",
        "PAYSYS_Weekly_Project_Update_04-Sep-2026.xlsx"
    )

    try:

        paysys_export_df = pd.read_excel(
            paysys_file
        )

    except Exception:

        paysys_export_df = pd.DataFrame()


    # ==========================================
    # DATA SUMMARY
    # ==========================================

    s1, s2, s3 = st.columns(3)


    with s1:

        st.metric(
            "SmartPay Projects",
            len(projects_export_df)
        )


    with s2:

        st.metric(
            "CRPL Records",
            len(crpl_export_df)
        )


    with s3:

        st.metric(
            "PAYSYS Records",
            len(paysys_export_df)
        )


    st.markdown(
        "<div style='height:4px;'></div>",
        unsafe_allow_html=True
    )


    # ==========================================
    # CREATE CSV FILES
    # ==========================================

    smartpay_csv = projects_export_df.to_csv(
        index=False
    ).encode("utf-8-sig")


    crpl_csv = crpl_export_df.to_csv(
        index=False
    ).encode("utf-8-sig")


    paysys_csv = paysys_export_df.to_csv(
        index=False
    ).encode("utf-8-sig")


    # ==========================================
    # CREATE EXCEL FILE
    # ==========================================

    excel_buffer = BytesIO()


    with pd.ExcelWriter(
        excel_buffer,
        engine="openpyxl"
    ) as writer:

        # --------------------------------------
        # SMARTPAY SHEET
        # --------------------------------------

        projects_export_df.to_excel(
            writer,
            index=False,
            sheet_name="SmartPay Projects"
        )


        # --------------------------------------
        # CRPL SHEET
        # --------------------------------------

        if not crpl_export_df.empty:

            crpl_export_df.to_excel(
                writer,
                index=False,
                sheet_name="CRPL"
            )


        # --------------------------------------
        # PAYSYS SHEET
        # --------------------------------------

        if not paysys_export_df.empty:

            paysys_export_df.to_excel(
                writer,
                index=False,
                sheet_name="PAYSYS"
            )


        # ======================================
        # FORMAT EVERY SHEET
        # ======================================

        for sheet_name, worksheet in writer.sheets.items():

            # ----------------------------------
            # FREEZE HEADER
            # ----------------------------------

            worksheet.freeze_panes = "A2"


            # ----------------------------------
            # AUTO COLUMN WIDTH
            # ----------------------------------

            for column in worksheet.columns:

                max_length = 0

                column_letter = (
                    column[0].column_letter
                )

                for cell in column:

                    try:

                        if cell.value is not None:

                            max_length = max(
                                max_length,
                                len(str(cell.value))
                            )

                    except Exception:

                        pass


                worksheet.column_dimensions[
                    column_letter
                ].width = min(
                    max_length + 3,
                    45
                )
    # ----------------------------------
    # EXCEL TABLE
    # ----------------------------------

    last_row = worksheet.max_row
    last_col = worksheet.max_column


    if last_row > 1 and last_col > 0:

        last_col_letter = get_column_letter(
            last_col
        )


        table_ref = (
            f"A1:{last_col_letter}{last_row}"
        )


        safe_name = (
            sheet_name
            .replace(" ", "")
            .replace("-", "")
            .replace("/", "")
        )


        table = Table(
            displayName=f"{safe_name}Table",
            ref=table_ref
        )


        style = TableStyleInfo(
            name="TableStyleMedium4",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False
        )


        table.tableStyleInfo = style

        worksheet.add_table(table)


    excel_data = excel_buffer.getvalue()


    # ==========================================
    # EXCLUSIVE EXECUTIVE PDF
    # ==========================================

    pdf_buffer = BytesIO()


    pdf_doc = SimpleDocTemplate(
        pdf_buffer,
        pagesize=landscape(A4),
        rightMargin=25,
        leftMargin=25,
        topMargin=20,
        bottomMargin=20
    )


    pdf_styles = getSampleStyleSheet()


    # ==========================================
    # PDF TITLE STYLE
    # ==========================================

    pdf_title_style = ParagraphStyle(
        "PDFTitle",
        parent=pdf_styles["Title"],
        fontSize=22,
        leading=26,
        alignment=TA_CENTER,
        textColor=colors.HexColor("#006747"),
        spaceAfter=8
    )


    # ==========================================
    # PDF HEADING STYLE
    # ==========================================

    pdf_heading_style = ParagraphStyle(
        "PDFHeading",
        parent=pdf_styles["Heading2"],
        fontSize=16,
        leading=19,
        textColor=colors.HexColor("#006747"),
        spaceBefore=8,
        spaceAfter=8
    )


    # ==========================================
    # PDF CELL STYLE
    # ==========================================

    pdf_cell_style = ParagraphStyle(
        "PDFCell",
        parent=pdf_styles["Normal"],
        fontSize=7,
        leading=8
    )


    # ==========================================
    # PDF HEADER STYLE
    # ==========================================

    pdf_header_style = ParagraphStyle(
        "PDFHeader",
        parent=pdf_styles["Normal"],
        fontSize=7,
        leading=8,
        textColor=colors.white,
        fontName="Helvetica-Bold"
    )


    pdf_story = []


    # ==========================================
    # PDF COVER
    # ==========================================

    pdf_story.append(
        Spacer(1, 0.25 * inch)
    )


    pdf_story.append(
        Paragraph(
            "SMARTPAY PROJECT MANAGEMENT",
            pdf_title_style
        )
    )


    pdf_story.append(
        Paragraph(
            "Executive Report",
            ParagraphStyle(
                "PDFSubTitle",
                parent=pdf_styles["Heading2"],
                alignment=TA_CENTER,
                fontSize=15,
                leading=18,
                textColor=colors.HexColor("#006747"),
                spaceAfter=5
            )
        )
    )


    pdf_story.append(
        Spacer(1, 0.12 * inch)
    )


    pdf_story.append(
        Paragraph(
            f"Generated On: "
            f"{datetime.now().strftime('%d %B %Y | %I:%M %p')}",
            ParagraphStyle(
                "PDFDate",
                parent=pdf_styles["Normal"],
                alignment=TA_CENTER,
                fontSize=9,
                textColor=colors.HexColor("#006747")
            )
        )
    )


    pdf_story.append(
        Spacer(1, 0.25 * inch)
    )


    # ==========================================
    # EXECUTIVE SUMMARY
    # ==========================================

    summary_data = [
        ["REPORT", "TOTAL RECORDS"],
        [
            "SmartPay Projects",
            str(len(projects_export_df))
        ],
        [
            "CRPL",
            str(len(crpl_export_df))
        ],
        [
            "PAYSYS",
            str(len(paysys_export_df))
        ]
    ]


    summary_table = PDFTable(
        summary_data,
        colWidths=[
            5 * inch,
            2 * inch
        ]
    )


    summary_table.setStyle(
        TableStyle([
            (
                "BACKGROUND",
                (0, 0),
                (-1, 0),
                colors.HexColor("#006747")
            ),
            (
                "TEXTCOLOR",
                (0, 0),
                (-1, 0),
                colors.white
            ),
            (
                "FONTNAME",
                (0, 0),
                (-1, 0),
                "Helvetica-Bold"
            ),
            (
                "FONTSIZE",
                (0, 0),
                (-1, -1),
                8
            ),
            (
                "ALIGN",
                (1, 0),
                (1, -1),
                "CENTER"
            ),
            (
                "GRID",
                (0, 0),
                (-1, -1),
                0.5,
                colors.HexColor("#B7E4C7")
            ),
            (
                "BACKGROUND",
                (0, 1),
                (-1, -1),
                colors.HexColor("#ECFDF5")
            ),
            (
                "TOPPADDING",
                (0, 0),
                (-1, -1),
                6
            ),
            (
                "BOTTOMPADDING",
                (0, 0),
                (-1, -1),
                6
            )
        ])
    )


    pdf_story.append(
        summary_table
    )


    pdf_story.append(
        PageBreak()
    )


    # ==========================================
    # DATAFRAME → PDF FUNCTION
    # ==========================================

    def dataframe_to_pdf(dataframe, title):

        if dataframe.empty:
            return


        pdf_story.append(
            Paragraph(
                title,
                pdf_heading_style
            )
        )


        # Keep PDF readable
        export_pdf_df = dataframe.copy()


        # Maximum 100 records per section
        export_pdf_df = export_pdf_df.head(100)


        columns = list(
            export_pdf_df.columns
        )


        table_data = []


        # Header
        table_data.append([
            Paragraph(
                str(column),
                pdf_header_style
            )
            for column in columns
        ])


        # Rows
        for _, row in export_pdf_df.iterrows():

            row_data = []


            for value in row:

                if pd.isna(value):
                    value = ""


                value = str(value)


                # Avoid huge cells
                if len(value) > 180:
                    value = value[:180] + "..."


                row_data.append(
                    Paragraph(
                        value,
                        pdf_cell_style
                    )
                )


            table_data.append(
                row_data
            )


        # Dynamic column width
        available_width = 10.5 * inch


        column_count = max(
            len(columns),
            1
        )


        column_width = (
            available_width /
            column_count
        )


        pdf_table = PDFTable(
            table_data,
            repeatRows=1,
            colWidths=[
                column_width
            ] * column_count
        )


        pdf_table.setStyle(
            TableStyle([
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor("#006747")
                ),
                (
                    "TEXTCOLOR",
                    (0, 0),
                    (-1, 0),
                    colors.white
                ),
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.3,
                    colors.HexColor("#B7E4C7")
                ),
                (
                    "VALIGN",
                    (0, 0),
                    (-1, -1),
                    "TOP"
                ),
                (
                    "ROWBACKGROUNDS",
                    (0, 1),
                    (-1, -1),
                    [
                        colors.white,
                        colors.HexColor("#F7FBF9")
                    ]
                ),
                (
                    "LEFTPADDING",
                    (0, 0),
                    (-1, -1),
                    4
                ),
                (
                    "RIGHTPADDING",
                    (0, 0),
                    (-1, -1),
                    4
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    4
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    4
                )
            ])
        )


        pdf_story.append(
            pdf_table
        )


        pdf_story.append(
            Spacer(1, 0.15 * inch)
        )


        pdf_story.append(
            PageBreak()
        )


    # ==========================================
    # ADD DATA TO PDF
    # ==========================================

    dataframe_to_pdf(
        projects_export_df,
        "SmartPay Projects"
    )


    dataframe_to_pdf(
        crpl_export_df,
        "CRPL"
    )


    dataframe_to_pdf(
        paysys_export_df,
        "PAYSYS"
    )


    # ==========================================
    # BUILD PDF
    # ==========================================

    pdf_doc.build(
        pdf_story
    )


    pdf_buffer.seek(0)


    executive_pdf = pdf_buffer.getvalue()

   # ==========================================
    # EXPORT CARDS
    # ==========================================

    e1, e2, e3 = st.columns(3)


    # ==========================================
    # SMARTPAY EXPORT
    # ==========================================

    with e1:

        st.html("""
    <div style="background:#FFFFFF;border-radius:14px;padding:12px 14px;border:1px solid #DDE5E1;border-top:4px solid #006747;box-shadow:0 4px 12px rgba(0,103,71,.06);font-family:Segoe UI,Arial,sans-serif;">

    <div style="color:#006747;font-size:16px;font-weight:700;">
    SmartPay Projects
    </div>

    <div style="color:#6B7280;font-size:12px;margin-top:4px;">
    Download SmartPay project data
    </div>

    </div>
    """)

        st.download_button(
            "⬇ Download SmartPay CSV",
            smartpay_csv,
            "SmartPay_Projects.csv",
            "text/csv",
            use_container_width=True
        )


    # ==========================================
    # EXECUTIVE PDF EXPORT
    # ==========================================

    st.markdown(
        "<div style='height:2px;'></div>",
        unsafe_allow_html=True
    )

    st.html("""
    <div style="background:linear-gradient(135deg,#ECFDF5,#FFFFFF);border-radius:14px;padding:12px 16px;border:1px solid #B7E4C7;border-left:4px solid #006747;box-shadow:0 4px 12px rgba(0,103,71,.06);font-family:Segoe UI,Arial,sans-serif;">

    <div style="color:#006747;font-size:18px;font-weight:700;">
    📕 Exclusive Executive PDF Report
    </div>

    <div style="color:#6B7280;font-size:12px;margin-top:4px;">
    Complete executive PDF containing SmartPay,
    CRPL and PAYSYS project information.
    </div>

    </div>
    """)

    st.download_button(
        "⬇ Download Exclusive Executive PDF",
        executive_pdf,
        "SmartPay_Exclusive_Executive_Report.pdf",
        "application/pdf",
        use_container_width=True
    )


    # ==========================================
    # CRPL EXPORT
    # ==========================================

    with e2:

        st.html("""
    <div style="background:#FFFFFF;border-radius:14px;padding:12px 14px;border:1px solid #DDE5E1;border-top:4px solid #008A5A;box-shadow:0 4px 12px rgba(0,103,71,.06);font-family:Segoe UI,Arial,sans-serif;">

    <div style="color:#008A5A;font-size:16px;font-weight:700;">
    CRPL
    </div>

    <div style="color:#6B7280;font-size:12px;margin-top:4px;">
    Download CRPL vendor data
    </div>

    </div>
    """)

        st.download_button(
            "⬇ Download CRPL CSV",
            crpl_csv,
            "CRPL_Data.csv",
            "text/csv",
            use_container_width=True
        )


    # ==========================================
    # PAYSYS EXPORT
    # ==========================================

    with e3:

        st.html("""
    <div style="background:#FFFFFF;border-radius:14px;padding:12px 14px;border:1px solid #DDE5E1;border-top:4px solid #20A464;box-shadow:0 4px 12px rgba(0,103,71,.06);font-family:Segoe UI,Arial,sans-serif;">

    <div style="color:#20A464;font-size:16px;font-weight:700;">
    PAYSYS
    </div>

    <div style="color:#6B7280;font-size:12px;margin-top:4px;">
    Download PAYSYS vendor data
    </div>

    </div>
    """)

        st.download_button(
            "⬇ Download PAYSYS CSV",
            paysys_csv,
            "PAYSYS_Data.csv",
            "text/csv",
            use_container_width=True
        )


    # ==========================================
    # COMPLETE EXCEL EXPORT
    # ==========================================

    st.markdown(
        "<div style='height:4px;'></div>",
        unsafe_allow_html=True
    )

    st.html("""
    <div style="background:linear-gradient(135deg,#ECFDF5,#FFFFFF);border-radius:14px;padding:12px 16px;border:1px solid #B7E4C7;border-left:4px solid #006747;box-shadow:0 4px 12px rgba(0,103,71,.06);font-family:Segoe UI,Arial,sans-serif;">

    <div style="color:#006747;font-size:18px;font-weight:700;">
    📊 Complete Executive Excel Report
    </div>

    <div style="color:#6B7280;font-size:12px;margin-top:4px;">
    One Excel file containing SmartPay Projects, CRPL and PAYSYS
    in separate worksheets.
    </div>

    </div>
    """)

    st.download_button(
        "⬇ Download Complete Excel Report",
        excel_data,
        "SmartPay_Executive_Data.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )


    st.markdown(
        "<div style='height:4px;'></div>",
        unsafe_allow_html=True
    )

    st.markdown("---")


    # ==========================================
    # REPORT PREVIEW
    # ==========================================

    st.html("""
    <div style="color:#006747;font-size:24px;font-weight:700;margin-top:2px;margin-bottom:5px;font-family:Segoe UI,Arial,sans-serif;">
    👁️ Report Preview
    </div>
    """)


    # ==========================================
    # PREVIEW TABS
    # ==========================================

    preview_projects, preview_crpl, preview_paysys = st.tabs(
        [
            "SmartPay Projects",
            "CRPL",
            "PAYSYS"
        ]
    )


    # ==========================================
    # SMARTPAY PREVIEW
    # ==========================================

    with preview_projects:

        st.html("""
    <div style="color:#006747;font-size:18px;font-weight:700;margin-bottom:5px;font-family:Segoe UI,Arial,sans-serif;">
    SmartPay Project Data
    </div>
    """)

        st.dataframe(
            projects_export_df,
            use_container_width=True,
            hide_index=True,
            height=500
        )


    # ==========================================
    # CRPL PREVIEW
    # ==========================================

    with preview_crpl:

        st.html("""
    <div style="color:#008A5A;font-size:18px;font-weight:700;margin-bottom:5px;font-family:Segoe UI,Arial,sans-serif;">
    CRPL Data
    </div>
    """)

        if not crpl_export_df.empty:

            st.dataframe(
                crpl_export_df,
                use_container_width=True,
                hide_index=True,
                height=500
            )

        else:

            st.warning(
                "CRPL data could not be loaded."
            )


    # ==========================================
    # PAYSYS PREVIEW
    # ==========================================

    with preview_paysys:

        st.html("""
    <div style="color:#20A464;font-size:18px;font-weight:700;margin-bottom:5px;font-family:Segoe UI,Arial,sans-serif;">
    PAYSYS Data
    </div>
    """)

        if not paysys_export_df.empty:

            st.dataframe(
                paysys_export_df,
                use_container_width=True,
                hide_index=True,
                height=500
            )

        else:

            st.warning(
                "PAYSYS data could not be loaded."
            )


    # ==========================================
    # FINAL STATUS
    # ==========================================

    st.success(
        f"Report Ready — "
        f"{len(projects_export_df)} SmartPay Projects | "
        f"{len(crpl_export_df)} CRPL Records | "
        f"{len(paysys_export_df)} PAYSYS Records"
    )

# =====================================================
# NEW PAGES
# =====================================================

elif page == "Calendar":

    sp_render_calendar_page(SP_PROJECTS_DF)

elif page == "User Management":

    sp_render_user_admin(SP_USER)


# =====================================================
# GLOBAL FOOTER (all pages)
# =====================================================

st.markdown("""
<div style="margin-top:26px;padding:12px 20px;border-radius:14px;background:linear-gradient(135deg,#013D2B,#006747);display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;">
<div style="color:white;font-size:12px;font-weight:600;">NBP &nbsp;|&nbsp; SmartPay Project Dashboard &nbsp;|&nbsp; Digital Banking Group</div>
<div style="color:#D1FAE5;font-size:12px;font-style:italic;">DBG Business Banking &nbsp;•&nbsp; Developed by: Muhammad Saad Asif</div>
</div>
""", unsafe_allow_html=True)