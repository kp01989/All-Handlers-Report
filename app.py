import os
import io
import re
import glob
import json
import base64
import zipfile
import urllib.parse
import urllib.request
import urllib.error
from datetime import datetime, timezone, timedelta
from xml.sax.saxutils import escape

import pandas as pd
import numpy as np
import streamlit as st
import xlsxwriter

# ==============================================================================
# CUSTOM SVG BRAND ICON & PAGE CONFIG
# ==============================================================================
APP_LOGO_SVG = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" width="64" height="64">
  <defs>
    <linearGradient id="bgGrad" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#0f172a"/>
      <stop offset="100%" stop-color="#1e3a5f"/>
    </linearGradient>
    <linearGradient id="gemTop" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#e0f2fe"/>
      <stop offset="55%" stop-color="#38bdf8"/>
      <stop offset="100%" stop-color="#2563eb"/>
    </linearGradient>
    <linearGradient id="gemBot" x1="0%" y1="0%" x2="0%" y2="100%">
      <stop offset="0%" stop-color="#60a5fa"/>
      <stop offset="100%" stop-color="#1d4ed8"/>
    </linearGradient>
    <linearGradient id="barGrad" x1="0%" y1="100%" x2="0%" y2="0%">
      <stop offset="0%" stop-color="#10b981"/>
      <stop offset="100%" stop-color="#6ee7b7"/>
    </linearGradient>
  </defs>
  <rect x="2" y="2" width="60" height="60" rx="14" fill="url(#bgGrad)" stroke="#38bdf8" stroke-opacity="0.45" stroke-width="1.8"/>
  <polygon points="20,14 44,14 54,26 32,52 10,26" fill="url(#gemBot)"/>
  <polygon points="20,14 44,14 54,26 10,26" fill="url(#gemTop)"/>
  <polygon points="20,14 32,26 10,26" fill="#bae6fd" fill-opacity="0.45"/>
  <polygon points="44,14 32,26 54,26" fill="#0284c7" fill-opacity="0.45"/>
  <polygon points="23,26 41,26 32,52" fill="#93c5fd" fill-opacity="0.28"/>
  <polyline points="10,26 54,26" stroke="#e0f2fe" stroke-opacity="0.65" stroke-width="1.1"/>
  <polyline points="20,14 23,26 32,52 41,26 44,14" fill="none" stroke="#e0f2fe" stroke-opacity="0.5" stroke-width="1"/>
  <rect x="44" y="45" width="3.5" height="9" rx="1.2" fill="url(#barGrad)"/>
  <rect x="49.5" y="40" width="3.5" height="14" rx="1.2" fill="url(#barGrad)"/>
  <rect x="55" y="34" width="3.5" height="20" rx="1.2" fill="url(#barGrad)"/>
</svg>"""

_PAGE_ICON_URI = "data:image/svg+xml;base64," + base64.b64encode(APP_LOGO_SVG.encode("utf-8")).decode("ascii")

st.set_page_config(
    page_title="Diamond Handlers Analytics",
    page_icon=_PAGE_ICON_URI,
    layout="wide",
    initial_sidebar_state="expanded",
)

# ==============================================================================
# UNIFIED DARK THEME & NATIVE FREEZE PANES CSS
# ==============================================================================
st.markdown(
    """<style>
    @import url('https://fonts.googleapis.com/css2?family=Questrial&display=swap');

    /* Global Century Gothic Font Across Entire App (Icons Safe) */
    :root, html, body, .stApp,
    div[data-testid="stAppViewContainer"],
    div[data-testid="stSidebar"],
    div[data-testid="stHeader"],
    div[data-testid="stMarkdownContainer"],
    div[data-testid="stMetricLabel"],
    div[data-testid="stMetricValue"],
    div[data-testid="stMetricDelta"],
    div[data-testid="stCaptionContainer"],
    div[data-testid="stAlert"],
    div[data-testid="stFileUploader"],
    div[data-testid="stExpander"],
    div[data-testid="stToast"],
    .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6,
    .stApp p, .stApp label, .stApp button, .stApp input, .stApp textarea, .stApp select,
    .stApp th, .stApp td, .stApp li,
    [data-baseweb="select"], [data-baseweb="input"], [data-baseweb="popover"],
    [data-baseweb="menu"], [data-baseweb="tooltip"] {
        font-family: 'Century Gothic', 'Questrial', 'AppleGothic', sans-serif !important;
        --font: 'Century Gothic', 'Questrial', 'AppleGothic', sans-serif;
        --gdg-font-family: 'Century Gothic', 'Questrial', 'AppleGothic', sans-serif;
    }
    span[data-testid="stIconMaterial"],
    .material-symbols-rounded,
    .material-icons {
        font-family: 'Material Symbols Rounded', 'Material Icons' !important;
    }
    header[data-testid="stHeader"] { height: 2.9rem !important; background: transparent !important; }
    .block-container, div[data-testid="stMainBlockContainer"] {
        padding-top: 3.6rem !important; padding-bottom: 0rem !important;
        padding-left: 1.5rem !important; padding-right: 1.5rem !important;
        max-width: 100% !important; width: 100% !important; box-sizing: border-box !important;
    }
    section[data-testid="stMain"] { overflow-y: hidden !important; }
    div[data-testid="stMetricValue"] { font-size: 1.4rem; }

    /* Brand Header Bar (Main Page Top — Frozen Above Tabs) */
    .app-brand-bar {
        position: relative; display: flex; align-items: center; justify-content: center;
        width: 100%; box-sizing: border-box;
        padding: 10px 18px; margin-bottom: 8px;
        background: linear-gradient(135deg, #111827 0%, #17253b 50%, #0f172a 100%);
        border: 1px solid rgba(56, 189, 248, 0.32);
        border-radius: 12px;
        box-shadow: 0 4px 16px rgba(0, 0, 0, 0.42), inset 0 1px 0 rgba(255, 255, 255, 0.07);
    }
    .app-brand-left { display: flex; align-items: center; gap: 13px; }
    .app-brand-logo svg {
        width: 40px; height: 40px; display: block;
        filter: drop-shadow(0 2px 8px rgba(56, 189, 248, 0.35));
    }
    .app-brand-title {
        font-family: 'Century Gothic', 'Segoe UI', Arial, sans-serif;
        font-size: 1.44rem; font-weight: 800; color: #f0f6fc;
        letter-spacing: 0.5px; line-height: 1.15; margin: 0;
        text-shadow: 0 1px 6px rgba(56, 189, 248, 0.18);
    }
    .app-brand-sub {
        font-size: 0.76rem; color: #94a3b8; letter-spacing: 0.9px;
        text-transform: uppercase; margin-top: 2px; font-weight: 600;
    }
    .app-brand-pill {
        position: absolute; right: 16px;
        background: rgba(15, 23, 42, 0.78);
        border: 1px solid rgba(56, 189, 248, 0.35);
        color: #bae6fd; font-size: 0.78rem; font-weight: 600;
        padding: 5px 13px; border-radius: 20px; letter-spacing: 0.35px;
    }

    /* Frozen Top Navigation Bars (Matching Header Navy-Cyan Glass Effect) */
    div.st-key-nav-main-bar, div.st-key-nav-sub-bar {
        width: 100% !important; max-width: 100% !important;
        border-bottom: 1px solid #30363d; padding-bottom: 6px; margin-bottom: 4px;
    }
    div.st-key-nav-main-bar button, div.st-key-nav-sub-bar button {
        border: 1px solid transparent !important; border-radius: 8px !important;
        background: transparent !important; min-height: 36px !important;
        padding: 5px 8px !important; font-size: 12.5px !important;
        font-weight: 600 !important; color: #94a3b8 !important;
        border-bottom: 2px solid transparent !important; transition: all 0.18s ease;
    }
    div.st-key-nav-main-bar button:hover, div.st-key-nav-sub-bar button:hover {
        color: #f0f6fc !important;
        background: rgba(23, 37, 59, 0.55) !important;
        border: 1px solid rgba(56, 189, 248, 0.22) !important;
    }
    div.st-key-nav-main-bar button[kind="primary"],
    div.st-key-nav-main-bar button[data-testid="stBaseButton-primary"],
    div.st-key-nav-sub-bar button[kind="primary"],
    div.st-key-nav-sub-bar button[data-testid="stBaseButton-primary"] {
        color: #f0f6fc !important; font-weight: 700 !important;
        background: linear-gradient(135deg, #111827 0%, #17253b 50%, #0f172a 100%) !important;
        border: 1px solid rgba(56, 189, 248, 0.42) !important;
        border-bottom: 2px solid #38bdf8 !important;
        box-shadow: 0 3px 12px rgba(0, 0, 0, 0.42), 0 0 10px rgba(56, 189, 248, 0.14), inset 0 1px 0 rgba(255, 255, 255, 0.08) !important;
        text-shadow: 0 1px 6px rgba(56, 189, 248, 0.25);
    }

    /* Native Freeze Panes + Uniform 100% Table Width (Without Stretching Buttons) */
    div[class*="st-key-scroll-body-main-"] {
        width: 100% !important; max-width: 100% !important; box-sizing: border-box !important;
        height: calc(100vh - 195px) !important; max-height: calc(100vh - 195px) !important;
        min-height: 300px !important; overflow-y: auto !important; overflow-x: hidden !important;
        padding: 8px 4px 56px 0 !important; scrollbar-gutter: stable;
    }
    div[class*="st-key-scroll-body-reports-"] {
        width: 100% !important; max-width: 100% !important; box-sizing: border-box !important;
        height: calc(100vh - 242px) !important; max-height: calc(100vh - 242px) !important;
        min-height: 300px !important; overflow-y: auto !important; overflow-x: hidden !important;
        padding: 8px 4px 64px 0 !important; scrollbar-gutter: stable;
    }
    div[class*="st-key-scroll-body-main-"] > *, div[class*="st-key-scroll-body-reports-"] > * {
        flex-shrink: 0 !important;
    }
    div[class*="st-key-scroll-body-main-"] div[data-testid="stVerticalBlockBorderWrapper"],
    div[class*="st-key-scroll-body-main-"] div[data-testid="stVerticalBlockBorderWrapper"] > div,
    div[class*="st-key-scroll-body-main-"] div[data-testid="stVerticalBlock"],
    div[class*="st-key-scroll-body-main-"] div[data-testid="stHorizontalBlock"],
    div[class*="st-key-scroll-body-main-"] div[data-testid="stElementContainer"]:has(div[data-testid="stMarkdown"]),
    div[class*="st-key-scroll-body-main-"] div[data-testid="stElementContainer"]:has(div[data-testid="stDataFrame"]),
    div[class*="st-key-scroll-body-main-"] div[data-testid="stElementContainer"]:has(div[data-testid="stDataEditor"]),
    div[class*="st-key-scroll-body-main-"] div[data-testid="stElementContainer"]:has(div[data-testid="stAlert"]),
    div[class*="st-key-scroll-body-main-"] div[data-testid="stElementContainer"]:has(div[data-testid="stExpander"]),
    div[class*="st-key-scroll-body-main-"] div[data-testid="stMarkdown"],
    div[class*="st-key-scroll-body-main-"] div[data-testid="stMarkdownContainer"],
    div[class*="st-key-scroll-body-reports-"] div[data-testid="stVerticalBlockBorderWrapper"],
    div[class*="st-key-scroll-body-reports-"] div[data-testid="stVerticalBlockBorderWrapper"] > div,
    div[class*="st-key-scroll-body-reports-"] div[data-testid="stVerticalBlock"],
    div[class*="st-key-scroll-body-reports-"] div[data-testid="stHorizontalBlock"],
    div[class*="st-key-scroll-body-reports-"] div[data-testid="stElementContainer"]:has(div[data-testid="stMarkdown"]),
    div[class*="st-key-scroll-body-reports-"] div[data-testid="stElementContainer"]:has(div[data-testid="stDataFrame"]),
    div[class*="st-key-scroll-body-reports-"] div[data-testid="stElementContainer"]:has(div[data-testid="stDataEditor"]),
    div[class*="st-key-scroll-body-reports-"] div[data-testid="stElementContainer"]:has(div[data-testid="stAlert"]),
    div[class*="st-key-scroll-body-reports-"] div[data-testid="stElementContainer"]:has(div[data-testid="stExpander"]),
    div[class*="st-key-scroll-body-reports-"] div[data-testid="stMarkdown"],
    div[class*="st-key-scroll-body-reports-"] div[data-testid="stMarkdownContainer"] {
        width: 100% !important; max-width: 100% !important; min-width: 0 !important;
        box-sizing: border-box !important;
    }

    /* Compact Content-Fitted Action Rows, Buttons & Uploaders Across Entire App */
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"]:has(> div[data-testid="stButton"]),
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"]:has(> div[data-testid="stDownloadButton"]) {
        width: fit-content !important; max-width: 100% !important;
    }
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"] div[data-testid="stButton"] button,
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"] div[data-testid="stDownloadButton"] button,
    div[class*="st-key-compact-row-"] div[data-testid="stButton"] button,
    div[class*="st-key-compact-row-"] div[data-testid="stDownloadButton"] button {
        width: auto !important; padding: 0.42rem 1.25rem !important;
        border-radius: 8px !important; font-weight: 600 !important;
    }
    div[class*="st-key-compact-row-"] {
        display: flex !important; flex-direction: row !important; flex-wrap: wrap !important;
        align-items: flex-end !important; gap: 14px !important; width: 100% !important;
    }
    div[class*="st-key-compact-row-"] > div[data-testid="stElementContainer"],
    div[class*="st-key-compact-row-"] > .element-container {
        width: auto !important; max-width: 100% !important; flex: 0 0 auto !important;
    }
    div[class*="st-key-compact-row-"] div[data-testid="stFileUploader"] {
        width: 360px !important; max-width: 100% !important;
    }
    div[class*="st-key-compact-row-"] div[data-testid="stFileUploader"] section {
        padding: 6px 12px !important; min-height: 38px !important;
    }
    div[class*="st-key-scroll-body-"] div[data-testid="stExpander"] div[data-testid="stFileUploader"] {
        max-width: 440px !important;
    }
    /* Sleek Thin Scrollbars (Consistent Edge Alignment) */
    div[class*="st-key-scroll-body-main-"]::-webkit-scrollbar,
    div[class*="st-key-scroll-body-reports-"]::-webkit-scrollbar,
    .rpt-wrap::-webkit-scrollbar { width: 7px; height: 8px; }
    div[class*="st-key-scroll-body-main-"]::-webkit-scrollbar-track,
    div[class*="st-key-scroll-body-reports-"]::-webkit-scrollbar-track,
    .rpt-wrap::-webkit-scrollbar-track { background: #0e1117; }
    div[class*="st-key-scroll-body-main-"]::-webkit-scrollbar-thumb,
    div[class*="st-key-scroll-body-reports-"]::-webkit-scrollbar-thumb,
    .rpt-wrap::-webkit-scrollbar-thumb { background: #30363d; border-radius: 4px; }
    div[class*="st-key-scroll-body-main-"]::-webkit-scrollbar-thumb:hover,
    div[class*="st-key-scroll-body-reports-"]::-webkit-scrollbar-thumb:hover,
    .rpt-wrap::-webkit-scrollbar-thumb:hover { background: #484f58; }

    /* Slicers & Unified Report Tables (Bleed-Free Sticky First Column) */
    .slicer-hdr {
        background: #1c2431; color: #f0f6fc; font-weight: 700; font-size: 13px;
        padding: 5px 10px; border-radius: 5px; border-left: 3px solid #58a6ff;
        margin-bottom: 6px; letter-spacing: 0.3px;
    }
    .rpt-outer {
        display: block; width: 100% !important; max-width: 100% !important;
        box-sizing: border-box; border: 1px solid #30363d; border-radius: 6px;
        overflow: hidden; background: #0e1117; margin-bottom: 20px;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.35);
    }
    .rpt-title, .banner-row {
        background: linear-gradient(90deg, #161b22, #1f2937); color: #f0f6fc;
        font-family: 'Century Gothic', Arial, sans-serif; font-weight: 700;
        border-bottom: 1px solid #30363d; letter-spacing: 0.3px;
    }
    .rpt-title { font-size: 14px; padding: 8px 12px; }
    .banner-row { font-size: 15px; text-align: center; padding: 7px; }
    .rpt-wrap {
        display: block; width: 100% !important; max-width: 100% !important;
        box-sizing: border-box; overflow-x: auto; background: #0e1117;
    }

    table.xl-rpt, table.xl-wide {
        border-collapse: separate; border-spacing: 0;
        font-family: 'Century Gothic', Arial, sans-serif; color: #e6edf3;
    }
    table.xl-rpt { font-size: 12.5px; width: 100% !important; min-width: 100% !important; }
    table.xl-wide { font-size: 12px; width: max-content; min-width: 100% !important; }
    table.xl-rpt th, table.xl-rpt td, table.xl-wide th, table.xl-wide td {
        border-right: 1px solid #262c36; border-bottom: 1px solid #262c36;
        text-align: right; white-space: nowrap;
    }
    table.xl-rpt th, table.xl-rpt td { padding: 6px 10px; }
    table.xl-wide th, table.xl-wide td { padding: 5px 8px; }
    table.xl-rpt th, table.xl-wide th {
        background: #161b22; color: #c9d1d9; text-align: center; font-weight: 700;
    }
    table.xl-rpt thead tr:last-child th, table.xl-wide thead tr:last-child th,
    table.xl-wide thead th[rowspan="2"] { border-bottom: 2px solid #30363d; }

    table.xl-rpt th:first-child, table.xl-rpt td:first-child,
    table.xl-wide th:first-child:not(.h-plus2), table.xl-wide td:first-child {
        position: sticky; left: 0; z-index: 4; text-align: left; font-weight: 700;
        color: #f0f6fc; background: #161b22 !important; border-right: 2px solid #30363d;
        box-shadow: -4px 0 0 0 #161b22, 2px 0 4px rgba(0, 0, 0, 0.35);
    }
    table.xl-rpt th:first-child, table.xl-wide th:first-child:not(.h-plus2) {
        background: #1c2431 !important; z-index: 5;
        box-shadow: -4px 0 0 0 #1c2431, 2px 0 4px rgba(0, 0, 0, 0.35);
    }
    table.xl-rpt tbody tr:nth-child(odd) td, table.xl-wide tbody tr:nth-child(odd) td { background: #0e1117; }
    table.xl-rpt tbody tr:nth-child(even) td, table.xl-wide tbody tr:nth-child(even) td { background: #131720; }
    table.xl-rpt tbody tr:hover td, table.xl-wide tbody tr:hover td { background: #1c2431; }
    table.xl-rpt td.gt-col { background: #17202e !important; font-weight: 700; }

    /* Group Header & Value Colours (Steel Blue, Dusty Red, Forest Green) */
    .h-plus  { background: #161b22 !important; color: #9ab9d4 !important; }
    .h-plus2 { background: #1c2128 !important; color: #a7c2d9 !important; }
    .h-minus { background: #161b22 !important; color: #d69494 !important; }
    .h-minus2 { background: #1c2128 !important; color: #dea5a5 !important; }
    .h-neu   { background: #161b22 !important; color: #d8dee6 !important; }
    .h-neu2  { background: #1c2128 !important; color: #b8c2ce !important; }

    .c-plus { color: #89aecb !important; font-weight: 500; }
    .c-minus, .val-neg { color: #d48484 !important; font-weight: 500; }
    .c-profit, .val-pos { color: #3fa35b !important; font-weight: 600; }
    .c-neu { color: #d8dee6 !important; }

    tr.gt-row td {
        background: #1f2d40 !important; color: #ffffff !important;
        font-weight: 700 !important; font-size: 12.5px;
        border-top: 2px solid #4a6b8a !important; border-bottom: 2px solid #4a6b8a !important;
    }
    table.xl-rpt tr.gt-row td:first-child, table.xl-wide tr.gt-row td:first-child {
        background: #25374f !important; color: #f0f4f8 !important;
        box-shadow: -4px 0 0 0 #25374f, 2px 0 4px rgba(0, 0, 0, 0.35);
    }
    tr.gt-row td.c-plus { color: #a5c4dd !important; }
    tr.gt-row td.c-minus, tr.gt-row td.val-neg { color: #e2a0a0 !important; }
    tr.gt-row td.c-profit, tr.gt-row td.val-pos { color: #5eb876 !important; }
    tr.gt-row td.c-neu { color: #ffffff !important; }
    </style>""",
    unsafe_allow_html=True,
)

# ==============================================================================
# CONSTANTS & MASTER DEFINITIONS
# ==============================================================================
DATA_DIR = "data_store"
RAW_DIR = os.path.join(DATA_DIR, "raw_uploads")
os.makedirs(RAW_DIR, exist_ok=True)

IO_FILE = os.path.join(DATA_DIR, "inward_outward.parquet")
STOCK_FILE = os.path.join(DATA_DIR, "stock.parquet")
REVAL_FILE = os.path.join(DATA_DIR, "revaluation.parquet")
WL_FILE = os.path.join(DATA_DIR, "weight_loss.parquet")
MANUAL_FILE = os.path.join(DATA_DIR, "manual_expense_interest.parquet")
LOG_FILE = os.path.join(DATA_DIR, "upload_logs.parquet")
TEMPLATE_FILE = os.path.join(DATA_DIR, "master_template.xlsx")

PARQUET_SNAPSHOT_FILES = [
    "inward_outward.parquet", "stock.parquet", "revaluation.parquet",
    "weight_loss.parquet", "manual_expense_interest.parquet", "upload_logs.parquet",
]
CLOUD_SYNC_FILES = PARQUET_SNAPSHOT_FILES + ["master_template.xlsx"]
UPLOAD_LOG_COLS = [
    "Upload Date & Time", "Month", "Category", "File Name",
    "Rows", "Weight (Cts)", "Amount ($)", "Mode", "Stored File",
]

GITHUB_REPO_RAW_BASE = "https://raw.githubusercontent.com/kp01989/All-Handlers-Report/main"
GITHUB_TEMPLATE_CANDIDATES = [
    "master_template.xlsx",
    "data_store/master_template.xlsx",
    "Surat Handlers Analysis updated till Nov'2026-27.xlsx",
]

DEFAULT_HANDLERS = [
    "1.00UP-FANCY SHAPE", "1.00UP-RBC", "DOSSIERS-FANCY SHAPE", "DOSSIERS-RBC",
    "MINI-DOSSIER", "HEEREN 29/07/23", "FANCY COLOR", "SALE RETURN ( HK )",
]
MONTHS_LIST = [
    "Nov'2026-27", "Dec'2026-27", "Jan'2026-27", "Feb'2026-27",
    "Mar'2026-27", "Apr'2026-27", "May'2026-27", "Jun'2026-27",
    "Jul'2026-27", "Aug'2026-27", "Sep'2026-27", "Oct'2026-27",
]
STATUS_ORDER = ["Opening", "Purchase", "New Inward", "Transfer (+)", "Sales Invoice", "Transfer (-)", "Closing"]
SHAPE_ORDER = [
    "RBC", "Cushion", "Radiant", "Princess", "Oval", "Pear", "Heart",
    "Emerald", "Marquise", "SqEmerald", "Kite", "Old Miner", "Triple", "Bullet", "FS",
]
SIZE_ORDER_GIO = [
    "0.15 UP", "0.18 UP", "0.23 UP", "0.30 UP", "0.35 UP", "0.40 UP", "0.45 UP",
    "0.50 UP", "0.60 UP", "0.70 UP", "0.80 UP", "0.90 UP", "1.00 UP", "1.50 UP",
    "2.00 UP", "2.50 UP", "3.00 UP", "3.50 UP", "4.00 UP", "5.00 UP", "6.00 UP",
    "7.00 UP", "8.00 UP", "9.00 UP", "10.00 UP",
]
COLOR_ORDER = ["D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "Y", "Fancy Color"]
CLARITY_ORDER = ["FL", "IF", "VVS1", "VVS2", "VS1", "VS2", "SI1", "SI2", "I1", "I2", "I3"]
CUT_GROUP_ORDER = ["3EX", "EX", "VG", "GD", "-"]
FLUO_ORDER = ["NON", "FNT", "MED", "STG", "VST", "-"]

MASTER_IO_COLS = [
    "Stone ID", "Shape", "Weight", "Color", "Clarity", "Cut", "Polish",
    "Symmetry", "Fluo", "Rap $", "Cost Amount $", "Sale/Sold Amount $",
    "Date", "Handler", "Pcs", "Status", "Status Type", "Month",
    "Cl. Month", "Cut Group", "Size", "Out Month", "Rap Total",
]
STOCK_MASTER_COLS = [
    "Stone ID", "Age", "Lab", "Shape", "Weight", "Color", "Clarity",
    "Cut", "Polish", "Symmetry", "Fluo", "Depth %", "Table %",
    "Rap $", "Disc %", "Price $/Cts", "Amount $",
    "Cost Rap $", "Cost Disc %", "Cost $/Cts", "Cost Amount $",
    "Tinge", "Milky", "Certificate", "Stock Status",
    "Table Inclusion", "Side Inclusion", "Upload Date", "Handler",
    "Pcs", "Rap Total", "Cut Group", "Table Black", "Side Black",
    "Tinge Status", "Size Group", "Age Group",
]
SIZE_EDGES = [
    0.01, 0.04, 0.08, 0.15, 0.18, 0.23, 0.30, 0.35, 0.40, 0.45, 0.50, 0.60,
    0.70, 0.80, 0.90, 1.00, 1.50, 2.00, 2.50, 3.00, 3.50, 4.00, 5.00, 6.00,
    7.00, 8.00, 9.00, 10.00, float("inf"),
]
SIZE_LABELS = [
    "0.01 UP", "0.04 UP", "0.08 UP", "0.15 UP", "0.18 UP", "0.23 UP", "0.30 UP",
    "0.35 UP", "0.40 UP", "0.45 UP", "0.50 UP", "0.60 UP", "0.70 UP", "0.80 UP",
    "0.90 UP", "1.00 UP", "1.50 UP", "2.00 UP", "2.50 UP", "3.00 UP", "3.50 UP",
    "4.00 UP", "5.00 UP", "6.00 UP", "7.00 UP", "8.00 UP", "9.00 UP", "10.00 UP",
]
SIZE_DISPLAY_MAP = {
    lbl: f"{lbl} ({SIZE_EDGES[i]:.2f}+)"
    if SIZE_EDGES[i + 1] == float("inf")
    else f"{lbl} ({SIZE_EDGES[i]:.2f} - {round(SIZE_EDGES[i + 1] - 0.01, 2):.2f})"
    for i, lbl in enumerate(SIZE_LABELS)
}
AGE_EDGES = [0, 15, 31, 61, 91, 181, 301, 601, 901, 1201, float("inf")]
AGE_LABELS = [
    "< 15 Days", ">= 15 Days", ">=30 Days", ">=60 Days", ">=90 Days",
    ">=180 Days", ">=300 Days", ">= 500 Days", ">=1000 Days", ">1200 Days",
]
FLUO_ALIASES = [
    "Fluo", "Fluo.", "Flu", "Flu.", "Fluor", "Fluor.",
    "Fluorescence", "Fluorescence Intensity", "Fluo Int", "Fluo Intensity",
    "FLR", "FLR.", "FLR Int", "FLR Intensity", "Flr", "Flr Int", "Fluro", "FL",
]


def format_size_label(val) -> str:
    s = str(val).strip()
    return SIZE_DISPLAY_MAP.get(s, s)


# ==============================================================================
# PERMANENT CLOUD DB AUTO-SYNC (PRIVATE GITHUB DATA REPO)
# ==============================================================================
def _get_cloud_db_config():
    try:
        token = str(st.secrets.get("GITHUB_TOKEN", "")).strip()
        repo = str(st.secrets.get("GITHUB_DATA_REPO", "")).strip().strip("/")
        if token and repo and "/" in repo:
            return token, repo
    except Exception:
        pass
    return "", ""


def _gh_headers(token: str, raw: bool = False) -> dict:
    return {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github.raw+json" if raw else "application/vnd.github+json",
        "User-Agent": "SuratHandlersApp",
    }


def _gh_list_dir(token: str, repo: str, sub_dir: str = DATA_DIR) -> dict:
    url = f"https://api.github.com/repos/{repo}/contents/{urllib.parse.quote(sub_dir, safe='/')}"
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers=_gh_headers(token)), timeout=15) as resp:
            items = json.loads(resp.read().decode("utf-8"))
            if isinstance(items, list):
                return {it["name"]: it["sha"] for it in items if isinstance(it, dict) and "name" in it and "sha" in it}
    except urllib.error.HTTPError as e:
        if e.code != 404:
            raise
    return {}


def _gh_download(token: str, repo: str, rel_path: str, local_path: str) -> bool:
    url = f"https://api.github.com/repos/{repo}/contents/{urllib.parse.quote(rel_path, safe='/')}"
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers=_gh_headers(token, raw=True)), timeout=45) as resp:
            raw = resp.read()
            if raw:
                with open(local_path, "wb") as fp:
                    fp.write(raw)
                return True
    except Exception:
        pass
    return False


def _gh_upload_bytes(rel_path: str, raw_bytes: bytes, commit_msg: str) -> tuple:
    token, repo = _get_cloud_db_config()
    if not token or not repo:
        return False, "Cloud DB secrets not configured"
    folder, fname = os.path.dirname(rel_path), os.path.basename(rel_path)
    try:
        sha = _gh_list_dir(token, repo, folder).get(fname)
        payload = {"message": commit_msg, "content": base64.b64encode(raw_bytes).decode("ascii")}
        if sha:
            payload["sha"] = sha
        url = f"https://api.github.com/repos/{repo}/contents/{urllib.parse.quote(rel_path, safe='/')}"
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            method="PUT",
            headers={**_gh_headers(token), "Content-Type": "application/json"},
        )
        with urllib.request.urlopen(req, timeout=60) as resp:
            return (True, f"Synced {fname} to Cloud DB") if resp.status in (200, 201) else (False, f"HTTP {resp.status}")
    except urllib.error.HTTPError as e:
        return False, f"GitHub API {e.code}: {e.read().decode('utf-8', errors='ignore')[:180]}"
    except Exception as e:
        return False, str(e)


def cloud_db_push_file(local_path: str) -> tuple:
    if not os.path.exists(local_path):
        return False, "Local file missing"
    fname = os.path.basename(local_path)
    with open(local_path, "rb") as fp:
        return _gh_upload_bytes(f"{DATA_DIR}/{fname}", fp.read(), f"Auto-sync {fname}")


def cloud_db_push_raw_file(storage_name: str, raw_bytes: bytes) -> tuple:
    with open(os.path.join(RAW_DIR, storage_name), "wb") as fp:
        fp.write(raw_bytes)
    if not all(_get_cloud_db_config()):
        return True, "Saved locally"
    return _gh_upload_bytes(f"{DATA_DIR}/raw_uploads/{storage_name}", raw_bytes, f"Backup raw {storage_name}")


def cloud_db_fetch_raw_file(storage_name: str):
    if not storage_name or str(storage_name).strip() in ("", "nan", "None"):
        return None
    local_path = os.path.join(RAW_DIR, storage_name)
    if os.path.exists(local_path):
        with open(local_path, "rb") as fp:
            return fp.read()
    token, repo = _get_cloud_db_config()
    if token and repo and _gh_download(token, repo, f"{DATA_DIR}/raw_uploads/{storage_name}", local_path):
        with open(local_path, "rb") as fp:
            return fp.read()
    return None


@st.cache_resource(show_spinner=False)
def hydrate_from_cloud_db_once(token: str, repo: str) -> dict:
    res = {"connected": False, "pulled": [], "error": ""}
    if not token or not repo:
        return res
    try:
        remote_map = _gh_list_dir(token, repo, DATA_DIR)
        res["connected"] = True
        for fname in CLOUD_SYNC_FILES:
            lp = os.path.join(DATA_DIR, fname)
            if fname in remote_map and not os.path.exists(lp):
                if _gh_download(token, repo, f"{DATA_DIR}/{fname}", lp):
                    res["pulled"].append(fname)
    except Exception as e:
        res["error"] = str(e)
    return res


def force_pull_all_from_cloud_db() -> tuple:
    token, repo = _get_cloud_db_config()
    if not token or not repo:
        return [], "Cloud DB secrets not configured"
    try:
        remote_map = _gh_list_dir(token, repo, DATA_DIR)
        pulled = [
            f for f in CLOUD_SYNC_FILES
            if f in remote_map and _gh_download(token, repo, f"{DATA_DIR}/{f}", os.path.join(DATA_DIR, f))
        ]
        _cached_parquet.clear()
        hydrate_from_cloud_db_once.clear()
        return pulled, ""
    except Exception as e:
        return [], str(e)


_CLOUD_TOKEN, _CLOUD_REPO = _get_cloud_db_config()
_CLOUD_BOOT_STATUS = hydrate_from_cloud_db_once(_CLOUD_TOKEN, _CLOUD_REPO)


# ==============================================================================
# UI HELPERS: SLICERS, WEIGHT RANGE FILTER, STYLED TABLES & UPLOAD LOGS
# ==============================================================================
def render_slicer(title: str, options: list, state_key: str, cols_per_row: int = 4) -> list:
    clean_opts = [str(o) for o in options if str(o).strip()]
    if not clean_opts:
        return []
    st.session_state[state_key] = [x for x in st.session_state.get(state_key, []) if x in clean_opts]
    selected = st.session_state[state_key]

    with st.container(border=True):
        h1, h2 = st.columns([5, 1])
        badge = f" ({len(selected)} selected)" if selected else " (All)"
        h1.markdown(f'<div class="slicer-hdr">🎛️ {title}{badge}</div>', unsafe_allow_html=True)
        if h2.button("✖ Clear", key=f"{state_key}__clr", use_container_width=True):
            st.session_state[state_key] = []
            st.rerun()
        for r0 in range(0, len(clean_opts), cols_per_row):
            chunk = clean_opts[r0 : r0 + cols_per_row]
            cols = st.columns(cols_per_row)
            for idx, opt in enumerate(chunk):
                is_act = opt in selected
                if cols[idx].button(opt, key=f"{state_key}__opt_{r0 + idx}", type="primary" if is_act else "secondary", use_container_width=True):
                    cur = list(selected)
                    cur.remove(opt) if is_act else cur.append(opt)
                    st.session_state[state_key] = cur
                    st.rerun()
    return st.session_state[state_key]


def render_weight_range_filter(state_prefix: str, title: str = "Weight Range (Cts)"):
    k_min, k_max = f"{state_prefix}__min_w", f"{state_prefix}__max_w"
    cur_min, cur_max = st.session_state.get(k_min), st.session_state.get(k_max)

    with st.container(border=True):
        h1, h2 = st.columns([5, 1])
        lbl_r = format_weight_range_label(cur_min, cur_max)
        badge = f" ({lbl_r})" if lbl_r else " (All)"
        h1.markdown(f'<div class="slicer-hdr">⚖️ {title}{badge}</div>', unsafe_allow_html=True)
        if h2.button("✖ Clear", key=f"{state_prefix}__wclr", use_container_width=True):
            st.session_state[k_min] = None
            st.session_state[k_max] = None
            st.rerun()

        wc1, wc2 = st.columns(2)
        min_w = wc1.number_input("Min. Weight (Cts)", min_value=0.0, max_value=100.0, value=None, step=0.01, format="%.2f", placeholder="e.g. 0.30", key=k_min)
        max_w = wc2.number_input("Max. Weight (Cts)", min_value=0.0, max_value=100.0, value=None, step=0.01, format="%.2f", placeholder="e.g. 0.49", key=k_max)

    if min_w is not None and max_w is not None and min_w > max_w:
        st.warning("⚠️ Min. Weight is greater than Max. Weight.")
    return min_w, max_w


def apply_weight_range(df: pd.DataFrame, weight_col: str, min_w, max_w) -> pd.DataFrame:
    if df is None or df.empty or not weight_col or weight_col not in df.columns or (min_w is None and max_w is None):
        return df
    w = clean_numeric(df[weight_col])
    mask = pd.Series(True, index=df.index)
    if min_w is not None:
        mask &= w >= (float(min_w) - 1e-6)
    if max_w is not None:
        mask &= w <= (float(max_w) + 1e-6)
    return df[mask]


def format_weight_range_label(min_w, max_w) -> str:
    if min_w is not None and max_w is not None:
        return f"{min_w:.2f}–{max_w:.2f} Cts"
    if min_w is not None:
        return f"≥ {min_w:.2f} Cts"
    if max_w is not None:
        return f"≤ {max_w:.2f} Cts"
    return ""


def render_styled_report_table(df: pd.DataFrame, title: str, fmt_map: dict = None, signed_cols: set = None, highlight_total_col: bool = False) -> str:
    if df.empty:
        return ""
    fmt_map, signed_cols = fmt_map or {}, signed_cols or set()
    cols = list(df.columns)
    html = [f'<div class="rpt-outer"><div class="rpt-title">{escape(title)}</div><div class="rpt-wrap"><table class="xl-rpt"><thead><tr>']
    html.extend(f"<th>{escape(str(c))}</th>" for c in cols)
    html.append("</tr></thead><tbody>")

    for _, row in df.iterrows():
        first_val = str(row.iloc[0]).strip()
        is_gt = first_val.lower() in ("grand total", "total")
        html.append('<tr class="gt-row">' if is_gt else "<tr>")
        for c in cols:
            val, classes = row[c], []
            if highlight_total_col and c == "Grand Total" and not is_gt:
                classes.append("gt-col")
            if isinstance(val, (int, float, np.integer, np.floating)) and not pd.isna(val):
                fv = float(val)
                if c in signed_cols:
                    if fv > 0.004:
                        classes.append("val-pos")
                    elif fv < -0.004:
                        classes.append("val-neg")
                kind = fmt_map.get(c, "")
                if kind == "int":
                    disp = f"{fv:,.0f}"
                elif kind == "cur":
                    disp = f"$ {fv:,.2f}" if abs(fv) > 0.004 else "$ -"
                elif kind == "pct":
                    disp = f"{fv:,.2f}%"
                else:
                    disp = f"{fv:,.2f}"
            else:
                sv = str(val).strip()
                if first_val.upper() in ("SALES DISC %", "AVG. SOLD DISC. %") and c != "Metric" and sv:
                    if sv.startswith("-"):
                        classes.append("val-neg")
                    elif sv not in ("0", "0.00%", ""):
                        classes.append("val-pos")
                disp = escape(sv)
            html.append(f'<td class="{" ".join(classes)}">{disp}</td>' if classes else f"<td>{disp}</td>")
        html.append("</tr>")
    html.append("</tbody></table></div></div>")
    return "".join(html)


def _now_ist_str() -> str:
    return datetime.now(timezone(timedelta(hours=5, minutes=30))).strftime("%d-%b-%Y %I:%M %p")


def _make_raw_storage_name(month_label: str, category: str, orig_filename: str) -> str:
    sm = re.sub(r"[^A-Za-z0-9_-]+", "", str(month_label))
    sc = re.sub(r"[^A-Za-z0-9_-]+", "_", str(category).replace("(+)", "Plus").replace("(-)", "Minus")).strip("_")
    sf = re.sub(r"[^A-Za-z0-9._-]+", "_", str(orig_filename)).strip("_")
    return f"{sm}__{sc}__{sf}"


def _log_and_store_raw(f_obj, upload_ts, month_lbl, category, rows, wt, amt, mode_lbl, sync_warnings) -> dict:
    sname = _make_raw_storage_name(month_lbl, category, f_obj["name"])
    ok_r, msg_r = cloud_db_push_raw_file(sname, f_obj["bytes"])
    if not ok_r:
        sync_warnings.append(f"Raw backup ({f_obj['name']}): {msg_r}")
    return {
        "Upload Date & Time": upload_ts, "Month": month_lbl, "Category": category,
        "File Name": f_obj["name"], "Rows": int(rows),
        "Weight (Cts)": round(float(wt), 2), "Amount ($)": round(float(amt), 2),
        "Mode": mode_lbl, "Stored File": sname,
    }


def append_upload_logs(df_logs: pd.DataFrame, entries: list) -> pd.DataFrame:
    if not entries:
        return df_logs
    new_df = pd.DataFrame(entries)
    for col in UPLOAD_LOG_COLS:
        if col not in new_df.columns:
            new_df[col] = 0 if col in ("Rows", "Weight (Cts)", "Amount ($)") else ""
    new_df = new_df[UPLOAD_LOG_COLS]
    if df_logs is None or df_logs.empty:
        return new_df.reset_index(drop=True)
    base = df_logs.copy()
    for col in UPLOAD_LOG_COLS:
        if col not in base.columns:
            base[col] = 0 if col in ("Rows", "Weight (Cts)", "Amount ($)") else ""
    return (
        pd.concat([base[UPLOAD_LOG_COLS], new_df], ignore_index=True)
        .drop_duplicates(subset=["Month", "Category", "File Name"], keep="last")
        .reset_index(drop=True)
    )


# ==============================================================================
# VECTORIZED DATA HELPERS, CACHED PARQUET STORAGE & PARSERS
# ==============================================================================
def clean_numeric(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0.0)
    return pd.to_numeric(series.astype(str).str.replace(",", "", regex=False).str.strip(), errors="coerce").fillna(0.0)


def assign_size_group(weights: pd.Series) -> pd.Series:
    return pd.cut(clean_numeric(weights), bins=SIZE_EDGES, labels=SIZE_LABELS, right=False).astype(str).replace("nan", "")


def assign_age_group(days: pd.Series) -> pd.Series:
    return pd.cut(clean_numeric(days), bins=AGE_EDGES, labels=AGE_LABELS, right=False).astype(str).replace("nan", "")


def assign_cut_group(df: pd.DataFrame) -> pd.Series:
    cut, pol, sym = [df[c].fillna("").astype(str).str.strip().str.upper() for c in ("Cut", "Polish", "Symmetry")]
    return pd.Series(np.where((cut == "EX") & (pol == "EX") & (sym == "EX"), "3EX", np.where(cut == "", "-", cut)), index=df.index)


def _assign_code(series: pd.Series, codes: tuple, fallback: str) -> pd.Series:
    s = series.fillna("").astype(str).str.strip().str.upper()
    res = pd.Series(fallback, index=series.index)
    for code in codes:
        res = res.mask(s.str.contains(code, regex=False), code)
    return res.mask(s == "", "")


def normalize_master_colors(df: pd.DataFrame, color_col: str = "Color") -> pd.DataFrame:
    if df.empty or color_col not in df.columns:
        return df
    out = df.copy()
    c = pd.Series(
        np.where(out[color_col].fillna("").astype(str).str.strip().str.upper().isin(["FANCY COLOR", "FANCY"]), "Fancy Color", out[color_col].fillna("").astype(str).str.strip()),
        index=out.index,
    ).astype(str).str.strip()
    is_blank = c.str.upper().isin(["", "-", "NAN", "NONE"])
    if "Stone ID" in out.columns and is_blank.any():
        known = out.loc[~is_blank, ["Stone ID"]].assign(__c=c[~is_blank]).drop_duplicates("Stone ID", keep="last").set_index("Stone ID")["__c"]
        c.loc[is_blank] = out.loc[is_blank, "Stone ID"].map(known).fillna(c.loc[is_blank])
        is_blank = c.str.upper().isin(["", "-", "NAN", "NONE"])
    if "Handler" in out.columns and is_blank.any():
        h_fancy = out["Handler"].fillna("").astype(str).str.strip().str.upper().str.contains("FANCY COLOR", regex=False)
        c = c.mask(is_blank & h_fancy, "Fancy Color")
    out[color_col] = c
    return out


def _find_matching_col(df_cols, candidates, is_fluo=False):
    norm_map = {re.sub(r"\s+", " ", str(c).strip()).lower(): c for c in df_cols}
    for cand in candidates:
        k = re.sub(r"\s+", " ", cand.strip()).lower()
        if k in norm_map:
            return norm_map[k]
    if is_fluo:
        for k, orig in norm_map.items():
            if ("flu" in k or "flr" in k) and "color" not in k and "colour" not in k:
                return orig
    return None


def read_excel_smart(uploaded_file, preferred_sheet=None, header=0) -> pd.DataFrame:
    fname = uploaded_file["name"] if isinstance(uploaded_file, dict) else uploaded_file.name
    raw = uploaded_file["bytes"] if isinstance(uploaded_file, dict) else uploaded_file.getvalue()
    if fname.lower().endswith(".csv"):
        try:
            return pd.read_csv(io.BytesIO(raw), header=header)
        except UnicodeDecodeError:
            return pd.read_csv(io.BytesIO(raw), encoding="latin1", header=header)
    bio = io.BytesIO(raw)
    engine = "openpyxl" if raw[:4] == b"PK\x03\x04" else "xlrd"
    xls = pd.ExcelFile(bio, engine=engine)
    sheet = preferred_sheet if (preferred_sheet and preferred_sheet in xls.sheet_names) else ("Sheet" if "Sheet" in xls.sheet_names else xls.sheet_names[0])
    bio.seek(0)
    return pd.read_excel(bio, sheet_name=sheet, header=header, engine=engine)


@st.cache_data(show_spinner=False)
def _cached_parquet(path: str, mtime: float, norm_color: bool = False) -> pd.DataFrame:
    df = pd.read_parquet(path)
    if norm_color and not df.empty:
        col = "Colour" if "Colour" in df.columns else ("Color" if "Color" in df.columns else None)
        if col:
            df = normalize_master_colors(df, col)
    return df


def load_parquet(path: str, norm_color: bool = False) -> pd.DataFrame:
    return _cached_parquet(path, os.path.getmtime(path), norm_color).copy() if os.path.exists(path) else pd.DataFrame()


def save_parquet(df: pd.DataFrame, path: str, sync_cloud: bool = True) -> tuple:
    df_out = df.copy()
    for col in df_out.select_dtypes(include=["object", "string"]).columns:
        df_out[col] = df_out[col].astype(str).replace({"nan": "", "None": ""})
    df_out.to_parquet(path, index=False, compression="lz4")
    _cached_parquet.clear()
    return cloud_db_push_file(path) if (sync_cloud and _CLOUD_TOKEN and _CLOUD_REPO) else (True, "Saved locally")


def build_parquet_snapshot_zip() -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for fn in PARQUET_SNAPSHOT_FILES:
            fp = os.path.join(DATA_DIR, fn)
            if os.path.exists(fp):
                zf.write(fp, arcname=fn)
    return buf.getvalue()


def restore_parquet_snapshot_zip(zip_bytes: bytes) -> list:
    restored = []
    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
        for info in zf.infolist():
            bn = os.path.basename(info.filename)
            if not info.is_dir() and bn.endswith(".parquet"):
                tp = os.path.join(DATA_DIR, bn)
                with open(tp, "wb") as fp:
                    fp.write(zf.read(info.filename))
                if _CLOUD_TOKEN and _CLOUD_REPO:
                    cloud_db_push_file(tp)
                restored.append(bn)
    _cached_parquet.clear()
    return restored


def file_mb(path: str) -> str:
    return f"{os.path.getsize(path) / (1024 * 1024):.2f} MB" if os.path.exists(path) else "0.00 MB"


@st.cache_resource(show_spinner=False)
def _fetch_remote_template_once() -> str:
    for rel in GITHUB_TEMPLATE_CANDIDATES:
        try:
            url = f"{GITHUB_REPO_RAW_BASE}/{urllib.parse.quote(rel, safe='/')}"
            with urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"}), timeout=8) as resp:
                data = resp.read()
                if resp.status == 200 and data[:4] == b"PK\x03\x04":
                    with open(TEMPLATE_FILE, "wb") as fp:
                        fp.write(data)
                    return TEMPLATE_FILE
        except Exception:
            continue
    return ""


def find_master_template():
    for cand in ["master_template.xlsx"] + glob.glob("Surat Handlers*.xlsx") + [TEMPLATE_FILE]:
        if os.path.exists(cand):
            return cand
    fetched = _fetch_remote_template_once()
    return fetched if (fetched and os.path.exists(fetched)) else None


def sync_persistent_uploads(slot_key: str, widget_files):
    store = st.session_state.setdefault("persisted_uploads", {})
    if widget_files:
        store[slot_key] = [{"name": f.name, "bytes": f.getvalue()} for f in widget_files]
    return store.get(slot_key, [])


def clear_persistent_uploads():
    st.session_state["persisted_uploads"] = {}
    for k in ["up_1", "up_2", "up_3", "up_4", "up_5", "up_6", "up_7", "up_8", "up_9"]:
        st.session_state.pop(k, None)


# --- Standardizers for each upload type ---
_BASE_IO_MAP = {
    "Stone ID": ["Stone ID", "Stone #", "Stone No"], "Shape": ["Shape"],
    "Weight": ["Weight", "Cts", "WT", "Carat"], "Color": ["Color", "Colour"], "Clarity": ["Clarity"],
    "Cut": ["Cut"], "Polish": ["Polish", "Pol."], "Symmetry": ["Symmetry", "Sym", "Symm"],
    "Fluo": FLUO_ALIASES, "Handler": ["Handler"],
}


def finalize_io_dataframe(df: pd.DataFrame, status: str, status_type: str, month_label: str, cl_month_label: str) -> pd.DataFrame:
    out = df.copy()
    stone_s = out["Stone ID"].astype(str).str.strip().str.upper()
    mask = ~stone_s.isin(["", "NAN", "NONE", "TOTAL", "GRAND TOTAL"])
    out = out[mask].copy()
    out["Stone ID"] = stone_s[mask]
    for col in ["Shape", "Color", "Clarity", "Cut", "Polish", "Symmetry", "Fluo", "Handler"]:
        out[col] = out.get(col, pd.Series("", index=out.index)).fillna("").astype(str).str.strip()
    for col in ["Weight", "Rap $", "Cost Amount $", "Sale/Sold Amount $"]:
        out[col] = clean_numeric(out[col])
    dt_col = pd.to_datetime(out["Date"], errors="coerce")
    out["Date"], out["Pcs"], out["Status"], out["Status Type"] = dt_col, 1, status, status_type
    out["Month"], out["Cl. Month"] = month_label, cl_month_label
    out["Cut Group"], out["Size"] = assign_cut_group(out), assign_size_group(out["Weight"])
    out["Out Month"] = dt_col.dt.strftime("%b'%Y").fillna("") if status_type == "Outward" else "In Stock"
    out["Rap Total"] = np.round(out["Weight"] * out["Rap $"], 2)
    return normalize_master_colors(out[MASTER_IO_COLS], "Color")


def _parse_io_generic(file, extra_map: dict, status: str, status_type: str, month_label: str, cl_month_label: str, pref_sheet=None) -> pd.DataFrame:
    df = read_excel_smart(file, preferred_sheet=pref_sheet)
    df.columns = [str(c).strip() for c in df.columns]
    full_map = {**_BASE_IO_MAP, **extra_map}
    std = pd.DataFrame(index=df.index)
    for target, cands in full_map.items():
        found = _find_matching_col(df.columns, cands, is_fluo=(target == "Fluo"))
        std[target] = df[found] if found is not None else (0 if ("$" in target or target == "Weight") else "")
    return finalize_io_dataframe(std, status, status_type, month_label, cl_month_label)


def parse_opening_closing(file, month_label, cl_month_label, status="Opening"):
    return _parse_io_generic(file, {
        "Rap $": ["Rap $", "Cost Rap $", "Cost Rap", "Live Rap"],
        "Cost Amount $": ["Cost Amount $", "Cost Amount$", "Cost Amt$"],
        "Sale/Sold Amount $": ["Sale/Sold Amount $", "Amount $", "Web Amt$"],
        "Date": ["Date", "Upload Date"],
    }, status, status, month_label, cl_month_label)


def parse_inward(file, month_label, cl_month_label):
    return _parse_io_generic(file, {
        "Rap $": ["Cost Rap", "LiveRap"], "Cost Amount $": ["Cost Amt$"],
        "Sale/Sold Amount $": ["Web Amt$"], "Date": ["Upload Date"],
    }, "New Inward", "Inward", month_label, cl_month_label, pref_sheet="Sheet")


def parse_purchase(file, month_label, cl_month_label):
    return _parse_io_generic(file, {
        "Rap $": ["Cost Rap"], "Cost Amount $": ["Cost Amt$"],
        "Sale/Sold Amount $": ["Cost Amt$"], "Date": ["Purch Date"],
    }, "Purchase", "Inward", month_label, cl_month_label, pref_sheet="Sheet")


def parse_sales(file, month_label, cl_month_label):
    return _parse_io_generic(file, {
        "Rap $": ["Live Rap"], "Cost Amount $": ["Cost Amount$"],
        "Sale/Sold Amount $": ["Final Net Amount$", "Invoice Amount$"], "Date": ["Inv Date"],
    }, "Sales Invoice", "Outward", month_label, cl_month_label, pref_sheet="Sheet")


def parse_transfer(file, direction: str, month_label: str, cl_month_label: str):
    return _parse_io_generic(file, {
        "Handler": ["Handler To" if direction == "Transfer (+)" else "Handler From"],
        "Rap $": ["Rap $/Cts"], "Cost Amount $": ["Cost Amt$"],
        "Sale/Sold Amount $": ["Tran Amt$", "Sal Amt$"], "Date": ["Date"],
    }, direction, "Inward" if direction == "Transfer (+)" else "Outward", month_label, cl_month_label, pref_sheet="Sheet")


def parse_revaluation(file, month_label: str) -> pd.DataFrame:
    df = read_excel_smart(file)
    df.columns = [str(c).strip() for c in df.columns]
    if "Stone ID" in df.columns:
        s = df["Stone ID"].astype(str).str.strip().str.upper()
        mask = ~s.isin(["", "NAN", "NONE", "TOTAL"])
        df = df[mask].copy()
        df["Stone ID"] = s[mask]
    for c in [
        "Dia. Cts", "Cost Rap$", "Cost Disc%", "Cost $/Cts", "Cost Amount$",
        "New Cost Rap$", "New Cost Disc%", "New Cost $/Cts", "New Cost Amount$",
        "PL Amount$", "PL Percentage", "Stone Age", "Interest Free Days",
    ]:
        if c in df.columns:
            df[c] = clean_numeric(df[c])
    if "Month" not in df.columns or df["Month"].isna().all():
        df["Month"] = month_label
    if "Dia. Cts" in df.columns:
        df["Size"] = assign_size_group(df["Dia. Cts"])
    c_col = "Colour" if "Colour" in df.columns else ("Color" if "Color" in df.columns else None)
    return normalize_master_colors(df, c_col) if c_col else df


def parse_weight_loss(file, month_label: str, existing_io: pd.DataFrame) -> pd.DataFrame:
    df = read_excel_smart(file, header=1)
    df.columns = [str(c).strip() for c in df.columns]
    exp_23 = [
        "Loss Date", "Stone #", "Shape", "Color", "Clarity", "Cut", "Pol.",
        "Sym.", "Flu.", "W Loss Type", "Old Rap $", "Old Cts.", "Old Dis%",
        "Old $/Cts", "Old Amt $", "New Rap $", "New Cts.", "New Dis%",
        "New $/Cts", "New Amt $", "Loss Cts.", "Diff Dis%", "Diff $/Cts",
    ]
    if len(df.columns) >= 23:
        df = df.iloc[:, :23].copy()
        df.columns = exp_23
    s = df["Stone #"].astype(str).str.strip().str.upper()
    mask = ~s.isin(["", "NAN", "NONE", "TOTAL"])
    df = df[mask].copy()
    df["Stone #"] = s[mask]
    for c in exp_23[10:]:
        if c in df.columns:
            df[c] = clean_numeric(df[c])
    df["Month"] = month_label
    if not existing_io.empty and "Stone ID" in existing_io.columns:
        lkp = existing_io[["Stone ID", "Handler"]].drop_duplicates("Stone ID", keep="last").set_index("Stone ID")["Handler"].to_dict()
        df["Handler"] = df["Stone #"].map(lkp).fillna("UNMAPPED")
    else:
        df["Handler"] = "UNMAPPED"
    return df


def parse_current_stock(file, month_label: str) -> pd.DataFrame:
    df = read_excel_smart(file)
    df.columns = [str(c).strip() for c in df.columns]
    aliases = {
        "Stone ID": ["Stone ID", "Stone #", "Stone No"], "Age": ["Age", "Stone Age", "Days"], "Lab": ["Lab"],
        "Shape": ["Shape"], "Weight": ["Weight", "Cts", "WT", "Carat"], "Color": ["Color", "Colour"],
        "Clarity": ["Clarity"], "Cut": ["Cut"], "Polish": ["Polish", "Pol."],
        "Symmetry": ["Symmetry", "Sym", "Symm"], "Fluo": FLUO_ALIASES,
        "Depth %": ["Depth %", "Depth%"], "Table %": ["Table %", "Table%"], "Rap $": ["Rap $", "Live Rap", "Rap"],
        "Disc %": ["Disc %", "Disc%", "Dis%"], "Price $/Cts": ["Price $/Cts", "$/Cts", "Web $/Cts"],
        "Amount $": ["Amount $", "Web Amt$", "Sale/Sold Amount $", "Amount$"],
        "Cost Rap $": ["Cost Rap $", "Cost Rap"], "Cost Disc %": ["Cost Disc %", "Cost Disc%"],
        "Cost $/Cts": ["Cost $/Cts"], "Cost Amount $": ["Cost Amount $", "Cost Amount$", "Cost Amt$"],
        "Tinge": ["Tinge"], "Milky": ["Milky"], "Certificate": ["Certificate", "Cert No", "Report No"],
        "Stock Status": ["Stock Status", "Status"],
        "Table Inclusion": ["Table Inclusion", "Tab. Inc.", "Table Black Inclusion"],
        "Side Inclusion": ["Side Inclusion", "Side Inc.", "Side Black Inclusion"],
        "Upload Date": ["Upload Date", "Date"], "Handler": ["Handler"],
    }
    num_t = {
        "Age", "Weight", "Depth %", "Table %", "Rap $", "Disc %", "Price $/Cts",
        "Amount $", "Cost Rap $", "Cost Disc %", "Cost $/Cts", "Cost Amount $",
    }
    out = pd.DataFrame(index=df.index)
    for tgt, cands in aliases.items():
        found = _find_matching_col(df.columns, cands, is_fluo=(tgt == "Fluo"))
        if found is not None:
            out[tgt] = clean_numeric(df[found]) if tgt in num_t else df[found].fillna("").astype(str).str.strip()
        else:
            out[tgt] = 0.0 if tgt in num_t else ""
    stone_s = out["Stone ID"].astype(str).str.strip().str.upper()
    mask = ~stone_s.isin(["", "NAN", "NONE", "TOTAL", "GRAND TOTAL"])
    out = out[mask].copy()
    out["Stone ID"] = stone_s[mask]
    out["Upload Date"] = pd.to_datetime(out["Upload Date"], errors="coerce")
    out["Pcs"] = 1
    out["Rap Total"] = np.round(out["Weight"] * out["Rap $"], 2)
    out["Cut Group"] = assign_cut_group(out)
    out["Table Black"] = _assign_code(out["Table Inclusion"], ("TB1", "TB2", "TB3"), "No")
    out["Side Black"] = _assign_code(out["Side Inclusion"], ("SB1", "SB2", "SB3"), "No")
    t_up = out["Tinge"].fillna("").astype(str).str.strip().str.upper()
    out["Tinge Status"] = np.where(t_up == "", "", np.where(t_up == "NO", "No Tinge", "Tinge"))
    out["Size Group"] = assign_size_group(out["Weight"])
    out["Age Group"] = assign_age_group(out["Age"])
    out["Month"] = month_label
    return normalize_master_colors(out[STOCK_MASTER_COLS + ["Month"]], "Color")


def stock_to_closing_io(df_stk: pd.DataFrame, next_month: str, cl_month: str) -> pd.DataFrame:
    """Derives exact 23-col Closing / Next-Month Opening rows directly from parsed Current Stock."""
    if df_stk.empty:
        return pd.DataFrame(columns=MASTER_IO_COLS)
    rap_vals = np.where(df_stk["Rap $"] > 0, df_stk["Rap $"], df_stk["Cost Rap $"])
    std = pd.DataFrame({
        "Stone ID": df_stk["Stone ID"],
        "Shape": df_stk["Shape"],
        "Weight": df_stk["Weight"],
        "Color": df_stk["Color"],
        "Clarity": df_stk["Clarity"],
        "Cut": df_stk["Cut"],
        "Polish": df_stk["Polish"],
        "Symmetry": df_stk["Symmetry"],
        "Fluo": df_stk["Fluo"],
        "Rap $": rap_vals,
        "Cost Amount $": df_stk["Cost Amount $"],
        "Sale/Sold Amount $": df_stk["Amount $"],
        "Date": df_stk["Upload Date"],
        "Handler": df_stk["Handler"],
    })
    return finalize_io_dataframe(std, "Opening", "Opening", next_month, cl_month)


def upsert_master(existing_df: pd.DataFrame, new_df: pd.DataFrame, keys: list, replace_matching: bool) -> pd.DataFrame:
    if existing_df.empty:
        return new_df.reset_index(drop=True)
    if replace_matching:
        drop_idx = pd.Series(False, index=existing_df.index)
        for _, row in new_df[keys].drop_duplicates().iterrows():
            cond = pd.Series(True, index=existing_df.index)
            for k in keys:
                cond &= existing_df[k].astype(str) == str(row[k])
            drop_idx |= cond
        existing_df = existing_df[~drop_idx]
    return pd.concat([existing_df, new_df], ignore_index=True)


# ==============================================================================
# MULTI-MONTH LEDGER CALCULATION, HTML & EXCEL EXPORTER
# ==============================================================================
def get_active_ordered_months(df_io, df_reval, df_wl, df_manual) -> list:
    if df_io.empty or "Month" not in df_io.columns:
        return []
    present_m = df_io["Month"].dropna().astype(str).unique().tolist()
    ordered_all = [m for m in MONTHS_LIST if m in present_m] + [m for m in present_m if m not in MONTHS_LIST]
    active_set = set()
    if "Status" in df_io.columns:
        active_set.update(df_io[df_io["Status"].astype(str).str.strip() != "Opening"]["Month"].dropna().astype(str).unique())
    for extra in (df_reval, df_wl):
        if extra is not None and not extra.empty and "Month" in extra.columns:
            active_set.update(extra["Month"].dropna().astype(str).unique())
    if df_manual is not None and not df_manual.empty and "Month" in df_manual.columns:
        nz = df_manual[(clean_numeric(df_manual["Expense ($)"]).abs() > 0) | (clean_numeric(df_manual["Interest ($)"]).abs() > 0)]
        active_set.update(nz["Month"].dropna().astype(str).unique())
    return [m for m in ordered_all if m in active_set] or ordered_all


def build_ledger_table(df_io, df_reval, df_wl, df_manual, month_label, handlers_order, df_stock=None):
    m_io = df_io[df_io["Month"] == month_label]
    cl_io = df_io[(df_io["Cl. Month"] == month_label) & (df_io["Status"] == "Opening")]
    cl_exp = df_io[(df_io["Month"] == month_label) & (df_io["Status"] == "Closing")]
    piv = m_io.pivot_table(index="Handler", columns="Status", values=["Pcs", "Weight", "Cost Amount $", "Sale/Sold Amount $"], aggfunc="sum", fill_value=0.0)

    cl_cost_map = cl_io.groupby("Handler")["Cost Amount $"].sum().to_dict() if not cl_io.empty else {}
    cl_wt_map = cl_io.groupby("Handler")["Weight"].sum().to_dict() if not cl_io.empty else {}
    if not cl_exp.empty and "Handler" in cl_exp.columns:
        for h, v in cl_exp.groupby("Handler")["Cost Amount $"].sum().items():
            if float(v) != 0.0:
                cl_cost_map[h] = float(v)
        for h, v in cl_exp.groupby("Handler")["Weight"].sum().items():
            if float(v) != 0.0:
                cl_wt_map[h] = float(v)
    if not cl_cost_map and df_stock is not None and not df_stock.empty and "Handler" in df_stock.columns:
        stk_m = df_stock[df_stock["Month"] == month_label] if "Month" in df_stock.columns else df_stock
        if not stk_m.empty:
            ac = next((c for c in ["Cost Amount $", "Cost Amount$", "Cost Amt$", "Amount $"] if c in stk_m.columns), None)
            wc = next((c for c in ["Weight", "Cts", "WT", "Carat"] if c in stk_m.columns), None)
            if ac:
                cl_cost_map = {h: float(v) for h, v in stk_m.groupby("Handler")[ac].apply(lambda s: clean_numeric(s).sum()).items() if float(v) != 0.0}
            if wc:
                cl_wt_map = stk_m.groupby("Handler")[wc].apply(lambda s: clean_numeric(s).sum()).to_dict()

    rev_map = df_reval[df_reval["Month"] == month_label].groupby("Handler")["PL Amount$"].apply(lambda s: clean_numeric(s).sum()).to_dict() if (not df_reval.empty and "PL Amount$" in df_reval.columns) else {}
    wl_map = df_wl[df_wl["Month"] == month_label].groupby("Handler")["Loss Cts."].apply(lambda s: clean_numeric(s).sum()).to_dict() if (not df_wl.empty and "Loss Cts." in df_wl.columns) else {}
    man_m = df_manual[df_manual["Month"] == month_label] if not df_manual.empty else pd.DataFrame()
    exp_map = man_m.set_index("Handler")["Expense ($)"].to_dict() if not man_m.empty else {}
    int_map = man_m.set_index("Handler")["Interest ($)"].to_dict() if not man_m.empty else {}

    def _v(h, m, s):
        return float(piv.loc[h, (m, s)]) if (h in piv.index and (m, s) in piv.columns) else 0.0

    rows = []
    for h in handlers_order:
        op_p, op_w, op_a = _v(h, "Pcs", "Opening"), _v(h, "Weight", "Opening"), _v(h, "Cost Amount $", "Opening")
        pu_p, pu_w, pu_a = _v(h, "Pcs", "Purchase"), _v(h, "Weight", "Purchase"), _v(h, "Cost Amount $", "Purchase")
        in_p, in_w, in_a = _v(h, "Pcs", "New Inward"), _v(h, "Weight", "New Inward"), _v(h, "Cost Amount $", "New Inward")
        tp_p, tp_w, tp_a = _v(h, "Pcs", "Transfer (+)"), _v(h, "Weight", "Transfer (+)"), _v(h, "Cost Amount $", "Transfer (+)")
        sa_p, sa_w, sa_a = _v(h, "Pcs", "Sales Invoice"), _v(h, "Weight", "Sales Invoice"), _v(h, "Sale/Sold Amount $", "Sales Invoice")
        tm_p, tm_w, tm_a = _v(h, "Pcs", "Transfer (-)"), _v(h, "Weight", "Transfer (-)"), _v(h, "Sale/Sold Amount $", "Transfer (-)")
        wl_w, exp_a, int_a, rev_a = float(wl_map.get(h, 0.0)), float(exp_map.get(h, 0.0)), float(int_map.get(h, 0.0)), float(rev_map.get(h, 0.0))

        ce_p = op_p + pu_p + in_p + tp_p - sa_p - tm_p
        ce_w = op_w + pu_w + in_w + tp_w - sa_w - tm_w - wl_w
        ce_a = op_a + pu_a + in_a + tp_a - sa_a - tm_a - exp_a + int_a
        cc_a, cc_w = float(cl_cost_map.get(h, 0.0)), float(cl_wt_map.get(h, ce_w))
        pl_a = (cc_a - ce_a) if cc_a > 0 else 0.0
        inflow_a = op_a + pu_a + in_a + tp_a

        rows.append({
            "Handler": h,
            "op_p": op_p, "op_w": op_w, "op_r": op_a / op_w if op_w else 0.0, "op_a": op_a,
            "pu_p": pu_p, "pu_w": pu_w, "pu_r": pu_a / pu_w if pu_w else 0.0, "pu_a": pu_a,
            "in_p": in_p, "in_w": in_w, "in_r": in_a / in_w if in_w else 0.0, "in_a": in_a,
            "tp_p": tp_p, "tp_w": tp_w, "tp_r": tp_a / tp_w if tp_w else 0.0, "tp_a": tp_a,
            "sa_p": sa_p, "sa_w": sa_w, "sa_r": sa_a / sa_w if sa_w else 0.0, "sa_a": sa_a,
            "tm_p": tm_p, "tm_w": tm_w, "tm_r": tm_a / tm_w if tm_w else 0.0, "tm_a": tm_a,
            "wl_w": wl_w, "exp_a": exp_a, "int_a": int_a, "rev_a": rev_a,
            "ce_p": ce_p, "ce_w": ce_w, "ce_r": ce_a / ce_w if ce_w else 0.0, "ce_a": ce_a,
            "cc_r": cc_a / cc_w if cc_w else 0.0, "cc_a": cc_a,
            "pl_a": pl_a, "pl_pct": (pl_a / cc_a * 100.0) if cc_a else 0.0,
            "sale_pct": ((sa_a + tm_a) / inflow_a * 100.0) if inflow_a else 0.0,
        })
    return _append_ledger_total(pd.DataFrame(rows))


def _append_ledger_total(df_res: pd.DataFrame, total_label: str = "Total") -> pd.DataFrame:
    sum_cols = [
        "op_p", "op_w", "op_a", "pu_p", "pu_w", "pu_a", "in_p", "in_w", "in_a",
        "tp_p", "tp_w", "tp_a", "sa_p", "sa_w", "sa_a", "tm_p", "tm_w", "tm_a",
        "wl_w", "exp_a", "int_a", "rev_a", "ce_p", "ce_w", "ce_a", "cc_a", "pl_a",
    ]
    tot = {"Handler": total_label, **{c: df_res[c].sum() for c in sum_cols}}
    for pfx in ("op", "pu", "in", "tp", "sa", "tm", "ce"):
        tot[f"{pfx}_r"] = tot[f"{pfx}_a"] / tot[f"{pfx}_w"] if tot[f"{pfx}_w"] else 0.0
    tot["cc_r"] = tot["cc_a"] / tot["ce_w"] if tot["ce_w"] else 0.0
    tot["pl_pct"] = (tot["pl_a"] / tot["cc_a"] * 100.0) if tot["cc_a"] else 0.0
    inflow = tot["op_a"] + tot["pu_a"] + tot["in_a"] + tot["tp_a"]
    tot["sale_pct"] = ((tot["sa_a"] + tot["tm_a"]) / inflow * 100.0) if inflow else 0.0
    return pd.concat([df_res, pd.DataFrame([tot])], ignore_index=True)


def build_all_months_ledgers(df_io, df_reval, df_wl, df_manual, handlers_order, ordered_months, df_stock=None):
    per_month_dfs = {m: build_ledger_table(df_io, df_reval, df_wl, df_manual, m, handlers_order, df_stock=df_stock) for m in ordered_months}
    sum_cols = [
        "op_p", "op_w", "op_a", "pu_p", "pu_w", "pu_a", "in_p", "in_w", "in_a",
        "tp_p", "tp_w", "tp_a", "sa_p", "sa_w", "sa_a", "tm_p", "tm_w", "tm_a",
        "wl_w", "exp_a", "int_a", "rev_a", "ce_p", "ce_w", "ce_a", "cc_a", "pl_a",
    ]
    all_rows = pd.concat([df[df["Handler"] != "Total"] for df in per_month_dfs.values()], ignore_index=True)
    grp_h = all_rows.groupby("Handler", as_index=False)[sum_cols].sum()
    grp_h["__o"] = grp_h["Handler"].apply(lambda x: handlers_order.index(x) if x in handlers_order else 999)
    grp_h = grp_h.sort_values("__o").drop(columns="__o").reset_index(drop=True)
    for pfx in ("op", "pu", "in", "tp", "sa", "tm", "ce"):
        grp_h[f"{pfx}_r"] = np.where(grp_h[f"{pfx}_w"] > 0, grp_h[f"{pfx}_a"] / grp_h[f"{pfx}_w"], 0.0)
    grp_h["cc_r"] = np.where(grp_h["ce_w"] > 0, grp_h["cc_a"] / grp_h["ce_w"], 0.0)
    grp_h["pl_pct"] = np.where(grp_h["cc_a"] > 0, grp_h["pl_a"] / grp_h["cc_a"] * 100.0, 0.0)
    inflow_h = grp_h["op_a"] + grp_h["pu_a"] + grp_h["in_a"] + grp_h["tp_a"]
    grp_h["sale_pct"] = np.where(inflow_h > 0, (grp_h["sa_a"] + grp_h["tm_a"]) / inflow_h * 100.0, 0.0)

    m_rows = [{**per_month_dfs[m][per_month_dfs[m]["Handler"] == "Total"].iloc[0].to_dict(), "Handler": m} for m in ordered_months]
    return per_month_dfs, _append_ledger_total(grp_h), _append_ledger_total(pd.DataFrame(m_rows))


def render_excel_ledger_html(df_led: pd.DataFrame, block_title: str, banner_text: str = None) -> str:
    fi = lambda v: f"{v:,.0f}"
    fw = lambda v: f"{v:,.2f}"
    fc = lambda v: f"$ {v:,.2f}" if abs(v) > 0.004 else "$ -"
    fr = lambda v: f"$ {v:,.2f}" if abs(v) > 0.004 else ""
    fp = lambda v: f"{v:,.2f}%"
    sc = lambda v: "c-profit" if v > 0.004 else ("c-minus" if v < -0.004 else "c-neu")

    html = ['<div class="rpt-outer">']
    if banner_text:
        html.append(f'<div class="banner-row">{escape(banner_text)}</div>')
    html.append(
        '<div class="rpt-wrap"><table class="xl-wide"><thead><tr><th></th>'
        '<th class="h-plus" colspan="4">Opening (+)</th><th class="h-plus" colspan="4">Purchase (+)</th>'
        '<th class="h-plus" colspan="4">New Inward (+)</th><th class="h-plus" colspan="4">Transfer (+)</th>'
        '<th class="h-minus" colspan="4">Sales Invoice (-)</th><th class="h-minus" colspan="4">Transfer (-)</th>'
        '<th class="h-minus">Weight Loss (-)</th><th class="h-minus">Expense (-)</th><th class="h-plus">Interest (+)</th>'
        '<th class="h-neu">Stock Revaluation (+/-)</th><th class="h-neu" colspan="4">Closing (Effective)</th>'
        '<th class="h-neu" colspan="2">Closing (Current)</th><th class="h-neu" colspan="2">Actual P/L</th><th class="h-neu">Sale %</th></tr>'
        f'<tr><th>{escape(block_title)}</th>'
        + '<th class="h-plus2">Pcs</th><th class="h-plus2">Weight</th><th class="h-plus2">$/Cts</th><th class="h-plus2">Amount $</th>' * 4
        + '<th class="h-minus2">Pcs</th><th class="h-minus2">Weight</th><th class="h-minus2">$/Cts</th><th class="h-minus2">Amount $</th>' * 2
        + '<th class="h-minus2">Cts</th><th class="h-minus2">Amount $</th><th class="h-plus2">Amount $</th><th class="h-neu2">Amount $</th>'
        + '<th class="h-neu2">Pcs</th><th class="h-neu2">Weight</th><th class="h-neu2">$/Cts</th><th class="h-neu2">Amount $</th>'
        + '<th class="h-neu2">$/Cts</th><th class="h-neu2">Amount $</th><th class="h-neu2">P/L Amount $</th><th class="h-neu2">P/L %</th><th class="h-neu2">Sale %</th></tr></thead><tbody>'
    )
    for _, r in df_led.iterrows():
        tr = '<tr class="gt-row">' if r["Handler"] == "Total" else "<tr>"
        html.append(
            f'{tr}<td>{escape(str(r["Handler"]))}</td>'
            f'<td class="c-plus">{fi(r["op_p"])}</td><td class="c-plus">{fw(r["op_w"])}</td><td class="c-plus">{fr(r["op_r"])}</td><td class="c-plus">{fc(r["op_a"])}</td>'
            f'<td class="c-plus">{fi(r["pu_p"])}</td><td class="c-plus">{fw(r["pu_w"])}</td><td class="c-plus">{fr(r["pu_r"])}</td><td class="c-plus">{fc(r["pu_a"])}</td>'
            f'<td class="c-plus">{fi(r["in_p"])}</td><td class="c-plus">{fw(r["in_w"])}</td><td class="c-plus">{fr(r["in_r"])}</td><td class="c-plus">{fc(r["in_a"])}</td>'
            f'<td class="c-plus">{fi(r["tp_p"])}</td><td class="c-plus">{fw(r["tp_w"])}</td><td class="c-plus">{fr(r["tp_r"])}</td><td class="c-plus">{fc(r["tp_a"])}</td>'
            f'<td class="c-minus">{fi(r["sa_p"])}</td><td class="c-minus">{fw(r["sa_w"])}</td><td class="c-minus">{fr(r["sa_r"])}</td><td class="c-minus">{fc(r["sa_a"])}</td>'
            f'<td class="c-minus">{fi(r["tm_p"])}</td><td class="c-minus">{fw(r["tm_w"])}</td><td class="c-minus">{fr(r["tm_r"])}</td><td class="c-minus">{fc(r["tm_a"])}</td>'
            f'<td class="c-minus">{fw(r["wl_w"])}</td><td class="c-minus">{fc(r["exp_a"])}</td><td class="c-plus">{fc(r["int_a"])}</td>'
            f'<td class="{sc(r["rev_a"])}">{fc(r["rev_a"])}</td>'
            f'<td class="c-neu">{fi(r["ce_p"])}</td><td class="c-neu">{fw(r["ce_w"])}</td><td class="c-neu">{fr(r["ce_r"])}</td><td class="c-neu">{fc(r["ce_a"])}</td>'
            f'<td class="c-neu">{fr(r["cc_r"])}</td><td class="c-neu">{fc(r["cc_a"])}</td>'
            f'<td class="{sc(r["pl_a"])}">{fc(r["pl_a"])}</td><td class="{sc(r["pl_pct"])}">{fp(r["pl_pct"])}</td><td class="c-neu">{fp(r["sale_pct"])}</td></tr>'
        )
    html.append("</tbody></table></div></div>")
    return "".join(html)


def _mk_xl_fmt(wb, bg=None, fg="#000000", bold=False, align="right", nf=None, tb=1, bb=1, extra=None):
    d = {
        "font_name": "Century Gothic", "font_size": 10, "border": 1, "border_color": "#808080",
        "font_color": fg, "bold": bold, "align": align, "valign": "vcenter", "top": tb, "bottom": bb,
    }
    if bg:
        d["bg_color"] = bg
    if nf:
        d["num_format"] = nf
    if extra:
        d.update(extra)
    return wb.add_format(d)


def generate_multi_month_ledger_excel(ordered_months: list, per_month_dfs: dict, handlers_order: list) -> bytes:
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet("Ledger")
    ws.hide_gridlines(2)

    NI, NW, NP, NC = "#,##0", "#,##0.00", "0.00%", '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'
    mk = lambda *a, **kw: _mk_xl_fmt(wb, *a, **kw)
    f_ban = wb.add_format({"font_name": "Century Gothic", "font_size": 14, "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F4E78", "align": "center", "valign": "vcenter"})
    f_hc, f_gb1, f_gb2 = mk("#D9E1F2", "#000000", True, "center"), mk("#DDEBF7", "#1F4E78", True, "center"), mk("#5B9BD5", "#000000", True, "center")
    f_gp1, f_gp2, f_glb, f_gst = mk("#F8CBAD", "#9C0006", True, "center"), mk("#F4B084", "#000000", True, "center"), mk("#D9E1F2", "#1F4E78", True, "center"), mk("#8EA9DB", "#000000", True, "center")
    f_ggr, f_glg, f_h = mk("#A9D08E", "#000000", True, "center"), mk("#C6E0B4", "#000000", True, "center"), mk("#FFFFFF", "#1F4E78", True, "left")
    f_bi, f_bw, f_bc = mk("#EFF5FB", "#1F4E78", False, "right", NI), mk("#EFF5FB", "#1F4E78", False, "right", NW), mk("#EFF5FB", "#1F4E78", False, "right", NC)
    f_pi, f_pw, f_pc = mk("#FDF2EB", "#9C0006", False, "right", NI), mk("#FDF2EB", "#9C0006", False, "right", NW), mk("#FDF2EB", "#9C0006", False, "right", NC)
    f_si, f_sw, f_sc = mk("#E8EEF8", "#1F4E78", False, "right", NI), mk("#E8EEF8", "#1F4E78", False, "right", NW), mk("#E8EEF8", "#1F4E78", False, "right", NC)
    f_gc, f_gp = mk("#EDF6E8", "#000000", False, "right", NC), mk("#EDF6E8", "#000000", False, "right", NP)
    f_th = mk("#1F4E78", "#FFFFFF", True, "left", None, 2, 2)
    f_tbi, f_tbw, f_tbc = mk("#2F5597", "#FFFFFF", True, "right", NI, 2, 2), mk("#2F5597", "#FFFFFF", True, "right", NW, 2, 2), mk("#2F5597", "#FFFFFF", True, "right", NC, 2, 2)
    f_tpi, f_tpw, f_tpc = mk("#C55A11", "#FFFFFF", True, "right", NI, 2, 2), mk("#C55A11", "#FFFFFF", True, "right", NW, 2, 2), mk("#C55A11", "#FFFFFF", True, "right", NC, 2, 2)
    f_tsi, f_tsw, f_tsc = mk("#3B5998", "#FFFFFF", True, "right", NI, 2, 2), mk("#3B5998", "#FFFFFF", True, "right", NW, 2, 2), mk("#3B5998", "#FFFFFF", True, "right", NC, 2, 2)
    f_tgc, f_tgp = mk("#548235", "#FFFFFF", True, "right", NC, 2, 2), mk("#548235", "#FFFFFF", True, "right", NP, 2, 2)
    f_pos = wb.add_format({"bg_color": "#00B050", "font_color": "#FFFFFF", "bold": True})
    f_neg = wb.add_format({"bg_color": "#FF0000", "font_color": "#FFFFFF", "bold": True})

    def write_hdrs(r0, lbl):
        ws.set_row(r0, 22)
        ws.set_row(r0 + 1, 20)
        ws.write(r0, 0, "", f_hc)
        ws.write(r0 + 1, 0, lbl, f_hc)
        for s, e, t, fm in [
            (1, 4, "Opening", f_gb1), (5, 8, "Purchase", f_gb1), (9, 12, "New Inward", f_gb1),
            (13, 16, "Transfer (+)", f_gb1), (17, 20, "Sales Invoice", f_gp1), (21, 24, "Transfer (-)", f_gp1),
            (29, 32, "Closing (Effective)", f_gst), (33, 34, "Closing (Current)", f_ggr), (35, 36, "Actual P/L", f_ggr),
        ]:
            ws.merge_range(r0, s, r0, e, t, fm)
        for c, t, fm in [(25, "Weight Loss (-)", f_gp1), (26, "Expense (+)", f_glb), (27, "Interest (+)", f_glb), (28, "Stock Revaluation (+/-)", f_gp1), (37, "Sale %", f_glg)]:
            ws.write(r0, c, t, fm)
        for bs in (1, 5, 9, 13):
            for i, x in enumerate(["Pcs", "Weight", "$/Cts", "Amount $"]):
                ws.write(r0 + 1, bs + i, x, f_gb2)
        for bs in (17, 21):
            for i, x in enumerate(["Pcs", "Weight", "$/Cts", "Amount $"]):
                ws.write(r0 + 1, bs + i, x, f_gp2)
        for i, x in enumerate(["Pcs", "Weight", "$/Cts", "Amount $"]):
            ws.write(r0 + 1, 29 + i, x, f_gst)
        for c, x, fm in [(25, "Cts", f_gp2), (26, "Amount $", f_gb2), (27, "Amount $", f_gb2), (28, "Amount $", f_gp2), (33, "$/Cts", f_ggr), (34, "Amount $", f_ggr), (35, "P/L Amount $", f_ggr), (36, "P/L %", f_ggr), (37, "Sale %", f_glg)]:
            ws.write(r0 + 1, c, x, fm)

    def write_formulas(ri):
        er = ri + 1
        for c, num, den, fm in [(3, "E", "C", f_bc), (7, "I", "G", f_bc), (11, "M", "K", f_bc), (15, "Q", "O", f_bc), (19, "U", "S", f_pc), (23, "Y", "W", f_pc), (31, "AG", "AE", f_sc), (33, "AI", "AE", f_gc)]:
            ws.write_formula(ri, c, f'=IFERROR({num}{er}/{den}{er},"")', fm)
        ws.write_formula(ri, 29, f"=IFERROR(B{er}+F{er}+J{er}+N{er}-R{er}-V{er},0)", f_si)
        ws.write_formula(ri, 30, f"=IFERROR(C{er}+G{er}+K{er}+O{er}-S{er}-W{er}-Z{er},0)", f_sw)
        ws.write_formula(ri, 32, f"=IFERROR(E{er}+I{er}+M{er}+Q{er}-U{er}-Y{er}-AA{er}+AB{er},0)", f_sc)
        ws.write_formula(ri, 35, f"=IF(AI{er}>0,IFERROR(AI{er}-AG{er},0),0)", f_gc)
        ws.write_formula(ri, 36, f"=IFERROR(ROUND(AJ{er}/AI{er},4),0)", f_gp)
        ws.write_formula(ri, 37, f"=IFERROR((U{er}+Y{er})/(E{er}+I{er}+M{er}+Q{er}),0)", f_gp)

    def write_tot(ti, f_er, l_er):
        tr = ti + 1
        ws.set_row(ti, 22)
        ws.write(ti, 0, "Total", f_th)
        for ci, cl, fm in [
            (1, "B", f_tbi), (2, "C", f_tbw), (4, "E", f_tbc), (5, "F", f_tbi), (6, "G", f_tbw), (8, "I", f_tbc),
            (9, "J", f_tbi), (10, "K", f_tbw), (12, "M", f_tbc), (13, "N", f_tbi), (14, "O", f_tbw), (16, "Q", f_tbc),
            (17, "R", f_tpi), (18, "S", f_tpw), (20, "U", f_tpc), (21, "V", f_tpi), (22, "W", f_tpw), (24, "Y", f_tpc),
            (25, "Z", f_tpw), (26, "AA", f_tbc), (27, "AB", f_tbc), (28, "AC", f_tpc),
            (29, "AD", f_tsi), (30, "AE", f_tsw), (32, "AG", f_tsc), (34, "AI", f_tgc), (35, "AJ", f_tgc),
        ]:
            ws.write_formula(ti, ci, f"=SUM({cl}{f_er}:{cl}{l_er})", fm)
        for ci, nc, dc, fm in [(3, "E", "C", f_tbc), (7, "I", "G", f_tbc), (11, "M", "K", f_tbc), (15, "Q", "O", f_tbc), (19, "U", "S", f_tpc), (23, "Y", "W", f_tpc), (31, "AG", "AE", f_tsc), (33, "AI", "AE", f_tgc)]:
            ws.write_formula(ti, ci, f'=IFERROR({nc}{tr}/{dc}{tr},"")', fm)
        ws.write_formula(ti, 36, f"=IFERROR(ROUND(AJ{tr}/AI{tr},4),0)", f_tgp)
        ws.write_formula(ti, 37, f"=IFERROR((U{tr}+Y{tr})/(E{tr}+I{tr}+M{tr}+Q{tr}),0)", f_tgp)
        ws.conditional_format(f_er - 1, 36, ti, 36, {"type": "cell", "criteria": ">", "value": 0, "format": f_pos})
        ws.conditional_format(f_er - 1, 36, ti, 36, {"type": "cell", "criteria": "<", "value": 0, "format": f_neg})

    ws.set_row(1, 26)
    ws.merge_range(1, 0, 1, 37, f"Ledger Updated till {ordered_months[-1]}", f_ban)
    cur_r, h_rmap, m_ter = 2, {h: [] for h in handlers_order}, {}
    in_cols = [
        (1, "B", "op_p", f_bi), (2, "C", "op_w", f_bw), (4, "E", "op_a", f_bc),
        (5, "F", "pu_p", f_bi), (6, "G", "pu_w", f_bw), (8, "I", "pu_a", f_bc),
        (9, "J", "in_p", f_bi), (10, "K", "in_w", f_bw), (12, "M", "in_a", f_bc),
        (13, "N", "tp_p", f_bi), (14, "O", "tp_w", f_bw), (16, "Q", "tp_a", f_bc),
        (17, "R", "sa_p", f_pi), (18, "S", "sa_w", f_pw), (20, "U", "sa_a", f_pc),
        (21, "V", "tm_p", f_pi), (22, "W", "tm_w", f_pw), (24, "Y", "tm_a", f_pc),
        (25, "Z", "wl_w", f_pw), (26, "AA", "exp_a", f_bc), (27, "AB", "int_a", f_bc),
        (28, "AC", "rev_a", f_pc), (34, "AI", "cc_a", f_gc),
    ]

    for m in ordered_months:
        write_hdrs(cur_r, m)
        f_er = cur_r + 3
        dm = per_month_dfs[m][per_month_dfs[m]["Handler"] != "Total"].set_index("Handler")
        for idx, h in enumerate(handlers_order):
            ri = cur_r + 2 + idx
            h_rmap[h].append(ri + 1)
            ws.set_row(ri, 19)
            ws.write(ri, 0, h, f_h)
            r = dm.loc[h] if h in dm.index else pd.Series(0.0, index=per_month_dfs[m].columns)
            for ci, _, key, fm in in_cols:
                ws.write_number(ri, ci, r[key], fm)
            write_formulas(ri)
        ti = cur_r + 2 + len(handlers_order)
        write_tot(ti, f_er, ti)
        m_ter[m] = ti + 1
        cur_r = ti + 2

    write_hdrs(cur_r, "All Handlers")
    ah_f = cur_r + 3
    for idx, h in enumerate(handlers_order):
        ri = cur_r + 2 + idx
        ws.set_row(ri, 19)
        ws.write(ri, 0, h, f_h)
        for ci, cl, _, fm in in_cols:
            ws.write_formula(ri, ci, "=" + "+".join(f"{cl}{rn}" for rn in h_rmap[h]), fm)
        write_formulas(ri)
    ah_t = cur_r + 2 + len(handlers_order)
    write_tot(ah_t, ah_f, ah_t)
    cur_r = ah_t + 2

    write_hdrs(cur_r, "All Months")
    am_f = cur_r + 3
    for idx, m in enumerate(ordered_months):
        ri = cur_r + 2 + idx
        ws.set_row(ri, 19)
        ws.write(ri, 0, m, f_h)
        for ci, cl, _, fm in in_cols:
            ws.write_formula(ri, ci, f"={cl}{m_ter[m]}", fm)
        write_formulas(ri)
    write_tot(cur_r + 2 + len(ordered_months), am_f, cur_r + 2 + len(ordered_months))

    ws.set_column(0, 0, 24)
    for c in range(1, 38):
        ws.set_column(c, c, 9 if c in [1, 5, 9, 13, 17, 21, 29] else (11 if c in [2, 6, 10, 14, 18, 22, 25, 30, 36, 37] else (13 if c in [3, 7, 11, 15, 19, 23, 31, 33] else 16)))
    ws.freeze_panes(4, 1)
    wb.close()
    return output.getvalue()
# ==================== END OF PART 1 ====================
# ==============================================================================
# GOODS IN-OUT SUMMARY ENGINE (25-COL FORMAT, WHOLE-NUMBER DAYS/MONTH)
# ==============================================================================
def _calc_sales_days(df_io: pd.DataFrame) -> int:
    if df_io.empty or "Date" not in df_io.columns:
        return 15
    dts = pd.to_datetime(df_io["Date"], errors="coerce").dropna()
    return max(1, int(np.ceil((dts.max() - pd.Timestamp("2026-11-15")).total_seconds() / 86400.0))) if not dts.empty else 15


def build_gio_section(
    df_io, df_stock, df_reval, df_manual, dim_type, keys_order, first_month,
    days_elapsed, include_expense=False, filter_handler=None, filter_month=None,
    hide_empty=False, min_weight=None, max_weight=None,
) -> pd.DataFrame:
    io_sub = apply_weight_range(df_io.copy(), "Weight", min_weight, max_weight)
    stk_sub = apply_weight_range(df_stock.copy(), "Weight", min_weight, max_weight) if df_stock is not None else pd.DataFrame()
    rev_sub = df_reval.copy() if df_reval is not None else pd.DataFrame()
    if not rev_sub.empty:
        rev_wt_c = "Dia. Cts" if "Dia. Cts" in rev_sub.columns else ("Weight" if "Weight" in rev_sub.columns else None)
        if rev_wt_c:
            rev_sub = apply_weight_range(rev_sub, rev_wt_c, min_weight, max_weight)

    to_list = lambda v: [str(x) for x in v if str(x).strip() and str(x) != "ALL"] if isinstance(v, (list, tuple, set)) else ([str(v)] if (v and v != "ALL") else [])
    h_list = to_list(filter_handler)
    m_list = sorted(to_list(filter_month), key=lambda x: MONTHS_LIST.index(x) if x in MONTHS_LIST else 999)
    last_sel_m = m_list[-1] if m_list else first_month

    if h_list:
        io_sub = io_sub[io_sub["Handler"].isin(h_list)]
        if not stk_sub.empty and "Handler" in stk_sub.columns:
            stk_sub = stk_sub[stk_sub["Handler"].isin(h_list)]
        if not rev_sub.empty and "Handler" in rev_sub.columns:
            rev_sub = rev_sub[rev_sub["Handler"].isin(h_list)]

    if m_list:
        io_op = io_sub[(io_sub["Status Type"] == "Opening") & (io_sub["Month"] == m_list[0])]
        io_in = io_sub[(io_sub["Status Type"] == "Inward") & (io_sub["Month"].isin(m_list))]
        io_out = io_sub[(io_sub["Status Type"] == "Outward") & (io_sub["Month"].isin(m_list))]
        if not rev_sub.empty and "Month" in rev_sub.columns:
            rev_sub = rev_sub[rev_sub["Month"].isin(m_list)]
    else:
        io_op = io_sub[(io_sub["Status Type"] == "Opening") & (io_sub["Month"] == first_month)] if dim_type != "Month" else io_sub[io_sub["Status Type"] == "Opening"]
        io_in = io_sub[io_sub["Status Type"] == "Inward"]
        io_out = io_sub[io_sub["Status Type"] == "Outward"]

    def _agg(fr, col, val):
        return fr.groupby(col)[val].apply(lambda s: clean_numeric(s).sum()).to_dict() if (not fr.empty and col in fr.columns and val in fr.columns) else {}

    op_p_m, op_w_m, op_a_m = _agg(io_op, dim_type, "Pcs"), _agg(io_op, dim_type, "Weight"), _agg(io_op, dim_type, "Cost Amount $")
    in_p_m, in_w_m, in_a_m = _agg(io_in, dim_type, "Pcs"), _agg(io_in, dim_type, "Weight"), _agg(io_in, dim_type, "Cost Amount $")
    out_p_m, out_w_m, out_c_m, out_s_m = _agg(io_out, dim_type, "Pcs"), _agg(io_out, dim_type, "Weight"), _agg(io_out, dim_type, "Cost Amount $"), _agg(io_out, dim_type, "Sale/Sold Amount $")

    if dim_type == "Month":
        cl_op = io_sub[io_sub["Status Type"] == "Opening"]
        cs_c_m, cs_s_m = _agg(cl_op, "Cl. Month", "Cost Amount $"), _agg(cl_op, "Cl. Month", "Sale/Sold Amount $")
        for src, c_col, s_col in [(io_sub[io_sub["Status"] == "Closing"], "Cost Amount $", "Sale/Sold Amount $"), (stk_sub, "Cost Amount $", "Amount $")]:
            if not src.empty and "Month" in src.columns:
                for k, v in _agg(src, "Month", c_col).items():
                    if not cs_c_m.get(k):
                        cs_c_m[k] = v
                for k, v in _agg(src, "Month", s_col).items():
                    if not cs_s_m.get(k):
                        cs_s_m[k] = v
    else:
        sc = {"Size": "Size Group"}.get(dim_type, dim_type)
        if not stk_sub.empty and sc in stk_sub.columns:
            cs_c_m, cs_s_m = _agg(stk_sub, sc, "Cost Amount $"), _agg(stk_sub, sc, "Amount $")
        else:
            cl_op = io_sub[(io_sub["Status Type"] == "Opening") & (io_sub["Cl. Month"] == last_sel_m)]
            cs_c_m, cs_s_m = _agg(cl_op, dim_type, "Cost Amount $"), _agg(cl_op, dim_type, "Sale/Sold Amount $")

    rc = {"Color": "Colour", "Cut Group": "Cut_G"}.get(dim_type, dim_type)
    if rc == "Colour" and "Colour" not in rev_sub.columns and "Color" in rev_sub.columns:
        rc = "Color"
    if rc == "Cut_G" and "Cut_G" not in rev_sub.columns and "Cut" in rev_sub.columns:
        rc = "Cut"
    rev_m = _agg(rev_sub, rc, "PL Amount$")
    exp_m = _agg(df_manual, dim_type, "Expense ($)") if (include_expense and df_manual is not None and not df_manual.empty) else {}

    rows = []
    for k in keys_order:
        op_p, op_w, op_a = float(op_p_m.get(k, 0)), float(op_w_m.get(k, 0)), float(op_a_m.get(k, 0))
        in_p, in_w, in_a = float(in_p_m.get(k, 0)), float(in_w_m.get(k, 0)), float(in_a_m.get(k, 0))
        out_p, out_w, out_c, out_s = float(out_p_m.get(k, 0)), float(out_w_m.get(k, 0)), float(out_c_m.get(k, 0)), float(out_s_m.get(k, 0))
        cs_c, cs_s, s_rev = float(cs_c_m.get(k, 0)), float(cs_s_m.get(k, 0)), float(rev_m.get(k, 0))
        exp_a = float(exp_m.get(k, 0)) if include_expense else 0.0
        if hide_empty and not any(abs(x) > 0 for x in (op_p, op_w, op_a, in_p, in_w, in_a, out_p, out_w, out_c, out_s, cs_c, cs_s, s_rev, exp_a)):
            continue
        per_day = round(out_s / days_elapsed, 2) if days_elapsed > 0 else 0.0
        inv_days = round(cs_c / per_day, 2) if per_day > 0 else 0.0
        pl_comp = (cs_c - ((op_a + in_a) - out_s)) if cs_c > 0 else 0.0
        rows.append({
            "Label": format_size_label(k) if dim_type == "Size" else k,
            "op_p": op_p, "op_w": op_w, "op_a": op_a, "in_p": in_p, "in_w": in_w, "in_a": in_a,
            "out_p": out_p, "out_w": out_w, "out_c": out_c, "out_s": out_s, "out_pl": out_s - out_c,
            "bal_p": op_p + in_p - out_p, "bal_w": op_w + in_w - out_w, "bal_c": op_a + in_a - out_c,
            "cs_c": cs_c, "cs_s": cs_s, "cs_pl": cs_s - cs_c,
            "per_day": per_day, "inv_days": inv_days, "inv_mon": inv_days / 30.42 if inv_days > 0 else 0.0,
            "s_rev": s_rev, "pl_comp": pl_comp, "exp_a": exp_a, "net_pl": pl_comp - exp_a,
        })
    df_sec = pd.DataFrame(rows)
    if df_sec.empty:
        return df_sec

    tot = {"Label": "Grand Total"}
    if dim_type == "Month":
        tot["op_p"], tot["op_w"], tot["op_a"] = df_sec.iloc[0]["op_p"], df_sec.iloc[0]["op_w"], df_sec.iloc[0]["op_a"]
        nz = df_sec[df_sec["cs_c"] > 0]
        tot["cs_c"], tot["cs_s"] = (nz.iloc[-1]["cs_c"], nz.iloc[-1]["cs_s"]) if not nz.empty else (0.0, 0.0)
    else:
        for c in ("op_p", "op_w", "op_a", "cs_c", "cs_s"):
            tot[c] = df_sec[c].sum()
    for c in ("in_p", "in_w", "in_a", "out_p", "out_w", "out_c", "out_s", "s_rev", "exp_a"):
        tot[c] = df_sec[c].sum()
    tot["out_pl"], tot["cs_pl"] = tot["out_s"] - tot["out_c"], tot["cs_s"] - tot["cs_c"]
    tot["bal_p"], tot["bal_w"], tot["bal_c"] = tot["op_p"] + tot["in_p"] - tot["out_p"], tot["op_w"] + tot["in_w"] - tot["out_w"], tot["op_a"] + tot["in_a"] - tot["out_c"]
    tot["per_day"] = round(tot["out_s"] / days_elapsed, 2) if days_elapsed > 0 else 0.0
    tot["inv_days"] = round(tot["cs_c"] / tot["per_day"], 2) if tot["per_day"] > 0 else 0.0
    tot["inv_mon"] = tot["inv_days"] / 30.42 if tot["inv_days"] > 0 else 0.0
    tot["pl_comp"] = (tot["cs_c"] - ((tot["op_a"] + tot["in_a"]) - tot["out_s"])) if tot["cs_c"] > 0 else 0.0
    tot["net_pl"] = tot["pl_comp"] - tot["exp_a"]
    return pd.concat([df_sec, pd.DataFrame([tot])], ignore_index=True)


def render_gio_html(df_gio: pd.DataFrame, dim_title: str, include_expense: bool = False, banner_text: str = None) -> str:
    fi = lambda v: f"{v:,.0f}"
    fw = lambda v: f"{v:,.2f}"
    fc = lambda v: f"$ {v:,.2f}" if abs(v) > 0.004 else "$ -"
    fn = lambda v: f"{v:,.0f}" if abs(v) > 0.004 else ""
    sc = lambda v: "c-profit" if v > 0.004 else ("c-minus" if v < -0.004 else "c-neu")
    exp_hdr = '<th class="h-minus" rowspan="2">Expense (-)</th><th class="h-neu" rowspan="2">Profit/Loss Amount</th>' if include_expense else ""

    html = ['<div class="rpt-outer">']
    if banner_text:
        html.append(f'<div class="banner-row">{escape(banner_text)}</div>')
    html.append(
        f'<div class="rpt-wrap"><table class="xl-wide"><thead><tr><th rowspan="2">{escape(dim_title)}</th>'
        '<th class="h-plus" colspan="3">Opening (+)</th><th class="h-plus" colspan="3">Inward (Purch + New Inw + Trn+)</th>'
        '<th class="h-minus" colspan="5">Outward (Sales + Trn-)</th><th class="h-neu" colspan="3">BALANCE</th>'
        '<th class="h-neu" colspan="3">CURRENT STOCK</th><th class="h-neu" rowspan="2">Per Day Sold $</th>'
        '<th class="h-neu" rowspan="2">Inv Days</th><th class="h-neu" rowspan="2">Inv Month</th>'
        f'<th class="h-neu" rowspan="2">Stock Revaluation</th><th class="h-neu" rowspan="2">P/L Comp With S.Rev</th>{exp_hdr}</tr>'
        '<tr><th class="h-plus2">Pcs</th><th class="h-plus2">Weight</th><th class="h-plus2">Cost Amount</th>'
        '<th class="h-plus2">Pcs</th><th class="h-plus2">Weight</th><th class="h-plus2">Cost Amount</th>'
        '<th class="h-minus2">Pcs</th><th class="h-minus2">Weight</th><th class="h-minus2">Cost Amount</th><th class="h-minus2">Sold Amount</th><th class="h-neu2">P/L $</th>'
        '<th class="h-neu2">Pcs</th><th class="h-neu2">Weight</th><th class="h-neu2">Cost Amount $</th>'
        '<th class="h-neu2">Cost Amount</th><th class="h-neu2">Sale Amount</th><th class="h-neu2">P/L Amount</th></tr></thead><tbody>'
    )
    for _, r in df_gio.iterrows():
        tr = '<tr class="gt-row">' if r["Label"] == "Grand Total" else "<tr>"
        exp_c = f'<td class="c-minus">{fc(r["exp_a"])}</td><td class="{sc(r["net_pl"])}">{fc(r["net_pl"])}</td>' if include_expense else ""
        html.append(
            f'{tr}<td>{escape(str(r["Label"]))}</td>'
            f'<td class="c-plus">{fi(r["op_p"])}</td><td class="c-plus">{fw(r["op_w"])}</td><td class="c-plus">{fc(r["op_a"])}</td>'
            f'<td class="c-plus">{fi(r["in_p"])}</td><td class="c-plus">{fw(r["in_w"])}</td><td class="c-plus">{fc(r["in_a"])}</td>'
            f'<td class="c-minus">{fi(r["out_p"])}</td><td class="c-minus">{fw(r["out_w"])}</td><td class="c-minus">{fc(r["out_c"])}</td><td class="c-minus">{fc(r["out_s"])}</td><td class="{sc(r["out_pl"])}">{fc(r["out_pl"])}</td>'
            f'<td class="c-neu">{fi(r["bal_p"])}</td><td class="c-neu">{fw(r["bal_w"])}</td><td class="c-neu">{fc(r["bal_c"])}</td>'
            f'<td class="c-neu">{fc(r["cs_c"])}</td><td class="c-neu">{fc(r["cs_s"])}</td><td class="{sc(r["cs_pl"])}">{fc(r["cs_pl"])}</td>'
            f'<td class="c-neu">{fc(r["per_day"])}</td><td class="c-neu">{fn(r["inv_days"])}</td><td class="c-neu">{fn(r["inv_mon"])}</td>'
            f'<td class="{sc(r["s_rev"])}">{fc(r["s_rev"])}</td><td class="{sc(r["pl_comp"])}">{fc(r["pl_comp"])}</td>{exp_c}</tr>'
        )
    html.append("</tbody></table></div></div>")
    return "".join(html)


def generate_gio_excel_bytes(sections_list: list, days_elapsed: int, latest_month: str) -> bytes:
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet("Goods In-Out Summary")
    ws.hide_gridlines(2)

    NI, NW, NN, NC = "#,##0", "#,##0.00", "#,##0", '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'
    mk = lambda *a, **kw: _mk_xl_fmt(wb, *a, **kw)
    f_ban = wb.add_format({"font_name": "Century Gothic", "font_size": 14, "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F4E78", "align": "center", "valign": "vcenter"})
    f_lh, f_b1, f_b2 = mk("#1F4E78", "#FFFFFF", True, "center"), mk("#DDEBF7", "#1F4E78", True, "center"), mk("#5B9BD5", "#000000", True, "center")
    f_p1, f_p2, f_g1, f_g2, f_y1 = mk("#F8CBAD", "#9C0006", True, "center"), mk("#F4B084", "#000000", True, "center"), mk("#A9D08E", "#000000", True, "center"), mk("#C6E0B4", "#000000", True, "center"), mk("#FFE699", "#000000", True, "center")
    f_lbl = mk("#FFFFFF", "#1F4E78", True, "left")
    f_bi, f_bw, f_bc = mk("#EFF5FB", "#1F4E78", False, "right", NI), mk("#EFF5FB", "#1F4E78", False, "right", NW), mk("#EFF5FB", "#1F4E78", False, "right", NC)
    f_pi, f_pw, f_pc = mk("#FDF2EB", "#9C0006", False, "right", NI), mk("#FDF2EB", "#9C0006", False, "right", NW), mk("#FDF2EB", "#9C0006", False, "right", NC)
    f_gc, f_yc, f_yn = mk("#EDF6E8", "#000000", False, "right", NC), mk("#FFF9E6", "#000000", False, "right", NC), mk("#FFF9E6", "#000000", False, "right", NN)
    f_tl = mk("#1F4E78", "#FFFFFF", True, "left", None, 2, 2)
    f_ti, f_tw, f_tc, f_tn = mk("#2F5597", "#FFFFFF", True, "right", NI, 2, 2), mk("#2F5597", "#FFFFFF", True, "right", NW, 2, 2), mk("#2F5597", "#FFFFFF", True, "right", NC, 2, 2), mk("#2F5597", "#FFFFFF", True, "right", NN, 2, 2)

    ws.set_row(0, 26)
    ws.merge_range(0, 1, 0, 25, f"Goods In-Out Summary Updated till {latest_month} (Days: {days_elapsed})", f_ban)
    cur_r = 2

    for dim_title, df_sec, inc_exp, is_month in sections_list:
        if df_sec.empty:
            continue
        ws.set_row(cur_r, 22)
        ws.set_row(cur_r + 1, 20)
        ws.merge_range(cur_r, 1, cur_r + 1, 1, dim_title, f_lh)
        for s, e, t, fm in [(2, 4, "Opening", f_b1), (5, 7, "Inward", f_b1), (8, 12, "Outward", f_p1), (13, 15, "BALANCE", f_b1), (16, 18, "CURRENT STOCK", f_g1)]:
            ws.merge_range(cur_r, s, cur_r, e, t, fm)
        for c, t, fm in [(19, "Per Day Sold $", f_y1), (20, "Inv Days", f_y1), (21, "Inv Month", f_y1), (22, "Stock Revaluation", f_p1), (23, "P/L Comp With S.Rev", f_g1)]:
            ws.merge_range(cur_r, c, cur_r + 1, c, t, fm)
        if inc_exp:
            ws.merge_range(cur_r, 24, cur_r + 1, 24, "Expense (+)", f_b1)
            ws.merge_range(cur_r, 25, cur_r + 1, 25, "Profit/Loss Amount", f_g1)
        for ci, lbl, fm in [
            (2, "Pcs", f_b2), (3, "Weight", f_b2), (4, "Cost Amount", f_b2), (5, "Pcs", f_b2), (6, "Weight", f_b2), (7, "Cost Amount", f_b2),
            (8, "Pcs", f_p2), (9, "Weight", f_p2), (10, "Cost Amount", f_p2), (11, "Sold Amount", f_p2), (12, "P/L $", f_p2),
            (13, "Pcs", f_b2), (14, "Weight", f_b2), (15, "Cost Amount $", f_b2), (16, "Cost Amount", f_g2), (17, "Sale Amount", f_g2), (18, "P/L Amount", f_g2),
        ]:
            ws.write(cur_r + 1, ci, lbl, fm)

        data_rows = df_sec[df_sec["Label"] != "Grand Total"].reset_index(drop=True)
        first_er = cur_r + 3
        for idx, r in data_rows.iterrows():
            ri = cur_r + 2 + idx
            er = ri + 1
            ws.set_row(ri, 19)
            ws.write(ri, 1, r["Label"], f_lbl)
            for ci, k, fm in [(2, "op_p", f_bi), (3, "op_w", f_bw), (4, "op_a", f_bc), (5, "in_p", f_bi), (6, "in_w", f_bw), (7, "in_a", f_bc), (8, "out_p", f_pi), (9, "out_w", f_pw), (10, "out_c", f_pc), (11, "out_s", f_pc), (16, "cs_c", f_gc), (17, "cs_s", f_gc), (22, "s_rev", f_pc)]:
                ws.write_number(ri, ci, r[k], fm)
            ws.write_formula(ri, 12, f'=IFERROR(L{er}-K{er},"")', f_pc)
            ws.write_formula(ri, 13, f'=IFERROR(C{er}+F{er}-I{er},"")', f_bi)
            ws.write_formula(ri, 14, f'=IFERROR(D{er}+G{er}-J{er},"")', f_bw)
            ws.write_formula(ri, 15, f'=IFERROR(E{er}+H{er}-K{er},"")', f_bc)
            ws.write_formula(ri, 18, f'=IFERROR(R{er}-Q{er},"")', f_gc)
            ws.write_formula(ri, 19, f'=IFERROR(ROUND(L{er}/{days_elapsed},2),"")', f_yc)
            ws.write_formula(ri, 20, f'=IFERROR(IF(ROUND(Q{er}/T{er},0)=0,"",ROUND(Q{er}/T{er},0)),"")', f_yn)
            ws.write_formula(ri, 21, f'=IFERROR(ROUND(U{er}/30.42,0),"")', f_yn)
            ws.write_formula(ri, 23, f'=IF(Q{er}>0,Q{er}-((E{er}+H{er})-L{er}),0)', f_gc)
            if inc_exp:
                ws.write_number(ri, 24, r["exp_a"], f_bc)
                ws.write_formula(ri, 25, f"=X{er}-Y{er}", f_gc)

        tot_i = cur_r + 2 + len(data_rows)
        tr = tot_i + 1
        ws.set_row(tot_i, 22)
        ws.write(tot_i, 1, "Grand Total", f_tl)
        for ci, cl, fm in [(2, "C", f_ti), (3, "D", f_tw), (4, "E", f_tc)]:
            ws.write_formula(tot_i, ci, f"={cl}{first_er}" if is_month else f"=SUM({cl}{first_er}:{cl}{tot_i})", fm)
        for ci, cl, fm in [(5, "F", f_ti), (6, "G", f_tw), (7, "H", f_tc), (8, "I", f_ti), (9, "J", f_tw), (10, "K", f_tc), (11, "L", f_tc), (16, "Q", f_tc), (17, "R", f_tc), (22, "W", f_tc)]:
            ws.write_formula(tot_i, ci, f"=SUM({cl}{first_er}:{cl}{tot_i})", fm)
        ws.write_formula(tot_i, 12, f'=IFERROR(L{tr}-K{tr},"")', f_tc)
        ws.write_formula(tot_i, 13, f'=IFERROR(C{tr}+F{tr}-I{tr},"")', f_ti)
        ws.write_formula(tot_i, 14, f'=IFERROR(D{tr}+G{tr}-J{tr},"")', f_tw)
        ws.write_formula(tot_i, 15, f'=IFERROR(E{tr}+H{tr}-K{tr},"")', f_tc)
        ws.write_formula(tot_i, 18, f'=IFERROR(R{tr}-Q{tr},"")', f_tc)
        ws.write_formula(tot_i, 19, f'=IFERROR(ROUND(L{tr}/{days_elapsed},2),"")', f_tc)
        ws.write_formula(tot_i, 20, f'=IFERROR(IF(ROUND(Q{tr}/T{tr},0)=0,"",ROUND(Q{tr}/T{tr},0)),"")', f_tn)
        ws.write_formula(tot_i, 21, f'=IFERROR(ROUND(U{tr}/30.42,0),"")', f_tn)
        ws.write_formula(tot_i, 23, f'=IF(Q{tr}>0,Q{tr}-((E{tr}+H{tr})-L{tr}),0)', f_tc)
        if inc_exp:
            ws.write_formula(tot_i, 24, f"=SUM(Y{first_er}:Y{tot_i})", f_tc)
            ws.write_formula(tot_i, 25, f"=X{tr}-Y{tr}", f_tc)
        cur_r = tot_i + 2

    ws.set_column(0, 0, 3)
    ws.set_column(1, 1, 22)
    for c in range(2, 26):
        ws.set_column(c, c, 10 if c in [2, 5, 8, 13, 20, 21] else (12 if c in [3, 6, 9, 14] else 16))
    ws.freeze_panes(4, 2)
    wb.close()
    return output.getvalue()


# ==============================================================================
# STOCK SUMMARY, REVALUATION MATRIX, SOLD, TOTAL P/L & MONTHLY MERGED EXPORTERS
# ==============================================================================
def _col_letter(n: int) -> str:
    res = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def build_stock_pivot_df(df_stk: pd.DataFrame, group_col: str, custom_order=None) -> pd.DataFrame:
    if df_stk.empty or group_col not in df_stk.columns:
        return pd.DataFrame()
    tmp = df_stk.copy()
    tmp[group_col] = tmp[group_col].fillna("").astype(str).str.strip().replace("", "(blank)")
    g = tmp.groupby(group_col, as_index=False).agg(
        Stones=("Pcs", "sum") if "Pcs" in tmp.columns else ("Stone ID", "count"),
        Weight=("Weight", "sum"),
        Amount=("Cost Amount $", "sum"),
    )
    g["$/Cts"] = np.where(g["Weight"] > 0, g["Amount"] / g["Weight"], 0.0)
    if custom_order:
        g["__o"] = g[group_col].apply(lambda x: custom_order.index(x) if x in custom_order else 999)
        g = g.sort_values(["__o", "Amount"], ascending=[True, False]).drop(columns="__o")
    else:
        g = g.sort_values("Amount", ascending=False)
    g = g[[group_col, "Stones", "Weight", "$/Cts", "Amount"]].rename(columns={"Amount": "Amount $"}).reset_index(drop=True)
    if group_col == "Size Group":
        g[group_col] = g[group_col].map(format_size_label)
    tot = pd.DataFrame([{
        group_col: "Grand Total",
        "Stones": g["Stones"].sum(),
        "Weight": g["Weight"].sum(),
        "$/Cts": g["Amount $"].sum() / g["Weight"].sum() if g["Weight"].sum() > 0 else 0.0,
        "Amount $": g["Amount $"].sum(),
    }])
    return pd.concat([g, tot], ignore_index=True)


def build_sold_breakdown_df(s_filt: pd.DataFrame, grp_col: str, ord_list: list, disc_col: str, rate_col: str, diff_col: str) -> pd.DataFrame:
    if s_filt.empty:
        return pd.DataFrame()
    g = s_filt.groupby(grp_col, as_index=False).agg(
        Pcs=("Pcs", "sum"), Weight=("Weight", "sum"),
        Sold_Amt=("Sale/Sold Amount $", "sum"), Cost_Amt=("Cost Amount $", "sum"), Rap_Total=("Rap Total", "sum"),
    )
    g["Avg. Size"] = np.where(g["Pcs"] > 0, g["Weight"] / g["Pcs"], 0.0)
    g[disc_col] = np.where(g["Rap_Total"] > 0, (g["Sold_Amt"] / g["Rap_Total"] - 1.0) * 100.0, 0.0)
    g[rate_col] = np.where(g["Weight"] > 0, g["Sold_Amt"] / g["Weight"], 0.0)
    g[diff_col] = np.where(g["Cost_Amt"] > 0, ((g["Sold_Amt"] - g["Cost_Amt"]) / g["Cost_Amt"]) * 100.0, 0.0)
    g["__o"] = g[grp_col].apply(lambda x: ord_list.index(x) if x in ord_list else 999)
    g = g.sort_values("__o").drop(columns="__o").reset_index(drop=True)
    if grp_col == "Size":
        g[grp_col] = g[grp_col].map(format_size_label)

    tp, tw, ts, tc, tr = g["Pcs"].sum(), g["Weight"].sum(), g["Sold_Amt"].sum(), g["Cost_Amt"].sum(), g["Rap_Total"].sum()
    tot = pd.DataFrame([{
        grp_col: "Grand Total", "Pcs": tp, "Weight": tw,
        "Avg. Size": (tw / tp) if tp > 0 else 0.0,
        disc_col: ((ts / tr - 1.0) * 100.0) if tr > 0 else 0.0,
        rate_col: (ts / tw) if tw > 0 else 0.0,
        "Sold_Amt": ts, "Cost_Amt": tc,
        diff_col: (((ts - tc) / tc) * 100.0) if tc > 0 else 0.0,
    }])
    cols = [grp_col, "Pcs", "Weight", "Avg. Size", disc_col, rate_col, "Sold_Amt", "Cost_Amt", diff_col]
    return pd.concat([g[cols], tot], ignore_index=True).rename(columns={"Sold_Amt": "Sold Amount $", "Cost_Amt": "Cost Amount $"})


def generate_stock_summary_excel(tables_dict: dict, title_str: str) -> bytes:
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet("Stock Summary")
    ws.hide_gridlines(2)
    mk = lambda *a, **kw: _mk_xl_fmt(wb, *a, **kw)
    f_hdr, f_lbl = mk("#1F4E78", "#FFFFFF", True, "center"), mk(None, "#000000", True, "left")
    f_i, f_w, f_c = mk(nf="#,##0"), mk(nf="#,##0.00"), mk(nf="$ #,##0.00")
    f_tl = mk("#1F4E78", "#FFFFFF", True, "left", None, 2, 2)
    f_ti, f_tw, f_tc = mk("#2F5597", "#FFFFFF", True, "right", "#,##0", 2, 2), mk("#2F5597", "#FFFFFF", True, "right", "#,##0.00", 2, 2), mk("#2F5597", "#FFFFFF", True, "right", "$ #,##0.00", 2, 2)

    ws.write(0, 0, title_str, wb.add_format({"font_name": "Century Gothic", "font_size": 13, "bold": True, "font_color": "#1F4E78"}))
    rc = 2
    for df_t in tables_dict.values():
        if df_t.empty:
            continue
        for ci, col in enumerate(df_t.columns):
            ws.write(rc, ci, col, f_hdr)
        dt = df_t[df_t.iloc[:, 0] != "Grand Total"].reset_index(drop=True)
        f_er = rc + 2
        for idx, r in dt.iterrows():
            ri = rc + 1 + idx
            ws.write(ri, 0, r.iloc[0], f_lbl)
            ws.write_number(ri, 1, r["Stones"], f_i)
            ws.write_number(ri, 2, r["Weight"], f_w)
            ws.write_formula(ri, 3, f"=IFERROR(E{ri + 1}/C{ri + 1},0)", f_c)
            ws.write_number(ri, 4, r["Amount $"], f_c)
        ti = rc + 1 + len(dt)
        ws.write(ti, 0, "Grand Total", f_tl)
        ws.write_formula(ti, 1, f"=SUM(B{f_er}:B{ti})", f_ti)
        ws.write_formula(ti, 2, f"=SUM(C{f_er}:C{ti})", f_tw)
        ws.write_formula(ti, 3, f"=IFERROR(E{ti + 1}/C{ti + 1},0)", f_tc)
        ws.write_formula(ti, 4, f"=SUM(E{f_er}:E{ti})", f_tc)
        rc = ti + 3
    ws.set_column(0, 0, 22)
    ws.set_column(1, 2, 13)
    ws.set_column(3, 4, 16)
    wb.close()
    return output.getvalue()


def generate_matrix_excel(df_mat: pd.DataFrame, sheet_name: str, title_str: str) -> bytes:
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet(sheet_name)
    ws.hide_gridlines(2)
    mk = lambda *a, **kw: _mk_xl_fmt(wb, *a, **kw)
    f_hdr, f_lbl = mk("#1F4E78", "#FFFFFF", True, "center"), mk(None, "#000000", True, "left")
    f_cur, f_ct = mk(nf="$ #,##0.00"), mk("#E8EEF8", "#000000", True, "right", "$ #,##0.00")
    f_tot, f_tl = mk("#2F5597", "#FFFFFF", True, "right", "$ #,##0.00", 2, 2), mk("#1F4E78", "#FFFFFF", True, "left", None, 2, 2)

    ws.write(0, 0, title_str, wb.add_format({"font_name": "Century Gothic", "font_size": 13, "bold": True, "font_color": "#1F4E78"}))
    cols = [c for c in df_mat.columns if c != "Grand Total"]
    dr = df_mat[df_mat.iloc[:, 0] != "Grand Total"].reset_index(drop=True)
    for ci, col in enumerate(cols + ["Grand Total"]):
        ws.write(2, ci, col, f_hdr)
    last_cl = _col_letter(len(cols))
    for idx, r in dr.iterrows():
        ri = 3 + idx
        ws.write(ri, 0, r.iloc[0], f_lbl)
        for ci in range(1, len(cols)):
            ws.write_number(ri, ci, float(r.iloc[ci]), f_cur)
        ws.write_formula(ri, len(cols), f"=SUM(B{ri + 1}:{last_cl}{ri + 1})", f_ct)
    ti = 3 + len(dr)
    ws.write(ti, 0, "Grand Total", f_tl)
    for ci in range(1, len(cols) + 1):
        cl = _col_letter(ci + 1)
        ws.write_formula(ti, ci, f"=SUM({cl}4:{cl}{ti})", f_tot)
    ws.set_column(0, 0, 18)
    ws.set_column(1, len(cols), 14)
    wb.close()
    return output.getvalue()


def generate_total_rev_pl_excel(df_pl: pd.DataFrame, total_exp: float, period_label: str) -> bytes:
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet("TOTAL STOCK.REVALUATION")
    ws.hide_gridlines(2)
    mk = lambda *a, **kw: _mk_xl_fmt(wb, *a, **kw)
    f_ban = wb.add_format({"font_name": "Century Gothic", "font_size": 13, "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F4E78", "align": "center"})
    f_hdr = mk("#5B9BD5", "#000000", True, "center", extra={"text_wrap": True})
    f_lbl = mk(None, "#000000", True, "left")
    f_i, f_w, f_c, f_p = mk(nf="#,##0"), mk(nf="#,##0.00"), mk(nf="$ #,##0.00"), mk(nf="0.00%")
    f_tl = mk("#1F4E78", "#FFFFFF", True, "left", None, 2, 2)
    f_ti, f_tw, f_tc, f_tp = mk("#2F5597", "#FFFFFF", True, "right", "#,##0", 2, 2), mk("#2F5597", "#FFFFFF", True, "right", "#,##0.00", 2, 2), mk("#2F5597", "#FFFFFF", True, "right", "$ #,##0.00", 2, 2), mk("#2F5597", "#FFFFFF", True, "right", "0.00%", 2, 2)

    ws.merge_range(1, 1, 1, 11, f"LAXMI DIAMOND PVT. LTD. — {period_label}", f_ban)
    ws.set_row(3, 28)
    for ci, h in enumerate(["Handler", "Pcs", "Weight", "Cost Amount $", "Sold Amount $", "P/L Amount", "P/L %", "Stock Revaluation $(+/-)", "Profit Margin Impact %", "P/L Comp With S.REV $", "Per(%)"]):
        ws.write(3, 1 + ci, h, f_hdr)
    dr = df_pl[df_pl["Handler"] != "Grand Total"].reset_index(drop=True)
    for idx, r in dr.iterrows():
        ri, er = 4 + idx, 5 + idx
        ws.write(ri, 1, r["Handler"], f_lbl)
        ws.write_number(ri, 2, r["Pcs"], f_i)
        ws.write_number(ri, 3, r["Weight"], f_w)
        ws.write_number(ri, 4, r["Cost Amount $"], f_c)
        ws.write_number(ri, 5, r["Sold Amount $"], f_c)
        ws.write_formula(ri, 6, f"=F{er}-E{er}", f_c)
        ws.write_formula(ri, 7, f"=IFERROR(G{er}/E{er},0)", f_p)
        ws.write_number(ri, 8, r["Stock Revaluation $(+/-)"], f_c)
        ws.write_formula(ri, 9, f"=IFERROR(I{er}/F{er},0)", f_p)
        ws.write_formula(ri, 10, f"=G{er}+I{er}", f_c)
        ws.write_formula(ri, 11, f"=IFERROR(K{er}/F{er},0)", f_p)
    ti = 4 + len(dr)
    tr = ti + 1
    ws.write(ti, 1, "Grand Total", f_tl)
    for ci, cl, fm in [(2, "C", f_ti), (3, "D", f_tw), (4, "E", f_tc), (5, "F", f_tc), (8, "I", f_tc)]:
        ws.write_formula(ti, ci, f"=SUM({cl}5:{cl}{ti})", fm)
    ws.write_formula(ti, 6, f"=F{tr}-E{tr}", f_tc)
    ws.write_formula(ti, 7, f"=IFERROR(G{tr}/E{tr},0)", f_tp)
    ws.write_formula(ti, 9, f"=IFERROR(I{tr}/F{tr},0)", f_tp)
    ws.write_formula(ti, 10, f"=G{tr}+I{tr}", f_tc)
    ws.write_formula(ti, 11, f"=IFERROR(K{tr}/F{tr},0)", f_tp)
    ws.merge_range(ti + 2, 8, ti + 2, 9, "Total Expenses", f_tl)
    ws.write_number(ti + 2, 10, total_exp, f_tc)
    ws.merge_range(ti + 3, 8, ti + 3, 9, f'=IF(K{ti + 4}>=0,"Profit Amount","Loss Amount")', f_tl)
    ws.write_formula(ti + 3, 10, f"=K{tr}-K{ti + 3}", f_tc)
    ws.set_column(1, 1, 24)
    ws.set_column(2, 11, 15)
    wb.close()
    return output.getvalue()


def build_monthly_merged_excel(months_filter: list, df_io, df_stock, df_reval, df_wl, df_manual, df_logs) -> bytes:
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    hdr_f = _mk_xl_fmt(wb, "#1F4E78", "#FFFFFF", True, "center")
    txt_f, num_f, int_f, dt_f = _mk_xl_fmt(wb, align="left"), _mk_xl_fmt(wb, nf="#,##0.00"), _mk_xl_fmt(wb, nf="#,##0"), _mk_xl_fmt(wb, nf="dd-mmm-yyyy")

    def _flt(fr):
        if fr is None or fr.empty:
            return pd.DataFrame()
        return fr[fr["Month"].astype(str).isin(months_filter)].copy() if (months_filter and "Month" in fr.columns) else fr.copy()

    def _write_sh(name, fr):
        if fr is None or fr.empty:
            return
        ws = wb.add_worksheet(name[:31])
        ws.freeze_panes(1, 0)
        for ci, col in enumerate(fr.columns):
            ws.write(0, ci, str(col), hdr_f)
            ws.set_column(ci, ci, max(12, min(28, len(str(col)) + 4)))
        int_c = {"Pcs", "Rows", "Sr. No.", "Age", "Stone Age", "Interest Free Days"}
        for ri, row in enumerate(fr.itertuples(index=False, name=None), start=1):
            for ci, val in enumerate(row):
                cn = str(fr.columns[ci])
                if pd.isna(val):
                    ws.write(ri, ci, "", txt_f)
                elif isinstance(val, pd.Timestamp):
                    ws.write_datetime(ri, ci, val.to_pydatetime().replace(tzinfo=None), dt_f)
                elif isinstance(val, (int, np.integer)) or (cn in int_c and isinstance(val, (float, np.floating))):
                    ws.write_number(ri, ci, float(val), int_f)
                elif isinstance(val, (float, np.floating)):
                    ws.write_number(ri, ci, float(val), num_f)
                else:
                    s = str(val)
                    ws.write(ri, ci, "" if s in ("nan", "None", "NaT") else s, txt_f)

    m_log = _flt(df_logs)
    if not m_log.empty:
        m_log = m_log.drop(columns=["Stored File"], errors="ignore").reset_index(drop=True)
        m_log.insert(0, "Sr. No.", range(1, len(m_log) + 1))
        _write_sh("Upload Log", m_log)
    for sh, fr in [("Inward & Outward", df_io), ("Current Stock", df_stock), ("Revaluation", df_reval), ("Weight Loss", df_wl), ("Expense & Interest", df_manual)]:
        _write_sh(sh, _flt(fr))
    if not wb.worksheets():
        wb.add_worksheet("Summary").write(0, 0, "No merged records found for selected month.", txt_f)
    wb.close()
    return output.getvalue()


# ==============================================================================
# MASTER EXCEL TEMPLATE INJECTOR (18 PIVOTS & 3 SLICERS)
# ==============================================================================
def _build_sheet_xml_with_data(orig_xml: str, df: pd.DataFrame, date_cols: set):
    m_r1 = re.search(r'<row[^>]*r="1"[^>]*>.*?</row>', orig_xml, flags=re.DOTALL)
    row1_xml = m_r1.group(0) if m_r1 else ""
    m_r2 = re.search(r'<row[^>]*r="2"[^>]*>.*?</row>', orig_xml, flags=re.DOTALL)
    col_styles = {c.group(1): c.group(2) for c in re.finditer(r'<c\s+r="([A-Z]+)2"[^>]*?s="(\d+)"', m_r2.group(0))} if m_r2 else {}

    work, d_idxs = df.copy(), set()
    for idx, cname in enumerate(work.columns):
        if cname in date_cols:
            d_idxs.add(idx)
            work[cname] = (pd.to_datetime(work[cname], errors="coerce") - pd.Timestamp("1899-12-30")).dt.days.astype("float64")

    ncols = len(work.columns)
    c_ltrs = [_col_letter(i + 1) for i in range(ncols)]
    s_attrs = [f' s="{col_styles[cl]}"' if cl in col_styles else "" for cl in c_ltrs]
    rows_xml = [row1_xml]
    for r_off, r_vals in enumerate(work.itertuples(index=False, name=None)):
        rn, cells = r_off + 2, []
        for ci, val in enumerate(r_vals):
            cl, sa = c_ltrs[ci], s_attrs[ci]
            if val is None or val != val:
                cells.append(f'<c r="{cl}{rn}"{sa}/>')
            elif ci in d_idxs:
                cells.append(f'<c r="{cl}{rn}"{sa}><v>{int(val)}</v></c>')
            elif isinstance(val, (int, float, np.integer, np.floating)):
                cells.append(f'<c r="{cl}{rn}"{sa}><v>{val}</v></c>')
            else:
                sv = str(val)
                cells.append(f'<c r="{cl}{rn}"{sa}/>' if sv in ("", "NaT", "nan", "None") else f'<c r="{cl}{rn}"{sa} t="inlineStr"><is><t>{escape(sv)}</t></is></c>')
        rows_xml.append(f'<row r="{rn}" spans="1:{ncols}">{"".join(cells)}</row>')

    lr = max(2, len(work) + 1)
    upd = re.sub(r"<sheetData>.*?</sheetData>", lambda _: f"<sheetData>{''.join(rows_xml)}</sheetData>", orig_xml, flags=re.DOTALL)
    return re.sub(r'<dimension\s+ref="[^"]*"\s*/>', f'<dimension ref="A1:{c_ltrs[-1]}{lr}"/>', upd), lr


def _fix_sold_sheet_fancy_formulas(s10: str) -> str:
    tok = 'Movement[Weight],Movement[Shape],$F$5,Movement[Size],$H$5,Movement[Color],$I$5,Movement[Clarity],$J$5,Movement[Cut Group],$K$5,Movement[Fluo],$L$5,Movement[Status],"Sales Invoice",Movement[Month],'
    fixed = re.sub(r'(__W__[A-Z]+\$8\),)SUMIFS\(Movement\[Pcs\]', r'\1SUMIFS(Movement[Weight]', s10.replace(tok, "__W__")).replace("__W__", tok)
    return re.sub(
        r'(SUMIFS\(Movement\[Rap Total\],Movement\[Shape\],\$F\$5,Movement\[Size\],\$H\$5,Movement\[Color\],\$I\$5,Movement\[Clarity\],\$J\$5,Movement\[Fluo\],\$L\$5,Movement\[Status\],"Sales Invoice",Movement\[Month\],[A-Z]+\$8\))(\),"")',
        r'\1%-100\2',
        fixed,
    )


def inject_into_master_template(template_path: str, df_io, df_stock, df_reval, df_wl) -> bytes:
    out_buf = io.BytesIO()
    io_al = df_io[MASTER_IO_COLS].copy() if not df_io.empty else pd.DataFrame()
    stk_al = df_stock.reindex(columns=STOCK_MASTER_COLS, fill_value="") if not df_stock.empty else pd.DataFrame()

    rev_26 = [
        "Month", "Column1", "Handler", "Stone ID", "Dia. Cts",
        "Cost Rap$", "Cost Disc%", "Cost $/Cts", "Cost Amount$",
        "New Cost Rap$", "New Cost Disc%", "New Cost $/Cts", "New Cost Amount$",
        "PL Amount$", "PL Percentage", "Stone Age", "Interest Free Days",
        "Colour", "Clarity", "Size Group", "Shape Group", "Shape", "Cut", "Cut_G", "Fluo", "Size",
    ]
    rev_al = pd.DataFrame()
    if not df_reval.empty:
        rev_al = df_reval.copy()
        if "Revaluation Date" in rev_al.columns and "Column1" not in rev_al.columns:
            rev_al["Column1"] = rev_al["Revaluation Date"]
        if "Cut_G" not in rev_al.columns:
            rev_al["Cut_G"] = rev_al.get("Cut", "")
        rev_al = rev_al.reindex(columns=rev_26, fill_value="")

    wl_25 = [
        "Loss Date", "Stone #", "Shape", "Color", "Clarity", "Cut", "Pol.",
        "Sym.", "Flu.", "W Loss Type", "Old Rap $", "Old Cts.", "Old Dis%",
        "Old $/Cts", "Old Amt $", "New Rap $", "New Cts.", "New Dis%",
        "New $/Cts", "New Amt $", "Loss Cts.", "Diff Dis%", "Diff $/Cts", "Handler", "Month",
    ]
    wl_al = df_wl.reindex(columns=wl_25, fill_value="") if not df_wl.empty else pd.DataFrame()

    tbl_upd, sh_rep = {}, {}
    specs = [
        (stk_al, "xl/worksheets/sheet2.xml", {"Upload Date"}, "xl/tables/table1.xml", "AK"),
        (io_al, "xl/worksheets/sheet5.xml", {"Date"}, "xl/tables/table4.xml", "W"),
        (rev_al, "xl/worksheets/sheet4.xml", {"Column1"}, "xl/tables/table3.xml", "Z"),
        (wl_al, "xl/worksheets/sheet3.xml", {"Loss Date"}, "xl/tables/table2.xml", "Y"),
    ]
    with zipfile.ZipFile(template_path, "r") as zin, zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        names = set(zin.namelist())
        for df_x, sh_p, d_cols, tbl_p, c_ltr in specs:
            if not df_x.empty and sh_p in names:
                xml_n, lr = _build_sheet_xml_with_data(zin.read(sh_p).decode("utf-8"), df_x, d_cols)
                sh_rep[sh_p], tbl_upd[tbl_p] = xml_n.encode("utf-8"), (c_ltr, lr)
        for item in zin.infolist():
            fn = item.filename
            if fn == "xl/calcChain.xml":
                continue
            if fn in sh_rep:
                zout.writestr(item, sh_rep[fn])
            elif fn == "xl/worksheets/sheet10.xml":
                zout.writestr(item, _fix_sold_sheet_fancy_formulas(zin.read(fn).decode("utf-8")).encode("utf-8"))
            elif fn in tbl_upd:
                cl, lr = tbl_upd[fn]
                tx = re.sub(r'\s*totalsRowCount="1"', ' totalsRowShown="0"', re.sub(r'\bref="A1:[A-Z]+\d+"', f'ref="A1:{cl}{lr}"', zin.read(fn).decode("utf-8")))
                zout.writestr(item, tx.encode("utf-8"))
            elif fn.startswith("xl/pivotCache/pivotCacheDefinition") and fn.endswith(".xml"):
                pc = zin.read(fn).decode("utf-8")
                pc = re.sub(r'refreshOnLoad="[^"]*"', 'refreshOnLoad="1"', pc) if "refreshOnLoad=" in pc else pc.replace("<pivotCacheDefinition ", '<pivotCacheDefinition refreshOnLoad="1" ', 1)
                zout.writestr(item, pc.encode("utf-8"))
            else:
                zout.writestr(item, zin.read(fn))
    return out_buf.getvalue()


# ==============================================================================
# SIDEBAR (CONTROLS & CLOUD STATUS) + CACHED DATA LOAD
# ==============================================================================
st.sidebar.subheader("⚙️ Global Controls")

st.session_state.setdefault("sb_month_sel", MONTHS_LIST[0])
st.session_state.setdefault("up_month_sel", st.session_state["sb_month_sel"])


def _sync_month(src_key):
    val = st.session_state[src_key]
    st.session_state["sb_month_sel"] = val
    st.session_state["up_month_sel"] = val


selected_month = st.sidebar.selectbox("Select Active Month", MONTHS_LIST, key="sb_month_sel", on_change=_sync_month, args=("sb_month_sel",))
cl_def = "Nov'2025-26" if selected_month == "Nov'2026-27" else MONTHS_LIST[max(0, MONTHS_LIST.index(selected_month) - 1)]
selected_cl_month = st.sidebar.text_input("Closing / Prev Month (Cl. Month)", value=cl_def)
replace_mode = st.sidebar.checkbox("Replace existing data for selected Month & Status", value=True, help="Prevents duplicates if you re-upload a corrected file.")

st.sidebar.divider()
st.sidebar.subheader("☁️ Permanent Cloud DB")
if _CLOUD_TOKEN and _CLOUD_REPO:
    if _CLOUD_BOOT_STATUS.get("error"):
        st.sidebar.error(f"Cloud DB Error: {_CLOUD_BOOT_STATUS['error'][:120]}")
    else:
        st.sidebar.success(f"Connected: `{_CLOUD_REPO}`")
    if st.sidebar.button("🔄 Pull Latest from Cloud DB", use_container_width=True, key="btn_cloud_pull"):
        with st.spinner("Syncing latest files from Cloud DB..."):
            pulled, err = force_pull_all_from_cloud_db()
            if err:
                st.sidebar.error(f"Sync failed: {err}")
            elif pulled:
                st.sidebar.success(f"Pulled {len(pulled)} files!")
                st.rerun()
            else:
                st.sidebar.info("No files in Cloud DB yet.")
else:
    st.sidebar.warning("Cloud DB not connected (Add GITHUB_TOKEN & GITHUB_DATA_REPO in Secrets)")

st.sidebar.divider()
st.sidebar.subheader("📦 Parquet Storage Status")
df_io_master = load_parquet(IO_FILE, norm_color=True)
df_stock_master = load_parquet(STOCK_FILE, norm_color=True)
df_reval_master = load_parquet(REVAL_FILE, norm_color=True)
df_wl_master = load_parquet(WL_FILE)
df_manual_master = load_parquet(MANUAL_FILE)
df_upload_logs = load_parquet(LOG_FILE)

for lbl, df_x, fp in [("Inward/Outward", df_io_master, IO_FILE), ("Current Stock", df_stock_master, STOCK_FILE), ("Revaluation", df_reval_master, REVAL_FILE), ("Weight Loss", df_wl_master, WL_FILE)]:
    st.sidebar.write(f"**{lbl}:** {len(df_x):,} rows ({file_mb(fp)})")
st.sidebar.write(f"**Expense/Interest:** {len(df_manual_master):,} rows")

active_tpl = find_master_template()
st.sidebar.divider()
if active_tpl:
    st.sidebar.success(f"📑 Pivot Template: Ready ({file_mb(active_tpl)})")
else:
    st.sidebar.warning("📑 Pivot Template: Not found (Upload in Reports)")


# ==============================================================================
# MAIN PAGE EXECUTIVE BRAND HEADER & FROZEN TOP NAVIGATION
# ==============================================================================
st.markdown(
    f"""<div class="app-brand-bar">
        <div class="app-brand-left">
            <div class="app-brand-logo">{APP_LOGO_SVG}</div>
            <div>
                <div class="app-brand-title">Diamond Handlers Analytics</div>
                <div class="app-brand-sub">Inventory, Ledger &amp; Performance Intelligence</div>
            </div>
        </div>
        <div class="app-brand-pill">Active Period: {escape(selected_month)}</div>
    </div>""",
    unsafe_allow_html=True,
)

MAIN_TABS = [
    "📤 Monthly Upload & Auto-Merge",
    "✍️ Expense & Interest (Manual)",
    "🔍 Master Data & Audit",
    "📊 Reports & Pivot Export",
]
REPORT_SUB_TABS = [
    "📒 Ledger",
    "🔄 Goods In-Out Summary",
    "💎 Stock Summary",
    "📉 Revaluation Breakup",
    "💵 Sold",
    "💰 Total Stock & Revaluation",
    "📥 Full Pivot Workbook (.xlsx)",
]


def _set_main_tab(lbl):
    st.session_state["active_main_tab"] = lbl


def _set_sub_tab(lbl):
    st.session_state["active_sub_tab"] = lbl


if st.session_state.get("active_main_tab") not in MAIN_TABS:
    st.session_state["active_main_tab"] = MAIN_TABS[0]
if st.session_state.get("active_sub_tab") not in REPORT_SUB_TABS:
    st.session_state["active_sub_tab"] = REPORT_SUB_TABS[0]

with st.container(key="nav-main-bar"):
    m_cols = st.columns(len(MAIN_TABS))
    for i, t_lbl in enumerate(MAIN_TABS):
        m_cols[i].button(
            t_lbl,
            key=f"nav_main_btn_{i}",
            type="primary" if st.session_state["active_main_tab"] == t_lbl else "secondary",
            use_container_width=True,
            on_click=_set_main_tab,
            args=(t_lbl,),
        )

active_main = st.session_state["active_main_tab"]
if active_main == MAIN_TABS[3]:
    with st.container(key="nav-sub-bar"):
        s_cols = st.columns([0.75, 1.35, 1.0, 1.25, 0.65, 1.5, 1.5])
        for i, s_lbl in enumerate(REPORT_SUB_TABS):
            s_cols[i].button(
                s_lbl,
                key=f"nav_sub_btn_{i}",
                type="primary" if st.session_state["active_sub_tab"] == s_lbl else "secondary",
                use_container_width=True,
                on_click=_set_sub_tab,
                args=(s_lbl,),
            )
    active_sub = st.session_state["active_sub_tab"]
    scroll_box = st.container(border=False, key=f"scroll-body-reports-{REPORT_SUB_TABS.index(active_sub)}")
else:
    active_sub = None
    scroll_box = st.container(border=False, key=f"scroll-body-main-{MAIN_TABS.index(active_main)}")


# ==============================================================================
# SCROLLABLE BODY (ONLY THIS CONTAINER SCROLLS)
# ==============================================================================
with scroll_box:
    # --------------------------------------------------------------------------
    # TAB 1: MONTHLY UPLOAD, AUTO-MERGE, UPLOAD LOG & RAW FILE BACKUP
    # --------------------------------------------------------------------------
    if active_main == MAIN_TABS[0]:
        up_h1, up_h2, up_h3 = st.columns([2.5, 1.5, 1.5])
        up_h1.subheader("📤 Upload Monthly Raw Files")
        with up_h2:
            st.selectbox("Select Upload Month", MONTHS_LIST, key="up_month_sel", on_change=_sync_month, args=("up_month_sel",))
        with up_h3:
            st.text_input("Prev / Cl. Month (Auto)", value=selected_cl_month, disabled=True)

        st.info("Attached files stay remembered on refresh. Merged datasets & original files auto-sync to your Permanent Cloud DB.")

        c1, c2, c3 = st.columns(3)
        with c1:
            w_op = st.file_uploader("1. Opening Stock (1st Month Only)", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_1")
            w_cs = st.file_uploader("2. Current / Closing Stock (Auto-links Closing, Next Opening & Stock Summary)", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_2")
            w_in = st.file_uploader("3. New Inward (Multiple allowed)", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_3")
        with c2:
            w_sa = st.file_uploader("4. Sales Invoice", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_4")
            w_tp = st.file_uploader("5. Transfer (+) [Uses Handler To]", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_5")
            w_tm = st.file_uploader("6. Transfer (-) [Uses Handler From]", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_6")
        with c3:
            w_pu = st.file_uploader("7. Purchase", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_7")
            w_rv = st.file_uploader("8. Stock Revaluation (.csv / .xlsx)", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="up_8")
            w_wl = st.file_uploader("9. Weight Loss (.xlsx / .xls)", type=["xlsx", "xls"], accept_multiple_files=True, key="up_9")

        slots = {
            "Opening Stock": sync_persistent_uploads("opening", w_op),
            "Current / Closing Stock": sync_persistent_uploads("curr_stock", w_cs),
            "New Inward": sync_persistent_uploads("inward", w_in),
            "Sales Invoice": sync_persistent_uploads("sales", w_sa),
            "Transfer (+)": sync_persistent_uploads("trn_plus", w_tp),
            "Transfer (-)": sync_persistent_uploads("trn_minus", w_tm),
            "Purchase": sync_persistent_uploads("purchase", w_pu),
            "Stock Revaluation": sync_persistent_uploads("reval", w_rv),
            "Weight Loss": sync_persistent_uploads("wl", w_wl),
        }
        att = [f"**{lbl}:** {', '.join(x['name'] for x in fl)}" for lbl, fl in slots.items() if fl]
        if att:
            st.caption("📎 **Currently Attached (Survives Page Refresh):** " + " | ".join(att))

        with st.container(key="compact-row-upload"):
            process_clicked = st.button("🚀 Fast Process, Merge & Sync to Cloud DB", type="primary", key="btn_process_merge")
            clear_clicked = st.button("🗑️ Clear Attached", key="btn_clear_attached")
        if clear_clicked:
            clear_persistent_uploads()
            st.rerun()

        if process_clicked:
            new_io, new_logs, msgs, warns = [], [], [], []
            m_lbl, ts = ("Replace" if replace_mode else "Append"), _now_ist_str()
            n_idx = MONTHS_LIST.index(selected_month) + 1
            next_m = MONTHS_LIST[n_idx] if n_idx < len(MONTHS_LIST) else f"Next_{selected_month}"

            io_specs = [
                ("Opening Stock", slots["Opening Stock"], lambda f: parse_opening_closing(f, selected_month, selected_cl_month, "Opening"), "Cost Amount $", ""),
                ("New Inward", slots["New Inward"], lambda f: parse_inward(f, selected_month, selected_cl_month), "Cost Amount $", ""),
                ("Sales Invoice", slots["Sales Invoice"], lambda f: parse_sales(f, selected_month, selected_cl_month), "Sale/Sold Amount $", ""),
                ("Transfer (+)", slots["Transfer (+)"], lambda f: parse_transfer(f, "Transfer (+)", selected_month, selected_cl_month), "Cost Amount $", ""),
                ("Transfer (-)", slots["Transfer (-)"], lambda f: parse_transfer(f, "Transfer (-)", selected_month, selected_cl_month), "Sale/Sold Amount $", ""),
                ("Purchase", slots["Purchase"], lambda f: parse_purchase(f, selected_month, selected_cl_month), "Cost Amount $", ""),
            ]
            with st.spinner("Fast parsing, merging, backing up originals & syncing to Cloud DB..."):
                try:
                    for cat, flist, fn_p, amt_col, note in io_specs:
                        for f in flist:
                            df_p = fn_p(f)
                            new_io.append(df_p)
                            new_logs.append(_log_and_store_raw(f, ts, selected_month, cat, len(df_p), df_p["Weight"].sum(), df_p[amt_col].sum(), m_lbl, warns))
                            msgs.append(f"✅ {cat} ({f['name']}): {len(df_p):,} rows{note}")

                    if slots["Current / Closing Stock"]:
                        stk_fr = []
                        for f in slots["Current / Closing Stock"]:
                            df_p = parse_current_stock(f, selected_month)
                            stk_fr.append(df_p)
                            new_io.append(stock_to_closing_io(df_p, next_m, selected_month))
                            new_logs.append(_log_and_store_raw(f, ts, selected_month, "Current / Closing Stock", len(df_p), df_p["Weight"].sum(), df_p["Cost Amount $"].sum(), m_lbl, warns))
                            msgs.append(f"✅ Current / Closing Stock ({f['name']}): {len(df_p):,} rows (Updated Stock Summary + Linked as {selected_month} Closing & {next_m} Opening)")
                        df_stock_master = pd.concat(stk_fr, ignore_index=True)
                        ok, msg = save_parquet(df_stock_master, STOCK_FILE)
                        if ok and _CLOUD_TOKEN:
                            msgs.append("☁️ Current Stock synced permanently to Cloud DB")
                        elif not ok:
                            warns.append(f"Current Stock Cloud Sync: {msg}")

                    if new_io:
                        df_io_master = upsert_master(df_io_master, pd.concat(new_io, ignore_index=True), ["Month", "Status"], replace_mode)
                        ok, msg = save_parquet(df_io_master, IO_FILE)
                        if ok and _CLOUD_TOKEN:
                            msgs.append("☁️ Inward/Outward synced permanently to Cloud DB")
                        elif not ok:
                            warns.append(f"Inward/Outward Cloud Sync: {msg}")

                    for cat, flist, fn_p, m_df, fp, w_col, a_col in [
                        ("Stock Revaluation", slots["Stock Revaluation"], lambda f: parse_revaluation(f, selected_month), df_reval_master, REVAL_FILE, "Dia. Cts", "PL Amount$"),
                        ("Weight Loss", slots["Weight Loss"], lambda f: parse_weight_loss(f, selected_month, df_io_master), df_wl_master, WL_FILE, "Loss Cts.", "New Amt $"),
                    ]:
                        if flist:
                            fr_l = []
                            for f in flist:
                                df_p = fn_p(f)
                                fr_l.append(df_p)
                                new_logs.append(_log_and_store_raw(f, ts, selected_month, cat, len(df_p), df_p[w_col].sum() if w_col in df_p.columns else 0.0, df_p[a_col].sum() if a_col in df_p.columns else 0.0, m_lbl, warns))
                            upd_m = upsert_master(m_df, pd.concat(fr_l, ignore_index=True), ["Month"], replace_mode)
                            if cat == "Stock Revaluation":
                                df_reval_master = upd_m
                            else:
                                df_wl_master = upd_m
                            ok, msg = save_parquet(upd_m, fp)
                            msgs.append(f"✅ {cat}: {sum(len(x) for x in fr_l):,} rows merged")
                            if ok and _CLOUD_TOKEN:
                                msgs.append(f"☁️ {cat} synced permanently to Cloud DB")
                            elif not ok:
                                warns.append(f"{cat} Cloud Sync: {msg}")

                    if new_logs:
                        df_upload_logs = append_upload_logs(df_upload_logs, new_logs)
                        save_parquet(df_upload_logs, LOG_FILE)
                    for m_s in msgs:
                        st.success(m_s)
                    for w_s in warns:
                        st.warning(w_s)
                    if not msgs:
                        st.warning("Please attach at least one file before clicking Process.")
                except Exception as e:
                    st.error(f"Error while processing files: {e}")

        st.divider()
        st.subheader("📋 Uploaded Files Log (Sr. No. & Date Wise)")
        if df_upload_logs.empty:
            st.info("No files logged yet. Upload & process files above — every file will be recorded here automatically.")
            matched_months = [selected_month]
        else:
            lf1, lf2, lf3 = st.columns([2, 3, 1])
            log_months = ["All Months"] + [m for m in MONTHS_LIST if m in df_upload_logs["Month"].unique()] + [m for m in df_upload_logs["Month"].unique() if m not in MONTHS_LIST]
            sel_log_m = lf1.selectbox("Month Filter", log_months, index=0, key="log_filter_month")
            log_search = lf2.text_input("Search Month / File Name / Category", value="", placeholder="e.g. Nov, Nov'2026-27, Sales, Inward...", key="log_search_txt")
            lf3.write("")
            lf3.write("")
            log_sort_name = lf3.checkbox("Sort Name Wise", value=False, key="log_sort_name")

            log_view = df_upload_logs.copy()
            log_view["__orig_idx"] = log_view.index
            if sel_log_m != "All Months":
                log_view = log_view[log_view["Month"].astype(str) == sel_log_m]
            if log_search.strip():
                qs = log_search.strip().lower()
                log_view = log_view[
                    log_view["Month"].astype(str).str.lower().str.contains(qs, regex=False)
                    | log_view["File Name"].astype(str).str.lower().str.contains(qs, regex=False)
                    | log_view["Category"].astype(str).str.lower().str.contains(qs, regex=False)
                ]
            if log_sort_name:
                log_view = log_view.sort_values(["File Name", "Upload Date & Time"])
            log_view = log_view.reset_index(drop=True)
            log_view.insert(0, "Sr. No.", range(1, len(log_view) + 1))

            matched_months = (
                [sel_log_m] if sel_log_m != "All Months"
                else (log_view["Month"].dropna().astype(str).unique().tolist() if (log_search.strip() and not log_view.empty) else [selected_month])
            )

            if log_view.empty:
                st.warning("No uploaded files match your search.")
            else:
                cspec = [0.45, 1.4, 0.95, 1.2, 2.45, 0.65, 0.8, 1.1, 0.5, 0.5]
                with st.container(border=True):
                    hc = st.columns(cspec)
                    for ci, hl in enumerate(["Sr.", "Upload Date & Time", "Month", "Category", "File Name", "Rows", "Cts", "Amount $", "⬇️", "🗑️"]):
                        hc[ci].markdown(f"<div style='font-size:12px;font-weight:700;color:#9ab9d4;padding:4px 0;border-bottom:1px solid #30363d;'>{hl}</div>", unsafe_allow_html=True)
                    auto_ready, r_skey = len(log_view) <= 15, st.session_state.get("ready_raw_dl_key", "")
                    for r_idx, r_lg in log_view.iterrows():
                        rc = st.columns(cspec, vertical_alignment="center")
                        oi, ofn, sk = int(r_lg["__orig_idx"]), str(r_lg["File Name"]), str(r_lg.get("Stored File", "")).strip()
                        rc[0].markdown(f"<span style='font-size:12.5px;color:#c9d1d9;'>{int(r_lg['Sr. No.'])}</span>", unsafe_allow_html=True)
                        rc[1].markdown(f"<span style='font-size:12px;color:#c9d1d9;'>{r_lg['Upload Date & Time']}</span>", unsafe_allow_html=True)
                        rc[2].markdown(f"<span style='font-size:12px;color:#c9d1d9;'>{r_lg['Month']}</span>", unsafe_allow_html=True)
                        rc[3].markdown(f"<span style='font-size:12px;color:#9ab9d4;'>{r_lg['Category']}</span>", unsafe_allow_html=True)
                        rc[4].markdown(f"<span style='font-size:12.5px;color:#f0f6fc;font-weight:600;'>{escape(ofn)}</span>", unsafe_allow_html=True)
                        rc[5].markdown(f"<span style='font-size:12px;color:#c9d1d9;'>{int(float(r_lg.get('Rows', 0) or 0)):,}</span>", unsafe_allow_html=True)
                        rc[6].markdown(f"<span style='font-size:12px;color:#c9d1d9;'>{float(r_lg.get('Weight (Cts)', 0) or 0):,.2f}</span>", unsafe_allow_html=True)
                        rc[7].markdown(f"<span style='font-size:12px;color:#c9d1d9;'>$ {float(r_lg.get('Amount ($)', 0) or 0):,.2f}</span>", unsafe_allow_html=True)

                        if not sk or sk in ("nan", "None"):
                            rc[8].button("—", key=f"no_dl_{oi}_{r_idx}", disabled=True, help="Re-upload once to enable download")
                        else:
                            lrp = os.path.join(RAW_DIR, sk)
                            if os.path.exists(lrp) and (auto_ready or r_skey == sk):
                                with open(lrp, "rb") as fp:
                                    rb = fp.read()
                                rc[8].download_button("⬇️", data=rb, file_name=ofn, mime="application/octet-stream", key=f"row_dl_{oi}_{sk}", help=f"Download {ofn}")
                            elif rc[8].button("⬇️", key=f"row_fetch_{oi}_{sk}", help=f"Fetch & Download {ofn}"):
                                with st.spinner(f"Fetching {ofn}..."):
                                    fetched = cloud_db_fetch_raw_file(sk)
                                if fetched:
                                    st.session_state["ready_raw_dl_key"] = sk
                                    st.rerun()
                                else:
                                    st.toast(f"Backup not found for {ofn}")

                        if rc[9].button("🗑️", key=f"row_del_{oi}_{r_idx}", help="Delete this log row"):
                            df_upload_logs = df_upload_logs.drop(index=oi).reset_index(drop=True)
                            save_parquet(df_upload_logs, LOG_FILE)
                            st.rerun()

            m_tag, m_fn = ", ".join(matched_months), "_".join(matched_months).replace("'", "")
            lc1, lc2, lc3, lc4, lc5 = st.columns([1.6, 2.0, 2.3, 1.2, 0.9])
            csv_cols = [c for c in log_view.columns if c not in ("Stored File", "__orig_idx")]
            lc1.download_button(
                "⬇️ Download Upload Log (CSV)",
                data=log_view[csv_cols].to_csv(index=False).encode("utf-8"),
                file_name=f"Upload_Log_{'_'.join(matched_months).replace(chr(39), '')}.csv",
                mime="text/csv",
                use_container_width=True,
                key="dl_upload_log_csv",
            )
            with lc2:
                if not log_view.empty and st.button("📦 All Filtered Original Files (.zip)", use_container_width=True, key="btn_prep_orig_zip"):
                    zb, cnt, seen = io.BytesIO(), 0, set()
                    with st.spinner("Collecting original files from Cloud DB..."):
                        with zipfile.ZipFile(zb, "w", zipfile.ZIP_DEFLATED) as zf:
                            for _, r_lg in log_view.iterrows():
                                sk, ofn = str(r_lg.get("Stored File", "")).strip(), str(r_lg["File Name"])
                                if sk and sk not in ("nan", "None"):
                                    rb = cloud_db_fetch_raw_file(sk)
                                    if rb:
                                        an = ofn if ofn not in seen else sk
                                        seen.add(an)
                                        zf.writestr(an, rb)
                                        cnt += 1
                    if cnt:
                        st.session_state["orig_zip_bytes"] = zb.getvalue()
                        st.session_state["orig_zip_name"] = f"Original_Files_{'_'.join(matched_months).replace(chr(39), '')}.zip"
                        st.success(f"✅ {cnt} file(s) ready in ZIP!")
                    else:
                        st.warning("Re-upload files once to enable ZIP backup.")
                if "orig_zip_bytes" in st.session_state:
                    st.download_button(
                        f"⬇️ {st.session_state['orig_zip_name']}",
                        data=st.session_state["orig_zip_bytes"],
                        file_name=st.session_state["orig_zip_name"],
                        mime="application/zip",
                        type="primary",
                        use_container_width=True,
                        key="dl_orig_zip_btn",
                    )
            with lc3:
                if st.button(f"📦 Prepare Monthly Merged Excel ({m_tag})", type="primary", use_container_width=True, key="btn_gen_monthly_merge"):
                    with st.spinner(f"Building merged multi-sheet Excel for {m_tag}..."):
                        st.session_state["monthly_merge_bytes"] = build_monthly_merged_excel(
                            matched_months, df_io_master, df_stock_master, df_reval_master, df_wl_master, df_manual_master, df_upload_logs
                        )
                        st.session_state["monthly_merge_fname"] = f"Merged_Master_{m_fn}.xlsx"
                if "monthly_merge_bytes" in st.session_state:
                    st.download_button(
                        f"⬇️ Download {st.session_state['monthly_merge_fname']}",
                        data=st.session_state["monthly_merge_bytes"],
                        file_name=st.session_state["monthly_merge_fname"],
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="dl_monthly_merge_xlsx",
                    )
            if lc4.button("🧹 Clean Duplicates", use_container_width=True, key="btn_dedup_upload_log"):
                df_upload_logs = df_upload_logs.drop_duplicates(subset=["Month", "Category", "File Name"], keep="last").reset_index(drop=True)
                save_parquet(df_upload_logs, LOG_FILE)
                st.rerun()
            if lc5.button("🗑️ Clear Log", use_container_width=True, key="btn_clear_upload_log"):
                df_upload_logs = pd.DataFrame(columns=UPLOAD_LOG_COLS)
                save_parquet(df_upload_logs, LOG_FILE)
                st.rerun()

        if df_upload_logs.empty and (not df_io_master.empty or not df_stock_master.empty):
            m_tag, m_fn = ", ".join(matched_months), "_".join(matched_months).replace("'", "")
            mc1, mc2 = st.columns(2)
            if mc1.button(f"📦 Prepare Monthly Merged Excel ({m_tag})", type="primary", use_container_width=True, key="btn_gen_monthly_merge_empty"):
                with st.spinner(f"Building merged multi-sheet Excel for {m_tag}..."):
                    st.session_state["monthly_merge_bytes"] = build_monthly_merged_excel(
                        matched_months, df_io_master, df_stock_master, df_reval_master, df_wl_master, df_manual_master, df_upload_logs
                    )
                    st.session_state["monthly_merge_fname"] = f"Merged_Master_{m_fn}.xlsx"
            if "monthly_merge_bytes" in st.session_state:
                mc2.download_button(
                    f"⬇️ Download {st.session_state['monthly_merge_fname']}",
                    data=st.session_state["monthly_merge_bytes"],
                    file_name=st.session_state["monthly_merge_fname"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_monthly_merge_xlsx_empty",
                )

    # --------------------------------------------------------------------------
    # TAB 2: MANUAL EXPENSE & INTEREST ENTRY + MONTH-WISE SUMMARY
    # --------------------------------------------------------------------------
    elif active_main == MAIN_TABS[1]:
        if "man_save_msg" in st.session_state:
            st.success(st.session_state.pop("man_save_msg"))

        man_top1, man_top2, man_top3 = st.columns([2, 1.5, 1.5])
        with man_top1:
            def_idx = MONTHS_LIST.index(selected_month) if selected_month in MONTHS_LIST else 0
            man_entry_month = st.selectbox("Select Month for Entry / Edit", MONTHS_LIST, index=def_idx, key="manual_entry_month_sel")

        known_h = set(DEFAULT_HANDLERS) | ({h for h in df_io_master["Handler"].unique() if str(h).strip()} if not df_io_master.empty else set())
        handlers_sorted = [h for h in DEFAULT_HANDLERS if h in known_h] + [h for h in sorted(known_h) if h not in DEFAULT_HANDLERS]

        if not df_manual_master.empty:
            ex_m = df_manual_master[df_manual_master["Month"] == man_entry_month].copy()
            ex_m["Expense ($)"] = clean_numeric(ex_m["Expense ($)"])
            ex_m["Interest ($)"] = clean_numeric(ex_m["Interest ($)"])
        else:
            ex_m = pd.DataFrame(columns=["Month", "Handler", "Expense ($)", "Interest ($)"])

        edf = pd.DataFrame({"Handler": handlers_sorted}).merge(ex_m[["Handler", "Expense ($)", "Interest ($)"]], on="Handler", how="left").fillna(0.0)
        man_top2.metric(f"Saved Expense ({man_entry_month})", f"$ {edf['Expense ($)'].sum():,.2f}")
        man_top3.metric(f"Saved Interest ({man_entry_month})", f"$ {edf['Interest ($)'].sum():,.2f}")

        st.subheader(f"Manual Expense & Interest Entry — {man_entry_month}")
        edited = st.data_editor(
            edf, use_container_width=True, hide_index=True, disabled=["Handler"],
            key=f"manual_data_editor_{man_entry_month}",
            column_config={
                "Expense ($)": st.column_config.NumberColumn("Expense ($)", format="$%.2f", step=10.0),
                "Interest ($)": st.column_config.NumberColumn("Interest ($)", format="$%.2f", step=10.0),
            },
        )
        if st.button(f"💾 Save Expense & Interest ({man_entry_month})", type="primary", key="btn_save_manual"):
            edited["Month"] = man_entry_month
            df_manual_master = upsert_master(df_manual_master, edited[["Month", "Handler", "Expense ($)", "Interest ($)"]], ["Month", "Handler"], True)
            ok, msg = save_parquet(df_manual_master, MANUAL_FILE)
            if ok:
                st.session_state["man_save_msg"] = f"Saved Expense & Interest for {man_entry_month} ({msg})!"
                st.rerun()
            else:
                st.warning(f"Saved locally, but Cloud DB sync failed: {msg}")

        st.divider()
        st.subheader("📊 Month-wise Saved Expense & Interest Summary")
        if df_manual_master.empty:
            st.info("No Expense or Interest saved yet.")
        else:
            man_all = df_manual_master.copy()
            man_all["Expense ($)"] = clean_numeric(man_all["Expense ($)"])
            man_all["Interest ($)"] = clean_numeric(man_all["Interest ($)"])

            saved_m = [m for m in MONTHS_LIST if m in man_all["Month"].unique()] + [m for m in sorted(man_all["Month"].dropna().astype(str).unique()) if m not in MONTHS_LIST]
            sel_man_m = render_slicer("Month Filter (Controls Summary Below)", saved_m, "slicer_man_month", cols_per_row=4)
            man_filt = man_all[man_all["Month"].isin(sel_man_m)] if sel_man_m else man_all
            m_lbl_disp = ", ".join(sel_man_m) if sel_man_m else "All Months"

            def _man_grp(col_g, ord_g):
                g = man_filt.groupby(col_g, as_index=False).agg(**{"Expense ($)": ("Expense ($)", "sum"), "Interest ($)": ("Interest ($)", "sum")})
                g["__o"] = g[col_g].apply(lambda x: ord_g.index(x) if x in ord_g else 999)
                g = g.sort_values(["__o", col_g]).drop(columns="__o").reset_index(drop=True)
                return pd.concat([g, pd.DataFrame([{col_g: "Grand Total", "Expense ($)": g["Expense ($)"].sum(), "Interest ($)": g["Interest ($)"].sum()}])], ignore_index=True)

            mc_t1, mc_t2 = st.columns(2)
            mc_t1.markdown(render_styled_report_table(_man_grp("Month", MONTHS_LIST), f"Month-wise Expense & Interest ({m_lbl_disp})", {"Expense ($)": "cur", "Interest ($)": "cur"}), unsafe_allow_html=True)
            mc_t2.markdown(render_styled_report_table(_man_grp("Handler", DEFAULT_HANDLERS), f"Handler-wise Expense & Interest ({m_lbl_disp})", {"Expense ($)": "cur", "Interest ($)": "cur"}), unsafe_allow_html=True)
            st.download_button(
                "⬇️ Download Filtered Expense & Interest (CSV)",
                data=man_filt[["Month", "Handler", "Expense ($)", "Interest ($)"]].to_csv(index=False).encode("utf-8"),
                file_name=f"Expense_Interest_{m_lbl_disp.replace(chr(39), '').replace(', ', '_').replace(' ', '_')}.csv",
                mime="text/csv",
                key="dl_manual_exp_csv",
            )

    # --------------------------------------------------------------------------
    # TAB 3: MASTER DATA, AUDIT & SNAPSHOT BACKUP / RESTORE
    # --------------------------------------------------------------------------
    elif active_main == MAIN_TABS[2]:
        st.subheader("Master Inward & Outward Data Explorer")
        if df_io_master.empty:
            st.info("No data uploaded yet. Go to Upload tab or restore a .zip snapshot below.")
        else:
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Total Merged Rows", f"{len(df_io_master):,}")
            m2.metric("Total Carats", f"{df_io_master['Weight'].sum():,.2f}")
            m3.metric("Total Cost ($)", f"${df_io_master['Cost Amount $'].sum():,.2f}")
            m4.metric("Total Sale/Sold ($)", f"${df_io_master['Sale/Sold Amount $'].sum():,.2f}")

            mh = (df_io_master["Handler"].astype(str).str.strip() == "").sum()
            zr = (df_io_master["Rap $"] <= 0).sum()
            dp = df_io_master.duplicated(subset=["Month", "Status", "Stone ID"]).sum()
            if mh or zr or dp:
                st.warning(f"Data Audit Alerts — Missing Handler: {mh:,} | Zero Rap $: {zr:,} | Duplicate Stone IDs: {dp:,}")
            else:
                st.success("All Data Quality Checks Passed (Zero duplicates, zero missing handlers).")

            stbl = df_io_master.groupby(["Month", "Status", "Status Type"], as_index=False).agg(Pcs=("Pcs", "sum"), Weight=("Weight", "sum"), Cost_Amt=("Cost Amount $", "sum"), Sold_Amt=("Sale/Sold Amount $", "sum"))
            stbl["__mo"] = stbl["Month"].apply(lambda m: MONTHS_LIST.index(m) if m in MONTHS_LIST else 999)
            stbl["__so"] = stbl["Status"].apply(lambda s: STATUS_ORDER.index(s) if s in STATUS_ORDER else 999)
            stbl = stbl.sort_values(["__mo", "__so", "Status"]).drop(columns=["__mo", "__so"]).reset_index(drop=True)
            stbl_disp = pd.concat([stbl, pd.DataFrame([{"Month": "Grand Total", "Status": "", "Status Type": "", "Pcs": stbl["Pcs"].sum(), "Weight": stbl["Weight"].sum(), "Cost_Amt": stbl["Cost_Amt"].sum(), "Sold_Amt": stbl["Sold_Amt"].sum()}])], ignore_index=True)
            st.markdown(render_styled_report_table(stbl_disp, "Breakdown by Month & Status", {"Pcs": "int", "Weight": "wt", "Cost_Amt": "cur", "Sold_Amt": "cur"}), unsafe_allow_html=True)

            st.download_button(
                "⬇️ Download Merged Inward & Outward Master (CSV)",
                data=df_io_master.to_csv(index=False).encode("utf-8"),
                file_name=f"Master_Inward_Outward_{selected_month.replace(chr(39), '')}.csv",
                mime="text/csv",
                key="dl_master_csv",
            )

        st.divider()
        st.subheader("💾 Merged Data Snapshot Backup & Restore")
        st.caption("Download a local .zip backup of all merged .parquet files anytime, or upload a .zip snapshot to restore & sync to Cloud DB.")
        with st.container(key="compact-row-snap"):
            st.download_button(
                "📦 Download All Merged Data Snapshot (.zip)",
                data=build_parquet_snapshot_zip(),
                file_name=f"Merged_Data_Snapshot_{selected_month.replace(chr(39), '')}.zip",
                mime="application/zip",
                type="primary",
                key="dl_parquet_snapshot_zip",
            )
            snap_up = st.file_uploader("♻️ Restore Merged Data Snapshot (.zip)", type=["zip"], key="up_parquet_snapshot_zip")
        if snap_up is not None and st.session_state.get("last_restored_snap") != f"{snap_up.name}:{snap_up.size}":
            with st.spinner("Restoring snapshot & syncing to Cloud DB..."):
                rf = restore_parquet_snapshot_zip(snap_up.getvalue())
            st.session_state["last_restored_snap"] = f"{snap_up.name}:{snap_up.size}"
            if rf:
                st.success(f"✅ Restored & synced: {', '.join(rf)}")
                st.rerun()
            else:
                st.warning("No .parquet files found inside the uploaded .zip.")

    # --------------------------------------------------------------------------
    # TAB 4: REPORTS & PIVOT EXPORT (LEDGER + ALL 6 REPORT SUB-TABS)
    # --------------------------------------------------------------------------
    elif active_main == MAIN_TABS[3]:
        pres_h = [h for h in df_io_master["Handler"].unique() if str(h).strip()] if (not df_io_master.empty and "Handler" in df_io_master.columns) else []
        ordered_h = [h for h in DEFAULT_HANDLERS if h in pres_h] + [h for h in sorted(pres_h) if h not in DEFAULT_HANDLERS]
        has_io = not df_io_master.empty
        ordered_months = get_active_ordered_months(df_io_master, df_reval_master, df_wl_master, df_manual_master) if has_io else []
        first_m = ordered_months[0] if ordered_months else selected_month
        latest_m = ordered_months[-1] if ordered_months else selected_month

        # SUB-TAB 0: LEDGER
        if active_sub == REPORT_SUB_TABS[0]:
            if not has_io:
                st.info("Upload monthly files in Tab 1 to generate the Ledger automatically.")
            else:
                per_month_dfs, df_all_h, df_all_m = build_all_months_ledgers(
                    df_io_master, df_reval_master, df_wl_master, df_manual_master, ordered_h, ordered_months, df_stock=df_stock_master
                )
                for idx, m in enumerate(ordered_months):
                    st.markdown(render_excel_ledger_html(per_month_dfs[m], m, banner_text=f"Ledger Updated till {latest_m}" if idx == 0 else None), unsafe_allow_html=True)
                if len(ordered_months) > 1:
                    st.markdown(render_excel_ledger_html(df_all_h, "All Handlers"), unsafe_allow_html=True)
                    st.markdown(render_excel_ledger_html(df_all_m, "All Months"), unsafe_allow_html=True)
                st.download_button(
                    f"⬇️ Download Complete Multi-Month Ledger ({', '.join(ordered_months)}).xlsx (Live Formulas)",
                    data=generate_multi_month_ledger_excel(ordered_months, per_month_dfs, ordered_h),
                    file_name=f"Ledger_Updated_till_{latest_m.replace(chr(39), '')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    key="dl_ledger_xlsx",
                )

        # SUB-TAB 1: GOODS IN-OUT SUMMARY
        elif active_sub == REPORT_SUB_TABS[1]:
            if not has_io:
                st.info("Upload monthly data in Tab 1 to view Goods In-Out Summary.")
            else:
                days_el = _calc_sales_days(df_io_master)
                dl_ph = st.empty()
                shapes_p = [s for s in SHAPE_ORDER if s in df_io_master["Shape"].unique()] + [s for s in sorted(df_io_master["Shape"].unique()) if s not in SHAPE_ORDER and str(s).strip()]
                sizes_p = [s for s in SIZE_ORDER_GIO if s in df_io_master["Size"].unique()]
                colors_p = [c for c in COLOR_ORDER if c in df_io_master["Color"].unique()] + [c for c in sorted(df_io_master["Color"].unique()) if c not in COLOR_ORDER and str(c).strip()]
                clar_p = [c for c in CLARITY_ORDER if c in df_io_master["Clarity"].unique()]
                cuts_p = [c for c in CUT_GROUP_ORDER if c in df_io_master["Cut Group"].unique()]
                fluos_p = [f for f in FLUO_ORDER if f in df_io_master["Fluo"].unique()]

                secs = [
                    ("Month", "Month", ordered_months, True, f"Goods In-Out Summary — Updated till {latest_m} (Days: {days_el})"),
                    ("Handler", "Handler", ordered_h, True, None),
                    ("Shape", "Shape", shapes_p, False, None),
                    ("Size", "Size", sizes_p, False, None),
                    ("Color", "Color", colors_p, False, None),
                    ("Clarity", "Clarity", clar_p, False, None),
                    ("Cut Group", "Cut Group", cuts_p, False, None),
                    ("Fluorescence", "Fluo", fluos_p, False, None),
                ]
                built_secs = []
                for title_s, dim_s, ord_s, inc_e, ban_s in secs:
                    df_s = build_gio_section(df_io_master, df_stock_master, df_reval_master, df_manual_master, dim_s, ord_s, first_m, days_el, include_expense=inc_e)
                    built_secs.append((title_s, df_s, inc_e, dim_s == "Month"))
                    st.markdown(render_gio_html(df_s, title_s, include_expense=inc_e, banner_text=ban_s), unsafe_allow_html=True)

                st.markdown("#### 🎛️ Handler × Month × Weight Slicers (Controls Size Breakdown Below)")
                sc1, sc2 = st.columns([3, 2])
                with sc1:
                    sel_gh = render_slicer("Handler", ordered_h, "slicer_gio_handler", cols_per_row=4)
                with sc2:
                    sel_gm = render_slicer("Month", ordered_months, "slicer_gio_month", cols_per_row=3)
                    sel_g_min, sel_g_max = render_weight_range_filter("gio_wt", "Weight Range (Cts)")

                hl = ", ".join(sel_gh) if sel_gh else "All Handlers"
                ml = ", ".join(sel_gm) if sel_gm else "All Months"
                wl_lbl = format_weight_range_label(sel_g_min, sel_g_max)
                wt_suf = f" | {wl_lbl}" if wl_lbl else ""

                gio_hs = build_gio_section(
                    df_io_master, df_stock_master, df_reval_master, df_manual_master,
                    "Size", sizes_p, first_m, days_el,
                    filter_handler=sel_gh, filter_month=sel_gm, hide_empty=True,
                    min_weight=sel_g_min, max_weight=sel_g_max,
                )
                if gio_hs.empty:
                    st.info(f"No data available for {hl} in {ml}{wt_suf}.")
                else:
                    st.markdown(render_gio_html(gio_hs, f"Size — {hl} ({ml}{wt_suf})"), unsafe_allow_html=True)

                built_secs.append((f"Size ({hl} | {ml}{wt_suf})", gio_hs, False, False))
                dl_ph.download_button(
                    "⬇️ Download Full Goods In-Out Summary (All 9 Tables — Live Formulas).xlsx",
                    data=generate_gio_excel_bytes(built_secs, days_el, latest_m),
                    file_name=f"Goods_In_Out_Summary_{latest_m.replace(chr(39), '')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    key="dl_gio_all_9_xlsx",
                )

        # SUB-TAB 2: STOCK SUMMARY
        elif active_sub == REPORT_SUB_TABS[2]:
            if df_stock_master.empty:
                st.info("Upload Current / Closing Stock in Tab 1 (Box #2) to view Stock Summary.")
            else:
                stk_df = df_stock_master.copy()
                stk_h = [h for h in DEFAULT_HANDLERS if h in stk_df["Handler"].unique()] + [h for h in sorted(stk_df["Handler"].unique()) if h not in DEFAULT_HANDLERS and str(h).strip()]
                stk_s1, stk_s2 = st.columns([3, 2])
                with stk_s1:
                    sel_sh = render_slicer("Handler Slicer (Controls All 11 Stock Summary Tables)", stk_h, "slicer_stk_handler", cols_per_row=4)
                with stk_s2:
                    sel_s_min, sel_s_max = render_weight_range_filter("stk_wt", "Weight Range (Cts)")

                if sel_sh:
                    stk_df = stk_df[stk_df["Handler"].isin(sel_sh)]
                stk_df = apply_weight_range(stk_df, "Weight", sel_s_min, sel_s_max)

                if stk_df.empty:
                    st.info("No Stock records match the selected Handler / Weight filters.")
                else:
                    p_defs = [
                        ("1. Stock Status wise Summary", "Stock Status", None),
                        ("2. Size Group wise Summary", "Size Group", SIZE_LABELS),
                        ("3. Color wise Summary", "Color", COLOR_ORDER),
                        ("4. Clarity wise Summary", "Clarity", CLARITY_ORDER),
                        ("5. Cut Group wise Summary", "Cut Group", CUT_GROUP_ORDER),
                        ("6. Fluorescence wise Summary", "Fluo", FLUO_ORDER),
                        ("7. Age Group wise Summary", "Age Group", AGE_LABELS),
                        ("8. Table Black wise Summary", "Table Black", None),
                        ("9. Side Black wise Summary", "Side Black", None),
                        ("10. Tinge Status wise Summary", "Tinge Status", None),
                        ("11. Milky wise Summary", "Milky", None),
                    ]
                    stk_tbls = {t: build_stock_pivot_df(stk_df, c, o) for t, c, o in p_defs}
                    st.download_button(
                        "⬇️ Download Stock Summary (All 11 Tables — Live Formulas).xlsx",
                        data=generate_stock_summary_excel(stk_tbls, f"Stock Summary — {selected_month}"),
                        file_name=f"Stock_Summary_{selected_month.replace(chr(39), '')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        key="dl_stk_11_xlsx",
                    )
                    stk_fmt = {"Stones": "int", "Weight": "wt", "$/Cts": "cur", "Amount $": "cur"}
                    for t, td in stk_tbls.items():
                        if not td.empty:
                            st.markdown(render_styled_report_table(td, t, stk_fmt), unsafe_allow_html=True)

        # SUB-TAB 3: REVALUATION BREAKUP
        elif active_sub == REPORT_SUB_TABS[3]:
            if df_reval_master.empty:
                st.info("Upload Stock Revaluation in Tab 1 (Box #8) to view Revaluation Breakup.")
            else:
                rev_df = df_reval_master.copy()
                rs1, rs2 = st.columns([3, 2])
                with rs1:
                    rev_h = [h for h in DEFAULT_HANDLERS if h in rev_df["Handler"].unique()] + [h for h in sorted(rev_df["Handler"].unique()) if h not in DEFAULT_HANDLERS and str(h).strip()]
                    sel_rh = render_slicer("Handler Slicer", rev_h, "slicer_rev_handler", cols_per_row=4)
                with rs2:
                    rev_m = [m for m in MONTHS_LIST if m in rev_df["Month"].unique()] if "Month" in rev_df.columns else []
                    sel_rm = render_slicer("Month Slicer", rev_m, "slicer_rev_month", cols_per_row=3) if rev_m else []

                rs3, rs4 = st.columns([3, 2])
                with rs3:
                    shp_col = "Shape" if "Shape" in rev_df.columns else ("Shape Group" if "Shape Group" in rev_df.columns else None)
                    if shp_col:
                        rev_df[shp_col] = rev_df[shp_col].fillna("").astype(str).str.strip()
                        rev_s = [s for s in SHAPE_ORDER if s in rev_df[shp_col].unique()] + [s for s in sorted(rev_df[shp_col].unique()) if s not in SHAPE_ORDER and str(s).strip()]
                        sel_rs = render_slicer("Shape Slicer", rev_s, "slicer_rev_shape", cols_per_row=5)
                    else:
                        sel_rs = []
                with rs4:
                    sel_r_min, sel_r_max = render_weight_range_filter("rev_wt", "Weight Range (Cts)")

                if sel_rh:
                    rev_df = rev_df[rev_df["Handler"].isin(sel_rh)]
                if sel_rm and "Month" in rev_df.columns:
                    rev_df = rev_df[rev_df["Month"].isin(sel_rm)]
                if sel_rs and shp_col:
                    rev_df = rev_df[rev_df[shp_col].isin(sel_rs)]
                rev_wt_c = "Dia. Cts" if "Dia. Cts" in rev_df.columns else ("Weight" if "Weight" in rev_df.columns else None)
                if rev_wt_c:
                    rev_df = apply_weight_range(rev_df, rev_wt_c, sel_r_min, sel_r_max)

                if rev_df.empty:
                    st.info("No Revaluation records match the selected filters.")
                else:
                    cc = "Colour" if "Colour" in rev_df.columns else ("Color" if "Color" in rev_df.columns else None)
                    if cc and "Clarity" in rev_df.columns and "PL Amount$" in rev_df.columns:
                        rev_df["PL Amount$"] = clean_numeric(rev_df["PL Amount$"])
                        mat = rev_df.pivot_table(index=cc, columns="Clarity", values="PL Amount$", aggfunc="sum", fill_value=0.0)
                        mat = mat.reindex(
                            index=[c for c in COLOR_ORDER if c in mat.index] + [c for c in mat.index if c not in COLOR_ORDER],
                            columns=[c for c in CLARITY_ORDER if c in mat.columns] + [c for c in mat.columns if c not in CLARITY_ORDER],
                            fill_value=0.0,
                        )
                        mat["Grand Total"] = mat.sum(axis=1)
                        mat.loc["Grand Total"] = mat.sum(axis=0)
                        md = mat.reset_index().rename(columns={cc: "Colour"})
                        st.download_button(
                            "⬇️ Download Revaluation Breakup (Colour × Clarity — Live Formulas).xlsx",
                            data=generate_matrix_excel(md, "Revaluation Breakup", f"Stock Revaluation Breakup — {selected_month}"),
                            file_name=f"Revaluation_Breakup_{selected_month.replace(chr(39), '')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary",
                            key="dl_rev_mat_xlsx",
                        )
                        nc_m = [c for c in md.columns if c != "Colour"]
                        st.markdown(render_styled_report_table(md, f"Stock Revaluation Analysis — Colour × Clarity ({selected_month})", {c: "cur" for c in nc_m}, set(nc_m), highlight_total_col=True), unsafe_allow_html=True)
                    else:
                        st.dataframe(rev_df.head(100), use_container_width=True, hide_index=True)

        # SUB-TAB 4: SOLD
        elif active_sub == REPORT_SUB_TABS[4]:
            if not has_io:
                st.info("Upload Sales Invoice data in Tab 1 to view Sold Analysis.")
            else:
                sdf = df_io_master[df_io_master["Status"] == "Sales Invoice"].copy()
                if sdf.empty:
                    st.info("No Sales Invoice rows found yet.")
                else:
                    sdf["Rap Total"] = clean_numeric(sdf["Rap Total"]) if "Rap Total" in sdf.columns else np.round(clean_numeric(sdf["Weight"]) * clean_numeric(sdf["Rap $"]), 2)
                    st.markdown("#### 🔍 Search Result wise Monthly Sold Goods")
                    sr1, sr2, sr3 = st.columns([2, 1.4, 2])
                    with sr1:
                        sr_sh = render_slicer("Shape", [s for s in SHAPE_ORDER if s in sdf["Shape"].unique()], "sr_shape", cols_per_row=4)
                    with sr2:
                        sr_min_w, sr_max_w = render_weight_range_filter("sr_wt", "Weight Range (Cts)")
                    with sr3:
                        sr_cl = render_slicer("Color", [c for c in COLOR_ORDER if c in sdf["Color"].unique()], "sr_color", cols_per_row=5)
                    sr4, sr5, sr6 = st.columns(3)
                    with sr4:
                        sr_cr = render_slicer("Clarity", [c for c in CLARITY_ORDER if c in sdf["Clarity"].unique()], "sr_clarity", cols_per_row=4)
                    with sr5:
                        sr_ct = render_slicer("Cut Group (RBC only)", [c for c in CUT_GROUP_ORDER if c in sdf["Cut Group"].unique()], "sr_cut", cols_per_row=3)
                    with sr6:
                        sr_fl = render_slicer("Fluo", [f for f in FLUO_ORDER if f in sdf["Fluo"].unique()], "sr_fluo", cols_per_row=3)

                    q = apply_weight_range(sdf, "Weight", sr_min_w, sr_max_w)
                    if sr_sh:
                        q = q[q["Shape"].isin(sr_sh)]
                    if sr_cl:
                        q = q[q["Color"].isin(sr_cl)]
                    if sr_cr:
                        q = q[q["Clarity"].isin(sr_cr)]
                    if sr_fl:
                        q = q[q["Fluo"].isin(sr_fl)]
                    if sr_ct and (not sr_sh or "RBC" in sr_sh):
                        q = q[q["Cut Group"].isin(sr_ct)]

                    def _sr_col(sub):
                        p, c, a, rt = float(sub["Pcs"].sum()), float(sub["Weight"].sum()), float(sub["Sale/Sold Amount $"].sum()), float(sub["Rap Total"].sum())
                        return [f"{p:,.0f}", f"{c:,.2f}", f"$ {a / c:,.2f}" if c > 0 else "", f"$ {a:,.2f}", f"{((a / rt) * 100.0 - 100.0):,.2f}%" if rt > 0 else ""]

                    sr_rows = {
                        "Metric": ["PCS", "CTS", "Avg. Price $/Cts", "AMOUNT $", "Avg. Sold Disc. %"],
                        **{m: _sr_col(q[q["Month"] == m]) for m in ordered_months},
                        "Grand Total": _sr_col(q[q["Month"].isin(ordered_months)]),
                    }
                    st.markdown(render_styled_report_table(pd.DataFrame(sr_rows), "Search Result wise Monthly Sold Goods", highlight_total_col=True), unsafe_allow_html=True)

                    monthly_rates = []
                    for m in ordered_months:
                        qm = q[q["Month"] == m]
                        c_m = float(qm["Weight"].sum())
                        if c_m > 0:
                            monthly_rates.append((m, float(qm["Sale/Sold Amount $"].sum()) / c_m))
                    if monthly_rates:
                        hi_m, hi_v = max(monthly_rates, key=lambda x: x[1])
                        lo_m, lo_v = min(monthly_rates, key=lambda x: x[1])
                        k1, k2 = st.columns(2)
                        k1.metric("🟢 Highest Price $/Cts", f"$ {hi_v:,.2f} ({hi_m})")
                        k2.metric("🔴 Lowest Price $/Cts", f"$ {lo_v:,.2f} ({lo_m})")

                    st.divider()
                    sh1, sh2 = st.columns([3, 2])
                    with sh1:
                        sel_soh = render_slicer("Handler Slicer (Controls All Sold Breakdown Tables Below)", [h for h in DEFAULT_HANDLERS if h in sdf["Handler"].unique()], "slicer_sold_handler", cols_per_row=4)
                    with sh2:
                        sel_so_min, sel_so_max = render_weight_range_filter("sold_brk_wt", "Weight Range (Cts)")

                    sf = sdf[sdf["Handler"].isin(sel_soh)] if sel_soh else sdf
                    sf = apply_weight_range(sf, "Weight", sel_so_min, sel_so_max)
                    if sf.empty:
                        st.info("No Sold records match the selected Handler / Weight filters.")
                    else:
                        brk_specs = [
                            ("1. Monthly Selling Summary", "Month", MONTHS_LIST, "Avg. Sold Disc. %", "Avg. Price $/Cts", "Cost to Sold Amt. $ Diff."),
                            ("2. Shape wise Sold", "Shape", SHAPE_ORDER, "Avg. Sold Disc. %", "Avg. Price $/Cts", "Cost to Sale Diff %"),
                            ("3. Size wise Sold", "Size", SIZE_ORDER_GIO, "Avg. Sold Disc. %", "Avg. Price $/Cts", "Cost to Sale Diff %"),
                            ("4. Color wise Sold", "Color", COLOR_ORDER, "Avg. Sold Disc. %", "Avg. Price $/Cts", "Cost to Sale Diff %"),
                            ("5. Clarity wise Sold", "Clarity", CLARITY_ORDER, "Avg. Sold Disc. %", "Avg. Price $/Cts", "Cost to Sale Diff %"),
                        ]
                        for t_lbl, c_grp, ord_l, d_c, r_c, df_c in brk_specs:
                            df_st = build_sold_breakdown_df(sf, c_grp, ord_l, d_c, r_c, df_c)
                            fmt_m = {"Pcs": "int", "Weight": "wt", "Avg. Size": "wt", d_c: "pct", r_c: "cur", "Sold Amount $": "cur", "Cost Amount $": "cur", df_c: "pct"}
                            st.markdown(render_styled_report_table(df_st, t_lbl, fmt_m, {d_c, df_c}), unsafe_allow_html=True)

        # SUB-TAB 5: TOTAL STOCK & REVALUATION
        elif active_sub == REPORT_SUB_TABS[5]:
            if not has_io:
                st.info("Upload monthly data in Tab 1 to view Total Stock & Revaluation P/L.")
            else:
                out_a = df_io_master[df_io_master["Status Type"] == "Outward"]
                rev_m = df_reval_master.groupby("Handler")["PL Amount$"].apply(lambda s: clean_numeric(s).sum()).to_dict() if (not df_reval_master.empty and "PL Amount$" in df_reval_master.columns) else {}
                exp_t = float(clean_numeric(df_manual_master["Expense ($)"]).sum()) if (not df_manual_master.empty and "Expense ($)" in df_manual_master.columns) else 0.0
                pl_rows = []
                for h in ordered_h:
                    oh = out_a[out_a["Handler"] == h]
                    pcs, wt, cost, sold, srev = float(oh["Pcs"].sum()), float(oh["Weight"].sum()), float(oh["Cost Amount $"].sum()), float(oh["Sale/Sold Amount $"].sum()), float(rev_m.get(h, 0.0))
                    if pcs > 0 or abs(srev) > 0:
                        pl = sold - cost
                        plc = pl + srev
                        pl_rows.append({
                            "Handler": h, "Pcs": pcs, "Weight": wt, "Cost Amount $": cost, "Sold Amount $": sold,
                            "P/L Amount": pl, "P/L %": (pl / cost * 100.0) if cost else 0.0,
                            "Stock Revaluation $(+/-)": srev, "Profit Margin Impact %": (srev / sold * 100.0) if sold else 0.0,
                            "P/L Comp With S.REV $": plc, "Per(%)": (plc / sold * 100.0) if sold else 0.0,
                        })
                df_pl = pd.DataFrame(pl_rows)
                if df_pl.empty:
                    st.info("No Outward / Revaluation entries found yet.")
                else:
                    gc, gs, gr = df_pl["Cost Amount $"].sum(), df_pl["Sold Amount $"].sum(), df_pl["Stock Revaluation $(+/-)"].sum()
                    gp, gcomp = gs - gc, (gs - gc) + gr
                    df_pl = pd.concat([df_pl, pd.DataFrame([{
                        "Handler": "Grand Total", "Pcs": df_pl["Pcs"].sum(), "Weight": df_pl["Weight"].sum(),
                        "Cost Amount $": gc, "Sold Amount $": gs, "P/L Amount": gp,
                        "P/L %": (gp / gc * 100.0) if gc else 0.0,
                        "Stock Revaluation $(+/-)": gr, "Profit Margin Impact %": (gr / gs * 100.0) if gs else 0.0,
                        "P/L Comp With S.REV $": gcomp, "Per(%)": (gcomp / gs * 100.0) if gs else 0.0,
                    }])], ignore_index=True)
                    pl_fmt = {"Pcs": "int", "Weight": "wt", "Cost Amount $": "cur", "Sold Amount $": "cur", "P/L Amount": "cur", "P/L %": "pct", "Stock Revaluation $(+/-)": "cur", "Profit Margin Impact %": "pct", "P/L Comp With S.REV $": "cur", "Per(%)": "pct"}
                    pl_signed = {"P/L Amount", "P/L %", "Stock Revaluation $(+/-)", "Profit Margin Impact %", "P/L Comp With S.REV $", "Per(%)"}
                    st.markdown(render_styled_report_table(df_pl, f"LAXMI DIAMOND PVT. LTD. — Total Stock & Revaluation P/L (Updated till {latest_m})", pl_fmt, pl_signed), unsafe_allow_html=True)
                    k1, k2, k3 = st.columns(3)
                    k1.metric("P/L Comp With S.REV $", f"$ {gcomp:,.2f}")
                    k2.metric("Total Expenses", f"$ {exp_t:,.2f}")
                    k3.metric("Net Profit / Loss Amount", f"$ {gcomp - exp_t:,.2f}")
                    st.download_button(
                        "⬇️ Download TOTAL STOCK.REVALUATION (.xlsx with Live Formulas)",
                        data=generate_total_rev_pl_excel(df_pl, exp_t, f"Updated till {latest_m}"),
                        file_name=f"Total_Stock_Revaluation_{latest_m.replace(chr(39), '')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        key="dl_tot_rev_pl_xlsx",
                    )

        # SUB-TAB 6: FULL PIVOT WORKBOOK (.XLSX)
        elif active_sub == REPORT_SUB_TABS[6]:
            st.caption("Injects exact 37-col Stock, 23-col Movement, 26-col Revaluation & 25-col Weight Loss into Master Template, auto-fixes Sold Fancy-shape formulas, and sets Refresh-On-Load for all 18 Pivots & 3 Slicers.")
            if active_tpl:
                st.success(
                    f"✅ **Template Ready:** `{active_tpl}` ({file_mb(active_tpl)})\n\n"
                    f"✅ **App Merged Data Auto-Fetched:** `{len(df_io_master):,}` Inward/Outward | `{len(df_stock_master):,}` Current Stock | `{len(df_reval_master):,}` Revaluation | `{len(df_wl_master):,}` Weight Loss"
                )
                if st.button("⚡ Generate Full Pivot Workbook (.xlsx)", type="primary", key="btn_gen_pivot_wb"):
                    if df_io_master.empty and df_stock_master.empty:
                        st.warning("Please upload and merge data in Tab 1 first.")
                    else:
                        with st.spinner("Fast vectorized injection into Master Pivot Template..."):
                            try:
                                st.session_state["pivot_workbook_bytes"] = inject_into_master_template(active_tpl, df_io_master, df_stock_master, df_reval_master, df_wl_master)
                                st.success("✅ Done! Click Download below and press Ctrl+Alt+F5 in Excel to refresh all 18 Pivots & 3 Slicers.")
                            except Exception as e:
                                st.error(f"Export error: {e}")
                if "pivot_workbook_bytes" in st.session_state:
                    st.download_button(
                        f"⬇️ Download Full Pivot Workbook — Surat Handlers ({selected_month}).xlsx",
                        data=st.session_state["pivot_workbook_bytes"],
                        file_name=f"Surat_Handlers_Pivot_Analysis_{selected_month.replace(chr(39), '')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        key="dl_pivot_workbook",
                    )
            else:
                st.warning("Master Template not found yet. Upload your `.xlsx` file ONCE below — it will auto-sync to your Permanent Cloud DB!")

            with st.expander("🔄 Upload / Replace Master Pivot Template (.xlsx)", expanded=(active_tpl is None)):
                tpl_up = st.file_uploader("Upload Master Excel Template (.xlsx only)", type=["xlsx"], key="tpl_uploader")
                if tpl_up is not None and st.session_state.get("last_saved_tpl_sig") != f"{tpl_up.name}:{tpl_up.size}":
                    with st.spinner("Saving Master Template & syncing to Permanent Cloud DB..."):
                        with open(TEMPLATE_FILE, "wb") as fp:
                            fp.write(tpl_up.getvalue())
                        st.session_state["last_saved_tpl_sig"] = f"{tpl_up.name}:{tpl_up.size}"
                        _fetch_remote_template_once.clear()
                        ok, msg = cloud_db_push_file(TEMPLATE_FILE) if (_CLOUD_TOKEN and _CLOUD_REPO) else (True, "")
                        if ok:
                            st.success(f"✅ Master Template saved ({file_mb(TEMPLATE_FILE)})" + (" & synced to Cloud DB!" if _CLOUD_TOKEN else "!"))
                        else:
                            st.warning(f"Saved locally ({file_mb(TEMPLATE_FILE)}), Cloud DB sync note: {msg}")
                    st.rerun()
# ==================== END OF PART 2 ====================
