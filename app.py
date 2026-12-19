import os
import io
import re
import glob
import json
import hmac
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

_PAGE_ICON_URI = "data:image/svg+xml;base64," + base64.b64encode(
    APP_LOGO_SVG.encode("utf-8")
).decode("ascii")

st.set_page_config(
    page_title="Diamond Handlers Analytics",
    page_icon=_PAGE_ICON_URI,
    layout="wide",
    initial_sidebar_state="expanded",
)

# ==============================================================================
# UNIFIED DARK THEME, CENTURY GOTHIC FONT & NATIVE FREEZE PANES CSS
# ==============================================================================
st.markdown(
    """<style>
    @import url('https://fonts.googleapis.com/css2?family=Questrial&display=swap');

    /* Global Century Gothic Font Across Entire App (Icons Safe) */
    :root, html, body, .stApp,
    div[data-testid="stAppViewContainer"], div[data-testid="stSidebar"],
    div[data-testid="stHeader"], div[data-testid="stMarkdownContainer"],
    div[data-testid="stMetricLabel"], div[data-testid="stMetricValue"],
    div[data-testid="stMetricDelta"], div[data-testid="stCaptionContainer"],
    div[data-testid="stAlert"], div[data-testid="stFileUploader"],
    div[data-testid="stExpander"], div[data-testid="stToast"],
    .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6,
    .stApp p, .stApp label, .stApp button, .stApp input, .stApp textarea,
    .stApp select, .stApp th, .stApp td, .stApp li,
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

    header[data-testid="stHeader"] {
        height: 2.9rem !important;
        background: transparent !important;
    }
    .block-container, div[data-testid="stMainBlockContainer"] {
        padding: 3.6rem 1.5rem 0 1.5rem !important;
        max-width: 100% !important;
        width: 100% !important;
        box-sizing: border-box !important;
    }
    section[data-testid="stMain"] { overflow-y: hidden !important; }
    div[data-testid="stMetricValue"] { font-size: 1.4rem; }

    /* Brand Header Bar (Main Page Top — Frozen Above Tabs) */
    .app-brand-bar {
        position: relative;
        display: flex;
        align-items: center;
        justify-content: center;
        width: 100%;
        box-sizing: border-box;
        padding: 10px 18px;
        margin-bottom: 8px;
        background: linear-gradient(135deg, #111827 0%, #17253b 50%, #0f172a 100%);
        border: 1px solid rgba(56, 189, 248, 0.32);
        border-radius: 12px;
        box-shadow: 0 4px 16px rgba(0, 0, 0, 0.42), inset 0 1px 0 rgba(255, 255, 255, 0.07);
    }
    .app-brand-left { display: flex; align-items: center; gap: 13px; }
    .app-brand-logo svg {
        width: 40px;
        height: 40px;
        display: block;
        filter: drop-shadow(0 2px 8px rgba(56, 189, 248, 0.35));
    }
    .app-brand-title {
        font-size: 1.44rem;
        font-weight: 800;
        color: #f0f6fc;
        letter-spacing: 0.5px;
        line-height: 1.15;
        margin: 0;
        text-shadow: 0 1px 6px rgba(56, 189, 248, 0.18);
    }
    .app-brand-sub {
        font-size: 0.76rem;
        color: #94a3b8;
        letter-spacing: 0.9px;
        text-transform: uppercase;
        margin-top: 2px;
        font-weight: 600;
    }
    .app-brand-pill {
        position: absolute;
        right: 16px;
        background: rgba(15, 23, 42, 0.78);
        border: 1px solid rgba(56, 189, 248, 0.35);
        color: #bae6fd;
        font-size: 0.78rem;
        font-weight: 600;
        padding: 5px 13px;
        border-radius: 20px;
        letter-spacing: 0.35px;
    }

    /* Frozen Top Navigation Bars (Matching Header Navy-Cyan Glass Effect) */
    div.st-key-nav-main-bar, div.st-key-nav-sub-bar {
        width: 100% !important;
        max-width: 100% !important;
        border-bottom: 1px solid #30363d;
        padding-bottom: 6px;
        margin-bottom: 4px;
    }
    div.st-key-nav-main-bar button, div.st-key-nav-sub-bar button {
        border: 1px solid transparent !important;
        border-radius: 8px !important;
        background: transparent !important;
        min-height: 36px !important;
        padding: 5px 8px !important;
        font-size: 12.5px !important;
        font-weight: 600 !important;
        color: #94a3b8 !important;
        border-bottom: 2px solid transparent !important;
        transition: all 0.18s ease;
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
        color: #f0f6fc !important;
        font-weight: 700 !important;
        background: linear-gradient(135deg, #111827 0%, #17253b 50%, #0f172a 100%) !important;
        border: 1px solid rgba(56, 189, 248, 0.42) !important;
        border-bottom: 2px solid #38bdf8 !important;
        box-shadow: 0 3px 12px rgba(0, 0, 0, 0.42),
                    0 0 10px rgba(56, 189, 248, 0.14),
                    inset 0 1px 0 rgba(255, 255, 255, 0.08) !important;
        text-shadow: 0 1px 6px rgba(56, 189, 248, 0.25);
    }

    /* Native Freeze Panes + Uniform 100% Table Width */
    div[class*="st-key-scroll-body-main-"] {
        width: 100% !important;
        max-width: 100% !important;
        box-sizing: border-box !important;
        height: calc(100vh - 195px) !important;
        max-height: calc(100vh - 195px) !important;
        min-height: 300px !important;
        overflow-y: auto !important;
        overflow-x: hidden !important;
        padding: 8px 4px 56px 0 !important;
        scrollbar-gutter: stable;
    }
    div[class*="st-key-scroll-body-reports-"] {
        width: 100% !important;
        max-width: 100% !important;
        box-sizing: border-box !important;
        height: calc(100vh - 242px) !important;
        max-height: calc(100vh - 242px) !important;
        min-height: 300px !important;
        overflow-y: auto !important;
        overflow-x: hidden !important;
        padding: 8px 4px 64px 0 !important;
        scrollbar-gutter: stable;
    }
    div[class*="st-key-scroll-body-"] > * { flex-shrink: 0 !important; }
    div[class*="st-key-scroll-body-"] div[data-testid="stVerticalBlockBorderWrapper"],
    div[class*="st-key-scroll-body-"] div[data-testid="stVerticalBlockBorderWrapper"] > div,
    div[class*="st-key-scroll-body-"] div[data-testid="stVerticalBlock"],
    div[class*="st-key-scroll-body-"] div[data-testid="stHorizontalBlock"],
    div[class*="st-key-scroll-body-"] div[data-testid="stElementContainer"]:has(div[data-testid="stMarkdown"]),
    div[class*="st-key-scroll-body-"] div[data-testid="stElementContainer"]:has(div[data-testid="stDataFrame"]),
    div[class*="st-key-scroll-body-"] div[data-testid="stElementContainer"]:has(div[data-testid="stDataEditor"]),
    div[class*="st-key-scroll-body-"] div[data-testid="stElementContainer"]:has(div[data-testid="stAlert"]),
    div[class*="st-key-scroll-body-"] div[data-testid="stElementContainer"]:has(div[data-testid="stExpander"]),
    div[class*="st-key-scroll-body-"] div[data-testid="stMarkdown"],
    div[class*="st-key-scroll-body-"] div[data-testid="stMarkdownContainer"] {
        width: 100% !important;
        max-width: 100% !important;
        min-width: 0 !important;
        box-sizing: border-box !important;
    }

    /* Compact Content-Fitted Action Rows, Buttons & Uploaders */
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"]:has(> div[data-testid="stButton"]),
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"]:has(> div[data-testid="stDownloadButton"]) {
        width: fit-content !important;
        max-width: 100% !important;
    }
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"] div[data-testid="stButton"] button,
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"] div[data-testid="stDownloadButton"] button,
    div[class*="st-key-compact-row-"] div[data-testid="stButton"] button,
    div[class*="st-key-compact-row-"] div[data-testid="stDownloadButton"] button {
        width: auto !important;
        padding: 0.42rem 1.25rem !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
    }
    div[class*="st-key-compact-row-"] {
        display: flex !important;
        flex-direction: row !important;
        flex-wrap: wrap !important;
        align-items: flex-end !important;
        gap: 14px !important;
        width: 100% !important;
    }
    div[class*="st-key-compact-row-"] > div[data-testid="stElementContainer"],
    div[class*="st-key-compact-row-"] > .element-container {
        width: auto !important;
        max-width: 100% !important;
        flex: 0 0 auto !important;
    }
    div[class*="st-key-compact-row-"] div[data-testid="stFileUploader"] {
        width: 360px !important;
        max-width: 100% !important;
    }
    div[class*="st-key-compact-row-"] div[data-testid="stFileUploader"] section {
        padding: 6px 12px !important;
        min-height: 38px !important;
    }
    div[class*="st-key-scroll-body-"] div[data-testid="stExpander"] div[data-testid="stFileUploader"] {
        max-width: 440px !important;
    }
    /* Content-Fitted Slicer Buttons & Header Row (Text Width + Slight Padding) */
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] {
        display: flex !important;
        flex-direction: row !important;
        flex-wrap: nowrap !important;
        align-items: center !important;
        gap: 8px !important;
        width: 100% !important;
    }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] > div[data-testid="stElementContainer"]:has(div[data-testid="stMarkdown"]) {
        width: auto !important;
        flex: 1 1 auto !important;
        min-width: 0 !important;
    }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] > div[data-testid="stElementContainer"]:has(div[data-testid="stButton"]) {
        width: auto !important;
        flex: 0 0 auto !important;
    }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] .slicer-hdr {
        margin-bottom: 0 !important;
    }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-flex-"] {
        display: flex !important;
        flex-direction: row !important;
        flex-wrap: wrap !important;
        align-items: center !important;
        gap: 6px !important;
        width: 100% !important;
    }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-flex-"] > div[data-testid="stElementContainer"],
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-flex-"] > .element-container,
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-flex-"] div[data-testid="stButton"],
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] div[data-testid="stButton"] {
        width: auto !important;
        max-width: 100% !important;
        flex: 0 0 auto !important;
    }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-flex-"] div[data-testid="stButton"] button,
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] div[data-testid="stButton"] button {
        width: auto !important;
        min-width: 0 !important;
        padding: 0.28rem 0.78rem !important;
        min-height: 32px !important;
        border-radius: 7px !important;
        white-space: nowrap !important;
        font-size: 12.5px !important;
    }
    /* Admin Security Lock Card (Navy-Cyan Glass) */
    div[class*="st-key-admin-lock-card-"] {
        background: linear-gradient(135deg, #111827 0%, #17253b 55%, #0f172a 100%) !important;
        border: 1px solid rgba(56, 189, 248, 0.38) !important;
        border-radius: 12px !important;
        padding: 16px 20px !important;
        box-shadow: 0 6px 24px rgba(0, 0, 0, 0.45), inset 0 1px 0 rgba(255, 255, 255, 0.06) !important;
    }
    .admin-lock-hdr {
        font-size: 1.05rem;
        font-weight: 700;
        color: #f0f6fc;
        margin-bottom: 4px;
    }
    .admin-lock-sub {
        font-size: 0.82rem;
        color: #94a3b8;
        margin-bottom: 12px;
    }
    /* Sleek Scrollbars */
    div[class*="st-key-scroll-body-"]::-webkit-scrollbar,
    .rpt-wrap::-webkit-scrollbar { width: 7px; height: 8px; }
    div[class*="st-key-scroll-body-"]::-webkit-scrollbar-track,
    .rpt-wrap::-webkit-scrollbar-track { background: #0e1117; }
    div[class*="st-key-scroll-body-"]::-webkit-scrollbar-thumb,
    .rpt-wrap::-webkit-scrollbar-thumb { background: #30363d; border-radius: 4px; }
    div[class*="st-key-scroll-body-"]::-webkit-scrollbar-thumb:hover,
    .rpt-wrap::-webkit-scrollbar-thumb:hover { background: #484f58; }

    /* Slicers & Unified Report Tables (Bleed-Free Sticky First Column) */
    .slicer-hdr {
        background: #1c2431;
        color: #f0f6fc;
        font-weight: 700;
        font-size: 13px;
        padding: 5px 10px;
        border-radius: 5px;
        border-left: 3px solid #58a6ff;
        margin-bottom: 6px;
        letter-spacing: 0.3px;
    }
    .rpt-outer {
        display: block;
        width: 100% !important;
        max-width: 100% !important;
        box-sizing: border-box;
        border: 1px solid #30363d;
        border-radius: 6px;
        overflow: hidden;
        background: #0e1117;
        margin-bottom: 20px;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.35);
    }
    .rpt-title, .banner-row {
        background: linear-gradient(90deg, #161b22, #1f2937);
        color: #f0f6fc;
        font-weight: 700;
        border-bottom: 1px solid #30363d;
        letter-spacing: 0.3px;
    }
    .rpt-title { font-size: 14px; padding: 8px 12px; }
    .banner-row { font-size: 15px; text-align: center; padding: 7px; }
    .rpt-wrap {
        display: block;
        width: 100% !important;
        max-width: 100% !important;
        box-sizing: border-box;
        overflow-x: auto;
        background: #0e1117;
    }

    table.xl-rpt, table.xl-wide {
        border-collapse: separate;
        border-spacing: 0;
        color: #e6edf3;
    }
    table.xl-rpt { font-size: 12.5px; width: 100% !important; min-width: 100% !important; }
    table.xl-wide { font-size: 12px; width: max-content; min-width: 100% !important; }
    table.xl-rpt th, table.xl-rpt td,
    table.xl-wide th, table.xl-wide td {
        border-right: 1px solid #262c36;
        border-bottom: 1px solid #262c36;
        text-align: right;
        white-space: nowrap;
    }
    table.xl-rpt th, table.xl-rpt td { padding: 6px 10px; }
    table.xl-wide th, table.xl-wide td { padding: 5px 8px; }
    table.xl-rpt th, table.xl-wide th {
        background: #161b22;
        color: #c9d1d9;
        text-align: center;
        font-weight: 700;
    }
    table.xl-rpt thead tr:last-child th,
    table.xl-wide thead tr:last-child th,
    table.xl-wide thead th[rowspan="2"] {
        border-bottom: 2px solid #30363d;
    }

    table.xl-rpt th:first-child, table.xl-rpt td:first-child,
    table.xl-wide th:first-child:not(.h-plus2), table.xl-wide td:first-child {
        position: sticky;
        left: 0;
        z-index: 4;
        text-align: left;
        font-weight: 700;
        color: #f0f6fc;
        background: #161b22 !important;
        border-right: 2px solid #30363d;
        box-shadow: -4px 0 0 0 #161b22, 2px 0 4px rgba(0, 0, 0, 0.35);
    }
    table.xl-rpt th:first-child, table.xl-wide th:first-child:not(.h-plus2) {
        background: #1c2431 !important;
        z-index: 5;
        box-shadow: -4px 0 0 0 #1c2431, 2px 0 4px rgba(0, 0, 0, 0.35);
    }
    table.xl-rpt tbody tr:nth-child(odd) td,
    table.xl-wide tbody tr:nth-child(odd) td { background: #0e1117; }
    table.xl-rpt tbody tr:nth-child(even) td,
    table.xl-wide tbody tr:nth-child(even) td { background: #131720; }
    table.xl-rpt tbody tr:hover td,
    table.xl-wide tbody tr:hover td { background: #1c2431; }
    table.xl-rpt td.gt-col { background: #17202e !important; font-weight: 700; }

    /* Group Header & Value Colours */
    .h-plus   { background: #161b22 !important; color: #9ab9d4 !important; }
    .h-plus2  { background: #1c2128 !important; color: #a7c2d9 !important; }
    .h-minus  { background: #161b22 !important; color: #d69494 !important; }
    .h-minus2 { background: #1c2128 !important; color: #dea5a5 !important; }
    .h-neu    { background: #161b22 !important; color: #d8dee6 !important; }
    .h-neu2   { background: #1c2128 !important; color: #b8c2ce !important; }

    .c-plus { color: #89aecb !important; font-weight: 500; }
    .c-minus, .val-neg { color: #d48484 !important; font-weight: 500; }
    .c-profit, .val-pos { color: #3fa35b !important; font-weight: 600; }
    .c-neu { color: #d8dee6 !important; }

    tr.gt-row td {
        background: #1f2d40 !important;
        color: #ffffff !important;
        font-weight: 700 !important;
        font-size: 12.5px;
        border-top: 2px solid #4a6b8a !important;
        border-bottom: 2px solid #4a6b8a !important;
    }
    table.xl-rpt tr.gt-row td:first-child,
    table.xl-wide tr.gt-row td:first-child {
        background: #25374f !important;
        color: #f0f4f8 !important;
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
    "inward_outward.parquet",
    "stock.parquet",
    "revaluation.parquet",
    "weight_loss.parquet",
    "manual_expense_interest.parquet",
    "upload_logs.parquet",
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
STATUS_ORDER = [
    "Opening", "Purchase", "New Inward", "Transfer (+)",
    "Sales Invoice", "Transfer (-)", "Closing",
]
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
    lbl: (
        f"{lbl} ({SIZE_EDGES[i]:.2f}+)"
        if SIZE_EDGES[i + 1] == float("inf")
        else f"{lbl} ({SIZE_EDGES[i]:.2f} - {round(SIZE_EDGES[i + 1] - 0.01, 2):.2f})"
    )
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
_NUMERIC_PRELOAD_COLS = (
    "Pcs", "Weight", "Rap $", "Cost Amount $", "Sale/Sold Amount $", "Rap Total",
    "Amount $", "Age", "Dia. Cts", "PL Amount$", "Loss Cts.", "New Amt $",
    "Expense ($)", "Interest ($)", "Rows", "Weight (Cts)", "Amount ($)",
)
LEDGER_SUM_COLS = [
    "op_p", "op_w", "op_a", "pu_p", "pu_w", "pu_a", "in_p", "in_w", "in_a",
    "tp_p", "tp_w", "tp_a", "sa_p", "sa_w", "sa_a", "tm_p", "tm_w", "tm_a",
    "wl_w", "exp_a", "int_a", "rev_a", "ce_p", "ce_w", "ce_a", "cc_a", "pl_a",
]


# ==============================================================================
# SHARED UTILITY HELPERS
# ==============================================================================
def format_size_label(val) -> str:
    s = str(val).strip()
    return SIZE_DISPLAY_MAP.get(s, s)


def order_values(values, preferred_order: list, include_extra: bool = True) -> list:
    present = {str(v).strip() for v in values if pd.notna(v) and str(v).strip()}
    ordered = [x for x in preferred_order if x in present]
    if include_extra:
        pref_set = set(preferred_order)
        ordered.extend(sorted(x for x in present if x not in pref_set))
    return ordered


def sort_by_order(df: pd.DataFrame, col: str, order_list: list, secondary_col: str = None, sec_asc: bool = True) -> pd.DataFrame:
    ord_map = {v: i for i, v in enumerate(order_list)}
    out = df.assign(__ord=df[col].map(ord_map).fillna(999))
    if secondary_col:
        out = out.sort_values(["__ord", secondary_col], ascending=[True, sec_asc])
    else:
        out = out.sort_values("__ord")
    return out.drop(columns="__ord").reset_index(drop=True)

# ==============================================================================
# DATA SECURITY & ADMIN PASSWORD GATE (STREAMLIT SECRETS)
# ==============================================================================
def _get_admin_password() -> str:
    try:
        for key in ("ADMIN_PASSWORD", "APP_PASSWORD", "DATA_PASSWORD", "PASSWORD", "admin_password", "password"):
            val = st.secrets.get(key, "")
            if isinstance(val, (str, int, float)) and str(val).strip():
                return str(val).strip()
    except Exception:
        pass
    return ""


def is_admin_unlocked() -> bool:
    return bool(_get_admin_password()) and bool(st.session_state.get("admin_unlocked", False))


def _lock_admin():
    st.session_state["admin_unlocked"] = False


def render_admin_gate(section_label: str, key_prefix: str) -> bool:
    if is_admin_unlocked():
        return True
    secret_pwd = _get_admin_password()
    if not secret_pwd:
        st.error("🔒 Security active: Streamlit Manage app → Secrets ma `ADMIN_PASSWORD` set karo.")
        return False

    _, mid, _ = st.columns([1.2, 1.8, 1.2])
    with mid:
        with st.container(border=True, key=f"admin-lock-card-{key_prefix}"):
            st.markdown(
                f'<div class="admin-lock-hdr">🔒 {escape(section_label)}</div>'
                '<div class="admin-lock-sub">Data upload, edit, restore &amp; delete mate Admin Password nakho.</div>',
                unsafe_allow_html=True,
            )
            with st.form(key=f"admin_form_{key_prefix}", clear_on_submit=True):
                entered = st.text_input(
                    "Admin Password",
                    type="password",
                    placeholder="Enter password...",
                    key=f"admin_inp_{key_prefix}",
                )
                submitted = st.form_submit_button(
                    "🔓 Unlock Data Access",
                    type="primary",
                    use_container_width=True,
                )
            if submitted:
                if hmac.compare_digest(str(entered).strip(), secret_pwd):
                    st.session_state["admin_unlocked"] = True
                    st.rerun()
                else:
                    st.error("❌ Wrong password! Fari try karo.")
    return False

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
        req = urllib.request.Request(url, headers=_gh_headers(token))
        with urllib.request.urlopen(req, timeout=15) as resp:
            items = json.loads(resp.read().decode("utf-8"))
            if isinstance(items, list):
                return {
                    it["name"]: it["sha"]
                    for it in items
                    if isinstance(it, dict) and "name" in it and "sha" in it
                }
    except urllib.error.HTTPError as e:
        if e.code != 404:
            raise
    return {}


def _gh_download(token: str, repo: str, rel_path: str, local_path: str) -> bool:
    url = f"https://api.github.com/repos/{repo}/contents/{urllib.parse.quote(rel_path, safe='/')}"
    try:
        req = urllib.request.Request(url, headers=_gh_headers(token, raw=True))
        with urllib.request.urlopen(req, timeout=45) as resp:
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
        payload = {
            "message": commit_msg,
            "content": base64.b64encode(raw_bytes).decode("ascii"),
        }
        if sha:
            payload["sha"] = sha
        url = f"https://api.github.com/repos/{repo}/contents/{urllib.parse.quote(rel_path, safe='/')}"
        headers = {**_gh_headers(token), "Content-Type": "application/json"}
        req = urllib.request.Request(
            url, data=json.dumps(payload).encode("utf-8"), method="PUT", headers=headers
        )
        with urllib.request.urlopen(req, timeout=60) as resp:
            if resp.status in (200, 201):
                return True, f"Synced {fname} to Cloud DB"
            return False, f"HTTP {resp.status}"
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
    return _gh_upload_bytes(
        f"{DATA_DIR}/raw_uploads/{storage_name}", raw_bytes, f"Backup raw {storage_name}"
    )


def cloud_db_fetch_raw_file(storage_name: str):
    if not storage_name or str(storage_name).strip() in ("", "nan", "None"):
        return None
    local_path = os.path.join(RAW_DIR, storage_name)
    if os.path.exists(local_path):
        with open(local_path, "rb") as fp:
            return fp.read()
    token, repo = _get_cloud_db_config()
    if token and repo:
        if _gh_download(token, repo, f"{DATA_DIR}/raw_uploads/{storage_name}", local_path):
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
            if f in remote_map
            and _gh_download(token, repo, f"{DATA_DIR}/{f}", os.path.join(DATA_DIR, f))
        ]
        _cached_parquet.clear()
        hydrate_from_cloud_db_once.clear()
        return pulled, ""
    except Exception as e:
        return [], str(e)


_CLOUD_TOKEN, _CLOUD_REPO = _get_cloud_db_config()
_CLOUD_BOOT_STATUS = hydrate_from_cloud_db_once(_CLOUD_TOKEN, _CLOUD_REPO)


# ==============================================================================
# UI HELPERS: SLICERS, WEIGHT RANGE FILTER, FAST HTML TABLES & UPLOAD LOGS
# ==============================================================================
def _toggle_slicer_opt(state_key: str, opt: str):
    cur = list(st.session_state.get(state_key, []))
    if opt in cur:
        cur.remove(opt)
    else:
        cur.append(opt)
    st.session_state[state_key] = cur


def _clear_slicer(state_key: str):
    st.session_state[state_key] = []


def _clear_weight_range(k_min: str, k_max: str):
    st.session_state[k_min] = None
    st.session_state[k_max] = None


def render_slicer(title: str, options: list, state_key: str, cols_per_row: int = 4) -> list:
    clean_opts = [str(o) for o in options if str(o).strip()]
    if not clean_opts:
        return []
    selected = [x for x in st.session_state.get(state_key, []) if x in clean_opts]
    st.session_state[state_key] = selected
    sel_set = set(selected)
    badge = f" ({len(selected)} selected)" if selected else " (All)"

    with st.container(border=True):
        with st.container(key=f"slicer-top-{state_key}"):
            st.markdown(f'<div class="slicer-hdr">🎛️ {title}{badge}</div>', unsafe_allow_html=True)
            st.button(
                "✖ Clear",
                key=f"{state_key}__clr",
                on_click=_clear_slicer,
                args=(state_key,),
            )
        with st.container(key=f"slicer-flex-{state_key}"):
            for idx, opt in enumerate(clean_opts):
                st.button(
                    opt,
                    key=f"{state_key}__opt_{idx}",
                    type="primary" if opt in sel_set else "secondary",
                    on_click=_toggle_slicer_opt,
                    args=(state_key, opt),
                )
    return st.session_state[state_key]


def render_weight_range_filter(state_prefix: str, title: str = "Weight Range (Cts)"):
    k_min, k_max = f"{state_prefix}__min_w", f"{state_prefix}__max_w"
    lbl_r = format_weight_range_label(st.session_state.get(k_min), st.session_state.get(k_max))
    badge = f" ({lbl_r})" if lbl_r else " (All)"

    with st.container(border=True):
        with st.container(key=f"slicer-top-{state_prefix}"):
            st.markdown(f'<div class="slicer-hdr">⚖️ {title}{badge}</div>', unsafe_allow_html=True)
            st.button(
                "✖ Clear",
                key=f"{state_prefix}__wclr",
                on_click=_clear_weight_range,
                args=(k_min, k_max),
            )
        wc1, wc2 = st.columns(2)
        min_w = wc1.number_input(
            "Min. Weight (Cts)", min_value=0.0, max_value=100.0,
            value=None, step=0.01, format="%.2f", placeholder="e.g. 0.30", key=k_min,
        )
        max_w = wc2.number_input(
            "Max. Weight (Cts)", min_value=0.0, max_value=100.0,
            value=None, step=0.01, format="%.2f", placeholder="e.g. 0.49", key=k_max,
        )

    if min_w is not None and max_w is not None and min_w > max_w:
        st.warning("⚠️ Min. Weight is greater than Max. Weight.")
    return min_w, max_w


def apply_weight_range(df: pd.DataFrame, weight_col: str, min_w, max_w) -> pd.DataFrame:
    if df is None or df.empty or not weight_col or weight_col not in df.columns:
        return df
    if min_w is None and max_w is None:
        return df
    s_w = df[weight_col] if pd.api.types.is_numeric_dtype(df[weight_col]) else clean_numeric(df[weight_col])
    arr = s_w.to_numpy()
    mask = np.ones(len(df), dtype=bool)
    if min_w is not None:
        mask &= arr >= (float(min_w) - 1e-6)
    if max_w is not None:
        mask &= arr <= (float(max_w) + 1e-6)
    return df.loc[mask]


def format_weight_range_label(min_w, max_w) -> str:
    if min_w is not None and max_w is not None:
        return f"{min_w:.2f}–{max_w:.2f} Cts"
    if min_w is not None:
        return f"≥ {min_w:.2f} Cts"
    if max_w is not None:
        return f"≤ {max_w:.2f} Cts"
    return ""


def render_styled_report_table(
    df: pd.DataFrame,
    title: str,
    fmt_map: dict = None,
    signed_cols: set = None,
    highlight_total_col: bool = False,
) -> str:
    if df.empty:
        return ""
    fmt_map = fmt_map or {}
    signed_cols = signed_cols or set()
    cols = list(df.columns)
    col_kinds = [fmt_map.get(c, "") for c in cols]
    col_signed = [c in signed_cols for c in cols]
    col_is_gt = [highlight_total_col and c == "Grand Total" for c in cols]
    col_not_metric = [c != "Metric" for c in cols]

    html = [
        f'<div class="rpt-outer"><div class="rpt-title">{escape(title)}</div>'
        '<div class="rpt-wrap"><table class="xl-rpt"><thead><tr>'
    ]
    html.extend(f"<th>{escape(str(c))}</th>" for c in cols)
    html.append("</tr></thead><tbody>")

    for row in df.itertuples(index=False, name=None):
        first_val = str(row[0]).strip()
        is_gt = first_val.lower() in ("grand total", "total")
        is_disc_row = first_val.upper() in ("SALES DISC %", "AVG. SOLD DISC. %")
        html.append('<tr class="gt-row">' if is_gt else "<tr>")
        for i, val in enumerate(row):
            cls = ["gt-col"] if (col_is_gt[i] and not is_gt) else []
            if isinstance(val, (int, float, np.integer, np.floating)) and not pd.isna(val):
                fv = float(val)
                if col_signed[i]:
                    if fv > 0.004:
                        cls.append("val-pos")
                    elif fv < -0.004:
                        cls.append("val-neg")
                kind = col_kinds[i]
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
                if is_disc_row and col_not_metric[i] and sv:
                    if sv.startswith("-"):
                        cls.append("val-neg")
                    elif sv not in ("0", "0.00%", ""):
                        cls.append("val-pos")
                disp = escape(sv)
            if cls:
                html.append(f'<td class="{" ".join(cls)}">{disp}</td>')
            else:
                html.append(f"<td>{disp}</td>")
        html.append("</tr>")

    html.append("</tbody></table></div></div>")
    return "".join(html)


def _now_ist_str() -> str:
    return datetime.now(timezone(timedelta(hours=5, minutes=30))).strftime("%d-%b-%Y %I:%M %p")


def _make_raw_storage_name(month_label: str, category: str, orig_filename: str) -> str:
    sm = re.sub(r"[^A-Za-z0-9_-]+", "", str(month_label))
    cat_clean = str(category).replace("(+)", "Plus").replace("(-)", "Minus")
    sc = re.sub(r"[^A-Za-z0-9_-]+", "_", cat_clean).strip("_")
    sf = re.sub(r"[^A-Za-z0-9._-]+", "_", str(orig_filename)).strip("_")
    return f"{sm}__{sc}__{sf}"


def _log_and_store_raw(f_obj, upload_ts, month_lbl, category, rows, wt, amt, mode_lbl, sync_warnings) -> dict:
    sname = _make_raw_storage_name(month_lbl, category, f_obj["name"])
    ok_r, msg_r = cloud_db_push_raw_file(sname, f_obj["bytes"])
    if not ok_r:
        sync_warnings.append(f"Raw backup ({f_obj['name']}): {msg_r}")
    return {
        "Upload Date & Time": upload_ts,
        "Month": month_lbl,
        "Category": category,
        "File Name": f_obj["name"],
        "Rows": int(rows),
        "Weight (Cts)": round(float(wt), 2),
        "Amount ($)": round(float(amt), 2),
        "Mode": mode_lbl,
        "Stored File": sname,
    }


def append_upload_logs(df_logs: pd.DataFrame, entries: list) -> pd.DataFrame:
    if not entries:
        return df_logs
    new_df = pd.DataFrame(entries).reindex(columns=UPLOAD_LOG_COLS)
    for col in ("Rows", "Weight (Cts)", "Amount ($)"):
        new_df[col] = clean_numeric(new_df[col])
    new_df = new_df.fillna("")
    if df_logs is None or df_logs.empty:
        return new_df.reset_index(drop=True)
    base = df_logs.reindex(columns=UPLOAD_LOG_COLS).fillna("")
    return (
        pd.concat([base, new_df], ignore_index=True)
        .drop_duplicates(subset=["Month", "Category", "File Name"], keep="last")
        .reset_index(drop=True)
    )


# ==============================================================================
# VECTORIZED DATA HELPERS, CACHED PARQUET STORAGE & PARSERS
# ==============================================================================
def clean_numeric(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0.0)
    cleaned = series.astype(str).str.replace(",", "", regex=False).str.strip()
    return pd.to_numeric(cleaned, errors="coerce").fillna(0.0)


def assign_size_group(weights: pd.Series) -> pd.Series:
    return pd.cut(
        clean_numeric(weights), bins=SIZE_EDGES, labels=SIZE_LABELS, right=False
    ).astype(str).replace("nan", "")


def assign_age_group(days: pd.Series) -> pd.Series:
    return pd.cut(
        clean_numeric(days), bins=AGE_EDGES, labels=AGE_LABELS, right=False
    ).astype(str).replace("nan", "")


def assign_cut_group(df: pd.DataFrame) -> pd.Series:
    cut, pol, sym = [
        df[c].fillna("").astype(str).str.strip().str.upper()
        for c in ("Cut", "Polish", "Symmetry")
    ]
    vals = np.where((cut == "EX") & (pol == "EX") & (sym == "EX"), "3EX", np.where(cut == "", "-", cut))
    return pd.Series(vals, index=df.index)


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
    raw_c = out[color_col].fillna("").astype(str).str.strip()
    c = pd.Series(
        np.where(raw_c.str.upper().isin(["FANCY COLOR", "FANCY"]), "Fancy Color", raw_c),
        index=out.index,
    ).astype(str).str.strip()
    is_blank = c.str.upper().isin(["", "-", "NAN", "NONE"])
    if "Stone ID" in out.columns and is_blank.any():
        known = (
            out.loc[~is_blank, ["Stone ID"]]
            .assign(__c=c[~is_blank])
            .drop_duplicates("Stone ID", keep="last")
            .set_index("Stone ID")["__c"]
        )
        c.loc[is_blank] = out.loc[is_blank, "Stone ID"].map(known).fillna(c.loc[is_blank])
        is_blank = c.str.upper().isin(["", "-", "NAN", "NONE"])
    if "Handler" in out.columns and is_blank.any():
        h_fancy = (
            out["Handler"].fillna("").astype(str).str.strip().str.upper()
            .str.contains("FANCY COLOR", regex=False)
        )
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
    if preferred_sheet and preferred_sheet in xls.sheet_names:
        sheet = preferred_sheet
    elif "Sheet" in xls.sheet_names:
        sheet = "Sheet"
    else:
        sheet = xls.sheet_names[0]
    bio.seek(0)
    return pd.read_excel(bio, sheet_name=sheet, header=header, engine=engine)


@st.cache_data(show_spinner=False)
def _cached_parquet(path: str, mtime: float, norm_color: bool = False) -> pd.DataFrame:
    df = pd.read_parquet(path)
    if df.empty:
        return df
    for col in _NUMERIC_PRELOAD_COLS:
        if col in df.columns:
            df[col] = clean_numeric(df[col])
    if norm_color:
        col = "Colour" if "Colour" in df.columns else ("Color" if "Color" in df.columns else None)
        if col:
            df = normalize_master_colors(df, col)
    return df


def load_parquet(path: str, norm_color: bool = False) -> pd.DataFrame:
    if not os.path.exists(path):
        return pd.DataFrame()
    return _cached_parquet(path, os.path.getmtime(path), norm_color)


def save_parquet(df: pd.DataFrame, path: str, sync_cloud: bool = True) -> tuple:
    df_out = df.copy()
    for col in df_out.select_dtypes(include=["object", "string"]).columns:
        df_out[col] = df_out[col].astype(str).replace({"nan": "", "None": ""})
    df_out.to_parquet(path, index=False, compression="lz4")
    _cached_parquet.clear()
    if sync_cloud and _CLOUD_TOKEN and _CLOUD_REPO:
        return cloud_db_push_file(path)
    return True, "Saved locally"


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
    if not os.path.exists(path):
        return "0.00 MB"
    return f"{os.path.getsize(path) / (1024 * 1024):.2f} MB"


@st.cache_resource(show_spinner=False)
def _fetch_remote_template_once() -> str:
    for rel in GITHUB_TEMPLATE_CANDIDATES:
        try:
            url = f"{GITHUB_REPO_RAW_BASE}/{urllib.parse.quote(rel, safe='/')}"
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=8) as resp:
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
    if fetched and os.path.exists(fetched):
        return fetched
    return None


def sync_persistent_uploads(slot_key: str, widget_files):
    store = st.session_state.setdefault("persisted_uploads", {})
    if widget_files:
        store[slot_key] = [{"name": f.name, "bytes": f.getvalue()} for f in widget_files]
    return store.get(slot_key, [])


def clear_persistent_uploads():
    st.session_state["persisted_uploads"] = {}
    for i in range(1, 10):
        st.session_state.pop(f"up_{i}", None)


# --- Standardizers for Monthly Uploads ---
_BASE_IO_MAP = {
    "Stone ID": ["Stone ID", "Stone #", "Stone No"],
    "Shape": ["Shape"],
    "Weight": ["Weight", "Cts", "WT", "Carat"],
    "Color": ["Color", "Colour"],
    "Clarity": ["Clarity"],
    "Cut": ["Cut"],
    "Polish": ["Polish", "Pol."],
    "Symmetry": ["Symmetry", "Sym", "Symm"],
    "Fluo": FLUO_ALIASES,
    "Handler": ["Handler"],
}


def finalize_io_dataframe(
    df: pd.DataFrame, status: str, status_type: str, month_label: str, cl_month_label: str
) -> pd.DataFrame:
    out = df.copy()
    stone_s = out["Stone ID"].astype(str).str.strip().str.upper()
    mask = ~stone_s.isin(["", "NAN", "NONE", "TOTAL", "GRAND TOTAL"])
    out = out.loc[mask].copy()
    out["Stone ID"] = stone_s[mask]
    for col in ["Shape", "Color", "Clarity", "Cut", "Polish", "Symmetry", "Fluo", "Handler"]:
        out[col] = out.get(col, pd.Series("", index=out.index)).fillna("").astype(str).str.strip()
    for col in ["Weight", "Rap $", "Cost Amount $", "Sale/Sold Amount $"]:
        out[col] = clean_numeric(out[col])
    dt_col = pd.to_datetime(out["Date"], errors="coerce")
    out["Date"] = dt_col
    out["Pcs"] = 1
    out["Status"] = status
    out["Status Type"] = status_type
    out["Month"] = month_label
    out["Cl. Month"] = cl_month_label
    out["Cut Group"] = assign_cut_group(out)
    out["Size"] = assign_size_group(out["Weight"])
    out["Out Month"] = dt_col.dt.strftime("%b'%Y").fillna("") if status_type == "Outward" else "In Stock"
    out["Rap Total"] = np.round(out["Weight"] * out["Rap $"], 2)
    return normalize_master_colors(out[MASTER_IO_COLS], "Color")


def _parse_io_generic(
    file, extra_map: dict, status: str, status_type: str,
    month_label: str, cl_month_label: str, pref_sheet=None,
) -> pd.DataFrame:
    df = read_excel_smart(file, preferred_sheet=pref_sheet)
    df.columns = [str(c).strip() for c in df.columns]
    std = pd.DataFrame(index=df.index)
    for target, cands in {**_BASE_IO_MAP, **extra_map}.items():
        found = _find_matching_col(df.columns, cands, is_fluo=(target == "Fluo"))
        if found is not None:
            std[target] = df[found]
        else:
            std[target] = 0 if ("$" in target or target == "Weight") else ""
    return finalize_io_dataframe(std, status, status_type, month_label, cl_month_label)


def parse_opening_closing(file, month_label, cl_month_label, status="Opening"):
    extra = {
        "Rap $": ["Rap $", "Cost Rap $", "Cost Rap", "Live Rap"],
        "Cost Amount $": ["Cost Amount $", "Cost Amount$", "Cost Amt$"],
        "Sale/Sold Amount $": ["Sale/Sold Amount $", "Amount $", "Web Amt$"],
        "Date": ["Date", "Upload Date"],
    }
    return _parse_io_generic(file, extra, status, status, month_label, cl_month_label)


def parse_inward(file, month_label, cl_month_label):
    extra = {
        "Rap $": ["Cost Rap", "LiveRap"],
        "Cost Amount $": ["Cost Amt$"],
        "Sale/Sold Amount $": ["Web Amt$"],
        "Date": ["Upload Date"],
    }
    return _parse_io_generic(file, extra, "New Inward", "Inward", month_label, cl_month_label, pref_sheet="Sheet")


def parse_purchase(file, month_label, cl_month_label):
    extra = {
        "Rap $": ["Cost Rap"],
        "Cost Amount $": ["Cost Amt$"],
        "Sale/Sold Amount $": ["Cost Amt$"],
        "Date": ["Purch Date"],
    }
    return _parse_io_generic(file, extra, "Purchase", "Inward", month_label, cl_month_label, pref_sheet="Sheet")


def parse_sales(file, month_label, cl_month_label):
    extra = {
        "Rap $": ["Live Rap"],
        "Cost Amount $": ["Cost Amount$"],
        "Sale/Sold Amount $": ["Final Net Amount$", "Invoice Amount$"],
        "Date": ["Inv Date"],
    }
    return _parse_io_generic(file, extra, "Sales Invoice", "Outward", month_label, cl_month_label, pref_sheet="Sheet")


def parse_transfer(file, direction: str, month_label: str, cl_month_label: str):
    extra = {
        "Handler": ["Handler To" if direction == "Transfer (+)" else "Handler From"],
        "Rap $": ["Rap $/Cts"],
        "Cost Amount $": ["Cost Amt$"],
        "Sale/Sold Amount $": ["Tran Amt$", "Sal Amt$"],
        "Date": ["Date"],
    }
    s_type = "Inward" if direction == "Transfer (+)" else "Outward"
    return _parse_io_generic(file, extra, direction, s_type, month_label, cl_month_label, pref_sheet="Sheet")


def parse_revaluation(file, month_label: str) -> pd.DataFrame:
    df = read_excel_smart(file)
    df.columns = [str(c).strip() for c in df.columns]
    if "Stone ID" in df.columns:
        s = df["Stone ID"].astype(str).str.strip().str.upper()
        mask = ~s.isin(["", "NAN", "NONE", "TOTAL"])
        df = df.loc[mask].copy()
        df["Stone ID"] = s[mask]
    num_cols = [
        "Dia. Cts", "Cost Rap$", "Cost Disc%", "Cost $/Cts", "Cost Amount$",
        "New Cost Rap$", "New Cost Disc%", "New Cost $/Cts", "New Cost Amount$",
        "PL Amount$", "PL Percentage", "Stone Age", "Interest Free Days",
    ]
    for c in num_cols:
        if c in df.columns:
            df[c] = clean_numeric(df[c])
    if "Month" not in df.columns or df["Month"].isna().all():
        df["Month"] = month_label
    if "Dia. Cts" in df.columns:
        df["Size"] = assign_size_group(df["Dia. Cts"])
    c_col = "Colour" if "Colour" in df.columns else ("Color" if "Color" in df.columns else None)
    if c_col:
        return normalize_master_colors(df, c_col)
    return df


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
    df = df.loc[mask].copy()
    df["Stone #"] = s[mask]
    for c in exp_23[10:]:
        if c in df.columns:
            df[c] = clean_numeric(df[c])
    df["Month"] = month_label
    if not existing_io.empty and "Stone ID" in existing_io.columns:
        lkp = (
            existing_io[["Stone ID", "Handler"]]
            .drop_duplicates("Stone ID", keep="last")
            .set_index("Stone ID")["Handler"]
            .to_dict()
        )
        df["Handler"] = df["Stone #"].map(lkp).fillna("UNMAPPED")
    else:
        df["Handler"] = "UNMAPPED"
    return df


def parse_current_stock(file, month_label: str) -> pd.DataFrame:
    df = read_excel_smart(file)
    df.columns = [str(c).strip() for c in df.columns]
    aliases = {
        "Stone ID": ["Stone ID", "Stone #", "Stone No"],
        "Age": ["Age", "Stone Age", "Days"],
        "Lab": ["Lab"],
        "Shape": ["Shape"],
        "Weight": ["Weight", "Cts", "WT", "Carat"],
        "Color": ["Color", "Colour"],
        "Clarity": ["Clarity"],
        "Cut": ["Cut"],
        "Polish": ["Polish", "Pol."],
        "Symmetry": ["Symmetry", "Sym", "Symm"],
        "Fluo": FLUO_ALIASES,
        "Depth %": ["Depth %", "Depth%"],
        "Table %": ["Table %", "Table%"],
        "Rap $": ["Rap $", "Live Rap", "Rap"],
        "Disc %": ["Disc %", "Disc%", "Dis%"],
        "Price $/Cts": ["Price $/Cts", "$/Cts", "Web $/Cts"],
        "Amount $": ["Amount $", "Web Amt$", "Sale/Sold Amount $", "Amount$"],
        "Cost Rap $": ["Cost Rap $", "Cost Rap"],
        "Cost Disc %": ["Cost Disc %", "Cost Disc%"],
        "Cost $/Cts": ["Cost $/Cts"],
        "Cost Amount $": ["Cost Amount $", "Cost Amount$", "Cost Amt$"],
        "Tinge": ["Tinge"],
        "Milky": ["Milky"],
        "Certificate": ["Certificate", "Cert No", "Report No"],
        "Stock Status": ["Stock Status", "Status"],
        "Table Inclusion": ["Table Inclusion", "Tab. Inc.", "Table Black Inclusion"],
        "Side Inclusion": ["Side Inclusion", "Side Inc.", "Side Black Inclusion"],
        "Upload Date": ["Upload Date", "Date"],
        "Handler": ["Handler"],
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
    out = out.loc[mask].copy()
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
    if df_stk.empty:
        return pd.DataFrame(columns=MASTER_IO_COLS)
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
        "Rap $": np.where(df_stk["Rap $"] > 0, df_stk["Rap $"], df_stk["Cost Rap $"]),
        "Cost Amount $": df_stk["Cost Amount $"],
        "Sale/Sold Amount $": df_stk["Amount $"],
        "Date": df_stk["Upload Date"],
        "Handler": df_stk["Handler"],
    })
    return finalize_io_dataframe(std, "Opening", "Opening", next_month, cl_month)


def upsert_master(
    existing_df: pd.DataFrame, new_df: pd.DataFrame, keys: list, replace_matching: bool
) -> pd.DataFrame:
    if existing_df.empty:
        return new_df.reset_index(drop=True)
    if replace_matching:
        drop_idx = pd.Series(False, index=existing_df.index)
        for row_vals in new_df[keys].drop_duplicates().itertuples(index=False, name=None):
            cond = pd.Series(True, index=existing_df.index)
            for k, v in zip(keys, row_vals):
                cond &= existing_df[k].astype(str) == str(v)
            drop_idx |= cond
        existing_df = existing_df.loc[~drop_idx]
    return pd.concat([existing_df, new_df], ignore_index=True)


# ==============================================================================
# MULTI-MONTH LEDGER, GOODS IN-OUT, STOCK SUMMARY & SOLD ENGINES (VECTORIZED)
# ==============================================================================
def get_active_ordered_months(df_io, df_reval, df_wl, df_manual) -> list:
    if df_io.empty or "Month" not in df_io.columns:
        return []
    ordered_all = order_values(df_io["Month"].unique(), MONTHS_LIST)
    active_set = set()
    if "Status" in df_io.columns:
        non_op = df_io.loc[df_io["Status"].astype(str).str.strip() != "Opening", "Month"]
        active_set.update(non_op.dropna().astype(str).unique())
    for extra in (df_reval, df_wl):
        if extra is not None and not extra.empty and "Month" in extra.columns:
            active_set.update(extra["Month"].dropna().astype(str).unique())
    if df_manual is not None and not df_manual.empty and "Month" in df_manual.columns:
        nz = df_manual[(df_manual["Expense ($)"].abs() > 0) | (df_manual["Interest ($)"].abs() > 0)]
        active_set.update(nz["Month"].dropna().astype(str).unique())
    return [m for m in ordered_all if m in active_set] or ordered_all


def build_ledger_table(df_io, df_reval, df_wl, df_manual, month_label, handlers_order, df_stock=None):
    m_io = df_io[df_io["Month"] == month_label]
    cl_io = df_io[(df_io["Cl. Month"] == month_label) & (df_io["Status"] == "Opening")]
    cl_exp = df_io[(df_io["Month"] == month_label) & (df_io["Status"] == "Closing")]
    piv = m_io.pivot_table(
        index="Handler",
        columns="Status",
        values=["Pcs", "Weight", "Cost Amount $", "Sale/Sold Amount $"],
        aggfunc="sum",
        fill_value=0.0,
    )

    cl_cost_map = cl_io.groupby("Handler", sort=False)["Cost Amount $"].sum().to_dict() if not cl_io.empty else {}
    cl_wt_map = cl_io.groupby("Handler", sort=False)["Weight"].sum().to_dict() if not cl_io.empty else {}
    if not cl_exp.empty and "Handler" in cl_exp.columns:
        cl_g = cl_exp.groupby("Handler", sort=False)[["Cost Amount $", "Weight"]].sum()
        for h, row in cl_g.iterrows():
            if float(row["Cost Amount $"]) != 0.0:
                cl_cost_map[h] = float(row["Cost Amount $"])
            if float(row["Weight"]) != 0.0:
                cl_wt_map[h] = float(row["Weight"])

    if not cl_cost_map and df_stock is not None and not df_stock.empty and "Handler" in df_stock.columns:
        stk_m = df_stock[df_stock["Month"] == month_label] if "Month" in df_stock.columns else df_stock
        if not stk_m.empty:
            ac = next((c for c in ["Cost Amount $", "Cost Amount$", "Cost Amt$", "Amount $"] if c in stk_m.columns), None)
            wc = next((c for c in ["Weight", "Cts", "WT", "Carat"] if c in stk_m.columns), None)
            if ac:
                s_a = stk_m[ac] if pd.api.types.is_numeric_dtype(stk_m[ac]) else clean_numeric(stk_m[ac])
                cl_cost_map = {
                    h: float(v)
                    for h, v in s_a.groupby(stk_m["Handler"], sort=False).sum().items()
                    if float(v) != 0.0
                }
            if wc:
                s_w = stk_m[wc] if pd.api.types.is_numeric_dtype(stk_m[wc]) else clean_numeric(stk_m[wc])
                cl_wt_map = s_w.groupby(stk_m["Handler"], sort=False).sum().to_dict()

    rev_map = (
        df_reval.loc[df_reval["Month"] == month_label].groupby("Handler", sort=False)["PL Amount$"].sum().to_dict()
        if (not df_reval.empty and "PL Amount$" in df_reval.columns)
        else {}
    )
    wl_map = (
        df_wl.loc[df_wl["Month"] == month_label].groupby("Handler", sort=False)["Loss Cts."].sum().to_dict()
        if (not df_wl.empty and "Loss Cts." in df_wl.columns)
        else {}
    )
    man_m = df_manual[df_manual["Month"] == month_label] if not df_manual.empty else pd.DataFrame()
    exp_map = man_m.set_index("Handler")["Expense ($)"].to_dict() if not man_m.empty else {}
    int_map = man_m.set_index("Handler")["Interest ($)"].to_dict() if not man_m.empty else {}

    def _v(h, metric, status):
        if h in piv.index and (metric, status) in piv.columns:
            return float(piv.loc[h, (metric, status)])
        return 0.0

    rows = []
    for h in handlers_order:
        op_p, op_w, op_a = _v(h, "Pcs", "Opening"), _v(h, "Weight", "Opening"), _v(h, "Cost Amount $", "Opening")
        pu_p, pu_w, pu_a = _v(h, "Pcs", "Purchase"), _v(h, "Weight", "Purchase"), _v(h, "Cost Amount $", "Purchase")
        in_p, in_w, in_a = _v(h, "Pcs", "New Inward"), _v(h, "Weight", "New Inward"), _v(h, "Cost Amount $", "New Inward")
        tp_p, tp_w, tp_a = _v(h, "Pcs", "Transfer (+)"), _v(h, "Weight", "Transfer (+)"), _v(h, "Cost Amount $", "Transfer (+)")
        sa_p, sa_w, sa_a = _v(h, "Pcs", "Sales Invoice"), _v(h, "Weight", "Sales Invoice"), _v(h, "Sale/Sold Amount $", "Sales Invoice")
        tm_p, tm_w, tm_a = _v(h, "Pcs", "Transfer (-)"), _v(h, "Weight", "Transfer (-)"), _v(h, "Sale/Sold Amount $", "Transfer (-)")
        wl_w = float(wl_map.get(h, 0.0))
        exp_a = float(exp_map.get(h, 0.0))
        int_a = float(int_map.get(h, 0.0))
        rev_a = float(rev_map.get(h, 0.0))

        ce_p = op_p + pu_p + in_p + tp_p - sa_p - tm_p
        ce_w = op_w + pu_w + in_w + tp_w - sa_w - tm_w - wl_w
        ce_a = op_a + pu_a + in_a + tp_a - sa_a - tm_a - exp_a + int_a
        cc_a = float(cl_cost_map.get(h, 0.0))
        cc_w = float(cl_wt_map.get(h, ce_w))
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
            "pl_a": pl_a,
            "pl_pct": (pl_a / cc_a * 100.0) if cc_a else 0.0,
            "sale_pct": ((sa_a + tm_a) / inflow_a * 100.0) if inflow_a else 0.0,
        })
    return _append_ledger_total(pd.DataFrame(rows))


def _append_ledger_total(df_res: pd.DataFrame, total_label: str = "Total") -> pd.DataFrame:
    tot = {"Handler": total_label, **{c: df_res[c].sum() for c in LEDGER_SUM_COLS}}
    for pfx in ("op", "pu", "in", "tp", "sa", "tm", "ce"):
        tot[f"{pfx}_r"] = tot[f"{pfx}_a"] / tot[f"{pfx}_w"] if tot[f"{pfx}_w"] else 0.0
    tot["cc_r"] = tot["cc_a"] / tot["ce_w"] if tot["ce_w"] else 0.0
    tot["pl_pct"] = (tot["pl_a"] / tot["cc_a"] * 100.0) if tot["cc_a"] else 0.0
    inflow = tot["op_a"] + tot["pu_a"] + tot["in_a"] + tot["tp_a"]
    tot["sale_pct"] = ((tot["sa_a"] + tot["tm_a"]) / inflow * 100.0) if inflow else 0.0
    return pd.concat([df_res, pd.DataFrame([tot])], ignore_index=True)


def build_all_months_ledgers(df_io, df_reval, df_wl, df_manual, handlers_order, ordered_months, df_stock=None):
    per_month_dfs = {
        m: build_ledger_table(df_io, df_reval, df_wl, df_manual, m, handlers_order, df_stock=df_stock)
        for m in ordered_months
    }
    all_rows = pd.concat([df[df["Handler"] != "Total"] for df in per_month_dfs.values()], ignore_index=True)
    grp_h = all_rows.groupby("Handler", as_index=False, sort=False)[LEDGER_SUM_COLS].sum()
    grp_h = sort_by_order(grp_h, "Handler", handlers_order)
    for pfx in ("op", "pu", "in", "tp", "sa", "tm", "ce"):
        grp_h[f"{pfx}_r"] = np.where(grp_h[f"{pfx}_w"] > 0, grp_h[f"{pfx}_a"] / grp_h[f"{pfx}_w"], 0.0)
    grp_h["cc_r"] = np.where(grp_h["ce_w"] > 0, grp_h["cc_a"] / grp_h["ce_w"], 0.0)
    grp_h["pl_pct"] = np.where(grp_h["cc_a"] > 0, grp_h["pl_a"] / grp_h["cc_a"] * 100.0, 0.0)
    inflow_h = grp_h["op_a"] + grp_h["pu_a"] + grp_h["in_a"] + grp_h["tp_a"]
    grp_h["sale_pct"] = np.where(inflow_h > 0, (grp_h["sa_a"] + grp_h["tm_a"]) / inflow_h * 100.0, 0.0)

    m_rows = [{**per_month_dfs[m].iloc[-1].to_dict(), "Handler": m} for m in ordered_months]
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
    for r in df_led.to_dict("records"):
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


def _calc_sales_days(df_io: pd.DataFrame) -> int:
    if df_io.empty or "Date" not in df_io.columns:
        return 15
    dts = pd.to_datetime(df_io["Date"], errors="coerce").dropna()
    if dts.empty:
        return 15
    return max(1, int(np.ceil((dts.max() - pd.Timestamp("2026-11-15")).total_seconds() / 86400.0)))


def _fast_group_sums(fr: pd.DataFrame, group_col: str, val_cols: list) -> dict:
    if fr is None or fr.empty or group_col not in fr.columns:
        return {v: {} for v in val_cols}
    present = [v for v in val_cols if v in fr.columns]
    if not present:
        return {v: {} for v in val_cols}
    grp = fr.groupby(group_col, sort=False)[present].sum()
    return {v: (grp[v].to_dict() if v in grp.columns else {}) for v in val_cols}


def build_gio_section(
    df_io, df_stock, df_reval, df_manual, dim_type, keys_order, first_month,
    days_elapsed, include_expense=False, filter_handler=None, filter_month=None,
    hide_empty=False, min_weight=None, max_weight=None,
) -> pd.DataFrame:
    io_sub = apply_weight_range(df_io, "Weight", min_weight, max_weight)
    stk_sub = (
        apply_weight_range(df_stock, "Weight", min_weight, max_weight)
        if (df_stock is not None and not df_stock.empty)
        else pd.DataFrame()
    )
    rev_sub = df_reval if (df_reval is not None and not df_reval.empty) else pd.DataFrame()
    if not rev_sub.empty and (min_weight is not None or max_weight is not None):
        rev_wt_c = "Dia. Cts" if "Dia. Cts" in rev_sub.columns else ("Weight" if "Weight" in rev_sub.columns else None)
        if rev_wt_c:
            rev_sub = apply_weight_range(rev_sub, rev_wt_c, min_weight, max_weight)

    def _to_list(val):
        if isinstance(val, (list, tuple, set)):
            return [str(x) for x in val if str(x).strip() and str(x) != "ALL"]
        if val and val != "ALL":
            return [str(val)]
        return []

    h_list = _to_list(filter_handler)
    m_list = sorted(_to_list(filter_month), key=lambda x: MONTHS_LIST.index(x) if x in MONTHS_LIST else 999)
    last_sel_m = m_list[-1] if m_list else first_month

    if h_list:
        io_sub = io_sub[io_sub["Handler"].isin(h_list)]
        if not stk_sub.empty and "Handler" in stk_sub.columns:
            stk_sub = stk_sub[stk_sub["Handler"].isin(h_list)]
        if not rev_sub.empty and "Handler" in rev_sub.columns:
            rev_sub = rev_sub[rev_sub["Handler"].isin(h_list)]

    st_type = io_sub["Status Type"]
    if m_list:
        m_col = io_sub["Month"]
        io_op = io_sub[(st_type == "Opening") & (m_col == m_list[0])]
        io_in = io_sub[(st_type == "Inward") & (m_col.isin(m_list))]
        io_out = io_sub[(st_type == "Outward") & (m_col.isin(m_list))]
        if not rev_sub.empty and "Month" in rev_sub.columns:
            rev_sub = rev_sub[rev_sub["Month"].isin(m_list)]
    else:
        if dim_type != "Month":
            io_op = io_sub[(st_type == "Opening") & (io_sub["Month"] == first_month)]
        else:
            io_op = io_sub[st_type == "Opening"]
        io_in = io_sub[st_type == "Inward"]
        io_out = io_sub[st_type == "Outward"]

    op_g = _fast_group_sums(io_op, dim_type, ["Pcs", "Weight", "Cost Amount $"])
    in_g = _fast_group_sums(io_in, dim_type, ["Pcs", "Weight", "Cost Amount $"])
    out_g = _fast_group_sums(io_out, dim_type, ["Pcs", "Weight", "Cost Amount $", "Sale/Sold Amount $"])

    op_p_m, op_w_m, op_a_m = op_g["Pcs"], op_g["Weight"], op_g["Cost Amount $"]
    in_p_m, in_w_m, in_a_m = in_g["Pcs"], in_g["Weight"], in_g["Cost Amount $"]
    out_p_m, out_w_m, out_c_m, out_s_m = (
        out_g["Pcs"], out_g["Weight"], out_g["Cost Amount $"], out_g["Sale/Sold Amount $"]
    )

    if dim_type == "Month":
        cl_g = _fast_group_sums(io_sub[st_type == "Opening"], "Cl. Month", ["Cost Amount $", "Sale/Sold Amount $"])
        cs_c_m = dict(cl_g["Cost Amount $"])
        cs_s_m = dict(cl_g["Sale/Sold Amount $"])
        fallbacks = [
            (io_sub[io_sub["Status"] == "Closing"], "Cost Amount $", "Sale/Sold Amount $"),
            (stk_sub, "Cost Amount $", "Amount $"),
        ]
        for src, c_col, s_col in fallbacks:
            if not src.empty and "Month" in src.columns:
                sg = _fast_group_sums(src, "Month", [c_col, s_col])
                for k, v in sg[c_col].items():
                    if not cs_c_m.get(k):
                        cs_c_m[k] = v
                for k, v in sg[s_col].items():
                    if not cs_s_m.get(k):
                        cs_s_m[k] = v
    else:
        sc = {"Size": "Size Group"}.get(dim_type, dim_type)
        if not stk_sub.empty and sc in stk_sub.columns:
            sg = _fast_group_sums(stk_sub, sc, ["Cost Amount $", "Amount $"])
            cs_c_m, cs_s_m = sg["Cost Amount $"], sg["Amount $"]
        else:
            cl_rows = io_sub[(st_type == "Opening") & (io_sub["Cl. Month"] == last_sel_m)]
            cl_g = _fast_group_sums(cl_rows, dim_type, ["Cost Amount $", "Sale/Sold Amount $"])
            cs_c_m, cs_s_m = cl_g["Cost Amount $"], cl_g["Sale/Sold Amount $"]

    rc = {"Color": "Colour", "Cut Group": "Cut_G"}.get(dim_type, dim_type)
    if rc == "Colour" and "Colour" not in rev_sub.columns and "Color" in rev_sub.columns:
        rc = "Color"
    if rc == "Cut_G" and "Cut_G" not in rev_sub.columns and "Cut" in rev_sub.columns:
        rc = "Cut"
    rev_m = _fast_group_sums(rev_sub, rc, ["PL Amount$"])["PL Amount$"]
    exp_m = (
        _fast_group_sums(df_manual, dim_type, ["Expense ($)"])["Expense ($)"]
        if (include_expense and df_manual is not None and not df_manual.empty)
        else {}
    )

    rows = []
    for k in keys_order:
        op_p, op_w, op_a = float(op_p_m.get(k, 0)), float(op_w_m.get(k, 0)), float(op_a_m.get(k, 0))
        in_p, in_w, in_a = float(in_p_m.get(k, 0)), float(in_w_m.get(k, 0)), float(in_a_m.get(k, 0))
        out_p, out_w, out_c, out_s = (
            float(out_p_m.get(k, 0)), float(out_w_m.get(k, 0)),
            float(out_c_m.get(k, 0)), float(out_s_m.get(k, 0)),
        )
        cs_c, cs_s, s_rev = float(cs_c_m.get(k, 0)), float(cs_s_m.get(k, 0)), float(rev_m.get(k, 0))
        exp_a = float(exp_m.get(k, 0)) if include_expense else 0.0

        if hide_empty and not any(
            abs(x) > 0 for x in (op_p, op_w, op_a, in_p, in_w, in_a, out_p, out_w, out_c, out_s, cs_c, cs_s, s_rev, exp_a)
        ):
            continue

        per_day = round(out_s / days_elapsed, 2) if days_elapsed > 0 else 0.0
        inv_days = round(cs_c / per_day, 2) if per_day > 0 else 0.0
        pl_comp = (cs_c - ((op_a + in_a) - out_s)) if cs_c > 0 else 0.0
        rows.append({
            "Label": format_size_label(k) if dim_type == "Size" else k,
            "op_p": op_p, "op_w": op_w, "op_a": op_a,
            "in_p": in_p, "in_w": in_w, "in_a": in_a,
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
        tot["op_p"] = df_sec.iloc[0]["op_p"]
        tot["op_w"] = df_sec.iloc[0]["op_w"]
        tot["op_a"] = df_sec.iloc[0]["op_a"]
        nz = df_sec[df_sec["cs_c"] > 0]
        if not nz.empty:
            tot["cs_c"], tot["cs_s"] = nz.iloc[-1]["cs_c"], nz.iloc[-1]["cs_s"]
        else:
            tot["cs_c"], tot["cs_s"] = 0.0, 0.0
    else:
        for c in ("op_p", "op_w", "op_a", "cs_c", "cs_s"):
            tot[c] = df_sec[c].sum()
    for c in ("in_p", "in_w", "in_a", "out_p", "out_w", "out_c", "out_s", "s_rev", "exp_a"):
        tot[c] = df_sec[c].sum()

    tot["out_pl"] = tot["out_s"] - tot["out_c"]
    tot["cs_pl"] = tot["cs_s"] - tot["cs_c"]
    tot["bal_p"] = tot["op_p"] + tot["in_p"] - tot["out_p"]
    tot["bal_w"] = tot["op_w"] + tot["in_w"] - tot["out_w"]
    tot["bal_c"] = tot["op_a"] + tot["in_a"] - tot["out_c"]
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
    exp_hdr = (
        '<th class="h-minus" rowspan="2">Expense (-)</th><th class="h-neu" rowspan="2">Profit/Loss Amount</th>'
        if include_expense
        else ""
    )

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
    for r in df_gio.to_dict("records"):
        tr = '<tr class="gt-row">' if r["Label"] == "Grand Total" else "<tr>"
        exp_c = (
            f'<td class="c-minus">{fc(r["exp_a"])}</td><td class="{sc(r["net_pl"])}">{fc(r["net_pl"])}</td>'
            if include_expense
            else ""
        )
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


def _col_letter(n: int) -> str:
    res = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def build_stock_pivot_df(df_stk: pd.DataFrame, group_col: str, custom_order=None) -> pd.DataFrame:
    if df_stk.empty or group_col not in df_stk.columns:
        return pd.DataFrame()
    keys = df_stk[group_col].fillna("").astype(str).str.strip().replace("", "(blank)")
    pcs_col = "Pcs" if "Pcs" in df_stk.columns else "Stone ID"
    pcs_agg = "sum" if pcs_col == "Pcs" else "count"
    g = df_stk.groupby(keys, sort=False).agg(
        Stones=(pcs_col, pcs_agg),
        Weight=("Weight", "sum"),
        Amount=("Cost Amount $", "sum"),
    ).reset_index()
    g.columns = [group_col, "Stones", "Weight", "Amount"]
    g["$/Cts"] = np.where(g["Weight"] > 0, g["Amount"] / g["Weight"], 0.0)
    if custom_order:
        g = sort_by_order(g, group_col, custom_order, secondary_col="Amount", sec_asc=False)
    else:
        g = g.sort_values("Amount", ascending=False).reset_index(drop=True)
    g = g[[group_col, "Stones", "Weight", "$/Cts", "Amount"]].rename(columns={"Amount": "Cost Amount $"})
    if group_col == "Size Group":
        g[group_col] = g[group_col].map(format_size_label)

    tot_w = g["Weight"].sum()
    tot_a = g["Cost Amount $"].sum()
    tot = pd.DataFrame([{
        group_col: "Grand Total",
        "Stones": g["Stones"].sum(),
        "Weight": tot_w,
        "$/Cts": tot_a / tot_w if tot_w > 0 else 0.0,
        "Cost Amount $": tot_a,
    }])
    return pd.concat([g, tot], ignore_index=True)


def build_sold_breakdown_df(
    s_filt: pd.DataFrame, grp_col: str, ord_list: list, disc_col: str, rate_col: str, diff_col: str
) -> pd.DataFrame:
    if s_filt.empty:
        return pd.DataFrame()
    g = s_filt.groupby(grp_col, as_index=False, sort=False).agg(
        Pcs=("Pcs", "sum"),
        Weight=("Weight", "sum"),
        Sold_Amt=("Sale/Sold Amount $", "sum"),
        Cost_Amt=("Cost Amount $", "sum"),
        Rap_Total=("Rap Total", "sum"),
    )
    g["Avg. Size"] = np.where(g["Pcs"] > 0, g["Weight"] / g["Pcs"], 0.0)
    g[disc_col] = np.where(g["Rap_Total"] > 0, (g["Sold_Amt"] / g["Rap_Total"] - 1.0) * 100.0, 0.0)
    g[rate_col] = np.where(g["Weight"] > 0, g["Sold_Amt"] / g["Weight"], 0.0)
    g[diff_col] = np.where(g["Cost_Amt"] > 0, ((g["Sold_Amt"] - g["Cost_Amt"]) / g["Cost_Amt"]) * 100.0, 0.0)
    g = sort_by_order(g, grp_col, ord_list)
    if grp_col == "Size":
        g[grp_col] = g[grp_col].map(format_size_label)

    tp, tw = g["Pcs"].sum(), g["Weight"].sum()
    ts, tc, tr = g["Sold_Amt"].sum(), g["Cost_Amt"].sum(), g["Rap_Total"].sum()
    tot = pd.DataFrame([{
        grp_col: "Grand Total",
        "Pcs": tp,
        "Weight": tw,
        "Avg. Size": (tw / tp) if tp > 0 else 0.0,
        disc_col: ((ts / tr - 1.0) * 100.0) if tr > 0 else 0.0,
        rate_col: (ts / tw) if tw > 0 else 0.0,
        "Sold_Amt": ts,
        "Cost_Amt": tc,
        diff_col: (((ts - tc) / tc) * 100.0) if tc > 0 else 0.0,
    }])
    cols = [grp_col, "Pcs", "Weight", "Avg. Size", disc_col, rate_col, "Sold_Amt", "Cost_Amt", diff_col]
    return pd.concat([g[cols], tot], ignore_index=True).rename(
        columns={"Sold_Amt": "Sold Amount $", "Cost_Amt": "Cost Amount $"}
    )
# ==================== END OF PART 1 ====================
# ==============================================================================
# MONTHLY MERGED EXCEL & MASTER PIVOT WORKBOOK TEMPLATE INJECTOR
# ==============================================================================
def _mk_xl_fmt(wb, bg=None, fg="#000000", bold=False, align="right", nf=None):
    d = {
        "font_name": "Century Gothic",
        "font_size": 10,
        "border": 1,
        "border_color": "#808080",
        "font_color": fg,
        "bold": bold,
        "align": align,
        "valign": "vcenter",
    }
    if bg:
        d["bg_color"] = bg
    if nf:
        d["num_format"] = nf
    return wb.add_format(d)


def build_monthly_merged_excel(months_filter: list, df_io, df_stock, df_reval, df_wl, df_manual, df_logs) -> bytes:
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    hdr_f = _mk_xl_fmt(wb, "#1F4E78", "#FFFFFF", True, "center")
    txt_f = _mk_xl_fmt(wb, align="left")
    num_f = _mk_xl_fmt(wb, nf="#,##0.00")
    int_f = _mk_xl_fmt(wb, nf="#,##0")
    dt_f = _mk_xl_fmt(wb, nf="dd-mmm-yyyy")

    def _flt(fr):
        if fr is None or fr.empty:
            return pd.DataFrame()
        if months_filter and "Month" in fr.columns:
            return fr[fr["Month"].astype(str).isin(months_filter)]
        return fr

    def _write_sh(name, fr):
        if fr is None or fr.empty:
            return
        ws = wb.add_worksheet(name[:31])
        ws.freeze_panes(1, 0)
        cols = [str(c) for c in fr.columns]
        for ci, col in enumerate(cols):
            ws.write(0, ci, col, hdr_f)
            ws.set_column(ci, ci, max(12, min(28, len(col) + 4)))
        int_c = {"Pcs", "Rows", "Sr. No.", "Age", "Stone Age", "Interest Free Days"}
        for ri, row in enumerate(fr.itertuples(index=False, name=None), start=1):
            for ci, val in enumerate(row):
                if pd.isna(val):
                    ws.write(ri, ci, "", txt_f)
                elif isinstance(val, pd.Timestamp):
                    ws.write_datetime(ri, ci, val.to_pydatetime().replace(tzinfo=None), dt_f)
                elif isinstance(val, (int, np.integer)) or (cols[ci] in int_c and isinstance(val, (float, np.floating))):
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

    sheets = [
        ("Inward & Outward", df_io),
        ("Current Stock", df_stock),
        ("Revaluation", df_reval),
        ("Weight Loss", df_wl),
        ("Expense & Interest", df_manual),
    ]
    for sh, fr in sheets:
        _write_sh(sh, _flt(fr))

    if not wb.worksheets():
        wb.add_worksheet("Summary").write(0, 0, "No merged records found for selected month.", txt_f)
    wb.close()
    return output.getvalue()


def _build_sheet_xml_with_data(orig_xml: str, df: pd.DataFrame, date_cols: set):
    m_r1 = re.search(r'<row[^>]*r="1"[^>]*>.*?</row>', orig_xml, flags=re.DOTALL)
    row1_xml = m_r1.group(0) if m_r1 else ""
    m_r2 = re.search(r'<row[^>]*r="2"[^>]*>.*?</row>', orig_xml, flags=re.DOTALL)
    col_styles = (
        {c.group(1): c.group(2) for c in re.finditer(r'<c\s+r="([A-Z]+)2"[^>]*?s="(\d+)"', m_r2.group(0))}
        if m_r2
        else {}
    )

    work = df.copy()
    d_idxs = set()
    for idx, cname in enumerate(work.columns):
        if cname in date_cols:
            d_idxs.add(idx)
            work[cname] = (pd.to_datetime(work[cname], errors="coerce") - pd.Timestamp("1899-12-30")).dt.days.astype("float64")

    ncols = len(work.columns)
    c_ltrs = [_col_letter(i + 1) for i in range(ncols)]
    s_attrs = [f' s="{col_styles[cl]}"' if cl in col_styles else "" for cl in c_ltrs]
    rows_xml = [row1_xml]
    for r_off, r_vals in enumerate(work.itertuples(index=False, name=None)):
        rn = r_off + 2
        cells = []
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
                if sv in ("", "NaT", "nan", "None"):
                    cells.append(f'<c r="{cl}{rn}"{sa}/>')
                else:
                    cells.append(f'<c r="{cl}{rn}"{sa} t="inlineStr"><is><t>{escape(sv)}</t></is></c>')
        rows_xml.append(f'<row r="{rn}" spans="1:{ncols}">{"".join(cells)}</row>')

    lr = max(2, len(work) + 1)
    upd = re.sub(
        r"<sheetData>.*?</sheetData>",
        lambda _: f"<sheetData>{''.join(rows_xml)}</sheetData>",
        orig_xml,
        flags=re.DOTALL,
    )
    return re.sub(r'<dimension\s+ref="[^"]*"\s*/>', f'<dimension ref="A1:{c_ltrs[-1]}{lr}"/>', upd), lr


def _fix_sold_sheet_fancy_formulas(s10: str) -> str:
    tok = (
        'Movement[Weight],Movement[Shape],$F$5,Movement[Size],$H$5,Movement[Color],$I$5,'
        'Movement[Clarity],$J$5,Movement[Cut Group],$K$5,Movement[Fluo],$L$5,'
        'Movement[Status],"Sales Invoice",Movement[Month],'
    )
    fixed = re.sub(
        r'(__W__[A-Z]+\$8\),)SUMIFS\(Movement\[Pcs\]',
        r'\1SUMIFS(Movement[Weight]',
        s10.replace(tok, "__W__"),
    ).replace("__W__", tok)
    return re.sub(
        r'(SUMIFS\(Movement\[Rap Total\],Movement\[Shape\],\$F\$5,Movement\[Size\],\$H\$5,'
        r'Movement\[Color\],\$I\$5,Movement\[Clarity\],\$J\$5,Movement\[Fluo\],\$L\$5,'
        r'Movement\[Status\],"Sales Invoice",Movement\[Month\],[A-Z]+\$8\))(\),"")',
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
                sh_rep[sh_p] = xml_n.encode("utf-8")
                tbl_upd[tbl_p] = (c_ltr, lr)
        for item in zin.infolist():
            fn = item.filename
            if fn == "xl/calcChain.xml":
                continue
            if fn in sh_rep:
                zout.writestr(item, sh_rep[fn])
            elif fn == "xl/worksheets/sheet10.xml":
