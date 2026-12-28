import os
import io
import re
import glob
import json
import hmac
import time
import base64
import zipfile
import urllib.parse
import urllib.request
import urllib.error
from datetime import datetime, timezone, timedelta
from functools import lru_cache
from xml.sax.saxutils import escape

import pandas as pd
import numpy as np
import streamlit as st
import streamlit.components.v1 as components

# ==============================================================================
# CUSTOM SVG BRAND ICON (DARK & LIGHT VARIANTS) & PAGE CONFIG
# ==============================================================================
APP_LOGO_SVG = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" width="64" height="64"><defs><linearGradient id="bgGradD" x1="0%" y1="0%" x2="100%" y2="100%"><stop offset="0%" stop-color="#0f172a"/><stop offset="100%" stop-color="#1e3a5f"/></linearGradient><linearGradient id="gemTopD" x1="0%" y1="0%" x2="100%" y2="100%"><stop offset="0%" stop-color="#e0f2fe"/><stop offset="55%" stop-color="#38bdf8"/><stop offset="100%" stop-color="#2563eb"/></linearGradient><linearGradient id="gemBotD" x1="0%" y1="0%" x2="0%" y2="100%"><stop offset="0%" stop-color="#60a5fa"/><stop offset="100%" stop-color="#1d4ed8"/></linearGradient><linearGradient id="barGradD" x1="0%" y1="100%" x2="0%" y2="0%"><stop offset="0%" stop-color="#10b981"/><stop offset="100%" stop-color="#6ee7b7"/></linearGradient></defs><rect x="2" y="2" width="60" height="60" rx="14" fill="url(#bgGradD)" stroke="#38bdf8" stroke-opacity="0.45" stroke-width="1.8"/><polygon points="20,14 44,14 54,26 32,52 10,26" fill="url(#gemBotD)"/><polygon points="20,14 44,14 54,26 10,26" fill="url(#gemTopD)"/><polygon points="20,14 32,26 10,26" fill="#bae6fd" fill-opacity="0.45"/><polygon points="44,14 32,26 54,26" fill="#0284c7" fill-opacity="0.45"/><polygon points="23,26 41,26 32,52" fill="#93c5fd" fill-opacity="0.28"/><polyline points="10,26 54,26" stroke="#e0f2fe" stroke-opacity="0.65" stroke-width="1.1"/><polyline points="20,14 23,26 32,52 41,26 44,14" fill="none" stroke="#e0f2fe" stroke-opacity="0.5" stroke-width="1"/><rect x="44" y="45" width="3.5" height="9" rx="1.2" fill="url(#barGradD)"/><rect x="49.5" y="40" width="3.5" height="14" rx="1.2" fill="url(#barGradD)"/><rect x="55" y="34" width="3.5" height="20" rx="1.2" fill="url(#barGradD)"/></svg>"""

APP_LOGO_SVG_LIGHT = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" width="64" height="64"><defs><linearGradient id="bgGradL" x1="0%" y1="0%" x2="100%" y2="100%"><stop offset="0%" stop-color="#ffffff"/><stop offset="100%" stop-color="#eff6ff"/></linearGradient><linearGradient id="gemTopL" x1="0%" y1="0%" x2="100%" y2="100%"><stop offset="0%" stop-color="#60a5fa"/><stop offset="55%" stop-color="#2563eb"/><stop offset="100%" stop-color="#1d4ed8"/></linearGradient><linearGradient id="gemBotL" x1="0%" y1="0%" x2="0%" y2="100%"><stop offset="0%" stop-color="#3b82f6"/><stop offset="100%" stop-color="#1e40af"/></linearGradient><linearGradient id="barGradL" x1="0%" y1="100%" x2="0%" y2="0%"><stop offset="0%" stop-color="#059669"/><stop offset="100%" stop-color="#10b981"/></linearGradient></defs><rect x="2" y="2" width="60" height="60" rx="14" fill="url(#bgGradL)" stroke="#cbd5e1" stroke-width="1.8"/><polygon points="20,14 44,14 54,26 32,52 10,26" fill="url(#gemBotL)"/><polygon points="20,14 44,14 54,26 10,26" fill="url(#gemTopL)"/><polygon points="20,14 32,26 10,26" fill="#bfdbfe" fill-opacity="0.55"/><polygon points="44,14 32,26 54,26" fill="#1d4ed8" fill-opacity="0.35"/><polygon points="23,26 41,26 32,52" fill="#93c5fd" fill-opacity="0.30"/><polyline points="10,26 54,26" stroke="#eff6ff" stroke-opacity="0.85" stroke-width="1.1"/><polyline points="20,14 23,26 32,52 41,26 44,14" fill="none" stroke="#eff6ff" stroke-opacity="0.65" stroke-width="1"/><rect x="44" y="45" width="3.5" height="9" rx="1.2" fill="url(#barGradL)"/><rect x="49.5" y="40" width="3.5" height="14" rx="1.2" fill="url(#barGradL)"/><rect x="55" y="34" width="3.5" height="20" rx="1.2" fill="url(#barGradL)"/></svg>"""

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
# FORCED DARK THEME ENGINE & NATIVE FREEZE PANES CSS
# ==============================================================================


_DARK_VARS = """
    color-scheme: dark; --background-color: #0b111b; --secondary-background-color: #111927;
    --text-color: #e6edf3; --primary-color: #2563eb; --gdg-bg-cell: #0f1724;
    --gdg-bg-cell-medium: #131e30; --gdg-bg-header: #152236; --gdg-bg-header-has-focus: #1d2f4a;
    --gdg-bg-header-hovered: #1d2f4a; --gdg-text-dark: #e6edf3; --gdg-text-medium: #cbd5e1;
    --gdg-text-light: #94a3b8; --gdg-text-header: #f1f5f9; --gdg-border-color: #243247;
    --logo-dark-disp: inline-block; --logo-light-disp: none; --app-bg: #0b111b;
    --app-sec-bg: #111927; --app-card-bg: #101826; --app-card-shadow: 0 2px 10px rgba(0, 0, 0, 0.35);
    --app-input-bg: #131d2e; --app-txt: #e6edf3; --app-muted: #94a3b8;
    --app-border: #243247; --app-accent: #38bdf8; --app-btn-bg: #131d2e;
    --app-btn-txt: #e2e8f0; --app-btn-border: #2a3b52; --app-btn-hover: #1c2b42;
    --app-btn-pri-bg: #2563eb; --app-btn-pri-txt: #ffffff; --app-btn-pri-border: #2563eb;
    --app-btn-pri-hover: #1d4ed8; --pill-wrap-bg: rgba(15, 23, 42, 0.85); --nav-border: #243247;
    --nav-text: #94a3b8; --nav-hover-text: #f8fafc; --nav-hover-bg: rgba(30, 48, 76, 0.65);
    --nav-hover-border: rgba(56, 189, 248, 0.28); --nav-act-bg: linear-gradient(135deg, #132540 0%, #1c3961 55%, #11223b 100%); --nav-act-text: #f8fafc;
    --nav-act-border: rgba(56, 189, 248, 0.48); --nav-act-accent: #38bdf8; --tab-act-bottom-w: 2.5px; --nav-act-shadow: 0 3px 12px rgba(0, 0, 0, 0.45), 0 0 10px rgba(56, 189, 248, 0.16), inset 0 1px 0 rgba(255, 255, 255, 0.08);
    --nav-act-text-shadow: 0 1px 6px rgba(56, 189, 248, 0.22); --brand-bg: linear-gradient(135deg, #0d1b2e 0%, #163052 50%, #0d1b2e 100%); --brand-border: rgba(56, 189, 248, 0.35);
    --brand-top-accent: rgba(56, 189, 248, 0.55); --brand-shadow: 0 4px 18px rgba(0, 0, 0, 0.48), inset 0 1px 0 rgba(255, 255, 255, 0.08); --brand-title: #f0f6fc;
    --brand-title-shadow: 0 1px 6px rgba(56, 189, 248, 0.18); --brand-sub: #cbd5e1; --brand-pill-bg: rgba(15, 23, 42, 0.78);
    --brand-pill-border: rgba(56, 189, 248, 0.35); --brand-pill-txt: #bae6fd; --tip-bg: linear-gradient(135deg, rgba(245, 158, 11, 0.24) 0%, rgba(180, 83, 9, 0.16) 100%);
    --tip-border: rgba(251, 191, 36, 0.90); --tip-shadow: 0 0 14px rgba(245, 158, 11, 0.30), inset 0 1px 0 rgba(254, 240, 138, 0.30); --tip-shadow-bright: 0 0 22px rgba(251, 191, 36, 0.65), inset 0 1px 0 rgba(254, 249, 195, 0.48);
    --tip-dim-opacity: 0.45; --tip-dim-filter: brightness(0.90);
    --tip-icon-glow: drop-shadow(0 0 6px rgba(251, 191, 36, 0.92)); --tip-shine-grad: linear-gradient(105deg, #fde047 0%, #fef08a 38%, #ffffff 50%, #fef08a 62%, #fde047 100%); --scroll-track: #0d1522;
    --scroll-border: #22324a; --scroll-thumb: #436287; --scroll-thumb-hover: #38bdf8;
    --slicer-bg: #162438; --slicer-txt: #f1f5f9; --slicer-accent: #38bdf8; --slicer-chip-bg: #131d2e; --slicer-chip-txt: #e2e8f0; --slicer-chip-border: #2a3b52; --slicer-chip-hover: #1c2b42; --slicer-sel-bg: #2563eb; --slicer-sel-txt: #ffffff; --slicer-sel-border: #2563eb;
    --lock-bg: linear-gradient(135deg, #111827 0%, #17253b 55%, #0f172a 100%); --lock-border: rgba(56, 189, 248, 0.38); --lock-shadow: 0 6px 24px rgba(0, 0, 0, 0.45), inset 0 1px 0 rgba(255, 255, 255, 0.06);
    --lock-hdr: #f0f6fc; --lock-sub: #94a3b8; --alert-bg: #131e30;
    --alert-border: #2a3e5c; --rpt-outer-bg: #0f1724; --rpt-outer-border: #25364f;
    --rpt-outer-shadow: 0 4px 18px rgba(0, 0, 0, 0.45); --rpt-shadow-soft: 0 4px 18px rgba(0, 0, 0, 0.45);
    --rpt-title-bg: linear-gradient(90deg, #11223a 0%, #1a3356 50%, #11223a 100%); --rpt-title-txt: #f1f5f9; --rpt-title-border: #2b4568; --rpt-title-top: #2b4568;
    --rpt-banner-bg: linear-gradient(90deg, #11223a 0%, #1a3356 50%, #11223a 100%); --rpt-banner-txt: #f1f5f9; --rpt-banner-border: #2b4568; --banner-accent-bottom: #2b4568;
    --rpt-grid: #1e2d42; --rpt-grid-strong: #324a6b; --rpt-th-grid: #1e2d42; --rpt-th-bottom: #324a6b;
    --rpt-txt: #e2e8f0; --rpt-row-odd: #0f1724; --rpt-row-even: #131e30;
    --rpt-row-hover: #1d2f4a; --rpt-th-bg: #152236; --rpt-th-txt: #cbd5e1;
    --rpt-sticky-bg: #142033; --rpt-sticky-even-bg: #18263c; --rpt-sticky-txt: #f8fafc;
    --rpt-sticky-hdr-bg: #182c47; --rpt-sticky-hdr-txt: #e0f2fe; --rpt-sticky-shadow: rgba(0, 0, 0, 0.48);
    --rpt-corner-bg: #16375e; --rpt-corner-grad: linear-gradient(135deg, #1d4675 0%, #143257 60%, #102847 100%); --rpt-corner-txt: #f0f9ff;
    --rpt-corner-border: #38bdf8; --rpt-gt-col-bg: #16253b; --h-plus-bg: #102642;
    --h-plus-txt: #93c5fd; --h-plus-top: #38bdf8; --h-plus2-bg: #132d4d;
    --h-plus2-txt: #bfdbfe; --h-minus-bg: #2e1621; --h-minus-txt: #fda4af;
    --h-minus-top: #f43f5e; --h-minus2-bg: #381b28; --h-minus2-txt: #fecdd3;
    --h-neu-bg: #182336; --h-neu-txt: #e2e8f0; --h-neu-top: #64748b;
    --h-neu2-bg: #1e2c42; --h-neu2-txt: #cbd5e1; --h-curr-bg: #0f2b22;
    --h-curr-txt: #6ee7b7; --h-curr-top: #10b981; --h-curr2-bg: #13362a;
    --h-curr2-txt: #a7f3d0; --c-plus-bg: rgba(56, 189, 248, 0.035); --c-minus-bg: rgba(244, 63, 94, 0.04);
    --c-curr-bg: rgba(16, 185, 129, 0.045); --c-plus-txt: #8cc4f8; --c-minus-txt: #f5959e;
    --c-curr-txt: #6ee7b7; --c-profit-txt: #4ade80; --c-neu-txt: #e2e8f0;
    --gt-bg: #193252; --gt-txt: #ffffff; --gt-border: #38bdf8;
    --gt-first-bg: #1e3d66; --gt-first-txt: #ffffff; --gt-plus-txt: #bae6fd;
    --gt-minus-txt: #fecdd3; --gt-curr-txt: #a7f3d0; --gt-profit-txt: #6ee7b7;
    --gt-neu-txt: #ffffff; --log-hdr: #93c5fd; --log-border: #25364f;
    --log-txt: #cbd5e1; --log-strong: #f8fafc;
    --kpi-card-shadow: 0 3px 12px rgba(0, 0, 0, 0.35);
    --metric-bg: #101826; --metric-border: #243247; --metric-top: #243247; --metric-lbl: #94a3b8; --metric-val: #e6edf3;
    --kpi-pos-bg: #0f241c; --kpi-pos-border: rgba(16, 185, 129, 0.45); --kpi-pos-top: #10b981; --kpi-pos-lbl: #6ee7b7; --kpi-pos-val: #f0fdf4;
    --kpi-neg-bg: #26141c; --kpi-neg-border: rgba(244, 63, 94, 0.45); --kpi-neg-top: #f43f5e; --kpi-neg-lbl: #fda4af; --kpi-neg-val: #fff1f2;
    --kpi-blu-bg: #102036; --kpi-blu-border: rgba(56, 189, 248, 0.45); --kpi-blu-top: #38bdf8; --kpi-blu-lbl: #93c5fd; --kpi-blu-val: #f0f9ff;
"""

_LIGHT_VARS = """
    color-scheme: light; --background-color: #f4f5f7; --secondary-background-color: #ffffff;
    --text-color: #111827; --primary-color: #15803d; --gdg-bg-cell: #ffffff;
    --gdg-bg-cell-medium: #f8f9fb; --gdg-bg-header: #1f2937; --gdg-bg-header-has-focus: #111827;
    --gdg-bg-header-hovered: #374151; --gdg-text-dark: #111827; --gdg-text-medium: #374151;
    --gdg-text-light: #6b7280; --gdg-text-header: #ffffff; --gdg-border-color: #e5e7eb;
    --logo-dark-disp: none; --logo-light-disp: inline-block; --app-bg: #f4f5f7;
    --app-sec-bg: #ffffff; --app-card-bg: #ffffff; --app-card-shadow: 0 3px 14px -2px rgba(15, 23, 42, 0.06), 0 1px 3px rgba(15, 23, 42, 0.04);
    --app-input-bg: #ffffff; --app-txt: #111827; --app-muted: #4b5563;
    --app-border: #e5e7eb; --app-accent: #15803d; --app-btn-bg: #ffffff;
    --app-btn-txt: #1f2937; --app-btn-border: #d1d5db; --app-btn-hover: #f0fdf4;
    --app-btn-pri-bg: #15803d; --app-btn-pri-txt: #ffffff; --app-btn-pri-border: #166534;
    --app-btn-pri-hover: #166534; --pill-wrap-bg: #e8eaee; --nav-border: #e2e5eb;
    --nav-text: #4b5563; --nav-hover-text: #111827; --nav-hover-bg: #f3f4f6;
    --nav-hover-border: #d1d5db; --nav-act-bg: #ffffff; --nav-act-text: #111827;
    --nav-act-border: #d1d5db; --nav-act-accent: #15803d; --tab-act-bottom-w: 3px; --nav-act-shadow: 0 2px 8px rgba(15, 23, 42, 0.08);
    --nav-act-text-shadow: none; --brand-bg: linear-gradient(180deg, #ffffff 0%, #fafbfc 100%); --brand-border: #e2e5eb;
    --brand-top-accent: #15803d; --brand-shadow: 0 3px 14px -2px rgba(15, 23, 42, 0.06), 0 1px 3px rgba(15, 23, 42, 0.03); --brand-title: #111827;
    --brand-title-shadow: none; --brand-sub: #4b5563; --brand-pill-bg: #111827;
    --brand-pill-border: #111827; --brand-pill-txt: #ffffff; --tip-bg: linear-gradient(135deg, #fef9e7 0%, #fdefc2 100%);
    --tip-border: #c59b27; --tip-shadow: 0 2px 10px rgba(197, 155, 39, 0.22); --tip-shadow-bright: 0 0 16px rgba(197, 155, 39, 0.50);
    --tip-dim-opacity: 0.65; --tip-dim-filter: brightness(0.95);
    --tip-icon-glow: drop-shadow(0 0 3px rgba(180, 128, 14, 0.45)); --tip-shine-grad: linear-gradient(105deg, #3d2b00 0%, #5c4304 38%, #a16207 47%, #d97706 50%, #a16207 53%, #5c4304 62%, #3d2b00 100%); --scroll-track: #eceef2;
    --scroll-border: #dde1e7; --scroll-thumb: #9ca3af; --scroll-thumb-hover: #374151;
    --slicer-bg: #f3f4f6; --slicer-txt: #111827; --slicer-accent: #15803d;
    --slicer-chip-bg: #ffffff; --slicer-chip-txt: #1f2937; --slicer-chip-border: #d1d5db; --slicer-chip-hover: #f0fdf4;
    --slicer-sel-bg: #15803d; --slicer-sel-txt: #ffffff; --slicer-sel-border: #166534;
    --lock-bg: linear-gradient(180deg, #ffffff 0%, #fafbfc 100%); --lock-border: #d1d5db; --lock-shadow: 0 8px 24px -4px rgba(15, 23, 42, 0.10);
    --lock-hdr: #111827; --lock-sub: #4b5563; --alert-bg: #f8fafc;
    --alert-border: #cbd5e1; --rpt-outer-bg: #ffffff; --rpt-outer-border: #e2e5eb;
    --rpt-outer-shadow: 0 4px 18px -2px rgba(15, 23, 42, 0.06), 0 1px 3px rgba(15, 23, 42, 0.03);
    --rpt-shadow-soft: 0 2px 10px rgba(15, 23, 42, 0.05);
    --rpt-title-bg: #ffffff; --rpt-title-txt: #111827; --rpt-title-border: #e2e5eb; --rpt-title-top: #1f2937;
    --rpt-banner-bg: linear-gradient(90deg, #111827 0%, #1f2937 50%, #111827 100%); --rpt-banner-txt: #ffffff; --rpt-banner-border: #111827; --banner-accent-bottom: #15803d;
    --rpt-grid: #e6e8ec; --rpt-grid-strong: #cbd2d9; --rpt-th-grid: rgba(255, 255, 255, 0.12); --rpt-th-bottom: #111827;
    --rpt-txt: #111827; --rpt-row-odd: #ffffff; --rpt-row-even: #f8f9fb;
    --rpt-row-hover: #f0fdf4; --rpt-th-bg: #1f2937; --rpt-th-txt: #ffffff;
    --rpt-sticky-bg: #f9fafb; --rpt-sticky-even-bg: #f3f4f6; --rpt-sticky-txt: #111827;
    --rpt-sticky-hdr-bg: #111827; --rpt-sticky-hdr-txt: #ffffff; --rpt-sticky-shadow: rgba(15, 23, 42, 0.08);
    --rpt-corner-bg: #111827; --rpt-corner-grad: linear-gradient(135deg, #111827 0%, #1f2937 100%); --rpt-corner-txt: #ffffff;
    --rpt-corner-border: #15803d; --rpt-gt-col-bg: #f3f4f6;
    --h-plus-bg: #eff4f9; --h-plus-txt: #1e3a5f; --h-plus-top: #2c5282; --h-plus2-bg: #f7f9fc; --h-plus2-txt: #334155;
    --h-minus-bg: #fcf1f1; --h-minus-txt: #881337; --h-minus-top: #b42318; --h-minus2-bg: #fef7f7; --h-minus2-txt: #334155;
    --h-neu-bg: #f1f3f5; --h-neu-txt: #111827; --h-neu-top: #374151; --h-neu2-bg: #f8f9fb; --h-neu2-txt: #374151;
    --h-curr-bg: #edf7f1; --h-curr-txt: #14532d; --h-curr-top: #15803d; --h-curr2-bg: #f5fbf7; --h-curr2-txt: #166534;
    --c-plus-bg: rgba(30, 58, 95, 0.022); --c-minus-bg: rgba(180, 35, 24, 0.020); --c-curr-bg: rgba(21, 128, 61, 0.032);
    --c-plus-txt: #1d4e89; --c-minus-txt: #b42318; --c-curr-txt: #166534; --c-profit-txt: #15803d; --c-neu-txt: #111827;
    --gt-bg: #f3f4f6; --gt-txt: #111827; --gt-border: #111827;
    --gt-first-bg: #e5e7eb; --gt-first-txt: #111827; --gt-plus-txt: #1e3a5f;
    --gt-minus-txt: #991b1b; --gt-curr-txt: #14532d; --gt-profit-txt: #14532d;
    --gt-neu-txt: #111827; --log-hdr: #111827; --log-border: #e5e7eb;
    --log-txt: #374151; --log-strong: #111827;
    --kpi-card-shadow: 0 4px 14px rgba(15, 23, 42, 0.16);
    --metric-bg: #101826; --metric-border: #243247; --metric-top: #243247; --metric-lbl: #94a3b8; --metric-val: #e6edf3;
    --kpi-pos-bg: #0f241c; --kpi-pos-border: rgba(16, 185, 129, 0.45); --kpi-pos-top: #10b981; --kpi-pos-lbl: #6ee7b7; --kpi-pos-val: #f0fdf4;
    --kpi-neg-bg: #26141c; --kpi-neg-border: rgba(244, 63, 94, 0.45); --kpi-neg-top: #f43f5e; --kpi-neg-lbl: #fda4af; --kpi-neg-val: #fff1f2;
    --kpi-blu-bg: #102036; --kpi-blu-border: rgba(56, 189, 248, 0.45); --kpi-blu-top: #38bdf8; --kpi-blu-lbl: #93c5fd; --kpi-blu-val: #f0f9ff;
"""

_BASE_APP_CSS = """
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
    [data-baseweb="menu"], [data-baseweb="tooltip"] { font-family: 'Century Gothic', 'Questrial', 'AppleGothic', sans-serif !important; --font: 'Century Gothic', 'Questrial', 'AppleGothic', sans-serif; --gdg-font-family: 'Century Gothic', 'Questrial', 'AppleGothic', sans-serif; }
    span[data-testid="stIconMaterial"],
    .material-symbols-rounded,
    .material-icons { font-family: 'Material Symbols Rounded', 'Material Icons' !important; }
    /* Full-App Native Canvas, Sidebar, Header, Cards, Metrics, Inputs & Grids Theme Sync */
    html, body, .stApp,
    div[data-testid="stAppViewContainer"],
    div[data-testid="stAppViewBlockContainer"],
    section[data-testid="stMain"] { background-color: var(--app-bg) !important; color: var(--app-txt) !important; }
    section[data-testid="stSidebar"],
    section[data-testid="stSidebar"] > div,
    section[data-testid="stSidebar"] div[data-testid="stSidebarContent"] { background-color: var(--app-sec-bg) !important; color: var(--app-txt) !important; border-right: 1px solid var(--app-border) !important; }
    header[data-testid="stHeader"] { height: 2.9rem !important; background-color: var(--app-bg) !important; color: var(--app-txt) !important; }
    header[data-testid="stHeader"] button,
    header[data-testid="stHeader"] span,
    header[data-testid="stHeader"] svg,
    div[data-testid="collapsedControl"] button,
    div[data-testid="stSidebarCollapsedControl"] button { color: var(--app-txt) !important; }
    .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6,
    div[data-testid="stWidgetLabel"] p,
    div[data-testid="stWidgetLabel"] label,
    div[data-testid="stCheckbox"] p,
    div[data-testid="stCheckbox"] label,
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] span,
    section[data-testid="stSidebar"] strong,
    section[data-testid="stSidebar"] code,
    div[class*="st-key-scroll-body-"] div[data-testid="stMarkdownContainer"] p,
    div[class*="st-key-scroll-body-"] div[data-testid="stMarkdownContainer"] strong,
    div[class*="st-key-scroll-body-"] div[data-testid="stMarkdownContainer"] li { color: var(--app-txt) !important; }
    div[data-testid="stCaptionContainer"] p,
    div[data-testid="stCaptionContainer"] { color: var(--app-muted) !important; }
    div[class*="st-key-scroll-body-"] div[data-testid="stMetricLabel"] p,
    div[data-testid="stMetricLabel"], div[data-testid="stMetricLabel"] p, div[data-testid="stMetricLabel"] * { color: var(--metric-lbl) !important; font-weight: 700 !important; letter-spacing: 0.2px; }
    .stApp code { background-color: var(--scroll-track) !important; color: var(--app-txt) !important; border: 1px solid var(--app-border); border-radius: 4px; padding: 1px 5px; }
    /* Dark-Style KPI & Metric Cards (Consistent Across Both Dark & Light Themes) */
    div[data-testid="stMetric"] { background: var(--metric-bg) !important; border: 1px solid var(--metric-border) !important; border-top: 3.5px solid var(--metric-top) !important; border-radius: 10px !important; padding: 12px 16px !important; box-shadow: var(--kpi-card-shadow) !important; }
    div[class*="st-key-scroll-body-"] div[data-testid="stMetricValue"] p,
    div[data-testid="stMetricValue"], div[data-testid="stMetricValue"] * { color: var(--metric-val) !important; font-weight: 800 !important; }
    div[class*="st-key-kpi-pos-"] div[data-testid="stMetric"] { background: var(--kpi-pos-bg) !important; border-color: var(--kpi-pos-border) !important; border-top: 3.5px solid var(--kpi-pos-top) !important; box-shadow: var(--kpi-card-shadow) !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-kpi-pos-"] div[data-testid="stMetricLabel"] p,
    div[class*="st-key-kpi-pos-"] div[data-testid="stMetricLabel"], div[class*="st-key-kpi-pos-"] div[data-testid="stMetricLabel"] p, div[class*="st-key-kpi-pos-"] div[data-testid="stMetricLabel"] * { color: var(--kpi-pos-lbl) !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-kpi-pos-"] div[data-testid="stMetricValue"] p,
    div[class*="st-key-kpi-pos-"] div[data-testid="stMetricValue"], div[class*="st-key-kpi-pos-"] div[data-testid="stMetricValue"] * { color: var(--kpi-pos-val) !important; }
    div[class*="st-key-kpi-neg-"] div[data-testid="stMetric"] { background: var(--kpi-neg-bg) !important; border-color: var(--kpi-neg-border) !important; border-top: 3.5px solid var(--kpi-neg-top) !important; box-shadow: var(--kpi-card-shadow) !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-kpi-neg-"] div[data-testid="stMetricLabel"] p,
    div[class*="st-key-kpi-neg-"] div[data-testid="stMetricLabel"], div[class*="st-key-kpi-neg-"] div[data-testid="stMetricLabel"] p, div[class*="st-key-kpi-neg-"] div[data-testid="stMetricLabel"] * { color: var(--kpi-neg-lbl) !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-kpi-neg-"] div[data-testid="stMetricValue"] p,
    div[class*="st-key-kpi-neg-"] div[data-testid="stMetricValue"], div[class*="st-key-kpi-neg-"] div[data-testid="stMetricValue"] * { color: var(--kpi-neg-val) !important; }
    div[class*="st-key-kpi-blu-"] div[data-testid="stMetric"] { background: var(--kpi-blu-bg) !important; border-color: var(--kpi-blu-border) !important; border-top: 3.5px solid var(--kpi-blu-top) !important; box-shadow: var(--kpi-card-shadow) !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-kpi-blu-"] div[data-testid="stMetricLabel"] p,
    div[class*="st-key-kpi-blu-"] div[data-testid="stMetricLabel"], div[class*="st-key-kpi-blu-"] div[data-testid="stMetricLabel"] p, div[class*="st-key-kpi-blu-"] div[data-testid="stMetricLabel"] * { color: var(--kpi-blu-lbl) !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-kpi-blu-"] div[data-testid="stMetricValue"] p,
    div[class*="st-key-kpi-blu-"] div[data-testid="stMetricValue"], div[class*="st-key-kpi-blu-"] div[data-testid="stMetricValue"] * { color: var(--kpi-blu-val) !important; }
    /* Compact Left-Aligned Text-Fitted KPI Cards (Consistent Dark Card Colors in Both Dark & Light Themes) */
    .kpi-strip { display: flex; flex-direction: row; flex-wrap: wrap; align-items: stretch; justify-content: flex-start; gap: 18px 96px; width: 100%; margin: 14px 0 10px 0; box-sizing: border-box; }
    .kpi-strip.kpi-strip-2 { gap: 18px 140px; }
    .kpi-strip.kpi-strip-inline { justify-content: flex-start; gap: 14px 56px; margin: 0 0 2px 0; }
    .kpi-chip { display: inline-flex; flex-direction: column; align-items: center; justify-content: center; text-align: center; width: fit-content; max-width: 100%; flex: 0 0 auto; box-sizing: border-box; padding: 12px 26px; border-radius: 12px; box-shadow: var(--kpi-card-shadow); gap: 4px; }
    .kpi-chip-lbl { font-size: 0.95rem; font-weight: 700; line-height: 1.28; letter-spacing: 0.25px; white-space: nowrap; text-align: center; }
    .kpi-chip-val { font-size: 1.48rem; font-weight: 800; line-height: 1.25; font-variant-numeric: tabular-nums; white-space: nowrap; text-align: center; }
    @media (max-width: 1100px) { .kpi-strip, .kpi-strip.kpi-strip-2 { gap: 16px 48px; } }
    @media (max-width: 640px) { .kpi-strip, .kpi-strip.kpi-strip-2, .kpi-strip.kpi-strip-inline { gap: 12px 18px; } .kpi-chip { padding: 10px 18px; } .kpi-chip-lbl { font-size: 0.88rem; } .kpi-chip-val { font-size: 1.26rem; } }
    .kpi-chip-pos { background: var(--kpi-pos-bg) !important; border: 1px solid var(--kpi-pos-border) !important; border-top: 3.5px solid var(--kpi-pos-top) !important; }
    .kpi-chip-pos .kpi-chip-lbl { color: var(--kpi-pos-lbl) !important; }
    .kpi-chip-pos .kpi-chip-val { color: var(--kpi-pos-val) !important; }
    .kpi-chip-neg { background: var(--kpi-neg-bg) !important; border: 1px solid var(--kpi-neg-border) !important; border-top: 3.5px solid var(--kpi-neg-top) !important; }
    .kpi-chip-neg .kpi-chip-lbl { color: var(--kpi-neg-lbl) !important; }
    .kpi-chip-neg .kpi-chip-val { color: var(--kpi-neg-val) !important; }
    .kpi-chip-blu { background: var(--kpi-blu-bg) !important; border: 1px solid var(--kpi-blu-border) !important; border-top: 3.5px solid var(--kpi-blu-top) !important; }
    .kpi-chip-blu .kpi-chip-lbl { color: var(--kpi-blu-lbl) !important; }
    .kpi-chip-blu .kpi-chip-val { color: var(--kpi-blu-val) !important; }
    .kpi-chip-neu { background: var(--metric-bg) !important; border: 1px solid var(--metric-border) !important; border-top: 3.5px solid var(--metric-top) !important; }
    .kpi-chip-neu .kpi-chip-lbl { color: var(--metric-lbl) !important; }
    .kpi-chip-neu .kpi-chip-val { color: var(--metric-val) !important; }
    div[class*="st-key-scroll-body-"] div[data-testid="stVerticalBlockBorderWrapper"],
    div[class*="st-key-slicer-card-"],
    div[class*="st-key-weight-card-"],
    div[data-testid="stExpander"],
    div[data-testid="stExpander"] > details { background-color: var(--app-card-bg) !important; border-color: var(--app-border) !important; border-radius: 10px !important; box-shadow: var(--app-card-shadow) !important; }
    div[data-testid="stExpander"] summary,
    div[data-testid="stExpander"] summary p,
    div[data-testid="stExpander"] summary svg { color: var(--app-txt) !important; fill: var(--app-txt) !important; }
    div[data-testid="stAlert"],
    div[data-testid="stAlert"] > div { background-color: var(--alert-bg) !important; border: 1px solid var(--alert-border) !important; border-radius: 8px !important; color: var(--app-txt) !important; }
    div[data-testid="stAlert"] p,
    div[data-testid="stAlert"] code { color: var(--app-txt) !important; }
    /* Inputs, Number Inputs, Selectboxes, File Uploaders & Dropdown Menus */
    div[data-baseweb="input"],
    div[data-baseweb="base-input"],
    div[data-baseweb="select"] > div,
    div[data-testid="stFileUploader"] section,
    div[data-testid="stFileUploaderDropzone"] { background-color: var(--app-input-bg) !important; border-color: var(--app-border) !important; color: var(--app-txt) !important; }
    div[data-baseweb="input"] input,
    div[data-baseweb="select"] input,
    div[data-baseweb="select"] span,
    div[data-baseweb="select"] div,
    div[data-testid="stFileUploader"] section small,
    div[data-testid="stFileUploader"] section span,
    div[data-testid="stFileUploader"] section div,
    div[data-testid="stFileUploaderFileName"] { color: var(--app-txt) !important; -webkit-text-fill-color: var(--app-txt) !important; }
    div[data-baseweb="input"] input::placeholder { color: var(--app-muted) !important; -webkit-text-fill-color: var(--app-muted) !important; }
    div[data-testid="stFileUploader"] button,
    div[data-testid="stFileUploaderDropzone"] button,
    button[data-testid="stNumberInputStepDown"],
    button[data-testid="stNumberInputStepUp"] { background-color: var(--app-btn-bg) !important; color: var(--app-btn-txt) !important; border: 1px solid var(--app-btn-border) !important; }
    div[data-testid="stFileUploader"] svg,
    div[data-baseweb="select"] svg { fill: var(--app-muted) !important; color: var(--app-muted) !important; }
    [data-baseweb="popover"],
    [data-baseweb="popover"] > div,
    [data-baseweb="menu"],
    [role="listbox"] { background-color: var(--app-card-bg) !important; border: 1px solid var(--app-border) !important; color: var(--app-txt) !important; }
    [role="option"] { background-color: var(--app-card-bg) !important; color: var(--app-txt) !important; }
    [role="option"]:hover,
    [role="option"][aria-selected="true"] { background-color: var(--app-btn-hover) !important; color: var(--app-txt) !important; }
    hr { border-color: var(--app-border) !important; }
    /* Native Secondary & Primary Buttons Inside Body & Sidebar */
    div[class*="st-key-scroll-body-"] button[kind="secondary"],
    div[class*="st-key-scroll-body-"] button[data-testid="stBaseButton-secondary"],
    section[data-testid="stSidebar"] button[kind="secondary"],
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-secondary"] { background-color: var(--app-btn-bg) !important; color: var(--app-btn-txt) !important; border: 1px solid var(--app-btn-border) !important; }
    div[class*="st-key-scroll-body-"] button[kind="secondary"] p,
    div[class*="st-key-scroll-body-"] button[data-testid="stBaseButton-secondary"] p,
    section[data-testid="stSidebar"] button[kind="secondary"] p,
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-secondary"] p { color: var(--app-btn-txt) !important; }
    div[class*="st-key-scroll-body-"] button[kind="secondary"]:hover,
    div[class*="st-key-scroll-body-"] button[data-testid="stBaseButton-secondary"]:hover,
    section[data-testid="stSidebar"] button[kind="secondary"]:hover,
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-secondary"]:hover { background-color: var(--app-btn-hover) !important; border-color: var(--app-accent) !important; }
    div[class*="st-key-scroll-body-"] button[kind="primary"],
    div[class*="st-key-scroll-body-"] button[data-testid="stBaseButton-primary"],
    section[data-testid="stSidebar"] button[kind="primary"],
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-primary"] { background-color: var(--app-btn-pri-bg) !important; color: var(--app-btn-pri-txt) !important; border: 1px solid var(--app-btn-pri-border) !important; }
    div[class*="st-key-scroll-body-"] button[kind="primary"] p,
    div[class*="st-key-scroll-body-"] button[data-testid="stBaseButton-primary"] p,
    section[data-testid="stSidebar"] button[kind="primary"] p,
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-primary"] p { color: var(--app-btn-pri-txt) !important; }
    div[class*="st-key-scroll-body-"] button[kind="primary"]:hover,
    div[class*="st-key-scroll-body-"] button[data-testid="stBaseButton-primary"]:hover { background-color: var(--app-btn-pri-hover) !important; }
    .block-container, div[data-testid="stMainBlockContainer"] { padding: 3.6rem 1.5rem 0 1.5rem !important; max-width: 100% !important; width: 100% !important; box-sizing: border-box !important; }
    section[data-testid="stMain"] { overflow-y: hidden !important; }
    div[data-testid="stMetricValue"] { font-size: 1.4rem; }
    /* Brand Header Bar (Pure White Card w/ Top Accent in Light; Navy Glass in Dark) */
    .app-brand-bar { position: relative; display: flex; align-items: center; justify-content: center; width: 100%; box-sizing: border-box; padding: 10px 18px; margin-bottom: 8px; background: var(--brand-bg); border: 1px solid var(--brand-border); border-top: 3.5px solid var(--brand-top-accent); border-radius: 10px; box-shadow: var(--brand-shadow); }
    .app-brand-left { display: flex; align-items: center; gap: 13px; }
    .app-brand-logo .logo-dark { display: var(--logo-dark-disp); }
    .app-brand-logo .logo-light { display: var(--logo-light-disp); }
    .app-brand-logo svg { width: 50px; height: 50px; display: block; }
    .app-brand-title { font-size: 1.95rem; font-weight: 800; color: var(--brand-title); letter-spacing: 0.45px; line-height: 1.15; margin: 0; text-shadow: var(--brand-title-shadow); }
    .app-brand-sub { font-size: 0.92rem; color: var(--brand-sub); letter-spacing: 0.9px; text-transform: uppercase; margin-top: 2px; font-weight: 600; }
    .app-brand-pill { position: absolute; right: 16px; top: 50%; transform: translateY(-50%); background: var(--brand-pill-bg); border: 1px solid var(--brand-pill-border); color: var(--brand-pill-txt); font-size: 0.78rem; font-weight: 700; padding: 5px 13px; border-radius: 20px; letter-spacing: 0.35px; white-space: nowrap; }
    @keyframes tipLetterShine { 0% { background-position: 100% 0; } 72% { background-position: 0% 0; } 100% { background-position: 0% 0; } }
    @keyframes tipFullBlink { 0%, 100% { opacity: 1; box-shadow: var(--tip-shadow-bright); filter: brightness(1.08); } 50% { opacity: var(--tip-dim-opacity); box-shadow: none; filter: var(--tip-dim-filter); } }
    .app-brand-tip { position: absolute; left: 16px; display: inline-flex; align-items: center; gap: 7px; background: var(--tip-bg); border: 1.5px solid var(--tip-border); box-shadow: var(--tip-shadow); font-size: 0.80rem; font-weight: 700; padding: 6px 14px; border-radius: 22px; letter-spacing: 0.25px; white-space: nowrap; animation: tipFullBlink 2.8s ease-in-out infinite; will-change: opacity, box-shadow; }
    .app-brand-tip:hover { animation-play-state: paused; opacity: 1 !important; box-shadow: var(--tip-shadow-bright); filter: brightness(1.12); }
    .app-brand-tip .tip-icon { display: inline-block; font-size: 0.92rem; line-height: 1; filter: var(--tip-icon-glow); }
    .app-brand-tip .tip-shine-txt { display: inline-block; background-image: var(--tip-shine-grad); background-size: 240% 100%; background-repeat: no-repeat; background-position: 100% 0; -webkit-background-clip: text; background-clip: text; color: transparent !important; -webkit-text-fill-color: transparent !important; animation: tipLetterShine 3.2s linear infinite; }
    .app-brand-tip .tip-shine-txt strong { font-weight: 800; background: transparent; -webkit-text-fill-color: transparent !important; }
    @media (max-width: 960px) { .app-brand-bar { flex-wrap: wrap; gap: 8px; justify-content: space-between; } .app-brand-tip, .app-brand-pill { position: static; transform: none; } }
    /* Frozen Top Navigation Bars (Adaptive Light / Dark) */
    div.st-key-nav-main-bar, div.st-key-nav-sub-bar { width: 100% !important; max-width: 100% !important; border-bottom: 1px solid var(--nav-border); padding-bottom: 6px; margin-bottom: 4px; }
    div.st-key-nav-main-bar button, div.st-key-nav-sub-bar button { border: 1px solid transparent !important; border-radius: 8px !important; background: transparent !important; min-height: 36px !important; padding: 5px 8px !important; font-size: 13.5px !important; font-weight: 700 !important; color: var(--nav-text) !important; border-bottom: 2.5px solid transparent !important; transition: all 0.18s ease; }
    div.st-key-nav-main-bar button p, div.st-key-nav-sub-bar button p { color: var(--nav-text) !important; font-size: 13.5px !important; font-weight: 700 !important; letter-spacing: 0.2px; }
    div.st-key-nav-main-bar button:hover, div.st-key-nav-sub-bar button:hover { color: var(--nav-hover-text) !important; background: var(--nav-hover-bg) !important; border: 1px solid var(--nav-hover-border) !important; }
    div.st-key-nav-main-bar button:hover p, div.st-key-nav-sub-bar button:hover p { color: var(--nav-hover-text) !important; font-weight: 700 !important; }
    div.st-key-nav-main-bar button[kind="primary"],
    div.st-key-nav-main-bar button[data-testid="stBaseButton-primary"],
    div.st-key-nav-sub-bar button[kind="primary"],
    div.st-key-nav-sub-bar button[data-testid="stBaseButton-primary"] { color: var(--nav-act-text) !important; font-weight: 800 !important; background: var(--nav-act-bg) !important; border: 1px solid var(--nav-act-border) !important; border-bottom: var(--tab-act-bottom-w) solid var(--nav-act-accent) !important; box-shadow: var(--nav-act-shadow) !important; text-shadow: var(--nav-act-text-shadow); }
    div.st-key-nav-main-bar button[kind="primary"] p,
    div.st-key-nav-main-bar button[data-testid="stBaseButton-primary"] p,
    div.st-key-nav-sub-bar button[kind="primary"] p,
    div.st-key-nav-sub-bar button[data-testid="stBaseButton-primary"] p { color: var(--nav-act-text) !important; font-weight: 800 !important; }
    /* Top-Right Compact Segmented Theme Switcher (System | Light | Dark) */
    div[class*="st-key-theme-pill-"] { display: flex !important; flex-direction: row !important; flex-wrap: nowrap !important; align-items: center !important; justify-content: flex-end !important; gap: 3px !important; width: fit-content !important; max-width: 100% !important; margin-left: auto !important; padding: 3px !important; border-radius: 9px !important; background: var(--pill-wrap-bg) !important; border: 1px solid var(--nav-border) !important; }
    div[class*="st-key-theme-pill-"] > div[data-testid="stElementContainer"],
    div[class*="st-key-theme-pill-"] > .element-container,
    div[class*="st-key-theme-pill-"] div[data-testid="stButton"] { width: auto !important; flex: 0 0 auto !important; margin: 0 !important; }
    div.st-key-nav-main-bar div[class*="st-key-theme-pill-"] button,
    div.st-key-nav-sub-bar div[class*="st-key-theme-pill-"] button,
    div[class*="st-key-theme-pill-"] button { width: auto !important; min-width: 0 !important; min-height: 28px !important; height: 28px !important; padding: 2px 7px !important; font-size: 11.5px !important; font-weight: 600 !important; border-radius: 6px !important; border: 1px solid transparent !important; border-bottom: 1px solid transparent !important; white-space: nowrap !important; line-height: 1.1 !important; color: var(--nav-text) !important; background: transparent !important; }
    div.st-key-nav-main-bar div[class*="st-key-theme-pill-"] button:hover,
    div.st-key-nav-sub-bar div[class*="st-key-theme-pill-"] button:hover,
    div[class*="st-key-theme-pill-"] button:hover { color: var(--nav-hover-text) !important; background: var(--nav-hover-bg) !important; }
    div.st-key-nav-main-bar div[class*="st-key-theme-pill-"] button[kind="primary"],
    div.st-key-nav-main-bar div[class*="st-key-theme-pill-"] button[data-testid="stBaseButton-primary"],
    div.st-key-nav-sub-bar div[class*="st-key-theme-pill-"] button[kind="primary"],
    div.st-key-nav-sub-bar div[class*="st-key-theme-pill-"] button[data-testid="stBaseButton-primary"],
    div[class*="st-key-theme-pill-"] button[kind="primary"],
    div[class*="st-key-theme-pill-"] button[data-testid="stBaseButton-primary"] { color: var(--nav-act-text) !important; font-weight: 700 !important; background: var(--nav-act-bg) !important; border: 1px solid var(--nav-act-border) !important; border-bottom: 2px solid var(--nav-act-accent) !important; box-shadow: var(--nav-act-shadow) !important; }
    div[class*="st-key-theme-pill-"] button[kind="primary"] p,
    div[class*="st-key-theme-pill-"] button[data-testid="stBaseButton-primary"] p { color: var(--nav-act-text) !important; }
    /* Native Freeze Panes + Uniform 100% Table Width */
    div[class*="st-key-scroll-body-main-"] { width: 100% !important; max-width: 100% !important; box-sizing: border-box !important; height: calc(100vh - 195px) !important; max-height: calc(100vh - 195px) !important; min-height: 300px !important; overflow-y: auto !important; overflow-x: hidden !important; padding: 8px 4px 56px 0 !important; scrollbar-gutter: stable; }
    div[class*="st-key-scroll-body-reports-"] { width: 100% !important; max-width: 100% !important; box-sizing: border-box !important; height: calc(100vh - 242px) !important; max-height: calc(100vh - 242px) !important; min-height: 300px !important; overflow-y: auto !important; overflow-x: hidden !important; padding: 8px 4px 64px 0 !important; scrollbar-gutter: stable; }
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
    div[class*="st-key-scroll-body-"] div[data-testid="stMarkdownContainer"] { width: 100% !important; max-width: 100% !important; min-width: 0 !important; box-sizing: border-box !important; }
    /* Compact Content-Fitted Action Rows, Buttons & Uploaders */
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"]:has(> div[data-testid="stButton"]),
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"]:has(> div[data-testid="stDownloadButton"]) { width: fit-content !important; max-width: 100% !important; }
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"] div[data-testid="stButton"] button,
    div[class*="st-key-scroll-body-"] > div[data-testid="stElementContainer"] div[data-testid="stDownloadButton"] button,
    div[class*="st-key-compact-row-"] div[data-testid="stButton"] button,
    div[class*="st-key-compact-row-"] div[data-testid="stDownloadButton"] button { width: auto !important; padding: 0.42rem 1.25rem !important; border-radius: 8px !important; font-weight: 600 !important; }
    div[class*="st-key-compact-row-"] { display: flex !important; flex-direction: row !important; flex-wrap: wrap !important; align-items: flex-end !important; gap: 14px !important; width: 100% !important; }
    div[class*="st-key-compact-row-"] > div[data-testid="stElementContainer"],
    div[class*="st-key-compact-row-"] > .element-container { width: auto !important; max-width: 100% !important; flex: 0 0 auto !important; }
    div[class*="st-key-compact-row-"] div[data-testid="stFileUploader"] { width: 360px !important; max-width: 100% !important; }
    div[class*="st-key-compact-row-"] div[data-testid="stFileUploader"] section { padding: 6px 12px !important; min-height: 38px !important; }
    div[class*="st-key-scroll-body-"] div[data-testid="stExpander"] div[data-testid="stFileUploader"] { max-width: 440px !important; }
    /* Content-Fitted Slicer Buttons & Header Row (Text Width + Slight Padding) */
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] { display: flex !important; flex-direction: row !important; flex-wrap: nowrap !important; align-items: center !important; gap: 8px !important; width: 100% !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] > div[data-testid="stElementContainer"]:has(div[data-testid="stMarkdown"]) { width: auto !important; flex: 1 1 auto !important; min-width: 0 !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] > div[data-testid="stElementContainer"]:has(div[data-testid="stButton"]) { width: auto !important; flex: 0 0 auto !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] .slicer-hdr { margin-bottom: 0 !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-flex-"] { display: flex !important; flex-direction: row !important; flex-wrap: wrap !important; align-items: center !important; gap: 6px !important; width: 100% !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-flex-"] > div[data-testid="stElementContainer"],
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-flex-"] > .element-container,
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-flex-"] div[data-testid="stButton"],
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] div[data-testid="stButton"] { width: auto !important; max-width: 100% !important; flex: 0 0 auto !important; }
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-flex-"] div[data-testid="stButton"] button,
    div[class*="st-key-scroll-body-"] div[class*="st-key-slicer-top-"] div[data-testid="stButton"] button { width: auto !important; min-width: 0 !important; padding: 0.28rem 0.78rem !important; min-height: 32px !important; border-radius: 7px !important; white-space: nowrap !important; font-size: 12.5px !important; }
    div[class*="st-key-slicer-flex-"] button[kind="secondary"], div[class*="st-key-slicer-flex-"] button[data-testid="stBaseButton-secondary"] { background-color: var(--slicer-chip-bg) !important; color: var(--slicer-chip-txt) !important; border-color: var(--slicer-chip-border) !important; }
    div[class*="st-key-slicer-flex-"] button[kind="secondary"]:hover, div[class*="st-key-slicer-flex-"] button[data-testid="stBaseButton-secondary"]:hover { background-color: var(--slicer-chip-hover) !important; border-color: var(--slicer-accent) !important; }
    div[class*="st-key-slicer-flex-"] button[kind="primary"], div[class*="st-key-slicer-flex-"] button[data-testid="stBaseButton-primary"] { background-color: var(--slicer-sel-bg) !important; color: var(--slicer-sel-txt) !important; border-color: var(--slicer-sel-border) !important; }
    div[class*="st-key-slicer-flex-"],
    div[class*="st-key-slicer-flex-"] button { user-select: none !important; -webkit-user-select: none !important; }
    body.slicer-drag-active,
    body.slicer-drag-active div[class*="st-key-slicer-flex-"] button { cursor: grabbing !important; user-select: none !important; -webkit-user-select: none !important; }
    div[class*="st-key-slicer-flex-"] button.slicer-drag-add { background-color: var(--app-btn-pri-bg) !important; color: var(--app-btn-pri-txt) !important; border-color: var(--app-accent) !important; box-shadow: 0 0 0 2px var(--app-accent) !important; }
    div[class*="st-key-slicer-flex-"] button.slicer-drag-add p { color: var(--app-btn-pri-txt) !important; }
    div[class*="st-key-slicer-flex-"] button.slicer-drag-rem { background-color: var(--app-btn-bg) !important; color: var(--app-btn-txt) !important; border: 1px dashed var(--app-btn-border) !important; opacity: 0.62 !important; box-shadow: none !important; }
    div[class*="st-key-slicer-flex-"] button.slicer-drag-rem p { color: var(--app-btn-txt) !important; }
    div.st-key-slicer-drag-bridge,
    div[data-testid="stElementContainer"]:has(div.st-key-slicer-drag-bridge) { position: fixed !important; top: 0 !important; left: 0 !important; width: 1px !important; height: 1px !important; min-height: 0 !important; margin: 0 !important; padding: 0 !important; opacity: 0 !important; overflow: hidden !important; pointer-events: none !important; z-index: -1 !important; }
    /* Balanced Single-Screen Admin Sidebar (Zero Overlap, Full Height Fit, No Scrollbar) */
    section[data-testid="stSidebar"] div[data-testid="stSidebarHeader"] { height: 2.15rem !important; min-height: 2.15rem !important; padding: 0.25rem 0.75rem 0 0.75rem !important; margin: 0 !important; }
    section[data-testid="stSidebar"] div[data-testid="stSidebarContent"] { overflow-y: auto !important; scrollbar-width: none !important; }
    section[data-testid="stSidebar"] div[data-testid="stSidebarContent"]::-webkit-scrollbar { width: 0 !important; height: 0 !important; display: none !important; }
    section[data-testid="stSidebar"] div[data-testid="stSidebarUserContent"] { padding: 0.2rem 0.85rem 0.65rem 0.85rem !important; }
    section[data-testid="stSidebar"] div[data-testid="stVerticalBlock"] { gap: 1.15rem !important; }
    section[data-testid="stSidebar"] div[data-testid="stElementContainer"] { margin: 0 !important; }
    section[data-testid="stSidebar"] div[data-testid="stMarkdownContainer"] { margin: 0 !important; padding: 0 !important; }
    section[data-testid="stSidebar"] div[data-testid="stMarkdownContainer"] p { margin: 0 !important; }
    section[data-testid="stSidebar"] hr { margin: 0.35rem 0 !important; border-color: var(--app-border) !important; }
    section[data-testid="stSidebar"] button { min-height: 34px !important; height: 34px !important; padding: 0.2rem 0.7rem !important; font-size: 12.5px !important; border-radius: 8px !important; }
    section[data-testid="stSidebar"] div[data-testid="stWidgetLabel"] { margin-bottom: 3px !important; min-height: 0 !important; }
    section[data-testid="stSidebar"] div[data-testid="stWidgetLabel"] p { font-size: 11.5px !important; line-height: 1.25 !important; color: var(--app-muted) !important; }
    section[data-testid="stSidebar"] div[data-baseweb="select"] > div,
    section[data-testid="stSidebar"] div[data-baseweb="input"] { min-height: 34px !important; height: 34px !important; font-size: 12.5px !important; }
    section[data-testid="stSidebar"] div[data-baseweb="input"] input { padding: 5px 10px !important; font-size: 12.5px !important; }
    section[data-testid="stSidebar"] div[data-testid="stCheckbox"] { margin-top: 2px !important; }
    section[data-testid="stSidebar"] div[data-testid="stCheckbox"] p { font-size: 12px !important; line-height: 1.3 !important; }
    section[data-testid="stSidebar"] div[data-testid="stAlert"] { padding: 6px 10px !important; }
    section[data-testid="stSidebar"] div[data-testid="stAlert"] p { font-size: 12px !important; line-height: 1.3 !important; }
    .sb-sec-title { display: block; font-size: 0.78rem; font-weight: 800; text-transform: uppercase; letter-spacing: 0.65px; color: #93c5fd !important; margin: 2px 0 0 0; padding: 0; line-height: 1.3; }
    .sb-pill { display: flex; align-items: center; gap: 6px; padding: 7px 10px; border-radius: 8px; font-size: 12px; font-weight: 600; line-height: 1.3; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; box-sizing: border-box; width: 100%; margin: 0; }
    .sb-pill-ok { background: #0f241c; border: 1px solid rgba(16, 185, 129, 0.50); color: #6ee7b7 !important; }
    .sb-pill-ok code { background: rgba(16, 185, 129, 0.14) !important; color: #a7f3d0 !important; border: none !important; padding: 1px 5px !important; font-size: 11.5px !important; }
    .sb-pill-warn { background: #29200e; border: 1px solid rgba(245, 158, 11, 0.50); color: #fde68a !important; white-space: normal; }
    .sb-pill-err { background: #26141c; border: 1px solid rgba(244, 63, 94, 0.52); color: #fda4af !important; white-space: normal; }
    .sb-stat-card { background: #0d1626; border: 1px solid var(--app-border); border-radius: 9px; padding: 10px 12px; width: 100%; box-sizing: border-box; margin: 0; }
    .sb-stat-row { display: flex; justify-content: space-between; align-items: center; gap: 6px; padding: 9px 0; border-bottom: 1px solid rgba(36, 50, 71, 0.60); font-size: 13.5px; line-height: 1.4; }
    .sb-stat-row:first-child { padding-top: 4px; }
    .sb-stat-row:last-child { border-bottom: none; padding-bottom: 4px; }
    .sb-stat-lbl { color: #94a3b8 !important; font-weight: 600; white-space: nowrap; }
    .sb-stat-val { color: #f1f5f9 !important; font-weight: 700; font-variant-numeric: tabular-nums; white-space: nowrap; }
    .sb-stat-sz { color: #64748b !important; font-weight: 600; font-size: 12px; }
    /* Dynamic Sidebar Admin Toggle Button (Emerald Unlocked -> Rose Lock on Hover) */
    section[data-testid="stSidebar"] div.st-key-btn_lock_admin button { background: linear-gradient(135deg, #0f2920 0%, #13382b 100%) !important; color: #6ee7b7 !important; border: 1.5px solid rgba(16, 185, 129, 0.60) !important; border-radius: 9px !important; font-weight: 700 !important; letter-spacing: 0.25px; box-shadow: 0 2px 10px rgba(16, 185, 129, 0.18) !important; transition: all 0.2s ease !important; }
    section[data-testid="stSidebar"] div.st-key-btn_lock_admin button p { color: #6ee7b7 !important; font-weight: 700 !important; }
    section[data-testid="stSidebar"] div.st-key-btn_lock_admin button:hover { background: linear-gradient(135deg, #2e1520 0%, #3d1b29 100%) !important; color: #fecdd3 !important; border-color: rgba(244, 63, 94, 0.78) !important; box-shadow: 0 2px 12px rgba(244, 63, 94, 0.28) !important; }
    section[data-testid="stSidebar"] div.st-key-btn_lock_admin button:hover p { color: #fecdd3 !important; }
    /* Admin Security Lock Card */
    div[class*="st-key-admin-lock-card-"] { background: var(--lock-bg) !important; border: 1px solid var(--lock-border) !important; border-radius: 12px !important; padding: 16px 20px !important; box-shadow: var(--lock-shadow) !important; }
    .admin-lock-hdr { font-size: 1.05rem; font-weight: 700; color: var(--lock-hdr); margin-bottom: 4px; }
    .admin-lock-sub { font-size: 0.82rem; color: var(--lock-sub); margin-bottom: 12px; }
    /* Always-Visible High-Contrast Scrollbars (Body + Horizontal Table Sliders) */
    div[class*="st-key-scroll-body-"]::-webkit-scrollbar { width: 8px; height: 8px; }
    div[class*="st-key-scroll-body-"]::-webkit-scrollbar-track { background: var(--scroll-track); }
    div[class*="st-key-scroll-body-"]::-webkit-scrollbar-thumb { background: var(--scroll-thumb); border-radius: 6px; border: 1px solid var(--scroll-track); }
    div[class*="st-key-scroll-body-"]::-webkit-scrollbar-thumb:hover { background: var(--scroll-thumb-hover); }
    .rpt-wrap::-webkit-scrollbar { width: 9px !important; height: 12px !important; -webkit-appearance: none; }
    .rpt-wrap::-webkit-scrollbar-track { background: var(--scroll-track) !important; border-top: 1px solid var(--scroll-border); }
    .rpt-wrap::-webkit-scrollbar-thumb { background: var(--scroll-thumb) !important; border-radius: 6px !important; border: 2px solid var(--scroll-track) !important; min-width: 44px; }
    .rpt-wrap::-webkit-scrollbar-thumb:hover { background: var(--scroll-thumb-hover) !important; }
    .rpt-wrap::-webkit-scrollbar-corner { background: var(--scroll-track) !important; }
    /* Slicers & Unified Report Tables (Clean White BI Light / Executive Dark) */
    .slicer-hdr { background: var(--slicer-bg); color: var(--slicer-txt); font-weight: 700; font-size: 13px; padding: 5px 10px; border-radius: 5px; border-left: 3px solid var(--slicer-accent); margin-bottom: 6px; letter-spacing: 0.3px; }
    .rpt-outer { display: block; width: 100% !important; max-width: 100% !important; box-sizing: border-box; border: 1px solid var(--rpt-outer-border); border-radius: 10px; overflow: hidden; background: var(--rpt-outer-bg); margin-bottom: 22px; box-shadow: var(--rpt-outer-shadow); }
    .rpt-title, .banner-row { display: block; width: 100% !important; max-width: 100% !important; box-sizing: border-box; font-weight: 800; text-align: center; border-radius: 10px; box-shadow: var(--rpt-outer-shadow); }
    .rpt-title { background: var(--rpt-title-bg); color: var(--rpt-title-txt); border: 1px solid var(--rpt-title-border); border-top: 3px solid var(--rpt-title-top); box-shadow: var(--rpt-shadow-soft); font-size: 17px; padding: 10px 16px; margin: 0 0 10px 0; letter-spacing: 0.4px; }
    .banner-row { background: var(--rpt-banner-bg); color: var(--rpt-banner-txt); border: 1px solid var(--rpt-banner-border); border-bottom: 2.5px solid var(--banner-accent-bottom); font-size: 18px; padding: 11px 16px; margin: 0 0 12px 0; letter-spacing: 0.45px; }
    .rpt-wrap { display: block; width: 100% !important; max-width: 100% !important; box-sizing: border-box; overflow-x: auto; background: var(--rpt-outer-bg); scrollbar-gutter: stable; scrollbar-width: auto; scrollbar-color: var(--scroll-thumb) var(--scroll-track); }
    .rpt-wrap.rpt-wrap-wide { overflow-x: scroll !important; overflow-y: auto !important; max-height: 68vh; }
    table.xl-rpt, table.xl-wide { border-collapse: separate; border-spacing: 0; color: var(--rpt-txt); font-variant-numeric: tabular-nums; }
    table.xl-rpt { font-size: 12.5px; width: 100% !important; min-width: 100% !important; }
    table.xl-wide { font-size: 12px; width: max-content; min-width: 100% !important; }
    table.xl-wide thead { position: sticky; top: 0; z-index: 6; }
    table.xl-rpt th, table.xl-rpt td,
    table.xl-wide th, table.xl-wide td { border-right: 1px solid var(--rpt-grid); border-bottom: 1px solid var(--rpt-grid); text-align: right; white-space: nowrap; }
    table.xl-rpt th, table.xl-rpt td { padding: 6.5px 11px; }
    table.xl-wide th, table.xl-wide td { padding: 5.5px 9px; }
    table.xl-rpt th, table.xl-wide th { background: var(--rpt-th-bg); color: var(--rpt-th-txt); text-align: center; font-weight: 700; }
    table.xl-rpt thead th { border-right: 1px solid var(--rpt-th-grid); border-bottom: 2px solid var(--rpt-th-bottom); }
    table.xl-wide thead tr:last-child th,
    table.xl-wide thead th[rowspan="2"] { border-bottom: 2px solid var(--rpt-grid-strong); }
    /* Sticky First Column — Data Cells */
    table.xl-rpt td:first-child,
    table.xl-wide td:first-child { position: sticky; left: 0; z-index: 4; text-align: left; font-weight: 700; color: var(--rpt-sticky-txt); background: var(--rpt-sticky-bg) !important; border-right: 2px solid var(--rpt-grid-strong); box-shadow: -4px 0 0 0 var(--rpt-sticky-bg), 2px 0 5px var(--rpt-sticky-shadow); }
    table.xl-rpt tbody tr:nth-child(even) td:first-child,
    table.xl-wide tbody tr:nth-child(even) td:first-child { background: var(--rpt-sticky-even-bg) !important; box-shadow: -4px 0 0 0 var(--rpt-sticky-even-bg), 2px 0 5px var(--rpt-sticky-shadow); }
    /* Standard Report Tables First Column Header (Stock Summary, Sold, Reval) */
    table.xl-rpt thead th:first-child { position: sticky; left: 0; z-index: 5; text-align: left; font-weight: 700; background: var(--rpt-sticky-hdr-bg) !important; color: var(--rpt-sticky-hdr-txt) !important; border-right: 2px solid var(--rpt-grid-strong); box-shadow: -4px 0 0 0 var(--rpt-sticky-hdr-bg), 2px 0 5px var(--rpt-sticky-shadow); }
    /* Top-Left Corner Dimension Header (Goods In-Out & Ledger) */
    table.xl-wide thead tr th.dim-corner,
    table.xl-wide thead tr th.dim-corner:first-child { position: sticky; left: 0; z-index: 9; text-align: center !important; vertical-align: middle !important; font-size: 14px !important; font-weight: 800 !important; letter-spacing: 0.45px; padding: 9px 16px !important; background: var(--rpt-corner-grad) !important; background-color: var(--rpt-corner-bg) !important; color: var(--rpt-corner-txt) !important; border-right: 2px solid var(--rpt-corner-border) !important; border-bottom: 2px solid var(--rpt-corner-border) !important; box-shadow: -4px 0 0 0 var(--rpt-corner-bg), 2px 0 6px var(--rpt-sticky-shadow) !important; }
    /* Distinct Executive Jewel-Tone Corner Backgrounds (Goods In-Out & Ledger) */
    table.xl-wide thead tr th.dim-corner.dim-c-month,
    table.xl-wide thead tr th.dim-corner.dim-c-month:first-child { background: linear-gradient(135deg, #1d4ed8 0%, #1e3a8a 60%, #172554 100%) !important; background-color: #1e3a8a !important; color: #f0f9ff !important; border-right: 2px solid #38bdf8 !important; border-bottom: 2px solid #38bdf8 !important; box-shadow: -4px 0 0 0 #1e3a8a, 2px 0 6px var(--rpt-sticky-shadow) !important; }
    table.xl-wide thead tr th.dim-corner.dim-c-handler,
    table.xl-wide thead tr th.dim-corner.dim-c-handler:first-child { background: linear-gradient(135deg, #047857 0%, #065f46 60%, #064e3b 100%) !important; background-color: #065f46 !important; color: #ecfdf5 !important; border-right: 2px solid #34d399 !important; border-bottom: 2px solid #34d399 !important; box-shadow: -4px 0 0 0 #065f46, 2px 0 6px var(--rpt-sticky-shadow) !important; }
    table.xl-wide thead tr th.dim-corner.dim-c-shape,
    table.xl-wide thead tr th.dim-corner.dim-c-shape:first-child { background: linear-gradient(135deg, #6d28d9 0%, #5b21b6 60%, #3b0764 100%) !important; background-color: #5b21b6 !important; color: #faf5ff !important; border-right: 2px solid #c084fc !important; border-bottom: 2px solid #c084fc !important; box-shadow: -4px 0 0 0 #5b21b6, 2px 0 6px var(--rpt-sticky-shadow) !important; }
    table.xl-wide thead tr th.dim-corner.dim-c-size,
    table.xl-wide thead tr th.dim-corner.dim-c-size:first-child { background: linear-gradient(135deg, #b45309 0%, #92400e 60%, #612907 100%) !important; background-color: #92400e !important; color: #fffbeb !important; border-right: 2px solid #fbbf24 !important; border-bottom: 2px solid #fbbf24 !important; box-shadow: -4px 0 0 0 #92400e, 2px 0 6px var(--rpt-sticky-shadow) !important; }
    table.xl-wide thead tr th.dim-corner.dim-c-color,
    table.xl-wide thead tr th.dim-corner.dim-c-color:first-child { background: linear-gradient(135deg, #be123c 0%, #9f1239 60%, #6b0d28 100%) !important; background-color: #9f1239 !important; color: #fff1f2 !important; border-right: 2px solid #fb7185 !important; border-bottom: 2px solid #fb7185 !important; box-shadow: -4px 0 0 0 #9f1239, 2px 0 6px var(--rpt-sticky-shadow) !important; }
    table.xl-wide thead tr th.dim-corner.dim-c-clarity,
    table.xl-wide thead tr th.dim-corner.dim-c-clarity:first-child { background: linear-gradient(135deg, #0e7490 0%, #155e75 60%, #0c4152 100%) !important; background-color: #155e75 !important; color: #ecfeff !important; border-right: 2px solid #22d3ee !important; border-bottom: 2px solid #22d3ee !important; box-shadow: -4px 0 0 0 #155e75, 2px 0 6px var(--rpt-sticky-shadow) !important; }
    table.xl-wide thead tr th.dim-corner.dim-c-cut,
    table.xl-wide thead tr th.dim-corner.dim-c-cut:first-child { background: linear-gradient(135deg, #a21caf 0%, #86198f 60%, #58105e 100%) !important; background-color: #86198f !important; color: #fdf4ff !important; border-right: 2px solid #e879f9 !important; border-bottom: 2px solid #e879f9 !important; box-shadow: -4px 0 0 0 #86198f, 2px 0 6px var(--rpt-sticky-shadow) !important; }
    table.xl-wide thead tr th.dim-corner.dim-c-fluo,
    table.xl-wide thead tr th.dim-corner.dim-c-fluo:first-child { background: linear-gradient(135deg, #4d7c0f 0%, #3f6212 60%, #273e0c 100%) !important; background-color: #3f6212 !important; color: #f7fee7 !important; border-right: 2px solid #a3e635 !important; border-bottom: 2px solid #a3e635 !important; box-shadow: -4px 0 0 0 #3f6212, 2px 0 6px var(--rpt-sticky-shadow) !important; }
    table.xl-wide thead tr th.dim-corner.dim-c-slicer,
    table.xl-wide thead tr th.dim-corner.dim-c-slicer:first-child { background: linear-gradient(135deg, #4338ca 0%, #3730a3 60%, #241f6e 100%) !important; background-color: #3730a3 !important; color: #eef2ff !important; border-right: 2px solid #818cf8 !important; border-bottom: 2px solid #818cf8 !important; box-shadow: -4px 0 0 0 #3730a3, 2px 0 6px var(--rpt-sticky-shadow) !important; }
    /* Zebra Rows + Subtle Column Group Tints + Crisp Hover */
    table.xl-rpt tbody tr:nth-child(odd) td,
    table.xl-wide tbody tr:nth-child(odd) td { background-color: var(--rpt-row-odd); }
    table.xl-rpt tbody tr:nth-child(even) td,
    table.xl-wide tbody tr:nth-child(even) td { background-color: var(--rpt-row-even); }
    table.xl-wide tbody tr td.c-plus { background-image: linear-gradient(var(--c-plus-bg), var(--c-plus-bg)); }
    table.xl-wide tbody tr td.c-minus { background-image: linear-gradient(var(--c-minus-bg), var(--c-minus-bg)); }
    table.xl-wide tbody tr td.c-curr,
    table.xl-wide tbody tr td.c-curr-tint { background-image: linear-gradient(var(--c-curr-bg), var(--c-curr-bg)); }
    table.xl-rpt tbody tr:hover td,
    table.xl-wide tbody tr:hover td { background-color: var(--rpt-row-hover) !important; background-image: none !important; }
    table.xl-rpt tbody tr:hover td:first-child,
    table.xl-wide tbody tr:hover td:first-child { background: var(--rpt-row-hover) !important; box-shadow: -4px 0 0 0 var(--rpt-row-hover), 2px 0 5px var(--rpt-sticky-shadow); }
    table.xl-rpt td.gt-col { background-color: var(--rpt-gt-col-bg) !important; font-weight: 700; }
    /* Group Header & Value Colours (Top Color Accent Line on Clean White in Light Mode) */
    .h-plus { background: var(--h-plus-bg) !important; color: var(--h-plus-txt) !important; border-top: 3px solid var(--h-plus-top) !important; }
    .h-plus2 { background: var(--h-plus2-bg) !important; color: var(--h-plus2-txt) !important; }
    .h-minus { background: var(--h-minus-bg) !important; color: var(--h-minus-txt) !important; border-top: 3px solid var(--h-minus-top) !important; }
    .h-minus2 { background: var(--h-minus2-bg) !important; color: var(--h-minus2-txt) !important; }
    .h-neu { background: var(--h-neu-bg) !important; color: var(--h-neu-txt) !important; border-top: 3px solid var(--h-neu-top) !important; }
    .h-neu2 { background: var(--h-neu2-bg) !important; color: var(--h-neu2-txt) !important; }
    .h-curr { background: var(--h-curr-bg) !important; color: var(--h-curr-txt) !important; border-top: 3px solid var(--h-curr-top) !important; }
    .h-curr2 { background: var(--h-curr2-bg) !important; color: var(--h-curr2-txt) !important; }
    .c-plus { color: var(--c-plus-txt) !important; font-weight: 600; }
    .c-minus, .val-neg { color: var(--c-minus-txt) !important; font-weight: 600; }
    .c-curr { color: var(--c-curr-txt) !important; font-weight: 600; }
    .c-profit, .val-pos { color: var(--c-profit-txt) !important; font-weight: 700; }
    .c-neu { color: var(--c-neu-txt) !important; font-weight: 500; }
    tr.gt-row td { background: var(--gt-bg) !important; background-image: none !important; color: var(--gt-txt) !important; font-weight: 700 !important; font-size: 12.5px; border-top: 2px solid var(--gt-border) !important; border-bottom: 2px solid var(--gt-border) !important; }
    table.xl-rpt tr.gt-row td:first-child,
    table.xl-wide tr.gt-row td:first-child { background: var(--gt-first-bg) !important; color: var(--gt-first-txt) !important; box-shadow: -4px 0 0 0 var(--gt-first-bg), 2px 0 5px var(--rpt-sticky-shadow); }
    tr.gt-row td.c-plus { color: var(--gt-plus-txt) !important; }
    tr.gt-row td.c-minus, tr.gt-row td.val-neg { color: var(--gt-minus-txt) !important; }
    tr.gt-row td.c-curr { color: var(--gt-curr-txt) !important; }
    tr.gt-row td.c-profit, tr.gt-row td.val-pos { color: var(--gt-profit-txt) !important; }
    tr.gt-row td.c-neu { color: var(--gt-neu-txt) !important; }
    /* Unified Larger Heading Typography Across All Tabs (Matched to Ledger) */
    div.banner-row,
    div.rpt-title { font-size: 28px !important; line-height: 1.3 !important; padding: 15px 20px !important; letter-spacing: 0.6px; }
    table.xl-wide thead tr:first-child th { font-size: 16px !important; font-weight: 800 !important; padding: 9px 12px !important; letter-spacing: 0.35px; }
    table.xl-wide thead tr:last-child th { font-size: 14px !important; font-weight: 700 !important; padding: 7px 10px !important; }
    table.xl-wide thead tr th.dim-corner,
    table.xl-wide thead tr th.dim-corner:first-child { font-size: 18px !important; font-weight: 800 !important; padding: 10px 18px !important; }
    table.xl-rpt thead th { font-size: 15px !important; font-weight: 800 !important; padding: 9px 12px !important; letter-spacing: 0.3px; }
"""


@lru_cache(maxsize=1)
def _build_theme_style_tag() -> str:
    root_css = f":root {{{_DARK_VARS}}}"
    raw_css = (
        "@import url('https://fonts.googleapis.com/css2?family=Questrial&display=swap');\n"
        + root_css
        + "\n"
        + _BASE_APP_CSS
    )
    # Strip CSS comments & collapse excess whitespace while keeping calc() operator spacing intact
    compact = re.sub(r"/\*.*?\*/", "", raw_css, flags=re.DOTALL)
    compact = re.sub(r"[ \t]*\n[ \t]*", " ", compact)
    compact = re.sub(r"\s{2,}", " ", compact)
    compact = re.sub(r"\s*([{};,])\s*", r"\1", compact)
    return f"<style>{compact.strip()}</style>"


st.markdown(_build_theme_style_tag(), unsafe_allow_html=True)

# ==============================================================================
# CONSTANTS & MASTER DEFINITIONS
# ==============================================================================
APP_CACHE_VER = "v26"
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
    "data_store/master_template.xlsx",
    "master_template.xlsx",
    "templates/master_template.xlsx",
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
CUT_GROUP_ORDER = ["3EX", "EX", "VG", "GD", "FR", "PR", "ID", "-"]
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
_CATEGORICAL_COLS = (
    "Handler", "Month", "Cl. Month", "Status", "Status Type",
    "Shape", "Shape Group", "Color", "Colour", "Clarity",
    "Cut", "Cut Group", "Cut_G", "Polish", "Symmetry", "Fluo",
    "Size", "Size Group", "Age Group", "Stock Status",
    "Table Black", "Side Black", "Tinge Status", "Milky", "Lab", "Out Month",
)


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
    out = df.assign(__ord=df[col].astype(str).map(ord_map).fillna(999))
    if secondary_col:
        out = out.sort_values(["__ord", secondary_col], ascending=[True, sec_asc])
    else:
        out = out.sort_values("__ord")
    return out.drop(columns="__ord").reset_index(drop=True)

# ==============================================================================
# ADMIN & SECRET-TOKEN VIEWER ACCESS GATE (AUTO-CLEARS URL PARAMS AFTER UNLOCK)
# ==============================================================================
APP_PUBLIC_BASE_URL = "https://all-handlers-report.streamlit.app"


def _get_admin_password() -> str:
    try:
        for key in ("ADMIN_PASSWORD", "APP_PASSWORD", "DATA_PASSWORD", "PASSWORD", "admin_password", "password"):
            val = st.secrets.get(key, "")
            if isinstance(val, (str, int, float)) and str(val).strip():
                return str(val).strip()
    except Exception:
        pass
    return ""


def _get_viewer_token() -> str:
    try:
        for key in ("VIEWER_TOKEN", "ACCESS_KEY", "REPORT_KEY", "VIEW_KEY", "SHARE_TOKEN", "viewer_token", "access_key"):
            val = st.secrets.get(key, "")
            if isinstance(val, (str, int, float)) and str(val).strip():
                return str(val).strip()
        for sec_name in ("access", "security"):
            sec = st.secrets.get(sec_name, None)
            if sec is not None and hasattr(sec, "get"):
                for key in ("viewer_token", "token", "key", "access_key"):
                    val = sec.get(key, "")
                    if isinstance(val, (str, int, float)) and str(val).strip():
                        return str(val).strip()
    except Exception:
        pass
    return ""


def _get_query_param_str(name: str) -> str:
    try:
        val = st.query_params.get(name, "")
        if isinstance(val, list):
            val = val[0] if val else ""
        return str(val).strip()
    except Exception:
        return ""


def _is_admin_url_requested() -> bool:
    return _get_query_param_str("admin").lower() in ("1", "true", "yes", "login")


def _clear_auth_query_params(keys=("admin", "key", "token", "k")):
    for k in keys:
        try:
            st.query_params.pop(k, None)
        except Exception:
            pass


def _exit_admin_url():
    _clear_auth_query_params(("admin",))


def is_admin_unlocked() -> bool:
    return bool(_get_admin_password()) and bool(st.session_state.get("admin_unlocked", False))


def _check_and_unlock_viewer() -> bool:
    secret_tok = _get_viewer_token()
    if not secret_tok:
        if any(_get_query_param_str(p) for p in ("key", "token", "k")):
            _clear_auth_query_params(("key", "token", "k"))
        return True
    if is_admin_unlocked() or bool(st.session_state.get("viewer_unlocked", False)):
        if any(_get_query_param_str(p) for p in ("key", "token", "k")):
            _clear_auth_query_params(("key", "token", "k"))
        return True
    url_tok = ""
    for p in ("key", "token", "k"):
        v = _get_query_param_str(p)
        if v:
            url_tok = v
            break
    if url_tok:
        _clear_auth_query_params(("key", "token", "k"))
        if hmac.compare_digest(url_tok, secret_tok):
            st.session_state["viewer_unlocked"] = True
            st.session_state.pop("viewer_token_err", None)
            return True
        st.session_state["viewer_token_err"] = True
    return False


def _lock_admin():
    st.session_state["admin_unlocked"] = False
    st.session_state["viewer_unlocked"] = True
    st.session_state["active_main_tab"] = MAIN_TABS[3]
    st.session_state["active_sub_tab"] = REPORT_SUB_TABS[0]
    _clear_auth_query_params()


def render_viewer_access_screen():
    secret_tok = _get_viewer_token()
    st.write("")
    _, mid, _ = st.columns([1.2, 1.6, 1.2])
    with mid:
        with st.container(border=True, key="admin-lock-card-viewer"):
            st.markdown(
                '<div class="admin-lock-hdr">🔒 Restricted Report Access</div>'
                '<div class="admin-lock-sub">Open this dashboard using your authorized secret link, or enter the Access Key below.</div>',
                unsafe_allow_html=True,
            )
            if st.session_state.pop("viewer_token_err", False):
                st.error("❌ Invalid or expired access link. Please check your secret link or enter the Access Key.")
            with st.form(key="viewer_access_form", clear_on_submit=True):
                entered_k = st.text_input(
                    "Access Key",
                    type="password",
                    placeholder="Enter secret access key...",
                    key="viewer_key_inp",
                )
                sub_k = st.form_submit_button(
                    "🔓 Open Report",
                    type="primary",
                    use_container_width=True,
                )
            if sub_k:
                if secret_tok and hmac.compare_digest(str(entered_k).strip(), secret_tok):
                    st.session_state["viewer_unlocked"] = True
                    _clear_auth_query_params(("key", "token", "k"))
                    st.rerun()
                else:
                    st.error("❌ Wrong access key! Fari try karo.")


def render_admin_login_screen():
    secret_pwd = _get_admin_password()
    if not secret_pwd:
        st.error("🔒 Admin Login unavailable: Streamlit Manage app → Secrets ma `ADMIN_PASSWORD` set karo.")
        st.button("← Back to Reports", key="btn_admin_back_nosec", on_click=_exit_admin_url)
        return

    st.write("")
    _, mid, _ = st.columns([1.2, 1.6, 1.2])
    with mid:
        with st.container(border=True, key="admin-lock-card-main"):
            st.markdown(
                '<div class="admin-lock-hdr">🔐 Admin Access Login</div>'
                '<div class="admin-lock-sub">Upload, Expense, Audit &amp; Pivot Export tabs unlock karva password nakho.</div>',
                unsafe_allow_html=True,
            )
            with st.form(key="admin_login_form", clear_on_submit=True):
                entered = st.text_input(
                    "Admin Password",
                    type="password",
                    placeholder="Enter admin password...",
                    key="admin_login_inp",
                )
                submitted = st.form_submit_button(
                    "🔓 Unlock Admin Panel",
                    type="primary",
                    use_container_width=True,
                )
            if submitted:
                if hmac.compare_digest(str(entered).strip(), secret_pwd):
                    st.session_state["admin_unlocked"] = True
                    st.session_state["viewer_unlocked"] = True
                    _clear_auth_query_params()
                    st.rerun()
                else:
                    st.error("❌ Wrong password! Fari try karo.")
            st.button(
                "← Back to Reports",
                key="btn_admin_back",
                use_container_width=True,
                on_click=_exit_admin_url,
            )


# ==============================================================================
# PERMANENT CLOUD DB AUTO-SYNC (PRIVATE GITHUB DATA REPO)
# ==============================================================================
def _clean_repo_slug(val) -> str:
    s = str(val or "").strip()
    s = re.sub(r"^https?://github\.com/", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\.git$", "", s, flags=re.IGNORECASE)
    return s.strip("/")


def _get_cloud_db_branch() -> str:
    try:
        gh_sec = st.secrets.get("github", None)
        if gh_sec is not None and hasattr(gh_sec, "get"):
            br = str(gh_sec.get("branch", "")).strip()
            if br:
                return br
        for k in ("GITHUB_BRANCH", "GITHUB_DATA_BRANCH", "BRANCH"):
            br = str(st.secrets.get(k, "")).strip()
            if br:
                return br
    except Exception:
        pass
    return ""


def _get_cloud_db_config():
    try:
        token = ""
        repo = ""
        # 1. Check top-level keys first
        for tk in ("GITHUB_TOKEN", "GH_TOKEN", "github_token"):
            v = str(st.secrets.get(tk, "")).strip()
            if v:
                token = v
                break
        for rk in ("GITHUB_DATA_REPO", "GITHUB_REPO", "GH_REPO", "github_data_repo", "github_repo"):
            v = _clean_repo_slug(st.secrets.get(rk, ""))
            if v:
                repo = v
                break
        # 2. Check [github] section (token / repo / branch)
        gh_sec = st.secrets.get("github", None)
        if gh_sec is not None and hasattr(gh_sec, "get"):
            if not token:
                for tk in ("token", "GITHUB_TOKEN", "pat", "access_token"):
                    v = str(gh_sec.get(tk, "")).strip()
                    if v:
                        token = v
                        break
            if not repo:
                for rk in ("repo", "data_repo", "GITHUB_DATA_REPO", "repository"):
                    v = _clean_repo_slug(gh_sec.get(rk, ""))
                    if v:
                        repo = v
                        break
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


def _gh_contents_url(repo: str, rel_path: str, with_ref: bool = True) -> str:
    url = f"https://api.github.com/repos/{repo}/contents/{urllib.parse.quote(rel_path, safe='/')}"
    if with_ref:
        br = _get_cloud_db_branch()
        if br:
            url += f"?ref={urllib.parse.quote(br, safe='')}"
    return url


def _gh_list_dir(token: str, repo: str, sub_dir: str = DATA_DIR) -> dict:
    url = _gh_contents_url(repo, sub_dir, with_ref=True)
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


def _gh_download_with_error(token: str, repo: str, rel_path: str, local_path: str, retries: int = 2) -> tuple:
    url = _gh_contents_url(repo, rel_path, with_ref=True)
    tmp_path = f"{local_path}.tmp"
    last_err = "Empty response"
    for attempt in range(max(1, retries)):
        try:
            req = urllib.request.Request(url, headers=_gh_headers(token, raw=True))
            with urllib.request.urlopen(req, timeout=45) as resp:
                raw = resp.read()
            if raw:
                os.makedirs(os.path.dirname(local_path) or ".", exist_ok=True)
                with open(tmp_path, "wb") as fp:
                    fp.write(raw)
                os.replace(tmp_path, local_path)
                return True, ""
            last_err = "Empty file received"
        except Exception as e:
            last_err = str(e)
            if os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass
        if attempt + 1 < retries:
            time.sleep(1.2)
    return False, last_err


def _gh_download(token: str, repo: str, rel_path: str, local_path: str) -> bool:
    ok, _ = _gh_download_with_error(token, repo, rel_path, local_path, retries=2)
    return ok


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
        br = _get_cloud_db_branch()
        if br:
            payload["branch"] = br
        if sha:
            payload["sha"] = sha
        url = _gh_contents_url(repo, rel_path, with_ref=False)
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


_CLOUD_SYNC_COOLDOWN_SEC = 60.0


@st.cache_resource(show_spinner=False)
def _get_cloud_boot_cache() -> dict:
    return {"connected": False, "pulled": [], "failed": [], "error": "", "complete": False, "last_try": 0.0, "key": ("", "")}


def hydrate_from_cloud_db_once(token: str, repo: str) -> dict:
    state = _get_cloud_boot_cache()
    if not token or not repo:
        return {"connected": False, "pulled": [], "failed": [], "error": "", "complete": False, "last_try": 0.0, "key": ("", "")}
    cur_key = (token, repo)
    now = time.monotonic()
    io_missing = not os.path.exists(IO_FILE)
    if state.get("key") == cur_key:
        if state.get("complete") and not io_missing:
            return state
        if not state.get("complete") and (now - float(state.get("last_try", 0.0))) < _CLOUD_SYNC_COOLDOWN_SEC:
            return state

    res = {"connected": False, "pulled": [], "failed": [], "error": "", "complete": False, "last_try": now, "key": cur_key}
    try:
        remote_map = _gh_list_dir(token, repo, DATA_DIR)
        res["connected"] = True
        dl_errors = []
        for fname in CLOUD_SYNC_FILES:
            lp = os.path.join(DATA_DIR, fname)
            if fname in remote_map and not os.path.exists(lp):
                ok_dl, err_dl = _gh_download_with_error(token, repo, f"{DATA_DIR}/{fname}", lp, retries=2)
                if ok_dl:
                    res["pulled"].append(fname)
                else:
                    res["failed"].append(fname)
                    dl_errors.append(f"{fname}: {err_dl}")
        if dl_errors:
            res["error"] = "; ".join(dl_errors)[:240]
        else:
            res["complete"] = True
    except Exception as e:
        res["error"] = str(e)[:240]
    state.clear()
    state.update(res)
    return state


def force_pull_all_from_cloud_db() -> tuple:
    token, repo = _get_cloud_db_config()
    if not token or not repo:
        return [], "Cloud DB secrets not configured"
    try:
        remote_map = _gh_list_dir(token, repo, DATA_DIR)
        pulled, dl_errors = [], []
        for f in CLOUD_SYNC_FILES:
            if f in remote_map:
                ok_dl, err_dl = _gh_download_with_error(token, repo, f"{DATA_DIR}/{f}", os.path.join(DATA_DIR, f), retries=2)
                if ok_dl:
                    pulled.append(f)
                else:
                    dl_errors.append(f"{f}: {err_dl}")
        _clear_all_data_caches()
        _fetch_remote_template_once.clear()
        _get_cloud_boot_cache().clear()
        if dl_errors:
            return pulled, "; ".join(dl_errors)[:240]
        return pulled, ""
    except Exception as e:
        return [], str(e)


_CLOUD_TOKEN, _CLOUD_REPO = _get_cloud_db_config()
_CLOUD_BOOT_STATUS = hydrate_from_cloud_db_once(_CLOUD_TOKEN, _CLOUD_REPO)


# ==============================================================================
# UI HELPERS: SLICERS, WEIGHT RANGE FILTER, FAST HTML TABLES & UPLOAD LOGS
# ==============================================================================
_SLICER_DRAG_JS = """<script>
(function () {
    const win = window.parent;
    const doc = win && win.document;
    if (!doc) return;

    if (typeof win.__slicerDragCleanup === "function") {
        try { win.__slicerDragCleanup(); } catch (e) {}
    }

    const FLEX_SEL = 'div[class*="st-key-slicer-flex-"]';
    const KEY_PREFIX = "st-key-slicer-flex-";
    let drag = null;
    let suppressClickUntil = 0;

    function getStateKey(flexEl) {
        if (!flexEl || !flexEl.classList) return "";
        for (const cls of flexEl.classList) {
            if (cls.startsWith(KEY_PREFIX)) {
                return cls.slice(KEY_PREFIX.length);
            }
        }
        return "";
    }

    function isBtnSelected(btn) {
        const k = (btn.getAttribute("kind") || "").toLowerCase();
        const t = (btn.getAttribute("data-testid") || "").toLowerCase();
        return k === "primary" || t.includes("primary");
    }

    function getBtnLabel(btn) {
        return (btn.innerText || btn.textContent || "").trim();
    }

    function applyPreview(btn, action) {
        btn.classList.remove("slicer-drag-add", "slicer-drag-rem");
        btn.classList.add(action === "add" ? "slicer-drag-add" : "slicer-drag-rem");
    }

    function clearPreviews(flexEl) {
        if (!flexEl) return;
        flexEl.querySelectorAll("button.slicer-drag-add, button.slicer-drag-rem").forEach((b) => {
            b.classList.remove("slicer-drag-add", "slicer-drag-rem");
        });
    }

    function buttonAtPoint(flexEl, x, y) {
        const el = doc.elementFromPoint(x, y);
        if (!el || !el.closest) return null;
        const btn = el.closest("button");
        return (btn && flexEl.contains(btn)) ? btn : null;
    }

    function touchButtonsAlongSegment(flexEl, x1, y1, x2, y2) {
        const dist = Math.hypot(x2 - x1, y2 - y1);
        const steps = Math.max(1, Math.min(20, Math.ceil(dist / 12)));
        const hit = [];
        for (let i = 1; i <= steps; i++) {
            const px = x1 + ((x2 - x1) * i) / steps;
            const py = y1 + ((y2 - y1) * i) / steps;
            const b = buttonAtPoint(flexEl, px, py);
            if (b && !hit.includes(b)) hit.push(b);
        }
        return hit;
    }

    function commitPayload(stateKey, values) {
        const inp = doc.querySelector('div.st-key-slicer-drag-bridge input');
        if (!inp) return false;
        const payload = JSON.stringify({ k: stateKey, v: values, t: Date.now() });
        try { inp.focus({ preventScroll: true }); } catch (e) {}
        const proto = win.HTMLInputElement && win.HTMLInputElement.prototype;
        const desc = proto ? Object.getOwnPropertyDescriptor(proto, "value") : null;
        if (desc && desc.set) {
            desc.set.call(inp, payload);
        } else {
            inp.value = payload;
        }
        inp.dispatchEvent(new win.Event("input", { bubbles: true }));
        win.setTimeout(() => {
            inp.dispatchEvent(new win.KeyboardEvent("keydown", {
                key: "Enter", code: "Enter", keyCode: 13, which: 13,
                bubbles: true, cancelable: true
            }));
            inp.dispatchEvent(new win.Event("change", { bubbles: true }));
            try { inp.blur(); } catch (e) {}
        }, 25);
        return true;
    }

    function onMouseDown(e) {
        if (e.button !== 0) return;
        const flexEl = e.target && e.target.closest && e.target.closest(FLEX_SEL);
        if (!flexEl) return;
        const stateKey = getStateKey(flexEl);
        if (!stateKey) return;
        const startBtn = e.target.closest("button");
        const insideBtn = (startBtn && flexEl.contains(startBtn)) ? startBtn : null;
        const action = insideBtn ? (isBtnSelected(insideBtn) ? "remove" : "add") : "add";
        const touched = new Set();
        if (insideBtn) touched.add(insideBtn);
        drag = {
            flexEl,
            stateKey,
            startBtn: insideBtn,
            action,
            touched,
            dragged: false,
            lastX: e.clientX,
            lastY: e.clientY,
        };
    }

    function onMouseMove(e) {
        if (!drag) return;
        if ((e.buttons & 1) === 0) {
            finishDrag();
            return;
        }
        const hits = touchButtonsAlongSegment(drag.flexEl, drag.lastX, drag.lastY, e.clientX, e.clientY);
        drag.lastX = e.clientX;
        drag.lastY = e.clientY;
        for (const b of hits) {
            if (b !== drag.startBtn) {
                if (!drag.dragged) {
                    drag.dragged = true;
                    doc.body.classList.add("slicer-drag-active");
                    if (drag.startBtn) applyPreview(drag.startBtn, drag.action);
                }
            }
            if (drag.dragged && !drag.touched.has(b)) {
                drag.touched.add(b);
                applyPreview(b, drag.action);
            } else if (drag.dragged) {
                applyPreview(b, drag.action);
            }
        }
    }

    function finishDrag() {
        if (!drag) return;
        const cur = drag;
        drag = null;
        doc.body.classList.remove("slicer-drag-active");
        if (!cur.dragged || cur.touched.size === 0) {
            clearPreviews(cur.flexEl);
            return;
        }
        suppressClickUntil = Date.now() + 260;
        const allBtns = Array.from(cur.flexEl.querySelectorAll("button"));
        const nextVals = [];
        for (const b of allBtns) {
            const lbl = getBtnLabel(b);
            if (!lbl) continue;
            const nowOn = cur.touched.has(b) ? (cur.action === "add") : isBtnSelected(b);
            if (nowOn) nextVals.push(lbl);
        }
        commitPayload(cur.stateKey, nextVals);
        win.setTimeout(() => clearPreviews(cur.flexEl), 1200);
    }

    function onDocClick(e) {
        if (Date.now() < suppressClickUntil) {
            const flexEl = e.target && e.target.closest && e.target.closest(FLEX_SEL);
            if (flexEl) {
                e.preventDefault();
                e.stopPropagation();
            }
        }
    }

    function onDragStart(e) {
        if (e.target && e.target.closest && e.target.closest(FLEX_SEL)) {
            e.preventDefault();
        }
    }

    doc.addEventListener("mousedown", onMouseDown, true);
    win.addEventListener("mousemove", onMouseMove, true);
    win.addEventListener("mouseup", finishDrag, true);
    doc.addEventListener("click", onDocClick, true);
    doc.addEventListener("dragstart", onDragStart, true);

    win.__slicerDragCleanup = function () {
        doc.removeEventListener("mousedown", onMouseDown, true);
        win.removeEventListener("mousemove", onMouseMove, true);
        win.removeEventListener("mouseup", finishDrag, true);
        doc.removeEventListener("click", onDocClick, true);
        doc.removeEventListener("dragstart", onDragStart, true);
        doc.body.classList.remove("slicer-drag-active");
    };
})();
</script>"""


def _apply_drag_slicer_payload():
    raw = str(st.session_state.get("__slicer_drag_payload", "")).strip()
    if not raw:
        return
    try:
        obj = json.loads(raw)
        sk = str(obj.get("k", "")).strip()
        vals = obj.get("v", [])
        if sk and isinstance(vals, list):
            st.session_state[sk] = [str(x) for x in vals if str(x).strip()]
    except Exception:
        pass


def _mount_slicer_drag_bridge():
    with st.container(key="slicer-drag-bridge"):
        st.text_input(
            "__slicer_drag_sync",
            key="__slicer_drag_payload",
            label_visibility="collapsed",
            on_change=_apply_drag_slicer_payload,
        )
        components.html(_SLICER_DRAG_JS, height=0, width=0)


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

    with st.container(border=True, key=f"slicer-card-{state_key}"):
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

    with st.container(border=True, key=f"weight-card-{state_prefix}"):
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


def render_kpi_strip(items: list, inline: bool = False) -> str:
    if inline:
        cls_wrap = "kpi-strip kpi-strip-inline"
    elif len(items) == 2:
        cls_wrap = "kpi-strip kpi-strip-2"
    else:
        cls_wrap = "kpi-strip"
    parts = [f'<div class="{cls_wrap}">']
    for item in items:
        label, value = item[0], item[1]
        variant = item[2] if len(item) > 2 else "neu"
        if variant not in ("pos", "neg", "blu", "neu"):
            variant = "neu"
        parts.append(
            f'<div class="kpi-chip kpi-chip-{variant}">'
            f'<div class="kpi-chip-lbl">{escape(str(label))}</div>'
            f'<div class="kpi-chip-val">{escape(str(value))}</div>'
            f'</div>'
        )
    parts.append("</div>")
    return "".join(parts)


def render_styled_report_table(
    df: pd.DataFrame,
    title: str,
    fmt_map: dict = None,
    signed_cols: set = None,
    highlight_total_col: bool = False,
    center_title: bool = False,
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

    hdr_cls = "banner-row" if center_title else "rpt-title"
    hdr_html = f'<div class="{hdr_cls}">{escape(title)}</div>' if title else ""
    html = [
        f'{hdr_html}<div class="rpt-outer">'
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


def _clean_str_series(series: pd.Series, upper: bool = False) -> pd.Series:
    # Categorical-safe conversion: never calls fillna("") directly on CategoricalDtype
    s = series.astype("object")
    s = s.where(pd.notna(s), "").astype(str).str.strip()
    if upper:
        s = s.str.upper()
        return s.mask(s.isin(["NAN", "NONE", "NULL"]), "")
    return s.mask(s.str.upper().isin(["NAN", "NONE", "NULL"]), "")


def _is_round_shape_series(df: pd.DataFrame) -> pd.Series:
    has_shp = "Shape" in df.columns
    has_shpg = "Shape Group" in df.columns
    if not has_shp and not has_shpg:
        return pd.Series(True, index=df.index)
    if has_shp:
        shp = _clean_str_series(df["Shape"], upper=True)
        is_rnd = shp.isin(["RBC", "ROUND"])
        if has_shpg:
            shpg = _clean_str_series(df["Shape Group"], upper=True)
            is_rnd = is_rnd | ((shp == "") & shpg.isin(["RBC", "ROUND"]))
        return is_rnd
    shpg = _clean_str_series(df["Shape Group"], upper=True)
    return shpg.isin(["RBC", "ROUND"])


def assign_cut_group(df: pd.DataFrame) -> pd.Series:
    cut = _clean_str_series(df["Cut"], upper=True) if "Cut" in df.columns else pd.Series("", index=df.index, dtype="object")
    pol = _clean_str_series(df["Polish"], upper=True) if "Polish" in df.columns else pd.Series("", index=df.index, dtype="object")
    sym = _clean_str_series(df["Symmetry"], upper=True) if "Symmetry" in df.columns else pd.Series("", index=df.index, dtype="object")
    is_rnd = _is_round_shape_series(df)
    vals = np.where(
        ~is_rnd,
        "-",
        np.where((cut == "EX") & (pol == "EX") & (sym == "EX"), "3EX", np.where(cut == "", "-", cut)),
    )
    return pd.Series(vals, index=df.index, dtype="object")


def _assign_code(series: pd.Series, codes: tuple, fallback: str) -> pd.Series:
    s = _clean_str_series(series, upper=True)
    res = pd.Series(fallback, index=series.index, dtype="object")
    for code in codes:
        res = res.mask(s.str.contains(code, regex=False), code)
    return res.mask(s == "", "")


def normalize_master_colors(df: pd.DataFrame, color_col: str = "Color") -> pd.DataFrame:
    if df.empty or color_col not in df.columns:
        return df
    out = df.copy()
    raw_c = _clean_str_series(out[color_col], upper=False)
    c = pd.Series(
        np.where(raw_c.str.upper().isin(["FANCY COLOR", "FANCY"]), "Fancy Color", raw_c),
        index=out.index,
        dtype="object",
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
        h_fancy = _clean_str_series(out["Handler"], upper=True).str.contains("FANCY COLOR", regex=False)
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


def _file_sig(path: str):
    try:
        st_info = os.stat(path)
        return (st_info.st_mtime, st_info.st_size)
    except OSError:
        return None


def _clear_all_data_caches():
    _cached_parquet.clear()
    for fn_name in (
        "_cached_master_meta",
        "_cached_sales_bundle",
        "_cached_ledger_html",
        "_cached_gio_static_html",
        "_cached_gio_filtered_html",
        "_cached_stock_summary_html",
        "_cached_reval_opts",
        "_cached_reval_html",
        "_cached_sold_search_result",
        "_cached_sold_breakdown_html",
        "_cached_total_pl_bundle",
        "_cached_audit_bundle",
        "_cached_snapshot_zip",
    ):
        fn = globals().get(fn_name)
        if fn is not None and hasattr(fn, "clear"):
            fn.clear()


@st.cache_resource(show_spinner=False)
def _cached_parquet(path: str, file_sig, norm_color: bool = False) -> pd.DataFrame:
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
    # Compress low-cardinality string columns to category for 60%+ lower RAM & faster groupby/isin
    n_rows = len(df)
    if n_rows >= 200:
        max_card = max(64, n_rows // 2)
        for col in _CATEGORICAL_COLS:
            if col in df.columns and not isinstance(df[col].dtype, pd.CategoricalDtype):
                if df[col].nunique(dropna=False) <= max_card:
                    df[col] = df[col].astype("category")
    return df


def _quarantine_corrupt_file(path: str):
    try:
        if os.path.exists(path):
            bad_path = f"{path}.corrupt_{int(time.time())}"
            os.replace(path, bad_path)
    except OSError:
        pass


def load_parquet(path: str, norm_color: bool = False) -> pd.DataFrame:
    sig = _file_sig(path)
    if sig is None:
        return pd.DataFrame()
    try:
        df = _cached_parquet(path, sig, norm_color)
        return df if isinstance(df, pd.DataFrame) else pd.DataFrame()
    except Exception:
        _cached_parquet.clear()
        _quarantine_corrupt_file(path)
        token, repo = _get_cloud_db_config()
        fname = os.path.basename(path)
        if token and repo and fname in CLOUD_SYNC_FILES:
            ok_dl, _ = _gh_download_with_error(token, repo, f"{DATA_DIR}/{fname}", path, retries=2)
            new_sig = _file_sig(path)
            if ok_dl and new_sig is not None:
                try:
                    df = _cached_parquet(path, new_sig, norm_color)
                    return df if isinstance(df, pd.DataFrame) else pd.DataFrame()
                except Exception:
                    _cached_parquet.clear()
                    _quarantine_corrupt_file(path)
        return pd.DataFrame()


@st.cache_data(show_spinner=False, max_entries=16)
def _read_local_file_bytes(path: str, file_sig) -> bytes:
    with open(path, "rb") as fp:
        return fp.read()


def save_parquet(df: pd.DataFrame, path: str, sync_cloud: bool = True) -> tuple:
    df_out = df.copy()
    for col in df_out.select_dtypes(include=["object", "string", "category"]).columns:
        df_out[col] = df_out[col].astype(str).replace({"nan": "", "None": ""})
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    tmp_path = f"{path}.tmp.{os.getpid()}"
    try:
        df_out.to_parquet(tmp_path, index=False, compression="lz4")
        # Quick read-back integrity check before replacing live file
        _chk = pd.read_parquet(tmp_path)
        if _chk is None:
            raise ValueError("Parquet read-back returned None")
        os.replace(tmp_path, path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
    _clear_all_data_caches()
    if sync_cloud and _CLOUD_TOKEN and _CLOUD_REPO:
        return cloud_db_push_file(path)
    return True, "Saved locally"


@st.cache_data(show_spinner=False, max_entries=2)
def _cached_snapshot_zip(all_sigs: tuple) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for fn in PARQUET_SNAPSHOT_FILES:
            fp = os.path.join(DATA_DIR, fn)
            if os.path.exists(fp):
                zf.write(fp, arcname=fn)
    return buf.getvalue()


def build_parquet_snapshot_zip() -> bytes:
    sigs = tuple(_file_sig(os.path.join(DATA_DIR, fn)) for fn in PARQUET_SNAPSHOT_FILES)
    return _cached_snapshot_zip(sigs)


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
    _clear_all_data_caches()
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


def _is_valid_xlsx(path: str) -> bool:
    try:
        if not path or not os.path.exists(path) or os.path.getsize(path) < 1024:
            return False
        with open(path, "rb") as fp:
            sig = fp.read(4)
        return sig == b"PK\x03\x04"
    except OSError:
        return False


def _hydrate_template_from_cloud_db() -> str:
    token, repo = _get_cloud_db_config()
    if not token or not repo:
        return ""
    for rel in (f"{DATA_DIR}/master_template.xlsx", "master_template.xlsx"):
        ok_dl, _ = _gh_download_with_error(token, repo, rel, TEMPLATE_FILE, retries=2)
        if ok_dl and _is_valid_xlsx(TEMPLATE_FILE):
            return TEMPLATE_FILE
    return ""


def find_master_template():
    for cand in ["master_template.xlsx"] + glob.glob("Surat Handlers*.xlsx") + [TEMPLATE_FILE]:
        if _is_valid_xlsx(cand):
            return cand
    cloud_tpl = _hydrate_template_from_cloud_db()
    if cloud_tpl:
        return cloud_tpl
    fetched = _fetch_remote_template_once()
    if fetched and _is_valid_xlsx(fetched):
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
        out[col] = _clean_str_series(out[col], upper=False) if col in out.columns else pd.Series("", index=out.index, dtype="object")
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


def _build_fluo_lookup(src_df: pd.DataFrame, target_ids: set) -> dict:
    if src_df is None or src_df.empty or not target_ids:
        return {}
    sid_col = _find_matching_col(src_df.columns, ["Stone ID", "Stone #", "Stone No"])
    fluo_col = _find_matching_col(src_df.columns, FLUO_ALIASES, is_fluo=True)
    if not sid_col or not fluo_col:
        return {}
    s_id = _clean_str_series(src_df[sid_col], upper=True)
    hit_mask = s_id.isin(target_ids)
    if not hit_mask.any():
        return {}
    s_fl = _clean_str_series(src_df.loc[hit_mask, fluo_col], upper=False)
    valid_mask = s_fl != ""
    if not valid_mask.any():
        return {}
    sub = pd.DataFrame({"__id": s_id.loc[hit_mask].loc[valid_mask], "__fl": s_fl.loc[valid_mask]})
    # Prefer real Fluo codes (NON/FNT/MED/STG/VST) over "-" when multiple rows exist
    sub["__real"] = (sub["__fl"] != "-").astype("int8")
    sub = sub.sort_values("__real", kind="mergesort").drop_duplicates("__id", keep="last")
    return dict(zip(sub["__id"], sub["__fl"]))


def enrich_reval_fluo(df_reval: pd.DataFrame, df_stock: pd.DataFrame = None, df_io: pd.DataFrame = None) -> pd.DataFrame:
    if df_reval is None or df_reval.empty:
        return df_reval
    sid_col = _find_matching_col(df_reval.columns, ["Stone ID", "Stone #", "Stone No"])
    if not sid_col:
        return df_reval

    out = df_reval.copy()
    existing_fluo_col = _find_matching_col(out.columns, FLUO_ALIASES, is_fluo=True)
    if existing_fluo_col is not None:
        cur_fl = _clean_str_series(out[existing_fluo_col], upper=False)
    else:
        cur_fl = pd.Series("", index=out.index, dtype="object")

    is_blank = cur_fl == ""
    is_dash = cur_fl == "-"
    need_mask = is_blank | is_dash
    if not need_mask.any():
        out["Fluo"] = cur_fl
        return out

    sid_norm = _clean_str_series(out[sid_col], upper=True)
    need_ids = set(sid_norm.loc[need_mask].unique()) - {""}

    # Check both Current Stock (priority) and Inward & Outward (fallback)
    stk_map = _build_fluo_lookup(df_stock, need_ids)
    # Any ID not found in Current Stock or only found as "-" gets checked in Inward & Outward too
    rem_ids = {k for k in need_ids if (k not in stk_map) or (stk_map.get(k) == "-")}
    io_map = _build_fluo_lookup(df_io, rem_ids) if rem_ids else {}

    combined_map = dict(io_map)
    for k, v in stk_map.items():
        if v != "-" or k not in combined_map:
            combined_map[k] = v

    if combined_map:
        mapped = _clean_str_series(sid_norm.map(combined_map), upper=False)
        # Fill blank rows with any found value; upgrade "-" rows only if lookup found a real value
        fill_blank = is_blank & (mapped != "")
        fill_dash = is_dash & (mapped != "") & (mapped != "-")
        cur_fl = cur_fl.mask(fill_blank | fill_dash, mapped)

    out["Fluo"] = cur_fl
    return out


def _build_cut_group_lookup(src_df: pd.DataFrame, target_ids: set) -> dict:
    if src_df is None or src_df.empty or not target_ids:
        return {}
    sid_col = _find_matching_col(src_df.columns, ["Stone ID", "Stone #", "Stone No"])
    if not sid_col:
        return {}
    s_id = _clean_str_series(src_df[sid_col], upper=True)
    hit_mask = s_id.isin(target_ids)
    if not hit_mask.any():
        return {}
    sub = src_df.loc[hit_mask]
    if all(c in sub.columns for c in ("Cut", "Polish", "Symmetry")):
        cg_s = assign_cut_group(sub)
    else:
        cg_col = _find_matching_col(sub.columns, ["Cut Group", "Cut_G", "Cut"])
        if not cg_col:
            return {}
        cg_s = _clean_str_series(sub[cg_col], upper=True)
        cg_s = pd.Series(np.where(~_is_round_shape_series(sub), "-", np.where(cg_s == "", "-", cg_s)), index=sub.index, dtype="object")
    cg_s = _clean_str_series(cg_s, upper=True)
    valid_mask = cg_s != ""
    if not valid_mask.any():
        return {}
    tmp = pd.DataFrame({"__id": s_id.loc[hit_mask].loc[valid_mask], "__cg": cg_s.loc[valid_mask]})
    # Priority: 3EX (2) > other real Cut grades (1) > "-" (0)
    tmp["__prio"] = np.where(tmp["__cg"] == "3EX", 2, np.where(tmp["__cg"] != "-", 1, 0)).astype("int8")
    tmp = tmp.sort_values("__prio", kind="mergesort").drop_duplicates("__id", keep="last")
    return dict(zip(tmp["__id"], tmp["__cg"]))


def enrich_reval_cut_g(df_reval: pd.DataFrame, df_stock: pd.DataFrame = None, df_io: pd.DataFrame = None) -> pd.DataFrame:
    if df_reval is None or df_reval.empty:
        return df_reval
    out = df_reval.copy()
    is_rnd = _is_round_shape_series(out)
    cut_raw = _clean_str_series(out["Cut"], upper=True) if "Cut" in out.columns else pd.Series("", index=out.index, dtype="object")

    # If Cut/Polish/Symmetry are all already present on Reval itself, compute directly
    if all(c in out.columns for c in ("Cut", "Polish", "Symmetry")):
        base_cg = assign_cut_group(out)
    elif "Cut_G" in out.columns:
        base_cg = _clean_str_series(out["Cut_G"], upper=True)
        base_cg = pd.Series(
            np.where(~is_rnd, "-", np.where(base_cg == "", np.where(cut_raw == "", "-", cut_raw), base_cg)),
            index=out.index,
            dtype="object",
        )
    else:
        base_cg = pd.Series(np.where(~is_rnd, "-", np.where(cut_raw == "", "-", cut_raw)), index=out.index, dtype="object")

    sid_col = _find_matching_col(out.columns, ["Stone ID", "Stone #", "Stone No"])
    if sid_col and is_rnd.any():
        sid_norm = _clean_str_series(out[sid_col], upper=True)
        # Look up Round stones in Stock (priority) and Inward & Outward (fallback) so EX+EX+EX -> 3EX
        need_mask = is_rnd & (base_cg != "3EX")
        if need_mask.any():
            need_ids = set(sid_norm.loc[need_mask].unique()) - {""}
            stk_map = _build_cut_group_lookup(df_stock, need_ids)
            rem_ids = {k for k in need_ids if (k not in stk_map) or (stk_map.get(k) in ("", "-"))}
            io_map = _build_cut_group_lookup(df_io, rem_ids) if rem_ids else {}

            combined_map = dict(io_map)
            for k, v in stk_map.items():
                if v not in ("", "-") or k not in combined_map:
                    combined_map[k] = v

            if combined_map:
                mapped = _clean_str_series(sid_norm.map(combined_map), upper=True)
                use_lkp = need_mask & (mapped != "") & (mapped != "-")
                base_cg = base_cg.mask(use_lkp, mapped)

    # Guarantee non-Round is ALWAYS "-" and no blanks remain
    out["Cut_G"] = np.where(~is_rnd, "-", np.where(_clean_str_series(base_cg, upper=True) == "", "-", base_cg))
    return out


def enrich_reval_attributes(df_reval: pd.DataFrame, df_stock: pd.DataFrame = None, df_io: pd.DataFrame = None) -> pd.DataFrame:
    if df_reval is None or df_reval.empty:
        return df_reval
    out = enrich_reval_fluo(df_reval, df_stock=df_stock, df_io=df_io)
    return enrich_reval_cut_g(out, df_stock=df_stock, df_io=df_io)


def parse_revaluation(file, month_label: str, df_stock: pd.DataFrame = None, df_io: pd.DataFrame = None) -> pd.DataFrame:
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
    df = enrich_reval_attributes(df, df_stock=df_stock, df_io=df_io)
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
    t_up = _clean_str_series(out["Tinge"], upper=True)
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
    if replace_matching and keys:
        if len(keys) == 1:
            k = keys[0]
            new_vals = set(new_df[k].astype(str).unique())
            existing_df = existing_df.loc[~existing_df[k].astype(str).isin(new_vals)]
        else:
            ex_mi = pd.MultiIndex.from_arrays([existing_df[k].astype(str) for k in keys])
            nw_mi = pd.MultiIndex.from_arrays([new_df[k].astype(str) for k in keys]).unique()
            existing_df = existing_df.loc[~ex_mi.isin(nw_mi)]
    return pd.concat([existing_df, new_df], ignore_index=True)


# ==============================================================================
# MULTI-MONTH LEDGER, GOODS IN-OUT, STOCK SUMMARY & SOLD ENGINES (VECTORIZED)
# ==============================================================================
def get_active_ordered_months(df_io, df_reval, df_wl, df_manual) -> list:
    if df_io.empty or "Month" not in df_io.columns:
        return []
    ordered_all = order_values(df_io["Month"].unique(), MONTHS_LIST)
    ordered_set = set(ordered_all)
    active_set = set()
    if "Status" in df_io.columns:
        st_s = df_io["Status"].astype(str).str.strip()
        non_op = df_io.loc[st_s != "Opening", "Month"]
        active_set.update(non_op.dropna().astype(str).unique())
        if "Cl. Month" in df_io.columns:
            cl_m = df_io.loc[st_s == "Opening", "Cl. Month"].dropna().astype(str).unique()
            active_set.update(m for m in cl_m if m in ordered_set)
    for extra in (df_reval, df_wl):
        if extra is not None and not extra.empty and "Month" in extra.columns:
            active_set.update(extra["Month"].dropna().astype(str).unique())
    if df_manual is not None and not df_manual.empty and "Month" in df_manual.columns:
        nz = df_manual[(df_manual["Expense ($)"].abs() > 0) | (df_manual["Interest ($)"].abs() > 0)]
        active_set.update(nz["Month"].dropna().astype(str).unique())
    return [m for m in ordered_all if m in active_set] or ordered_all


def _precompute_ledger_maps(df_io, df_reval, df_wl, df_manual, df_stock=None):
    # Single-pass grouped aggregations across all months (avoids N*3 scans of df_io)
    io_agg = {}
    if df_io is not None and not df_io.empty:
        g_io = df_io.groupby(["Month", "Handler", "Status"], sort=False, observed=True)[
            ["Pcs", "Weight", "Cost Amount $", "Sale/Sold Amount $"]
        ].sum()
        for (m, h, st_k), row in zip(g_io.index, g_io.itertuples(index=False, name=None)):
            io_agg[(str(m), str(h), str(st_k))] = row

    cl_op_cost, cl_op_wt = {}, {}
    if df_io is not None and not df_io.empty:
        op_mask = df_io["Status"] == "Opening"
        if op_mask.any():
            g_cl = df_io.loc[op_mask].groupby(["Cl. Month", "Handler"], sort=False, observed=True)[
                ["Cost Amount $", "Weight"]
            ].sum()
            for (cm, h), (ca, wt) in zip(g_cl.index, g_cl.itertuples(index=False, name=None)):
                k = (str(cm), str(h))
                cl_op_cost[k] = float(ca)
                cl_op_wt[k] = float(wt)

    stk_cost_by_m, stk_wt_by_m = {}, {}
    if df_stock is not None and not df_stock.empty and "Handler" in df_stock.columns:
        ac = next((c for c in ["Cost Amount $", "Cost Amount$", "Cost Amt$", "Amount $"] if c in df_stock.columns), None)
        wc = next((c for c in ["Weight", "Cts", "WT", "Carat"] if c in df_stock.columns), None)
        has_m = "Month" in df_stock.columns
        grp_cols = ["Month", "Handler"] if has_m else ["Handler"]
        if ac:
            s_a = df_stock[ac] if pd.api.types.is_numeric_dtype(df_stock[ac]) else clean_numeric(df_stock[ac])
            g_sa = s_a.groupby([df_stock[c] for c in grp_cols], sort=False, observed=True).sum()
            for idx_k, v in g_sa.items():
                fv = float(v)
                if fv != 0.0:
                    mk, hk = (str(idx_k[0]), str(idx_k[1])) if has_m else ("__ALL__", str(idx_k))
                    stk_cost_by_m.setdefault(mk, {})[hk] = fv
        if wc:
            s_w = df_stock[wc] if pd.api.types.is_numeric_dtype(df_stock[wc]) else clean_numeric(df_stock[wc])
            g_sw = s_w.groupby([df_stock[c] for c in grp_cols], sort=False, observed=True).sum()
            for idx_k, v in g_sw.items():
                mk, hk = (str(idx_k[0]), str(idx_k[1])) if has_m else ("__ALL__", str(idx_k))
                stk_wt_by_m.setdefault(mk, {})[hk] = float(v)

    rev_by_mh = {}
    if df_reval is not None and not df_reval.empty and "PL Amount$" in df_reval.columns:
        g_rv = df_reval.groupby(["Month", "Handler"], sort=False, observed=True)["PL Amount$"].sum()
        rev_by_mh = {(str(m), str(h)): float(v) for (m, h), v in g_rv.items()}

    wl_by_mh = {}
    if df_wl is not None and not df_wl.empty and "Loss Cts." in df_wl.columns:
        g_wl = df_wl.groupby(["Month", "Handler"], sort=False, observed=True)["Loss Cts."].sum()
        wl_by_mh = {(str(m), str(h)): float(v) for (m, h), v in g_wl.items()}

    exp_by_mh, int_by_mh = {}, {}
    if df_manual is not None and not df_manual.empty:
        for r in df_manual[["Month", "Handler", "Expense ($)", "Interest ($)"]].itertuples(index=False, name=None):
            k = (str(r[0]), str(r[1]))
            exp_by_mh[k] = float(r[2])
            int_by_mh[k] = float(r[3])

    return io_agg, cl_op_cost, cl_op_wt, stk_cost_by_m, stk_wt_by_m, rev_by_mh, wl_by_mh, exp_by_mh, int_by_mh


def _build_ledger_month_from_maps(maps, month_label: str, handlers_order: list) -> pd.DataFrame:
    io_agg, cl_op_cost, cl_op_wt, stk_cost_by_m, stk_wt_by_m, rev_by_mh, wl_by_mh, exp_by_mh, int_by_mh = maps
    m = str(month_label)
    cl_cost_map = {h: cl_op_cost[(m, h)] for h in handlers_order if (m, h) in cl_op_cost}
    cl_wt_map = {h: cl_op_wt[(m, h)] for h in handlers_order if (m, h) in cl_op_wt}

    # Explicit Closing rows override Opening(Cl.Month) where non-zero
    for h in handlers_order:
        rec = io_agg.get((m, h, "Closing"))
        if rec is not None:
            if float(rec[2]) != 0.0:
                cl_cost_map[h] = float(rec[2])
            if float(rec[1]) != 0.0:
                cl_wt_map[h] = float(rec[1])

    if not cl_cost_map:
        if m in stk_cost_by_m:
            cl_cost_map = dict(stk_cost_by_m[m])
            cl_wt_map = dict(stk_wt_by_m.get(m, {}))
        elif "__ALL__" in stk_cost_by_m:
            cl_cost_map = dict(stk_cost_by_m["__ALL__"])
            cl_wt_map = dict(stk_wt_by_m.get("__ALL__", {}))

    _ZERO4 = (0.0, 0.0, 0.0, 0.0)
    rows = []
    for h in handlers_order:
        op_p, op_w, op_a, _ = io_agg.get((m, h, "Opening"), _ZERO4)
        pu_p, pu_w, pu_a, _ = io_agg.get((m, h, "Purchase"), _ZERO4)
        in_p, in_w, in_a, _ = io_agg.get((m, h, "New Inward"), _ZERO4)
        tp_p, tp_w, tp_a, _ = io_agg.get((m, h, "Transfer (+)"), _ZERO4)
        sa_p, sa_w, _, sa_a = io_agg.get((m, h, "Sales Invoice"), _ZERO4)
        tm_p, tm_w, _, tm_a = io_agg.get((m, h, "Transfer (-)"), _ZERO4)
        wl_w = wl_by_mh.get((m, h), 0.0)
        exp_a = exp_by_mh.get((m, h), 0.0)
        int_a = int_by_mh.get((m, h), 0.0)
        rev_a = rev_by_mh.get((m, h), 0.0)

        ce_p = op_p + pu_p + in_p + tp_p - sa_p - tm_p
        ce_w = op_w + pu_w + in_w + tp_w - sa_w - tm_w - wl_w
        ce_a = op_a + pu_a + in_a + tp_a - sa_a - tm_a - exp_a + int_a
        cc_a = cl_cost_map.get(h, 0.0)
        cc_w = cl_wt_map.get(h, ce_w)
        pl_a = (cc_a - ce_a) if cc_a > 0 else 0.0
        inflow_a = op_a + pu_a + in_a + tp_a

        rows.append({
            "Handler": h,
            "op_p": float(op_p), "op_w": float(op_w), "op_r": op_a / op_w if op_w else 0.0, "op_a": float(op_a),
            "pu_p": float(pu_p), "pu_w": float(pu_w), "pu_r": pu_a / pu_w if pu_w else 0.0, "pu_a": float(pu_a),
            "in_p": float(in_p), "in_w": float(in_w), "in_r": in_a / in_w if in_w else 0.0, "in_a": float(in_a),
            "tp_p": float(tp_p), "tp_w": float(tp_w), "tp_r": tp_a / tp_w if tp_w else 0.0, "tp_a": float(tp_a),
            "sa_p": float(sa_p), "sa_w": float(sa_w), "sa_r": sa_a / sa_w if sa_w else 0.0, "sa_a": float(sa_a),
            "tm_p": float(tm_p), "tm_w": float(tm_w), "tm_r": tm_a / tm_w if tm_w else 0.0, "tm_a": float(tm_a),
            "wl_w": wl_w, "exp_a": exp_a, "int_a": int_a, "rev_a": rev_a,
            "ce_p": float(ce_p), "ce_w": float(ce_w), "ce_r": ce_a / ce_w if ce_w else 0.0, "ce_a": float(ce_a),
            "cc_r": cc_a / cc_w if cc_w else 0.0, "cc_a": cc_a,
            "pl_a": pl_a,
            "pl_pct": (pl_a / cc_a * 100.0) if cc_a else 0.0,
            "sale_pct": ((sa_a + tm_a) / inflow_a * 100.0) if inflow_a else 0.0,
        })
    return _append_ledger_total(pd.DataFrame(rows))


def build_ledger_table(df_io, df_reval, df_wl, df_manual, month_label, handlers_order, df_stock=None):
    maps = _precompute_ledger_maps(df_io, df_reval, df_wl, df_manual, df_stock=df_stock)
    return _build_ledger_month_from_maps(maps, month_label, handlers_order)


def _append_ledger_total(df_res: pd.DataFrame, total_label: str = "Total") -> pd.DataFrame:
    tot = {"Handler": total_label, **{c: df_res[c].sum() for c in LEDGER_SUM_COLS}}
    for pfx in ("op", "pu", "in", "tp", "sa", "tm", "ce"):
        tot[f"{pfx}_r"] = tot[f"{pfx}_a"] / tot[f"{pfx}_w"] if tot[f"{pfx}_w"] else 0.0
    tot["cc_r"] = tot["cc_a"] / tot["ce_w"] if tot["ce_w"] else 0.0
    tot["pl_pct"] = (tot["pl_a"] / tot["cc_a"] * 100.0) if tot["cc_a"] else 0.0
    inflow = tot["op_a"] + tot["pu_a"] + tot["in_a"] + tot["tp_a"]
    tot["sale_pct"] = ((tot["sa_a"] + tot["tm_a"]) / inflow * 100.0) if inflow else 0.0
    return pd.concat([df_res, pd.DataFrame([tot])], ignore_index=True)


LEDGER_FLOW_COLS = [
    "pu_p", "pu_w", "pu_a", "in_p", "in_w", "in_a", "tp_p", "tp_w", "tp_a",
    "sa_p", "sa_w", "sa_a", "tm_p", "tm_w", "tm_a",
    "wl_w", "exp_a", "int_a", "rev_a",
]


def build_all_months_ledgers(df_io, df_reval, df_wl, df_manual, handlers_order, ordered_months, df_stock=None):
    maps = _precompute_ledger_maps(df_io, df_reval, df_wl, df_manual, df_stock=df_stock)
    per_month_dfs = {
        m: _build_ledger_month_from_maps(maps, m, handlers_order)
        for m in ordered_months
    }
    first_m_lbl = ordered_months[0]
    latest_cl_m = ordered_months[-1]
    for m_cand in reversed(ordered_months):
        if float(per_month_dfs[m_cand].iloc[-1]["cc_a"]) > 0.0:
            latest_cl_m = m_cand
            break

    # All Handlers (YTD): Opening FIXED to first month of the year, Flows summed, Closing Current from latest closing month
    all_rows = pd.concat([df[df["Handler"] != "Total"] for df in per_month_dfs.values()], ignore_index=True)
    grp_h = all_rows.groupby("Handler", as_index=False, sort=False, observed=True)[LEDGER_FLOW_COLS].sum()
    grp_h = sort_by_order(grp_h, "Handler", handlers_order)

    first_h = per_month_dfs[first_m_lbl]
    first_h = first_h[first_h["Handler"] != "Total"].set_index("Handler")
    latest_h = per_month_dfs[latest_cl_m]
    latest_h = latest_h[latest_h["Handler"] != "Total"].set_index("Handler")

    for col in ("op_p", "op_w", "op_a"):
        grp_h[col] = grp_h["Handler"].map(first_h[col]).fillna(0.0).astype(float)
    grp_h["cc_a"] = grp_h["Handler"].map(latest_h["cc_a"]).fillna(0.0).astype(float)

    grp_h["ce_p"] = grp_h["op_p"] + grp_h["pu_p"] + grp_h["in_p"] + grp_h["tp_p"] - grp_h["sa_p"] - grp_h["tm_p"]
    grp_h["ce_w"] = grp_h["op_w"] + grp_h["pu_w"] + grp_h["in_w"] + grp_h["tp_w"] - grp_h["sa_w"] - grp_h["tm_w"] - grp_h["wl_w"]
    grp_h["ce_a"] = grp_h["op_a"] + grp_h["pu_a"] + grp_h["in_a"] + grp_h["tp_a"] - grp_h["sa_a"] - grp_h["tm_a"] - grp_h["exp_a"] + grp_h["int_a"]
    grp_h["pl_a"] = np.where(grp_h["cc_a"] > 0, grp_h["cc_a"] - grp_h["ce_a"], 0.0)

    for pfx in ("op", "pu", "in", "tp", "sa", "tm", "ce"):
        grp_h[f"{pfx}_r"] = np.where(grp_h[f"{pfx}_w"] > 0, grp_h[f"{pfx}_a"] / grp_h[f"{pfx}_w"], 0.0)
    grp_h["cc_r"] = np.where(grp_h["ce_w"] > 0, grp_h["cc_a"] / grp_h["ce_w"], 0.0)
    grp_h["pl_pct"] = np.where(grp_h["cc_a"] > 0, grp_h["pl_a"] / grp_h["cc_a"] * 100.0, 0.0)
    inflow_h = grp_h["op_a"] + grp_h["pu_a"] + grp_h["in_a"] + grp_h["tp_a"]
    grp_h["sale_pct"] = np.where(inflow_h > 0, (grp_h["sa_a"] + grp_h["tm_a"]) / inflow_h * 100.0, 0.0)
    df_all_h = _append_ledger_total(grp_h)

    # All Months: Each row is that month's Total; bottom Total row keeps first-month Opening fixed & latest month Closing
    m_rows = [{**per_month_dfs[m].iloc[-1].to_dict(), "Handler": m} for m in ordered_months]
    df_m_body = pd.DataFrame(m_rows)
    tot_m = {"Handler": "Total"}
    for col in ("op_p", "op_w", "op_a"):
        tot_m[col] = float(df_m_body.iloc[0][col])
    for col in LEDGER_FLOW_COLS:
        tot_m[col] = float(df_m_body[col].sum())
    tot_m["ce_p"] = tot_m["op_p"] + tot_m["pu_p"] + tot_m["in_p"] + tot_m["tp_p"] - tot_m["sa_p"] - tot_m["tm_p"]
    tot_m["ce_w"] = tot_m["op_w"] + tot_m["pu_w"] + tot_m["in_w"] + tot_m["tp_w"] - tot_m["sa_w"] - tot_m["tm_w"] - tot_m["wl_w"]
    tot_m["ce_a"] = tot_m["op_a"] + tot_m["pu_a"] + tot_m["in_a"] + tot_m["tp_a"] - tot_m["sa_a"] - tot_m["tm_a"] - tot_m["exp_a"] + tot_m["int_a"]
    tot_m["cc_a"] = float(per_month_dfs[latest_cl_m].iloc[-1]["cc_a"])
    tot_m["pl_a"] = (tot_m["cc_a"] - tot_m["ce_a"]) if tot_m["cc_a"] > 0 else 0.0
    for pfx in ("op", "pu", "in", "tp", "sa", "tm", "ce"):
        tot_m[f"{pfx}_r"] = tot_m[f"{pfx}_a"] / tot_m[f"{pfx}_w"] if tot_m[f"{pfx}_w"] else 0.0
    tot_m["cc_r"] = tot_m["cc_a"] / tot_m["ce_w"] if tot_m["ce_w"] else 0.0
    tot_m["pl_pct"] = (tot_m["pl_a"] / tot_m["cc_a"] * 100.0) if tot_m["cc_a"] else 0.0
    inflow_m = tot_m["op_a"] + tot_m["pu_a"] + tot_m["in_a"] + tot_m["tp_a"]
    tot_m["sale_pct"] = ((tot_m["sa_a"] + tot_m["tm_a"]) / inflow_m * 100.0) if inflow_m else 0.0
    df_all_m = pd.concat([df_m_body, pd.DataFrame([tot_m])], ignore_index=True)

    return per_month_dfs, df_all_h, df_all_m


def render_excel_ledger_html(df_led: pd.DataFrame, block_title: str, banner_text: str = None) -> str:
    fi = lambda v: f"{v:,.0f}"
    fw = lambda v: f"{v:,.2f}"
    fc = lambda v: f"$ {v:,.2f}" if abs(v) > 0.004 else "$ -"
    fr = lambda v: f"$ {v:,.2f}" if abs(v) > 0.004 else ""
    fp = lambda v: f"{v:,.2f}%"
    sc = lambda v: "c-profit" if v > 0.004 else ("c-minus" if v < -0.004 else "c-neu")

    _led_cycle = ("dim-c-month", "dim-c-clarity", "dim-c-shape", "dim-c-color", "dim-c-cut", "dim-c-fluo", "dim-c-slicer")
    if block_title == "All Handlers":
        _led_cls = "dim-c-handler"
    elif block_title == "All Months":
        _led_cls = "dim-c-size"
    elif block_title in MONTHS_LIST:
        _led_cls = _led_cycle[MONTHS_LIST.index(block_title) % len(_led_cycle)]
    else:
        _led_cls = "dim-c-month"

    html = []
    if banner_text:
        html.append(f'<div class="banner-row banner-ledger" style="font-size:28px !important;padding:15px 20px !important;line-height:1.3 !important;">{escape(banner_text)}</div>')
    html.append(
        f'<div class="rpt-outer"><div class="rpt-wrap rpt-wrap-wide"><table class="xl-wide xl-ledger"><thead><tr><th rowspan="2" class="dim-corner {_led_cls}">{escape(block_title)}</th>'
        '<th class="h-plus" colspan="4">Opening (+)</th><th class="h-plus" colspan="4">Purchase (+)</th>'
        '<th class="h-plus" colspan="4">New Inward (+)</th><th class="h-plus" colspan="4">Transfer (+)</th>'
        '<th class="h-minus" colspan="4">Sales Invoice (-)</th><th class="h-minus" colspan="4">Transfer (-)</th>'
        '<th class="h-minus">Weight Loss (-)</th><th class="h-minus">Expense (-)</th><th class="h-plus">Interest (+)</th>'
        '<th class="h-neu">Stock Revaluation (+/-)</th><th class="h-neu" colspan="4">Closing (Effective)</th>'
        '<th class="h-curr" colspan="2">Closing (Current)</th><th class="h-neu" colspan="2">Actual P/L</th><th class="h-neu">Sale %</th></tr>'
        '<tr>'
        + '<th class="h-plus2">Pcs</th><th class="h-plus2">Weight</th><th class="h-plus2">$/Cts</th><th class="h-plus2">Amount $</th>' * 4
        + '<th class="h-minus2">Pcs</th><th class="h-minus2">Weight</th><th class="h-minus2">$/Cts</th><th class="h-minus2">Amount $</th>' * 2
        + '<th class="h-minus2">Cts</th><th class="h-minus2">Amount $</th><th class="h-plus2">Amount $</th><th class="h-neu2">Amount $</th>'
        + '<th class="h-neu2">Pcs</th><th class="h-neu2">Weight</th><th class="h-neu2">$/Cts</th><th class="h-neu2">Amount $</th>'
        + '<th class="h-curr2">$/Cts</th><th class="h-curr2">Amount $</th><th class="h-neu2">P/L Amount $</th><th class="h-neu2">P/L %</th><th class="h-neu2">Sale %</th></tr></thead><tbody>'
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
            f'<td class="c-curr">{fr(r["cc_r"])}</td><td class="c-curr">{fc(r["cc_a"])}</td>'
            f'<td class="{sc(r["pl_a"])}">{fc(r["pl_a"])}</td><td class="{sc(r["pl_pct"])}">{fp(r["pl_pct"])}</td><td class="c-neu">{fp(r["sale_pct"])}</td></tr>'
        )
    html.append("</tbody></table></div></div>")
    return "".join(html)


def _today_ist_date():
    return datetime.now(timezone(timedelta(hours=5, minutes=30))).date()


def _calc_sales_days(df_io: pd.DataFrame = None) -> int:
    start_dt = datetime(2026, 11, 16).date()
    return max(1, (_today_ist_date() - start_dt).days)


def _fast_group_sums(fr: pd.DataFrame, group_col: str, val_cols: list) -> dict:
    if fr is None or fr.empty or group_col not in fr.columns:
        return {v: {} for v in val_cols}
    present = [v for v in val_cols if v in fr.columns]
    if not present:
        return {v: {} for v in val_cols}
    grp = fr.groupby(group_col, sort=False, observed=True)[present].sum()
    idx_str = grp.index.astype(str)
    return {
        v: (dict(zip(idx_str, grp[v].to_numpy())) if v in grp.columns else {})
        for v in val_cols
    }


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
        use_live_stk = not stk_sub.empty and sc in stk_sub.columns
        if use_live_stk and m_list and "Month" in stk_sub.columns:
            stk_months = {str(x).strip() for x in stk_sub["Month"].dropna().unique()}
            if stk_months and last_sel_m not in stk_months:
                use_live_stk = False
        if use_live_stk:
            sg = _fast_group_sums(stk_sub, sc, ["Cost Amount $", "Amount $"])
            cs_c_m, cs_s_m = sg["Cost Amount $"], sg["Amount $"]
        else:
            cl_rows = io_sub[(st_type == "Opening") & (io_sub["Cl. Month"] == last_sel_m)]
            if cl_rows.empty:
                cl_rows = io_sub[(io_sub["Status"] == "Closing") & (io_sub["Month"] == last_sel_m)]
            cl_g = _fast_group_sums(cl_rows, dim_type, ["Cost Amount $", "Sale/Sold Amount $"])
            cs_c_m, cs_s_m = cl_g["Cost Amount $"], cl_g["Sale/Sold Amount $"]

    rc = {"Color": "Colour", "Cut Group": "Cut_G"}.get(dim_type, dim_type)
    if rc == "Colour" and "Colour" not in rev_sub.columns and "Color" in rev_sub.columns:
        rc = "Color"
    if rc == "Cut_G" and not rev_sub.empty:
        rev_sub = enrich_reval_cut_g(rev_sub, df_stock=df_stock, df_io=df_io)
    if rc == "Fluo" and not rev_sub.empty:
        rev_sub = enrich_reval_fluo(rev_sub, df_stock=df_stock, df_io=df_io)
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

    _gio_cls_map = {
        "Month": "dim-c-month",
        "Handler": "dim-c-handler",
        "Shape": "dim-c-shape",
        "Size": "dim-c-size",
        "Color": "dim-c-color",
        "Clarity": "dim-c-clarity",
        "Cut Group": "dim-c-cut",
        "Fluorescence": "dim-c-fluo",
    }
    _dim_cls = "dim-c-slicer" if dim_title.startswith("Size —") else _gio_cls_map.get(dim_title, "dim-c-month")

    html = []
    if banner_text:
        html.append(f'<div class="banner-row">{escape(banner_text)}</div>')
    html.append(
        f'<div class="rpt-outer"><div class="rpt-wrap rpt-wrap-wide"><table class="xl-wide"><thead><tr><th rowspan="2" class="dim-corner {_dim_cls}">{escape(dim_title)}</th>'
        '<th class="h-plus" colspan="3">Opening (+)</th><th class="h-plus" colspan="3">Inward (Purch + New Inw + Trn+)</th>'
        '<th class="h-minus" colspan="5">Outward (Sales + Trn-)</th><th class="h-neu" colspan="3">BALANCE</th>'
        '<th class="h-curr" colspan="3">CURRENT STOCK</th><th class="h-neu" rowspan="2">Per Day Sold $</th>'
        '<th class="h-neu" rowspan="2">Inv Days</th><th class="h-neu" rowspan="2">Inv Month</th>'
        f'<th class="h-neu" rowspan="2">Stock Revaluation</th><th class="h-neu" rowspan="2">P/L Comp With S.Rev</th>{exp_hdr}</tr>'
        '<tr><th class="h-plus2">Pcs</th><th class="h-plus2">Weight</th><th class="h-plus2">Cost Amount</th>'
        '<th class="h-plus2">Pcs</th><th class="h-plus2">Weight</th><th class="h-plus2">Cost Amount</th>'
        '<th class="h-minus2">Pcs</th><th class="h-minus2">Weight</th><th class="h-minus2">Cost Amount</th><th class="h-minus2">Sold Amount</th><th class="h-neu2">P/L $</th>'
        '<th class="h-neu2">Pcs</th><th class="h-neu2">Weight</th><th class="h-neu2">Cost Amount $</th>'
        '<th class="h-curr2">Cost Amount</th><th class="h-curr2">Sale Amount</th><th class="h-curr2">P/L Amount</th></tr></thead><tbody>'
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
            f'<td class="c-curr">{fc(r["cs_c"])}</td><td class="c-curr">{fc(r["cs_s"])}</td><td class="c-curr-tint {sc(r["cs_pl"])}">{fc(r["cs_pl"])}</td>'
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
    col_s = df_stk[group_col]
    if isinstance(col_s.dtype, pd.CategoricalDtype):
        cats = [str(c).strip() or "(blank)" for c in col_s.cat.categories]
        if len(cats) == len(set(cats)) and not col_s.isna().any():
            keys = col_s.cat.rename_categories(cats)
        else:
            keys = col_s.astype(str).str.strip().replace({"": "(blank)", "nan": "(blank)", "None": "(blank)"})
    else:
        keys = col_s.fillna("").astype(str).str.strip().replace("", "(blank)")
    pcs_col = "Pcs" if "Pcs" in df_stk.columns else "Stone ID"
    pcs_agg = "sum" if pcs_col == "Pcs" else "count"
    agg_spec = {
        "Stones": (pcs_col, pcs_agg),
        "Weight": ("Weight", "sum"),
        "Cost_Amt": ("Cost Amount $", "sum"),
    }
    has_web = "Amount $" in df_stk.columns
    if has_web:
        agg_spec["Web_Amt"] = ("Amount $", "sum")
    g = df_stk.groupby(keys, sort=False, observed=True).agg(**agg_spec).reset_index()
    g.rename(columns={g.columns[0]: group_col}, inplace=True)
    if not has_web:
        g["Web_Amt"] = 0.0
    g["Cost $/Cts"] = np.where(g["Weight"] > 0, g["Cost_Amt"] / g["Weight"], 0.0)
    g["Difference $"] = g["Web_Amt"] - g["Cost_Amt"]
    g["Cost to Web Amount %"] = np.where(
        g["Cost_Amt"] > 0, (g["Difference $"] / g["Cost_Amt"]) * 100.0, 0.0
    )
    if custom_order:
        g = sort_by_order(g, group_col, custom_order, secondary_col="Cost_Amt", sec_asc=False)
    else:
        g = g.sort_values("Cost_Amt", ascending=False).reset_index(drop=True)
    g = g[[group_col, "Stones", "Weight", "Cost $/Cts", "Cost_Amt", "Web_Amt", "Difference $", "Cost to Web Amount %"]].rename(
        columns={"Cost_Amt": "Cost Amount $", "Web_Amt": "Web Amount $"}
    )
    g[group_col] = g[group_col].astype(str)
    if group_col == "Size Group":
        g[group_col] = g[group_col].map(format_size_label)

    tot_w = float(g["Weight"].sum())
    tot_c = float(g["Cost Amount $"].sum())
    tot_web = float(g["Web Amount $"].sum())
    tot_diff = tot_web - tot_c
    tot = pd.DataFrame([{
        group_col: "Grand Total",
        "Stones": g["Stones"].sum(),
        "Weight": tot_w,
        "Cost $/Cts": (tot_c / tot_w) if tot_w > 0 else 0.0,
        "Cost Amount $": tot_c,
        "Web Amount $": tot_web,
        "Difference $": tot_diff,
        "Cost to Web Amount %": ((tot_diff / tot_c) * 100.0) if tot_c > 0 else 0.0,
    }])
    return pd.concat([g, tot], ignore_index=True)


def build_sold_breakdown_df(
    s_filt: pd.DataFrame, grp_col: str, ord_list: list, disc_col: str, rate_col: str, diff_col: str
) -> pd.DataFrame:
    if s_filt.empty:
        return pd.DataFrame()
    g = s_filt.groupby(grp_col, as_index=False, sort=False, observed=True).agg(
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
    g[grp_col] = g[grp_col].astype(str)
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
    import xlsxwriter

    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "constant_memory": True, "nan_inf_to_errors": True})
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

    df_reval_out = enrich_reval_attributes(df_reval, df_stock=df_stock, df_io=df_io) if (df_reval is not None and not df_reval.empty) else df_reval
    sheets = [
        ("Inward & Outward", df_io),
        ("Current Stock", df_stock),
        ("Revaluation", df_reval_out),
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
    """Writes pure pre-computed static values (NO formulas) into data sheets."""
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


def _set_inline_cell_text(sheet_xml: str, cell_ref: str, new_text: str) -> str:
    def _repl(m):
        attrs = re.sub(r'\s*t="[^"]*"', "", m.group(1))
        return f'<c{attrs} t="inlineStr"><is><t>{escape(new_text)}</t></is></c>'
    return re.sub(
        rf'<c([^>]*\br="{cell_ref}"[^>]*)>.*?</c>',
        _repl,
        sheet_xml,
        count=1,
        flags=re.DOTALL,
    )


def _set_numeric_cell_val(sheet_xml: str, cell_ref: str, num_val: float) -> str:
    val_str = f"{float(num_val):.2f}".rstrip("0").rstrip(".") if abs(float(num_val)) > 1e-9 else "0"
    def _repl(m):
        raw_attrs = m.group(1) if m.group(1) is not None else m.group(2)
        attrs = re.sub(r'\s*t="[^"]*"', "", raw_attrs)
        return f'<c{attrs}><v>{val_str}</v></c>'
    return re.sub(
        rf'<c([^>]*\br="{cell_ref}"[^>]*)>(?:(?!</c>).)*</c>|<c([^>]*\br="{cell_ref}"[^>]*)/>',
        _repl,
        sheet_xml,
        count=1,
        flags=re.DOTALL,
    )


def _set_cell_formula(sheet_xml: str, cell_ref: str, formula_txt: str) -> str:
    def _repl(m):
        attrs = re.sub(r'\s*t="[^"]*"', "", m.group(1))
        return f'<c{attrs}><f>{formula_txt}</f></c>'
    return re.sub(
        rf'<c([^>]*\br="{cell_ref}"[^>]*)>.*?</c>',
        _repl,
        sheet_xml,
        count=1,
        flags=re.DOTALL,
    )


def _unhide_row_range(sheet_xml: str, r_start: int, r_end: int) -> str:
    def _repl(m):
        rn = int(m.group(1))
        if r_start <= rn <= r_end:
            return re.sub(r'\s+hidden="1"', "", m.group(0))
        return m.group(0)
    return re.sub(r'<row\b[^>]*\br="(\d+)"[^>]*>', _repl, sheet_xml)


def _update_ledger_sheet_xml(s8: str, latest_m_idx: int, df_manual: pd.DataFrame = None) -> str:
    latest_blk_hdr = 4 + 11 * latest_m_idx   # Nov=4, Dec=15, Jan=26, ...
    latest_allm_row = 148 + latest_m_idx     # Nov=148, Dec=149, Jan=150, ...

    # 1. Auto-unhide all active monthly blocks (Nov..latest_m_idx) so Dec etc. appear immediately
    s8 = _unhide_row_range(s8, 4, 4 + 11 * (latest_m_idx + 1) - 1)

    # 2. Fix Transfer (+) Pcs sign bug in AD (Closing Effective Pcs): -$N -> +$N
    s8 = re.sub(
        r'(IFERROR\(\$B\d+\+\$F\d+\+\$J\d+)-(\$N\d+-\$R\d+-\$V\d+,""\))',
        r'\g<1>+\g<2>',
        s8,
    )

    # 3. Fix Expense sign in All Months (rows 148..159) to match Handler blocks (-$AA + $AB)
    s8 = re.sub(
        r'(\$E14[89]\+\$I14[89]\+\$M14[89]\+\$Q14[89]-\$U14[89]-\$Y14[89])\+(\$AA14[89]\+\$AB14[89])',
        r'\g<1>-\g<2>',
        s8,
    )

    # 4. All Handlers (rows 137..144): keep Opening fixed on $A$4, point Closing Current (AI) to latest month
    for rn in range(137, 145):
        s8 = re.sub(
            rf'(<c[^>]*\br="AI{rn}"[^>]*>.*?Movement\[Cl\. Month\],)\$A\$4',
            rf'\g<1>$A${latest_blk_hdr}',
            s8,
            count=1,
            flags=re.DOTALL,
        )

    # 5. All Months Total (row 160): fix SUM range to all 12 months (148:159) and exact YTD Closing/P/L formulas
    def _patch_r160(m):
        r160 = m.group(0)
        r160 = re.sub(r'SUM\(([A-Z]+)148:([A-Z]+)155\)', r'SUM(\g<1>148:\g<2>159)', r160)
        r160 = _set_cell_formula(r160, "AD160", 'IFERROR($B160+$F160+$J160+$N160-$R160-$V160,"")')
        r160 = _set_cell_formula(r160, "AE160", 'IFERROR($C160+$G160+$K160+$O160-$S160-$W160-$Z160,"")')
        r160 = _set_cell_formula(r160, "AF160", 'IFERROR(AG160/AE160,"")')
        r160 = _set_cell_formula(r160, "AG160", 'IFERROR($E160+$I160+$M160+$Q160-$U160-$Y160-$AA160+$AB160,"")')
        r160 = _set_cell_formula(r160, "AH160", 'IFERROR(AI160/AE160,"")')
        r160 = _set_cell_formula(r160, "AI160", f"AI{latest_allm_row}")
        r160 = _set_cell_formula(r160, "AL160", 'IFERROR((U160+Y160)/(E160+I160+M160+Q160),"")')
        return r160

    s8 = re.sub(r'<row[^>]*\br="160"[^>]*>.*?</row>', _patch_r160, s8, count=1, flags=re.DOTALL)

    # 6. Sync manual Expense ($) (col AA) & Interest ($) (col AB) from Tab 2 into Ledger blocks
    if df_manual is not None and not df_manual.empty and {"Month", "Handler", "Expense ($)", "Interest ($)"}.issubset(df_manual.columns):
        m_map, h_tot, mo_tot = {}, {}, {}
        for r in df_manual[["Month", "Handler", "Expense ($)", "Interest ($)"]].itertuples(index=False, name=None):
            mo, ha, ex, it = str(r[0]), str(r[1]), float(r[2] or 0.0), float(r[3] or 0.0)
            m_map[(mo, ha)] = (ex, it)
            pe, pi = h_tot.get(ha, (0.0, 0.0))
            h_tot[ha] = (pe + ex, pi + it)
            me, mi = mo_tot.get(mo, (0.0, 0.0))
            mo_tot[mo] = (me + ex, mi + it)
        for mi_idx, mo_lbl in enumerate(MONTHS_LIST):
            base_r = 5 + 11 * mi_idx
            for hi, ha_lbl in enumerate(DEFAULT_HANDLERS):
                if (mo_lbl, ha_lbl) in m_map:
                    ex, it = m_map[(mo_lbl, ha_lbl)]
                    s8 = _set_numeric_cell_val(s8, f"AA{base_r + hi}", ex)
                    s8 = _set_numeric_cell_val(s8, f"AB{base_r + hi}", it)
            if mo_lbl in mo_tot:
                ex, it = mo_tot[mo_lbl]
                s8 = _set_numeric_cell_val(s8, f"AA{148 + mi_idx}", ex)
                s8 = _set_numeric_cell_val(s8, f"AB{148 + mi_idx}", it)
        for hi, ha_lbl in enumerate(DEFAULT_HANDLERS):
            if ha_lbl in h_tot:
                ex, it = h_tot[ha_lbl]
                s8 = _set_numeric_cell_val(s8, f"AA{137 + hi}", ex)
                s8 = _set_numeric_cell_val(s8, f"AB{137 + hi}", it)
    return s8


def _update_gio_sheet_xml(s9: str, latest_m_idx: int, latest_m_lbl: str) -> str:
    latest_gio_row = 5 + latest_m_idx  # Nov=5, Dec=6, ...

    # 1. Auto-unhide active month rows (5..5+latest_m_idx) in Month table so Dec etc. appear immediately
    s9 = _unhide_row_range(s9, 5, latest_gio_row)

    # 2. Fix Q6..Q16 missing Status Type criterion (template had it on Q5 only)
    for rn in range(6, 17):
        s9 = s9.replace(
            f'IFERROR(SUMIFS(Movement[Cost Amount $],Movement[Cl. Month],$B{rn}),"")',
            f'IFERROR(SUMIFS(Movement[Cost Amount $],Movement[Cl. Month],$B{rn},Movement[Status Type],$C$3),"")',
        )

    # 3. Row 17 (Month table Grand Total): keep Opening C17:E17 fixed on Row 5 (first month),
    #    point Current Stock Q17/R17 to latest active month, and compute X17/Z17 dynamically YTD
    def _patch_r17(m):
        r17 = m.group(0)
        r17 = _set_cell_formula(r17, "Q17", f"Q{latest_gio_row}")
        r17 = _set_cell_formula(r17, "R17", f"R{latest_gio_row}")
        r17 = _set_cell_formula(r17, "X17", "(Q17-((E17+H17)-(L17)))")
        r17 = _set_cell_formula(r17, "Z17", "X17-Y17")
        return r17

    s9 = re.sub(r'<row[^>]*\br="17"[^>]*>.*?</row>', _patch_r17, s9, count=1, flags=re.DOTALL)

    # 4. Handler x Size section (rows 123..152):
    #    - Set G123 (Month selector) to latest active month so it aligns with Current Stock (Q127:R151)
    #    - Fix Balance Cost P127 (shared P127:P151) to subtract Cost ($L127) instead of Sold ($K127)
    #    - Fix Per Day Sale T127..T151 to use Sold (K{rn}) instead of Cost (L{rn})
    s9 = _set_inline_cell_text(s9, "G123", latest_m_lbl)
    s9 = s9.replace('IFERROR($E127+$H127-$K127,"")', 'IFERROR($E127+$H127-$L127,"")')
    for rn in range(127, 153):
        s9 = s9.replace(
            f'IFERROR(ROUND(L{rn}/ROUNDUP(MAX(Movement[Date])-DATE(2026,11,15),0),2),"")',
            f'IFERROR(ROUND(K{rn}/(TODAY()-DATE(2026,11,16)),2),"")',
        )
    s9 = s9.replace('ROUNDUP(MAX(Movement[Date])-DATE(2026,11,15),0)', '(TODAY()-DATE(2026,11,16))')
    return s9


def _update_total_pl_sheet_xml(s12: str, df_io: pd.DataFrame) -> str:
    if df_io is None or df_io.empty or "Date" not in df_io.columns:
        return s12
    dts = pd.to_datetime(df_io["Date"], errors="coerce").dropna()
    if dts.empty:
        return s12
    max_dt = dts.max()
    upd_str = (max_dt + pd.Timedelta(days=1)).strftime("%d/%m/%Y")
    end_str = max_dt.strftime("%d/%m/%Y")
    s12 = _set_inline_cell_text(s12, "B4", f"UPDATED DATE {upd_str}")
    s12 = _set_inline_cell_text(s12, "B5", f"SALES PERIOD ( 15/11/2026 to {end_str})")
    return s12


def inject_into_master_template(template_path: str, df_io, df_stock, df_reval, df_wl, df_manual=None) -> bytes:
    out_buf = io.BytesIO()
    io_al = df_io[MASTER_IO_COLS].copy() if not df_io.empty else pd.DataFrame()
    if not io_al.empty:
        io_al["Cut Group"] = assign_cut_group(io_al)
    stk_al = df_stock.reindex(columns=STOCK_MASTER_COLS, fill_value="") if not df_stock.empty else pd.DataFrame()
    if not stk_al.empty:
        stk_al["Cut Group"] = assign_cut_group(stk_al)

    rev_26 = [
        "Month", "Column1", "Handler", "Stone ID", "Dia. Cts",
        "Cost Rap$", "Cost Disc%", "Cost $/Cts", "Cost Amount$",
        "New Cost Rap$", "New Cost Disc%", "New Cost $/Cts", "New Cost Amount$",
        "PL Amount$", "PL Percentage", "Stone Age", "Interest Free Days",
        "Colour", "Clarity", "Size Group", "Shape Group", "Shape", "Cut", "Cut_G", "Fluo", "Size",
    ]
    rev_al = pd.DataFrame()
    if not df_reval.empty:
        rev_al = enrich_reval_attributes(df_reval, df_stock=stk_al if not stk_al.empty else df_stock, df_io=io_al if not io_al.empty else df_io)
        if "Revaluation Date" in rev_al.columns and "Column1" not in rev_al.columns:
            rev_al["Column1"] = rev_al["Revaluation Date"]
        rev_al = rev_al.reindex(columns=rev_26, fill_value="")

    wl_25 = [
        "Loss Date", "Stone #", "Shape", "Color", "Clarity", "Cut", "Pol.",
        "Sym.", "Flu.", "W Loss Type", "Old Rap $", "Old Cts.", "Old Dis%",
        "Old $/Cts", "Old Amt $", "New Rap $", "New Cts.", "New Dis%",
        "New $/Cts", "New Amt $", "Loss Cts.", "Diff Dis%", "Diff $/Cts", "Handler", "Month",
    ]
    wl_al = df_wl.reindex(columns=wl_25, fill_value="") if not df_wl.empty else pd.DataFrame()

    # Determine latest active month (for dynamic Ledger/GIO unhide, Closing & Titles)
    active_ms = get_active_ordered_months(df_io, df_reval, df_wl, df_manual) if not df_io.empty else []
    latest_m_lbl = active_ms[-1] if active_ms else MONTHS_LIST[0]
    latest_m_idx = MONTHS_LIST.index(latest_m_lbl) if latest_m_lbl in MONTHS_LIST else 0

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
            elif fn == "xl/workbook.xml":
                wb_x = zin.read(fn).decode("utf-8")
                if "fullCalcOnLoad=" in wb_x:
                    wb_x = re.sub(r'fullCalcOnLoad="[^"]*"', 'fullCalcOnLoad="1"', wb_x)
                elif "<calcPr " in wb_x:
                    wb_x = wb_x.replace("<calcPr ", '<calcPr fullCalcOnLoad="1" ', 1)
                elif "<calcPr/>" in wb_x:
                    wb_x = wb_x.replace("<calcPr/>", '<calcPr fullCalcOnLoad="1"/>', 1)
                zout.writestr(item, wb_x.encode("utf-8"))
            elif fn == "xl/worksheets/sheet6.xml":
                s6 = _set_inline_cell_text(zin.read(fn).decode("utf-8"), "C3", f"Stock Summary - Closing of {latest_m_lbl}")
                zout.writestr(item, s6.encode("utf-8"))
            elif fn == "xl/worksheets/sheet7.xml":
                s7 = _set_inline_cell_text(zin.read(fn).decode("utf-8"), "C15", f"Stock Revaluation Analysis till {latest_m_lbl}")
                zout.writestr(item, s7.encode("utf-8"))
            elif fn == "xl/worksheets/sheet8.xml":
                s8 = _update_ledger_sheet_xml(zin.read(fn).decode("utf-8"), latest_m_idx, df_manual=df_manual)
                zout.writestr(item, s8.encode("utf-8"))
            elif fn == "xl/worksheets/sheet9.xml":
                s9 = _update_gio_sheet_xml(zin.read(fn).decode("utf-8"), latest_m_idx, latest_m_lbl)
                zout.writestr(item, s9.encode("utf-8"))
            elif fn == "xl/worksheets/sheet10.xml":
                fixed_s10 = _fix_sold_sheet_fancy_formulas(zin.read(fn).decode("utf-8"))
                zout.writestr(item, fixed_s10.encode("utf-8"))
            elif fn == "xl/worksheets/sheet12.xml":
                s12 = _update_total_pl_sheet_xml(zin.read(fn).decode("utf-8"), df_io)
                zout.writestr(item, s12.encode("utf-8"))
            elif fn in tbl_upd or fn.startswith("xl/tables/table"):
                tx = zin.read(fn).decode("utf-8")
                if fn in tbl_upd:
                    cl, lr = tbl_upd[fn]
                    tx = re.sub(r'\bref="A1:[A-Z]+\d+"', f'ref="A1:{cl}{lr}"', tx)
                    tx = re.sub(r'\s*totalsRowCount="1"', ' totalsRowShown="0"', tx)
                # Strip calculatedColumnFormula from data tables so data sheets stay values-only (no formulas)
                tx = re.sub(r'<calculatedColumnFormula>.*?</calculatedColumnFormula>', '', tx, flags=re.DOTALL)
                zout.writestr(item, tx.encode("utf-8"))
            elif fn.startswith("xl/pivotCache/pivotCacheDefinition") and fn.endswith(".xml"):
                pc = zin.read(fn).decode("utf-8")
                if "refreshOnLoad=" in pc:
                    pc = re.sub(r'refreshOnLoad="[^"]*"', 'refreshOnLoad="1"', pc)
                else:
                    pc = pc.replace("<pivotCacheDefinition ", '<pivotCacheDefinition refreshOnLoad="1" ', 1)
                zout.writestr(item, pc.encode("utf-8"))
            else:
                zout.writestr(item, zin.read(fn))
    return out_buf.getvalue()

def _render_monthly_merge_controls(matched_months, key_suffix, use_full_width=False):
    m_tag = ", ".join(matched_months)
    m_fn = "_".join(matched_months).replace("'", "")
    if st.button(
        f"📦 Prepare Monthly Merged Excel ({m_tag})",
        type="primary",
        use_container_width=use_full_width,
        key=f"btn_gen_monthly_merge{key_suffix}",
    ):
        with st.spinner(f"Building merged multi-sheet Excel for {m_tag}..."):
            st.session_state["monthly_merge_bytes"] = build_monthly_merged_excel(
                matched_months,
                df_io_master,
                df_stock_master,
                df_reval_master,
                df_wl_master,
                df_manual_master,
                df_upload_logs,
            )
            st.session_state["monthly_merge_fname"] = f"Merged_Master_{m_fn}.xlsx"
    if "monthly_merge_bytes" in st.session_state:
        st.download_button(
            f"⬇️ Download {st.session_state['monthly_merge_fname']}",
            data=st.session_state["monthly_merge_bytes"],
            file_name=st.session_state["monthly_merge_fname"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=use_full_width,
            key=f"dl_monthly_merge_xlsx{key_suffix}",
        )


# ==============================================================================
# ZERO-COPY DATA LOAD, ROLE-BASED SIDEBAR & FROZEN TOP NAVIGATION
# ==============================================================================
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
VIEWER_REPORT_TABS = REPORT_SUB_TABS[:6]

@st.cache_data(show_spinner=False, max_entries=8)
def _cached_master_meta(io_sig, rev_sig, wl_sig, man_sig) -> dict:
    df_io = load_parquet(IO_FILE, norm_color=True)
    df_rev = load_parquet(REVAL_FILE, norm_color=True)
    df_wl = load_parquet(WL_FILE)
    df_man = load_parquet(MANUAL_FILE)
    if df_io.empty:
        return {
            "ordered_months": [],
            "ordered_h": [],
            "days_el": 15,
            "gio_dims": {},
        }
    ord_m = get_active_ordered_months(df_io, df_rev, df_wl, df_man)
    ord_h = order_values(df_io["Handler"].unique(), DEFAULT_HANDLERS) if "Handler" in df_io.columns else []
    days_el = _calc_sales_days(df_io)
    gio_dims = {
        "Shape": order_values(df_io["Shape"].unique(), SHAPE_ORDER),
        "Size": order_values(df_io["Size"].unique(), SIZE_ORDER_GIO, include_extra=False),
        "Color": order_values(df_io["Color"].unique(), COLOR_ORDER),
        "Clarity": order_values(df_io["Clarity"].unique(), CLARITY_ORDER, include_extra=False),
        "Cut Group": order_values(df_io["Cut Group"].unique(), CUT_GROUP_ORDER, include_extra=False),
        "Fluo": order_values(df_io["Fluo"].unique(), FLUO_ORDER, include_extra=False),
    }
    return {
        "ordered_months": ord_m,
        "ordered_h": ord_h,
        "days_el": days_el,
        "gio_dims": gio_dims,
    }


@st.cache_data(show_spinner=False, max_entries=8)
def _cached_ledger_html(io_sig, stk_sig, rev_sig, wl_sig, man_sig, latest_m_lbl: str, cache_ver: str = APP_CACHE_VER) -> str:
    df_io = load_parquet(IO_FILE, norm_color=True)
    if df_io.empty:
        return ""
    df_stk = load_parquet(STOCK_FILE, norm_color=True)
    df_rev = load_parquet(REVAL_FILE, norm_color=True)
    df_wl = load_parquet(WL_FILE)
    df_man = load_parquet(MANUAL_FILE)
    meta = _cached_master_meta(io_sig, rev_sig, wl_sig, man_sig)
    ord_m, ord_h = meta["ordered_months"], meta["ordered_h"]
    per_month_dfs, df_all_h, df_all_m = build_all_months_ledgers(
        df_io, df_rev, df_wl, df_man, ord_h, ord_m, df_stock=df_stk
    )
    parts = [
        render_excel_ledger_html(
            per_month_dfs[m], m, banner_text=(f"Ledger Updated till {latest_m_lbl}" if idx == 0 else None)
        )
        for idx, m in enumerate(ord_m)
    ]
    if len(ord_m) > 1:
        parts.append(render_excel_ledger_html(df_all_h, "All Handlers"))
        parts.append(render_excel_ledger_html(df_all_m, "All Months"))
    return "".join(parts)


@st.cache_data(show_spinner=False, max_entries=8)
def _cached_gio_static_html(io_sig, stk_sig, rev_sig, wl_sig, man_sig, first_m_lbl: str, latest_m_lbl: str, days_el: int, cache_ver: str = APP_CACHE_VER) -> str:
    df_io = load_parquet(IO_FILE, norm_color=True)
    if df_io.empty:
        return ""
    df_stk = load_parquet(STOCK_FILE, norm_color=True)
    df_rev = load_parquet(REVAL_FILE, norm_color=True)
    df_man = load_parquet(MANUAL_FILE)
    meta = _cached_master_meta(io_sig, rev_sig, wl_sig, man_sig)
    ord_m, ord_h, dims = meta["ordered_months"], meta["ordered_h"], meta["gio_dims"]
    gio_sections = [
        ("Month", "Month", ord_m, True, f"Goods In-Out Summary — Updated till {latest_m_lbl} (Days: {days_el})"),
        ("Handler", "Handler", ord_h, True, None),
        ("Shape", "Shape", dims["Shape"], False, None),
        ("Size", "Size", dims["Size"], False, None),
        ("Color", "Color", dims["Color"], False, None),
        ("Clarity", "Clarity", dims["Clarity"], False, None),
        ("Cut Group", "Cut Group", dims["Cut Group"], False, None),
        ("Fluorescence", "Fluo", dims["Fluo"], False, None),
    ]
    parts = []
    for title_s, dim_s, ord_s, inc_e, ban_s in gio_sections:
        df_s = build_gio_section(
            df_io, df_stk, df_rev, df_man,
            dim_s, ord_s, first_m_lbl, days_el, include_expense=inc_e,
        )
        parts.append(render_gio_html(df_s, title_s, include_expense=inc_e, banner_text=ban_s))
    return "".join(parts)


@st.cache_data(show_spinner=False, max_entries=32)
def _cached_gio_filtered_html(
    io_sig, stk_sig, rev_sig, wl_sig, man_sig, first_m_lbl: str,
    sel_gh_t: tuple, sel_gm_t: tuple, min_w, max_w, days_el: int, cache_ver: str = APP_CACHE_VER,
) -> str:
    df_io = load_parquet(IO_FILE, norm_color=True)
    if df_io.empty:
        return ""
    df_stk = load_parquet(STOCK_FILE, norm_color=True)
    df_rev = load_parquet(REVAL_FILE, norm_color=True)
    df_man = load_parquet(MANUAL_FILE)
    meta = _cached_master_meta(io_sig, rev_sig, wl_sig, man_sig)
    gio_hs = build_gio_section(
        df_io, df_stk, df_rev, df_man,
        "Size", meta["gio_dims"]["Size"], first_m_lbl, days_el,
        filter_handler=list(sel_gh_t), filter_month=list(sel_gm_t), hide_empty=True,
        min_weight=min_w, max_weight=max_w,
    )
    if gio_hs.empty:
        return ""
    hl = ", ".join(sel_gh_t) if sel_gh_t else "All Handlers"
    ml = ", ".join(sel_gm_t) if sel_gm_t else "All Months"
    wl_lbl = format_weight_range_label(min_w, max_w)
    wt_suf = f" | {wl_lbl}" if wl_lbl else ""
    return render_gio_html(gio_hs, f"Size — {hl} ({ml}{wt_suf})")


@st.cache_data(show_spinner=False, max_entries=24)
def _cached_stock_summary_html(stk_sig, sel_sh_t: tuple, min_w, max_w, cache_ver: str = APP_CACHE_VER) -> tuple:
    df_stk = load_parquet(STOCK_FILE, norm_color=True)
    if df_stk.empty:
        return [], ""
    stk_h = order_values(df_stk["Handler"].unique(), DEFAULT_HANDLERS)
    stk_df = df_stk[df_stk["Handler"].isin(sel_sh_t)] if sel_sh_t else df_stk
    stk_df = apply_weight_range(stk_df, "Weight", min_w, max_w)
    if stk_df.empty:
        return stk_h, ""
    stk_fmt = {
        "Stones": "int",
        "Weight": "wt",
        "Cost $/Cts": "cur",
        "Cost Amount $": "cur",
        "Web Amount $": "cur",
        "Difference $": "cur",
        "Cost to Web Amount %": "pct",
    }
    stk_signed = {"Difference $", "Cost to Web Amount %"}
    p_defs = [
        ("Stock Status wise Summary", "Stock Status", None),
        ("Size Group wise Summary", "Size Group", SIZE_LABELS),
        ("Color wise Summary", "Color", COLOR_ORDER),
        ("Clarity wise Summary", "Clarity", CLARITY_ORDER),
        ("Cut Group wise Summary", "Cut Group", CUT_GROUP_ORDER),
        ("Fluorescence wise Summary", "Fluo", FLUO_ORDER),
        ("Age Group wise Summary", "Age Group", AGE_LABELS),
        ("Table Black wise Summary", "Table Black", None),
        ("Side Black wise Summary", "Side Black", None),
        ("Tinge Status wise Summary", "Tinge Status", None),
        ("Milky wise Summary", "Milky", None),
    ]
    parts = []
    for title_t, grp_c, ord_c in p_defs:
        td = build_stock_pivot_df(stk_df, grp_c, ord_c)
        if not td.empty:
            parts.append(render_styled_report_table(td, title_t, stk_fmt, stk_signed))
    return stk_h, "".join(parts)


@st.cache_data(show_spinner=False, max_entries=8)
def _cached_reval_opts(rev_sig) -> tuple:
    df_rev = load_parquet(REVAL_FILE, norm_color=True)
    if df_rev.empty:
        return [], [], [], None
    rev_h = order_values(df_rev["Handler"].unique(), DEFAULT_HANDLERS)
    rev_m = (
        order_values(df_rev["Month"].unique(), MONTHS_LIST, include_extra=False)
        if "Month" in df_rev.columns
        else []
    )
    shp_col = "Shape" if "Shape" in df_rev.columns else ("Shape Group" if "Shape Group" in df_rev.columns else None)
    rev_s = (
        order_values(df_rev[shp_col].astype(str).str.strip().unique(), SHAPE_ORDER)
        if shp_col
        else []
    )
    return rev_h, rev_m, rev_s, shp_col


@st.cache_data(show_spinner=False, max_entries=32)
def _cached_reval_html(rev_sig, sel_rh_t: tuple, sel_rm_t: tuple, sel_rs_t: tuple, min_w, max_w, sel_m_lbl: str):
    df_rev = load_parquet(REVAL_FILE, norm_color=True)
    if df_rev.empty:
        return "empty", ""
    _, _, _, shp_col = _cached_reval_opts(rev_sig)
    mask_r = np.ones(len(df_rev), dtype=bool)
    if sel_rh_t:
        mask_r &= df_rev["Handler"].isin(sel_rh_t).to_numpy()
    if sel_rm_t and "Month" in df_rev.columns:
        mask_r &= df_rev["Month"].isin(sel_rm_t).to_numpy()
    if sel_rs_t and shp_col:
        mask_r &= df_rev[shp_col].astype(str).str.strip().isin(sel_rs_t).to_numpy()
    rev_df = df_rev.loc[mask_r]
    rev_wt_c = "Dia. Cts" if "Dia. Cts" in rev_df.columns else ("Weight" if "Weight" in rev_df.columns else None)
    if rev_wt_c:
        rev_df = apply_weight_range(rev_df, rev_wt_c, min_w, max_w)
    if rev_df.empty:
        return "empty", ""
    cc = "Colour" if "Colour" in rev_df.columns else ("Color" if "Color" in rev_df.columns else None)
    if cc and "Clarity" in rev_df.columns and "PL Amount$" in rev_df.columns:
        mat = rev_df.pivot_table(
            index=cc, columns="Clarity", values="PL Amount$", aggfunc="sum", fill_value=0.0, observed=True
        )
        mat.index = mat.index.astype(str)
        mat.columns = mat.columns.astype(str)
        mat = mat.reindex(
            index=order_values(mat.index, COLOR_ORDER),
            columns=order_values(mat.columns, CLARITY_ORDER),
            fill_value=0.0,
        )
        mat["Grand Total"] = mat.sum(axis=1)
        mat.loc["Grand Total"] = mat.sum(axis=0)
        md = mat.reset_index().rename(columns={cc: "Colour", "index": "Colour"})
        nc_m = [c for c in md.columns if c != "Colour"]
        html = render_styled_report_table(
            md,
            f"Stock Revaluation Analysis — Colour × Clarity ({sel_m_lbl})",
            {c: "cur" for c in nc_m},
            set(nc_m),
            highlight_total_col=True,
            center_title=True,
        )
        return "html", html
    return "df", rev_df.head(100)


@st.cache_resource(show_spinner=False)
def _cached_sales_bundle(io_sig) -> dict:
    df_io = load_parquet(IO_FILE, norm_color=True)
    if df_io.empty:
        return {"sdf": pd.DataFrame(), "opts": {}, "so_h": []}
    sdf = df_io[df_io["Status"] == "Sales Invoice"]
    if sdf.empty:
        return {"sdf": pd.DataFrame(), "opts": {}, "so_h": []}
    if "Rap Total" not in sdf.columns:
        sdf = sdf.assign(**{"Rap Total": np.round(sdf["Weight"] * sdf["Rap $"], 2)})
    opts = {
        "Shape": order_values(sdf["Shape"].unique(), SHAPE_ORDER, include_extra=False),
        "Color": order_values(sdf["Color"].unique(), COLOR_ORDER, include_extra=False),
        "Clarity": order_values(sdf["Clarity"].unique(), CLARITY_ORDER, include_extra=False),
        "Cut Group": order_values(sdf["Cut Group"].unique(), CUT_GROUP_ORDER, include_extra=False),
        "Fluo": order_values(sdf["Fluo"].unique(), FLUO_ORDER, include_extra=False),
    }
    so_h = order_values(sdf["Handler"].unique(), DEFAULT_HANDLERS, include_extra=False)
    return {"sdf": sdf, "opts": opts, "so_h": so_h}


@st.cache_data(show_spinner=False, max_entries=64)
def _cached_sold_search_result(
    io_sig, ord_m_t: tuple,
    sr_sh_t: tuple, sr_cl_t: tuple, sr_cr_t: tuple, sr_ct_t: tuple, sr_fl_t: tuple,
    min_w, max_w,
) -> tuple:
    sdf = _cached_sales_bundle(io_sig)["sdf"]
    if sdf.empty:
        return "", []
    q = apply_weight_range(sdf, "Weight", min_w, max_w)
    if sr_sh_t:
        q = q[q["Shape"].isin(sr_sh_t)]
    if sr_cl_t:
        q = q[q["Color"].isin(sr_cl_t)]
    if sr_cr_t:
        q = q[q["Clarity"].isin(sr_cr_t)]
    if sr_fl_t:
        q = q[q["Fluo"].isin(sr_fl_t)]
    if sr_ct_t and (not sr_sh_t or "RBC" in sr_sh_t):
        q = q[q["Cut Group"].isin(sr_ct_t)]

    q_m = q[q["Month"].isin(ord_m_t)].groupby("Month", sort=False, observed=True)[
        ["Pcs", "Weight", "Sale/Sold Amount $", "Rap Total"]
    ].sum()
    q_m.index = q_m.index.astype(str)

    def _fmt_sr(p, c, a, rt):
        return [
            f"{p:,.0f}",
            f"{c:,.2f}",
            f"$ {a / c:,.2f}" if c > 0 else "",
            f"$ {a:,.2f}",
            f"{((a / rt) * 100.0 - 100.0):,.2f}%" if rt > 0 else "",
        ]

    sr_rows = {"Metric": ["PCS", "CTS", "Avg. Price $/Cts", "AMOUNT $", "Avg. Sold Disc. %"]}
    monthly_rates = []
    for m in ord_m_t:
        if m in q_m.index:
            p, c, a, rt = [float(q_m.loc[m, col]) for col in ("Pcs", "Weight", "Sale/Sold Amount $", "Rap Total")]
            if c > 0:
                monthly_rates.append((m, a / c))
        else:
            p = c = a = rt = 0.0
        sr_rows[m] = _fmt_sr(p, c, a, rt)
    sr_rows["Grand Total"] = _fmt_sr(
        float(q_m["Pcs"].sum()),
        float(q_m["Weight"].sum()),
        float(q_m["Sale/Sold Amount $"].sum()),
        float(q_m["Rap Total"].sum()),
    )
    html = render_styled_report_table(
        pd.DataFrame(sr_rows), "Search Result wise Monthly Sold Goods", highlight_total_col=True
    )
    return html, monthly_rates


@st.cache_data(show_spinner=False, max_entries=32)
def _cached_sold_breakdown_html(io_sig, sel_soh_t: tuple, min_w, max_w) -> str:
    sdf = _cached_sales_bundle(io_sig)["sdf"]
    if sdf.empty:
        return ""
    sf = sdf[sdf["Handler"].isin(sel_soh_t)] if sel_soh_t else sdf
    sf = apply_weight_range(sf, "Weight", min_w, max_w)
    if sf.empty:
        return ""
    brk_specs = [
        ("Monthly Selling Summary", "Month", MONTHS_LIST, "Avg. Sold Disc. %", "Avg. Price $/Cts", "Cost to Sold Amt. $ Diff."),
        ("Shape wise Sold", "Shape", SHAPE_ORDER, "Avg. Sold Disc. %", "Avg. Price $/Cts", "Cost to Sale Diff %"),
        ("Size wise Sold", "Size", SIZE_ORDER_GIO, "Avg. Sold Disc. %", "Avg. Price $/Cts", "Cost to Sale Diff %"),
        ("Color wise Sold", "Color", COLOR_ORDER, "Avg. Sold Disc. %", "Avg. Price $/Cts", "Cost to Sale Diff %"),
        ("Clarity wise Sold", "Clarity", CLARITY_ORDER, "Avg. Sold Disc. %", "Avg. Price $/Cts", "Cost to Sale Diff %"),
    ]
    parts = []
    for t_lbl, c_grp, ord_l, d_c, r_c, df_c in brk_specs:
        df_st = build_sold_breakdown_df(sf, c_grp, ord_l, d_c, r_c, df_c)
        fmt_m = {
            "Pcs": "int", "Weight": "wt", "Avg. Size": "wt",
            d_c: "pct", r_c: "cur", "Sold Amount $": "cur",
            "Cost Amount $": "cur", df_c: "pct",
        }
        parts.append(render_styled_report_table(df_st, t_lbl, fmt_m, {d_c, df_c}))
    return "".join(parts)


@st.cache_data(show_spinner=False, max_entries=8)
def _cached_total_pl_bundle(io_sig, rev_sig, wl_sig, man_sig, latest_m_lbl: str, cache_ver: str = APP_CACHE_VER) -> tuple:
    df_io = load_parquet(IO_FILE, norm_color=True)
    if df_io.empty:
        return "", 0.0, 0.0
    df_rev = load_parquet(REVAL_FILE, norm_color=True)
    df_man = load_parquet(MANUAL_FILE)
    ord_h = _cached_master_meta(io_sig, rev_sig, wl_sig, man_sig)["ordered_h"]

    out_g = df_io[df_io["Status Type"] == "Outward"].groupby("Handler", sort=False, observed=True)[
        ["Pcs", "Weight", "Cost Amount $", "Sale/Sold Amount $"]
    ].sum()
    out_g.index = out_g.index.astype(str)
    rev_m = (
        {
            str(k): float(v)
            for k, v in df_rev.groupby("Handler", sort=False, observed=True)["PL Amount$"].sum().items()
        }
        if (not df_rev.empty and "PL Amount$" in df_rev.columns)
        else {}
    )
    exp_t = (
        float(df_man["Expense ($)"].sum())
        if (not df_man.empty and "Expense ($)" in df_man.columns)
        else 0.0
    )

    pl_rows = []
    for h in ord_h:
        if h in out_g.index:
            pcs, wt, cost, sold = [float(out_g.loc[h, c]) for c in ("Pcs", "Weight", "Cost Amount $", "Sale/Sold Amount $")]
        else:
            pcs = wt = cost = sold = 0.0
        srev = rev_m.get(h, 0.0)
        if pcs > 0 or abs(srev) > 0:
            pl = sold - cost
            plc = pl + srev
            pl_rows.append({
                "Handler": h,
                "Pcs": pcs,
                "Weight": wt,
                "Cost Amount $": cost,
                "Sold Amount $": sold,
                "P/L Amount": pl,
                "P/L %": (pl / cost * 100.0) if cost else 0.0,
                "Stock Revaluation $(+/-)": srev,
                "Profit Margin Impact %": (srev / sold * 100.0) if sold else 0.0,
                "P/L Comp With S.REV $": plc,
                "Per(%)": (plc / sold * 100.0) if sold else 0.0,
            })

    df_pl = pd.DataFrame(pl_rows)
    if df_pl.empty:
        return "", 0.0, exp_t

    gc = df_pl["Cost Amount $"].sum()
    gs = df_pl["Sold Amount $"].sum()
    gr = df_pl["Stock Revaluation $(+/-)"].sum()
    gp = gs - gc
    gcomp = gp + gr
    df_pl = pd.concat(
        [
            df_pl,
            pd.DataFrame([{
                "Handler": "Grand Total",
                "Pcs": df_pl["Pcs"].sum(),
                "Weight": df_pl["Weight"].sum(),
                "Cost Amount $": gc,
                "Sold Amount $": gs,
                "P/L Amount": gp,
                "P/L %": (gp / gc * 100.0) if gc else 0.0,
                "Stock Revaluation $(+/-)": gr,
                "Profit Margin Impact %": (gr / gs * 100.0) if gs else 0.0,
                "P/L Comp With S.REV $": gcomp,
                "Per(%)": (gcomp / gs * 100.0) if gs else 0.0,
            }]),
        ],
        ignore_index=True,
    )
    pl_fmt = {
        "Pcs": "int", "Weight": "wt", "Cost Amount $": "cur", "Sold Amount $": "cur",
        "P/L Amount": "cur", "P/L %": "pct", "Stock Revaluation $(+/-)": "cur",
        "Profit Margin Impact %": "pct", "P/L Comp With S.REV $": "cur", "Per(%)": "pct",
    }
    pl_signed = {
        "P/L Amount", "P/L %", "Stock Revaluation $(+/-)",
        "Profit Margin Impact %", "P/L Comp With S.REV $", "Per(%)",
    }
    html = render_styled_report_table(
        df_pl,
        f"LAXMI DIAMOND PVT. LTD. — Total Stock & Revaluation P/L (Updated till {latest_m_lbl})",
        pl_fmt,
        pl_signed,
        center_title=True,
    )
    return html, float(gcomp), exp_t


@st.cache_data(show_spinner=False, max_entries=4)
def _cached_audit_bundle(io_sig) -> dict:
    df_io = load_parquet(IO_FILE, norm_color=True)
    if df_io.empty:
        return {}
    mh = int((df_io["Handler"].astype(str).str.strip() == "").sum())
    zr = int((df_io["Rap $"] <= 0).sum())
    dp = int(df_io.duplicated(subset=["Month", "Status", "Stone ID"]).sum())
    stbl = df_io.groupby(["Month", "Status", "Status Type"], as_index=False, sort=False, observed=True).agg(
        Pcs=("Pcs", "sum"),
        Weight=("Weight", "sum"),
        Cost_Amt=("Cost Amount $", "sum"),
        Sold_Amt=("Sale/Sold Amount $", "sum"),
    )
    stbl["Month"] = stbl["Month"].astype(str)
    stbl["Status"] = stbl["Status"].astype(str)
    stbl["Status Type"] = stbl["Status Type"].astype(str)
    stbl["__mo"] = stbl["Month"].map({m: i for i, m in enumerate(MONTHS_LIST)}).fillna(999)
    stbl["__so"] = stbl["Status"].map({s: i for i, s in enumerate(STATUS_ORDER)}).fillna(999)
    stbl = stbl.sort_values(["__mo", "__so", "Status"]).drop(columns=["__mo", "__so"]).reset_index(drop=True)
    stbl_disp = pd.concat(
        [
            stbl,
            pd.DataFrame([{
                "Month": "Grand Total",
                "Status": "",
                "Status Type": "",
                "Pcs": stbl["Pcs"].sum(),
                "Weight": stbl["Weight"].sum(),
                "Cost_Amt": stbl["Cost_Amt"].sum(),
                "Sold_Amt": stbl["Sold_Amt"].sum(),
            }]),
        ],
        ignore_index=True,
    )
    return {
        "rows": len(df_io),
        "cts": float(df_io["Weight"].sum()),
        "cost": float(df_io["Cost Amount $"].sum()),
        "sold": float(df_io["Sale/Sold Amount $"].sum()),
        "mh": mh,
        "zr": zr,
        "dp": dp,
        "html": render_styled_report_table(
            stbl_disp,
            "Breakdown by Month & Status",
            {"Pcs": "int", "Weight": "wt", "Cost_Amt": "cur", "Sold_Amt": "cur"},
        ),
    }


_IO_SIG = _file_sig(IO_FILE)
_STK_SIG = _file_sig(STOCK_FILE)
_REV_SIG = _file_sig(REVAL_FILE)
_WL_SIG = _file_sig(WL_FILE)
_MAN_SIG = _file_sig(MANUAL_FILE)

df_io_master = load_parquet(IO_FILE, norm_color=True)
df_stock_master = load_parquet(STOCK_FILE, norm_color=True)
df_reval_master = load_parquet(REVAL_FILE, norm_color=True)
df_wl_master = load_parquet(WL_FILE)
df_manual_master = load_parquet(MANUAL_FILE)
df_upload_logs = load_parquet(LOG_FILE)

has_io = not df_io_master.empty
_meta = _cached_master_meta(_IO_SIG, _REV_SIG, _WL_SIG, _MAN_SIG) if has_io else {"ordered_months": [], "ordered_h": [], "days_el": 15, "gio_dims": {}}
ordered_months = _meta["ordered_months"]
first_m = ordered_months[0] if ordered_months else MONTHS_LIST[0]
latest_m = ordered_months[-1] if ordered_months else MONTHS_LIST[0]

is_admin = is_admin_unlocked()

st.session_state.setdefault("sb_month_sel", latest_m if latest_m in MONTHS_LIST else MONTHS_LIST[0])
st.session_state.setdefault("up_month_sel", st.session_state["sb_month_sel"])


def _sync_month(src_key):
    val = st.session_state[src_key]
    st.session_state["sb_month_sel"] = val
    st.session_state["up_month_sel"] = val


if is_admin:
    st.sidebar.markdown('<div class="sb-sec-title">☁️ Permanent Cloud DB</div>', unsafe_allow_html=True)
    if _CLOUD_TOKEN and _CLOUD_REPO:
        if _CLOUD_BOOT_STATUS.get("error"):
            st.sidebar.markdown(
                f'<div class="sb-pill sb-pill-err">❌ {escape(_CLOUD_BOOT_STATUS["error"][:120])}</div>',
                unsafe_allow_html=True,
            )
        else:
            st.sidebar.markdown(
                f'<div class="sb-pill sb-pill-ok" title="{escape(_CLOUD_REPO)}">🟢 <code>{escape(_CLOUD_REPO)}</code></div>',
                unsafe_allow_html=True,
            )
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
        st.sidebar.markdown(
            '<div class="sb-pill sb-pill-warn">⚠️ Cloud DB not connected (Add Secrets)</div>',
            unsafe_allow_html=True,
        )

    _admin_btn_lbl = "🔓 Admin Unlocked · Lock" if is_admin else "🔒 Admin Locked"
    st.sidebar.button(
        _admin_btn_lbl,
        use_container_width=True,
        key="btn_lock_admin",
        help="Admin Mode Active — Click to Lock & Exit Admin",
        on_click=_lock_admin,
    )

    st.sidebar.divider()
    st.sidebar.markdown('<div class="sb-sec-title">⚙️ Global Controls</div>', unsafe_allow_html=True)
    selected_month = st.sidebar.selectbox(
        "Select Active Month",
        MONTHS_LIST,
        key="sb_month_sel",
        on_change=_sync_month,
        args=("sb_month_sel",),
    )
    cl_def = (
        "Nov'2025-26"
        if selected_month == "Nov'2026-27"
        else MONTHS_LIST[max(0, MONTHS_LIST.index(selected_month) - 1)]
    )
    selected_cl_month = st.sidebar.text_input("Closing / Prev Month (Cl. Month)", value=cl_def)
    replace_mode = st.sidebar.checkbox(
        "Replace existing (Month & Status)",
        value=True,
        help="Prevents duplicates if you re-upload a corrected file.",
    )

    st.sidebar.divider()
    st.sidebar.markdown('<div class="sb-sec-title">📦 Parquet Storage Status</div>', unsafe_allow_html=True)
    _stat_rows_html = []
    for lbl, df_x, fp in [
        ("Inward/Outward", df_io_master, IO_FILE),
        ("Current Stock", df_stock_master, STOCK_FILE),
        ("Revaluation", df_reval_master, REVAL_FILE),
        ("Weight Loss", df_wl_master, WL_FILE),
    ]:
        _stat_rows_html.append(
            f'<div class="sb-stat-row">'
            f'<span class="sb-stat-lbl">{escape(lbl)}</span>'
            f'<span class="sb-stat-val">{len(df_x):,} <span class="sb-stat-sz">({file_mb(fp)})</span></span>'
            f'</div>'
        )
    _stat_rows_html.append(
        f'<div class="sb-stat-row">'
        f'<span class="sb-stat-lbl">Expense/Interest</span>'
        f'<span class="sb-stat-val">{len(df_manual_master):,} <span class="sb-stat-sz">rows</span></span>'
        f'</div>'
    )
    st.sidebar.markdown(
        f'<div class="sb-stat-card">{"".join(_stat_rows_html)}</div>',
        unsafe_allow_html=True,
    )

    active_tpl = find_master_template()
else:
    selected_month = latest_m
    selected_cl_month = ""
    replace_mode = True
    active_tpl = None
    st.markdown(
        """<style>
        header[data-testid="stHeader"],
        header[data-testid="stHeader"] div[data-testid="stToolbar"],
        div[data-testid="stToolbarActions"],
        div[data-testid="stActionButton"],
        div[data-testid="stMainMenu"],
        div[data-testid="stAppDeployButton"],
        .stAppDeployButton,
        #MainMenu,
        section[data-testid="stSidebar"],
        div[data-testid="collapsedControl"],
        div[data-testid="stSidebarCollapsedControl"],
        button[data-testid="stExpandSidebarButton"] {
            display: none !important;
            visibility: hidden !important;
        }
        .block-container, div[data-testid="stMainBlockContainer"] {
            padding: 1.05rem 1.5rem 0 1.5rem !important;
        }
        div[class*="st-key-scroll-body-reports-"] {
            height: calc(100vh - 155px) !important;
            max-height: calc(100vh - 155px) !important;
        }
        </style>""",
        unsafe_allow_html=True,
    )


if is_admin:
    if any(_get_query_param_str(p) for p in ("admin", "key", "token", "k")):
        _clear_auth_query_params()
    is_viewer_allowed = True
elif _is_admin_url_requested():
    is_viewer_allowed = False
else:
    is_viewer_allowed = _check_and_unlock_viewer()

_header_pill_txt = f"Active Period: {escape(selected_month)}" if (is_admin or is_viewer_allowed) else "🔒 Restricted Access"

# ==============================================================================
# MAIN PAGE EXECUTIVE BRAND HEADER & ROLE-BASED TOP NAVIGATION
# ==============================================================================
st.markdown(
    f"""<div class="app-brand-bar">
        <div class="app-brand-left">
            <div class="app-brand-logo"><span class="logo-dark">{APP_LOGO_SVG}</span><span class="logo-light">{APP_LOGO_SVG_LIGHT}</span></div>
            <div>
                <div class="app-brand-title">Diamond Handlers Analytics</div>
                <div class="app-brand-sub">Inventory, Ledger &amp; Performance Intelligence</div>
            </div>
        </div>
        <div class="app-brand-pill">{_header_pill_txt}</div>
    </div>""",
    unsafe_allow_html=True,
)

if not is_admin and _is_admin_url_requested():
    render_admin_login_screen()
    st.stop()

if not is_admin and not is_viewer_allowed:
    render_viewer_access_screen()
    st.stop()


def _set_main_tab(lbl):
    st.session_state["active_main_tab"] = lbl


def _set_sub_tab(lbl):
    st.session_state["active_sub_tab"] = lbl


if is_admin:
    if st.session_state.get("active_main_tab") not in MAIN_TABS:
        st.session_state["active_main_tab"] = MAIN_TABS[3]
    if st.session_state.get("active_sub_tab") not in REPORT_SUB_TABS:
        st.session_state["active_sub_tab"] = REPORT_SUB_TABS[0]

    with st.container(key="nav-main-bar"):
        m_cols = st.columns([1.3, 1.3, 1.1, 1.2], vertical_alignment="center")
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
else:
    active_main = MAIN_TABS[3]
    st.session_state["active_main_tab"] = MAIN_TABS[3]
    if st.session_state.get("active_sub_tab") not in VIEWER_REPORT_TABS:
        st.session_state["active_sub_tab"] = VIEWER_REPORT_TABS[0]

    with st.container(key="nav-sub-bar"):
        s_cols = st.columns([0.8, 1.45, 1.1, 1.35, 0.7, 1.6], vertical_alignment="center")
        for i, s_lbl in enumerate(VIEWER_REPORT_TABS):
            s_cols[i].button(
                s_lbl,
                key=f"nav_sub_btn_{i}",
                type="primary" if st.session_state["active_sub_tab"] == s_lbl else "secondary",
                use_container_width=True,
                on_click=_set_sub_tab,
                args=(s_lbl,),
            )
    active_sub = st.session_state["active_sub_tab"]
    scroll_box = st.container(border=False, key=f"scroll-body-reports-{VIEWER_REPORT_TABS.index(active_sub)}")


if active_main == MAIN_TABS[1] or (
    active_main == MAIN_TABS[3]
    and active_sub in (REPORT_SUB_TABS[1], REPORT_SUB_TABS[2], REPORT_SUB_TABS[3], REPORT_SUB_TABS[4])
):
    _mount_slicer_drag_bridge()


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
            st.selectbox(
                "Select Upload Month",
                MONTHS_LIST,
                key="up_month_sel",
                on_change=_sync_month,
                args=("up_month_sel",),
            )
        with up_h3:
            st.text_input("Prev / Cl. Month (Auto)", value=selected_cl_month, disabled=True)

        st.info("Attached files stay remembered on refresh. Merged datasets & original files auto-sync to your Permanent Cloud DB.")

        upload_defs = [
            (0, "Opening Stock", "opening", "1. Opening Stock (1st Month Only)", ["xlsx", "xls", "csv"], "up_1"),
            (0, "Current / Closing Stock", "curr_stock", "2. Current / Closing Stock (Auto-links Closing, Next Opening & Stock Summary)", ["xlsx", "xls", "csv"], "up_2"),
            (0, "New Inward", "inward", "3. New Inward (Multiple allowed)", ["xlsx", "xls", "csv"], "up_3"),
            (1, "Sales Invoice", "sales", "4. Sales Invoice", ["xlsx", "xls", "csv"], "up_4"),
            (1, "Transfer (+)", "trn_plus", "5. Transfer (+) [Uses Handler To]", ["xlsx", "xls", "csv"], "up_5"),
            (1, "Transfer (-)", "trn_minus", "6. Transfer (-) [Uses Handler From]", ["xlsx", "xls", "csv"], "up_6"),
            (2, "Purchase", "purchase", "7. Purchase", ["xlsx", "xls", "csv"], "up_7"),
            (2, "Stock Revaluation", "reval", "8. Stock Revaluation (.csv / .xlsx)", ["csv", "xlsx", "xls"], "up_8"),
            (2, "Weight Loss", "wl", "9. Weight Loss (.xlsx / .xls)", ["xlsx", "xls"], "up_9"),
        ]
        u_cols = st.columns(3)
        slots = {}
        for col_i, cat_lbl, slot_k, widget_lbl, ftypes, wkey in upload_defs:
            wf = u_cols[col_i].file_uploader(widget_lbl, type=ftypes, accept_multiple_files=True, key=wkey)
            slots[cat_lbl] = sync_persistent_uploads(slot_k, wf)

        att = [f"**{lbl}:** {', '.join(x['name'] for x in fl)}" for lbl, fl in slots.items() if fl]
        if att:
            st.caption("📎 **Currently Attached (Survives Page Refresh):** " + " | ".join(att))

        with st.container(key="compact-row-upload"):
            process_clicked = st.button("🚀 Fast Process, Merge & Sync to Cloud DB", type="primary", key="btn_process_merge")
            st.button("🗑️ Clear Attached", key="btn_clear_attached", on_click=clear_persistent_uploads)

        if process_clicked:
            new_io, new_logs, msgs, warns = [], [], [], []
            m_lbl = "Replace" if replace_mode else "Append"
            ts = _now_ist_str()
            n_idx = MONTHS_LIST.index(selected_month) + 1
            next_m = MONTHS_LIST[n_idx] if n_idx < len(MONTHS_LIST) else f"Next_{selected_month}"

            io_specs = [
                ("Opening Stock", slots["Opening Stock"], lambda f: parse_opening_closing(f, selected_month, selected_cl_month, "Opening"), "Cost Amount $"),
                ("New Inward", slots["New Inward"], lambda f: parse_inward(f, selected_month, selected_cl_month), "Cost Amount $"),
                ("Sales Invoice", slots["Sales Invoice"], lambda f: parse_sales(f, selected_month, selected_cl_month), "Sale/Sold Amount $"),
                ("Transfer (+)", slots["Transfer (+)"], lambda f: parse_transfer(f, "Transfer (+)", selected_month, selected_cl_month), "Cost Amount $"),
                ("Transfer (-)", slots["Transfer (-)"], lambda f: parse_transfer(f, "Transfer (-)", selected_month, selected_cl_month), "Sale/Sold Amount $"),
                ("Purchase", slots["Purchase"], lambda f: parse_purchase(f, selected_month, selected_cl_month), "Cost Amount $"),
            ]
            with st.spinner("Fast parsing, merging, backing up originals & syncing to Cloud DB..."):
                try:
                    for cat, flist, fn_p, amt_col in io_specs:
                        for f in flist:
                            df_p = fn_p(f)
                            new_io.append(df_p)
                            new_logs.append(_log_and_store_raw(f, ts, selected_month, cat, len(df_p), df_p["Weight"].sum(), df_p[amt_col].sum(), m_lbl, warns))
                            msgs.append(f"✅ {cat} ({f['name']}): {len(df_p):,} rows")

                    if slots["Current / Closing Stock"]:
                        stk_fr = []
                        for f in slots["Current / Closing Stock"]:
                            df_p = parse_current_stock(f, selected_month)
                            stk_fr.append(df_p)
                            new_io.append(stock_to_closing_io(df_p, next_m, selected_month))
                            new_logs.append(_log_and_store_raw(f, ts, selected_month, "Current / Closing Stock", len(df_p), df_p["Weight"].sum(), df_p["Cost Amount $"].sum(), m_lbl, warns))
                            msgs.append(
                                f"✅ Current / Closing Stock ({f['name']}): {len(df_p):,} rows "
                                f"(Updated Stock Summary + Linked as {selected_month} Closing & {next_m} Opening)"
                            )
                        df_stock_master = pd.concat(stk_fr, ignore_index=True)
                        ok, msg = save_parquet(df_stock_master, STOCK_FILE)
                        if ok and _CLOUD_TOKEN:
                            msgs.append("☁️ Current Stock synced permanently to Cloud DB")
                        elif not ok:
                            warns.append(f"Current Stock Cloud Sync: {msg}")

                    if new_io:
                        df_io_master = upsert_master(
                            df_io_master, pd.concat(new_io, ignore_index=True), ["Month", "Status"], replace_mode
                        )
                        ok, msg = save_parquet(df_io_master, IO_FILE)
                        if ok and _CLOUD_TOKEN:
                            msgs.append("☁️ Inward/Outward synced permanently to Cloud DB")
                        elif not ok:
                            warns.append(f"Inward/Outward Cloud Sync: {msg}")

                    extra_specs = [
                        ("Stock Revaluation", slots["Stock Revaluation"], lambda f: parse_revaluation(f, selected_month, df_stock=df_stock_master, df_io=df_io_master), df_reval_master, REVAL_FILE, "Dia. Cts", "PL Amount$"),
                        ("Weight Loss", slots["Weight Loss"], lambda f: parse_weight_loss(f, selected_month, df_io_master), df_wl_master, WL_FILE, "Loss Cts.", "New Amt $"),
                    ]
                    for cat, flist, fn_p, m_df, fp, w_col, a_col in extra_specs:
                        if flist:
                            fr_l = []
                            for f in flist:
                                df_p = fn_p(f)
                                fr_l.append(df_p)
                                w_sum = df_p[w_col].sum() if w_col in df_p.columns else 0.0
                                a_sum = df_p[a_col].sum() if a_col in df_p.columns else 0.0
                                new_logs.append(_log_and_store_raw(f, ts, selected_month, cat, len(df_p), w_sum, a_sum, m_lbl, warns))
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
            log_months = ["All Months"] + order_values(df_upload_logs["Month"].unique(), MONTHS_LIST)
            sel_log_m = lf1.selectbox("Month Filter", log_months, index=0, key="log_filter_month")
            log_search = lf2.text_input(
                "Search Month / File Name / Category",
                value="",
                placeholder="e.g. Nov, Nov'2026-27, Sales, Inward...",
                key="log_search_txt",
            )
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

            if sel_log_m != "All Months":
                matched_months = [sel_log_m]
            elif log_search.strip() and not log_view.empty:
                matched_months = log_view["Month"].dropna().astype(str).unique().tolist()
            else:
                matched_months = [selected_month]

            if log_view.empty:
                st.warning("No uploaded files match your search.")
            else:
                cspec = [0.45, 1.4, 0.95, 1.2, 2.45, 0.65, 0.8, 1.1, 0.5, 0.5]
                with st.container(border=True):
                    hc = st.columns(cspec)
                    hdrs = ["Sr.", "Upload Date & Time", "Month", "Category", "File Name", "Rows", "Cts", "Amount $", "⬇️", "🗑️"]
                    for ci, hl in enumerate(hdrs):
                        hc[ci].markdown(
                            f"<div style='font-size:12px;font-weight:700;color:var(--log-hdr);padding:4px 0;border-bottom:1px solid var(--log-border);'>{hl}</div>",
                            unsafe_allow_html=True,
                        )
                    auto_ready = len(log_view) <= 15
                    r_skey = st.session_state.get("ready_raw_dl_key", "")
                    for r_idx, r_lg in enumerate(log_view.to_dict("records")):
                        rc = st.columns(cspec, vertical_alignment="center")
                        oi = int(r_lg["__orig_idx"])
                        ofn = str(r_lg["File Name"])
                        sk = str(r_lg.get("Stored File", "")).strip()
                        rc[0].markdown(f"<span style='font-size:12.5px;color:var(--log-txt);'>{int(r_lg['Sr. No.'])}</span>", unsafe_allow_html=True)
                        rc[1].markdown(f"<span style='font-size:12px;color:var(--log-txt);'>{r_lg['Upload Date & Time']}</span>", unsafe_allow_html=True)
                        rc[2].markdown(f"<span style='font-size:12px;color:var(--log-txt);'>{r_lg['Month']}</span>", unsafe_allow_html=True)
                        rc[3].markdown(f"<span style='font-size:12px;color:var(--log-hdr);'>{r_lg['Category']}</span>", unsafe_allow_html=True)
                        rc[4].markdown(f"<span style='font-size:12.5px;color:var(--log-strong);font-weight:600;'>{escape(ofn)}</span>", unsafe_allow_html=True)
                        rc[5].markdown(f"<span style='font-size:12px;color:var(--log-txt);'>{int(float(r_lg.get('Rows', 0) or 0)):,}</span>", unsafe_allow_html=True)
                        rc[6].markdown(f"<span style='font-size:12px;color:var(--log-txt);'>{float(r_lg.get('Weight (Cts)', 0) or 0):,.2f}</span>", unsafe_allow_html=True)
                        rc[7].markdown(f"<span style='font-size:12px;color:var(--log-txt);'>$ {float(r_lg.get('Amount ($)', 0) or 0):,.2f}</span>", unsafe_allow_html=True)

                        if not sk or sk in ("nan", "None"):
                            rc[8].button("—", key=f"no_dl_{oi}_{r_idx}", disabled=True, help="Re-upload once to enable download")
                        else:
                            lrp = os.path.join(RAW_DIR, sk)
                            lrp_sig = _file_sig(lrp)
                            if lrp_sig is not None and ((auto_ready and lrp_sig[1] <= 2 * 1024 * 1024) or r_skey == sk):
                                rb = _read_local_file_bytes(lrp, lrp_sig)
                                rc[8].download_button(
                                    "⬇️", data=rb, file_name=ofn, mime="application/octet-stream",
                                    key=f"row_dl_{oi}_{sk}", help=f"Download {ofn}",
                                )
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

            m_fn = "_".join(matched_months).replace("'", "")
            lc1, lc2, lc3, lc4, lc5 = st.columns([1.6, 2.0, 2.3, 1.2, 0.9])
            csv_cols = [c for c in log_view.columns if c not in ("Stored File", "__orig_idx")]
            lc1.download_button(
                "⬇️ Download Upload Log (CSV)",
                data=log_view[csv_cols].to_csv(index=False).encode("utf-8"),
                file_name=f"Upload_Log_{m_fn}.csv",
                mime="text/csv",
                use_container_width=True,
                key="dl_upload_log_csv",
            )
            with lc2:
                if not log_view.empty and st.button(
                    "📦 All Filtered Original Files (.zip)", use_container_width=True, key="btn_prep_orig_zip"
                ):
                    zb, cnt, seen = io.BytesIO(), 0, set()
                    with st.spinner("Collecting original files from Cloud DB..."):
                        with zipfile.ZipFile(zb, "w", zipfile.ZIP_DEFLATED) as zf:
                            for r_lg in log_view.to_dict("records"):
                                sk = str(r_lg.get("Stored File", "")).strip()
                                ofn = str(r_lg["File Name"])
                                if sk and sk not in ("nan", "None"):
                                    rb = cloud_db_fetch_raw_file(sk)
                                    if rb:
                                        an = ofn if ofn not in seen else sk
                                        seen.add(an)
                                        zf.writestr(an, rb)
                                        cnt += 1
                    if cnt:
                        st.session_state["orig_zip_bytes"] = zb.getvalue()
                        st.session_state["orig_zip_name"] = f"Original_Files_{m_fn}.zip"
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
                _render_monthly_merge_controls(matched_months, "", use_full_width=True)
            if lc4.button("🧹 Clean Duplicates", use_container_width=True, key="btn_dedup_upload_log"):
                df_upload_logs = df_upload_logs.drop_duplicates(
                    subset=["Month", "Category", "File Name"], keep="last"
                ).reset_index(drop=True)
                save_parquet(df_upload_logs, LOG_FILE)
                st.rerun()
            if lc5.button("🗑️ Clear Log", use_container_width=True, key="btn_clear_upload_log"):
                df_upload_logs = pd.DataFrame(columns=UPLOAD_LOG_COLS)
                save_parquet(df_upload_logs, LOG_FILE)
                st.rerun()

        if df_upload_logs.empty and (not df_io_master.empty or not df_stock_master.empty):
            with st.container(key="compact-row-merge-empty"):
                _render_monthly_merge_controls(matched_months, "_empty", use_full_width=False)

    # --------------------------------------------------------------------------
    # TAB 2: MANUAL EXPENSE & INTEREST ENTRY + MONTH-WISE SUMMARY
    # --------------------------------------------------------------------------
    elif active_main == MAIN_TABS[1]:
        if "man_save_msg" in st.session_state:
            st.success(st.session_state.pop("man_save_msg"))

        man_top1, man_top2 = st.columns([2, 3], vertical_alignment="bottom")
        with man_top1:
            def_idx = MONTHS_LIST.index(selected_month) if selected_month in MONTHS_LIST else 0
            man_entry_month = st.selectbox(
                "Select Month for Entry / Edit", MONTHS_LIST, index=def_idx, key="manual_entry_month_sel"
            )

        extra_h = list(df_io_master["Handler"].unique()) if not df_io_master.empty else []
        handlers_sorted = order_values(list(DEFAULT_HANDLERS) + extra_h, DEFAULT_HANDLERS)

        if not df_manual_master.empty:
            ex_m = df_manual_master[df_manual_master["Month"] == man_entry_month][["Handler", "Expense ($)", "Interest ($)"]]
        else:
            ex_m = pd.DataFrame(columns=["Handler", "Expense ($)", "Interest ($)"])

        edf = pd.DataFrame({"Handler": handlers_sorted}).merge(ex_m, on="Handler", how="left").fillna(0.0)
        man_top2.markdown(
            render_kpi_strip([
                (f"Saved Expense ({man_entry_month})", f"$ {edf['Expense ($)'].sum():,.2f}", "neu"),
                (f"Saved Interest ({man_entry_month})", f"$ {edf['Interest ($)'].sum():,.2f}", "neu"),
            ], inline=True),
            unsafe_allow_html=True,
        )

        st.subheader(f"Manual Expense & Interest Entry — {man_entry_month}")
        edited = st.data_editor(
            edf,
            use_container_width=True,
            hide_index=True,
            disabled=["Handler"],
            key=f"manual_data_editor_{man_entry_month}",
            column_config={
                "Expense ($)": st.column_config.NumberColumn("Expense ($)", format="$%.2f", step=10.0),
                "Interest ($)": st.column_config.NumberColumn("Interest ($)", format="$%.2f", step=10.0),
            },
        )
        if st.button(f"💾 Save Expense & Interest ({man_entry_month})", type="primary", key="btn_save_manual"):
            edited_out = edited.assign(Month=man_entry_month)
            df_manual_master = upsert_master(
                df_manual_master,
                edited_out[["Month", "Handler", "Expense ($)", "Interest ($)"]],
                ["Month", "Handler"],
                True,
            )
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
            saved_m = order_values(df_manual_master["Month"].unique(), MONTHS_LIST)
            sel_man_m = render_slicer("Month Filter (Controls Summary Below)", saved_m, "slicer_man_month", cols_per_row=4)
            man_filt = df_manual_master[df_manual_master["Month"].isin(sel_man_m)] if sel_man_m else df_manual_master
            m_lbl_disp = ", ".join(sel_man_m) if sel_man_m else "All Months"

            def _man_grp(col_g, ord_g):
                g = man_filt.groupby(col_g, as_index=False, sort=False, observed=True)[["Expense ($)", "Interest ($)"]].sum()
                g = sort_by_order(g, col_g, ord_g, secondary_col=col_g)
                tot_row = {
                    col_g: "Grand Total",
                    "Expense ($)": g["Expense ($)"].sum(),
                    "Interest ($)": g["Interest ($)"].sum(),
                }
                return pd.concat([g, pd.DataFrame([tot_row])], ignore_index=True)

            cur_fmt = {"Expense ($)": "cur", "Interest ($)": "cur"}
            mc_t1, mc_t2 = st.columns(2)
            mc_t1.markdown(
                render_styled_report_table(_man_grp("Month", MONTHS_LIST), f"Month-wise Expense & Interest ({m_lbl_disp})", cur_fmt),
                unsafe_allow_html=True,
            )
            mc_t2.markdown(
                render_styled_report_table(_man_grp("Handler", DEFAULT_HANDLERS), f"Handler-wise Expense & Interest ({m_lbl_disp})", cur_fmt),
                unsafe_allow_html=True,
            )
            csv_slug = m_lbl_disp.replace("'", "").replace(", ", "_").replace(" ", "_")
            st.download_button(
                "⬇️ Download Filtered Expense & Interest (CSV)",
                data=man_filt[["Month", "Handler", "Expense ($)", "Interest ($)"]].to_csv(index=False).encode("utf-8"),
                file_name=f"Expense_Interest_{csv_slug}.csv",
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
            aud = _cached_audit_bundle(_IO_SIG)
            st.markdown(
                render_kpi_strip([
                    ("Total Merged Rows", f"{aud['rows']:,}", "neu"),
                    ("Total Carats", f"{aud['cts']:,.2f}", "neu"),
                    ("Total Cost ($)", f"${aud['cost']:,.2f}", "neu"),
                    ("Total Sale/Sold ($)", f"${aud['sold']:,.2f}", "neu"),
                ]),
                unsafe_allow_html=True,
            )

            if aud["mh"] or aud["zr"] or aud["dp"]:
                st.warning(
                    f"Data Audit Alerts — Missing Handler: {aud['mh']:,} | Zero Rap $: {aud['zr']:,} | Duplicate Stone IDs: {aud['dp']:,}"
                )
            else:
                st.success("All Data Quality Checks Passed (Zero duplicates, zero missing handlers).")

            st.markdown(aud["html"], unsafe_allow_html=True)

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

        st.divider()
        st.subheader("🔗 Secret Viewer Share Link (Auto-Clean URL)")
        _cur_vtok = _get_viewer_token()
        if _cur_vtok:
            st.success("🟢 **Viewer Token Lock Active:** Direct link blocked. Only the secret link below opens the report, and `?key=...` auto-hides from the address bar immediately.")
            st.code(f"{APP_PUBLIC_BASE_URL}/?key={urllib.parse.quote(_cur_vtok, safe='')}", language=None)
            st.caption("To revoke old shared links anytime, just change `VIEWER_TOKEN` in Streamlit Secrets.")
        else:
            st.info(
                "Viewer Token Lock is currently OFF (direct link is open). "
                "To lock viewer reports behind a secret auto-clearing link, add this line in **Manage app → Settings → Secrets**:"
            )
            st.code('VIEWER_TOKEN = "KP2026_Secret_9x4m"', language="toml")

    # --------------------------------------------------------------------------
    # TAB 4: REPORTS & PIVOT EXPORT (LEDGER + ALL 6 REPORT SUB-TABS)
    # --------------------------------------------------------------------------
    elif active_main == MAIN_TABS[3]:
        ordered_h = _meta.get("ordered_h", [])
        if _CLOUD_TOKEN and _CLOUD_REPO and not has_io and _CLOUD_BOOT_STATUS.get("error"):
            st.warning("⚠️ Cloud DB sync issue detected; showing available local data. Admin panel mathi 'Pull Latest from Cloud DB' try karo.")

        # SUB-TAB 0: LEDGER
        if active_sub == REPORT_SUB_TABS[0]:
            if not has_io:
                if is_admin:
                    st.info("Upload monthly files in Tab 1 to generate the Ledger automatically.")
                elif _CLOUD_BOOT_STATUS.get("error"):
                    st.warning("Data temporarily could not sync from storage. Please refresh in a minute.")
                else:
                    st.info("No Ledger data is available yet.")
            else:
                st.markdown(
                    _cached_ledger_html(_IO_SIG, _STK_SIG, _REV_SIG, _WL_SIG, _MAN_SIG, latest_m, APP_CACHE_VER),
                    unsafe_allow_html=True,
                )

        # SUB-TAB 1: GOODS IN-OUT SUMMARY
        elif active_sub == REPORT_SUB_TABS[1]:
            if not has_io:
                st.info("Upload monthly data in Tab 1 to view Goods In-Out Summary.")
            else:
                live_days_el = _calc_sales_days(df_io_master)
                st.markdown(
                    _cached_gio_static_html(_IO_SIG, _STK_SIG, _REV_SIG, _WL_SIG, _MAN_SIG, first_m, latest_m, live_days_el, APP_CACHE_VER),
                    unsafe_allow_html=True,
                )

                st.markdown("#### 🎛️ Handler × Month × Weight Slicers (Controls Size Breakdown Below)")
                sc1, sc2 = st.columns([3, 2])
                with sc1:
                    sel_gh = render_slicer("Handler", ordered_h, "slicer_gio_handler", cols_per_row=4)
                with sc2:
                    sel_gm = render_slicer("Month", ordered_months, "slicer_gio_month", cols_per_row=3)
                    sel_g_min, sel_g_max = render_weight_range_filter("gio_wt", "Weight Range (Cts)")

                gio_hs_html = _cached_gio_filtered_html(
                    _IO_SIG, _STK_SIG, _REV_SIG, _WL_SIG, _MAN_SIG, first_m,
                    tuple(sel_gh), tuple(sel_gm), sel_g_min, sel_g_max, live_days_el, APP_CACHE_VER,
                )
                if not gio_hs_html:
                    hl = ", ".join(sel_gh) if sel_gh else "All Handlers"
                    ml = ", ".join(sel_gm) if sel_gm else "All Months"
                    wl_lbl = format_weight_range_label(sel_g_min, sel_g_max)
                    wt_suf = f" | {wl_lbl}" if wl_lbl else ""
                    st.info(f"No data available for {hl} in {ml}{wt_suf}.")
                else:
                    st.markdown(gio_hs_html, unsafe_allow_html=True)

        # SUB-TAB 2: STOCK SUMMARY
        elif active_sub == REPORT_SUB_TABS[2]:
            if df_stock_master.empty:
                st.info("Upload Current / Closing Stock in Tab 1 (Box #2) to view Stock Summary.")
            else:
                stk_h, _ = _cached_stock_summary_html(_STK_SIG, (), None, None, APP_CACHE_VER)
                stk_s1, stk_s2 = st.columns([3, 2])
                with stk_s1:
                    sel_sh = render_slicer("Handler Slicer (Controls All 11 Stock Summary Tables)", stk_h, "slicer_stk_handler", cols_per_row=4)
                with stk_s2:
                    sel_s_min, sel_s_max = render_weight_range_filter("stk_wt", "Weight Range (Cts)")

                _, stk_html = _cached_stock_summary_html(_STK_SIG, tuple(sel_sh), sel_s_min, sel_s_max, APP_CACHE_VER)
                if not stk_html:
                    st.info("No Stock records match the selected Handler / Weight filters.")
                else:
                    st.markdown(stk_html, unsafe_allow_html=True)

        # SUB-TAB 3: REVALUATION BREAKUP
        elif active_sub == REPORT_SUB_TABS[3]:
            if df_reval_master.empty:
                st.info("Upload Stock Revaluation in Tab 1 (Box #8) to view Revaluation Breakup.")
            else:
                rev_h, rev_m, rev_s, shp_col = _cached_reval_opts(_REV_SIG)
                rs1, rs2 = st.columns([3, 2])
                with rs1:
                    sel_rh = render_slicer("Handler Slicer", rev_h, "slicer_rev_handler", cols_per_row=4)
                with rs2:
                    sel_rm = render_slicer("Month Slicer", rev_m, "slicer_rev_month", cols_per_row=3) if rev_m else []

                rs3, rs4 = st.columns([3, 2])
                with rs3:
                    sel_rs = render_slicer("Shape Slicer", rev_s, "slicer_rev_shape", cols_per_row=5) if shp_col else []
                with rs4:
                    sel_r_min, sel_r_max = render_weight_range_filter("rev_wt", "Weight Range (Cts)")

                r_kind, r_payload = _cached_reval_html(
                    _REV_SIG, tuple(sel_rh), tuple(sel_rm), tuple(sel_rs), sel_r_min, sel_r_max, selected_month
                )
                if r_kind == "empty":
                    st.info("No Revaluation records match the selected filters.")
                elif r_kind == "html":
                    st.markdown(r_payload, unsafe_allow_html=True)
                else:
                    st.dataframe(r_payload, use_container_width=True, hide_index=True)

        # SUB-TAB 4: SOLD
        elif active_sub == REPORT_SUB_TABS[4]:
            if not has_io:
                st.info("Upload Sales Invoice data in Tab 1 to view Sold Analysis.")
            else:
                s_bundle = _cached_sales_bundle(_IO_SIG)
                if s_bundle["sdf"].empty:
                    st.info("No Sales Invoice rows found yet.")
                else:
                    sr_opts = s_bundle["opts"]
                    st.markdown("#### 🔍 Search Result wise Monthly Sold Goods")
                    sr1, sr2, sr3 = st.columns([2, 1.4, 2])
                    with sr1:
                        sr_sh = render_slicer("Shape", sr_opts["Shape"], "sr_shape", cols_per_row=4)
                    with sr2:
                        sr_min_w, sr_max_w = render_weight_range_filter("sr_wt", "Weight Range (Cts)")
                    with sr3:
                        sr_cl = render_slicer("Color", sr_opts["Color"], "sr_color", cols_per_row=5)
                    sr4, sr5, sr6 = st.columns(3)
                    with sr4:
                        sr_cr = render_slicer("Clarity", sr_opts["Clarity"], "sr_clarity", cols_per_row=4)
                    with sr5:
                        sr_ct = render_slicer("Cut Group (RBC only)", sr_opts["Cut Group"], "sr_cut", cols_per_row=3)
                    with sr6:
                        sr_fl = render_slicer("Fluo", sr_opts["Fluo"], "sr_fluo", cols_per_row=3)

                    sr_html, monthly_rates = _cached_sold_search_result(
                        _IO_SIG, tuple(ordered_months),
                        tuple(sr_sh), tuple(sr_cl), tuple(sr_cr), tuple(sr_ct), tuple(sr_fl),
                        sr_min_w, sr_max_w,
                    )
                    st.markdown(sr_html, unsafe_allow_html=True)

                    if monthly_rates:
                        hi_m, hi_v = max(monthly_rates, key=lambda x: x[1])
                        lo_m, lo_v = min(monthly_rates, key=lambda x: x[1])
                        st.markdown(
                            render_kpi_strip([
                                ("🟢 Highest Price $/Cts", f"$ {hi_v:,.2f} ({hi_m})", "pos"),
                                ("🔴 Lowest Price $/Cts", f"$ {lo_v:,.2f} ({lo_m})", "neg"),
                            ]),
                            unsafe_allow_html=True,
                        )

                    st.divider()
                    sh1, sh2 = st.columns([3, 2])
                    with sh1:
                        sel_soh = render_slicer(
                            "Handler Slicer (Controls All Sold Breakdown Tables Below)",
                            s_bundle["so_h"], "slicer_sold_handler", cols_per_row=4,
                        )
                    with sh2:
                        sel_so_min, sel_so_max = render_weight_range_filter("sold_brk_wt", "Weight Range (Cts)")

                    brk_html = _cached_sold_breakdown_html(_IO_SIG, tuple(sel_soh), sel_so_min, sel_so_max)
                    if not brk_html:
                        st.info("No Sold records match the selected Handler / Weight filters.")
                    else:
                        st.markdown(brk_html, unsafe_allow_html=True)

        # SUB-TAB 5: TOTAL STOCK & REVALUATION
        elif active_sub == REPORT_SUB_TABS[5]:
            if not has_io:
                st.info("Upload monthly data in Tab 1 to view Total Stock & Revaluation P/L.")
            else:
                pl_html, gcomp, exp_t = _cached_total_pl_bundle(_IO_SIG, _REV_SIG, _WL_SIG, _MAN_SIG, latest_m, APP_CACHE_VER)
                if not pl_html:
                    st.info("No Outward / Revaluation entries found yet.")
                else:
                    st.markdown(pl_html, unsafe_allow_html=True)
                    _net_pl_val = gcomp - exp_t
                    st.markdown(
                        render_kpi_strip([
                            ("P/L Comp With S.REV $", f"$ {gcomp:,.2f}", "pos" if gcomp >= 0 else "neg"),
                            ("Total Expenses", f"$ {exp_t:,.2f}", "neg"),
                            ("Net Profit / Loss Amount", f"$ {_net_pl_val:,.2f}", "pos" if _net_pl_val >= 0 else "neg"),
                        ]),
                        unsafe_allow_html=True,
                    )

        # SUB-TAB 6: FULL PIVOT WORKBOOK (.XLSX)
        elif active_sub == REPORT_SUB_TABS[6]:
            st.caption(
                "Injects exact 37-col Stock, 23-col Movement, 26-col Revaluation & 25-col Weight Loss "
                "into Master Template, auto-fixes Sold Fancy-shape formulas, and sets Refresh-On-Load "
                "for all 18 Pivots & 3 Slicers."
            )
            if active_tpl:
                wb_data_sig = (_IO_SIG, _STK_SIG, _REV_SIG, _WL_SIG, _MAN_SIG, active_tpl, APP_CACHE_VER)
                if st.session_state.get("pivot_workbook_sig") != wb_data_sig:
                    st.session_state.pop("pivot_workbook_bytes", None)
                    st.session_state.pop("pivot_workbook_sig", None)
                    st.session_state.pop("pivot_workbook_label", None)

                inc_months_str = ", ".join(ordered_months) if ordered_months else selected_month
                export_period_lbl = ordered_months[-1] if ordered_months else selected_month
                st.success(
                    f"✅ **Template Ready:** `{active_tpl}` ({file_mb(active_tpl)})\n\n"
                    f"✅ **App Merged Data Auto-Fetched ({inc_months_str}):** `{len(df_io_master):,}` Inward/Outward (All Months Added) | "
                    f"`{len(df_stock_master):,}` Current Stock (Replaced) | `{len(df_reval_master):,}` Revaluation (All Months Added) | "
                    f"`{len(df_wl_master):,}` Weight Loss | `{len(df_manual_master):,}` Expense/Interest"
                )
                if st.button("⚡ Generate Full Pivot Workbook (.xlsx)", type="primary", key="btn_gen_pivot_wb"):
                    if df_io_master.empty and df_stock_master.empty:
                        st.warning("Please upload and merge data in Tab 1 first.")
                    else:
                        with st.spinner("Injecting values-only data sheets (Stock replaced + all months added) & updating report formulas..."):
                            try:
                                st.session_state["pivot_workbook_bytes"] = inject_into_master_template(
                                    active_tpl, df_io_master, df_stock_master, df_reval_master, df_wl_master, df_manual=df_manual_master
                                )
                                st.session_state["pivot_workbook_sig"] = wb_data_sig
                                st.session_state["pivot_workbook_label"] = export_period_lbl
                                st.success(
                                    f"✅ Ready for **{inc_months_str}**! Stock replaced (`{len(df_stock_master):,}` rows), "
                                    f"Inward/Outward (`{len(df_io_master):,}` rows) & Revaluation (`{len(df_reval_master):,}` rows) added (values-only on data sheets; live formulas on all report sheets). "
                                    "Click Download below, open in Excel (auto-recalculates formulas), and press **Ctrl+Alt+F5** if needed."
                                )
                            except Exception as e:
                                st.error(f"Export error: {e}")
                if "pivot_workbook_bytes" in st.session_state and st.session_state.get("pivot_workbook_sig") == wb_data_sig:
                    dl_lbl = st.session_state.get("pivot_workbook_label", export_period_lbl)
                    st.download_button(
                        f"⬇️ Download Full Pivot Workbook — Surat Handlers ({dl_lbl}).xlsx",
                        data=st.session_state["pivot_workbook_bytes"],
                        file_name=f"Surat_Handlers_Pivot_Analysis_{dl_lbl.replace(chr(39), '')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        key="dl_pivot_workbook",
                    )
            else:
                st.info(
                    "Permanent ilaj mate GitHub repo **`kp01989/All-Handlers-Report`** ma **`data_store/master_template.xlsx`** (athva root ma `master_template.xlsx`) commit kari do — "
                    "pachi app auto fetch karse. Jyare template na male tyare niche **Direct Master Data Export (.xlsx)** thi instant workbook download thai sake che."
                )
                if df_io_master.empty and df_stock_master.empty and df_reval_master.empty and df_wl_master.empty:
                    st.warning("No master data found locally yet. Tab 1 ma upload karo athva Cloud DB mathi pull karo.")
                else:
                    if st.button("📊 Direct Fetch & Build Master Data Export (.xlsx)", type="primary", key="btn_gen_direct_master_xlsx"):
                        with st.spinner("Fetching all master datasets & building Excel workbook..."):
                            try:
                                all_m_list = order_values(
                                    list(df_io_master["Month"].unique() if not df_io_master.empty and "Month" in df_io_master.columns else [])
                                    + list(df_stock_master["Month"].unique() if not df_stock_master.empty and "Month" in df_stock_master.columns else []),
                                    MONTHS_LIST,
                                )
                                st.session_state["direct_master_xlsx_bytes"] = build_monthly_merged_excel(
                                    all_m_list,
                                    df_io_master,
                                    df_stock_master,
                                    df_reval_master,
                                    df_wl_master,
                                    df_manual_master,
                                    df_upload_logs,
                                )
                                st.session_state["direct_master_xlsx_name"] = f"Direct_Master_Data_{selected_month.replace(chr(39), '')}.xlsx"
                                st.success("✅ Direct Master Data workbook ready!")
                            except Exception as e:
                                st.error(f"Direct export error: {e}")
                    if "direct_master_xlsx_bytes" in st.session_state:
                        st.download_button(
                            f"⬇️ Download {st.session_state['direct_master_xlsx_name']}",
                            data=st.session_state["direct_master_xlsx_bytes"],
                            file_name=st.session_state["direct_master_xlsx_name"],
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary",
                            key="dl_direct_master_xlsx",
                        )

            with st.expander("🔄 Upload / Replace Master Pivot Template (.xlsx)", expanded=False):
                tpl_up = st.file_uploader("Upload Master Excel Template (.xlsx only)", type=["xlsx"], key="tpl_uploader")
                if tpl_up is not None and st.session_state.get("last_saved_tpl_sig") != f"{tpl_up.name}:{tpl_up.size}":
                    with st.spinner("Saving Master Template & syncing to Permanent Cloud DB..."):
                        with open(TEMPLATE_FILE, "wb") as fp:
                            fp.write(tpl_up.getvalue())
                        st.session_state["last_saved_tpl_sig"] = f"{tpl_up.name}:{tpl_up.size}"
                        _fetch_remote_template_once.clear()
                        ok, msg = cloud_db_push_file(TEMPLATE_FILE) if (_CLOUD_TOKEN and _CLOUD_REPO) else (True, "")
                        if ok:
                            suffix = " & synced to Cloud DB!" if _CLOUD_TOKEN else "!"
                            st.success(f"✅ Master Template saved ({file_mb(TEMPLATE_FILE)}){suffix}")
                        else:
                            st.warning(f"Saved locally ({file_mb(TEMPLATE_FILE)}), Cloud DB sync note: {msg}")
                    st.rerun()
# ==================== END OF PART 2 ====================
