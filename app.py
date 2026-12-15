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
from xml.sax.saxutils import escape
import pandas as pd
import numpy as np
import streamlit as st
import xlsxwriter

# ==============================================================================
# PAGE CONFIG & DARK THEME + TRUE NATIVE FREEZE PANES STYLING
# ==============================================================================
st.set_page_config(
    page_title="Surat Handlers Analysis Platform",
    page_icon="💎",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .block-container {
        padding-top: 3.0rem !important;
        padding-bottom: 0rem !important;
    }
    section[data-testid="stMain"] {
        overflow-y: hidden !important;
    }
    div[data-testid="stMetricValue"] { font-size: 1.4rem; }

    /* Sleek Tab-Style Top Navigation Bars (Frozen Above Scroll Area) */
    div.st-key-nav-main-bar, div.st-key-nav-sub-bar {
        border-bottom: 1px solid #30363d;
        padding-bottom: 4px;
        margin-bottom: 2px;
    }
    div.st-key-nav-main-bar button, div.st-key-nav-sub-bar button {
        border: none !important;
        border-radius: 4px 4px 0 0 !important;
        background: transparent !important;
        min-height: 34px !important;
        padding: 4px 6px !important;
        font-size: 12.5px !important;
        font-weight: 600 !important;
        color: #9ba3b0 !important;
        border-bottom: 2px solid transparent !important;
        transition: all 0.15s ease;
    }
    div.st-key-nav-main-bar button:hover, div.st-key-nav-sub-bar button:hover {
        color: #ffffff !important;
        background: #161b22 !important;
    }
    div.st-key-nav-main-bar button[kind="primary"],
    div.st-key-nav-main-bar button[data-testid="stBaseButton-primary"],
    div.st-key-nav-sub-bar button[kind="primary"],
    div.st-key-nav-sub-bar button[data-testid="stBaseButton-primary"] {
        color: #ff4b4b !important;
        background: #161b22 !important;
        border-bottom: 2px solid #ff4b4b !important;
        font-weight: 700 !important;
    }
    .reports-sticky-hdr {
        font-size: 1.35rem;
        font-weight: 700;
        color: #f0f6fc;
        margin: 2px 0 2px 0;
        padding: 0;
        line-height: 1.25;
    }

    /* TRUE NATIVE FREEZE PANES: ONLY THIS BODY CONTAINER SCROLLS */
    div.st-key-scroll-body-main {
        height: calc(100vh - 120px) !important;
        max-height: calc(100vh - 120px) !important;
        min-height: 300px !important;
        overflow-y: auto !important;
        overflow-x: hidden !important;
        padding-top: 8px !important;
        padding-right: 10px !important;
        padding-bottom: 56px !important;
    }
    div.st-key-scroll-body-reports {
        height: calc(100vh - 220px) !important;
        max-height: calc(100vh - 220px) !important;
        min-height: 300px !important;
        overflow-y: auto !important;
        overflow-x: hidden !important;
        padding-top: 8px !important;
        padding-right: 10px !important;
        padding-bottom: 64px !important;
    }
    div.st-key-scroll-body-main > *,
    div.st-key-scroll-body-reports > * {
        flex-shrink: 0 !important;
    }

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
        width: 100%;
        border: 1px solid #30363d;
        border-radius: 6px;
        overflow: hidden;
        background: #0e1117;
        margin-bottom: 20px;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.35);
    }
    .rpt-title {
        background: linear-gradient(90deg, #161b22, #1f2937);
        color: #f0f6fc;
        font-family: 'Century Gothic', Arial, sans-serif;
        font-size: 14px;
        font-weight: 700;
        padding: 8px 12px;
        border-bottom: 1px solid #30363d;
        letter-spacing: 0.3px;
    }
    .rpt-wrap {
        width: 100%;
        overflow-x: auto;
        background: #0e1117;
    }
    table.xl-rpt {
        border-collapse: collapse;
        font-family: 'Century Gothic', Arial, sans-serif;
        font-size: 12.5px;
        width: 100%;
        color: #e6edf3;
    }
    table.xl-rpt th, table.xl-rpt td {
        border: 1px solid #262c36;
        padding: 6px 10px;
        text-align: right;
        white-space: nowrap;
    }
    table.xl-rpt th {
        background: #161b22;
        color: #c9d1d9;
        text-align: center;
        font-weight: 700;
        border-bottom: 2px solid #30363d;
    }
    table.xl-rpt th:first-child, table.xl-rpt td:first-child {
        position: sticky;
        left: 0;
        z-index: 2;
        text-align: left;
        font-weight: 700;
        color: #f0f6fc;
        border-right: 2px solid #30363d;
    }
    table.xl-rpt tbody tr:nth-child(odd) td { background: #0e1117; }
    table.xl-rpt tbody tr:nth-child(even) td { background: #131720; }
    table.xl-rpt tbody tr:hover td { background: #1c2431; }
    table.xl-rpt td.gt-col {
        background: #17202e !important;
        font-weight: 700;
    }
    table.xl-rpt tr.gt-row td {
        background: #1f2d40 !important;
        color: #ffffff !important;
        font-weight: 800 !important;
        font-size: 13px;
        border-top: 2px solid #58a6ff !important;
        border-bottom: 2px solid #58a6ff !important;
    }
    table.xl-rpt tr.gt-row td:first-child {
        background: #25374f !important;
        color: #ffffff !important;
    }
    .val-pos { color: #3fa35b !important; font-weight: 600; }
    .val-neg { color: #d48484 !important; font-weight: 500; }
    table.xl-rpt tr.gt-row td.val-pos { color: #5eb876 !important; }
    table.xl-rpt tr.gt-row td.val-neg { color: #e2a0a0 !important; }
    </style>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# CONSTANTS & INBUILT HELPER MASTER
# ==============================================================================
DATA_DIR = "data_store"
os.makedirs(DATA_DIR, exist_ok=True)

IO_FILE = os.path.join(DATA_DIR, "inward_outward.parquet")
STOCK_FILE = os.path.join(DATA_DIR, "stock.parquet")
REVAL_FILE = os.path.join(DATA_DIR, "revaluation.parquet")
WL_FILE = os.path.join(DATA_DIR, "weight_loss.parquet")
MANUAL_FILE = os.path.join(DATA_DIR, "manual_expense_interest.parquet")
LOG_FILE = os.path.join(DATA_DIR, "upload_logs.parquet")
TEMPLATE_FILE = os.path.join(DATA_DIR, "master_template.xlsx")

RAW_DIR = os.path.join(DATA_DIR, "raw_uploads")
os.makedirs(RAW_DIR, exist_ok=True)

UPLOAD_LOG_COLS = [
    "Upload Date & Time",
    "Month",
    "Category",
    "File Name",
    "Rows",
    "Weight (Cts)",
    "Amount ($)",
    "Mode",
    "Stored File",
]


def _make_raw_storage_name(month_label: str, category: str, orig_filename: str) -> str:
    safe_m = re.sub(r"[^A-Za-z0-9_-]+", "", str(month_label))
    safe_c = str(category).replace("(+)", "Plus").replace("(-)", "Minus")
    safe_c = re.sub(r"[^A-Za-z0-9_-]+", "_", safe_c).strip("_")
    safe_f = re.sub(r"[^A-Za-z0-9._-]+", "_", str(orig_filename)).strip("_")
    return f"{safe_m}__{safe_c}__{safe_f}"


def cloud_db_push_raw_file(storage_name: str, raw_bytes: bytes) -> tuple:
    """Saves original uploaded file locally & backs up to private GitHub Cloud DB (data_store/raw_uploads/)."""
    local_path = os.path.join(RAW_DIR, storage_name)
    with open(local_path, "wb") as fp:
        fp.write(raw_bytes)

    token, repo = _get_cloud_db_config()
    if not token or not repo:
        return True, "Saved locally"

    encoded = urllib.parse.quote(f"{DATA_DIR}/raw_uploads/{storage_name}", safe="/")
    url = f"https://api.github.com/repos/{repo}/contents/{encoded}"
    headers_base = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "User-Agent": "SuratHandlersApp",
    }

    existing_sha = None
    try:
        req_get = urllib.request.Request(url, headers=headers_base)
        with urllib.request.urlopen(req_get, timeout=15) as resp:
            meta = json.loads(resp.read().decode("utf-8"))
            if isinstance(meta, dict):
                existing_sha = meta.get("sha")
    except urllib.error.HTTPError as e:
        if e.code != 404:
            return False, f"GitHub API {e.code}"
    except Exception:
        pass

    payload = {
        "message": f"Backup raw upload {storage_name}",
        "content": base64.b64encode(raw_bytes).decode("ascii"),
    }
    if existing_sha:
        payload["sha"] = existing_sha

    try:
        req_put = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            method="PUT",
            headers={**headers_base, "Content-Type": "application/json"},
        )
        with urllib.request.urlopen(req_put, timeout=60) as resp:
            if resp.status in (200, 201):
                return True, f"Backed up {storage_name}"
            return False, f"HTTP {resp.status}"
    except Exception as e:
        return False, str(e)


def cloud_db_fetch_raw_file(storage_name: str):
    """Returns original raw file bytes from local cache or fetches on-demand from private GitHub Cloud DB."""
    if not storage_name or str(storage_name).strip() in ("", "nan", "None"):
        return None
    local_path = os.path.join(RAW_DIR, storage_name)
    if os.path.exists(local_path):
        with open(local_path, "rb") as fp:
            return fp.read()

    token, repo = _get_cloud_db_config()
    if not token or not repo:
        return None

    encoded = urllib.parse.quote(f"{DATA_DIR}/raw_uploads/{storage_name}", safe="/")
    url = f"https://api.github.com/repos/{repo}/contents/{encoded}"
    req = urllib.request.Request(
        url,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github.raw+json",
            "User-Agent": "SuratHandlersApp",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=45) as resp:
            raw = resp.read()
            if raw:
                with open(local_path, "wb") as fp:
                    fp.write(raw)
                return raw
    except Exception:
        return None
    return None


def _log_and_store_raw(f_obj, upload_ts, month_lbl, category, rows, wt, amt, mode_lbl, sync_warnings):
    storage_name = _make_raw_storage_name(month_lbl, category, f_obj["name"])
    ok_raw, msg_raw = cloud_db_push_raw_file(storage_name, f_obj["bytes"])
    if not ok_raw:
        sync_warnings.append(f"Raw backup ({f_obj['name']}): {msg_raw}")
    return {
        "Upload Date & Time": upload_ts,
        "Month": month_lbl,
        "Category": category,
        "File Name": f_obj["name"],
        "Rows": int(rows),
        "Weight (Cts)": round(float(wt), 2),
        "Amount ($)": round(float(amt), 2),
        "Mode": mode_lbl,
        "Stored File": storage_name,
    }

PARQUET_SNAPSHOT_FILES = [
    "inward_outward.parquet",
    "stock.parquet",
    "revaluation.parquet",
    "weight_loss.parquet",
    "manual_expense_interest.parquet",
    "upload_logs.parquet",
]


def _now_ist_str() -> str:
    from datetime import datetime, timezone, timedelta
    return datetime.now(timezone(timedelta(hours=5, minutes=30))).strftime("%d-%b-%Y %I:%M %p")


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
    return pd.concat([base[UPLOAD_LOG_COLS], new_df], ignore_index=True)


def build_monthly_merged_excel(
    months_filter: list,
    df_io: pd.DataFrame,
    df_stock: pd.DataFrame,
    df_reval: pd.DataFrame,
    df_wl: pd.DataFrame,
    df_manual: pd.DataFrame,
    df_logs: pd.DataFrame,
) -> bytes:
    """Builds a single merged multi-sheet .xlsx workbook for the selected/searched month(s)."""
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})

    hdr_fmt = wb.add_format({
        "font_name": "Century Gothic", "font_size": 10, "bold": True,
        "bg_color": "#1F4E78", "font_color": "#FFFFFF", "border": 1, "align": "center",
    })
    txt_fmt = wb.add_format({"font_name": "Century Gothic", "font_size": 10, "border": 1})
    num_fmt = wb.add_format({"font_name": "Century Gothic", "font_size": 10, "border": 1, "num_format": "#,##0.00"})
    int_fmt = wb.add_format({"font_name": "Century Gothic", "font_size": 10, "border": 1, "num_format": "#,##0"})
    dt_fmt = wb.add_format({"font_name": "Century Gothic", "font_size": 10, "border": 1, "num_format": "dd-mmm-yyyy"})

    def _filter_by_months(frame):
        if frame is None or frame.empty:
            return pd.DataFrame()
        if not months_filter or "Month" not in frame.columns:
            return frame.copy()
        return frame[frame["Month"].astype(str).isin(months_filter)].copy()

    def _write_df_sheet(sheet_name: str, frame: pd.DataFrame):
        if frame is None or frame.empty:
            return
        ws = wb.add_worksheet(sheet_name[:31])
        ws.freeze_panes(1, 0)
        work = frame.copy()
        for ci, col in enumerate(work.columns):
            ws.write(0, ci, str(col), hdr_fmt)
            ws.set_column(ci, ci, max(12, min(28, len(str(col)) + 4)))

        int_cols = {"Pcs", "Rows", "Sr. No.", "Age", "Stone Age", "Interest Free Days"}
        for ri, row in enumerate(work.itertuples(index=False, name=None), start=1):
            for ci, val in enumerate(row):
                col_name = str(work.columns[ci])
                if pd.isna(val):
                    ws.write(ri, ci, "", txt_fmt)
                elif isinstance(val, (pd.Timestamp,)):
                    ws.write_datetime(ri, ci, val.to_pydatetime().replace(tzinfo=None), dt_fmt)
                elif isinstance(val, (int, np.integer)) or (col_name in int_cols and isinstance(val, (float, np.floating))):
                    ws.write_number(ri, ci, float(val), int_fmt)
                elif isinstance(val, (float, np.floating)):
                    ws.write_number(ri, ci, float(val), num_fmt)
                else:
                    s = str(val)
                    ws.write(ri, ci, "" if s in ("nan", "None", "NaT") else s, txt_fmt)

    m_log = _filter_by_months(df_logs)
    if not m_log.empty:
        m_log_disp = m_log.reset_index(drop=True)
        m_log_disp.insert(0, "Sr. No.", range(1, len(m_log_disp) + 1))
        _write_df_sheet("Upload Log", m_log_disp)

    _write_df_sheet("Inward & Outward", _filter_by_months(df_io))
    _write_df_sheet("Current Stock", _filter_by_months(df_stock))
    _write_df_sheet("Revaluation", _filter_by_months(df_reval))
    _write_df_sheet("Weight Loss", _filter_by_months(df_wl))
    _write_df_sheet("Expense & Interest", _filter_by_months(df_manual))

    if not wb.worksheets():
        ws = wb.add_worksheet("Summary")
        ws.write(0, 0, "No merged records found for selected month.", txt_fmt)

    wb.close()
    return output.getvalue()
CLOUD_SYNC_FILES = PARQUET_SNAPSHOT_FILES + ["master_template.xlsx"]

GITHUB_REPO_RAW_BASE = "https://raw.githubusercontent.com/kp01989/All-Handlers-Report/main"
GITHUB_TEMPLATE_CANDIDATES = [
    "master_template.xlsx",
    "data_store/master_template.xlsx",
    "Surat Handlers Analysis updated till Nov'2026-27.xlsx",
]

DEFAULT_HANDLERS = [
    "1.00UP-FANCY SHAPE",
    "1.00UP-RBC",
    "DOSSIERS-FANCY SHAPE",
    "DOSSIERS-RBC",
    "MINI-DOSSIER",
    "HEEREN 29/07/23",
    "FANCY COLOR",
    "SALE RETURN ( HK )",
]

MONTHS_LIST = [
    "Nov'2026-27", "Dec'2026-27", "Jan'2026-27", "Feb'2026-27",
    "Mar'2026-27", "Apr'2026-27", "May'2026-27", "Jun'2026-27",
    "Jul'2026-27", "Aug'2026-27", "Sep'2026-27", "Oct'2026-27",
]

STATUS_ORDER = [
    "Opening",
    "Purchase",
    "New Inward",
    "Transfer (+)",
    "Sales Invoice",
    "Transfer (-)",
    "Closing",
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
    lbl: f"{lbl} ({SIZE_EDGES[i]:.2f}+)"
    if SIZE_EDGES[i + 1] == float("inf")
    else f"{lbl} ({SIZE_EDGES[i]:.2f} - {round(SIZE_EDGES[i + 1] - 0.01, 2):.2f})"
    for i, lbl in enumerate(SIZE_LABELS)
}


def format_size_label(val) -> str:
    s = str(val).strip()
    return SIZE_DISPLAY_MAP.get(s, s)


SIZE_RANGE_TIP_MAP = {
    lbl: f"{SIZE_EDGES[i]:.2f}+"
    if SIZE_EDGES[i + 1] == float("inf")
    else f"{SIZE_EDGES[i]:.2f} - {round(SIZE_EDGES[i + 1] - 0.01, 2):.2f}"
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


def _gh_list_remote_datastore(token: str, repo: str) -> dict:
    """Returns {filename: sha} for all files inside data_store/ in the private GitHub DB repo."""
    url = f"https://api.github.com/repos/{repo}/contents/{DATA_DIR}"
    req = urllib.request.Request(
        url,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github+json",
            "User-Agent": "SuratHandlersApp",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            items = json.loads(resp.read().decode("utf-8"))
            if isinstance(items, list):
                return {it["name"]: it["sha"] for it in items if isinstance(it, dict) and "name" in it and "sha" in it}
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return {}
        raise
    return {}


def _gh_download_file(token: str, repo: str, fname: str, local_path: str) -> bool:
    """Downloads raw file bytes (supports files up to 100 MB in private repos)."""
    encoded = urllib.parse.quote(f"{DATA_DIR}/{fname}", safe="/")
    url = f"https://api.github.com/repos/{repo}/contents/{encoded}"
    req = urllib.request.Request(
        url,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github.raw+json",
            "User-Agent": "SuratHandlersApp",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=45) as resp:
            raw = resp.read()
            if raw:
                with open(local_path, "wb") as fp:
                    fp.write(raw)
                return True
    except Exception:
        return False
    return False


def cloud_db_push_file(local_path: str) -> tuple:
    """Pushes a local file inside data_store/ to the private GitHub DB repo (permanent storage)."""
    token, repo = _get_cloud_db_config()
    if not token or not repo:
        return False, "Cloud DB secrets not configured"
    if not os.path.exists(local_path):
        return False, "Local file missing"

    fname = os.path.basename(local_path)
    try:
        remote_map = _gh_list_remote_datastore(token, repo)
        existing_sha = remote_map.get(fname)

        with open(local_path, "rb") as fp:
            b64_content = base64.b64encode(fp.read()).decode("ascii")

        payload = {
            "message": f"Auto-sync {fname}",
            "content": b64_content,
        }
        if existing_sha:
            payload["sha"] = existing_sha

        encoded = urllib.parse.quote(f"{DATA_DIR}/{fname}", safe="/")
        url = f"https://api.github.com/repos/{repo}/contents/{encoded}"
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            method="PUT",
            headers={
                "Authorization": f"Bearer {token}",
                "Accept": "application/vnd.github+json",
                "Content-Type": "application/json",
                "User-Agent": "SuratHandlersApp",
            },
        )
        with urllib.request.urlopen(req, timeout=60) as resp:
            if resp.status in (200, 201):
                return True, f"Synced {fname} to Cloud DB"
            return False, f"HTTP {resp.status}"
    except urllib.error.HTTPError as e:
        err_body = ""
        try:
            err_body = e.read().decode("utf-8", errors="ignore")[:200]
        except Exception:
            pass
        return False, f"GitHub API {e.code}: {err_body}"
    except Exception as e:
        return False, str(e)


@st.cache_resource(show_spinner=False)
def hydrate_from_cloud_db_once(token: str, repo: str) -> dict:
    """Runs ONCE per container boot to auto-restore all Parquet DB files + Master Template."""
    result = {"connected": False, "pulled": [], "error": ""}
    if not token or not repo:
        return result
    try:
        remote_map = _gh_list_remote_datastore(token, repo)
        result["connected"] = True
        for fname in CLOUD_SYNC_FILES:
            if fname in remote_map:
                local_path = os.path.join(DATA_DIR, fname)
                if not os.path.exists(local_path):
                    if _gh_download_file(token, repo, fname, local_path):
                        result["pulled"].append(fname)
    except Exception as e:
        result["error"] = str(e)
    return result


def force_pull_all_from_cloud_db() -> tuple:
    """Manually pulls latest copies of all files from the private GitHub DB repo."""
    token, repo = _get_cloud_db_config()
    if not token or not repo:
        return [], "Cloud DB secrets not configured"
    try:
        remote_map = _gh_list_remote_datastore(token, repo)
        pulled = []
        for fname in CLOUD_SYNC_FILES:
            if fname in remote_map:
                local_path = os.path.join(DATA_DIR, fname)
                if _gh_download_file(token, repo, fname, local_path):
                    pulled.append(fname)
        _cached_parquet.clear()
        hydrate_from_cloud_db_once.clear()
        return pulled, ""
    except Exception as e:
        return [], str(e)


# Auto-hydrate from permanent Cloud DB immediately on container boot
_CLOUD_TOKEN, _CLOUD_REPO = _get_cloud_db_config()
_CLOUD_BOOT_STATUS = hydrate_from_cloud_db_once(_CLOUD_TOKEN, _CLOUD_REPO)


# ==============================================================================
# EXCEL-STYLE CLICKABLE SLICER & DARK REPORT TABLE HTML RENDERER
# ==============================================================================
def render_slicer(title: str, options: list, state_key: str, multi: bool = True, cols_per_row: int = 4, default_single=None, help_map: dict = None):
    clean_opts = [str(o) for o in options if str(o).strip()]
    if not clean_opts:
        return [] if multi else ""

    if state_key not in st.session_state:
        if multi:
            st.session_state[state_key] = []
        else:
            st.session_state[state_key] = default_single if (default_single in clean_opts) else clean_opts[0]
    else:
        if multi:
            st.session_state[state_key] = [x for x in st.session_state[state_key] if x in clean_opts]
        elif st.session_state[state_key] not in clean_opts:
            st.session_state[state_key] = default_single if (default_single in clean_opts) else clean_opts[0]

    selected = st.session_state[state_key]

    with st.container(border=True):
        h1, h2 = st.columns([5, 1])
        with h1:
            badge = f" ({len(selected)} selected)" if (multi and selected) else (" (All)" if multi else f": {selected}")
            st.markdown(f'<div class="slicer-hdr">🎛️ {title}{badge}</div>', unsafe_allow_html=True)
        with h2:
            if multi and st.button("✖ Clear", key=f"{state_key}__clr", use_container_width=True):
                st.session_state[state_key] = []
                st.rerun()

        for row_start in range(0, len(clean_opts), cols_per_row):
            chunk = clean_opts[row_start : row_start + cols_per_row]
            cols = st.columns(cols_per_row)
            for idx, opt in enumerate(chunk):
                is_active = (opt in selected) if multi else (opt == selected)
                btn_type = "primary" if is_active else "secondary"
                tip = help_map.get(opt) if help_map else None
                if cols[idx].button(opt, key=f"{state_key}__opt_{row_start + idx}", type=btn_type, help=tip, use_container_width=True):
                    if multi:
                        cur = list(st.session_state[state_key])
                        if opt in cur:
                            cur.remove(opt)
                        else:
                            cur.append(opt)
                        st.session_state[state_key] = cur
                    else:
                        st.session_state[state_key] = opt
                    st.rerun()

    return st.session_state[state_key]


def render_weight_range_filter(state_prefix: str, title: str = "Weight Range (Cts)"):
    """Flexible Min–Max Weight filter (both inclusive). Leave either or both blank."""
    k_min, k_max = f"{state_prefix}__min_w", f"{state_prefix}__max_w"
    cur_min = st.session_state.get(k_min, None)
    cur_max = st.session_state.get(k_max, None)

    with st.container(border=True):
        h1, h2 = st.columns([5, 1])
        with h1:
            if cur_min is not None and cur_max is not None:
                badge = f" ({cur_min:.2f} – {cur_max:.2f} Cts)"
            elif cur_min is not None:
                badge = f" (≥ {cur_min:.2f} Cts)"
            elif cur_max is not None:
                badge = f" (≤ {cur_max:.2f} Cts)"
            else:
                badge = " (All)"
            st.markdown(f'<div class="slicer-hdr">⚖️ {title}{badge}</div>', unsafe_allow_html=True)
        with h2:
            if st.button("✖ Clear", key=f"{state_prefix}__wclr", use_container_width=True):
                st.session_state[k_min] = None
                st.session_state[k_max] = None
                st.rerun()

        wc1, wc2 = st.columns(2)
        min_w = wc1.number_input(
            "Min. Weight (Cts)",
            min_value=0.0,
            max_value=100.0,
            value=None,
            step=0.01,
            format="%.2f",
            placeholder="e.g. 0.30",
            key=k_min,
        )
        max_w = wc2.number_input(
            "Max. Weight (Cts)",
            min_value=0.0,
            max_value=100.0,
            value=None,
            step=0.01,
            format="%.2f",
            placeholder="e.g. 0.49",
            key=k_max,
        )

    if min_w is not None and max_w is not None and min_w > max_w:
        st.warning("⚠️ Min. Weight is greater than Max. Weight.")
    return min_w, max_w


def apply_weight_range(df: pd.DataFrame, weight_col: str, min_w, max_w) -> pd.DataFrame:
    if df is None or df.empty or not weight_col or weight_col not in df.columns:
        return df
    if min_w is None and max_w is None:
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


def render_styled_report_table(
    df: pd.DataFrame,
    title: str,
    fmt_map: dict = None,
    signed_cols: set = None,
    highlight_total_col: bool = False,
) -> str:
    """Renders a dark-themed full-width stacked HTML table (Plus=Blue, Minus=Red, Bold Distinct Grand Total)."""
    if df.empty:
        return ""
    fmt_map = fmt_map or {}
    signed_cols = signed_cols or set()
    cols = list(df.columns)

    html = [f'<div class="rpt-outer"><div class="rpt-title">{escape(title)}</div><div class="rpt-wrap"><table class="xl-rpt"><thead><tr>']
    for c in cols:
        html.append(f"<th>{escape(str(c))}</th>")
    html.append("</tr></thead><tbody>")

    for _, row in df.iterrows():
        first_val = str(row.iloc[0]).strip()
        is_gt = first_val.lower() in ("grand total", "total")
        tr_cls = ' class="gt-row"' if is_gt else ""
        html.append(f"<tr{tr_cls}>")
        for c in cols:
            val = row[c]
            classes = []
            if highlight_total_col and c == "Grand Total" and not is_gt:
                classes.append("gt-col")

            if isinstance(val, (int, float, np.integer, np.floating)) and not pd.isna(val):
                f_val = float(val)
                if c in signed_cols:
                    if f_val > 0.004:
                        classes.append("val-pos")
                    elif f_val < -0.004:
                        classes.append("val-neg")
                kind = fmt_map.get(c, "")
                if kind == "int":
                    disp = f"{f_val:,.0f}"
                elif kind == "wt":
                    disp = f"{f_val:,.2f}"
                elif kind == "cur":
                    disp = f"$ {f_val:,.2f}" if abs(f_val) > 0.004 else "$ -"
                elif kind == "pct":
                    disp = f"{f_val:,.2f}%"
                else:
                    disp = f"{f_val:,.2f}"
            else:
                s_val = str(val).strip()
                if first_val == "SALES DISC %" and c != "Metric" and s_val:
                    if s_val.startswith("-"):
                        classes.append("val-neg")
                    elif s_val not in ("0", "0.00%", ""):
                        classes.append("val-pos")
                disp = escape(s_val)

            cls_attr = f' class="{" ".join(classes)}"' if classes else ""
            html.append(f"<td{cls_attr}>{disp}</td>")
        html.append("</tr>")

    html.append("</tbody></table></div></div>")
    return "".join(html)


# ==============================================================================
# FAST VECTORIZED HELPERS & SMART FILE READERS
# ==============================================================================
def clean_numeric(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0.0)
    s = series.astype(str).str.replace(",", "", regex=False).str.strip()
    return pd.to_numeric(s, errors="coerce").fillna(0.0)


def assign_size_group(weights: pd.Series) -> pd.Series:
    w = clean_numeric(weights)
    return pd.cut(w, bins=SIZE_EDGES, labels=SIZE_LABELS, right=False).astype(str).replace("nan", "")


def assign_age_group(days: pd.Series) -> pd.Series:
    d = clean_numeric(days)
    return pd.cut(d, bins=AGE_EDGES, labels=AGE_LABELS, right=False).astype(str).replace("nan", "")


def assign_cut_group(df: pd.DataFrame) -> pd.Series:
    cut = df["Cut"].fillna("").astype(str).str.strip().str.upper()
    pol = df["Polish"].fillna("").astype(str).str.strip().str.upper()
    sym = df["Symmetry"].fillna("").astype(str).str.strip().str.upper()
    return pd.Series(
        np.where((cut == "EX") & (pol == "EX") & (sym == "EX"), "3EX", np.where(cut == "", "-", cut)),
        index=df.index,
    )


def assign_table_black(series: pd.Series) -> pd.Series:
    s = series.fillna("").astype(str).str.strip().str.upper()
    return pd.Series(
        np.where(
            s == "", "",
            np.where(s.str.contains("TB1", regex=False), "TB1",
            np.where(s.str.contains("TB2", regex=False), "TB2",
            np.where(s.str.contains("TB3", regex=False), "TB3", "No")))
        ),
        index=series.index,
    )


def assign_side_black(series: pd.Series) -> pd.Series:
    s = series.fillna("").astype(str).str.strip().str.upper()
    return pd.Series(
        np.where(
            s == "", "",
            np.where(s.str.contains("SB1", regex=False), "SB1",
            np.where(s.str.contains("SB2", regex=False), "SB2",
            np.where(s.str.contains("SB3", regex=False), "SB3", "No")))
        ),
        index=series.index,
    )


def assign_tinge_status(series: pd.Series) -> pd.Series:
    s = series.fillna("").astype(str).str.strip().str.upper()
    return pd.Series(
        np.where(s == "", "", np.where(s == "NO", "No Tinge", "Tinge")),
        index=series.index,
    )


def _find_matching_col(df_cols, candidates, is_fluo=False):
    norm_map = {re.sub(r"\s+", " ", str(c).strip()).lower(): c for c in df_cols}
    for cand in candidates:
        key = re.sub(r"\s+", " ", cand.strip()).lower()
        if key in norm_map:
            return norm_map[key]
    if is_fluo:
        for k, orig in norm_map.items():
            if ("flu" in k or "flr" in k) and ("color" not in k and "colour" not in k):
                return orig
    return None


def _read_bytes_smart(filename: str, raw_bytes: bytes, preferred_sheet=None, header=0) -> pd.DataFrame:
    name = filename.lower()
    if name.endswith(".csv"):
        try:
            return pd.read_csv(io.BytesIO(raw_bytes), header=header)
        except UnicodeDecodeError:
            return pd.read_csv(io.BytesIO(raw_bytes), encoding="latin1", header=header)

    bio = io.BytesIO(raw_bytes)
    engine = "openpyxl" if raw_bytes[:4] == b"PK\x03\x04" else "xlrd"
    xls = pd.ExcelFile(bio, engine=engine)
    sheet_to_use = (
        preferred_sheet if (preferred_sheet and preferred_sheet in xls.sheet_names)
        else ("Sheet" if "Sheet" in xls.sheet_names else xls.sheet_names[0])
    )
    bio.seek(0)
    return pd.read_excel(bio, sheet_name=sheet_to_use, header=header, engine=engine)


def read_excel_smart(uploaded_file, preferred_sheet=None, header=0) -> pd.DataFrame:
    if isinstance(uploaded_file, dict):
        return _read_bytes_smart(uploaded_file["name"], uploaded_file["bytes"], preferred_sheet=preferred_sheet, header=header)
    return _read_bytes_smart(uploaded_file.name, uploaded_file.getvalue(), preferred_sheet=preferred_sheet, header=header)


@st.cache_data(show_spinner=False)
def _cached_parquet(path: str, mtime: float) -> pd.DataFrame:
    return pd.read_parquet(path)


def load_parquet(path: str) -> pd.DataFrame:
    if os.path.exists(path):
        return _cached_parquet(path, os.path.getmtime(path)).copy()
    return pd.DataFrame()


def save_parquet(df: pd.DataFrame, path: str, sync_cloud: bool = True) -> tuple:
    """Saves Parquet locally AND auto-syncs to private GitHub Cloud DB."""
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
        for fname in PARQUET_SNAPSHOT_FILES:
            fpath = os.path.join(DATA_DIR, fname)
            if os.path.exists(fpath):
                zf.write(fpath, arcname=fname)
    return buf.getvalue()


def restore_parquet_snapshot_zip(zip_bytes: bytes) -> list:
    restored = []
    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            base_name = os.path.basename(info.filename)
            if base_name.endswith(".parquet"):
                target_path = os.path.join(DATA_DIR, base_name)
                with open(target_path, "wb") as fp:
                    fp.write(zf.read(info.filename))
                if _CLOUD_TOKEN and _CLOUD_REPO:
                    cloud_db_push_file(target_path)
                restored.append(base_name)
    _cached_parquet.clear()
    return restored


def file_mb(path: str) -> str:
    return f"{os.path.getsize(path) / (1024*1024):.2f} MB" if os.path.exists(path) else "0.00 MB"


def find_master_template():
    if os.path.exists("master_template.xlsx"):
        return "master_template.xlsx"
    root_matches = glob.glob("Surat Handlers*.xlsx")
    if root_matches:
        return root_matches[0]
    if os.path.exists(TEMPLATE_FILE):
        return TEMPLATE_FILE

    for rel_path in GITHUB_TEMPLATE_CANDIDATES:
        encoded = urllib.parse.quote(rel_path, safe="/")
        url = f"{GITHUB_REPO_RAW_BASE}/{encoded}"
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=8) as resp:
                if resp.status == 200:
                    data = resp.read()
                    if data[:4] == b"PK\x03\x04":
                        with open(TEMPLATE_FILE, "wb") as fp:
                            fp.write(data)
                        return TEMPLATE_FILE
        except Exception:
            continue
    return None


def sync_persistent_uploads(slot_key: str, widget_files):
    st.session_state.setdefault("persisted_uploads", {})
    store = st.session_state["persisted_uploads"]
    if widget_files:
        store[slot_key] = [{"name": f.name, "bytes": f.getvalue()} for f in widget_files]
    return store.get(slot_key, [])


def clear_persistent_uploads():
    st.session_state["persisted_uploads"] = {}
    for k in [
        "up_1", "up_2", "up_3", "up_4", "up_5",
        "up_6", "up_7", "up_8", "up_9", "up_10_curr_stock",
    ]:
        st.session_state.pop(k, None)


# ==============================================================================
# STANDARDIZERS FOR EACH UPLOAD FILE TYPE
# ==============================================================================
def finalize_io_dataframe(
    df: pd.DataFrame,
    status: str,
    status_type: str,
    month_label: str,
    cl_month_label: str,
) -> pd.DataFrame:
    out = df.copy()
    stone_s = out["Stone ID"].astype(str).str.strip().str.upper()
    valid_mask = ~stone_s.isin(["", "NAN", "NONE", "TOTAL", "GRAND TOTAL"])
    out = out[valid_mask].copy()
    out["Stone ID"] = stone_s[valid_mask]

    for txt_col in ["Shape", "Color", "Clarity", "Cut", "Polish", "Symmetry", "Fluo", "Handler"]:
        if txt_col not in out.columns:
            out[txt_col] = ""
        out[txt_col] = out[txt_col].fillna("").astype(str).str.strip()

    out["Weight"] = clean_numeric(out["Weight"])
    out["Rap $"] = clean_numeric(out["Rap $"])
    out["Cost Amount $"] = clean_numeric(out["Cost Amount $"])
    out["Sale/Sold Amount $"] = clean_numeric(out["Sale/Sold Amount $"])
    dt_col = pd.to_datetime(out["Date"], errors="coerce")
    out["Date"] = dt_col

    out["Pcs"] = 1
    out["Status"] = status
    out["Status Type"] = status_type
    out["Month"] = month_label
    out["Cl. Month"] = cl_month_label
    out["Cut Group"] = assign_cut_group(out)
    out["Size"] = assign_size_group(out["Weight"])
    out["Out Month"] = (
        dt_col.dt.strftime("%b'%Y").fillna("")
        if status_type == "Outward"
        else "In Stock"
    )
    out["Rap Total"] = np.round(out["Weight"] * out["Rap $"], 2)

    return normalize_master_colors(out[MASTER_IO_COLS], "Color")


def normalize_master_colors(df: pd.DataFrame, color_col: str = "Color") -> pd.DataFrame:
    if df.empty or color_col not in df.columns:
        return df
    out = df.copy()
    c = out[color_col].fillna("").astype(str).str.strip()
    c_up = c.str.upper()

    # Standardize casing ("FANCY COLOR" / "FANCY" -> "Fancy Color")
    c = pd.Series(
        np.where(c_up.isin(["FANCY COLOR", "FANCY"]), "Fancy Color", c),
        index=out.index,
    ).astype(str).str.strip()

    # 1. If Color is blank/- -> inherit from same Stone ID (Opening/Inward)
    is_blank = c.str.upper().isin(["", "-", "NAN", "NONE"])
    if "Stone ID" in out.columns and is_blank.any():
        known = out.loc[~is_blank, ["Stone ID"]].copy()
        known["__c"] = c[~is_blank]
        known_map = known.drop_duplicates(subset=["Stone ID"], keep="last").set_index("Stone ID")["__c"]
        filled = out.loc[is_blank, "Stone ID"].map(known_map)
        c.loc[is_blank] = filled.fillna(c.loc[is_blank])
        is_blank = c.str.upper().isin(["", "-", "NAN", "NONE"])

    # 2. Remaining blank Color under Handler "FANCY COLOR" -> "Fancy Color"
    if "Handler" in out.columns and is_blank.any():
        h_fancy = out["Handler"].fillna("").astype(str).str.strip().str.upper().str.contains("FANCY COLOR", regex=False)
        c = c.mask(is_blank & h_fancy, "Fancy Color")

    out[color_col] = c
    return out


def parse_opening_closing(file, month_label, cl_month_label, status="Opening") -> pd.DataFrame:
    df = read_excel_smart(file)
    df.columns = [str(c).strip() for c in df.columns]
    col_map = {
        "Stone ID": ["Stone ID", "Stone #", "Stone No"],
        "Shape": ["Shape"],
        "Weight": ["Weight", "Cts", "WT", "Carat"],
        "Color": ["Color", "Colour"],
        "Clarity": ["Clarity"],
        "Cut": ["Cut"],
        "Polish": ["Polish", "Pol."],
        "Symmetry": ["Symmetry", "Sym", "Symm"],
        "Fluo": FLUO_ALIASES,
        "Rap $": ["Rap $", "Cost Rap $", "Cost Rap", "Live Rap"],
        "Cost Amount $": ["Cost Amount $", "Cost Amount$", "Cost Amt$"],
        "Sale/Sold Amount $": ["Sale/Sold Amount $", "Amount $", "Web Amt$"],
        "Date": ["Date", "Upload Date"],
        "Handler": ["Handler"],
    }
    std = pd.DataFrame()
    for target, candidates in col_map.items():
        found = _find_matching_col(df.columns, candidates, is_fluo=(target == "Fluo"))
        std[target] = df[found] if found is not None else (0 if "$" in target or target == "Weight" else "")
    return finalize_io_dataframe(std, status, status, month_label, cl_month_label)


def parse_inward(file, month_label, cl_month_label) -> pd.DataFrame:
    df = read_excel_smart(file, preferred_sheet="Sheet")
    df.columns = [str(c).strip() for c in df.columns]
    fluo_col = _find_matching_col(df.columns, FLUO_ALIASES, is_fluo=True)
    std = pd.DataFrame({
        "Stone ID": df.get("Stone #", df.get("Stone ID", "")),
        "Shape": df.get("Shape", ""),
        "Weight": df.get("Weight", 0),
        "Color": df.get("Color", ""),
        "Clarity": df.get("Clarity", ""),
        "Cut": df.get("Cut", ""),
        "Polish": df.get("Polish", ""),
        "Symmetry": df.get("Sym", df.get("Symmetry", "")),
        "Fluo": df[fluo_col] if fluo_col is not None else "",
        "Rap $": df.get("Cost Rap", df.get("LiveRap", 0)),
        "Cost Amount $": df.get("Cost Amt$", 0),
        "Sale/Sold Amount $": df.get("Web Amt$", 0),
        "Date": df.get("Upload Date", pd.NaT),
        "Handler": df.get("Handler", ""),
    })
    return finalize_io_dataframe(std, "New Inward", "Inward", month_label, cl_month_label)


def parse_purchase(file, month_label, cl_month_label) -> pd.DataFrame:
    df = read_excel_smart(file, preferred_sheet="Sheet")
    df.columns = [str(c).strip() for c in df.columns]
    fluo_col = _find_matching_col(df.columns, FLUO_ALIASES, is_fluo=True)
    std = pd.DataFrame({
        "Stone ID": df.get("Stone ID", df.get("Stone #", "")),
        "Shape": df.get("Shape", ""),
        "Weight": df.get("Carat", df.get("Weight", 0)),
        "Color": df.get("Color", ""),
        "Clarity": df.get("Clarity", ""),
        "Cut": df.get("Cut", ""),
        "Polish": df.get("Polish", ""),
        "Symmetry": df.get("Sym", df.get("Symmetry", "")),
        "Fluo": df[fluo_col] if fluo_col is not None else "",
        "Rap $": df.get("Cost Rap", 0),
        "Cost Amount $": df.get("Cost Amt$", 0),
        "Sale/Sold Amount $": df.get("Cost Amt$", 0),
        "Date": df.get("Purch Date", pd.NaT),
        "Handler": df.get("Handler", ""),
    })
    return finalize_io_dataframe(std, "Purchase", "Inward", month_label, cl_month_label)


def parse_sales(file, month_label, cl_month_label) -> pd.DataFrame:
    df = read_excel_smart(file, preferred_sheet="Sheet")
    df.columns = [str(c).strip() for c in df.columns]
    fluo_col = _find_matching_col(df.columns, FLUO_ALIASES, is_fluo=True)
    std = pd.DataFrame({
        "Stone ID": df.get("Stone No", df.get("Stone ID", "")),
        "Shape": df.get("Shape", ""),
        "Weight": df.get("Cts", df.get("Weight", 0)),
        "Color": df.get("Color", ""),
        "Clarity": df.get("Clarity", ""),
        "Cut": df.get("Cut", ""),
        "Polish": df.get("Polish", ""),
        "Symmetry": df.get("Symm", df.get("Symmetry", "")),
        "Fluo": df[fluo_col] if fluo_col is not None else "",
        "Rap $": df.get("Live Rap", 0),
        "Cost Amount $": df.get("Cost Amount$", 0),
        "Sale/Sold Amount $": df.get("Final Net Amount$", df.get("Invoice Amount$", 0)),
        "Date": df.get("Inv Date", pd.NaT),
        "Handler": df.get("Handler", ""),
    })
    return finalize_io_dataframe(std, "Sales Invoice", "Outward", month_label, cl_month_label)


def parse_transfer(file, direction: str, month_label: str, cl_month_label: str) -> pd.DataFrame:
    df = read_excel_smart(file, preferred_sheet="Sheet")
    df.columns = [str(c).strip() for c in df.columns]
    handler_col = "Handler To" if direction == "Transfer (+)" else "Handler From"
    status_type = "Inward" if direction == "Transfer (+)" else "Outward"
    fluo_col = _find_matching_col(df.columns, FLUO_ALIASES, is_fluo=True)

    std = pd.DataFrame({
        "Stone ID": df.get("Stone No", df.get("Stone ID", "")),
        "Shape": df.get("Shape", ""),
        "Weight": df.get("WT", df.get("Weight", 0)),
        "Color": df.get("Color", ""),
        "Clarity": df.get("Clarity", ""),
        "Cut": df.get("Cut", ""),
        "Polish": df.get("Polish", ""),
        "Symmetry": df.get("Sym", df.get("Symmetry", "")),
        "Fluo": df[fluo_col] if fluo_col is not None else "",
        "Rap $": df.get("Rap $/Cts", 0),
        "Cost Amount $": df.get("Cost Amt$", 0),
        "Sale/Sold Amount $": df.get("Tran Amt$", df.get("Sal Amt$", 0)),
        "Date": df.get("Date", pd.NaT),
        "Handler": df.get(handler_col, ""),
    })
    return finalize_io_dataframe(std, direction, status_type, month_label, cl_month_label)


def parse_revaluation(file, month_label: str) -> pd.DataFrame:
    df = read_excel_smart(file)
    df.columns = [str(c).strip() for c in df.columns]
    if "Stone ID" in df.columns:
        s = df["Stone ID"].astype(str).str.strip().str.upper()
        mask = ~s.isin(["", "NAN", "NONE", "TOTAL"])
        df = df[mask].copy()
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
    return df


def parse_weight_loss(file, month_label: str, existing_io: pd.DataFrame) -> pd.DataFrame:
    df = read_excel_smart(file, header=1)
    df.columns = [str(c).strip() for c in df.columns]

    expected_23 = [
        "Loss Date", "Stone #", "Shape", "Color", "Clarity", "Cut", "Pol.",
        "Sym.", "Flu.", "W Loss Type", "Old Rap $", "Old Cts.", "Old Dis%",
        "Old $/Cts", "Old Amt $", "New Rap $", "New Cts.", "New Dis%",
        "New $/Cts", "New Amt $", "Loss Cts.", "Diff Dis%", "Diff $/Cts",
    ]
    if len(df.columns) >= 23:
        df = df.iloc[:, :23].copy()
        df.columns = expected_23

    s = df["Stone #"].astype(str).str.strip().str.upper()
    mask = ~s.isin(["", "NAN", "NONE", "TOTAL"])
    df = df[mask].copy()
    df["Stone #"] = s[mask]

    for c in [
        "Old Rap $", "Old Cts.", "Old Dis%", "Old $/Cts", "Old Amt $",
        "New Rap $", "New Cts.", "New Dis%", "New $/Cts", "New Amt $",
        "Loss Cts.", "Diff Dis%", "Diff $/Cts",
    ]:
        if c in df.columns:
            df[c] = clean_numeric(df[c])

    df["Month"] = month_label

    if not existing_io.empty and "Stone ID" in existing_io.columns:
        lookup = (
            existing_io[["Stone ID", "Handler"]]
            .drop_duplicates(subset=["Stone ID"], keep="last")
            .set_index("Stone ID")["Handler"]
            .to_dict()
        )
        df["Handler"] = df["Stone #"].map(lookup).fillna("UNMAPPED")
    else:
        df["Handler"] = "UNMAPPED"

    return df


def parse_current_stock(file, month_label: str) -> pd.DataFrame:
    """Aligns Current Stock to the exact 37 columns (A:AK) of the Excel 'Stock' sheet."""
    df = read_excel_smart(file)
    df.columns = [str(c).strip() for c in df.columns]

    col_aliases = {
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

    num_targets = {
        "Age", "Weight", "Depth %", "Table %", "Rap $", "Disc %", "Price $/Cts",
        "Amount $", "Cost Rap $", "Cost Disc %", "Cost $/Cts", "Cost Amount $",
    }

    out = pd.DataFrame(index=df.index)
    for target, cands in col_aliases.items():
        found = _find_matching_col(df.columns, cands, is_fluo=(target == "Fluo"))
        if found is not None:
            out[target] = clean_numeric(df[found]) if target in num_targets else df[found].fillna("").astype(str).str.strip()
        else:
            out[target] = 0.0 if target in num_targets else ""

    stone_s = out["Stone ID"].astype(str).str.strip().str.upper()
    valid_mask = ~stone_s.isin(["", "NAN", "NONE", "TOTAL", "GRAND TOTAL"])
    out = out[valid_mask].copy()
    out["Stone ID"] = stone_s[valid_mask]

    out["Upload Date"] = pd.to_datetime(out["Upload Date"], errors="coerce")
    out["Pcs"] = 1
    out["Rap Total"] = np.round(out["Weight"] * out["Rap $"], 2)
    out["Cut Group"] = assign_cut_group(out)
    out["Table Black"] = assign_table_black(out["Table Inclusion"])
    out["Side Black"] = assign_side_black(out["Side Inclusion"])
    out["Tinge Status"] = assign_tinge_status(out["Tinge"])
    out["Size Group"] = assign_size_group(out["Weight"])
    out["Age Group"] = assign_age_group(out["Age"])
    out["Month"] = month_label

    return out[STOCK_MASTER_COLS + ["Month"]]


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
# MULTI-MONTH LEDGER CALCULATION & LIVE FORMULA EXPORTER
# ==============================================================================
def build_ledger_table(df_io, df_reval, df_wl, df_manual, month_label, handlers_order, df_stock=None):
    m_io = df_io[df_io["Month"] == month_label]
    cl_io = df_io[(df_io["Cl. Month"] == month_label) & (df_io["Status"] == "Opening")]
    cl_explicit = df_io[(df_io["Month"] == month_label) & (df_io["Status"] == "Closing")]

    piv = m_io.pivot_table(
        index="Handler",
        columns="Status",
        values=["Pcs", "Weight", "Cost Amount $", "Sale/Sold Amount $"],
        aggfunc="sum",
        fill_value=0.0,
    )

    cl_cost_map = cl_io.groupby("Handler")["Cost Amount $"].sum().to_dict() if not cl_io.empty else {}
    cl_wt_map = cl_io.groupby("Handler")["Weight"].sum().to_dict() if not cl_io.empty else {}

    if not cl_explicit.empty and "Handler" in cl_explicit.columns:
        for h, v in cl_explicit.groupby("Handler")["Cost Amount $"].sum().items():
            if float(v) != 0.0:
                cl_cost_map[h] = float(v)
        for h, v in cl_explicit.groupby("Handler")["Weight"].sum().items():
            if float(v) != 0.0:
                cl_wt_map[h] = float(v)

    if not cl_cost_map and df_stock is not None and not df_stock.empty and "Handler" in df_stock.columns:
        stk_m = df_stock[df_stock["Month"] == month_label] if "Month" in df_stock.columns else df_stock
        if not stk_m.empty:
            amt_c = next((c for c in ["Cost Amount $", "Cost Amount$", "Cost Amt$", "Amount $"] if c in stk_m.columns), None)
            wt_c = next((c for c in ["Weight", "Cts", "WT", "Carat"] if c in stk_m.columns), None)
            if amt_c:
                for h, v in stk_m.groupby("Handler")[amt_c].apply(lambda s: clean_numeric(s).sum()).items():
                    if float(v) != 0.0:
                        cl_cost_map[h] = float(v)
            if wt_c:
                cl_wt_map = stk_m.groupby("Handler")[wt_c].apply(lambda s: clean_numeric(s).sum()).to_dict()

    rev_map = (
        df_reval[df_reval["Month"] == month_label].groupby("Handler")["PL Amount$"].sum().to_dict()
        if (not df_reval.empty and "PL Amount$" in df_reval.columns) else {}
    )
    wl_map = (
        df_wl[df_wl["Month"] == month_label].groupby("Handler")["Loss Cts."].sum().to_dict()
        if (not df_wl.empty and "Loss Cts." in df_wl.columns) else {}
    )
    exp_map, int_map = {}, {}
    if not df_manual.empty:
        man_m = df_manual[df_manual["Month"] == month_label]
        exp_map = man_m.set_index("Handler")["Expense ($)"].to_dict()
        int_map = man_m.set_index("Handler")["Interest ($)"].to_dict()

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
        cc_r = (cc_a / cc_w) if cc_w else 0.0

        pl_a = (cc_a - ce_a) if cc_a > 0 else 0.0
        pl_pct = (pl_a / cc_a * 100.0) if cc_a > 0 else 0.0
        inflow_a = op_a + pu_a + in_a + tp_a
        sale_pct = ((sa_a + tm_a) / inflow_a * 100.0) if inflow_a > 0 else 0.0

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
            "cc_r": cc_r, "cc_a": cc_a,
            "pl_a": pl_a, "pl_pct": pl_pct, "sale_pct": sale_pct,
        })

    return _append_total_row(pd.DataFrame(rows))


def _append_total_row(df_res: pd.DataFrame, total_label: str = "Total") -> pd.DataFrame:
    tot = {"Handler": total_label}
    sum_cols = [
        "op_p", "op_w", "op_a", "pu_p", "pu_w", "pu_a",
        "in_p", "in_w", "in_a", "tp_p", "tp_w", "tp_a",
        "sa_p", "sa_w", "sa_a", "tm_p", "tm_w", "tm_a",
        "wl_w", "exp_a", "int_a", "rev_a", "ce_p", "ce_w", "ce_a", "cc_a", "pl_a",
    ]
    for c in sum_cols:
        tot[c] = df_res[c].sum()
    tot["op_r"] = tot["op_a"] / tot["op_w"] if tot["op_w"] else 0.0
    tot["pu_r"] = tot["pu_a"] / tot["pu_w"] if tot["pu_w"] else 0.0
    tot["in_r"] = tot["in_a"] / tot["in_w"] if tot["in_w"] else 0.0
    tot["tp_r"] = tot["tp_a"] / tot["tp_w"] if tot["tp_w"] else 0.0
    tot["sa_r"] = tot["sa_a"] / tot["sa_w"] if tot["sa_w"] else 0.0
    tot["tm_r"] = tot["tm_a"] / tot["tm_w"] if tot["tm_w"] else 0.0
    tot["ce_r"] = tot["ce_a"] / tot["ce_w"] if tot["ce_w"] else 0.0
    tot["cc_r"] = tot["cc_a"] / tot["ce_w"] if tot["ce_w"] else 0.0
    tot["pl_pct"] = (tot["pl_a"] / tot["cc_a"] * 100.0) if tot["cc_a"] else 0.0
    tot_inflow = tot["op_a"] + tot["pu_a"] + tot["in_a"] + tot["tp_a"]
    tot["sale_pct"] = ((tot["sa_a"] + tot["tm_a"]) / tot_inflow * 100.0) if tot_inflow else 0.0
    return pd.concat([df_res, pd.DataFrame([tot])], ignore_index=True)


def build_all_months_ledgers(df_io, df_reval, df_wl, df_manual, handlers_order, df_stock=None):
    present_months = df_io["Month"].dropna().astype(str).unique().tolist()
    ordered_all = [m for m in MONTHS_LIST if m in present_months] + [m for m in present_months if m not in MONTHS_LIST]

    active_set = set()
    if not df_io.empty and "Status" in df_io.columns:
        non_op = df_io[df_io["Status"].astype(str).str.strip() != "Opening"]
        active_set.update(non_op["Month"].dropna().astype(str).unique().tolist())
    if df_reval is not None and not df_reval.empty and "Month" in df_reval.columns:
        active_set.update(df_reval["Month"].dropna().astype(str).unique().tolist())
    if df_wl is not None and not df_wl.empty and "Month" in df_wl.columns:
        active_set.update(df_wl["Month"].dropna().astype(str).unique().tolist())
    if df_manual is not None and not df_manual.empty and "Month" in df_manual.columns:
        man_nz = df_manual[(clean_numeric(df_manual["Expense ($)"]).abs() > 0) | (clean_numeric(df_manual["Interest ($)"]).abs() > 0)]
        active_set.update(man_nz["Month"].dropna().astype(str).unique().tolist())

    ordered_months = [m for m in ordered_all if m in active_set]
    if not ordered_months:
        ordered_months = ordered_all

    per_month_dfs = {}
    for m in ordered_months:
        per_month_dfs[m] = build_ledger_table(df_io, df_reval, df_wl, df_manual, m, handlers_order, df_stock=df_stock)

    sum_cols = [
        "op_p", "op_w", "op_a", "pu_p", "pu_w", "pu_a",
        "in_p", "in_w", "in_a", "tp_p", "tp_w", "tp_a",
        "sa_p", "sa_w", "sa_a", "tm_p", "tm_w", "tm_a",
        "wl_w", "exp_a", "int_a", "rev_a", "ce_p", "ce_w", "ce_a", "cc_a", "pl_a",
    ]
    all_data_rows = pd.concat([df[df["Handler"] != "Total"] for df in per_month_dfs.values()], ignore_index=True)
    grp_h = all_data_rows.groupby("Handler", as_index=False)[sum_cols].sum()
    grp_h["__ord"] = grp_h["Handler"].apply(lambda x: handlers_order.index(x) if x in handlers_order else 999)
    grp_h = grp_h.sort_values("__ord").drop(columns="__ord").reset_index(drop=True)
    grp_h["op_r"] = np.where(grp_h["op_w"] > 0, grp_h["op_a"] / grp_h["op_w"], 0.0)
    grp_h["pu_r"] = np.where(grp_h["pu_w"] > 0, grp_h["pu_a"] / grp_h["pu_w"], 0.0)
    grp_h["in_r"] = np.where(grp_h["in_w"] > 0, grp_h["in_a"] / grp_h["in_w"], 0.0)
    grp_h["tp_r"] = np.where(grp_h["tp_w"] > 0, grp_h["tp_a"] / grp_h["tp_w"], 0.0)
    grp_h["sa_r"] = np.where(grp_h["sa_w"] > 0, grp_h["sa_a"] / grp_h["sa_w"], 0.0)
    grp_h["tm_r"] = np.where(grp_h["tm_w"] > 0, grp_h["tm_a"] / grp_h["tm_w"], 0.0)
    grp_h["ce_r"] = np.where(grp_h["ce_w"] > 0, grp_h["ce_a"] / grp_h["ce_w"], 0.0)
    grp_h["cc_r"] = np.where(grp_h["ce_w"] > 0, grp_h["cc_a"] / grp_h["ce_w"], 0.0)
    grp_h["pl_pct"] = np.where(grp_h["cc_a"] > 0, grp_h["pl_a"] / grp_h["cc_a"] * 100.0, 0.0)
    inflow_h = grp_h["op_a"] + grp_h["pu_a"] + grp_h["in_a"] + grp_h["tp_a"]
    grp_h["sale_pct"] = np.where(inflow_h > 0, (grp_h["sa_a"] + grp_h["tm_a"]) / inflow_h * 100.0, 0.0)
    df_all_handlers = _append_total_row(grp_h)

    m_rows = []
    for m in ordered_months:
        tot_r = per_month_dfs[m][per_month_dfs[m]["Handler"] == "Total"].iloc[0].to_dict()
        tot_r["Handler"] = m
        m_rows.append(tot_r)
    df_all_months = _append_total_row(pd.DataFrame(m_rows))

    return ordered_months, per_month_dfs, df_all_handlers, df_all_months


def render_excel_ledger_html(df_led: pd.DataFrame, block_title: str, banner_text: str = None) -> str:
    """Renders dark-themed Ledger table: Plus/Inward = Blue font, Minus/Outward = Red font, Bold Dark Total."""
    def f_int(v): return f"{v:,.0f}" if v != 0 else "0"
    def f_wt(v): return f"{v:,.2f}"
    def f_cur(v): return f"$ {v:,.2f}" if abs(v) > 0.004 else "$ -"
    def f_rate(v): return f"$ {v:,.2f}" if abs(v) > 0.004 else ""
    def f_pct(v): return f"{v:,.2f}%"
    def s_cls(v): return "c-profit" if v > 0.004 else ("c-minus" if v < -0.004 else "c-neu")

    css = """
    <style>
    .ledger-outer {
        width: 100%; border: 1px solid #30363d; border-radius: 6px;
        overflow: hidden; background: #0e1117; margin-bottom: 20px;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.35);
    }
    .ledger-wrap { width: 100%; overflow-x: auto; background: #0e1117; }
    table.xl-ledger {
        border-collapse: collapse; font-family: 'Century Gothic', Arial, sans-serif;
        font-size: 12px; width: max-content; color: #e6edf3;
    }
    table.xl-ledger th, table.xl-ledger td {
        border: 1px solid #262c36; padding: 5px 8px; text-align: right; white-space: nowrap;
    }
    table.xl-ledger th { text-align: center; font-weight: 700; }
    table.xl-ledger td.col-h, table.xl-ledger th.col-h {
        position: sticky; left: 0; z-index: 3; text-align: left; font-weight: 700;
        background: #161b22; color: #f0f6fc; border-right: 2px solid #30363d;
    }
    table.xl-ledger th.col-h { background: #1c2431; color: #f0f6fc; z-index: 4; }
    .banner-row {
        background: linear-gradient(90deg, #161b22, #1f2937); color: #f0f6fc;
        font-size: 15px; font-weight: 700; text-align: center; padding: 7px;
        border-bottom: 1px solid #30363d;
    }
    .h-plus   { background: #161b22; color: #9ab9d4; }
    .h-plus2  { background: #1c2128; color: #a7c2d9; }
    .h-minus  { background: #161b22; color: #d69494; }
    .h-minus2 { background: #1c2128; color: #dea5a5; }
    .h-neu    { background: #161b22; color: #d8dee6; }
    .h-neu2   { background: #1c2128; color: #b8c2ce; }
    table.xl-ledger tbody tr:nth-child(odd) td { background: #0e1117; }
    table.xl-ledger tbody tr:nth-child(even) td { background: #131720; }
    table.xl-ledger tbody tr:hover td { background: #1c2431; }
    table.xl-ledger tbody tr td.col-h { background: #161b22; }
    .c-plus  { color: #89aecb !important; font-weight: 500; }
    .c-minus { color: #d48484 !important; font-weight: 500; }
    .c-neu   { color: #d8dee6 !important; }
    tr.tot-row td {
        background: #1f2d40 !important;
        font-weight: 700 !important;
        font-size: 12.5px;
        border-top: 2px solid #4a6b8a !important;
        border-bottom: 2px solid #4a6b8a !important;
    }
    tr.tot-row td.col-h { background: #25374f !important; color: #f0f4f8 !important; }
    tr.tot-row td.c-plus { color: #a5c4dd !important; }
    tr.tot-row td.c-minus { color: #e2a0a0 !important; }
    .c-profit { color: #3fa35b !important; font-weight: 600; }
    tr.tot-row td.c-profit { color: #5eb876 !important; }
    tr.tot-row td.c-neu { color: #ffffff !important; }
    </style>
    """

    html = [css, '<div class="ledger-outer">']
    if banner_text:
        html.append(f'<div class="banner-row">{banner_text}</div>')
    html.append('<div class="ledger-wrap"><table class="xl-ledger"><thead>')
    html.append(
        '<tr>'
        '<th class="col-h"></th>'
        '<th class="h-plus" colspan="4">Opening (+)</th>'
        '<th class="h-plus" colspan="4">Purchase (+)</th>'
        '<th class="h-plus" colspan="4">New Inward (+)</th>'
        '<th class="h-plus" colspan="4">Transfer (+)</th>'
        '<th class="h-minus" colspan="4">Sales Invoice (-)</th>'
        '<th class="h-minus" colspan="4">Transfer (-)</th>'
        '<th class="h-minus" colspan="1">Weight Loss (-)</th>'
        '<th class="h-minus" colspan="1">Expense (-)</th>'
        '<th class="h-plus" colspan="1">Interest (+)</th>'
        '<th class="h-neu" colspan="1">Stock Revaluation (+/-)</th>'
        '<th class="h-neu" colspan="4">Closing (Effective)</th>'
        '<th class="h-neu" colspan="2">Closing (Current)</th>'
        '<th class="h-neu" colspan="2">Actual P/L</th>'
        '<th class="h-neu" colspan="1">Sale %</th>'
        '</tr>'
    )
    html.append(
        '<tr>'
        f'<th class="col-h">{block_title}</th>'
        + ('<th class="h-plus2">Pcs</th><th class="h-plus2">Weight</th><th class="h-plus2">$/Cts</th><th class="h-plus2">Amount $</th>' * 4)
        + ('<th class="h-minus2">Pcs</th><th class="h-minus2">Weight</th><th class="h-minus2">$/Cts</th><th class="h-minus2">Amount $</th>' * 2)
        + '<th class="h-minus2">Cts</th>'
        + '<th class="h-minus2">Amount $</th>'
        + '<th class="h-plus2">Amount $</th>'
        + '<th class="h-neu2">Amount $</th>'
        + '<th class="h-neu2">Pcs</th><th class="h-neu2">Weight</th><th class="h-neu2">$/Cts</th><th class="h-neu2">Amount $</th>'
        + '<th class="h-neu2">$/Cts</th><th class="h-neu2">Amount $</th>'
        + '<th class="h-neu2">P/L Amount $</th><th class="h-neu2">P/L %</th>'
        + '<th class="h-neu2">Sale %</th>'
        + '</tr></thead><tbody>'
    )

    for _, r in df_led.iterrows():
        is_tot = r["Handler"] == "Total"
        tr_cls = ' class="tot-row"' if is_tot else ""
        rev_c = s_cls(r["rev_a"])
        pl_c = s_cls(r["pl_a"])
        plp_c = s_cls(r["pl_pct"])

        html.append(
            f"<tr{tr_cls}>"
            f'<td class="col-h">{r["Handler"]}</td>'
            f'<td class="c-plus">{f_int(r["op_p"])}</td><td class="c-plus">{f_wt(r["op_w"])}</td><td class="c-plus">{f_rate(r["op_r"])}</td><td class="c-plus">{f_cur(r["op_a"])}</td>'
            f'<td class="c-plus">{f_int(r["pu_p"])}</td><td class="c-plus">{f_wt(r["pu_w"])}</td><td class="c-plus">{f_rate(r["pu_r"])}</td><td class="c-plus">{f_cur(r["pu_a"])}</td>'
            f'<td class="c-plus">{f_int(r["in_p"])}</td><td class="c-plus">{f_wt(r["in_w"])}</td><td class="c-plus">{f_rate(r["in_r"])}</td><td class="c-plus">{f_cur(r["in_a"])}</td>'
            f'<td class="c-plus">{f_int(r["tp_p"])}</td><td class="c-plus">{f_wt(r["tp_w"])}</td><td class="c-plus">{f_rate(r["tp_r"])}</td><td class="c-plus">{f_cur(r["tp_a"])}</td>'
            f'<td class="c-minus">{f_int(r["sa_p"])}</td><td class="c-minus">{f_wt(r["sa_w"])}</td><td class="c-minus">{f_rate(r["sa_r"])}</td><td class="c-minus">{f_cur(r["sa_a"])}</td>'
            f'<td class="c-minus">{f_int(r["tm_p"])}</td><td class="c-minus">{f_wt(r["tm_w"])}</td><td class="c-minus">{f_rate(r["tm_r"])}</td><td class="c-minus">{f_cur(r["tm_a"])}</td>'
            f'<td class="c-minus">{f_wt(r["wl_w"])}</td>'
            f'<td class="c-minus">{f_cur(r["exp_a"])}</td>'
            f'<td class="c-plus">{f_cur(r["int_a"])}</td>'
            f'<td class="{rev_c}">{f_cur(r["rev_a"])}</td>'
            f'<td class="c-neu">{f_int(r["ce_p"])}</td><td class="c-neu">{f_wt(r["ce_w"])}</td><td class="c-neu">{f_rate(r["ce_r"])}</td><td class="c-neu">{f_cur(r["ce_a"])}</td>'
            f'<td class="c-neu">{f_rate(r["cc_r"])}</td><td class="c-neu">{f_cur(r["cc_a"])}</td>'
            f'<td class="{pl_c}">{f_cur(r["pl_a"])}</td><td class="{plp_c}">{f_pct(r["pl_pct"])}</td>'
            f'<td class="c-neu">{f_pct(r["sale_pct"])}</td>'
            "</tr>"
        )

    html.append("</tbody></table></div></div>")
    return "".join(html)


def generate_multi_month_ledger_excel(ordered_months: list, per_month_dfs: dict, handlers_order: list) -> bytes:
    """Exports full Multi-Month Ledger (Month blocks + All Handlers + All Months) with 100% live Excel formulas."""
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet("Ledger")
    ws.hide_gridlines(2)

    base_font = {"font_name": "Century Gothic", "font_size": 10}
    bdr = {"border": 1, "border_color": "#808080"}

    def mk_fmt(bg=None, fg="#000000", bold=False, align="right", num_fmt=None, top_b=1, bot_b=1):
        d = {**base_font, **bdr, "font_color": fg, "bold": bold, "align": align, "valign": "vcenter", "top": top_b, "bottom": bot_b}
        if bg: d["bg_color"] = bg
        if num_fmt: d["num_format"] = num_fmt
        return wb.add_format(d)

    NF_INT, NF_WT, NF_PCT = "#,##0", "#,##0.00", "0.00%"
    NF_CUR = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'

    f_banner = wb.add_format({**base_font, "font_size": 14, "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F4E78", "align": "center", "valign": "vcenter"})
    f_h_col  = mk_fmt("#D9E1F2", "#000000", True, "center")
    f_gb1, f_gb2 = mk_fmt("#DDEBF7", "#1F4E78", True, "center"), mk_fmt("#5B9BD5", "#000000", True, "center")
    f_gp1, f_gp2 = mk_fmt("#F8CBAD", "#9C0006", True, "center"), mk_fmt("#F4B084", "#000000", True, "center")
    f_glb, f_gst = mk_fmt("#D9E1F2", "#1F4E78", True, "center"), mk_fmt("#8EA9DB", "#000000", True, "center")
    f_ggr, f_glg = mk_fmt("#A9D08E", "#000000", True, "center"), mk_fmt("#C6E0B4", "#000000", True, "center")

    f_handler = mk_fmt("#FFFFFF", "#1F4E78", True, "left")
    f_b_int, f_b_wt, f_b_cur = mk_fmt("#EFF5FB", "#1F4E78", False, "right", NF_INT), mk_fmt("#EFF5FB", "#1F4E78", False, "right", NF_WT), mk_fmt("#EFF5FB", "#1F4E78", False, "right", NF_CUR)
    f_p_int, f_p_wt, f_p_cur = mk_fmt("#FDF2EB", "#9C0006", False, "right", NF_INT), mk_fmt("#FDF2EB", "#9C0006", False, "right", NF_WT), mk_fmt("#FDF2EB", "#9C0006", False, "right", NF_CUR)
    f_s_int, f_s_wt, f_s_cur = mk_fmt("#E8EEF8", "#1F4E78", False, "right", NF_INT), mk_fmt("#E8EEF8", "#1F4E78", False, "right", NF_WT), mk_fmt("#E8EEF8", "#1F4E78", False, "right", NF_CUR)
    f_g_cur, f_g_pct = mk_fmt("#EDF6E8", "#000000", False, "right", NF_CUR), mk_fmt("#EDF6E8", "#000000", False, "right", NF_PCT)

    f_th = mk_fmt("#1F4E78", "#FFFFFF", True, "left", None, 2, 2)
    f_tb_i, f_tb_w, f_tb_c = mk_fmt("#2F5597", "#FFFFFF", True, "right", NF_INT, 2, 2), mk_fmt("#2F5597", "#FFFFFF", True, "right", NF_WT, 2, 2), mk_fmt("#2F5597", "#FFFFFF", True, "right", NF_CUR, 2, 2)
    f_tp_i, f_tp_w, f_tp_c = mk_fmt("#C55A11", "#FFFFFF", True, "right", NF_INT, 2, 2), mk_fmt("#C55A11", "#FFFFFF", True, "right", NF_WT, 2, 2), mk_fmt("#C55A11", "#FFFFFF", True, "right", NF_CUR, 2, 2)
    f_ts_i, f_ts_w, f_ts_c = mk_fmt("#3B5998", "#FFFFFF", True, "right", NF_INT, 2, 2), mk_fmt("#3B5998", "#FFFFFF", True, "right", NF_WT, 2, 2), mk_fmt("#3B5998", "#FFFFFF", True, "right", NF_CUR, 2, 2)
    f_tg_c, f_tg_p = mk_fmt("#548235", "#FFFFFF", True, "right", NF_CUR, 2, 2), mk_fmt("#548235", "#FFFFFF", True, "right", NF_PCT, 2, 2)

    f_pos = wb.add_format({"bg_color": "#00B050", "font_color": "#FFFFFF", "bold": True})
    f_neg = wb.add_format({"bg_color": "#FF0000", "font_color": "#FFFFFF", "bold": True})

    def write_block_headers(top_row_idx: int, label_text: str):
        ws.set_row(top_row_idx, 22)
        ws.write(top_row_idx, 0, "", f_h_col)
        for sc, ec, title, fm in [
            (1, 4, "Opening", f_gb1), (5, 8, "Purchase", f_gb1),
            (9, 12, "New Inward", f_gb1), (13, 16, "Transfer (+)", f_gb1),
            (17, 20, "Sales Invoice", f_gp1), (21, 24, "Transfer (-)", f_gp1),
            (29, 32, "Closing (Effective)", f_gst), (33, 34, "Closing (Current)", f_ggr),
            (35, 36, "Actual P/L", f_ggr),
        ]:
            ws.merge_range(top_row_idx, sc, top_row_idx, ec, title, fm)
        ws.write(top_row_idx, 25, "Weight Loss (-)", f_gp1)
        ws.write(top_row_idx, 26, "Expense (+)", f_glb)
        ws.write(top_row_idx, 27, "Interest (+)", f_glb)
        ws.write(top_row_idx, 28, "Stock Revaluation (+/-)", f_gp1)
        ws.write(top_row_idx, 37, "Sale %", f_glg)

        sub_r = top_row_idx + 1
        ws.set_row(sub_r, 20)
        ws.write(sub_r, 0, label_text, f_h_col)
        sub4 = ["Pcs", "Weight", "$/Cts", "Amount $"]
        for bs in [1, 5, 9, 13]:
            for i, lbl in enumerate(sub4): ws.write(sub_r, bs + i, lbl, f_gb2)
        for bs in [17, 21]:
            for i, lbl in enumerate(sub4): ws.write(sub_r, bs + i, lbl, f_gp2)
        ws.write(sub_r, 25, "Cts", f_gp2)
        ws.write(sub_r, 26, "Amount $", f_gb2)
        ws.write(sub_r, 27, "Amount $", f_gb2)
        ws.write(sub_r, 28, "Amount $", f_gp2)
        for i, lbl in enumerate(sub4): ws.write(sub_r, 29 + i, lbl, f_gst)
        ws.write(sub_r, 33, "$/Cts", f_ggr); ws.write(sub_r, 34, "Amount $", f_ggr)
        ws.write(sub_r, 35, "P/L Amount $", f_ggr); ws.write(sub_r, 36, "P/L %", f_ggr)
        ws.write(sub_r, 37, "Sale %", f_glg)

    def write_derived_formulas(row_i: int):
        er = row_i + 1
        ws.write_formula(row_i, 3,  f'=IFERROR(E{er}/C{er},"")', f_b_cur)
        ws.write_formula(row_i, 7,  f'=IFERROR(I{er}/G{er},"")', f_b_cur)
        ws.write_formula(row_i, 11, f'=IFERROR(M{er}/K{er},"")', f_b_cur)
        ws.write_formula(row_i, 15, f'=IFERROR(Q{er}/O{er},"")', f_b_cur)
        ws.write_formula(row_i, 19, f'=IFERROR(U{er}/S{er},"")', f_p_cur)
        ws.write_formula(row_i, 23, f'=IFERROR(Y{er}/W{er},"")', f_p_cur)
        ws.write_formula(row_i, 29, f"=IFERROR(B{er}+F{er}+J{er}+N{er}-R{er}-V{er},0)", f_s_int)
        ws.write_formula(row_i, 30, f"=IFERROR(C{er}+G{er}+K{er}+O{er}-S{er}-W{er}-Z{er},0)", f_s_wt)
        ws.write_formula(row_i, 31, f'=IFERROR(AG{er}/AE{er},"")', f_s_cur)
        ws.write_formula(row_i, 32, f"=IFERROR(E{er}+I{er}+M{er}+Q{er}-U{er}-Y{er}-AA{er}+AB{er},0)", f_s_cur)
        ws.write_formula(row_i, 33, f'=IFERROR(AI{er}/AE{er},"")', f_g_cur)
        ws.write_formula(row_i, 35, f"=IF(AI{er}>0,IFERROR(AI{er}-AG{er},0),0)", f_g_cur)
        ws.write_formula(row_i, 36, f"=IFERROR(ROUND(AJ{er}/AI{er},4),0)", f_g_pct)
        ws.write_formula(row_i, 37, f"=IFERROR((U{er}+Y{er})/(E{er}+I{er}+M{er}+Q{er}),0)", f_g_pct)

    def write_total_row(tot_i: int, first_er: int, last_er: int):
        tr = tot_i + 1
        ws.set_row(tot_i, 22)
        ws.write(tot_i, 0, "Total", f_th)
        for ci, col_ltr, fmt in [
            (1, "B", f_tb_i), (2, "C", f_tb_w), (4, "E", f_tb_c), (5, "F", f_tb_i), (6, "G", f_tb_w), (8, "I", f_tb_c),
            (9, "J", f_tb_i), (10, "K", f_tb_w), (12, "M", f_tb_c), (13, "N", f_tb_i), (14, "O", f_tb_w), (16, "Q", f_tb_c),
            (17, "R", f_tp_i), (18, "S", f_tp_w), (20, "U", f_tp_c), (21, "V", f_tp_i), (22, "W", f_tp_w), (24, "Y", f_tp_c),
            (25, "Z", f_tp_w), (26, "AA", f_tb_c), (27, "AB", f_tb_c), (28, "AC", f_tp_c),
            (29, "AD", f_ts_i), (30, "AE", f_ts_w), (32, "AG", f_ts_c), (34, "AI", f_tg_c), (35, "AJ", f_tg_c),
        ]:
            ws.write_formula(tot_i, ci, f"=SUM({col_ltr}{first_er}:{col_ltr}{last_er})", fmt)

        for ci, num_c, den_c, fmt in [
            (3, "E", "C", f_tb_c), (7, "I", "G", f_tb_c), (11, "M", "K", f_tb_c), (15, "Q", "O", f_tb_c),
            (19, "U", "S", f_tp_c), (23, "Y", "W", f_tp_c), (31, "AG", "AE", f_ts_c), (33, "AI", "AE", f_tg_c),
        ]:
            ws.write_formula(tot_i, ci, f'=IFERROR({num_c}{tr}/{den_c}{tr},"")', fmt)

        ws.write_formula(tot_i, 36, f"=IFERROR(ROUND(AJ{tr}/AI{tr},4),0)", f_tg_p)
        ws.write_formula(tot_i, 37, f"=IFERROR((U{tr}+Y{tr})/(E{tr}+I{tr}+M{tr}+Q{tr}),0)", f_tg_p)
        ws.conditional_format(first_er - 1, 36, tot_i, 36, {"type": "cell", "criteria": ">", "value": 0, "format": f_pos})
        ws.conditional_format(first_er - 1, 36, tot_i, 36, {"type": "cell", "criteria": "<", "value": 0, "format": f_neg})

    ws.set_row(1, 26)
    ws.merge_range(1, 0, 1, 37, f"Ledger Updated till {ordered_months[-1]}", f_banner)

    cur_row = 2
    handler_row_map = {h: [] for h in handlers_order}
    month_total_er = {}
    input_cols = [
        (1, "B", f_b_int), (2, "C", f_b_wt), (4, "E", f_b_cur),
        (5, "F", f_b_int), (6, "G", f_b_wt), (8, "I", f_b_cur),
        (9, "J", f_b_int), (10, "K", f_b_wt), (12, "M", f_b_cur),
        (13, "N", f_b_int), (14, "O", f_b_wt), (16, "Q", f_b_cur),
        (17, "R", f_p_int), (18, "S", f_p_wt), (20, "U", f_p_cur),
        (21, "V", f_p_int), (22, "W", f_p_wt), (24, "Y", f_p_cur),
        (25, "Z", f_p_wt), (26, "AA", f_b_cur), (27, "AB", f_b_cur), (28, "AC", f_p_cur),
        (34, "AI", f_g_cur),
    ]

    for m in ordered_months:
        write_block_headers(cur_row, m)
        first_er = cur_row + 3
        df_m = per_month_dfs[m]
        data_m = df_m[df_m["Handler"] != "Total"].set_index("Handler")

        for idx, h in enumerate(handlers_order):
            ri = cur_row + 2 + idx
            er = ri + 1
            handler_row_map[h].append(er)
            ws.set_row(ri, 19)
            ws.write(ri, 0, h, f_handler)
            r = data_m.loc[h] if h in data_m.index else pd.Series(0.0, index=df_m.columns)
            ws.write_number(ri, 1, r["op_p"], f_b_int); ws.write_number(ri, 2, r["op_w"], f_b_wt); ws.write_number(ri, 4, r["op_a"], f_b_cur)
            ws.write_number(ri, 5, r["pu_p"], f_b_int); ws.write_number(ri, 6, r["pu_w"], f_b_wt); ws.write_number(ri, 8, r["pu_a"], f_b_cur)
            ws.write_number(ri, 9, r["in_p"], f_b_int); ws.write_number(ri, 10, r["in_w"], f_b_wt); ws.write_number(ri, 12, r["in_a"], f_b_cur)
            ws.write_number(ri, 13, r["tp_p"], f_b_int); ws.write_number(ri, 14, r["tp_w"], f_b_wt); ws.write_number(ri, 16, r["tp_a"], f_b_cur)
            ws.write_number(ri, 17, r["sa_p"], f_p_int); ws.write_number(ri, 18, r["sa_w"], f_p_wt); ws.write_number(ri, 20, r["sa_a"], f_p_cur)
            ws.write_number(ri, 21, r["tm_p"], f_p_int); ws.write_number(ri, 22, r["tm_w"], f_p_wt); ws.write_number(ri, 24, r["tm_a"], f_p_cur)
            ws.write_number(ri, 25, r["wl_w"], f_p_wt); ws.write_number(ri, 26, r["exp_a"], f_b_cur); ws.write_number(ri, 27, r["int_a"], f_b_cur); ws.write_number(ri, 28, r["rev_a"], f_p_cur)
            ws.write_number(ri, 34, r["cc_a"], f_g_cur)
            write_derived_formulas(ri)

        tot_i = cur_row + 2 + len(handlers_order)
        write_total_row(tot_i, first_er, tot_i)
        month_total_er[m] = tot_i + 1
        cur_row = tot_i + 2

    write_block_headers(cur_row, "All Handlers")
    ah_first_er = cur_row + 3
    for idx, h in enumerate(handlers_order):
        ri = cur_row + 2 + idx
        ws.set_row(ri, 19)
        ws.write(ri, 0, h, f_handler)
        h_rows = handler_row_map[h]
        for ci, cl, fmt in input_cols:
            expr = "+".join([f"{cl}{r_num}" for r_num in h_rows])
            ws.write_formula(ri, ci, f"={expr}", fmt)
        write_derived_formulas(ri)
    ah_tot_i = cur_row + 2 + len(handlers_order)
    write_total_row(ah_tot_i, ah_first_er, ah_tot_i)
    cur_row = ah_tot_i + 2

    write_block_headers(cur_row, "All Months")
    am_first_er = cur_row + 3
    for idx, m in enumerate(ordered_months):
        ri = cur_row + 2 + idx
        m_tr = month_total_er[m]
        ws.set_row(ri, 19)
        ws.write(ri, 0, m, f_handler)
        for ci, cl, fmt in input_cols:
            ws.write_formula(ri, ci, f"={cl}{m_tr}", fmt)
        write_derived_formulas(ri)
    am_tot_i = cur_row + 2 + len(ordered_months)
    write_total_row(am_tot_i, am_first_er, am_tot_i)

    ws.set_column(0, 0, 24)
    for c in range(1, 38):
        ws.set_column(c, c, 9 if c in [1, 5, 9, 13, 17, 21, 29] else (11 if c in [2, 6, 10, 14, 18, 22, 25, 30, 36, 37] else (13 if c in [3, 7, 11, 15, 19, 23, 31, 33] else 16)))
    ws.freeze_panes(4, 1)
    wb.close()
    return output.getvalue()
# ==================== END OF PART 1 ====================

# ==============================================================================
# GOODS IN-OUT SUMMARY ENGINE (EXACT 25-COL FORMAT: NO $/CTS, INWARD/OUTWARD COMBINED)
# ==============================================================================
def _calc_sales_days(df_io: pd.DataFrame) -> int:
    if df_io.empty or "Date" not in df_io.columns:
        return 15
    dts = pd.to_datetime(df_io["Date"], errors="coerce").dropna()
    if dts.empty:
        return 15
    max_dt = dts.max()
    start_dt = pd.Timestamp("2026-11-15")
    days = int(np.ceil((max_dt - start_dt).total_seconds() / 86400.0))
    return max(1, days)


def build_gio_section(
    df_io: pd.DataFrame,
    df_stock: pd.DataFrame,
    df_reval: pd.DataFrame,
    df_manual: pd.DataFrame,
    dim_type: str,
    keys_order: list,
    first_month: str,
    days_elapsed: int,
    include_expense: bool = False,
    filter_handler=None,
    filter_month=None,
    hide_empty: bool = False,
    min_weight=None,
    max_weight=None,
) -> pd.DataFrame:
    io_sub = apply_weight_range(df_io.copy(), "Weight", min_weight, max_weight)
    stk_sub = apply_weight_range(df_stock.copy(), "Weight", min_weight, max_weight) if df_stock is not None else pd.DataFrame()
    rev_sub = df_reval.copy() if df_reval is not None else pd.DataFrame()
    if not rev_sub.empty:
        rev_wt_c = "Dia. Cts" if "Dia. Cts" in rev_sub.columns else ("Weight" if "Weight" in rev_sub.columns else None)
        if rev_wt_c:
            rev_sub = apply_weight_range(rev_sub, rev_wt_c, min_weight, max_weight)

    h_list = (
        [str(x) for x in filter_handler if str(x).strip() and str(x) != "ALL"]
        if isinstance(filter_handler, (list, tuple, set))
        else ([str(filter_handler)] if (filter_handler and filter_handler != "ALL") else [])
    )
    m_list = (
        [str(x) for x in filter_month if str(x).strip() and str(x) != "ALL"]
        if isinstance(filter_month, (list, tuple, set))
        else ([str(filter_month)] if (filter_month and filter_month != "ALL") else [])
    )
    m_list = sorted(m_list, key=lambda x: MONTHS_LIST.index(x) if x in MONTHS_LIST else 999)
    last_sel_month = m_list[-1] if m_list else first_month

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

    stk_col_map = {
        "Handler": "Handler", "Shape": "Shape", "Size": "Size Group",
        "Color": "Color", "Clarity": "Clarity", "Cut Group": "Cut Group", "Fluo": "Fluo",
    }
    rev_col_map = {
        "Month": "Month", "Handler": "Handler", "Shape": "Shape", "Size": "Size",
        "Color": "Colour", "Clarity": "Clarity", "Cut Group": "Cut_G", "Fluo": "Fluo",
    }

    def _agg_map(frame, col, val_col):
        if frame.empty or col not in frame.columns or val_col not in frame.columns:
            return {}
        return frame.groupby(col)[val_col].apply(lambda s: clean_numeric(s).sum()).to_dict()

    dim_col = dim_type
    op_p_m = _agg_map(io_op, dim_col, "Pcs")
    op_w_m = _agg_map(io_op, dim_col, "Weight")
    op_a_m = _agg_map(io_op, dim_col, "Cost Amount $")

    in_p_m = _agg_map(io_in, dim_col, "Pcs")
    in_w_m = _agg_map(io_in, dim_col, "Weight")
    in_a_m = _agg_map(io_in, dim_col, "Cost Amount $")

    out_p_m = _agg_map(io_out, dim_col, "Pcs")
    out_w_m = _agg_map(io_out, dim_col, "Weight")
    out_c_m = _agg_map(io_out, dim_col, "Cost Amount $")
    out_s_m = _agg_map(io_out, dim_col, "Sale/Sold Amount $")

    if dim_type == "Month":
        cl_op = df_io[df_io["Status Type"] == "Opening"]
        cs_c_m = _agg_map(cl_op, "Cl. Month", "Cost Amount $")
        cs_s_m = _agg_map(cl_op, "Cl. Month", "Sale/Sold Amount $")
        cl_exp = df_io[df_io["Status"] == "Closing"]
        if not cl_exp.empty:
            for k_m, v_c in _agg_map(cl_exp, "Month", "Cost Amount $").items():
                if not cs_c_m.get(k_m):
                    cs_c_m[k_m] = v_c
            for k_m, v_s in _agg_map(cl_exp, "Month", "Sale/Sold Amount $").items():
                if not cs_s_m.get(k_m):
                    cs_s_m[k_m] = v_s
        if not stk_sub.empty and "Month" in stk_sub.columns:
            for k_m, v_c in _agg_map(stk_sub, "Month", "Cost Amount $").items():
                if not cs_c_m.get(k_m):
                    cs_c_m[k_m] = v_c
            for k_m, v_s in _agg_map(stk_sub, "Month", "Amount $").items():
                if not cs_s_m.get(k_m):
                    cs_s_m[k_m] = v_s
    else:
        sc = stk_col_map.get(dim_type, dim_type)
        if not stk_sub.empty and sc in stk_sub.columns:
            cs_c_m = _agg_map(stk_sub, sc, "Cost Amount $")
            cs_s_m = _agg_map(stk_sub, sc, "Amount $")
        else:
            cl_op = io_sub[(io_sub["Status Type"] == "Opening") & (io_sub["Cl. Month"] == last_sel_month)]
            cs_c_m = _agg_map(cl_op, dim_col, "Cost Amount $")
            cs_s_m = _agg_map(cl_op, dim_col, "Sale/Sold Amount $")

    rc = rev_col_map.get(dim_type, dim_type)
    if rc == "Colour" and "Colour" not in rev_sub.columns and "Color" in rev_sub.columns:
        rc = "Color"
    if rc == "Cut_G" and "Cut_G" not in rev_sub.columns and "Cut" in rev_sub.columns:
        rc = "Cut"
    rev_m = _agg_map(rev_sub, rc, "PL Amount$")

    exp_m = {}
    if include_expense and df_manual is not None and not df_manual.empty:
        exp_m = _agg_map(df_manual, dim_col, "Expense ($)")

    rows = []
    for k in keys_order:
        op_p, op_w, op_a = float(op_p_m.get(k, 0)), float(op_w_m.get(k, 0)), float(op_a_m.get(k, 0))
        in_p, in_w, in_a = float(in_p_m.get(k, 0)), float(in_w_m.get(k, 0)), float(in_a_m.get(k, 0))
        out_p, out_w = float(out_p_m.get(k, 0)), float(out_w_m.get(k, 0))
        out_c, out_s = float(out_c_m.get(k, 0)), float(out_s_m.get(k, 0))
        out_pl = out_s - out_c

        bal_p = op_p + in_p - out_p
        bal_w = op_w + in_w - out_w
        bal_c = op_a + in_a - out_c

        cs_c = float(cs_c_m.get(k, 0))
        cs_s = float(cs_s_m.get(k, 0))
        cs_pl = cs_s - cs_c

        per_day = round(out_s / days_elapsed, 2) if days_elapsed > 0 else 0.0
        inv_days = round(cs_c / per_day, 2) if per_day > 0 else 0.0
        inv_mon = inv_days / 30.42 if inv_days > 0 else 0.0

        s_rev = float(rev_m.get(k, 0))
        pl_comp = (cs_c - ((op_a + in_a) - out_s)) if cs_c > 0 else 0.0
        exp_a = float(exp_m.get(k, 0)) if include_expense else 0.0
        net_pl = pl_comp - exp_a

        if hide_empty and not any([
            abs(op_p) > 0, abs(op_w) > 0, abs(op_a) > 0,
            abs(in_p) > 0, abs(in_w) > 0, abs(in_a) > 0,
            abs(out_p) > 0, abs(out_w) > 0, abs(out_c) > 0, abs(out_s) > 0,
            abs(cs_c) > 0, abs(cs_s) > 0, abs(s_rev) > 0, abs(exp_a) > 0,
        ]):
            continue

        rows.append({
            "Label": format_size_label(k) if dim_type == "Size" else k,
            "op_p": op_p, "op_w": op_w, "op_a": op_a,
            "in_p": in_p, "in_w": in_w, "in_a": in_a,
            "out_p": out_p, "out_w": out_w, "out_c": out_c, "out_s": out_s, "out_pl": out_pl,
            "bal_p": bal_p, "bal_w": bal_w, "bal_c": bal_c,
            "cs_c": cs_c, "cs_s": cs_s, "cs_pl": cs_pl,
            "per_day": per_day, "inv_days": inv_days, "inv_mon": inv_mon,
            "s_rev": s_rev, "pl_comp": pl_comp, "exp_a": exp_a, "net_pl": net_pl,
        })

    df_sec = pd.DataFrame(rows)
    if df_sec.empty:
        return df_sec

    tot = {"Label": "Grand Total"}
    if dim_type == "Month":
        tot["op_p"] = df_sec.iloc[0]["op_p"]
        tot["op_w"] = df_sec.iloc[0]["op_w"]
        tot["op_a"] = df_sec.iloc[0]["op_a"]
        non_zero_cs = df_sec[df_sec["cs_c"] > 0]
        tot["cs_c"] = non_zero_cs.iloc[-1]["cs_c"] if not non_zero_cs.empty else 0.0
        tot["cs_s"] = non_zero_cs.iloc[-1]["cs_s"] if not non_zero_cs.empty else 0.0
    else:
        tot["op_p"] = df_sec["op_p"].sum()
        tot["op_w"] = df_sec["op_w"].sum()
        tot["op_a"] = df_sec["op_a"].sum()
        tot["cs_c"] = df_sec["cs_c"].sum()
        tot["cs_s"] = df_sec["cs_s"].sum()

    for c in ["in_p", "in_w", "in_a", "out_p", "out_w", "out_c", "out_s", "s_rev", "exp_a"]:
        tot[c] = df_sec[c].sum()

    tot["out_pl"] = tot["out_s"] - tot["out_c"]
    tot["bal_p"] = tot["op_p"] + tot["in_p"] - tot["out_p"]
    tot["bal_w"] = tot["op_w"] + tot["in_w"] - tot["out_w"]
    tot["bal_c"] = tot["op_a"] + tot["in_a"] - tot["out_c"]
    tot["cs_pl"] = tot["cs_s"] - tot["cs_c"]
    tot["per_day"] = round(tot["out_s"] / days_elapsed, 2) if days_elapsed > 0 else 0.0
    tot["inv_days"] = round(tot["cs_c"] / tot["per_day"], 2) if tot["per_day"] > 0 else 0.0
    tot["inv_mon"] = tot["inv_days"] / 30.42 if tot["inv_days"] > 0 else 0.0
    tot["pl_comp"] = (tot["cs_c"] - ((tot["op_a"] + tot["in_a"]) - tot["out_s"])) if tot["cs_c"] > 0 else 0.0
    tot["net_pl"] = tot["pl_comp"] - tot["exp_a"]

    return pd.concat([df_sec, pd.DataFrame([tot])], ignore_index=True)


def render_gio_html(df_gio: pd.DataFrame, dim_title: str, include_expense: bool = False, banner_text: str = None) -> str:
    """Renders dark-themed Goods In-Out Summary (25 cols, NO $/Cts): Plus=Blue font, Minus=Red font."""
    def f_int(v): return f"{v:,.0f}"
    def f_wt(v): return f"{v:,.2f}"
    def f_cur(v): return f"$ {v:,.2f}" if abs(v) > 0.004 else "$ -"
    def f_num(v): return f"{v:,.0f}" if abs(v) > 0.004 else ""
    def s_cls(v): return "c-profit" if v > 0.004 else ("c-minus" if v < -0.004 else "c-neu")

    css = """
    <style>
    .gio-outer {
        width: 100%; border: 1px solid #30363d; border-radius: 6px;
        overflow: hidden; background: #0e1117; margin-bottom: 20px;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.35);
    }
    .gio-wrap { width: 100%; overflow-x: auto; background: #0e1117; }
    table.xl-gio { border-collapse: collapse; font-family: 'Century Gothic', Arial, sans-serif; font-size: 12px; width: max-content; color: #e6edf3; }
    table.xl-gio th, table.xl-gio td { border: 1px solid #262c36; padding: 5px 8px; text-align: right; white-space: nowrap; }
    table.xl-gio th { text-align: center; font-weight: 700; }
    table.xl-gio td.col-l, table.xl-gio th.col-l { position: sticky; left: 0; z-index: 3; text-align: left; font-weight: 700; background: #161b22; color: #f0f6fc; border-right: 2px solid #30363d; }
    table.xl-gio th.col-l { background: #1c2431; color: #f0f6fc; z-index: 4; }
    .gio-banner { background: linear-gradient(90deg, #161b22, #1f2937); color: #f0f6fc; font-size: 15px; font-weight: 700; text-align: center; padding: 7px; border-bottom: 1px solid #30363d; }
    .gh-plus  { background: #161b22; color: #9ab9d4; } .gh-plus2  { background: #1c2128; color: #a7c2d9; }
    .gh-minus { background: #161b22; color: #d69494; } .gh-minus2 { background: #1c2128; color: #dea5a5; }
    .gh-neu   { background: #161b22; color: #d8dee6; } .gh-neu2   { background: #1c2128; color: #b8c2ce; }
    table.xl-gio tbody tr:nth-child(odd) td { background: #0e1117; }
    table.xl-gio tbody tr:nth-child(even) td { background: #131720; }
    table.xl-gio tbody tr:hover td { background: #1c2431; }
    table.xl-gio tbody tr td.col-l { background: #161b22; }
    table.xl-gio .c-plus  { color: #89aecb !important; font-weight: 500; }
    table.xl-gio .c-minus { color: #d48484 !important; font-weight: 500; }
    table.xl-gio .c-neu   { color: #d8dee6 !important; }
    tr.gtot td {
        font-weight: 700 !important; font-size: 12.5px;
        border-top: 2px solid #4a6b8a !important; border-bottom: 2px solid #4a6b8a !important;
        background: #1f2d40 !important;
    }
    tr.gtot td.col-l { background: #25374f !important; color: #f0f4f8 !important; }
    tr.gtot td.c-plus { color: #a5c4dd !important; }
    tr.gtot td.c-minus { color: #e2a0a0 !important; }
    table.xl-gio .c-profit { color: #3fa35b !important; font-weight: 600; }
    table.xl-gio tr.gtot td.c-profit { color: #5eb876 !important; }
    tr.gtot td.c-neu { color: #ffffff !important; }
    </style>
    """
    exp_hdr = '<th class="gh-minus" rowspan="2">Expense (-)</th><th class="gh-neu" rowspan="2">Profit/Loss Amount</th>' if include_expense else ''

    html = [css, '<div class="gio-outer">']
    if banner_text:
        html.append(f'<div class="gio-banner">{banner_text}</div>')
    html.append('<div class="gio-wrap"><table class="xl-gio"><thead>')
    html.append(
        '<tr>'
        f'<th class="col-l" rowspan="2">{dim_title}</th>'
        '<th class="gh-plus" colspan="3">Opening (+)</th>'
        '<th class="gh-plus" colspan="3">Inward (Purch + New Inw + Trn+)</th>'
        '<th class="gh-minus" colspan="5">Outward (Sales + Trn-)</th>'
        '<th class="gh-neu" colspan="3">BALANCE</th>'
        '<th class="gh-neu" colspan="3">CURRENT STOCK</th>'
        '<th class="gh-neu" rowspan="2">Per Day Sold $</th>'
        '<th class="gh-neu" rowspan="2">Inv Days</th>'
        '<th class="gh-neu" rowspan="2">Inv Month</th>'
        '<th class="gh-neu" rowspan="2">Stock Revaluation</th>'
        '<th class="gh-neu" rowspan="2">P/L Comp With S.Rev</th>'
        f'{exp_hdr}'
        '</tr>'
    )
    html.append(
        '<tr>'
        '<th class="gh-plus2">Pcs</th><th class="gh-plus2">Weight</th><th class="gh-plus2">Cost Amount</th>'
        '<th class="gh-plus2">Pcs</th><th class="gh-plus2">Weight</th><th class="gh-plus2">Cost Amount</th>'
        '<th class="gh-minus2">Pcs</th><th class="gh-minus2">Weight</th><th class="gh-minus2">Cost Amount</th><th class="gh-minus2">Sold Amount</th><th class="gh-neu2">P/L $</th>'
        '<th class="gh-neu2">Pcs</th><th class="gh-neu2">Weight</th><th class="gh-neu2">Cost Amount $</th>'
        '<th class="gh-neu2">Cost Amount</th><th class="gh-neu2">Sale Amount</th><th class="gh-neu2">P/L Amount</th>'
        '</tr></thead><tbody>'
    )

    for _, r in df_gio.iterrows():
        tr_cls = ' class="gtot"' if r["Label"] == "Grand Total" else ""
        opl_c = s_cls(r["out_pl"])
        cpl_c = s_cls(r["cs_pl"])
        rev_c = s_cls(r["s_rev"])
        plc_c = s_cls(r["pl_comp"])
        npl_c = s_cls(r["net_pl"])
        exp_cells = f'<td class="c-minus">{f_cur(r["exp_a"])}</td><td class="{npl_c}">{f_cur(r["net_pl"])}</td>' if include_expense else ''
        html.append(
            f"<tr{tr_cls}>"
            f'<td class="col-l">{r["Label"]}</td>'
            f'<td class="c-plus">{f_int(r["op_p"])}</td><td class="c-plus">{f_wt(r["op_w"])}</td><td class="c-plus">{f_cur(r["op_a"])}</td>'
            f'<td class="c-plus">{f_int(r["in_p"])}</td><td class="c-plus">{f_wt(r["in_w"])}</td><td class="c-plus">{f_cur(r["in_a"])}</td>'
            f'<td class="c-minus">{f_int(r["out_p"])}</td><td class="c-minus">{f_wt(r["out_w"])}</td><td class="c-minus">{f_cur(r["out_c"])}</td><td class="c-minus">{f_cur(r["out_s"])}</td><td class="{opl_c}">{f_cur(r["out_pl"])}</td>'
            f'<td class="c-neu">{f_int(r["bal_p"])}</td><td class="c-neu">{f_wt(r["bal_w"])}</td><td class="c-neu">{f_cur(r["bal_c"])}</td>'
            f'<td class="c-neu">{f_cur(r["cs_c"])}</td><td class="c-neu">{f_cur(r["cs_s"])}</td><td class="{cpl_c}">{f_cur(r["cs_pl"])}</td>'
            f'<td class="c-neu">{f_cur(r["per_day"])}</td><td class="c-neu">{f_num(r["inv_days"])}</td><td class="c-neu">{f_num(r["inv_mon"])}</td>'
            f'<td class="{rev_c}">{f_cur(r["s_rev"])}</td><td class="{plc_c}">{f_cur(r["pl_comp"])}</td>'
            f'{exp_cells}'
            "</tr>"
        )
    html.append("</tbody></table></div></div>")
    return "".join(html)


def generate_gio_excel_bytes(sections_list: list, days_elapsed: int, latest_month: str) -> bytes:
    """Exports all Goods In-Out Summary sections (25 cols B:Z, NO $/Cts) with 100% live Excel formulas."""
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet("Goods In-Out Summary")
    ws.hide_gridlines(2)

    bf = {"font_name": "Century Gothic", "font_size": 10}
    bdr = {"border": 1, "border_color": "#808080"}
    def mk(bg=None, fg="#000000", bold=False, align="right", nf=None, tb=1, bb=1):
        d = {**bf, **bdr, "font_color": fg, "bold": bold, "align": align, "valign": "vcenter", "top": tb, "bottom": bb}
        if bg: d["bg_color"] = bg
        if nf: d["num_format"] = nf
        return wb.add_format(d)

    NI, NW, NN = "#,##0", "#,##0.00", "#,##0"
    NC = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'

    f_ban = wb.add_format({**bf, "font_size": 14, "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F4E78", "align": "center", "valign": "vcenter"})
    f_lh  = mk("#1F4E78", "#FFFFFF", True, "center")
    f_b1, f_b2 = mk("#DDEBF7", "#1F4E78", True, "center"), mk("#5B9BD5", "#000000", True, "center")
    f_p1, f_p2 = mk("#F8CBAD", "#9C0006", True, "center"), mk("#F4B084", "#000000", True, "center")
    f_g1, f_g2 = mk("#A9D08E", "#000000", True, "center"), mk("#C6E0B4", "#000000", True, "center")
    f_y1 = mk("#FFE699", "#000000", True, "center")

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
        ws.set_row(cur_r, 22); ws.set_row(cur_r + 1, 20)
        ws.merge_range(cur_r, 1, cur_r + 1, 1, dim_title, f_lh)
        ws.merge_range(cur_r, 2, cur_r, 4, "Opening", f_b1)
        ws.merge_range(cur_r, 5, cur_r, 7, "Inward", f_b1)
        ws.merge_range(cur_r, 8, cur_r, 12, "Outward", f_p1)
        ws.merge_range(cur_r, 13, cur_r, 15, "BALANCE", f_b1)
        ws.merge_range(cur_r, 16, cur_r, 18, "CURRENT STOCK", f_g1)
        ws.merge_range(cur_r, 19, cur_r + 1, 19, "Per Day Sold $", f_y1)
        ws.merge_range(cur_r, 20, cur_r + 1, 20, "Inv Days", f_y1)
        ws.merge_range(cur_r, 21, cur_r + 1, 21, "Inv Month", f_y1)
        ws.merge_range(cur_r, 22, cur_r + 1, 22, "Stock Revaluation", f_p1)
        ws.merge_range(cur_r, 23, cur_r + 1, 23, "P/L Comp With S.Rev", f_g1)
        if inc_exp:
            ws.merge_range(cur_r, 24, cur_r + 1, 24, "Expense (+)", f_b1)
            ws.merge_range(cur_r, 25, cur_r + 1, 25, "Profit/Loss Amount", f_g1)

        sr = cur_r + 1
        for ci, lbl, fm in [
            (2, "Pcs", f_b2), (3, "Weight", f_b2), (4, "Cost Amount", f_b2),
            (5, "Pcs", f_b2), (6, "Weight", f_b2), (7, "Cost Amount", f_b2),
            (8, "Pcs", f_p2), (9, "Weight", f_p2), (10, "Cost Amount", f_p2), (11, "Sold Amount", f_p2), (12, "P/L $", f_p2),
            (13, "Pcs", f_b2), (14, "Weight", f_b2), (15, "Cost Amount $", f_b2),
            (16, "Cost Amount", f_g2), (17, "Sale Amount", f_g2), (18, "P/L Amount", f_g2),
        ]:
            ws.write(sr, ci, lbl, fm)

        data_rows = df_sec[df_sec["Label"] != "Grand Total"].reset_index(drop=True)
        first_er = cur_r + 3
        for idx, r in data_rows.iterrows():
            ri = cur_r + 2 + idx
            er = ri + 1
            ws.set_row(ri, 19)
            ws.write(ri, 1, r["Label"], f_lbl)
            ws.write_number(ri, 2, r["op_p"], f_bi); ws.write_number(ri, 3, r["op_w"], f_bw); ws.write_number(ri, 4, r["op_a"], f_bc)
            ws.write_number(ri, 5, r["in_p"], f_bi); ws.write_number(ri, 6, r["in_w"], f_bw); ws.write_number(ri, 7, r["in_a"], f_bc)
            ws.write_number(ri, 8, r["out_p"], f_pi); ws.write_number(ri, 9, r["out_w"], f_pw); ws.write_number(ri, 10, r["out_c"], f_pc); ws.write_number(ri, 11, r["out_s"], f_pc)
            ws.write_formula(ri, 12, f'=IFERROR(L{er}-K{er},"")', f_pc)
            ws.write_formula(ri, 13, f'=IFERROR(C{er}+F{er}-I{er},"")', f_bi)
            ws.write_formula(ri, 14, f'=IFERROR(D{er}+G{er}-J{er},"")', f_bw)
            ws.write_formula(ri, 15, f'=IFERROR(E{er}+H{er}-K{er},"")', f_bc)
            ws.write_number(ri, 16, r["cs_c"], f_gc); ws.write_number(ri, 17, r["cs_s"], f_gc)
            ws.write_formula(ri, 18, f'=IFERROR(R{er}-Q{er},"")', f_gc)
            ws.write_formula(ri, 19, f'=IFERROR(ROUND(L{er}/{days_elapsed},2),"")', f_yc)
            ws.write_formula(ri, 20, f'=IFERROR(IF(ROUND(Q{er}/T{er},2)=0,"",ROUND(Q{er}/T{er},2)),"")', f_yn)
            ws.write_formula(ri, 21, f'=IFERROR(U{er}/30.42,"")', f_yn)
            ws.write_number(ri, 22, r["s_rev"], f_pc)
            ws.write_formula(ri, 23, f'=IF(Q{er}>0,Q{er}-((E{er}+H{er})-L{er}),0)', f_gc)
            if inc_exp:
                ws.write_number(ri, 24, r["exp_a"], f_bc)
                ws.write_formula(ri, 25, f"=X{er}-Y{er}", f_gc)

        tot_i = cur_r + 2 + len(data_rows)
        tr = tot_i + 1
        last_er = tot_i
        ws.set_row(tot_i, 22)
        ws.write(tot_i, 1, "Grand Total", f_tl)
        if is_month:
            ws.write_formula(tot_i, 2, f"=C{first_er}", f_ti)
            ws.write_formula(tot_i, 3, f"=D{first_er}", f_tw)
            ws.write_formula(tot_i, 4, f"=E{first_er}", f_tc)
        else:
            ws.write_formula(tot_i, 2, f"=SUM(C{first_er}:C{last_er})", f_ti)
            ws.write_formula(tot_i, 3, f"=SUM(D{first_er}:D{last_er})", f_tw)
            ws.write_formula(tot_i, 4, f"=SUM(E{first_er}:E{last_er})", f_tc)

        for ci, cl, fm in [
            (5, "F", f_ti), (6, "G", f_tw), (7, "H", f_tc),
            (8, "I", f_ti), (9, "J", f_tw), (10, "K", f_tc), (11, "L", f_tc),
            (16, "Q", f_tc), (17, "R", f_tc), (22, "W", f_tc),
        ]:
            ws.write_formula(tot_i, ci, f"=SUM({cl}{first_er}:{cl}{last_er})", fm)

        ws.write_formula(tot_i, 12, f'=IFERROR(L{tr}-K{tr},"")', f_tc)
        ws.write_formula(tot_i, 13, f'=IFERROR(C{tr}+F{tr}-I{tr},"")', f_ti)
        ws.write_formula(tot_i, 14, f'=IFERROR(D{tr}+G{tr}-J{tr},"")', f_tw)
        ws.write_formula(tot_i, 15, f'=IFERROR(E{tr}+H{tr}-K{tr},"")', f_tc)
        ws.write_formula(tot_i, 18, f'=IFERROR(R{tr}-Q{tr},"")', f_tc)
        ws.write_formula(tot_i, 19, f'=IFERROR(ROUND(L{tr}/{days_elapsed},2),"")', f_tc)
        ws.write_formula(tot_i, 20, f'=IFERROR(IF(ROUND(Q{tr}/T{tr},2)=0,"",ROUND(Q{tr}/T{tr},2)),"")', f_tn)
        ws.write_formula(tot_i, 21, f'=IFERROR(U{tr}/30.42,"")', f_tn)
        ws.write_formula(tot_i, 23, f'=IF(Q{tr}>0,Q{tr}-((E{tr}+H{tr})-L{tr}),0)', f_tc)
        if inc_exp:
            ws.write_formula(tot_i, 24, f"=SUM(Y{first_er}:Y{last_er})", f_tc)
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
# STOCK SUMMARY (11 TABLES), REVALUATION BREAKUP, SOLD & TOTAL P/L EXPORTERS
# ==============================================================================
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


def generate_stock_summary_excel(tables_dict: dict, title_str: str) -> bytes:
    """Exports all 11 Stock Summary tables with live Excel formulas ($/Cts & Grand Total SUM)."""
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet("Stock Summary")
    ws.hide_gridlines(2)
    bf = {"font_name": "Century Gothic", "font_size": 10}
    bdr = {"border": 1, "border_color": "#808080"}
    f_hdr = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "align": "center"})
    f_lbl = wb.add_format({**bf, **bdr, "bold": True, "align": "left"})
    f_i = wb.add_format({**bf, **bdr, "num_format": "#,##0", "align": "right"})
    f_w = wb.add_format({**bf, **bdr, "num_format": "#,##0.00", "align": "right"})
    f_c = wb.add_format({**bf, **bdr, "num_format": "$ #,##0.00", "align": "right"})
    f_tl = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "align": "left", "top": 2, "bottom": 2})
    f_ti = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#2F5597", "font_color": "#FFFFFF", "num_format": "#,##0", "align": "right", "top": 2, "bottom": 2})
    f_tw = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#2F5597", "font_color": "#FFFFFF", "num_format": "#,##0.00", "align": "right", "top": 2, "bottom": 2})
    f_tc = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#2F5597", "font_color": "#FFFFFF", "num_format": "$ #,##0.00", "align": "right", "top": 2, "bottom": 2})

    ws.write(0, 0, title_str, wb.add_format({**bf, "font_size": 13, "bold": True, "font_color": "#1F4E78"}))
    row_cursor = 2
    for tname, df_t in tables_dict.items():
        if df_t.empty:
            continue
        for ci, col in enumerate(df_t.columns):
            ws.write(row_cursor, ci, col, f_hdr)
        data_t = df_t[df_t.iloc[:, 0] != "Grand Total"].reset_index(drop=True)
        f_er = row_cursor + 2
        for idx, r in data_t.iterrows():
            ri = row_cursor + 1 + idx
            er = ri + 1
            ws.write(ri, 0, r.iloc[0], f_lbl)
            ws.write_number(ri, 1, r["Stones"], f_i)
            ws.write_number(ri, 2, r["Weight"], f_w)
            ws.write_formula(ri, 3, f'=IFERROR(E{er}/C{er},0)', f_c)
            ws.write_number(ri, 4, r["Amount $"], f_c)
        ti = row_cursor + 1 + len(data_t)
        tr = ti + 1
        ws.write(ti, 0, "Grand Total", f_tl)
        ws.write_formula(ti, 1, f"=SUM(B{f_er}:B{ti})", f_ti)
        ws.write_formula(ti, 2, f"=SUM(C{f_er}:C{ti})", f_tw)
        ws.write_formula(ti, 3, f"=IFERROR(E{tr}/C{tr},0)", f_tc)
        ws.write_formula(ti, 4, f"=SUM(E{f_er}:E{ti})", f_tc)
        row_cursor = ti + 3

    ws.set_column(0, 0, 20); ws.set_column(1, 2, 13); ws.set_column(3, 4, 16)
    wb.close()
    return output.getvalue()


def generate_matrix_excel(df_mat: pd.DataFrame, sheet_name: str, title_str: str) -> bytes:
    """Exports Revaluation Colour x Clarity matrix with live row/column SUM formulas."""
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet(sheet_name)
    ws.hide_gridlines(2)
    bf = {"font_name": "Century Gothic", "font_size": 10}
    bdr = {"border": 1, "border_color": "#808080"}
    f_hdr = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "align": "center"})
    f_lbl = wb.add_format({**bf, **bdr, "bold": True, "align": "left"})
    f_cur = wb.add_format({**bf, **bdr, "num_format": "$ #,##0.00", "align": "right"})
    f_coltot = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#E8EEF8", "num_format": "$ #,##0.00", "align": "right"})
    f_tot = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#2F5597", "font_color": "#FFFFFF", "num_format": "$ #,##0.00", "align": "right", "top": 2, "bottom": 2})
    f_tot_l = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "align": "left", "top": 2, "bottom": 2})

    ws.write(0, 0, title_str, wb.add_format({**bf, "font_size": 13, "bold": True, "font_color": "#1F4E78"}))
    cols = [c for c in df_mat.columns if c != "Grand Total"]
    data_rows = df_mat[df_mat.iloc[:, 0] != "Grand Total"].reset_index(drop=True)

    for ci, col in enumerate(cols + ["Grand Total"]):
        ws.write(2, ci, col, f_hdr)

    first_er = 4
    last_col_ltr = _col_letter(len(cols))
    for idx, r in data_rows.iterrows():
        ri = 3 + idx
        er = ri + 1
        ws.write(ri, 0, r.iloc[0], f_lbl)
        for ci in range(1, len(cols)):
            ws.write_number(ri, ci, float(r.iloc[ci]), f_cur)
        ws.write_formula(ri, len(cols), f"=SUM(B{er}:{last_col_ltr}{er})", f_coltot)

    ti = 3 + len(data_rows)
    ws.write(ti, 0, "Grand Total", f_tot_l)
    for ci in range(1, len(cols) + 1):
        cl = _col_letter(ci + 1)
        ws.write_formula(ti, ci, f"=SUM({cl}{first_er}:{cl}{ti})", f_tot)

    ws.set_column(0, 0, 18)
    ws.set_column(1, len(cols), 14)
    wb.close()
    return output.getvalue()


def generate_total_rev_pl_excel(df_pl: pd.DataFrame, total_exp: float, period_label: str) -> bytes:
    """Exports ditto TOTAL STOCK.REVALUATION sheet with live Excel formulas."""
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet("TOTAL STOCK.REVALUATION")
    ws.hide_gridlines(2)
    bf = {"font_name": "Century Gothic", "font_size": 10}
    bdr = {"border": 1, "border_color": "#808080"}
    f_ban = wb.add_format({**bf, "font_size": 13, "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F4E78", "align": "center"})
    f_hdr = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#5B9BD5", "font_color": "#000000", "align": "center", "text_wrap": True})
    f_lbl = wb.add_format({**bf, **bdr, "bold": True, "align": "left"})
    f_i = wb.add_format({**bf, **bdr, "num_format": "#,##0", "align": "right"})
    f_w = wb.add_format({**bf, **bdr, "num_format": "#,##0.00", "align": "right"})
    f_c = wb.add_format({**bf, **bdr, "num_format": "$ #,##0.00", "align": "right"})
    f_p = wb.add_format({**bf, **bdr, "num_format": "0.00%", "align": "right"})
    f_tl = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "align": "left", "top": 2, "bottom": 2})
    f_ti = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#2F5597", "font_color": "#FFFFFF", "num_format": "#,##0", "align": "right", "top": 2, "bottom": 2})
    f_tw = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#2F5597", "font_color": "#FFFFFF", "num_format": "#,##0.00", "align": "right", "top": 2, "bottom": 2})
    f_tc = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#2F5597", "font_color": "#FFFFFF", "num_format": "$ #,##0.00", "align": "right", "top": 2, "bottom": 2})
    f_tp = wb.add_format({**bf, **bdr, "bold": True, "bg_color": "#2F5597", "font_color": "#FFFFFF", "num_format": "0.00%", "align": "right", "top": 2, "bottom": 2})

    ws.merge_range(1, 1, 1, 11, f"LAXMI DIAMOND PVT. LTD. — {period_label}", f_ban)
    headers = [
        "Handler", "Pcs", "Weight", "Cost Amount $", "Sold Amount $", "P/L Amount",
        "P/L %", "Stock Revaluation $(+/-)", "Profit Margin Impact %", "P/L Comp With S.REV $", "Per(%)"
    ]
    ws.set_row(3, 28)
    for ci, h in enumerate(headers):
        ws.write(3, 1 + ci, h, f_hdr)

    data_rows = df_pl[df_pl["Handler"] != "Grand Total"].reset_index(drop=True)
    first_er = 5
    for idx, r in data_rows.iterrows():
        ri = 4 + idx
        er = ri + 1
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

    ti = 4 + len(data_rows)
    tr = ti + 1
    ws.write(ti, 1, "Grand Total", f_tl)
    ws.write_formula(ti, 2, f"=SUM(C{first_er}:C{ti})", f_ti)
    ws.write_formula(ti, 3, f"=SUM(D{first_er}:D{ti})", f_tw)
    ws.write_formula(ti, 4, f"=SUM(E{first_er}:E{ti})", f_tc)
    ws.write_formula(ti, 5, f"=SUM(F{first_er}:F{ti})", f_tc)
    ws.write_formula(ti, 6, f"=F{tr}-E{tr}", f_tc)
    ws.write_formula(ti, 7, f"=IFERROR(G{tr}/E{tr},0)", f_tp)
    ws.write_formula(ti, 8, f"=SUM(I{first_er}:I{ti})", f_tc)
    ws.write_formula(ti, 9, f"=IFERROR(I{tr}/F{tr},0)", f_tp)
    ws.write_formula(ti, 10, f"=G{tr}+I{tr}", f_tc)
    ws.write_formula(ti, 11, f"=IFERROR(K{tr}/F{tr},0)", f_tp)

    exp_r = ti + 2
    prof_r = ti + 3
    ws.merge_range(exp_r, 8, exp_r, 9, "Total Expenses", f_tl)
    ws.write_number(exp_r, 10, total_exp, f_tc)
    ws.merge_range(prof_r, 8, prof_r, 9, f'=IF(K{prof_r+1}>=0,"Profit Amount","Loss Amount")', f_tl)
    ws.write_formula(prof_r, 10, f"=K{tr}-K{exp_r+1}", f_tc)

    ws.set_column(1, 1, 24)
    for c in range(2, 12):
        ws.set_column(c, c, 15)
    wb.close()
    return output.getvalue()


# ==============================================================================
# FAST VECTORIZED MASTER EXCEL TEMPLATE INJECTOR (18 PIVOTS & 3 SLICERS)
# ==============================================================================
def _col_letter(n: int) -> str:
    res = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _build_sheet_xml_with_data(orig_sheet_xml: str, df: pd.DataFrame, date_cols: set):
    """Fast vectorized XML builder for 100k+ rows (no per-cell pandas datetime overhead)."""
    m_r1 = re.search(r'<row[^>]*r="1"[^>]*>.*?</row>', orig_sheet_xml, flags=re.DOTALL)
    row1_xml = m_r1.group(0) if m_r1 else ""

    m_r2 = re.search(r'<row[^>]*r="2"[^>]*>.*?</row>', orig_sheet_xml, flags=re.DOTALL)
    col_styles = {}
    if m_r2:
        for c_tag in re.finditer(r'<c\s+r="([A-Z]+)2"[^>]*?s="(\d+)"', m_r2.group(0)):
            col_styles[c_tag.group(1)] = c_tag.group(2)

    work = df.copy()
    date_col_idxs = set()
    for idx, cname in enumerate(work.columns):
        if cname in date_cols:
            date_col_idxs.add(idx)
            dts = pd.to_datetime(work[cname], errors="coerce")
            work[cname] = (dts - pd.Timestamp("1899-12-30")).dt.days.astype("float64")

    ncols = len(work.columns)
    col_letters = [_col_letter(i + 1) for i in range(ncols)]
    s_attrs = [f' s="{col_styles[cl]}"' if cl in col_styles else "" for cl in col_letters]
    spans = f"1:{ncols}"

    rows_xml = [row1_xml]
    for r_offset, row_vals in enumerate(work.itertuples(index=False, name=None)):
        r_num = r_offset + 2
        cells = []
        for c_idx, val in enumerate(row_vals):
            cl = col_letters[c_idx]
            sa = s_attrs[c_idx]
            if val is None or val != val:
                cells.append(f'<c r="{cl}{r_num}"{sa}/>')
            elif c_idx in date_col_idxs:
                cells.append(f'<c r="{cl}{r_num}"{sa}><v>{int(val)}</v></c>')
            elif isinstance(val, (int, float, np.integer, np.floating)):
                cells.append(f'<c r="{cl}{r_num}"{sa}><v>{val}</v></c>')
            else:
                sval = str(val)
                if sval in ("", "NaT", "nan", "None"):
                    cells.append(f'<c r="{cl}{r_num}"{sa}/>')
                else:
                    cells.append(f'<c r="{cl}{r_num}"{sa} t="inlineStr"><is><t>{escape(sval)}</t></is></c>')
        rows_xml.append(f'<row r="{r_num}" spans="{spans}">{"".join(cells)}</row>')

    last_row = max(2, len(work) + 1)
    new_sheet_data = f"<sheetData>{''.join(rows_xml)}</sheetData>"
    updated_xml = re.sub(r"<sheetData>.*?</sheetData>", lambda _: new_sheet_data, orig_sheet_xml, flags=re.DOTALL)
    updated_xml = re.sub(
        r'<dimension\s+ref="[^"]*"\s*/>',
        f'<dimension ref="A1:{col_letters[-1]}{last_row}"/>',
        updated_xml,
    )
    return updated_xml, last_row


def _update_table_xml_ref(table_xml: str, last_col_ltr: str, last_row: int) -> str:
    new_ref = f"A1:{last_col_ltr}{last_row}"
    xml = re.sub(r'\bref="A1:[A-Z]+\d+"', f'ref="{new_ref}"', table_xml)
    xml = re.sub(r'\s*totalsRowCount="1"', ' totalsRowShown="0"', xml)
    return xml


def _enable_pivot_refresh_on_load(pc_xml: str) -> str:
    if 'refreshOnLoad=' in pc_xml:
        return re.sub(r'refreshOnLoad="[^"]*"', 'refreshOnLoad="1"', pc_xml)
    return pc_xml.replace("<pivotCacheDefinition ", '<pivotCacheDefinition refreshOnLoad="1" ', 1)


def _fix_sold_sheet_fancy_formulas(sheet10_xml: str) -> str:
    """Fixes original Excel typo on 'Sold' sheet Row 10 (CTS) & Row 13 (Disc %) for Fancy shapes."""
    fixed = sheet10_xml.replace(
        'Movement[Weight],Movement[Shape],$F$5,Movement[Size],$H$5,Movement[Color],$I$5,Movement[Clarity],$J$5,Movement[Cut Group],$K$5,Movement[Fluo],$L$5,Movement[Status],"Sales Invoice",Movement[Month],',
        '__W_BRANCH__',
    )
    fixed = re.sub(
        r'(__W_BRANCH__[A-Z]+\$8\),)SUMIFS\(Movement\[Pcs\]',
        r'\1SUMIFS(Movement[Weight]',
        fixed,
    )
    fixed = fixed.replace(
        '__W_BRANCH__',
        'Movement[Weight],Movement[Shape],$F$5,Movement[Size],$H$5,Movement[Color],$I$5,Movement[Clarity],$J$5,Movement[Cut Group],$K$5,Movement[Fluo],$L$5,Movement[Status],"Sales Invoice",Movement[Month],',
    )
    fixed = re.sub(
        r'(SUMIFS\(Movement\[Rap Total\],Movement\[Shape\],\$F\$5,Movement\[Size\],\$H\$5,Movement\[Color\],\$I\$5,Movement\[Clarity\],\$J\$5,Movement\[Fluo\],\$L\$5,Movement\[Status\],"Sales Invoice",Movement\[Month\],[A-Z]+\$8\))(\),"")',
        r'\1%-100\2',
        fixed,
    )
    return fixed


def inject_into_master_template(
    template_path: str,
    df_io: pd.DataFrame,
    df_stock: pd.DataFrame,
    df_reval: pd.DataFrame,
    df_wl: pd.DataFrame,
) -> bytes:
    out_buf = io.BytesIO()
    io_aligned = df_io[MASTER_IO_COLS].copy() if not df_io.empty else pd.DataFrame()

    stk_aligned = pd.DataFrame()
    if not df_stock.empty:
        stk_aligned = df_stock.copy()
        for c in STOCK_MASTER_COLS:
            if c not in stk_aligned.columns:
                stk_aligned[c] = ""
        stk_aligned = stk_aligned[STOCK_MASTER_COLS]

    reval_cols_26 = [
        "Month", "Column1", "Handler", "Stone ID", "Dia. Cts",
        "Cost Rap$", "Cost Disc%", "Cost $/Cts", "Cost Amount$",
        "New Cost Rap$", "New Cost Disc%", "New Cost $/Cts", "New Cost Amount$",
        "PL Amount$", "PL Percentage", "Stone Age", "Interest Free Days",
        "Colour", "Clarity", "Size Group", "Shape Group", "Shape", "Cut",
        "Cut_G", "Fluo", "Size",
    ]
    reval_aligned = pd.DataFrame()
    if not df_reval.empty:
        reval_aligned = df_reval.copy()
        if "Revaluation Date" in reval_aligned.columns and "Column1" not in reval_aligned.columns:
            reval_aligned["Column1"] = reval_aligned["Revaluation Date"]
        if "Cut_G" not in reval_aligned.columns:
            reval_aligned["Cut_G"] = reval_aligned.get("Cut", "")
        if "Fluo" not in reval_aligned.columns:
            reval_aligned["Fluo"] = ""
        for c in reval_cols_26:
            if c not in reval_aligned.columns:
                reval_aligned[c] = ""
        reval_aligned = reval_aligned[reval_cols_26]

    wl_cols_25 = [
        "Loss Date", "Stone #", "Shape", "Color", "Clarity", "Cut", "Pol.",
        "Sym.", "Flu.", "W Loss Type", "Old Rap $", "Old Cts.", "Old Dis%",
        "Old $/Cts", "Old Amt $", "New Rap $", "New Cts.", "New Dis%",
        "New $/Cts", "New Amt $", "Loss Cts.", "Diff Dis%", "Diff $/Cts",
        "Handler", "Month",
    ]
    wl_aligned = pd.DataFrame()
    if not df_wl.empty:
        wl_aligned = df_wl.copy()
        for c in wl_cols_25:
            if c not in wl_aligned.columns:
                wl_aligned[c] = ""
        wl_aligned = wl_aligned[wl_cols_25]

    table_updates = {}

    with zipfile.ZipFile(template_path, "r") as zin, zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        sheet_replacements = {}

        if not stk_aligned.empty and "xl/worksheets/sheet2.xml" in zin.namelist():
            xml_new, lr = _build_sheet_xml_with_data(
                zin.read("xl/worksheets/sheet2.xml").decode("utf-8"),
                stk_aligned,
                date_cols={"Upload Date"},
            )
            sheet_replacements["xl/worksheets/sheet2.xml"] = xml_new.encode("utf-8")
            table_updates["xl/tables/table1.xml"] = ("AK", lr)

        if not io_aligned.empty and "xl/worksheets/sheet5.xml" in zin.namelist():
            xml_new, lr = _build_sheet_xml_with_data(
                zin.read("xl/worksheets/sheet5.xml").decode("utf-8"),
                io_aligned,
                date_cols={"Date"},
            )
            sheet_replacements["xl/worksheets/sheet5.xml"] = xml_new.encode("utf-8")
            table_updates["xl/tables/table4.xml"] = ("W", lr)

        if not reval_aligned.empty and "xl/worksheets/sheet4.xml" in zin.namelist():
            xml_new, lr = _build_sheet_xml_with_data(
                zin.read("xl/worksheets/sheet4.xml").decode("utf-8"),
                reval_aligned,
                date_cols={"Column1"},
            )
            sheet_replacements["xl/worksheets/sheet4.xml"] = xml_new.encode("utf-8")
            table_updates["xl/tables/table3.xml"] = ("Z", lr)

        if not wl_aligned.empty and "xl/worksheets/sheet3.xml" in zin.namelist():
            xml_new, lr = _build_sheet_xml_with_data(
                zin.read("xl/worksheets/sheet3.xml").decode("utf-8"),
                wl_aligned,
                date_cols={"Loss Date"},
            )
            sheet_replacements["xl/worksheets/sheet3.xml"] = xml_new.encode("utf-8")
            table_updates["xl/tables/table2.xml"] = ("Y", lr)

        for item in zin.infolist():
            fname = item.filename
            if fname == "xl/calcChain.xml":
                continue

            if fname in sheet_replacements:
                zout.writestr(item, sheet_replacements[fname])
            elif fname == "xl/worksheets/sheet10.xml":
                s10 = zin.read(fname).decode("utf-8")
                zout.writestr(item, _fix_sold_sheet_fancy_formulas(s10).encode("utf-8"))
            elif fname in table_updates:
                col_ltr, lr = table_updates[fname]
                t_xml = zin.read(fname).decode("utf-8")
                zout.writestr(item, _update_table_xml_ref(t_xml, col_ltr, lr).encode("utf-8"))
            elif fname.startswith("xl/pivotCache/pivotCacheDefinition") and fname.endswith(".xml"):
                pc_xml = zin.read(fname).decode("utf-8")
                zout.writestr(item, _enable_pivot_refresh_on_load(pc_xml).encode("utf-8"))
            else:
                zout.writestr(item, zin.read(fname))

    return out_buf.getvalue()


# ==============================================================================
# SIDEBAR — GLOBAL MONTH, CLOUD DB & STORAGE STATUS
# ==============================================================================
st.sidebar.title("💎 Surat Handlers Platform")
st.sidebar.caption("Fast Auto-Merge, Slicers & Permanent Cloud DB")

if "sb_month_sel" not in st.session_state:
    st.session_state["sb_month_sel"] = MONTHS_LIST[0]
if "up_month_sel" not in st.session_state:
    st.session_state["up_month_sel"] = st.session_state["sb_month_sel"]

def _sync_month(src_key):
    val = st.session_state[src_key]
    st.session_state["sb_month_sel"] = val
    st.session_state["up_month_sel"] = val

selected_month = st.sidebar.selectbox(
    "Select Active Month",
    MONTHS_LIST,
    key="sb_month_sel",
    on_change=_sync_month,
    args=("sb_month_sel",),
)
cl_month_default = "Nov'2025-26" if selected_month == "Nov'2026-27" else MONTHS_LIST[max(0, MONTHS_LIST.index(selected_month) - 1)]
selected_cl_month = st.sidebar.text_input("Closing / Prev Month (Cl. Month)", value=cl_month_default)

replace_mode = st.sidebar.checkbox(
    "Replace existing data for selected Month & Status",
    value=True,
    help="Prevents duplicates if you re-upload a corrected file for the same month.",
)

st.sidebar.divider()
st.sidebar.subheader("☁️ Permanent Cloud DB")
if _CLOUD_TOKEN and _CLOUD_REPO:
    if _CLOUD_BOOT_STATUS.get("error"):
        st.sidebar.error(f"Cloud DB Error: {_CLOUD_BOOT_STATUS['error'][:120]}")
    else:
        st.sidebar.success(f"Connected: `{_CLOUD_REPO}`")
    if st.sidebar.button("🔄 Pull Latest from Cloud DB", use_container_width=True, key="btn_cloud_pull"):
        with st.spinner("Syncing latest files from Cloud DB..."):
            pulled_list, err_msg = force_pull_all_from_cloud_db()
            if err_msg:
                st.sidebar.error(f"Sync failed: {err_msg}")
            elif pulled_list:
                st.sidebar.success(f"Pulled {len(pulled_list)} files!")
                st.rerun()
            else:
                st.sidebar.info("No files in Cloud DB yet.")
else:
    st.sidebar.warning("Cloud DB not connected (Add GITHUB_TOKEN & GITHUB_DATA_REPO in Secrets)")

st.sidebar.divider()
st.sidebar.subheader("📦 Parquet Storage Status")

df_io_master = load_parquet(IO_FILE)
df_stock_master = load_parquet(STOCK_FILE)
df_reval_master = load_parquet(REVAL_FILE)
df_wl_master = load_parquet(WL_FILE)
df_upload_logs = load_parquet(LOG_FILE)
df_manual_master = load_parquet(MANUAL_FILE)

df_io_master = normalize_master_colors(df_io_master, "Color")
df_stock_master = normalize_master_colors(df_stock_master, "Color")
if not df_reval_master.empty:
    if "Colour" in df_reval_master.columns:
        df_reval_master = normalize_master_colors(df_reval_master, "Colour")
    elif "Color" in df_reval_master.columns:
        df_reval_master = normalize_master_colors(df_reval_master, "Color")

st.sidebar.write(f"**Inward/Outward:** {len(df_io_master):,} rows ({file_mb(IO_FILE)})")
st.sidebar.write(f"**Current Stock:** {len(df_stock_master):,} rows ({file_mb(STOCK_FILE)})")
st.sidebar.write(f"**Revaluation:** {len(df_reval_master):,} rows ({file_mb(REVAL_FILE)})")
st.sidebar.write(f"**Weight Loss:** {len(df_wl_master):,} rows ({file_mb(WL_FILE)})")
st.sidebar.write(f"**Expense/Interest:** {len(df_manual_master):,} rows")

active_tpl = find_master_template()
st.sidebar.divider()
if active_tpl:
    st.sidebar.success(f"📑 Pivot Template: Ready ({file_mb(active_tpl)})")
else:
    st.sidebar.warning("📑 Pivot Template: Not found (Upload in Tab 5)")

# ==============================================================================
# MAIN TABS — TRUE NATIVE FREEZE PANES (TOP BAR FIXED, ONLY BODY SCROLLS)
# ==============================================================================
MAIN_TABS = [
    "📤 Monthly Upload & Auto-Merge",
    "✍️ Expense & Interest (Manual)",
    "🔍 Master Data & Audit",
    "📊 Reports & Pivot Export",
]
REPORT_SUB_TABS = [
    "🔄 Goods In-Out Summary",
    "💎 Stock Summary",
    "📉 Revaluation Breakup",
    "💵 Sold",
    "💰 Total Stock & Revaluation",
    "📥 Full Pivot Workbook (.xlsx)",
    "📒 Ledger",
]
REPORT_SUB_DISPLAY_ORDER = [
    "📒 Ledger",
    "🔄 Goods In-Out Summary",
    "💎 Stock Summary",
    "📉 Revaluation Breakup",
    "💵 Sold",
    "💰 Total Stock & Revaluation",
    "📥 Full Pivot Workbook (.xlsx)",
]

if st.session_state.get("active_main_tab") not in MAIN_TABS:
    st.session_state["active_main_tab"] = MAIN_TABS[0]
if st.session_state.get("active_sub_tab") not in REPORT_SUB_TABS:
    st.session_state["active_sub_tab"] = REPORT_SUB_DISPLAY_ORDER[0]

# FROZEN TOP BAR: Main 4 Tabs (Always Frozen on All Tabs)
with st.container(key="nav-main-bar"):
    m_cols = st.columns(len(MAIN_TABS))
    for i, t_lbl in enumerate(MAIN_TABS):
        is_act = st.session_state["active_main_tab"] == t_lbl
        if m_cols[i].button(
            t_lbl,
            key=f"nav_main_btn_{i}",
            type="primary" if is_act else "secondary",
            use_container_width=True,
        ):
            st.session_state["active_main_tab"] = t_lbl
            st.rerun()

active_main = st.session_state["active_main_tab"]

# FROZEN REPORTS HEADER + 7 SUB-TABS (Only on Reports Tab)
if active_main == MAIN_TABS[3]:
    st.markdown('<div class="reports-sticky-hdr">📊 Reports & Pivot Export</div>', unsafe_allow_html=True)
    with st.container(key="nav-sub-bar"):
        s_cols = st.columns([0.75, 1.35, 1.0, 1.25, 0.65, 1.5, 1.5])
        for i, s_lbl in enumerate(REPORT_SUB_DISPLAY_ORDER):
            is_act = st.session_state["active_sub_tab"] == s_lbl
            if s_cols[i].button(
                s_lbl,
                key=f"nav_sub_btn_{i}",
                type="primary" if is_act else "secondary",
                use_container_width=True,
            ):
                st.session_state["active_sub_tab"] = s_lbl
                st.rerun()
    active_sub = st.session_state["active_sub_tab"]
    scroll_box = st.container(border=False, key="scroll-body-reports")
else:
    active_sub = None
    scroll_box = st.container(border=False, key="scroll-body-main")

# SCROLLABLE BODY (ONLY THIS CONTAINER SCROLLS)
with scroll_box:
    # --------------------------------------------------------------------------
    # TAB 1: MONTHLY UPLOAD & AUTO-MERGE (AUTO-SYNCS TO CLOUD DB)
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
        st.info(
            "Attached files stay remembered even if you refresh the page. "
            "Merged datasets automatically sync to your Permanent Cloud DB so data is never lost on app sleep or reboot."
        )

        c1, c2, c3 = st.columns(3)
        with c1:
            w_opening = st.file_uploader("1. Opening Stock", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_1")
            w_closing = st.file_uploader("2. Closing Stock", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_2")
            w_inward = st.file_uploader("3. New Inward (Multiple allowed)", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_3")

        with c2:
            w_sales = st.file_uploader("4. Sales Invoice", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_4")
            w_trn_plus = st.file_uploader("5. Transfer (+) [Uses Handler To]", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_5")
            w_trn_minus = st.file_uploader("6. Transfer (-) [Uses Handler From]", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_6")

        with c3:
            w_purchase = st.file_uploader("7. Purchase", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_7")
            w_reval = st.file_uploader("8. Stock Revaluation (.csv / .xlsx)", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="up_8")
            w_wl = st.file_uploader("9. Weight Loss (.xlsx / .xls)", type=["xlsx", "xls"], accept_multiple_files=True, key="up_9")

        st.divider()
        w_curr_stock = st.file_uploader(
            "10. Current Stock (For Stock Summary 11 Pivots & Slicer)",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=True,
            key="up_10_curr_stock",
        )

        f_opening = sync_persistent_uploads("opening", w_opening)
        f_closing = sync_persistent_uploads("closing", w_closing)
        f_inward = sync_persistent_uploads("inward", w_inward)
        f_sales = sync_persistent_uploads("sales", w_sales)
        f_trn_plus = sync_persistent_uploads("trn_plus", w_trn_plus)
        f_trn_minus = sync_persistent_uploads("trn_minus", w_trn_minus)
        f_purchase = sync_persistent_uploads("purchase", w_purchase)
        f_reval = sync_persistent_uploads("reval", w_reval)
        f_wl = sync_persistent_uploads("wl", w_wl)
        f_curr_stock = sync_persistent_uploads("curr_stock", w_curr_stock)

        attached_summary = []
        for lbl, flist in [
            ("Opening Stock", f_opening), ("Closing Stock", f_closing), ("New Inward", f_inward),
            ("Sales Invoice", f_sales), ("Transfer (+)", f_trn_plus), ("Transfer (-)", f_trn_minus),
            ("Purchase", f_purchase), ("Revaluation", f_reval), ("Weight Loss", f_wl), ("Current Stock", f_curr_stock),
        ]:
            if flist:
                attached_summary.append(f"**{lbl}:** {', '.join(x['name'] for x in flist)}")

        if attached_summary:
            st.caption("📎 **Currently Attached (Survives Page Refresh):** " + " | ".join(attached_summary))

        b_col1, b_col2 = st.columns([4, 1])
        with b_col1:
            process_clicked = st.button("🚀 Fast Process, Merge & Sync to Cloud DB", type="primary", use_container_width=True, key="btn_process_merge")
        with b_col2:
            if st.button("🗑️ Clear Attached", use_container_width=True, key="btn_clear_attached"):
                clear_persistent_uploads()
                st.rerun()

        if process_clicked:
            new_io_frames = []
            new_log_entries = []
            logs = []
            sync_warnings = []
            mode_lbl = "Replace" if replace_mode else "Append"
            upload_ts = _now_ist_str()
            next_idx = MONTHS_LIST.index(selected_month) + 1
            next_month = MONTHS_LIST[next_idx] if next_idx < len(MONTHS_LIST) else f"Next_{selected_month}"

            with st.spinner("Fast parsing, merging, backing up originals & syncing to Cloud DB..."):
                try:
                    for f in f_opening:
                        df_p = parse_opening_closing(f, selected_month, selected_cl_month, status="Opening")
                        new_io_frames.append(df_p)
                        new_log_entries.append(_log_and_store_raw(
                            f, upload_ts, selected_month, "Opening Stock",
                            len(df_p), df_p["Weight"].sum(), df_p["Cost Amount $"].sum(), mode_lbl, sync_warnings,
                        ))
                        logs.append(f"✅ Opening Stock ({f['name']}): {len(df_p):,} rows")

                    for f in f_closing:
                        df_p = parse_opening_closing(f, next_month, selected_month, status="Opening")
                        new_io_frames.append(df_p)
                        new_log_entries.append(_log_and_store_raw(
                            f, upload_ts, selected_month, "Closing Stock",
                            len(df_p), df_p["Weight"].sum(), df_p["Cost Amount $"].sum(), mode_lbl, sync_warnings,
                        ))
                        logs.append(f"✅ Closing Stock ({f['name']}): {len(df_p):,} rows (Linked as {selected_month} Closing & {next_month} Opening)")

                    for f in f_inward:
                        df_p = parse_inward(f, selected_month, selected_cl_month)
                        new_io_frames.append(df_p)
                        new_log_entries.append(_log_and_store_raw(
                            f, upload_ts, selected_month, "New Inward",
                            len(df_p), df_p["Weight"].sum(), df_p["Cost Amount $"].sum(), mode_lbl, sync_warnings,
                        ))
                        logs.append(f"✅ New Inward ({f['name']}): {len(df_p):,} rows")

                    for f in f_sales:
                        df_p = parse_sales(f, selected_month, selected_cl_month)
                        new_io_frames.append(df_p)
                        new_log_entries.append(_log_and_store_raw(
                            f, upload_ts, selected_month, "Sales Invoice",
                            len(df_p), df_p["Weight"].sum(), df_p["Sale/Sold Amount $"].sum(), mode_lbl, sync_warnings,
                        ))
                        logs.append(f"✅ Sales Invoice ({f['name']}): {len(df_p):,} rows")

                    for f in f_trn_plus:
                        df_p = parse_transfer(f, "Transfer (+)", selected_month, selected_cl_month)
                        new_io_frames.append(df_p)
                        new_log_entries.append(_log_and_store_raw(
                            f, upload_ts, selected_month, "Transfer (+)",
                            len(df_p), df_p["Weight"].sum(), df_p["Cost Amount $"].sum(), mode_lbl, sync_warnings,
                        ))
                        logs.append(f"✅ Transfer (+) ({f['name']}): {len(df_p):,} rows")

                    for f in f_trn_minus:
                        df_p = parse_transfer(f, "Transfer (-)", selected_month, selected_cl_month)
                        new_io_frames.append(df_p)
                        new_log_entries.append(_log_and_store_raw(
                            f, upload_ts, selected_month, "Transfer (-)",
                            len(df_p), df_p["Weight"].sum(), df_p["Sale/Sold Amount $"].sum(), mode_lbl, sync_warnings,
                        ))
                        logs.append(f"✅ Transfer (-) ({f['name']}): {len(df_p):,} rows")

                    for f in f_purchase:
                        df_p = parse_purchase(f, selected_month, selected_cl_month)
                        new_io_frames.append(df_p)
                        new_log_entries.append(_log_and_store_raw(
                            f, upload_ts, selected_month, "Purchase",
                            len(df_p), df_p["Weight"].sum(), df_p["Cost Amount $"].sum(), mode_lbl, sync_warnings,
                        ))
                        logs.append(f"✅ Purchase ({f['name']}): {len(df_p):,} rows")

                    if new_io_frames:
                        merged_batch = pd.concat(new_io_frames, ignore_index=True)
                        df_io_master = upsert_master(
                            df_io_master, merged_batch, keys=["Month", "Status"], replace_matching=replace_mode
                        )
                        ok, msg = save_parquet(df_io_master, IO_FILE)
                        if ok and _CLOUD_TOKEN:
                            logs.append("☁️ Inward/Outward synced permanently to Cloud DB")
                        elif not ok:
                            sync_warnings.append(f"Inward/Outward Cloud Sync: {msg}")

                    if f_curr_stock:
                        stk_frames = []
                        for f in f_curr_stock:
                            df_p = parse_current_stock(f, selected_month)
                            stk_frames.append(df_p)
                            new_log_entries.append(_log_and_store_raw(
                                f, upload_ts, selected_month, "Current Stock",
                                len(df_p), df_p["Weight"].sum(), df_p["Cost Amount $"].sum(), "Replace", sync_warnings,
                            ))
                        df_stock_master = pd.concat(stk_frames, ignore_index=True)
                        ok, msg = save_parquet(df_stock_master, STOCK_FILE)
                        logs.append(f"✅ Current Stock (37-Col Stock Sheet): {len(df_stock_master):,} rows updated")
                        if ok and _CLOUD_TOKEN:
                            logs.append("☁️ Current Stock synced permanently to Cloud DB")
                        elif not ok:
                            sync_warnings.append(f"Current Stock Cloud Sync: {msg}")

                    if f_reval:
                        reval_frames = []
                        for f in f_reval:
                            df_p = parse_revaluation(f, selected_month)
                            reval_frames.append(df_p)
                            new_log_entries.append(_log_and_store_raw(
                                f, upload_ts, selected_month, "Stock Revaluation",
                                len(df_p),
                                df_p["Dia. Cts"].sum() if "Dia. Cts" in df_p.columns else 0.0,
                                df_p["PL Amount$"].sum() if "PL Amount$" in df_p.columns else 0.0,
                                mode_lbl, sync_warnings,
                            ))
                        reval_batch = pd.concat(reval_frames, ignore_index=True)
                        df_reval_master = upsert_master(
                            df_reval_master, reval_batch, keys=["Month"], replace_matching=replace_mode
                        )
                        ok, msg = save_parquet(df_reval_master, REVAL_FILE)
                        logs.append(f"✅ Revaluation: {len(reval_batch):,} rows merged")
                        if ok and _CLOUD_TOKEN:
                            logs.append("☁️ Revaluation synced permanently to Cloud DB")
                        elif not ok:
                            sync_warnings.append(f"Revaluation Cloud Sync: {msg}")

                    if f_wl:
                        wl_frames = []
                        for f in f_wl:
                            df_p = parse_weight_loss(f, selected_month, df_io_master)
                            wl_frames.append(df_p)
                            new_log_entries.append(_log_and_store_raw(
                                f, upload_ts, selected_month, "Weight Loss",
                                len(df_p),
                                df_p["Loss Cts."].sum() if "Loss Cts." in df_p.columns else 0.0,
                                df_p["New Amt $"].sum() if "New Amt $" in df_p.columns else 0.0,
                                mode_lbl, sync_warnings,
                            ))
                        wl_batch = pd.concat(wl_frames, ignore_index=True)
                        df_wl_master = upsert_master(
                            df_wl_master, wl_batch, keys=["Month"], replace_matching=replace_mode
                        )
                        ok, msg = save_parquet(df_wl_master, WL_FILE)
                        logs.append(f"✅ Weight Loss: {len(wl_batch):,} rows merged")
                        if ok and _CLOUD_TOKEN:
                            logs.append("☁️ Weight Loss synced permanently to Cloud DB")
                        elif not ok:
                            sync_warnings.append(f"Weight Loss Cloud Sync: {msg}")

                    if new_log_entries:
                        df_upload_logs = append_upload_logs(df_upload_logs, new_log_entries)
                        save_parquet(df_upload_logs, LOG_FILE)

                    if logs:
                        for line in logs:
                            st.success(line)
                        for w in sync_warnings:
                            st.warning(w)
                    else:
                        st.warning("Please attach at least one file before clicking Process.")
                except Exception as e:
                    st.error(f"Error while processing files: {e}")

        st.divider()
        st.subheader("📋 Uploaded Files Log (Sr. No. & Date Wise)")
        if df_upload_logs.empty:
            st.info("No files logged yet. Upload & process files above — every file will be recorded here automatically.")
            matched_months_for_export = [selected_month]
        else:
            lg_f1, lg_f2, lg_f3 = st.columns([2, 3, 1])
            with lg_f1:
                log_months = ["All Months"] + [m for m in MONTHS_LIST if m in df_upload_logs["Month"].unique()] + [
                    m for m in df_upload_logs["Month"].unique() if m not in MONTHS_LIST
                ]
                sel_log_m = st.selectbox("Month Filter", log_months, index=0, key="log_filter_month")
            with lg_f2:
                log_search = st.text_input(
                    "Search Month / File Name / Category",
                    value="",
                    placeholder="e.g. Nov, Nov'2026-27, Sales, Inward...",
                    key="log_search_txt",
                )
            with lg_f3:
                st.write("")
                st.write("")
                log_sort_name = st.checkbox("Sort Name Wise", value=False, key="log_sort_name")

            log_view = df_upload_logs.copy()
            if sel_log_m != "All Months":
                log_view = log_view[log_view["Month"].astype(str) == sel_log_m]
            if log_search.strip():
                q_s = log_search.strip().lower()
                log_view = log_view[
                    log_view["Month"].astype(str).str.lower().str.contains(q_s, regex=False)
                    | log_view["File Name"].astype(str).str.lower().str.contains(q_s, regex=False)
                    | log_view["Category"].astype(str).str.lower().str.contains(q_s, regex=False)
                    | log_view["Upload Date & Time"].astype(str).str.lower().str.contains(q_s, regex=False)
                ]
            if log_sort_name:
                log_view = log_view.sort_values(["File Name", "Upload Date & Time"], ascending=[True, True])

            log_view = log_view.reset_index(drop=True)
            log_view.insert(0, "Sr. No.", range(1, len(log_view) + 1))

            if sel_log_m != "All Months":
                matched_months_for_export = [sel_log_m]
            elif log_search.strip() and not log_view.empty:
                matched_months_for_export = log_view["Month"].dropna().astype(str).unique().tolist()
            else:
                matched_months_for_export = [selected_month]

            if log_view.empty:
                st.warning("No uploaded files match your search.")
            else:
                col_spec = [0.45, 1.45, 1.0, 1.25, 2.55, 0.7, 0.85, 1.15, 0.55]
                with st.container(border=True):
                    hdr_c = st.columns(col_spec)
                    hdr_labels = ["Sr.", "Upload Date & Time", "Month", "Category", "File Name", "Rows", "Cts", "Amount $", "⬇️"]
                    for ci, h_lbl in enumerate(hdr_labels):
                        hdr_c[ci].markdown(
                            f"<div style='font-size:12px;font-weight:700;color:#9ab9d4;padding:4px 0;border-bottom:1px solid #30363d;'>{h_lbl}</div>",
                            unsafe_allow_html=True,
                        )

                    auto_ready_limit = len(log_view) <= 15
                    ready_skey = st.session_state.get("ready_raw_dl_key", "")

                    for r_idx, r_lg in log_view.iterrows():
                        rc = st.columns(col_spec, vertical_alignment="center")
                        sr_no = int(r_lg["Sr. No."])
                        orig_fn = str(r_lg["File Name"])
                        s_key = str(r_lg.get("Stored File", "")).strip()
                        dt_s = str(r_lg["Upload Date & Time"])
                        m_s = str(r_lg["Month"])
                        cat_s = str(r_lg["Category"])
                        rows_v = int(float(r_lg.get("Rows", 0) or 0))
                        wt_v = float(r_lg.get("Weight (Cts)", 0) or 0)
                        amt_v = float(r_lg.get("Amount ($)", 0) or 0)

                        rc[0].markdown(f"<span style='font-size:12.5px;color:#c9d1d9;'>{sr_no}</span>", unsafe_allow_html=True)
                        rc[1].markdown(f"<span style='font-size:12px;color:#c9d1d9;'>{dt_s}</span>", unsafe_allow_html=True)
                        rc[2].markdown(f"<span style='font-size:12px;color:#c9d1d9;'>{m_s}</span>", unsafe_allow_html=True)
                        rc[3].markdown(f"<span style='font-size:12px;color:#9ab9d4;'>{cat_s}</span>", unsafe_allow_html=True)
                        rc[4].markdown(f"<span style='font-size:12.5px;color:#f0f6fc;font-weight:600;'>{escape(orig_fn)}</span>", unsafe_allow_html=True)
                        rc[5].markdown(f"<span style='font-size:12px;color:#c9d1d9;'>{rows_v:,}</span>", unsafe_allow_html=True)
                        rc[6].markdown(f"<span style='font-size:12px;color:#c9d1d9;'>{wt_v:,.2f}</span>", unsafe_allow_html=True)
                        rc[7].markdown(f"<span style='font-size:12px;color:#c9d1d9;'>$ {amt_v:,.2f}</span>", unsafe_allow_html=True)

                        if not s_key or s_key in ("nan", "None"):
                            rc[8].button("—", key=f"no_dl_{r_idx}", disabled=True, help="Re-upload once to enable download")
                        else:
                            local_raw_path = os.path.join(RAW_DIR, s_key)
                            if os.path.exists(local_raw_path) and (auto_ready_limit or ready_skey == s_key):
                                with open(local_raw_path, "rb") as _fp_raw:
                                    _raw_b = _fp_raw.read()
                                rc[8].download_button(
                                    label="⬇️",
                                    data=_raw_b,
                                    file_name=orig_fn,
                                    mime="application/octet-stream",
                                    key=f"row_dl_{r_idx}_{s_key}",
                                    help=f"Download {orig_fn}",
                                )
                            else:
                                if rc[8].button("⬇️", key=f"row_fetch_{r_idx}_{s_key}", help=f"Fetch & Download {orig_fn}"):
                                    with st.spinner(f"Fetching {orig_fn}..."):
                                        fetched = cloud_db_fetch_raw_file(s_key)
                                    if fetched:
                                        st.session_state["ready_raw_dl_key"] = s_key
                                        st.rerun()
                                    else:
                                        st.toast(f"Backup not found for {orig_fn}")

            lc1, lc2, lc3 = st.columns([2, 2, 1])
            with lc1:
                csv_cols = [c for c in log_view.columns if c != "Stored File"]
                st.download_button(
                    "⬇️ Download Upload Log (CSV)",
                    data=log_view[csv_cols].to_csv(index=False).encode("utf-8"),
                    file_name=f"Upload_Log_{'_'.join(matched_months_for_export).replace(chr(39), '')}.csv",
                    mime="text/csv",
                    use_container_width=True,
                    key="dl_upload_log_csv",
                )
            with lc2:
                if not log_view.empty and st.button("📦 All Filtered Original Files (.zip)", use_container_width=True, key="btn_prep_orig_zip"):
                    z_buf = io.BytesIO()
                    added_cnt = 0
                    seen_names = set()
                    with st.spinner("Collecting original files from Cloud DB..."):
                        with zipfile.ZipFile(z_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                            for _, r_lg in log_view.iterrows():
                                skey = str(r_lg.get("Stored File", "")).strip()
                                orig_fn = str(r_lg["File Name"])
                                if not skey or skey in ("nan", "None"):
                                    continue
                                raw_b = cloud_db_fetch_raw_file(skey)
                                if raw_b:
                                    arc_name = orig_fn if orig_fn not in seen_names else skey
                                    seen_names.add(arc_name)
                                    zf.writestr(arc_name, raw_b)
                                    added_cnt += 1
                    if added_cnt > 0:
                        st.session_state["orig_zip_bytes"] = z_buf.getvalue()
                        st.session_state["orig_zip_name"] = f"Original_Files_{'_'.join(matched_months_for_export).replace(chr(39), '')}.zip"
                        st.success(f"✅ {added_cnt} file(s) ready in ZIP!")
                    else:
                        st.warning("Re-upload files once to enable ZIP backup.")
                if "orig_zip_bytes" in st.session_state:
                    st.download_button(
                        label=f"⬇️ {st.session_state['orig_zip_name']}",
                        data=st.session_state["orig_zip_bytes"],
                        file_name=st.session_state["orig_zip_name"],
                        mime="application/zip",
                        type="primary",
                        use_container_width=True,
                        key="dl_orig_zip_btn",
                    )
            with lc3:
                if st.button("🗑️ Clear Log", use_container_width=True, key="btn_clear_upload_log"):
                    df_upload_logs = pd.DataFrame(columns=UPLOAD_LOG_COLS)
                    save_parquet(df_upload_logs, LOG_FILE)
                    st.rerun()
        # Monthly Merged Excel File Download (Auto-linked to Searched/Selected Month)
        m_tag = ", ".join(matched_months_for_export)
        m_fname = "_".join(matched_months_for_export).replace("'", "")
        mc1, mc2 = st.columns([2, 2])
        with mc1:
            if st.button(f"📦 Prepare Monthly Merged Excel ({m_tag})", type="primary", use_container_width=True, key="btn_gen_monthly_merge"):
                with st.spinner(f"Building merged multi-sheet Excel for {m_tag}..."):
                    st.session_state["monthly_merge_bytes"] = build_monthly_merged_excel(
                        matched_months_for_export,
                        df_io_master,
                        df_stock_master,
                        df_reval_master,
                        df_wl_master,
                        df_manual_master,
                        df_upload_logs,
                    )
                    st.session_state["monthly_merge_fname"] = f"Merged_Master_{m_fname}.xlsx"
        with mc2:
            if "monthly_merge_bytes" in st.session_state:
                st.download_button(
                    label=f"⬇️ Download {st.session_state['monthly_merge_fname']}",
                    data=st.session_state["monthly_merge_bytes"],
                    file_name=st.session_state["monthly_merge_fname"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_monthly_merge_xlsx",
                )

    # --------------------------------------------------------------------------
    # TAB 2: MANUAL EXPENSE & INTEREST ENTRY (AUTO-SYNCS TO CLOUD DB)
    # --------------------------------------------------------------------------
    elif active_main == MAIN_TABS[1]:
        if "man_save_msg" in st.session_state:
            st.success(st.session_state.pop("man_save_msg"))

        man_top1, man_top2, man_top3 = st.columns([2, 1.5, 1.5])
        with man_top1:
            default_m_idx = MONTHS_LIST.index(selected_month) if selected_month in MONTHS_LIST else 0
            man_entry_month = st.selectbox(
                "Select Month for Entry / Edit",
                MONTHS_LIST,
                index=default_m_idx,
                key="manual_entry_month_sel",
            )

        known_handlers = set(DEFAULT_HANDLERS)
        if not df_io_master.empty and "Handler" in df_io_master.columns:
            known_handlers.update(h for h in df_io_master["Handler"].unique() if str(h).strip())
        handlers_sorted = [h for h in DEFAULT_HANDLERS if h in known_handlers] + [
            h for h in sorted(known_handlers) if h not in DEFAULT_HANDLERS
        ]

        if not df_manual_master.empty:
            existing_m = df_manual_master[df_manual_master["Month"] == man_entry_month].copy()
            existing_m["Expense ($)"] = clean_numeric(existing_m["Expense ($)"])
            existing_m["Interest ($)"] = clean_numeric(existing_m["Interest ($)"])
        else:
            existing_m = pd.DataFrame(columns=["Month", "Handler", "Expense ($)", "Interest ($)"])

        edit_df = pd.DataFrame({"Handler": handlers_sorted})
        edit_df = edit_df.merge(existing_m[["Handler", "Expense ($)", "Interest ($)"]], on="Handler", how="left")
        edit_df["Expense ($)"] = edit_df["Expense ($)"].fillna(0.0)
        edit_df["Interest ($)"] = edit_df["Interest ($)"].fillna(0.0)

        man_top2.metric(f"Saved Expense ({man_entry_month})", f"$ {edit_df['Expense ($)'].sum():,.2f}")
        man_top3.metric(f"Saved Interest ({man_entry_month})", f"$ {edit_df['Interest ($)'].sum():,.2f}")

        st.subheader(f"Manual Expense & Interest Entry — {man_entry_month}")
        edited = st.data_editor(
            edit_df,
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
            edited["Month"] = man_entry_month
            save_batch = edited[["Month", "Handler", "Expense ($)", "Interest ($)"]]
            df_manual_master = upsert_master(
                df_manual_master, save_batch, keys=["Month", "Handler"], replace_matching=True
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
            man_all = df_manual_master.copy()
            man_all["Expense ($)"] = clean_numeric(man_all["Expense ($)"])
            man_all["Interest ($)"] = clean_numeric(man_all["Interest ($)"])

            saved_months = [m for m in MONTHS_LIST if m in man_all["Month"].unique()] + [
                m for m in sorted(man_all["Month"].dropna().astype(str).unique()) if m not in MONTHS_LIST
            ]
            sel_man_m = render_slicer(
                "Month Filter (Controls Summary Below)",
                saved_months,
                "slicer_man_month",
                multi=True,
                cols_per_row=4,
            )
            man_filt = man_all[man_all["Month"].isin(sel_man_m)] if sel_man_m else man_all
            m_lbl_disp = ", ".join(sel_man_m) if sel_man_m else "All Months"

            m_sum = man_filt.groupby("Month", as_index=False).agg(**{
                "Expense ($)": ("Expense ($)", "sum"),
                "Interest ($)": ("Interest ($)", "sum"),
            })
            m_sum["__mo"] = m_sum["Month"].apply(lambda x: MONTHS_LIST.index(x) if x in MONTHS_LIST else 999)
            m_sum = m_sum.sort_values("__mo").drop(columns="__mo").reset_index(drop=True)
            m_sum = pd.concat([m_sum, pd.DataFrame([{
                "Month": "Grand Total",
                "Expense ($)": m_sum["Expense ($)"].sum(),
                "Interest ($)": m_sum["Interest ($)"].sum(),
            }])], ignore_index=True)

            h_sum = man_filt.groupby("Handler", as_index=False).agg(**{
                "Expense ($)": ("Expense ($)", "sum"),
                "Interest ($)": ("Interest ($)", "sum"),
            })
            h_sum["__ho"] = h_sum["Handler"].apply(lambda x: DEFAULT_HANDLERS.index(x) if x in DEFAULT_HANDLERS else 999)
            h_sum = h_sum.sort_values(["__ho", "Handler"]).drop(columns="__ho").reset_index(drop=True)
            h_sum = pd.concat([h_sum, pd.DataFrame([{
                "Handler": "Grand Total",
                "Expense ($)": h_sum["Expense ($)"].sum(),
                "Interest ($)": h_sum["Interest ($)"].sum(),
            }])], ignore_index=True)

            mc_t1, mc_t2 = st.columns(2)
            with mc_t1:
                st.markdown(
                    render_styled_report_table(
                        m_sum,
                        f"Month-wise Expense & Interest ({m_lbl_disp})",
                        {"Expense ($)": "cur", "Interest ($)": "cur"},
                    ),
                    unsafe_allow_html=True,
                )
            with mc_t2:
                st.markdown(
                    render_styled_report_table(
                        h_sum,
                        f"Handler-wise Expense & Interest ({m_lbl_disp})",
                        {"Expense ($)": "cur", "Interest ($)": "cur"},
                    ),
                    unsafe_allow_html=True,
                )

            st.download_button(
                "⬇️ Download Filtered Expense & Interest (CSV)",
                data=man_filt[["Month", "Handler", "Expense ($)", "Interest ($)"]].to_csv(index=False).encode("utf-8"),
                file_name=f"Expense_Interest_{m_lbl_disp.replace(chr(39), '').replace(', ', '_').replace(' ', '_')}.csv",
                mime="text/csv",
                key="dl_manual_exp_csv",
            )

    # --------------------------------------------------------------------------
    # TAB 3: MASTER DATA, AUDIT & 1-CLICK SNAPSHOT BACKUP / RESTORE
    # --------------------------------------------------------------------------
    elif active_main == MAIN_TABS[2]:
        st.subheader("Master Inward & Outward Data Explorer")
        if df_io_master.empty:
            st.info("No data uploaded yet. Go to the Upload tab to load your first month (or restore a .zip snapshot below).")
        else:
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Total Merged Rows", f"{len(df_io_master):,}")
            m2.metric("Total Carats", f"{df_io_master['Weight'].sum():,.2f}")
            m3.metric("Total Cost ($)", f"${df_io_master['Cost Amount $'].sum():,.2f}")
            m4.metric("Total Sale/Sold ($)", f"${df_io_master['Sale/Sold Amount $'].sum():,.2f}")

            missing_h = (df_io_master["Handler"].astype(str).str.strip() == "").sum()
            zero_rap = (df_io_master["Rap $"] <= 0).sum()
            dupes = df_io_master.duplicated(subset=["Month", "Status", "Stone ID"]).sum()

            if missing_h > 0 or zero_rap > 0 or dupes > 0:
                st.warning(
                    f"Data Audit Alerts — Missing Handler: {missing_h:,} | "
                    f"Zero/Blank Rap $: {zero_rap:,} | Duplicate Stone IDs (same Month & Status): {dupes:,}"
                )
            else:
                st.success("All Data Quality Checks Passed (Zero duplicates, zero missing handlers).")

            summary_tbl = (
                df_io_master.groupby(["Month", "Status", "Status Type"], as_index=False)
                .agg(
                    Pcs=("Pcs", "sum"),
                    Weight=("Weight", "sum"),
                    Cost_Amt=("Cost Amount $", "sum"),
                    Sold_Amt=("Sale/Sold Amount $", "sum"),
                )
            )
            summary_tbl["__m_ord"] = summary_tbl["Month"].apply(lambda m: MONTHS_LIST.index(m) if m in MONTHS_LIST else 999)
            summary_tbl["__s_ord"] = summary_tbl["Status"].apply(lambda s: STATUS_ORDER.index(s) if s in STATUS_ORDER else 999)
            summary_tbl = (
                summary_tbl.sort_values(["__m_ord", "__s_ord", "Status"])
                .drop(columns=["__m_ord", "__s_ord"])
                .reset_index(drop=True)
            )
            tot_audit = pd.DataFrame([{
                "Month": "Grand Total",
                "Status": "",
                "Status Type": "",
                "Pcs": summary_tbl["Pcs"].sum(),
                "Weight": summary_tbl["Weight"].sum(),
                "Cost_Amt": summary_tbl["Cost_Amt"].sum(),
                "Sold_Amt": summary_tbl["Sold_Amt"].sum(),
            }])
            summary_tbl_disp = pd.concat([summary_tbl, tot_audit], ignore_index=True)
            st.markdown(
                render_styled_report_table(
                    summary_tbl_disp,
                    "Breakdown by Month & Status",
                    {"Pcs": "int", "Weight": "wt", "Cost_Amt": "cur", "Sold_Amt": "cur"},
                ),
                unsafe_allow_html=True,
            )

            csv_bytes = df_io_master.to_csv(index=False).encode("utf-8")
            st.download_button(
                "⬇️ Download Merged Inward & Outward Master (CSV)",
                data=csv_bytes,
                file_name=f"Master_Inward_Outward_{selected_month.replace(chr(39), '')}.csv",
                mime="text/csv",
                key="dl_master_csv",
            )

        st.divider()
        st.subheader("💾 Merged Data Snapshot Backup & Restore")
        st.caption(
            "Download a local .zip backup of all merged .parquet files anytime, "
            "or upload a .zip snapshot here to restore locally AND auto-push to Permanent Cloud DB."
        )

        snap_col1, snap_col2 = st.columns(2)
        with snap_col1:
            zip_bytes = build_parquet_snapshot_zip()
            st.download_button(
                label="📦 Download All Merged Data Snapshot (.zip)",
                data=zip_bytes,
                file_name=f"Merged_Data_Snapshot_{selected_month.replace(chr(39), '')}.zip",
                mime="application/zip",
                type="primary",
                use_container_width=True,
                key="dl_parquet_snapshot_zip",
            )

        with snap_col2:
            snap_up = st.file_uploader("♻️ Restore Merged Data Snapshot (.zip)", type=["zip"], key="up_parquet_snapshot_zip")
            if snap_up is not None:
                snap_sig = f"{snap_up.name}:{snap_up.size}"
                if st.session_state.get("last_restored_snap") != snap_sig:
                    with st.spinner("Restoring snapshot & syncing to Cloud DB..."):
                        restored_files = restore_parquet_snapshot_zip(snap_up.getvalue())
                    st.session_state["last_restored_snap"] = snap_sig
                    if restored_files:
                        st.success(f"✅ Restored & synced: {', '.join(restored_files)}")
                        st.rerun()
                    else:
                        st.warning("No .parquet files found inside the uploaded .zip.")

    # --------------------------------------------------------------------------
    # TAB 4: REPORTS & PIVOT EXPORT (LEDGER + ALL 6 REPORT SUB-TABS)
    # --------------------------------------------------------------------------
    elif active_main == MAIN_TABS[3]:
        present_h = [h for h in df_io_master["Handler"].unique() if str(h).strip()] if (not df_io_master.empty and "Handler" in df_io_master.columns) else []
        ordered_h = [h for h in DEFAULT_HANDLERS if h in present_h] + [h for h in sorted(present_h) if h not in DEFAULT_HANDLERS]
        has_io = not df_io_master.empty

        if has_io:
            ordered_months, per_month_dfs, df_all_handlers, df_all_months = build_all_months_ledgers(
                df_io_master, df_reval_master, df_wl_master, df_manual_master,
                ordered_h, df_stock=df_stock_master
            )
            first_m = ordered_months[0]
            latest_m = ordered_months[-1]
            days_elapsed = _calc_sales_days(df_io_master)

        # SUB-TAB 0: LEDGER
        if active_sub == REPORT_SUB_TABS[6]:
            if not has_io:
                st.info("Upload monthly files in Tab 1 to generate the Ledger automatically.")
            else:
                for idx, m in enumerate(ordered_months):
                    banner = f"Ledger Updated till {ordered_months[-1]}" if idx == 0 else None
                    st.markdown(render_excel_ledger_html(per_month_dfs[m], m, banner_text=banner), unsafe_allow_html=True)

                if len(ordered_months) > 1:
                    st.markdown(render_excel_ledger_html(df_all_handlers, "All Handlers"), unsafe_allow_html=True)
                    st.markdown(render_excel_ledger_html(df_all_months, "All Months"), unsafe_allow_html=True)

                excel_bytes = generate_multi_month_ledger_excel(ordered_months, per_month_dfs, ordered_h)
                st.download_button(
                    label=f"⬇️ Download Complete Multi-Month Ledger ({', '.join(ordered_months)}).xlsx (Live Formulas)",
                    data=excel_bytes,
                    file_name=f"Ledger_Updated_till_{ordered_months[-1].replace(chr(39), '')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    key="dl_ledger_xlsx",
                )

        # SUB-TAB 1: GOODS IN-OUT SUMMARY
        elif active_sub == REPORT_SUB_TABS[0]:
            if not has_io:
                st.info("Upload monthly data in Tab 1 to view Goods In-Out Summary.")
            else:
                dl_placeholder = st.empty()

                gio_month = build_gio_section(df_io_master, df_stock_master, df_reval_master, df_manual_master, "Month", ordered_months, first_m, days_elapsed, include_expense=True)
                gio_handler = build_gio_section(df_io_master, df_stock_master, df_reval_master, df_manual_master, "Handler", ordered_h, first_m, days_elapsed, include_expense=True)

                shapes_present = [s for s in SHAPE_ORDER if s in df_io_master["Shape"].unique()] + [s for s in sorted(df_io_master["Shape"].unique()) if s not in SHAPE_ORDER and str(s).strip()]
                gio_shape = build_gio_section(df_io_master, df_stock_master, df_reval_master, df_manual_master, "Shape", shapes_present, first_m, days_elapsed)

                sizes_present = [s for s in SIZE_ORDER_GIO if s in df_io_master["Size"].unique()]
                gio_size = build_gio_section(df_io_master, df_stock_master, df_reval_master, df_manual_master, "Size", sizes_present, first_m, days_elapsed)

                colors_present = [c for c in COLOR_ORDER if c in df_io_master["Color"].unique()] + [c for c in sorted(df_io_master["Color"].unique()) if c not in COLOR_ORDER and str(c).strip()]
                gio_color = build_gio_section(df_io_master, df_stock_master, df_reval_master, df_manual_master, "Color", colors_present, first_m, days_elapsed)

                clar_present = [c for c in CLARITY_ORDER if c in df_io_master["Clarity"].unique()]
                gio_clarity = build_gio_section(df_io_master, df_stock_master, df_reval_master, df_manual_master, "Clarity", clar_present, first_m, days_elapsed)

                cuts_present = [c for c in CUT_GROUP_ORDER if c in df_io_master["Cut Group"].unique()]
                gio_cut = build_gio_section(df_io_master, df_stock_master, df_reval_master, df_manual_master, "Cut Group", cuts_present, first_m, days_elapsed)

                fluos_present = [f for f in FLUO_ORDER if f in df_io_master["Fluo"].unique()]
                gio_fluo = build_gio_section(df_io_master, df_stock_master, df_reval_master, df_manual_master, "Fluo", fluos_present, first_m, days_elapsed)

                st.markdown(render_gio_html(gio_month, "Month", include_expense=True, banner_text=f"Goods In-Out Summary — Updated till {latest_m} (Days: {days_elapsed})"), unsafe_allow_html=True)
                st.markdown(render_gio_html(gio_handler, "Handler", include_expense=True), unsafe_allow_html=True)
                st.markdown(render_gio_html(gio_shape, "Shape"), unsafe_allow_html=True)
                st.markdown(render_gio_html(gio_size, "Size"), unsafe_allow_html=True)
                st.markdown(render_gio_html(gio_color, "Color"), unsafe_allow_html=True)
                st.markdown(render_gio_html(gio_clarity, "Clarity"), unsafe_allow_html=True)
                st.markdown(render_gio_html(gio_cut, "Cut Group"), unsafe_allow_html=True)
                st.markdown(render_gio_html(gio_fluo, "Fluorescence"), unsafe_allow_html=True)

                st.markdown("#### 🎛️ Handler × Month × Weight Slicers (Controls Size Breakdown Below)")
                sc1, sc2 = st.columns([3, 2])
                with sc1:
                    sel_gio_h = render_slicer("Handler", ordered_h, "slicer_gio_handler", multi=True, cols_per_row=4)
                with sc2:
                    sel_gio_m = render_slicer("Month", ordered_months, "slicer_gio_month", multi=True, cols_per_row=3)
                    sel_gio_min_w, sel_gio_max_w = render_weight_range_filter("gio_wt", "Weight Range (Cts)")

                h_lbl = ", ".join(sel_gio_h) if sel_gio_h else "All Handlers"
                m_lbl = ", ".join(sel_gio_m) if sel_gio_m else "All Months"
                w_lbl = format_weight_range_label(sel_gio_min_w, sel_gio_max_w)
                wt_suffix = f" | {w_lbl}" if w_lbl else ""

                gio_h_size = build_gio_section(
                    df_io_master, df_stock_master, df_reval_master, df_manual_master,
                    "Size", sizes_present, first_m, days_elapsed,
                    filter_handler=sel_gio_h, filter_month=sel_gio_m,
                    hide_empty=True,
                    min_weight=sel_gio_min_w, max_weight=sel_gio_max_w,
                )
                if gio_h_size.empty:
                    st.info(f"No data available for {h_lbl} in {m_lbl}{wt_suffix}.")
                else:
                    st.markdown(render_gio_html(gio_h_size, f"Size — {h_lbl} ({m_lbl}{wt_suffix})"), unsafe_allow_html=True)

                gio_sections_export = [
                    ("Month", gio_month, True, True),
                    ("Handler", gio_handler, True, False),
                    ("Shape", gio_shape, False, False),
                    ("Size", gio_size, False, False),
                    ("Color", gio_color, False, False),
                    ("Clarity", gio_clarity, False, False),
                    ("Cut Group", gio_cut, False, False),
                    ("Fluorescence", gio_fluo, False, False),
                    (f"Size ({h_lbl} | {m_lbl})", gio_h_size, False, False),
                ]
                gio_xlsx_bytes = generate_gio_excel_bytes(gio_sections_export, days_elapsed, latest_m)
                dl_placeholder.download_button(
                    label="⬇️ Download Full Goods In-Out Summary (All 9 Tables — Live Formulas).xlsx",
                    data=gio_xlsx_bytes,
                    file_name=f"Goods_In_Out_Summary_{latest_m.replace(chr(39), '')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    key="dl_gio_all_9_xlsx",
                )

        # SUB-TAB 2: STOCK SUMMARY
        elif active_sub == REPORT_SUB_TABS[1]:
            if df_stock_master.empty:
                st.info("Upload Current Stock in Tab 1 (Box #10) to view Stock Summary.")
            else:
                stk_df = df_stock_master.copy()
                stk_handlers = [h for h in DEFAULT_HANDLERS if h in stk_df["Handler"].unique()] + [
                    h for h in sorted(stk_df["Handler"].unique()) if h not in DEFAULT_HANDLERS and str(h).strip()
                ]
                stk_s1, stk_s2 = st.columns([3, 2])
                with stk_s1:
                    sel_stk_h = render_slicer("Handler Slicer (Controls All 11 Stock Summary Tables)", stk_handlers, "slicer_stk_handler", multi=True, cols_per_row=4)
                with stk_s2:
                    sel_stk_min_w, sel_stk_max_w = render_weight_range_filter("stk_wt", "Weight Range (Cts)")

                if sel_stk_h:
                    stk_df = stk_df[stk_df["Handler"].isin(sel_stk_h)]
                stk_df = apply_weight_range(stk_df, "Weight", sel_stk_min_w, sel_stk_max_w)

                if stk_df.empty:
                    st.info("No Stock records match the selected Handler / Weight filters.")
                else:
                    pivot_defs = [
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
                    stk_tables = {title: build_stock_pivot_df(stk_df, col, order) for title, col, order in pivot_defs}

                    stk_xlsx = generate_stock_summary_excel(stk_tables, f"Stock Summary — {selected_month}")
                    st.download_button(
                        label="⬇️ Download Stock Summary (All 11 Tables — Live Formulas).xlsx",
                        data=stk_xlsx,
                        file_name=f"Stock_Summary_{selected_month.replace(chr(39), '')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        key="dl_stk_11_xlsx",
                    )

                    stk_fmt = {"Stones": "int", "Weight": "wt", "$/Cts": "cur", "Amount $": "cur"}
                    for title, t_df in stk_tables.items():
                        if not t_df.empty:
                            st.markdown(render_styled_report_table(t_df, title, stk_fmt), unsafe_allow_html=True)

        # SUB-TAB 3: REVALUATION BREAKUP
        elif active_sub == REPORT_SUB_TABS[2]:
            if df_reval_master.empty:
                st.info("Upload Stock Revaluation in Tab 1 (Box #8) to view Revaluation Breakup.")
            else:
                rev_df = df_reval_master.copy()
                r_s1, r_s2 = st.columns([3, 2])
                with r_s1:
                    rev_handlers = [h for h in DEFAULT_HANDLERS if h in rev_df["Handler"].unique()] + [
                        h for h in sorted(rev_df["Handler"].unique()) if h not in DEFAULT_HANDLERS and str(h).strip()
                    ]
                    sel_rev_h = render_slicer("Handler Slicer", rev_handlers, "slicer_rev_handler", multi=True, cols_per_row=4)
                with r_s2:
                    rev_months = [m for m in MONTHS_LIST if m in rev_df["Month"].unique()] if "Month" in rev_df.columns else []
                    sel_rev_m = render_slicer("Month Slicer", rev_months, "slicer_rev_month", multi=True, cols_per_row=3) if rev_months else []

                r_s3, r_s4 = st.columns([3, 2])
                with r_s3:
                    shp_col = "Shape" if "Shape" in rev_df.columns else ("Shape Group" if "Shape Group" in rev_df.columns else None)
                    if shp_col:
                        rev_df[shp_col] = rev_df[shp_col].fillna("").astype(str).str.strip()
                        rev_shapes = [s for s in SHAPE_ORDER if s in rev_df[shp_col].unique()] + [
                            s for s in sorted(rev_df[shp_col].unique()) if s not in SHAPE_ORDER and str(s).strip()
                        ]
                        sel_rev_s = render_slicer("Shape Slicer", rev_shapes, "slicer_rev_shape", multi=True, cols_per_row=5)
                    else:
                        sel_rev_s = []
                with r_s4:
                    sel_rev_min_w, sel_rev_max_w = render_weight_range_filter("rev_wt", "Weight Range (Cts)")

                if sel_rev_h:
                    rev_df = rev_df[rev_df["Handler"].isin(sel_rev_h)]
                if sel_rev_m and "Month" in rev_df.columns:
                    rev_df = rev_df[rev_df["Month"].isin(sel_rev_m)]
                if sel_rev_s and shp_col:
                    rev_df = rev_df[rev_df[shp_col].isin(sel_rev_s)]
                rev_wt_col = "Dia. Cts" if "Dia. Cts" in rev_df.columns else ("Weight" if "Weight" in rev_df.columns else None)
                if rev_wt_col:
                    rev_df = apply_weight_range(rev_df, rev_wt_col, sel_rev_min_w, sel_rev_max_w)

                if rev_df.empty:
                    st.info("No Revaluation records match the selected filters.")
                else:
                    clr_col = "Colour" if "Colour" in rev_df.columns else ("Color" if "Color" in rev_df.columns else None)
                    if clr_col and "Clarity" in rev_df.columns and "PL Amount$" in rev_df.columns:
                        rev_df["PL Amount$"] = clean_numeric(rev_df["PL Amount$"])
                        mat = rev_df.pivot_table(index=clr_col, columns="Clarity", values="PL Amount$", aggfunc="sum", fill_value=0.0)
                        row_ord = [c for c in COLOR_ORDER if c in mat.index] + [c for c in mat.index if c not in COLOR_ORDER]
                        col_ord = [c for c in CLARITY_ORDER if c in mat.columns] + [c for c in mat.columns if c not in CLARITY_ORDER]
                        mat = mat.reindex(index=row_ord, columns=col_ord, fill_value=0.0)
                        mat["Grand Total"] = mat.sum(axis=1)
                        mat.loc["Grand Total"] = mat.sum(axis=0)
                        mat_disp = mat.reset_index().rename(columns={clr_col: "Colour"})

                        rev_xlsx = generate_matrix_excel(mat_disp, "Revaluation Breakup", f"Stock Revaluation Breakup — {selected_month}")
                        st.download_button(
                            label="⬇️ Download Revaluation Breakup (Colour × Clarity — Live Formulas).xlsx",
                            data=rev_xlsx,
                            file_name=f"Revaluation_Breakup_{selected_month.replace(chr(39), '')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary",
                            key="dl_rev_mat_xlsx",
                        )
                        num_cols_mat = [c for c in mat_disp.columns if c != "Colour"]
                        st.markdown(
                            render_styled_report_table(
                                mat_disp,
                                f"Stock Revaluation Analysis — Colour × Clarity ({selected_month})",
                                fmt_map={c: "cur" for c in num_cols_mat},
                                signed_cols=set(num_cols_mat),
                                highlight_total_col=True,
                            ),
                            unsafe_allow_html=True,
                        )
                    else:
                        st.dataframe(rev_df.head(100), use_container_width=True, hide_index=True)

        # SUB-TAB 4: SOLD
        elif active_sub == REPORT_SUB_TABS[3]:
            if not has_io:
                st.info("Upload Sales Invoice data in Tab 1 to view Sold Analysis.")
            else:
                sales_df = df_io_master[df_io_master["Status"] == "Sales Invoice"].copy()
                if sales_df.empty:
                    st.info("No Sales Invoice rows found yet.")
                else:
                    if "Rap Total" not in sales_df.columns:
                        sales_df["Rap Total"] = np.round(clean_numeric(sales_df["Weight"]) * clean_numeric(sales_df["Rap $"]), 2)
                    else:
                        sales_df["Rap Total"] = clean_numeric(sales_df["Rap Total"])

                    st.markdown("#### 🔍 Search Result wise Monthly Sold Goods")
                    sr1, sr2, sr3 = st.columns([2, 1.4, 2])
                    with sr1:
                        sr_shape = render_slicer("Shape", [s for s in SHAPE_ORDER if s in sales_df["Shape"].unique()], "sr_shape", multi=True, cols_per_row=4)
                    with sr2:
                        sr_min_w, sr_max_w = render_weight_range_filter("sr_wt", "Weight Range (Cts)")
                    with sr3:
                        sr_color = render_slicer("Color", [c for c in COLOR_ORDER if c in sales_df["Color"].unique()], "sr_color", multi=True, cols_per_row=5)

                    sr4, sr5, sr6 = st.columns(3)
                    with sr4:
                        sr_clarity = render_slicer("Clarity", [c for c in CLARITY_ORDER if c in sales_df["Clarity"].unique()], "sr_clarity", multi=True, cols_per_row=4)
                    with sr5:
                        sr_cut = render_slicer("Cut Group (RBC only)", [c for c in CUT_GROUP_ORDER if c in sales_df["Cut Group"].unique()], "sr_cut", multi=True, cols_per_row=3)
                    with sr6:
                        sr_fluo = render_slicer("Fluo", [f for f in FLUO_ORDER if f in sales_df["Fluo"].unique()], "sr_fluo", multi=True, cols_per_row=3)

                    q = apply_weight_range(sales_df, "Weight", sr_min_w, sr_max_w)
                    if sr_shape:
                        q = q[q["Shape"].isin(sr_shape)]
                    if sr_color:
                        q = q[q["Color"].isin(sr_color)]
                    if sr_clarity:
                        q = q[q["Clarity"].isin(sr_clarity)]
                    if sr_fluo:
                        q = q[q["Fluo"].isin(sr_fluo)]
                    if sr_cut and (not sr_shape or "RBC" in sr_shape):
                        q = q[q["Cut Group"].isin(sr_cut)]

                    sr_rows = {"Metric": ["PCS", "CTS", "$/CTS", "AMOUNT $", "SALES DISC %"]}
                    for m in ordered_months:
                        qm = q[q["Month"] == m]
                        pcs = float(qm["Pcs"].sum())
                        cts = float(qm["Weight"].sum())
                        amt = float(qm["Sale/Sold Amount $"].sum())
                        rap_t = float(qm["Rap Total"].sum())
                        rate = amt / cts if cts > 0 else 0.0
                        disc = ((amt / rap_t) * 100.0 - 100.0) if rap_t > 0 else 0.0
                        sr_rows[m] = [f"{pcs:,.0f}", f"{cts:,.2f}", f"$ {rate:,.2f}" if rate else "", f"$ {amt:,.2f}", f"{disc:,.2f}%" if rap_t else ""]

                    q_tot = q[q["Month"].isin(ordered_months)]
                    t_pcs = float(q_tot["Pcs"].sum())
                    t_cts = float(q_tot["Weight"].sum())
                    t_amt = float(q_tot["Sale/Sold Amount $"].sum())
                    t_rap = float(q_tot["Rap Total"].sum())
                    t_rate = t_amt / t_cts if t_cts > 0 else 0.0
                    t_disc = ((t_amt / t_rap) * 100.0 - 100.0) if t_rap > 0 else 0.0
                    sr_rows["Grand Total"] = [
                        f"{t_pcs:,.0f}",
                        f"{t_cts:,.2f}",
                        f"$ {t_rate:,.2f}" if t_rate else "",
                        f"$ {t_amt:,.2f}",
                        f"{t_disc:,.2f}%" if t_rap else "",
                    ]

                    st.markdown(
                        render_styled_report_table(
                            pd.DataFrame(sr_rows),
                            "Search Result wise Monthly Sold Goods",
                            highlight_total_col=True,
                        ),
                        unsafe_allow_html=True,
                    )

                    if not q.empty:
                        per_stone_rate = q["Sale/Sold Amount $"] / q["Weight"].replace(0, np.nan)
                        k1, k2 = st.columns(2)
                        k1.metric("🟢 Highest Price $/Cts", f"$ {per_stone_rate.max():,.2f}")
                        k2.metric("🔴 Lowest Price $/Cts", f"$ {per_stone_rate.min():,.2f}")

                    st.divider()
                    sold_handlers = [h for h in DEFAULT_HANDLERS if h in sales_df["Handler"].unique()]
                    sh1, sh2 = st.columns([3, 2])
                    with sh1:
                        sel_sold_h = render_slicer("Handler Slicer (Controls All Sold Breakdown Tables Below)", sold_handlers, "slicer_sold_handler", multi=True, cols_per_row=4)
                    with sh2:
                        sel_sold_min_w, sel_sold_max_w = render_weight_range_filter("sold_brk_wt", "Weight Range (Cts)")
                    s_filt = sales_df[sales_df["Handler"].isin(sel_sold_h)] if sel_sold_h else sales_df
                    s_filt = apply_weight_range(s_filt, "Weight", sel_sold_min_w, sel_sold_max_w)

                    m_sum = s_filt.groupby("Month", as_index=False).agg(
                        Pcs=("Pcs", "sum"),
                        Weight=("Weight", "sum"),
                        Sold_Amt=("Sale/Sold Amount $", "sum"),
                        Cost_Amt=("Cost Amount $", "sum"),
                        Rap_Total=("Rap Total", "sum"),
                    )
                    m_sum["__mo"] = m_sum["Month"].apply(lambda x: MONTHS_LIST.index(x) if x in MONTHS_LIST else 999)
                    m_sum = m_sum.sort_values("__mo").drop(columns="__mo").reset_index(drop=True)
                    m_sum["Avg. Size"] = np.where(m_sum["Pcs"] > 0, m_sum["Weight"] / m_sum["Pcs"], 0.0)
                    m_sum["Avg. Disc."] = np.where(m_sum["Rap_Total"] > 0, (m_sum["Sold_Amt"] / m_sum["Rap_Total"] - 1.0) * 100.0, 0.0)
                    m_sum["Sold Price $/Cts"] = np.where(m_sum["Weight"] > 0, m_sum["Sold_Amt"] / m_sum["Weight"], 0.0)
                    m_sum["Cost to Sold Amt. $ Diff."] = np.where(m_sum["Cost_Amt"] > 0, ((m_sum["Sold_Amt"] - m_sum["Cost_Amt"]) / m_sum["Cost_Amt"]) * 100.0, 0.0)

                    tot_pcs = m_sum["Pcs"].sum()
                    tot_wt = m_sum["Weight"].sum()
                    tot_sold = m_sum["Sold_Amt"].sum()
                    tot_cost = m_sum["Cost_Amt"].sum()
                    tot_rap = m_sum["Rap_Total"].sum()

                    tot_m = pd.DataFrame([{
                        "Month": "Grand Total",
                        "Pcs": tot_pcs,
                        "Weight": tot_wt,
                        "Avg. Size": (tot_wt / tot_pcs) if tot_pcs > 0 else 0.0,
                        "Avg. Disc.": ((tot_sold / tot_rap - 1.0) * 100.0) if tot_rap > 0 else 0.0,
                        "Sold Price $/Cts": (tot_sold / tot_wt) if tot_wt > 0 else 0.0,
                        "Sold_Amt": tot_sold,
                        "Cost_Amt": tot_cost,
                        "Cost to Sold Amt. $ Diff.": (((tot_sold - tot_cost) / tot_cost) * 100.0) if tot_cost > 0 else 0.0,
                    }])
                    m_sum = pd.concat(
                        [
                            m_sum[["Month", "Pcs", "Weight", "Avg. Size", "Avg. Disc.", "Sold Price $/Cts", "Sold_Amt", "Cost_Amt", "Cost to Sold Amt. $ Diff."]],
                            tot_m,
                        ],
                        ignore_index=True,
                    ).rename(columns={"Sold_Amt": "Sold Amount $", "Cost_Amt": "Cost Amount $"})
                    st.markdown(
                        render_styled_report_table(
                            m_sum,
                            "1. Monthly Selling Summary",
                            {
                                "Pcs": "int",
                                "Weight": "wt",
                                "Avg. Size": "wt",
                                "Avg. Disc.": "pct",
                                "Sold Price $/Cts": "cur",
                                "Sold Amount $": "cur",
                                "Cost Amount $": "cur",
                                "Cost to Sold Amt. $ Diff.": "pct",
                            },
                            signed_cols={"Avg. Disc.", "Cost to Sold Amt. $ Diff."},
                        ),
                        unsafe_allow_html=True,
                    )

                    sold_fmt = {
                        "Pcs": "int",
                        "Weight": "wt",
                        "Avg. Size": "wt",
                        "Sold Disc %": "pct",
                        "$/Cts": "cur",
                        "Sold Amount $": "cur",
                        "Cost Amount $": "cur",
                        "Cost to Sale Diff %": "pct",
                    }
                    for dim_lbl, dim_c, ord_list in [
                        ("2. Shape wise Sold", "Shape", SHAPE_ORDER),
                        ("3. Size wise Sold", "Size", SIZE_ORDER_GIO),
                        ("4. Color wise Sold", "Color", COLOR_ORDER),
                        ("5. Clarity wise Sold", "Clarity", CLARITY_ORDER),
                    ]:
                        g_s = s_filt.groupby(dim_c, as_index=False).agg(
                            Pcs=("Pcs", "sum"),
                            Weight=("Weight", "sum"),
                            Sold_Amt=("Sale/Sold Amount $", "sum"),
                            Cost_Amt=("Cost Amount $", "sum"),
                            Rap_Total=("Rap Total", "sum"),
                        )
                        g_s["Avg. Size"] = np.where(g_s["Pcs"] > 0, g_s["Weight"] / g_s["Pcs"], 0.0)
                        g_s["Sold Disc %"] = np.where(g_s["Rap_Total"] > 0, (g_s["Sold_Amt"] / g_s["Rap_Total"] - 1.0) * 100.0, 0.0)
                        g_s["$/Cts"] = np.where(g_s["Weight"] > 0, g_s["Sold_Amt"] / g_s["Weight"], 0.0)
                        g_s["Cost to Sale Diff %"] = np.where(g_s["Cost_Amt"] > 0, ((g_s["Sold_Amt"] - g_s["Cost_Amt"]) / g_s["Cost_Amt"]) * 100.0, 0.0)
                        g_s["__o"] = g_s[dim_c].apply(lambda x: ord_list.index(x) if x in ord_list else 999)
                        g_s = g_s.sort_values("__o").drop(columns="__o").reset_index(drop=True)

                        t_pcs = g_s["Pcs"].sum()
                        t_wt = g_s["Weight"].sum()
                        t_sold = g_s["Sold_Amt"].sum()
                        t_cost = g_s["Cost_Amt"].sum()
                        t_rap = g_s["Rap_Total"].sum()

                        if dim_c == "Size":
                            g_s[dim_c] = g_s[dim_c].map(format_size_label)

                        tot_s = pd.DataFrame([{
                            dim_c: "Grand Total",
                            "Pcs": t_pcs,
                            "Weight": t_wt,
                            "Avg. Size": (t_wt / t_pcs) if t_pcs > 0 else 0.0,
                            "Sold Disc %": ((t_sold / t_rap - 1.0) * 100.0) if t_rap > 0 else 0.0,
                            "$/Cts": (t_sold / t_wt) if t_wt > 0 else 0.0,
                            "Sold_Amt": t_sold,
                            "Cost_Amt": t_cost,
                            "Cost to Sale Diff %": (((t_sold - t_cost) / t_cost) * 100.0) if t_cost > 0 else 0.0,
                        }])
                        g_s = pd.concat(
                            [
                                g_s[[dim_c, "Pcs", "Weight", "Avg. Size", "Sold Disc %", "$/Cts", "Sold_Amt", "Cost_Amt", "Cost to Sale Diff %"]],
                                tot_s,
                            ],
                            ignore_index=True,
                        ).rename(columns={"Sold_Amt": "Sold Amount $", "Cost_Amt": "Cost Amount $"})
                        st.markdown(
                            render_styled_report_table(
                                g_s,
                                dim_lbl,
                                sold_fmt,
                                signed_cols={"Sold Disc %", "Cost to Sale Diff %"},
                            ),
                            unsafe_allow_html=True,
                        )

        # SUB-TAB 5: TOTAL STOCK & REVALUATION
        elif active_sub == REPORT_SUB_TABS[4]:
            if not has_io:
                st.info("Upload monthly data in Tab 1 to view Total Stock & Revaluation P/L.")
            else:
                out_all = df_io_master[df_io_master["Status Type"] == "Outward"].copy()
                rev_map_all = df_reval_master.groupby("Handler")["PL Amount$"].sum().to_dict() if (not df_reval_master.empty and "PL Amount$" in df_reval_master.columns) else {}
                exp_total_all = float(df_manual_master["Expense ($)"].sum()) if (not df_manual_master.empty and "Expense ($)" in df_manual_master.columns) else 0.0

                pl_rows = []
                for h in ordered_h:
                    oh = out_all[out_all["Handler"] == h]
                    pcs = float(oh["Pcs"].sum())
                    wt = float(oh["Weight"].sum())
                    cost = float(oh["Cost Amount $"].sum())
                    sold = float(oh["Sale/Sold Amount $"].sum())
                    pl = sold - cost
                    pl_pct = (pl / cost * 100.0) if cost > 0 else 0.0
                    s_rev = float(rev_map_all.get(h, 0.0))
                    imp_pct = (s_rev / sold * 100.0) if sold > 0 else 0.0
                    pl_comp = pl + s_rev
                    per_pct = (pl_comp / sold * 100.0) if sold > 0 else 0.0
                    if pcs > 0 or abs(s_rev) > 0:
                        pl_rows.append({
                            "Handler": h, "Pcs": pcs, "Weight": wt, "Cost Amount $": cost,
                            "Sold Amount $": sold, "P/L Amount": pl, "P/L %": pl_pct,
                            "Stock Revaluation $(+/-)": s_rev, "Profit Margin Impact %": imp_pct,
                            "P/L Comp With S.REV $": pl_comp, "Per(%)": per_pct,
                        })

                df_tot_pl = pd.DataFrame(pl_rows)
                if df_tot_pl.empty:
                    st.info("No Outward / Revaluation entries found yet.")
                else:
                    gt_cost = df_tot_pl["Cost Amount $"].sum()
                    gt_sold = df_tot_pl["Sold Amount $"].sum()
                    gt_pl = gt_sold - gt_cost
                    gt_rev = df_tot_pl["Stock Revaluation $(+/-)"].sum()
                    gt_comp = gt_pl + gt_rev
                    gt_row = pd.DataFrame([{
                        "Handler": "Grand Total",
                        "Pcs": df_tot_pl["Pcs"].sum(),
                        "Weight": df_tot_pl["Weight"].sum(),
                        "Cost Amount $": gt_cost,
                        "Sold Amount $": gt_sold,
                        "P/L Amount": gt_pl,
                        "P/L %": (gt_pl / gt_cost * 100.0) if gt_cost > 0 else 0.0,
                        "Stock Revaluation $(+/-)": gt_rev,
                        "Profit Margin Impact %": (gt_rev / gt_sold * 100.0) if gt_sold > 0 else 0.0,
                        "P/L Comp With S.REV $": gt_comp,
                        "Per(%)": (gt_comp / gt_sold * 100.0) if gt_sold > 0 else 0.0,
                    }])
                    df_tot_pl = pd.concat([df_tot_pl, gt_row], ignore_index=True)

                    st.markdown(
                        render_styled_report_table(
                            df_tot_pl,
                            f"LAXMI DIAMOND PVT. LTD. — Total Stock & Revaluation P/L (Updated till {latest_m})",
                            fmt_map={
                                "Pcs": "int", "Weight": "wt", "Cost Amount $": "cur",
                                "Sold Amount $": "cur", "P/L Amount": "cur", "P/L %": "pct",
                                "Stock Revaluation $(+/-)": "cur", "Profit Margin Impact %": "pct",
                                "P/L Comp With S.REV $": "cur", "Per(%)": "pct",
                            },
                            signed_cols={"P/L Amount", "P/L %", "Stock Revaluation $(+/-)", "Profit Margin Impact %", "P/L Comp With S.REV $", "Per(%)"},
                        ),
                        unsafe_allow_html=True,
                    )

                    net_final = gt_comp - exp_total_all
                    k1, k2, k3 = st.columns(3)
                    k1.metric("P/L Comp With S.REV $", f"$ {gt_comp:,.2f}")
                    k2.metric("Total Expenses", f"$ {exp_total_all:,.2f}")
                    k3.metric("Net Profit / Loss Amount", f"$ {net_final:,.2f}")

                    tot_pl_xlsx = generate_total_rev_pl_excel(df_tot_pl, exp_total_all, f"Updated till {latest_m}")
                    st.download_button(
                        label="⬇️ Download TOTAL STOCK.REVALUATION (.xlsx with Live Formulas)",
                        data=tot_pl_xlsx,
                        file_name=f"Total_Stock_Revaluation_{latest_m.replace(chr(39), '')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        key="dl_tot_rev_pl_xlsx",
                    )

        # SUB-TAB 6: FULL PIVOT WORKBOOK (.XLSX) + FORMULA LEDGER EXPORT
        elif active_sub == REPORT_SUB_TABS[5]:
            st.caption(
                "Injects exact 37-col Stock, 23-col Movement, 26-col Revaluation & 25-col Weight Loss into Master Template, "
                "auto-fixes Sold Fancy-shape formulas, and sets Refresh-On-Load for all 18 Pivots & 3 Slicers."
            )

            active_template = find_master_template()

            if active_template:
                st.success(
                    f"✅ **Template Ready:** `{active_template}` ({file_mb(active_template)})\n\n"
                    f"✅ **App Merged Data Auto-Fetched:** `{len(df_io_master):,}` Inward/Outward rows | "
                    f"`{len(df_stock_master):,}` Current Stock rows | "
                    f"`{len(df_reval_master):,}` Revaluation rows | `{len(df_wl_master):,}` Weight Loss rows"
                )

                if st.button("⚡ Generate Full Pivot Workbook (.xlsx)", type="primary", use_container_width=True, key="btn_gen_pivot_wb"):
                    if df_io_master.empty and df_stock_master.empty:
                        st.warning("Please upload and merge data in Tab 1 first.")
                    else:
                        with st.spinner("Fast vectorized injection into Master Pivot Template..."):
                            try:
                                full_xlsx = inject_into_master_template(
                                    active_template, df_io_master, df_stock_master, df_reval_master, df_wl_master
                                )
                                st.session_state["pivot_workbook_bytes"] = full_xlsx
                                st.success("✅ Done! Click Download below and press Ctrl+Alt+F5 in Excel to refresh all 18 Pivots & 3 Slicers.")
                            except Exception as e:
                                st.error(f"Export error: {e}")

                if "pivot_workbook_bytes" in st.session_state:
                    st.download_button(
                        label=f"⬇️ Download Full Pivot Workbook — Surat Handlers ({selected_month}).xlsx",
                        data=st.session_state["pivot_workbook_bytes"],
                        file_name=f"Surat_Handlers_Pivot_Analysis_{selected_month.replace(chr(39), '')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                        key="dl_pivot_workbook",
                    )
            else:
                st.warning(
                    "Master Template not found yet. Upload your `.xlsx` file ONCE below — it will auto-sync to your Permanent Cloud DB!"
                )

            with st.expander("🔄 Upload / Replace Master Pivot Template (.xlsx)", expanded=(active_template is None)):
                tpl_upload = st.file_uploader("Upload Master Excel Template (.xlsx only)", type=["xlsx"], key="tpl_uploader")
                if tpl_upload is not None:
                    tpl_sig = f"{tpl_upload.name}:{tpl_upload.size}"
                    if st.session_state.get("last_saved_tpl_sig") != tpl_sig:
                        with st.spinner("Saving Master Template & syncing to Permanent Cloud DB..."):
                            with open(TEMPLATE_FILE, "wb") as fp:
                                fp.write(tpl_upload.getvalue())
                            st.session_state["last_saved_tpl_sig"] = tpl_sig
                            if _CLOUD_TOKEN and _CLOUD_REPO:
                                ok, msg = cloud_db_push_file(TEMPLATE_FILE)
                                if ok:
                                    st.success(f"✅ Master Template saved ({file_mb(TEMPLATE_FILE)}) & synced to Cloud DB!")
                                else:
                                    st.warning(f"Saved locally ({file_mb(TEMPLATE_FILE)}), Cloud DB sync note: {msg}")
                            else:
                                st.success(f"✅ Master Template saved ({file_mb(TEMPLATE_FILE)})!")
                        st.rerun()
# ==================== END OF PART 2 ====================
