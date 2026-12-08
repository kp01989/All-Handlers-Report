import os
import io
import re
import glob
import zipfile
import urllib.parse
import urllib.request
from xml.sax.saxutils import escape
import pandas as pd
import numpy as np
import streamlit as st
import xlsxwriter

# ==============================================================================
# PAGE CONFIG & STYLING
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
    .block-container { padding-top: 3.8rem; padding-bottom: 2rem; }
    div[data-testid="stMetricValue"] { font-size: 1.4rem; }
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
TEMPLATE_FILE = os.path.join(DATA_DIR, "master_template.xlsx")

PARQUET_SNAPSHOT_FILES = [
    "inward_outward.parquet",
    "stock.parquet",
    "revaluation.parquet",
    "weight_loss.parquet",
    "manual_expense_interest.parquet",
]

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

MASTER_IO_COLS = [
    "Stone ID", "Shape", "Weight", "Color", "Clarity", "Cut", "Polish",
    "Symmetry", "Fluo", "Rap $", "Cost Amount $", "Sale/Sold Amount $",
    "Date", "Handler", "Pcs", "Status", "Status Type", "Month",
    "Cl. Month", "Cut Group", "Size", "Out Month", "Rap Total"
]

SIZE_EDGES = [
    0.01, 0.04, 0.08, 0.15, 0.18, 0.23, 0.30, 0.35, 0.40, 0.45, 0.50, 0.60,
    0.70, 0.80, 0.90, 1.00, 1.50, 2.00, 2.50, 3.00, 3.50, 4.00, 5.00, 6.00,
    7.00, 8.00, 9.00, 10.00, float("inf")
]
SIZE_LABELS = [
    "0.01 UP", "0.04 UP", "0.08 UP", "0.15 UP", "0.18 UP", "0.23 UP", "0.30 UP",
    "0.35 UP", "0.40 UP", "0.45 UP", "0.50 UP", "0.60 UP", "0.70 UP", "0.80 UP",
    "0.90 UP", "1.00 UP", "1.50 UP", "2.00 UP", "2.50 UP", "3.00 UP", "3.50 UP",
    "4.00 UP", "5.00 UP", "6.00 UP", "7.00 UP", "8.00 UP", "9.00 UP", "10.00 UP"
]

AGE_EDGES = [0, 15, 31, 61, 91, 181, 301, 601, 901, 1201, float("inf")]
AGE_LABELS = [
    "< 15 Days", ">= 15 Days", ">=30 Days", ">=60 Days", ">=90 Days",
    ">=180 Days", ">=300 Days", ">= 500 Days", ">=1000 Days", ">1200 Days"
]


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


def save_parquet(df: pd.DataFrame, path: str):
    df_out = df.copy()
    for col in df_out.select_dtypes(include=["object", "string"]).columns:
        df_out[col] = df_out[col].astype(str).replace({"nan": "", "None": ""})
    df_out.to_parquet(path, index=False, compression="lz4")
    _cached_parquet.clear()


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

    return out[MASTER_IO_COLS]


def parse_opening_closing(file, month_label, cl_month_label, status="Opening") -> pd.DataFrame:
    df = read_excel_smart(file)
    col_map = {
        "Stone ID": ["Stone ID", "Stone #", "Stone No"],
        "Shape": ["Shape"],
        "Weight": ["Weight", "Cts", "WT", "Carat"],
        "Color": ["Color", "Colour"],
        "Clarity": ["Clarity"],
        "Cut": ["Cut"],
        "Polish": ["Polish", "Pol."],
        "Symmetry": ["Symmetry", "Sym", "Symm"],
        "Fluo": ["Fluo", "FLR Int", "Flu", "FLR"],
        "Rap $": ["Rap $", "Cost Rap $", "Cost Rap", "Live Rap"],
        "Cost Amount $": ["Cost Amount $", "Cost Amount$", "Cost Amt$"],
        "Sale/Sold Amount $": ["Sale/Sold Amount $", "Amount $", "Web Amt$"],
        "Date": ["Date", "Upload Date"],
        "Handler": ["Handler"],
    }
    std = pd.DataFrame()
    for target, candidates in col_map.items():
        found = next((c for c in candidates if c in df.columns), None)
        std[target] = df[found] if found else (0 if "$" in target or target == "Weight" else "")
    return finalize_io_dataframe(std, status, status, month_label, cl_month_label)


def parse_inward(file, month_label, cl_month_label) -> pd.DataFrame:
    df = read_excel_smart(file, preferred_sheet="Sheet")
    std = pd.DataFrame({
        "Stone ID": df.get("Stone #", df.get("Stone ID", "")),
        "Shape": df.get("Shape", ""),
        "Weight": df.get("Weight", 0),
        "Color": df.get("Color", ""),
        "Clarity": df.get("Clarity", ""),
        "Cut": df.get("Cut", ""),
        "Polish": df.get("Polish", ""),
        "Symmetry": df.get("Sym", df.get("Symmetry", "")),
        "Fluo": df.get("FLR Int", df.get("Fluo", "")),
        "Rap $": df.get("Cost Rap", df.get("LiveRap", 0)),
        "Cost Amount $": df.get("Cost Amt$", 0),
        "Sale/Sold Amount $": df.get("Web Amt$", 0),
        "Date": df.get("Upload Date", pd.NaT),
        "Handler": df.get("Handler", ""),
    })
    return finalize_io_dataframe(std, "New Inward", "Inward", month_label, cl_month_label)


def parse_purchase(file, month_label, cl_month_label) -> pd.DataFrame:
    df = read_excel_smart(file, preferred_sheet="Sheet")
    std = pd.DataFrame({
        "Stone ID": df.get("Stone ID", df.get("Stone #", "")),
        "Shape": df.get("Shape", ""),
        "Weight": df.get("Carat", df.get("Weight", 0)),
        "Color": df.get("Color", ""),
        "Clarity": df.get("Clarity", ""),
        "Cut": df.get("Cut", ""),
        "Polish": df.get("Polish", ""),
        "Symmetry": df.get("Sym", df.get("Symmetry", "")),
        "Fluo": df.get("FLR", df.get("Fluo", "")),
        "Rap $": df.get("Cost Rap", 0),
        "Cost Amount $": df.get("Cost Amt$", 0),
        "Sale/Sold Amount $": df.get("Cost Amt$", 0),
        "Date": df.get("Purch Date", pd.NaT),
        "Handler": df.get("Handler", ""),
    })
    return finalize_io_dataframe(std, "Purchase", "Inward", month_label, cl_month_label)


def parse_sales(file, month_label, cl_month_label) -> pd.DataFrame:
    df = read_excel_smart(file, preferred_sheet="Sheet")
    std = pd.DataFrame({
        "Stone ID": df.get("Stone No", df.get("Stone ID", "")),
        "Shape": df.get("Shape", ""),
        "Weight": df.get("Cts", df.get("Weight", 0)),
        "Color": df.get("Color", ""),
        "Clarity": df.get("Clarity", ""),
        "Cut": df.get("Cut", ""),
        "Polish": df.get("Polish", ""),
        "Symmetry": df.get("Symm", df.get("Symmetry", "")),
        "Fluo": df.get("Fluorescence Intensity", df.get("Fluo", "")),
        "Rap $": df.get("Live Rap", 0),
        "Cost Amount $": df.get("Cost Amount$", 0),
        "Sale/Sold Amount $": df.get("Final Net Amount$", df.get("Invoice Amount$", 0)),
        "Date": df.get("Inv Date", pd.NaT),
        "Handler": df.get("Handler", ""),
    })
    return finalize_io_dataframe(std, "Sales Invoice", "Outward", month_label, cl_month_label)


def parse_transfer(file, direction: str, month_label: str, cl_month_label: str) -> pd.DataFrame:
    df = read_excel_smart(file, preferred_sheet="Sheet")
    handler_col = "Handler To" if direction == "Transfer (+)" else "Handler From"
    status_type = "Inward" if direction == "Transfer (+)" else "Outward"

    std = pd.DataFrame({
        "Stone ID": df.get("Stone No", df.get("Stone ID", "")),
        "Shape": df.get("Shape", ""),
        "Weight": df.get("WT", df.get("Weight", 0)),
        "Color": df.get("Color", ""),
        "Clarity": df.get("Clarity", ""),
        "Cut": df.get("Cut", ""),
        "Polish": df.get("Polish", ""),
        "Symmetry": df.get("Sym", df.get("Symmetry", "")),
        "Fluo": df.get("FLR Int", df.get("Fluo", "")),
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
    df = read_excel_smart(file)
    df.columns = [str(c).strip() for c in df.columns]

    id_col = next((c for c in ["Stone ID", "Stone #", "Stone No"] if c in df.columns), None)
    if id_col:
        s = df[id_col].astype(str).str.strip().str.upper()
        mask = ~s.isin(["", "NAN", "NONE", "TOTAL", "GRAND TOTAL"])
        df = df[mask].copy()
        df[id_col] = s[mask]

    wt_col = next((c for c in ["Weight", "Cts", "WT", "Carat"] if c in df.columns), None)
    if wt_col:
        df[wt_col] = clean_numeric(df[wt_col])
        if "Size" not in df.columns:
            df["Size"] = assign_size_group(df[wt_col])

    if "Cut" in df.columns and "Polish" in df.columns and "Symmetry" in df.columns and "Cut Group" not in df.columns:
        df["Cut Group"] = assign_cut_group(df)

    age_col = next((c for c in ["Age", "Stone Age", "Days"] if c in df.columns), None)
    if age_col and "Age Group" not in df.columns:
        df["Age Group"] = assign_age_group(df[age_col])

    df["Stones"] = 1
    df["Month"] = month_label
    return df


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
# MULTI-MONTH LEDGER & GOODS IN-OUT SUMMARY ENGINE (WITH FULL LIVE FORMULAS)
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
    cl_wt_map = {}

    if not cl_explicit.empty and "Handler" in cl_explicit.columns:
        exp_amt_map = cl_explicit.groupby("Handler")["Cost Amount $"].sum().to_dict()
        exp_wt_map = cl_explicit.groupby("Handler")["Weight"].sum().to_dict()
        for h, v in exp_amt_map.items():
            if float(v) != 0.0:
                cl_cost_map[h] = float(v)
        for h, v in exp_wt_map.items():
            if float(v) != 0.0:
                cl_wt_map[h] = float(v)

    if df_stock is not None and not df_stock.empty and "Handler" in df_stock.columns:
        stk_m = df_stock[df_stock["Month"] == month_label] if "Month" in df_stock.columns else df_stock
        if not stk_m.empty:
            amt_c = next((c for c in ["Cost Amount $", "Cost Amount$", "Cost Amt$", "Amount $"] if c in stk_m.columns), None)
            wt_c = next((c for c in ["Weight", "Cts", "WT", "Carat"] if c in stk_m.columns), None)
            if amt_c:
                stk_amt_map = stk_m.groupby("Handler")[amt_c].apply(lambda s: clean_numeric(s).sum()).to_dict()
                for h, v in stk_amt_map.items():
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
    ordered_months = [m for m in MONTHS_LIST if m in present_months] + [m for m in present_months if m not in MONTHS_LIST]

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
    def f_int(v): return f"{v:,.0f}" if v != 0 else "0"
    def f_wt(v): return f"{v:,.2f}"
    def f_cur(v): return f"$ {v:,.2f}" if abs(v) > 0.004 else "$ -"
    def f_rate(v): return f"$ {v:,.2f}" if abs(v) > 0.004 else ""
    def f_pct(v): return f"{v:,.2f}%"

    css = """
    <style>
    .ledger-outer {
        width: 100%;
        border: 1px solid #333;
        border-radius: 6px;
        overflow: hidden;
        background: #ffffff;
        margin-bottom: 18px;
    }
    .ledger-wrap {
        width: 100%;
        overflow-x: auto;
        background: #ffffff;
    }
    table.xl-ledger {
        border-collapse: collapse;
        font-family: 'Century Gothic', Arial, sans-serif;
        font-size: 12px;
        width: max-content;
        color: #111;
    }
    table.xl-ledger th, table.xl-ledger td {
        border: 1px solid #999;
        padding: 4px 8px;
        text-align: right;
        white-space: nowrap;
    }
    table.xl-ledger th { text-align: center; font-weight: 700; }
    table.xl-ledger td.col-h, table.xl-ledger th.col-h {
        position: sticky;
        left: 0;
        z-index: 3;
        text-align: left;
        font-weight: 700;
        background: #ffffff;
        color: #1f4e78;
        border-right: 2px solid #444;
    }
    table.xl-ledger th.col-h { background: #d9e1f2; color: #000; z-index: 4; }
    .banner-row {
        background: linear-gradient(90deg, #4472c4, #5b9bd5);
        color: #fff;
        font-size: 16px;
        font-weight: 700;
        text-align: center;
        padding: 6px;
    }
    .g-blue   { background: #ddebf7; color: #1f4e78; }
    .g-blue2  { background: #5b9bd5; color: #000; }
    .g-peach  { background: #f8cbad; color: #9c0006; }
    .g-peach2 { background: #f4b084; color: #000; }
    .g-lblue  { background: #d9e1f2; color: #1f4e78; }
    .g-steel  { background: #8ea9db; color: #000; }
    .g-green  { background: #a9d08e; color: #000; }
    .g-lgreen { background: #c6e0b4; color: #000; }
    .c-blue   { background: #eff5fb; color: #1f4e78; }
    .c-peach  { background: #fdf2eb; color: #9c0006; }
    .c-steel  { background: #e8eef8; color: #1f4e78; }
    .c-green  { background: #edf6e8; color: #000; }
    .pl-pos   { background: #00b050 !important; color: #fff !important; font-weight: 700; }
    .pl-neg   { background: #ff0000 !important; color: #fff !important; font-weight: 700; }
    tr.tot-row td { font-weight: 700; border-top: 2px solid #000; border-bottom: 2px solid #000; }
    tr.tot-row td.col-h { background: #5b9bd5; color: #000; }
    tr.tot-row td.c-blue { background: #5b9bd5; color: #000; }
    tr.tot-row td.c-peach { background: #f4b084; color: #9c0006; }
    tr.tot-row td.c-steel { background: #8ea9db; color: #000; }
    tr.tot-row td.c-green { background: #a9d08e; color: #000; }
    </style>
    """

    html = [css, '<div class="ledger-outer">']
    if banner_text:
        html.append(f'<div class="banner-row">{banner_text}</div>')
    html.append('<div class="ledger-wrap"><table class="xl-ledger"><thead>')
    html.append(
        '<tr>'
        '<th class="col-h" rowspan="1"></th>'
        '<th class="g-blue" colspan="4">Opening</th>'
        '<th class="g-blue" colspan="4">Purchase</th>'
        '<th class="g-blue" colspan="4">New Inward</th>'
        '<th class="g-blue" colspan="4">Transfer (+)</th>'
        '<th class="g-peach" colspan="4">Sales Invoice</th>'
        '<th class="g-peach" colspan="4">Transfer (-)</th>'
        '<th class="g-peach" colspan="1">Weight Loss (-)</th>'
        '<th class="g-lblue" colspan="1">Expense (+)</th>'
        '<th class="g-lblue" colspan="1">Interest (+)</th>'
        '<th class="g-peach" colspan="1">Stock Revaluation (+/-)</th>'
        '<th class="g-steel" colspan="4">Closing (Effective)</th>'
        '<th class="g-green" colspan="2">Closing (Current)</th>'
        '<th class="g-green" colspan="2">Actual P/L</th>'
        '<th class="g-lgreen" colspan="1">Sale %</th>'
        '</tr>'
    )
    html.append(
        '<tr>'
        f'<th class="col-h">{block_title}</th>'
        + ('<th class="g-blue2">Pcs</th><th class="g-blue2">Weight</th><th class="g-blue2">$/Cts</th><th class="g-blue2">Amount $</th>' * 4)
        + ('<th class="g-peach2">Pcs</th><th class="g-peach2">Weight</th><th class="g-peach2">$/Cts</th><th class="g-peach2">Amount $</th>' * 2)
        + '<th class="g-peach2">Cts</th>'
        + '<th class="g-blue2">Amount $</th>'
        + '<th class="g-blue2">Amount $</th>'
        + '<th class="g-peach2">Amount $</th>'
        + '<th class="g-steel">Pcs</th><th class="g-steel">Weight</th><th class="g-steel">$/Cts</th><th class="g-steel">Amount $</th>'
        + '<th class="g-green">$/Cts</th><th class="g-green">Amount $</th>'
        + '<th class="g-green">P/L Amount $</th><th class="g-green">P/L %</th>'
        + '<th class="g-lgreen">Sale %</th>'
        + '</tr></thead><tbody>'
    )

    for _, r in df_led.iterrows():
        is_tot = r["Handler"] == "Total"
        tr_cls = ' class="tot-row"' if is_tot else ""
        pl_cls = "pl-pos" if r["pl_pct"] > 0 else ("pl-neg" if r["pl_pct"] < 0 else "c-green")

        html.append(
            f"<tr{tr_cls}>"
            f'<td class="col-h">{r["Handler"]}</td>'
            f'<td class="c-blue">{f_int(r["op_p"])}</td><td class="c-blue">{f_wt(r["op_w"])}</td><td class="c-blue">{f_rate(r["op_r"])}</td><td class="c-blue">{f_cur(r["op_a"])}</td>'
            f'<td class="c-blue">{f_int(r["pu_p"])}</td><td class="c-blue">{f_wt(r["pu_w"])}</td><td class="c-blue">{f_rate(r["pu_r"])}</td><td class="c-blue">{f_cur(r["pu_a"])}</td>'
            f'<td class="c-blue">{f_int(r["in_p"])}</td><td class="c-blue">{f_wt(r["in_w"])}</td><td class="c-blue">{f_rate(r["in_r"])}</td><td class="c-blue">{f_cur(r["in_a"])}</td>'
            f'<td class="c-blue">{f_int(r["tp_p"])}</td><td class="c-blue">{f_wt(r["tp_w"])}</td><td class="c-blue">{f_rate(r["tp_r"])}</td><td class="c-blue">{f_cur(r["tp_a"])}</td>'
            f'<td class="c-peach">{f_int(r["sa_p"])}</td><td class="c-peach">{f_wt(r["sa_w"])}</td><td class="c-peach">{f_rate(r["sa_r"])}</td><td class="c-peach">{f_cur(r["sa_a"])}</td>'
            f'<td class="c-peach">{f_int(r["tm_p"])}</td><td class="c-peach">{f_wt(r["tm_w"])}</td><td class="c-peach">{f_rate(r["tm_r"])}</td><td class="c-peach">{f_cur(r["tm_a"])}</td>'
            f'<td class="c-peach">{f_wt(r["wl_w"])}</td>'
            f'<td class="c-blue">{f_cur(r["exp_a"])}</td>'
            f'<td class="c-blue">{f_cur(r["int_a"])}</td>'
            f'<td class="c-peach">{f_cur(r["rev_a"])}</td>'
            f'<td class="c-steel">{f_int(r["ce_p"])}</td><td class="c-steel">{f_wt(r["ce_w"])}</td><td class="c-steel">{f_rate(r["ce_r"])}</td><td class="c-steel">{f_cur(r["ce_a"])}</td>'
            f'<td class="c-green">{f_rate(r["cc_r"])}</td><td class="c-green">{f_cur(r["cc_a"])}</td>'
            f'<td class="c-green">{f_cur(r["pl_a"])}</td><td class="{pl_cls}">{f_pct(r["pl_pct"])}</td>'
            f'<td class="c-green">{f_pct(r["sale_pct"])}</td>'
            "</tr>"
        )

    html.append("</tbody></table></div></div>")
    return "".join(html)


def _write_ledger_sheet_with_formulas(
    wb,
    sheet_name: str,
    banner_title: str,
    ordered_months: list,
    per_month_dfs: dict,
    handlers_order: list,
    summary_only: bool = False,
):
    """Writes a full 38-column Ledger-style worksheet with 100% live Excel formulas."""
    ws = wb.add_worksheet(sheet_name)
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

    f_banner = wb.add_format({**base_font, "font_size": 14, "bold": True, "font_color": "#FFFFFF", "bg_color": "#4472C4", "align": "center", "valign": "vcenter"})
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

    f_th = mk_fmt("#5B9BD5", "#000000", True, "left", None, 2, 2)
    f_tb_i, f_tb_w, f_tb_c = mk_fmt("#5B9BD5", "#000000", True, "right", NF_INT, 2, 2), mk_fmt("#5B9BD5", "#000000", True, "right", NF_WT, 2, 2), mk_fmt("#5B9BD5", "#000000", True, "right", NF_CUR, 2, 2)
    f_tp_i, f_tp_w, f_tp_c = mk_fmt("#F4B084", "#9C0006", True, "right", NF_INT, 2, 2), mk_fmt("#F4B084", "#9C0006", True, "right", NF_WT, 2, 2), mk_fmt("#F4B084", "#9C0006", True, "right", NF_CUR, 2, 2)
    f_ts_i, f_ts_w, f_ts_c = mk_fmt("#8EA9DB", "#000000", True, "right", NF_INT, 2, 2), mk_fmt("#8EA9DB", "#000000", True, "right", NF_WT, 2, 2), mk_fmt("#8EA9DB", "#000000", True, "right", NF_CUR, 2, 2)
    f_tg_c, f_tg_p = mk_fmt("#A9D08E", "#000000", True, "right", NF_CUR, 2, 2), mk_fmt("#A9D08E", "#000000", True, "right", NF_PCT, 2, 2)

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
        ws.set_row(tot_i, 21)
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
    ws.merge_range(1, 0, 1, 37, banner_title, f_banner)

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

    if not summary_only:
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


def generate_multi_month_ledger_excel(
    ordered_months: list,
    per_month_dfs: dict,
    handlers_order: list,
) -> bytes:
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    _write_ledger_sheet_with_formulas(
        wb,
        sheet_name="Ledger",
        banner_title=f"Ledger Updated till {ordered_months[-1]}",
        ordered_months=ordered_months,
        per_month_dfs=per_month_dfs,
        handlers_order=handlers_order,
        summary_only=False,
    )
    wb.close()
    return output.getvalue()


def generate_goods_inout_summary_excel(
    ordered_months: list,
    per_month_dfs: dict,
    handlers_order: list,
) -> bytes:
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    _write_ledger_sheet_with_formulas(
        wb,
        sheet_name="Goods In-Out Summary",
        banner_title=f"Goods In-Out Summary — {ordered_months[-1]}",
        ordered_months=ordered_months,
        per_month_dfs=per_month_dfs,
        handlers_order=handlers_order,
        summary_only=True,
    )
    wb.close()
    return output.getvalue()


# ==============================================================================
# MASTER EXCEL TEMPLATE INJECTOR (PRESERVES ALL 18 PIVOTS & 3 SLICERS)
# ==============================================================================
def _col_letter(n: int) -> str:
    res = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _to_excel_serial(val):
    dt = pd.to_datetime(val, errors="coerce")
    if pd.isna(dt):
        return None
    return (dt - pd.Timestamp("1899-12-30")).days


def _build_sheet_xml_with_data(orig_sheet_xml: str, df: pd.DataFrame, date_cols: set):
    m_r1 = re.search(r'<row[^>]*r="1"[^>]*>.*?</row>', orig_sheet_xml, flags=re.DOTALL)
    row1_xml = m_r1.group(0) if m_r1 else ""

    m_r2 = re.search(r'<row[^>]*r="2"[^>]*>.*?</row>', orig_sheet_xml, flags=re.DOTALL)
    col_styles = {}
    if m_r2:
        for c_tag in re.finditer(r'<c\s+r="([A-Z]+)2"[^>]*?s="(\d+)"', m_r2.group(0)):
            col_styles[c_tag.group(1)] = c_tag.group(2)

    ncols = len(df.columns)
    col_letters = [_col_letter(i + 1) for i in range(ncols)]
    col_names = list(df.columns)
    spans = f"1:{ncols}"

    rows_xml = [row1_xml]
    values_matrix = df.values.tolist()

    for r_offset, row_vals in enumerate(values_matrix):
        r_num = r_offset + 2
        cells = []
        for c_idx, val in enumerate(row_vals):
            cl = col_letters[c_idx]
            st_id = col_styles.get(cl, "")
            s_attr = f' s="{st_id}"' if st_id else ""
            cname = col_names[c_idx]

            if val is None or (isinstance(val, float) and np.isnan(val)) or str(val) in ("", "NaT", "nan", "None"):
                cells.append(f'<c r="{cl}{r_num}"{s_attr}/>')
            elif cname in date_cols:
                serial = _to_excel_serial(val)
                if serial is not None:
                    cells.append(f'<c r="{cl}{r_num}"{s_attr}><v>{serial}</v></c>')
                else:
                    cells.append(f'<c r="{cl}{r_num}"{s_attr} t="inlineStr"><is><t>{escape(str(val))}</t></is></c>')
            elif isinstance(val, (int, float, np.integer, np.floating)):
                cells.append(f'<c r="{cl}{r_num}"{s_attr}><v>{val}</v></c>')
            else:
                cells.append(f'<c r="{cl}{r_num}"{s_attr} t="inlineStr"><is><t>{escape(str(val))}</t></is></c>')

        rows_xml.append(f'<row r="{r_num}" spans="{spans}">{"".join(cells)}</row>')

    last_row = max(2, len(values_matrix) + 1)
    new_sheet_data = f"<sheetData>{''.join(rows_xml)}</sheetData>"

    updated_xml = re.sub(r"<sheetData>.*?</sheetData>", lambda _: new_sheet_data, orig_sheet_xml, flags=re.DOTALL)
    last_col_ltr = col_letters[-1]
    updated_xml = re.sub(
        r'<dimension\s+ref="[^"]*"\s*/>',
        f'<dimension ref="A1:{last_col_ltr}{last_row}"/>',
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


def inject_into_master_template(
    template_path: str,
    df_io: pd.DataFrame,
    df_stock: pd.DataFrame,
    df_reval: pd.DataFrame,
    df_wl: pd.DataFrame,
) -> bytes:
    out_buf = io.BytesIO()
    io_aligned = df_io[MASTER_IO_COLS].copy() if not df_io.empty else pd.DataFrame()

    reval_cols_26 = [
        "Month", "Revaluation Date", "Handler", "Stone ID", "Dia. Cts",
        "Cost Rap$", "Cost Disc%", "Cost $/Cts", "Cost Amount$",
        "New Cost Rap$", "New Cost Disc%", "New Cost $/Cts", "New Cost Amount$",
        "PL Amount$", "PL Percentage", "Stone Age", "Interest Free Days",
        "Colour", "Clarity", "Size Group", "Shape Group", "Shape", "Cut",
        "Cut_G", "Fluo", "Size"
    ]
    reval_aligned = pd.DataFrame()
    if not df_reval.empty:
        reval_aligned = df_reval.copy()
        if "Column1" in reval_aligned.columns and "Revaluation Date" not in reval_aligned.columns:
            reval_aligned["Revaluation Date"] = reval_aligned["Column1"]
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
        "Handler", "Month"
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

        if not df_stock.empty and "xl/worksheets/sheet2.xml" in zin.namelist():
            stk_date_cols = {c for c in df_stock.columns if "date" in c.lower()}
            xml_new, lr = _build_sheet_xml_with_data(
                zin.read("xl/worksheets/sheet2.xml").decode("utf-8"),
                df_stock,
                date_cols=stk_date_cols,
            )
            sheet_replacements["xl/worksheets/sheet2.xml"] = xml_new.encode("utf-8")
            table_updates["xl/tables/table1.xml"] = (_col_letter(len(df_stock.columns)), lr)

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
                date_cols={"Revaluation Date"},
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
# SIDEBAR — GLOBAL MONTH & STORAGE STATUS
# ==============================================================================
st.sidebar.title("💎 Surat Handlers Platform")
st.sidebar.caption("Fast Auto-Merge & Pivot Export Engine")

selected_month = st.sidebar.selectbox("Select Active Month", MONTHS_LIST, index=0)
cl_month_default = "Nov'2025-26" if selected_month == "Nov'2026-27" else MONTHS_LIST[max(0, MONTHS_LIST.index(selected_month) - 1)]
selected_cl_month = st.sidebar.text_input("Closing / Prev Month (Cl. Month)", value=cl_month_default)

replace_mode = st.sidebar.checkbox(
    "Replace existing data for selected Month & Status",
    value=True,
    help="Prevents duplicates if you re-upload a corrected file for the same month.",
)

st.sidebar.divider()
st.sidebar.subheader("📦 Parquet Storage Status")

df_io_master = load_parquet(IO_FILE)
df_stock_master = load_parquet(STOCK_FILE)
df_reval_master = load_parquet(REVAL_FILE)
df_wl_master = load_parquet(WL_FILE)
df_manual_master = load_parquet(MANUAL_FILE)

st.sidebar.write(f"**Inward/Outward:** {len(df_io_master):,} rows ({file_mb(IO_FILE)})")
st.sidebar.write(f"**Current Stock:** {len(df_stock_master):,} rows ({file_mb(STOCK_FILE)})")
st.sidebar.write(f"**Revaluation:** {len(df_reval_master):,} rows ({file_mb(REVAL_FILE)})")
st.sidebar.write(f"**Weight Loss:** {len(df_wl_master):,} rows ({file_mb(WL_FILE)})")
st.sidebar.write(f"**Expense/Interest:** {len(df_manual_master):,} rows")

active_tpl = find_master_template()
st.sidebar.divider()
if active_tpl:
    st.sidebar.success(f"📑 Pivot Template: Auto-Detected ({file_mb(active_tpl)})")
else:
    st.sidebar.warning("📑 Pivot Template: Not found (Upload in Tab 5 or GitHub)")

# ==============================================================================
# MAIN TABS (5 TABS)
# ==============================================================================
tab_upload, tab_manual, tab_audit, tab_ledger, tab_reports = st.tabs([
    "📤 Monthly Upload & Auto-Merge",
    "✍️ Expense & Interest (Manual)",
    "🔍 Master Data & Audit",
    "📊 Quick Ledger Preview",
    "📊 Reports & Pivot Export",
])

# ------------------------------------------------------------------------------
# TAB 1: MONTHLY UPLOAD & AUTO-MERGE (PERSISTENT ATTACHMENTS ON REFRESH)
# ------------------------------------------------------------------------------
with tab_upload:
    st.subheader(f"Upload Monthly Raw Files — {selected_month}")
    st.info(
        "Attached files stay remembered even if you refresh the page. "
        "Closing Stock auto-fills 'Closing (Current)' & 'Actual P/L', and Current Stock updates the Stock Summary Pivots."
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
        "10. Current Stock (For Stock Summary Pivots & Slicers)",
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
        ("Opening Stock", f_opening),
        ("Closing Stock", f_closing),
        ("New Inward", f_inward),
        ("Sales Invoice", f_sales),
        ("Transfer (+)", f_trn_plus),
        ("Transfer (-)", f_trn_minus),
        ("Purchase", f_purchase),
        ("Revaluation", f_reval),
        ("Weight Loss", f_wl),
        ("Current Stock", f_curr_stock),
    ]:
        if flist:
            attached_summary.append(f"**{lbl}:** {', '.join(x['name'] for x in flist)}")

    if attached_summary:
        st.caption("📎 **Currently Attached (Survives Page Refresh):** " + " | ".join(attached_summary))

    b_col1, b_col2 = st.columns([4, 1])
    with b_col1:
        process_clicked = st.button("🚀 Fast Process & Merge Attached Files", type="primary", use_container_width=True, key="btn_process_merge")
    with b_col2:
        if st.button("🗑️ Clear Attached", use_container_width=True, key="btn_clear_attached"):
            clear_persistent_uploads()
            st.rerun()

    if process_clicked:
        new_io_frames = []
        logs = []

        with st.spinner("Fast parsing and merging files..."):
            try:
                for f in f_opening:
                    df_p = parse_opening_closing(f, selected_month, selected_cl_month, status="Opening")
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Opening Stock ({f['name']}): {len(df_p):,} rows")

                for f in f_closing:
                    df_p = parse_opening_closing(f, selected_month, selected_month, status="Closing")
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Closing Stock ({f['name']}): {len(df_p):,} rows")

                for f in f_inward:
                    df_p = parse_inward(f, selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ New Inward ({f['name']}): {len(df_p):,} rows")

                for f in f_sales:
                    df_p = parse_sales(f, selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Sales Invoice ({f['name']}): {len(df_p):,} rows")

                for f in f_trn_plus:
                    df_p = parse_transfer(f, "Transfer (+)", selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Transfer (+) ({f['name']}): {len(df_p):,} rows")

                for f in f_trn_minus:
                    df_p = parse_transfer(f, "Transfer (-)", selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Transfer (-) ({f['name']}): {len(df_p):,} rows")

                for f in f_purchase:
                    df_p = parse_purchase(f, selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Purchase ({f['name']}): {len(df_p):,} rows")

                if new_io_frames:
                    merged_batch = pd.concat(new_io_frames, ignore_index=True)
                    df_io_master = upsert_master(
                        df_io_master, merged_batch, keys=["Month", "Status"], replace_matching=replace_mode
                    )
                    save_parquet(df_io_master, IO_FILE)

                if f_curr_stock:
                    stk_frames = [parse_current_stock(f, selected_month) for f in f_curr_stock]
                    df_stock_master = pd.concat(stk_frames, ignore_index=True)
                    save_parquet(df_stock_master, STOCK_FILE)
                    logs.append(f"✅ Current Stock (Stock Summary): {len(df_stock_master):,} rows updated")

                if f_reval:
                    reval_frames = [parse_revaluation(f, selected_month) for f in f_reval]
                    reval_batch = pd.concat(reval_frames, ignore_index=True)
                    df_reval_master = upsert_master(
                        df_reval_master, reval_batch, keys=["Month"], replace_matching=replace_mode
                    )
                    save_parquet(df_reval_master, REVAL_FILE)
                    logs.append(f"✅ Revaluation: {len(reval_batch):,} rows merged")

                if f_wl:
                    wl_frames = [parse_weight_loss(f, selected_month, df_io_master) for f in f_wl]
                    wl_batch = pd.concat(wl_frames, ignore_index=True)
                    df_wl_master = upsert_master(
                        df_wl_master, wl_batch, keys=["Month"], replace_matching=replace_mode
                    )
                    save_parquet(df_wl_master, WL_FILE)
                    logs.append(f"✅ Weight Loss: {len(wl_batch):,} rows merged")

                if logs:
                    for line in logs:
                        st.success(line)
                else:
                    st.warning("Please attach at least one file before clicking Process.")
            except Exception as e:
                st.error(f"Error while processing files: {e}")

# ------------------------------------------------------------------------------
# TAB 2: MANUAL EXPENSE & INTEREST ENTRY
# ------------------------------------------------------------------------------
with tab_manual:
    st.subheader(f"Manual Expense & Interest Entry — {selected_month}")

    known_handlers = set(DEFAULT_HANDLERS)
    if not df_io_master.empty and "Handler" in df_io_master.columns:
        known_handlers.update(h for h in df_io_master["Handler"].unique() if str(h).strip())
    handlers_sorted = sorted(known_handlers)

    if not df_manual_master.empty:
        existing_m = df_manual_master[df_manual_master["Month"] == selected_month]
    else:
        existing_m = pd.DataFrame(columns=["Month", "Handler", "Expense ($)", "Interest ($)"])

    edit_df = pd.DataFrame({"Handler": handlers_sorted})
    edit_df = edit_df.merge(
        existing_m[["Handler", "Expense ($)", "Interest ($)"]],
        on="Handler",
        how="left",
    )
    edit_df["Expense ($)"] = edit_df["Expense ($)"].fillna(0.0)
    edit_df["Interest ($)"] = edit_df["Interest ($)"].fillna(0.0)

    edited = st.data_editor(
        edit_df,
        use_container_width=True,
        hide_index=True,
        disabled=["Handler"],
        column_config={
            "Expense ($)": st.column_config.NumberColumn("Expense ($)", format="$%.2f", step=10.0),
            "Interest ($)": st.column_config.NumberColumn("Interest ($)", format="$%.2f", step=10.0),
        },
    )

    if st.button("💾 Save Expense & Interest", type="primary", key="btn_save_manual"):
        edited["Month"] = selected_month
        save_batch = edited[["Month", "Handler", "Expense ($)", "Interest ($)"]]
        df_manual_master = upsert_master(
            df_manual_master, save_batch, keys=["Month", "Handler"], replace_matching=True
        )
        save_parquet(df_manual_master, MANUAL_FILE)
        st.success(f"Saved Expense & Interest for {selected_month}!")

# ------------------------------------------------------------------------------
# TAB 3: MASTER DATA, AUDIT & 1-CLICK SNAPSHOT BACKUP / RESTORE
# ------------------------------------------------------------------------------
with tab_audit:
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

        st.markdown("**Breakdown by Month & Status:**")
        summary_tbl = (
            df_io_master.groupby(["Month", "Status", "Status Type"], as_index=False)
            .agg(
                Pcs=("Pcs", "sum"),
                Weight=("Weight", "sum"),
                Cost_Amt=("Cost Amount $", "sum"),
                Sold_Amt=("Sale/Sold Amount $", "sum"),
            )
        )
        summary_tbl["__m_ord"] = summary_tbl["Month"].apply(
            lambda m: MONTHS_LIST.index(m) if m in MONTHS_LIST else 999
        )
        summary_tbl["__s_ord"] = summary_tbl["Status"].apply(
            lambda s: STATUS_ORDER.index(s) if s in STATUS_ORDER else 999
        )
        summary_tbl = (
            summary_tbl.sort_values(["__m_ord", "__s_ord", "Status"])
            .drop(columns=["__m_ord", "__s_ord"])
            .reset_index(drop=True)
        )
        st.dataframe(summary_tbl, use_container_width=True, hide_index=True)

        csv_bytes = df_io_master.to_csv(index=False).encode("utf-8")
        st.download_button(
            "⬇️ Download Merged Inward & Outward Master (CSV)",
            data=csv_bytes,
            file_name=f"Master_Inward_Outward_{selected_month.replace(chr(39), '')}.csv",
            mime="text/csv",
            key="dl_master_csv",
        )

    st.divider()
    st.subheader("💾 Merged Data Snapshot Backup & Restore (For Reboot Recovery)")
    st.caption(
        "Download a single .zip containing all merged .parquet files after monthly processing, "
        "and upload it here after any app reboot to restore all tables in one click."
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
        snap_up = st.file_uploader(
            "♻️ Restore Merged Data Snapshot (.zip)",
            type=["zip"],
            key="up_parquet_snapshot_zip",
        )
        if snap_up is not None:
            snap_sig = f"{snap_up.name}:{snap_up.size}"
            if st.session_state.get("last_restored_snap") != snap_sig:
                restored_files = restore_parquet_snapshot_zip(snap_up.getvalue())
                st.session_state["last_restored_snap"] = snap_sig
                if restored_files:
                    st.success(f"✅ Restored: {', '.join(restored_files)}")
                    st.rerun()
                else:
                    st.warning("No .parquet files found inside the uploaded .zip.")

# ------------------------------------------------------------------------------
# TAB 4: DITTO MULTI-MONTH EXCEL LEDGER VIEW & FORMULA EXPORT
# ------------------------------------------------------------------------------
with tab_ledger:
    if df_io_master.empty:
        st.info("Upload monthly files to generate the Ledger automatically.")
    else:
        present_h = [h for h in df_io_master["Handler"].unique() if str(h).strip()]
        ordered_h = [h for h in DEFAULT_HANDLERS if h in present_h] + [h for h in sorted(present_h) if h not in DEFAULT_HANDLERS]

        ordered_months, per_month_dfs, df_all_handlers, df_all_months = build_all_months_ledgers(
            df_io_master, df_reval_master, df_wl_master, df_manual_master,
            ordered_h, df_stock=df_stock_master
        )

        for idx, m in enumerate(ordered_months):
            banner = f"Ledger Updated till {ordered_months[-1]}" if idx == 0 else None
            st.markdown(render_excel_ledger_html(per_month_dfs[m], m, banner_text=banner), unsafe_allow_html=True)

        if len(ordered_months) > 1:
            st.markdown(render_excel_ledger_html(df_all_handlers, "All Handlers"), unsafe_allow_html=True)
            st.markdown(render_excel_ledger_html(df_all_months, "All Months"), unsafe_allow_html=True)

        st.caption("Tip: Scroll horizontally on any table to view Closing (Effective), Closing (Current), Actual P/L, and Sale %.")

        excel_bytes = generate_multi_month_ledger_excel(ordered_months, per_month_dfs, ordered_h)
        st.download_button(
            label=f"⬇️ Download Complete Multi-Month Ledger ({', '.join(ordered_months)}).xlsx (Live Formulas)",
            data=excel_bytes,
            file_name=f"Ledger_Updated_till_{ordered_months[-1].replace(chr(39), '')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            key="dl_ledger_xlsx",
        )

# ------------------------------------------------------------------------------
# TAB 5: REPORTS & PIVOT EXPORT (DITTO LEDGER-STYLE GOODS IN-OUT + FORMULAS)
# ------------------------------------------------------------------------------
with tab_reports:
    st.subheader("📊 Reports & Pivot Workbook Export")

    sub_io, sub_stk, sub_rev, sub_sold, sub_wb = st.tabs([
        "🔄 Goods In-Out Summary",
        "💎 Stock Summary",
        "📉 Revaluation & WL",
        "💵 Sold / Outward",
        "📥 Full Pivot Workbook & Formula Export",
    ])

    present_h = [h for h in df_io_master["Handler"].unique() if str(h).strip()] if (not df_io_master.empty and "Handler" in df_io_master.columns) else []
    ordered_h = [h for h in DEFAULT_HANDLERS if h in present_h] + [h for h in sorted(present_h) if h not in DEFAULT_HANDLERS]

    has_ledger_data = not df_io_master.empty
    if has_ledger_data:
        ordered_months, per_month_dfs, df_all_handlers, df_all_months = build_all_months_ledgers(
            df_io_master, df_reval_master, df_wl_master, df_manual_master,
            ordered_h, df_stock=df_stock_master
        )

    # --- SUB-TAB 1: GOODS IN-OUT SUMMARY (DITTO LEDGER FORMAT + LIVE FORMULA XLSX) ---
    with sub_io:
        if not has_ledger_data:
            st.info("No Inward/Outward data available yet.")
        else:
            st.markdown(
                render_excel_ledger_html(
                    df_all_months,
                    block_title="All Months",
                    banner_text=f"Goods In-Out Summary — {ordered_months[-1]}",
                ),
                unsafe_allow_html=True,
            )
            gio_xlsx = generate_goods_inout_summary_excel(ordered_months, per_month_dfs, ordered_h)
            st.download_button(
                label="⬇️ Download Goods In-Out Summary (.xlsx with Live Formulas)",
                data=gio_xlsx,
                file_name=f"Goods_In_Out_Summary_{ordered_months[-1].replace(chr(39), '')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                key="dl_gio_xlsx_formulas",
            )

    # --- SUB-TAB 2: STOCK SUMMARY ---
    with sub_stk:
        if df_stock_master.empty:
            st.info("Upload Current Stock in Tab 1 (Box #10) to view Stock Summary.")
        else:
            stk_view = df_stock_master.copy()
            if "Month" in stk_view.columns:
                m_opts = ["All Months"] + sorted(stk_view["Month"].dropna().astype(str).unique().tolist())
                m_pick = st.selectbox("Filter Stock by Month", m_opts, key="stk_sum_month")
                if m_pick != "All Months":
                    stk_view = stk_view[stk_view["Month"].astype(str) == m_pick]

            wt_c = next((c for c in ["Weight", "Cts", "WT", "Carat"] if c in stk_view.columns), None)
            amt_c = next((c for c in ["Cost Amount $", "Cost Amount$", "Cost Amt$", "Amount $"] if c in stk_view.columns), None)

            if "Handler" in stk_view.columns and wt_c and amt_c:
                stk_view[wt_c] = clean_numeric(stk_view[wt_c])
                stk_view[amt_c] = clean_numeric(stk_view[amt_c])
                grp_stk = (
                    stk_view.groupby("Handler", as_index=False)
                    .agg(Pcs=("Stones", "sum"), Weight=(wt_c, "sum"), Cost_Amt=(amt_c, "sum"))
                )
                grp_stk["Avg_$/Cts"] = np.where(grp_stk["Weight"] > 0, grp_stk["Cost_Amt"] / grp_stk["Weight"], 0.0)
                st.dataframe(grp_stk, use_container_width=True, hide_index=True)
                st.download_button(
                    "⬇️ Download Stock Summary (CSV)",
                    data=grp_stk.to_csv(index=False).encode("utf-8"),
                    file_name="Stock_Summary_By_Handler.csv",
                    mime="text/csv",
                    key="dl_stk_sum_csv",
                )
            else:
                st.dataframe(stk_view.head(200), use_container_width=True, hide_index=True)

    # --- SUB-TAB 3: REVALUATION & WEIGHT LOSS ---
    with sub_rev:
        r_col1, r_col2 = st.columns(2)
        with r_col1:
            st.markdown("**Revaluation Summary (By Month & Handler)**")
            if df_reval_master.empty:
                st.info("No Revaluation data merged yet.")
            else:
                rev_v = df_reval_master.copy()
                pl_col = "PL Amount$" if "PL Amount$" in rev_v.columns else None
                if pl_col and "Handler" in rev_v.columns:
                    rev_v[pl_col] = clean_numeric(rev_v[pl_col])
                    grp_cols = ["Month", "Handler"] if "Month" in rev_v.columns else ["Handler"]
                    r_tbl = rev_v.groupby(grp_cols, as_index=False).agg(Rows=(pl_col, "count"), PL_Amount=(pl_col, "sum"))
                    st.dataframe(r_tbl, use_container_width=True, hide_index=True)
                else:
                    st.dataframe(rev_v.head(100), use_container_width=True, hide_index=True)

        with r_col2:
            st.markdown("**Weight Loss Summary (By Month & Handler)**")
            if df_wl_master.empty:
                st.info("No Weight Loss data merged yet.")
            else:
                wl_v = df_wl_master.copy()
                loss_col = "Loss Cts." if "Loss Cts." in wl_v.columns else None
                if loss_col and "Handler" in wl_v.columns:
                    wl_v[loss_col] = clean_numeric(wl_v[loss_col])
                    grp_cols = ["Month", "Handler"] if "Month" in wl_v.columns else ["Handler"]
                    w_tbl = wl_v.groupby(grp_cols, as_index=False).agg(Stones=(loss_col, "count"), Loss_Cts=(loss_col, "sum"))
                    st.dataframe(w_tbl, use_container_width=True, hide_index=True)
                else:
                    st.dataframe(wl_v.head(100), use_container_width=True, hide_index=True)

    # --- SUB-TAB 4: SOLD / OUTWARD ---
    with sub_sold:
        if df_io_master.empty:
            st.info("No Outward data available yet.")
        else:
            out_df = df_io_master[df_io_master["Status Type"] == "Outward"].copy()
            if out_df.empty:
                st.info("No Sales Invoice or Transfer (-) rows found yet.")
            else:
                sold_grp = (
                    out_df.groupby(["Month", "Status", "Handler"], as_index=False)
                    .agg(
                        Pcs=("Pcs", "sum"),
                        Weight=("Weight", "sum"),
                        Cost_Amt=("Cost Amount $", "sum"),
                        Sold_Amt=("Sale/Sold Amount $", "sum"),
                    )
                )
                sold_grp["Sold_$/Cts"] = np.where(sold_grp["Weight"] > 0, sold_grp["Sold_Amt"] / sold_grp["Weight"], 0.0)
                st.dataframe(sold_grp, use_container_width=True, hide_index=True)
                st.download_button(
                    "⬇️ Download Sold / Outward Report (CSV)",
                    data=sold_grp.to_csv(index=False).encode("utf-8"),
                    file_name="Sold_Outward_Report.csv",
                    mime="text/csv",
                    key="dl_sold_csv",
                )

    # --- SUB-TAB 5: FULL PIVOT WORKBOOK (.XLSX) + FORMULA LEDGER EXPORT ---
    with sub_wb:
        st.caption("In Excel, press Data → Refresh All (or Ctrl+Alt+F5) after opening so all Pivot Tables & Slicers recalculate from the updated sheets.")

        if has_ledger_data:
            formula_xlsx = generate_multi_month_ledger_excel(ordered_months, per_month_dfs, ordered_h)
            st.download_button(
                label=f"📐 Download Formula Ledger Excel ({', '.join(ordered_months)}).xlsx",
                data=formula_xlsx,
                file_name=f"Ledger_Formulas_Updated_till_{ordered_months[-1].replace(chr(39), '')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_formula_ledger_reports_tab",
            )

        st.divider()
        active_template = find_master_template()

        if active_template:
            st.success(
                f"✅ **Template Auto-Fetched:** `{active_template}` ({file_mb(active_template)})\n\n"
                f"✅ **App Merged Data Auto-Fetched:** `{len(df_io_master):,}` Inward/Outward rows | "
                f"`{len(df_stock_master):,}` Current Stock rows | "
                f"`{len(df_reval_master):,}` Revaluation rows | `{len(df_wl_master):,}` Weight Loss rows"
            )

            if st.button("⚡ Generate Full Pivot Workbook (.xlsx)", type="primary", use_container_width=True, key="btn_gen_pivot_wb"):
                if df_io_master.empty and df_stock_master.empty:
                    st.warning("Please upload and merge data in Tab 1 first.")
                else:
                    with st.spinner("Auto-fetching merged sheets & injecting into Master Pivot Template..."):
                        try:
                            full_xlsx = inject_into_master_template(
                                active_template, df_io_master, df_stock_master, df_reval_master, df_wl_master
                            )
                            st.session_state["pivot_workbook_bytes"] = full_xlsx
                            st.success("✅ Done! Click the download button below and press Ctrl+Alt+F5 in Excel to refresh Pivots & Slicers.")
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
                "Master Template not found yet. Upload your `.xlsx` file ONCE below (or push it as `master_template.xlsx` to GitHub) "
                "to enable 1-click Auto-Fetch Pivot Export."
            )

        with st.expander("🔄 Upload / Replace Master Pivot Template (.xlsx)", expanded=(active_template is None)):
            tpl_upload = st.file_uploader("Upload Master Excel Template (.xlsx only)", type=["xlsx"], key="tpl_uploader")
            if tpl_upload is not None:
                with open(TEMPLATE_FILE, "wb") as fp:
                    fp.write(tpl_upload.getvalue())
                st.success(f"✅ Master Template saved ({file_mb(TEMPLATE_FILE)})!")
                st.rerun()
