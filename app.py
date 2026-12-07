import os
import io
import zipfile
import pandas as pd
import numpy as np
import streamlit as st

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
    .block-container { padding-top: 4rem; padding-bottom: 2rem; }
    div[data-testid="stMetricValue"] { font-size: 1.4rem; }
    </style>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# CONSTANTS & INBUILT HELPER MASTER (FROM EXCEL 'Helper' SHEET)
# ==============================================================================
DATA_DIR = "data_store"
os.makedirs(DATA_DIR, exist_ok=True)

IO_FILE = os.path.join(DATA_DIR, "inward_outward.parquet")
STOCK_FILE = os.path.join(DATA_DIR, "stock.parquet")
REVAL_FILE = os.path.join(DATA_DIR, "revaluation.parquet")
WL_FILE = os.path.join(DATA_DIR, "weight_loss.parquet")
MANUAL_FILE = os.path.join(DATA_DIR, "manual_expense_interest.parquet")

DEFAULT_HANDLERS = [
    "1.00UP-FANCY SHAPE",
    "1.00UP-RBC",
    "DOSSIERS-FANCY SHAPE",
    "DOSSIERS-RBC",
    "FANCY COLOR",
    "MINI-DOSSIER",
    "HEEREN 29/07/23",
    "SALE RETURN ( HK )",
]

MASTER_IO_COLS = [
    "Stone ID", "Shape", "Weight", "Color", "Clarity", "Cut", "Polish",
    "Symmetry", "Fluo", "Rap $", "Cost Amount $", "Sale/Sold Amount $",
    "Date", "Handler", "Pcs", "Status", "Status Type", "Month",
    "Cl. Month", "Cut Group", "Size", "Out Month", "Rap Total"
]

SIZE_BINS = [
    (0.01, "0.01 UP"), (0.04, "0.04 UP"), (0.08, "0.08 UP"), (0.15, "0.15 UP"),
    (0.18, "0.18 UP"), (0.23, "0.23 UP"), (0.30, "0.30 UP"), (0.35, "0.35 UP"),
    (0.40, "0.40 UP"), (0.45, "0.45 UP"), (0.50, "0.50 UP"), (0.60, "0.60 UP"),
    (0.70, "0.70 UP"), (0.80, "0.80 UP"), (0.90, "0.90 UP"), (1.00, "1.00 UP"),
    (1.50, "1.50 UP"), (2.00, "2.00 UP"), (2.50, "2.50 UP"), (3.00, "3.00 UP"),
    (3.50, "3.50 UP"), (4.00, "4.00 UP"), (5.00, "5.00 UP"), (6.00, "6.00 UP"),
    (7.00, "7.00 UP"), (8.00, "8.00 UP"), (9.00, "9.00 UP"), (10.00, "10.00 UP"),
]

AGE_BINS = [
    (0, "< 15 Days"), (15, ">= 15 Days"), (31, ">=30 Days"), (61, ">=60 Days"),
    (91, ">=90 Days"), (181, ">=180 Days"), (301, ">=300 Days"),
    (601, ">= 500 Days"), (901, ">=1000 Days"), (1201, ">1200 Days"),
]


# ==============================================================================
# HELPER FUNCTIONS (FAST VECTORIZED CALCULATIONS & SMART FILE READERS)
# ==============================================================================
def clean_numeric(series: pd.Series) -> pd.Series:
    """Strip commas/spaces and convert to float safely."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0.0)
    return pd.to_numeric(
        series.astype(str).str.replace(",", "", regex=False).str.strip(),
        errors="coerce",
    ).fillna(0.0)


def assign_size_group(weights: pd.Series) -> pd.Series:
    edges = [b[0] for b in SIZE_BINS] + [float("inf")]
    labels = [b[1] for b in SIZE_BINS]
    w = clean_numeric(weights)
    return pd.cut(w, bins=edges, labels=labels, right=False).astype(str).replace("nan", "")


def assign_age_group(days: pd.Series) -> pd.Series:
    edges = [b[0] for b in AGE_BINS] + [float("inf")]
    labels = [b[1] for b in AGE_BINS]
    d = clean_numeric(days)
    return pd.cut(d, bins=edges, labels=labels, right=False).astype(str).replace("nan", "")


def assign_cut_group(df: pd.DataFrame) -> pd.Series:
    cut = df["Cut"].fillna("").astype(str).str.strip().str.upper()
    pol = df["Polish"].fillna("").astype(str).str.strip().str.upper()
    sym = df["Symmetry"].fillna("").astype(str).str.strip().str.upper()

    result = np.where(
        (cut == "EX") & (pol == "EX") & (sym == "EX"),
        "3EX",
        np.where(cut == "", "-", cut),
    )
    return pd.Series(result, index=df.index)


def format_month_from_date(dt_series: pd.Series) -> pd.Series:
    """Convert dates to financial year month format e.g. Nov'2026-27."""
    dt = pd.to_datetime(dt_series, errors="coerce")
    def _fmt(d):
        if pd.isna(d):
            return ""
        yr = d.year
        nxt = str(yr + 1)[-2:]
        return f"{d.strftime('%b')}'{yr}-{nxt}"
    return dt.apply(_fmt)


def read_excel_smart(uploaded_file, preferred_sheet=None, header=0) -> pd.DataFrame:
    """
    Handles .xlsx, ERP-exported .xls (actually xlsx zip), real BIFF .xls, and .csv.
    """
    name = uploaded_file.name.lower()
    raw_bytes = uploaded_file.getvalue()

    if name.endswith(".csv"):
        try:
            return pd.read_csv(io.BytesIO(raw_bytes), header=header)
        except UnicodeDecodeError:
            return pd.read_csv(io.BytesIO(raw_bytes), encoding="latin1", header=header)

    bio = io.BytesIO(raw_bytes)
    is_zip = raw_bytes[:4] == b"PK\x03\x04"
    engine = "openpyxl" if is_zip else "xlrd"

    xls = pd.ExcelFile(bio, engine=engine)
    sheet_to_use = xls.sheet_names[0]
    if preferred_sheet and preferred_sheet in xls.sheet_names:
        sheet_to_use = preferred_sheet
    elif "Sheet" in xls.sheet_names:
        sheet_to_use = "Sheet"

    bio.seek(0)
    return pd.read_excel(bio, sheet_name=sheet_to_use, header=header, engine=engine)


def load_parquet(path: str) -> pd.DataFrame:
    if os.path.exists(path):
        return pd.read_parquet(path)
    return pd.DataFrame()


def save_parquet(df: pd.DataFrame, path: str):
    # Ensure mixed object columns are converted cleanly to string for pyarrow
    df_out = df.copy()
    for col in df_out.select_dtypes(include=["object"]).columns:
        df_out[col] = df_out[col].astype(str).replace({"nan": "", "None": ""})
    df_out.to_parquet(path, index=False, compression="snappy")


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
    """Clean, compute derived columns, and enforce exact 23-column master schema."""
    out = df.copy()
    out["Stone ID"] = out["Stone ID"].astype(str).str.strip().str.upper()
    # Drop blank/total rows where Stone ID is missing or 'NAN'
    out = out[~out["Stone ID"].isin(["", "NAN", "NONE", "TOTAL", "GRAND TOTAL"])].copy()

    for txt_col in ["Shape", "Color", "Clarity", "Cut", "Polish", "Symmetry", "Fluo", "Handler"]:
        if txt_col not in out.columns:
            out[txt_col] = ""
        out[txt_col] = out[txt_col].fillna("").astype(str).str.strip()

    out["Weight"] = clean_numeric(out["Weight"])
    out["Rap $"] = clean_numeric(out["Rap $"])
    out["Cost Amount $"] = clean_numeric(out["Cost Amount $"])
    out["Sale/Sold Amount $"] = clean_numeric(out["Sale/Sold Amount $"])
    out["Date"] = pd.to_datetime(out["Date"], errors="coerce")

    out["Pcs"] = 1
    out["Status"] = status
    out["Status Type"] = status_type
    out["Month"] = month_label
    out["Cl. Month"] = cl_month_label
    out["Cut Group"] = assign_cut_group(out)
    out["Size"] = assign_size_group(out["Weight"])
    out["Out Month"] = (
        out["Date"].dt.strftime("%b'%Y").fillna("")
        if status_type == "Outward"
        else "In Stock"
    )
    out["Rap Total"] = (out["Weight"] * out["Rap $"]).round(2)

    return out[MASTER_IO_COLS]


def parse_opening_closing(file, month_label, cl_month_label) -> pd.DataFrame:
    df = read_excel_smart(file)
    # Supports exact Inward & Outward Details format OR Stock sheet format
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
    return finalize_io_dataframe(std, "Opening", "Opening", month_label, cl_month_label)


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
    """
    direction == 'Transfer (+)' -> Handler taken from 'Handler To', Status Type = Inward
    direction == 'Transfer (-)' -> Handler taken from 'Handler From', Status Type = Outward
    """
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
        df["Stone ID"] = df["Stone ID"].astype(str).str.strip().str.upper()
        df = df[~df["Stone ID"].isin(["", "NAN", "NONE", "TOTAL"])].copy()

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
    # Book1.xlsx has grouped header on row 0, actual column names on row 1
    df = read_excel_smart(file, header=1)
    df.columns = [str(c).strip() for c in df.columns]

    # Rename duplicate columns from Org. Cost / New Cost / Diff cleanly by position if needed
    expected_23 = [
        "Loss Date", "Stone #", "Shape", "Color", "Clarity", "Cut", "Pol.",
        "Sym.", "Flu.", "W Loss Type", "Old Rap $", "Old Cts.", "Old Dis%",
        "Old $/Cts", "Old Amt $", "New Rap $", "New Cts.", "New Dis%",
        "New $/Cts", "New Amt $", "Loss Cts.", "Diff Dis%", "Diff $/Cts",
    ]
    if len(df.columns) >= 23:
        df = df.iloc[:, :23].copy()
        df.columns = expected_23

    df["Stone #"] = df["Stone #"].astype(str).str.strip().str.upper()
    df = df[~df["Stone #"].isin(["", "NAN", "NONE", "TOTAL"])].copy()

    for c in [
        "Old Rap $", "Old Cts.", "Old Dis%", "Old $/Cts", "Old Amt $",
        "New Rap $", "New Cts.", "New Dis%", "New $/Cts", "New Amt $",
        "Loss Cts.", "Diff Dis%", "Diff $/Cts",
    ]:
        if c in df.columns:
            df[c] = clean_numeric(df[c])

    df["Loss Amt $"] = (df["Old Amt $"] - df["New Amt $"]).round(2)
    df["Month"] = month_label

    # Auto-lookup Handler from Master Inward & Outward table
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


def upsert_master(existing_df: pd.DataFrame, new_df: pd.DataFrame, keys: list, replace_matching: bool) -> pd.DataFrame:
    if existing_df.empty:
        return new_df.reset_index(drop=True)
    if replace_matching:
        # Remove rows matching the same key combinations (e.g., Month + Status)
        mask = pd.Series(False, index=existing_df.index)
        unique_combos = new_df[keys].drop_duplicates()
        for _, row in unique_combos.iterrows():
            cond = pd.Series(True, index=existing_df.index)
            for k in keys:
                cond &= existing_df[k].astype(str) == str(row[k])
            mask |= cond
        existing_df = existing_df[~mask]
    return pd.concat([existing_df, new_df], ignore_index=True)


# ==============================================================================
# SIDEBAR — GLOBAL MONTH & STORAGE STATUS
# ==============================================================================
st.sidebar.title("💎 Surat Handlers Platform")
st.sidebar.caption("Phase 1: Upload, Auto-Merge & Parquet Engine")

months_list = [
    "Nov'2026-27", "Dec'2026-27", "Jan'2026-27", "Feb'2026-27",
    "Mar'2026-27", "Apr'2026-27", "May'2026-27", "Jun'2026-27",
    "Jul'2026-27", "Aug'2026-27", "Sep'2026-27", "Oct'2026-27",
]

selected_month = st.sidebar.selectbox("Select Active Month", months_list, index=0)
cl_month_default = "Nov'2025-26" if selected_month == "Nov'2026-27" else months_list[max(0, months_list.index(selected_month) - 1)]
selected_cl_month = st.sidebar.text_input("Closing / Prev Month (Cl. Month)", value=cl_month_default)

replace_mode = st.sidebar.checkbox(
    "Replace existing data for selected Month & Status",
    value=True,
    help="Prevents duplicates if you re-upload a corrected file for the same month.",
)

st.sidebar.divider()
st.sidebar.subheader("📦 Parquet Storage Status")

df_io_master = load_parquet(IO_FILE)
df_reval_master = load_parquet(REVAL_FILE)
df_wl_master = load_parquet(WL_FILE)
df_manual_master = load_parquet(MANUAL_FILE)

def file_mb(path):
    return f"{os.path.getsize(path) / (1024*1024):.2f} MB" if os.path.exists(path) else "0.00 MB"

st.sidebar.write(f"**Inward/Outward:** {len(df_io_master):,} rows ({file_mb(IO_FILE)})")
st.sidebar.write(f"**Revaluation:** {len(df_reval_master):,} rows ({file_mb(REVAL_FILE)})")
st.sidebar.write(f"**Weight Loss:** {len(df_wl_master):,} rows ({file_mb(WL_FILE)})")
st.sidebar.write(f"**Expense/Interest:** {len(df_manual_master):,} rows")

# ==============================================================================
# MAIN TABS
# ==============================================================================
tab_upload, tab_manual, tab_audit, tab_ledger = st.tabs([
    "📤 Monthly Upload & Auto-Merge",
    "✍️ Expense & Interest (Manual)",
    "🔍 Master Data & Audit",
    "📊 Quick Ledger Preview",
])

# ------------------------------------------------------------------------------
# TAB 1: MONTHLY UPLOAD & AUTO-MERGE
# ------------------------------------------------------------------------------
with tab_upload:
    st.subheader(f"Upload Monthly Raw Files — {selected_month}")
    st.info(
        "Upload whichever files are ready for this month. Multiple files can be uploaded in one go "
        "(e.g., Inward.xls + Inward2.xls). All columns will be auto-mapped and merged into the fast Parquet master."
    )

    c1, c2, c3 = st.columns(3)
    with c1:
        f_opening = st.file_uploader("1. Opening / Closing Stock", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
        f_inward = st.file_uploader("2. New Inward (Multiple allowed)", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
        f_purchase = st.file_uploader("3. Purchase", type=["xlsx", "xls", "csv"], accept_multiple_files=True)

    with c2:
        f_sales = st.file_uploader("4. Sales Invoice", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
        f_trn_plus = st.file_uploader("5. Transfer (+) [Uses Handler To]", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
        f_trn_minus = st.file_uploader("6. Transfer (-) [Uses Handler From]", type=["xlsx", "xls", "csv"], accept_multiple_files=True)

    with c3:
        f_reval = st.file_uploader("7. Stock Revaluation (.csv / .xlsx)", type=["csv", "xlsx", "xls"], accept_multiple_files=True)
        f_wl = st.file_uploader("8. Weight Loss (.xlsx / .xls)", type=["xlsx", "xls"], accept_multiple_files=True)

    if st.button("🚀 Process & Merge Uploaded Files", type="primary", use_container_width=True):
        new_io_frames = []
        logs = []

        with st.spinner("Reading, mapping, and merging files..."):
            try:
                for f in f_opening:
                    df_p = parse_opening_closing(f, selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Opening ({f.name}): {len(df_p):,} rows")

                for f in f_inward:
                    df_p = parse_inward(f, selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ New Inward ({f.name}): {len(df_p):,} rows")

                for f in f_purchase:
                    df_p = parse_purchase(f, selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Purchase ({f.name}): {len(df_p):,} rows")

                for f in f_sales:
                    df_p = parse_sales(f, selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Sales Invoice ({f.name}): {len(df_p):,} rows")

                for f in f_trn_plus:
                    df_p = parse_transfer(f, "Transfer (+)", selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Transfer (+) ({f.name}): {len(df_p):,} rows")

                for f in f_trn_minus:
                    df_p = parse_transfer(f, "Transfer (-)", selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Transfer (-) ({f.name}): {len(df_p):,} rows")

                if new_io_frames:
                    merged_batch = pd.concat(new_io_frames, ignore_index=True)
                    df_io_master = upsert_master(
                        df_io_master, merged_batch, keys=["Month", "Status"], replace_matching=replace_mode
                    )
                    save_parquet(df_io_master, IO_FILE)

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
                    st.rerun()
                else:
                    st.warning("Please upload at least one file before clicking Process.")
            except Exception as e:
                st.error(f"Error while processing files: {e}")

# ------------------------------------------------------------------------------
# TAB 2: MANUAL EXPENSE & INTEREST ENTRY
# ------------------------------------------------------------------------------
with tab_manual:
    st.subheader(f"Manual Expense & Interest Entry — {selected_month}")

    # Collect known handlers from master data + defaults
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

    if st.button("💾 Save Expense & Interest", type="primary"):
        edited["Month"] = selected_month
        save_batch = edited[["Month", "Handler", "Expense ($)", "Interest ($)"]]
        df_manual_master = upsert_master(
            df_manual_master, save_batch, keys=["Month", "Handler"], replace_matching=True
        )
        save_parquet(df_manual_master, MANUAL_FILE)
        st.success(f"Saved Expense & Interest for {selected_month}!")
        st.rerun()

# ------------------------------------------------------------------------------
# TAB 3: MASTER DATA & VALIDATION AUDIT
# ------------------------------------------------------------------------------
with tab_audit:
    st.subheader("Master Inward & Outward Data Explorer")
    if df_io_master.empty:
        st.info("No data uploaded yet. Go to the Upload tab to load your first month.")
    else:
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Total Merged Rows", f"{len(df_io_master):,}")
        m2.metric("Total Carats", f"{df_io_master['Weight'].sum():,.2f}")
        m3.metric("Total Cost ($)", f"${df_io_master['Cost Amount $'].sum():,.2f}")
        m4.metric("Total Sale/Sold ($)", f"${df_io_master['Sale/Sold Amount $'].sum():,.2f}")

        # Validation Checks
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
        st.dataframe(summary_tbl, use_container_width=True, hide_index=True)

        # Export merged master CSV
        csv_bytes = df_io_master.to_csv(index=False).encode("utf-8")
        st.download_button(
            "⬇️ Download Merged Inward & Outward Master (CSV)",
            data=csv_bytes,
            file_name=f"Master_Inward_Outward_{selected_month}.csv",
            mime="text/csv",
        )

# ------------------------------------------------------------------------------
# TAB 4: QUICK LEDGER PREVIEW (VERIFY MERGED NUMBERS IMMEDIATELY)
# ------------------------------------------------------------------------------
with tab_ledger:
    st.subheader(f"Handler-Wise Ledger Preview — {selected_month}")
    if df_io_master.empty:
        st.info("Upload monthly files to generate the Ledger automatically.")
    else:
        m_io = df_io_master[df_io_master["Month"] == selected_month]
        if m_io.empty:
            st.warning(f"No Inward/Outward data found for {selected_month}.")
        else:
            piv = (
                m_io.pivot_table(
                    index="Handler",
                    columns="Status",
                    values=["Pcs", "Weight", "Cost Amount $", "Sale/Sold Amount $"],
                    aggfunc="sum",
                    fill_value=0.0,
                )
            )
            handlers_idx = piv.index.tolist()
            ledger = pd.DataFrame({"Handler": handlers_idx})

            def _get(metric, status):
                if (metric, status) in piv.columns:
                    return piv[(metric, status)].values
                return np.zeros(len(handlers_idx))

            ledger["Opening Pcs"] = _get("Pcs", "Opening").astype(int)
            ledger["Opening Amt $"] = _get("Cost Amount $", "Opening").round(2)
            ledger["Purchase Amt $"] = _get("Cost Amount $", "Purchase").round(2)
            ledger["New Inward Pcs"] = _get("Pcs", "New Inward").astype(int)
            ledger["New Inward Amt $"] = _get("Cost Amount $", "New Inward").round(2)
            ledger["Transfer (+) Amt $"] = _get("Cost Amount $", "Transfer (+)").round(2)
            ledger["Sales Pcs"] = _get("Pcs", "Sales Invoice").astype(int)
            ledger["Sales Cost $"] = _get("Cost Amount $", "Sales Invoice").round(2)
            ledger["Sales Amt $"] = _get("Sale/Sold Amount $", "Sales Invoice").round(2)
            ledger["Transfer (-) Amt $"] = _get("Cost Amount $", "Transfer (-)").round(2)

            # Merge Revaluation
            if not df_reval_master.empty and "PL Amount$" in df_reval_master.columns:
                rev_m = df_reval_master[df_reval_master["Month"] == selected_month]
                rev_grp = rev_m.groupby("Handler")["PL Amount$"].sum()
                ledger["Revaluation (+/-) $"] = ledger["Handler"].map(rev_grp).fillna(0.0).round(2)
            else:
                ledger["Revaluation (+/-) $"] = 0.0

            # Merge Weight Loss
            if not df_wl_master.empty and "Loss Cts." in df_wl_master.columns:
                wl_m = df_wl_master[df_wl_master["Month"] == selected_month]
                wl_grp = wl_m.groupby("Handler")["Loss Cts."].sum()
                ledger["Weight Loss Cts"] = ledger["Handler"].map(wl_grp).fillna(0.0).round(2)
            else:
                ledger["Weight Loss Cts"] = 0.0

            # Merge Manual Expense & Interest
            if not df_manual_master.empty:
                man_m = df_manual_master[df_manual_master["Month"] == selected_month]
                ledger["Expense $"] = ledger["Handler"].map(man_m.set_index("Handler")["Expense ($)"]).fillna(0.0)
                ledger["Interest $"] = ledger["Handler"].map(man_m.set_index("Handler")["Interest ($)"]).fillna(0.0)
            else:
                ledger["Expense $"] = 0.0
                ledger["Interest $"] = 0.0

            ledger["Sales P/L $"] = (ledger["Sales Amt $"] - ledger["Sales Cost $"]).round(2)
            ledger["Net P/L w/ Reval $"] = (ledger["Sales P/L $"] + ledger["Revaluation (+/-) $"]).round(2)

            # Add Grand Total row
            total_row = {"Handler": "TOTAL"}
            for col in ledger.columns:
                if col != "Handler":
                    total_row[col] = ledger[col].sum()
            ledger_with_total = pd.concat([ledger, pd.DataFrame([total_row])], ignore_index=True)

            # Format & highlight TOTAL row
            int_cols = ["Opening Pcs", "New Inward Pcs", "Sales Pcs"]
            float_cols = [c for c in ledger_with_total.columns if c not in ["Handler"] + int_cols]

            fmt_dict = {c: "{:,.0f}" for c in int_cols}
            fmt_dict.update({c: "{:,.2f}" for c in float_cols})

            def highlight_total(row):
                if row["Handler"] == "TOTAL":
                    return ["font-weight: bold; background-color: #262730;"] * len(row)
                return [""] * len(row)

            st.dataframe(
                ledger_with_total.style.format(fmt_dict).apply(highlight_total, axis=1),
                use_container_width=True,
                hide_index=True,
            )
