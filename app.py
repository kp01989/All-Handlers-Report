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
        "(e.g., Inward.xls + Inward2.xls). Uploading Closing Stock will auto-fill 'Closing (Current)' & 'Actual P/L'."
    )

    c1, c2, c3 = st.columns(3)
    with c1:
        f_opening = st.file_uploader("1. Opening Stock", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
        f_closing = st.file_uploader("2. Closing Stock (Current)", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
        f_inward = st.file_uploader("3. New Inward (Multiple allowed)", type=["xlsx", "xls", "csv"], accept_multiple_files=True)

    with c2:
        f_sales = st.file_uploader("4. Sales Invoice", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
        f_trn_plus = st.file_uploader("5. Transfer (+) [Uses Handler To]", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
        f_trn_minus = st.file_uploader("6. Transfer (-) [Uses Handler From]", type=["xlsx", "xls", "csv"], accept_multiple_files=True)

    with c3:
        f_purchase = st.file_uploader("7. Purchase", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
        f_reval = st.file_uploader("8. Stock Revaluation (.csv / .xlsx)", type=["csv", "xlsx", "xls"], accept_multiple_files=True)
        f_wl = st.file_uploader("9. Weight Loss (.xlsx / .xls)", type=["xlsx", "xls"], accept_multiple_files=True)

    if st.button("🚀 Process & Merge Uploaded Files", type="primary", use_container_width=True):
        new_io_frames = []
        logs = []

        # Auto-determine next month for Closing Stock -> Next Month Opening linkage
        next_idx = months_list.index(selected_month) + 1
        next_month = months_list[next_idx] if next_idx < len(months_list) else f"Next_{selected_month}"

        with st.spinner("Reading, mapping, and merging files..."):
            try:
                for f in f_opening:
                    df_p = parse_opening_closing(f, selected_month, selected_cl_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Opening Stock ({f.name}): {len(df_p):,} rows")

                for f in f_closing:
                    df_p = parse_opening_closing(f, next_month, selected_month)
                    new_io_frames.append(df_p)
                    logs.append(f"✅ Closing Stock ({f.name}): {len(df_p):,} rows (Linked as {selected_month} Closing & {next_month} Opening)")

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
# TAB 4: DITTO EXCEL LEDGER VIEW
# ------------------------------------------------------------------------------
def build_ledger_table(df_io, df_reval, df_wl, df_manual, month_label, handlers_order):
    """Exact Excel Ledger formulas replicated 1-to-1."""
    m_io = df_io[df_io["Month"] == month_label]
    # Closing (Current) comes from next month's Opening where Cl. Month == month_label
    cl_io = df_io[(df_io["Cl. Month"] == month_label) & (df_io["Status"] == "Opening")]

    piv = m_io.pivot_table(
        index="Handler",
        columns="Status",
        values=["Pcs", "Weight", "Cost Amount $", "Sale/Sold Amount $"],
        aggfunc="sum",
        fill_value=0.0,
    )

    cl_cost_map = cl_io.groupby("Handler")["Cost Amount $"].sum().to_dict() if not cl_io.empty else {}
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

        # Closing (Effective) exact Excel formulas
        ce_p = op_p + pu_p + in_p + tp_p - sa_p - tm_p
        ce_w = op_w + pu_w + in_w + tp_w - sa_w - tm_w - wl_w
        ce_a = op_a + pu_a + in_a + tp_a - sa_a - tm_a - exp_a + int_a

        # Closing (Current)
        cc_a = float(cl_cost_map.get(h, 0.0))

        # Actual P/L & Sale %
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
            "cc_r": cc_a / ce_w if ce_w else 0.0, "cc_a": cc_a,
            "pl_a": pl_a, "pl_pct": pl_pct, "sale_pct": sale_pct,
        })

    df_res = pd.DataFrame(rows)

    # Grand Total row
    tot = {"Handler": "Total"}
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


def render_excel_ledger_html(df_led: pd.DataFrame, month_label: str) -> str:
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
    /* Group Header Colors */
    .g-blue   { background: #ddebf7; color: #1f4e78; }
    .g-blue2  { background: #5b9bd5; color: #000; }
    .g-peach  { background: #f8cbad; color: #9c0006; }
    .g-peach2 { background: #f4b084; color: #000; }
    .g-lblue  { background: #d9e1f2; color: #1f4e78; }
    .g-steel  { background: #8ea9db; color: #000; }
    .g-green  { background: #a9d08e; color: #000; }
    .g-lgreen { background: #c6e0b4; color: #000; }
    /* Data Cell Tints */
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
    html.append(f'<div class="banner-row">Ledger — {month_label}</div>')
    html.append('<div class="ledger-wrap"><table class="xl-ledger"><thead>')
    # Row 1: Group Headers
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
    # Row 2: Sub-headers
    sub_4 = '<th>Pcs</th><th>Weight</th><th>$/Cts</th><th>Amount $</th>'
    html.append(
        '<tr>'
        f'<th class="col-h">{month_label}</th>'
        + (f'<th class="g-blue2">Pcs</th><th class="g-blue2">Weight</th><th class="g-blue2">$/Cts</th><th class="g-blue2">Amount $</th>' * 4)
        + (f'<th class="g-peach2">Pcs</th><th class="g-peach2">Weight</th><th class="g-peach2">$/Cts</th><th class="g-peach2">Amount $</th>' * 2)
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


with tab_ledger:
    if df_io_master.empty:
        st.info("Upload monthly files to generate the Ledger automatically.")
    else:
        m_io = df_io_master[df_io_master["Month"] == selected_month]
        if m_io.empty:
            st.warning(f"No Inward/Outward data found for {selected_month}.")
        else:
            # Preserve exact Excel handler order + any new handlers
            present_h = [h for h in m_io["Handler"].unique() if str(h).strip()]
            ordered_h = [h for h in DEFAULT_HANDLERS if h in present_h] + [h for h in sorted(present_h) if h not in DEFAULT_HANDLERS]

            df_led = build_ledger_table(
                df_io_master, df_reval_master, df_wl_master, df_manual_master,
                selected_month, ordered_h
            )
            st.markdown(render_excel_ledger_html(df_led, selected_month), unsafe_allow_html=True)

            st.caption("Tip: Scroll horizontally to view Closing (Effective), Closing (Current), Actual P/L, and Sale %. Handler column stays fixed on the left.")
