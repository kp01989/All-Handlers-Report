import os
import io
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
# CONSTANTS & INBUILT HELPER MASTER (FROM EXCEL 'Helper' SHEET)
# ==============================================================================
DATA_DIR = "data_store"
os.makedirs(DATA_DIR, exist_ok=True)

IO_FILE = os.path.join(DATA_DIR, "inward_outward.parquet")
REVAL_FILE = os.path.join(DATA_DIR, "revaluation.parquet")
WL_FILE = os.path.join(DATA_DIR, "weight_loss.parquet")
MANUAL_FILE = os.path.join(DATA_DIR, "manual_expense_interest.parquet")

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

MASTER_IO_COLS = [
    "Stone ID", "Shape", "Weight", "Color", "Clarity", "Cut", "Polish",
    "Symmetry", "Fluo", "Rap $", "Cost Amount $", "Sale/Sold Amount $",
    "Date", "Handler", "Pcs", "Status", "Status Type", "Month",
    "Cl. Month", "Cut Group", "Size", "Out Month", "Rap Total"
]

REVAL_COLS_26 = [
    "Month", "Revaluation Date", "Handler", "Stone ID", "Dia. Cts",
    "Cost Rap$", "Cost Disc%", "Cost $/Cts", "Cost Amount$",
    "New Cost Rap$", "New Cost Disc%", "New Cost $/Cts", "New Cost Amount$",
    "PL Amount$", "PL Percentage", "Stone Age", "Interest Free Days",
    "Colour", "Clarity", "Size Group", "Shape Group", "Shape", "Cut",
    "Cut_G", "Fluo", "Size"
]

WL_COLS_25 = [
    "Loss Date", "Stone #", "Shape", "Color", "Clarity", "Cut", "Pol.",
    "Sym.", "Flu.", "W Loss Type", "Old Rap $", "Old Cts.", "Old Dis%",
    "Old $/Cts", "Old Amt $", "New Rap $", "New Cts.", "New Dis%",
    "New $/Cts", "New Amt $", "Loss Cts.", "Diff Dis%", "Diff $/Cts",
    "Handler", "Month"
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


# ==============================================================================
# HELPER FUNCTIONS (FAST VECTORIZED CALCULATIONS & SMART FILE READERS)
# ==============================================================================
def clean_numeric(series: pd.Series) -> pd.Series:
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


def read_excel_smart(uploaded_file, preferred_sheet=None, header=0) -> pd.DataFrame:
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
    out = df.copy()
    out["Stone ID"] = out["Stone ID"].astype(str).str.strip().str.upper()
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

    df["Stone #"] = df["Stone #"].astype(str).str.strip().str.upper()
    df = df[~df["Stone #"].isin(["", "NAN", "NONE", "TOTAL"])].copy()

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


def upsert_master(existing_df: pd.DataFrame, new_df: pd.DataFrame, keys: list, replace_matching: bool) -> pd.DataFrame:
    if existing_df.empty:
        return new_df.reset_index(drop=True)
    if replace_matching:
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
# LEDGER CALCULATION & HTML RENDERER
# ==============================================================================
def build_ledger_table(df_io, df_reval, df_wl, df_manual, month_label, handlers_order):
    m_io = df_io[df_io["Month"] == month_label]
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

        ce_p = op_p + pu_p + in_p + tp_p - sa_p - tm_p
        ce_w = op_w + pu_w + in_w + tp_w - sa_w - tm_w - wl_w
        ce_a = op_a + pu_a + in_a + tp_a - sa_a - tm_a - exp_a + int_a

        cc_a = float(cl_cost_map.get(h, 0.0))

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
    html.append(f'<div class="banner-row">Ledger — {month_label}</div>')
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
        f'<th class="col-h">{month_label}</th>'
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


# ==============================================================================
# SINGLE LEDGER EXCEL EXPORT (TAB 4)
# ==============================================================================
def generate_ledger_excel_bytes(df_led: pd.DataFrame, month_label: str) -> bytes:
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet("Ledger")
    ws.hide_gridlines(2)

    base_font = {"font_name": "Century Gothic", "font_size": 10}
    bdr = {"border": 1, "border_color": "#808080"}

    def mk_fmt(bg=None, fg="#000000", bold=False, align="right", num_fmt=None, top_b=1, bot_b=1):
        d = {**base_font, **bdr, "font_color": fg, "bold": bold, "align": align, "valign": "vcenter", "top": top_b, "bottom": bot_b}
        if bg:
            d["bg_color"] = bg
        if num_fmt:
            d["num_format"] = num_fmt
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

    ws.set_row(1, 26)
    ws.merge_range(1, 0, 1, 37, f"Ledger — {month_label}", f_banner)
    ws.set_row(2, 22)
    ws.write(2, 0, "", f_h_col)
    for sc, ec, title, fm in [
        (1, 4, "Opening", f_gb1), (5, 8, "Purchase", f_gb1),
        (9, 12, "New Inward", f_gb1), (13, 16, "Transfer (+)", f_gb1),
        (17, 20, "Sales Invoice", f_gp1), (21, 24, "Transfer (-)", f_gp1),
        (29, 32, "Closing (Effective)", f_gst), (33, 34, "Closing (Current)", f_ggr),
        (35, 36, "Actual P/L", f_ggr),
    ]:
        ws.merge_range(2, sc, 2, ec, title, fm)
    ws.write(2, 25, "Weight Loss (-)", f_gp1)
    ws.write(2, 26, "Expense (+)", f_glb)
    ws.write(2, 27, "Interest (+)", f_glb)
    ws.write(2, 28, "Stock Revaluation (+/-)", f_gp1)
    ws.write(2, 37, "Sale %", f_glg)

    ws.set_row(3, 20)
    ws.write(3, 0, month_label, f_h_col)
    sub4 = ["Pcs", "Weight", "$/Cts", "Amount $"]
    for bs in [1, 5, 9, 13]:
        for i, lbl in enumerate(sub4): ws.write(3, bs + i, lbl, f_gb2)
    for bs in [17, 21]:
        for i, lbl in enumerate(sub4): ws.write(3, bs + i, lbl, f_gp2)
    ws.write(3, 25, "Cts", f_gp2)
    ws.write(3, 26, "Amount $", f_gb2)
    ws.write(3, 27, "Amount $", f_gb2)
    ws.write(3, 28, "Amount $", f_gp2)
    for i, lbl in enumerate(sub4): ws.write(3, 29 + i, lbl, f_gst)
    ws.write(3, 33, "$/Cts", f_ggr); ws.write(3, 34, "Amount $", f_ggr)
    ws.write(3, 35, "P/L Amount $", f_ggr); ws.write(3, 36, "P/L %", f_ggr)
    ws.write(3, 37, "Sale %", f_glg)

    data_only = df_led[df_led["Handler"] != "Total"].reset_index(drop=True)
    for idx, r in data_only.iterrows():
        row_i = 4 + idx
        er = row_i + 1
        ws.set_row(row_i, 19)
        ws.write(row_i, 0, r["Handler"], f_handler)
        ws.write_number(row_i, 1, r["op_p"], f_b_int); ws.write_number(row_i, 2, r["op_w"], f_b_wt); ws.write_formula(row_i, 3, f'=IFERROR(E{er}/C{er},"")', f_b_cur); ws.write_number(row_i, 4, r["op_a"], f_b_cur)
        ws.write_number(row_i, 5, r["pu_p"], f_b_int); ws.write_number(row_i, 6, r["pu_w"], f_b_wt); ws.write_formula(row_i, 7, f'=IFERROR(I{er}/G{er},"")', f_b_cur); ws.write_number(row_i, 8, r["pu_a"], f_b_cur)
        ws.write_number(row_i, 9, r["in_p"], f_b_int); ws.write_number(row_i, 10, r["in_w"], f_b_wt); ws.write_formula(row_i, 11, f'=IFERROR(M{er}/K{er},"")', f_b_cur); ws.write_number(row_i, 12, r["in_a"], f_b_cur)
        ws.write_number(row_i, 13, r["tp_p"], f_b_int); ws.write_number(row_i, 14, r["tp_w"], f_b_wt); ws.write_formula(row_i, 15, f'=IFERROR(Q{er}/O{er},"")', f_b_cur); ws.write_number(row_i, 16, r["tp_a"], f_b_cur)
        ws.write_number(row_i, 17, r["sa_p"], f_p_int); ws.write_number(row_i, 18, r["sa_w"], f_p_wt); ws.write_formula(row_i, 19, f'=IFERROR(U{er}/S{er},"")', f_p_cur); ws.write_number(row_i, 20, r["sa_a"], f_p_cur)
        ws.write_number(row_i, 21, r["tm_p"], f_p_int); ws.write_number(row_i, 22, r["tm_w"], f_p_wt); ws.write_formula(row_i, 23, f'=IFERROR(Y{er}/W{er},"")', f_p_cur); ws.write_number(row_i, 24, r["tm_a"], f_p_cur)
        ws.write_number(row_i, 25, r["wl_w"], f_p_wt); ws.write_number(row_i, 26, r["exp_a"], f_b_cur); ws.write_number(row_i, 27, r["int_a"], f_b_cur); ws.write_number(row_i, 28, r["rev_a"], f_p_cur)
        ws.write_formula(row_i, 29, f"=IFERROR(B{er}+F{er}+J{er}+N{er}-R{er}-V{er},0)", f_s_int)
        ws.write_formula(row_i, 30, f"=IFERROR(C{er}+G{er}+K{er}+O{er}-S{er}-W{er}-Z{er},0)", f_s_wt)
        ws.write_formula(row_i, 31, f'=IFERROR(AG{er}/AE{er},"")', f_s_cur)
        ws.write_formula(row_i, 32, f"=IFERROR(E{er}+I{er}+M{er}+Q{er}-U{er}-Y{er}-AA{er}+AB{er},0)", f_s_cur)
        ws.write_formula(row_i, 33, f'=IFERROR(AI{er}/AE{er},"")', f_g_cur)
        ws.write_number(row_i, 34, r["cc_a"], f_g_cur)
        ws.write_formula(row_i, 35, f"=IF(AI{er}>0,IFERROR(AI{er}-AG{er},0),0)", f_g_cur)
        ws.write_formula(row_i, 36, f"=IFERROR(ROUND(AJ{er}/AI{er},4),0)", f_g_pct)
        ws.write_formula(row_i, 37, f"=IFERROR((U{er}+Y{er})/(E{er}+I{er}+M{er}+Q{er}),0)", f_g_pct)

    last_excel_r = 4 + len(data_only)
    tot_i = 4 + len(data_only)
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
        ws.write_formula(tot_i, ci, f"=SUM({col_ltr}5:{col_ltr}{last_excel_r})", fmt)

    for ci, num_c, den_c, fmt in [
        (3, "E", "C", f_tb_c), (7, "I", "G", f_tb_c), (11, "M", "K", f_tb_c), (15, "Q", "O", f_tb_c),
        (19, "U", "S", f_tp_c), (23, "Y", "W", f_tp_c), (31, "AG", "AE", f_ts_c), (33, "AI", "AE", f_tg_c),
    ]:
        ws.write_formula(tot_i, ci, f'=IFERROR({num_c}{tr}/{den_c}{tr},"")', fmt)

    ws.write_formula(tot_i, 36, f"=IFERROR(ROUND(AJ{tr}/AI{tr},4),0)", f_tg_p)
    ws.write_formula(tot_i, 37, f"=IFERROR((U{tr}+Y{tr})/(E{tr}+I{tr}+M{tr}+Q{tr}),0)", f_tg_p)

    f_pos = wb.add_format({"bg_color": "#00B050", "font_color": "#FFFFFF", "bold": True})
    f_neg = wb.add_format({"bg_color": "#FF0000", "font_color": "#FFFFFF", "bold": True})
    ws.conditional_format(4, 36, tot_i, 36, {"type": "cell", "criteria": ">", "value": 0, "format": f_pos})
    ws.conditional_format(4, 36, tot_i, 36, {"type": "cell", "criteria": "<", "value": 0, "format": f_neg})

    ws.set_column(0, 0, 24)
    for c in range(1, 38):
        ws.set_column(c, c, 9 if c in [1, 5, 9, 13, 17, 21, 29] else (11 if c in [2, 6, 10, 14, 18, 22, 25, 30, 36, 37] else (13 if c in [3, 7, 11, 15, 19, 23, 31, 33] else 16)))
    ws.freeze_panes(4, 1)
    wb.close()
    return output.getvalue()


# ==============================================================================
# OPTION 1: 100% FORMULA-BASED FULL WORKBOOK GENERATOR (NO TEMPLATE NEEDED!)
# ==============================================================================
def _write_raw_sheet(wb, sheet_name: str, df: pd.DataFrame, cols: list, date_cols: set) -> int:
    """Writes a clean raw data sheet and returns the last Excel row number (>=2)."""
    ws = wb.add_worksheet(sheet_name)
    f_hdr = wb.add_format({"font_name": "Century Gothic", "font_size": 10, "bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "border": 1})
    f_dt = wb.add_format({"font_name": "Century Gothic", "font_size": 9, "num_format": "yyyy-mm-dd"})

    for ci, col in enumerate(cols):
        ws.write(0, ci, col, f_hdr)
        ws.set_column(ci, ci, 14)

    if df.empty:
        # Write 1 blank row so Excel SUMIFS ranges ($A$2:$A$2) stay 100% valid
        for ci in range(len(cols)):
            ws.write_blank(1, ci, None)
        return 2

    df_al = df.copy()
    for c in cols:
        if c not in df_al.columns:
            df_al[c] = ""
    df_al = df_al[cols]

    for r_idx, row_vals in enumerate(df_al.values.tolist(), start=1):
        for c_idx, val in enumerate(row_vals):
            cname = cols[c_idx]
            if val is None or (isinstance(val, float) and np.isnan(val)) or str(val) in ("", "NaT", "nan", "None"):
                continue
            if cname in date_cols:
                dt = pd.to_datetime(val, errors="coerce")
                if pd.notna(dt):
                    ws.write_datetime(r_idx, c_idx, dt.to_pydatetime(), f_dt)
                else:
                    ws.write(r_idx, c_idx, str(val))
            elif isinstance(val, (int, float, np.integer, np.floating)):
                ws.write_number(r_idx, c_idx, float(val))
            else:
                ws.write_string(r_idx, c_idx, str(val))

    ws.autofilter(0, 0, len(df_al), len(cols) - 1)
    ws.freeze_panes(1, 1)
    return len(df_al) + 1


def generate_full_formula_workbook(
    df_io: pd.DataFrame,
    df_reval: pd.DataFrame,
    df_wl: pd.DataFrame,
    df_manual: pd.DataFrame,
    active_month: str,
) -> bytes:
    """
    Option 1: Builds a complete 9-sheet Excel workbook from scratch with ZERO template.
    Every summary/report sheet uses 100% LIVE Excel SUMIFS/COUNTIFS formulas!
    """
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {"in_memory": True, "nan_inf_to_errors": True})

    # Shared styles
    bf = {"font_name": "Century Gothic", "font_size": 10}
    bdr = {"border": 1, "border_color": "#808080"}

    def mf(bg=None, fg="#000000", bold=False, align="right", nf=None, tb=1, bb=1):
        d = {**bf, **bdr, "font_color": fg, "bold": bold, "align": align, "valign": "vcenter", "top": tb, "bottom": bb}
        if bg: d["bg_color"] = bg
        if nf: d["num_format"] = nf
        return wb.add_format(d)

    NF_I, NF_W, NF_P = "#,##0", "#,##0.00", "0.00%"
    NF_C = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'

    f_ban = wb.add_format({**bf, "font_size": 14, "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F4E78", "align": "center", "valign": "vcenter"})
    f_sub = wb.add_format({**bf, "font_size": 11, "bold": True, "font_color": "#1F4E78", "bg_color": "#D9E1F2", "align": "left", "valign": "vcenter", "border": 1})
    f_hdr = mf("#4472C4", "#FFFFFF", True, "center")
    f_txt = mf("#FFFFFF", "#1F4E78", True, "left")
    f_num_i, f_num_w, f_num_c, f_num_p = mf("#FFFFFF", "#000000", False, "right", NF_I), mf("#FFFFFF", "#000000", False, "right", NF_W), mf("#FFFFFF", "#000000", False, "right", NF_C), mf("#FFFFFF", "#000000", False, "right", NF_P)
    f_tot_t = mf("#D9E1F2", "#000000", True, "left", None, 2, 2)
    f_tot_i, f_tot_w, f_tot_c, f_tot_p = mf("#D9E1F2", "#000000", True, "right", NF_I, 2, 2), mf("#D9E1F2", "#000000", True, "right", NF_W, 2, 2), mf("#D9E1F2", "#000000", True, "right", NF_C, 2, 2), mf("#D9E1F2", "#000000", True, "right", NF_P, 2, 2)
    f_pos = wb.add_format({"bg_color": "#00B050", "font_color": "#FFFFFF", "bold": True})
    f_neg = wb.add_format({"bg_color": "#FF0000", "font_color": "#FFFFFF", "bold": True})

    # Prepare aligned DataFrames & exact row counts
    reval_al = df_reval.copy() if not df_reval.empty else pd.DataFrame(columns=REVAL_COLS_26)
    if not reval_al.empty:
        if "Column1" in reval_al.columns and "Revaluation Date" not in reval_al.columns:
            reval_al["Revaluation Date"] = reval_al["Column1"]
        if "Cut_G" not in reval_al.columns: reval_al["Cut_G"] = reval_al.get("Cut", "")
        if "Fluo" not in reval_al.columns: reval_al["Fluo"] = ""

    io_lr = max(2, len(df_io) + 1)
    rev_lr = max(2, len(reval_al) + 1)
    wl_lr = max(2, len(df_wl) + 1)

    IO = "'Inward & Outward Details'"
    RV = "'Revaluation Details'"
    WL = "'Weight Loss'"

    # Handler list (ordered)
    present_h = [h for h in df_io["Handler"].unique() if str(h).strip()] if not df_io.empty else []
    handlers = [h for h in DEFAULT_HANDLERS if h in present_h] + [h for h in sorted(present_h) if h not in DEFAULT_HANDLERS]
    if not handlers:
        handlers = DEFAULT_HANDLERS.copy()

    # Manual Expense / Interest maps for active month
    exp_map, int_map = {}, {}
    if not df_manual.empty:
        mm = df_manual[df_manual["Month"] == active_month]
        exp_map = mm.set_index("Handler")["Expense ($)"].to_dict()
        int_map = mm.set_index("Handler")["Interest ($)"].to_dict()

    # ==========================================================================
    # SHEET 1: LEDGER (100% LIVE SUMIFS LINKED TO RAW DATA SHEETS)
    # ==========================================================================
    ws_led = wb.add_worksheet("Ledger")
    ws_led.hide_gridlines(2)
    f_h_col = mf("#D9E1F2", "#000000", True, "center")
    f_gb1, f_gb2 = mf("#DDEBF7", "#1F4E78", True, "center"), mf("#5B9BD5", "#000000", True, "center")
    f_gp1, f_gp2 = mf("#F8CBAD", "#9C0006", True, "center"), mf("#F4B084", "#000000", True, "center")
    f_glb, f_gst = mf("#D9E1F2", "#1F4E78", True, "center"), mf("#8EA9DB", "#000000", True, "center")
    f_ggr, f_glg = mf("#A9D08E", "#000000", True, "center"), mf("#C6E0B4", "#000000", True, "center")
    f_b_i, f_b_w, f_b_c = mf("#EFF5FB", "#1F4E78", False, "right", NF_I), mf("#EFF5FB", "#1F4E78", False, "right", NF_W), mf("#EFF5FB", "#1F4E78", False, "right", NF_C)
    f_p_i, f_p_w, f_p_c = mf("#FDF2EB", "#9C0006", False, "right", NF_I), mf("#FDF2EB", "#9C0006", False, "right", NF_W), mf("#FDF2EB", "#9C0006", False, "right", NF_C)
    f_s_i, f_s_w, f_s_c = mf("#E8EEF8", "#1F4E78", False, "right", NF_I), mf("#E8EEF8", "#1F4E78", False, "right", NF_W), mf("#E8EEF8", "#1F4E78", False, "right", NF_C)
    f_g_c, f_g_p = mf("#EDF6E8", "#000000", False, "right", NF_C), mf("#EDF6E8", "#000000", False, "right", NF_P)
    f_th = mf("#5B9BD5", "#000000", True, "left", None, 2, 2)
    f_tb_i, f_tb_w, f_tb_c = mf("#5B9BD5", "#000000", True, "right", NF_I, 2, 2), mf("#5B9BD5", "#000000", True, "right", NF_W, 2, 2), mf("#5B9BD5", "#000000", True, "right", NF_C, 2, 2)
    f_tp_i, f_tp_w, f_tp_c = mf("#F4B084", "#9C0006", True, "right", NF_I, 2, 2), mf("#F4B084", "#9C0006", True, "right", NF_W, 2, 2), mf("#F4B084", "#9C0006", True, "right", NF_C, 2, 2)
    f_ts_i, f_ts_w, f_ts_c = mf("#8EA9DB", "#000000", True, "right", NF_I, 2, 2), mf("#8EA9DB", "#000000", True, "right", NF_W, 2, 2), mf("#8EA9DB", "#000000", True, "right", NF_C, 2, 2)
    f_tg_c, f_tg_p = mf("#A9D08E", "#000000", True, "right", NF_C, 2, 2), mf("#A9D08E", "#000000", True, "right", NF_P, 2, 2)

    ws_led.set_row(1, 26)
    ws_led.merge_range(1, 0, 1, 37, f"Ledger — {active_month} (100% Live SUMIFS Formulas)", f_ban)
    ws_led.set_row(2, 22)
    ws_led.write(2, 0, "", f_h_col)
    for sc, ec, t, fm in [
        (1, 4, "Opening", f_gb1), (5, 8, "Purchase", f_gb1), (9, 12, "New Inward", f_gb1), (13, 16, "Transfer (+)", f_gb1),
        (17, 20, "Sales Invoice", f_gp1), (21, 24, "Transfer (-)", f_gp1),
        (29, 32, "Closing (Effective)", f_gst), (33, 34, "Closing (Current)", f_ggr), (35, 36, "Actual P/L", f_ggr),
    ]:
        ws_led.merge_range(2, sc, 2, ec, t, fm)
    ws_led.write(2, 25, "Weight Loss (-)", f_gp1); ws_led.write(2, 26, "Expense (+)", f_glb)
    ws_led.write(2, 27, "Interest (+)", f_glb); ws_led.write(2, 28, "Stock Revaluation (+/-)", f_gp1)
    ws_led.write(2, 37, "Sale %", f_glg)

    ws_led.set_row(3, 20)
    ws_led.write(3, 0, active_month, f_h_col)
    sub4 = ["Pcs", "Weight", "$/Cts", "Amount $"]
    for bs in [1, 5, 9, 13]:
        for i, l in enumerate(sub4): ws_led.write(3, bs + i, l, f_gb2)
    for bs in [17, 21]:
        for i, l in enumerate(sub4): ws_led.write(3, bs + i, l, f_gp2)
    ws_led.write(3, 25, "Cts", f_gp2); ws_led.write(3, 26, "Amount $", f_gb2); ws_led.write(3, 27, "Amount $", f_gb2); ws_led.write(3, 28, "Amount $", f_gp2)
    for i, l in enumerate(sub4): ws_led.write(3, 29 + i, l, f_gst)
    ws_led.write(3, 33, "$/Cts", f_ggr); ws_led.write(3, 34, "Amount $", f_ggr)
    ws_led.write(3, 35, "P/L Amount $", f_ggr); ws_led.write(3, 36, "P/L %", f_ggr); ws_led.write(3, 37, "Sale %", f_glg)

    def io_sumifs(sum_col, row_er, status_cell):
        return f"=IFERROR(SUMIFS({IO}!${sum_col}$2:${sum_col}${io_lr},{IO}!$N$2:$N${io_lr},$A{row_er},{IO}!$R$2:$R${io_lr},$A$4,{IO}!$P$2:$P${io_lr},{status_cell}),0)"

    for idx, h in enumerate(handlers):
        ri = 4 + idx
        er = ri + 1
        ws_led.set_row(ri, 19)
        ws_led.write(ri, 0, h, f_txt)

        # Opening (B..E), Purchase (F..I), New Inward (J..M), Transfer (+) (N..Q)
        for bs, hdr_ref in [(1, "B$3"), (5, "F$3"), (9, "J$3"), (13, "N$3")]:
            c_wt = xlsxwriter.utility.xl_col_to_name(bs + 1)
            c_am = xlsxwriter.utility.xl_col_to_name(bs + 3)
            ws_led.write_formula(ri, bs,     io_sumifs("O", er, hdr_ref), f_b_i)
            ws_led.write_formula(ri, bs + 1, io_sumifs("C", er, hdr_ref), f_b_w)
            ws_led.write_formula(ri, bs + 2, f'=IFERROR({c_am}{er}/{c_wt}{er},"")', f_b_c)
            ws_led.write_formula(ri, bs + 3, io_sumifs("K", er, hdr_ref), f_b_c)

        # Sales Invoice (R..U), Transfer (-) (V..Y) — Amount from Col L (Sale/Sold Amount $)
        for bs, hdr_ref in [(17, "R$3"), (21, "V$3")]:
            c_wt = xlsxwriter.utility.xl_col_to_name(bs + 1)
            c_am = xlsxwriter.utility.xl_col_to_name(bs + 3)
            ws_led.write_formula(ri, bs,     io_sumifs("O", er, hdr_ref), f_p_i)
            ws_led.write_formula(ri, bs + 1, io_sumifs("C", er, hdr_ref), f_p_w)
            ws_led.write_formula(ri, bs + 2, f'=IFERROR({c_am}{er}/{c_wt}{er},"")', f_p_c)
            ws_led.write_formula(ri, bs + 3, io_sumifs("L", er, hdr_ref), f_p_c)

        # Weight Loss (Z), Expense (AA), Interest (AB), Revaluation (AC)
        ws_led.write_formula(ri, 25, f"=IFERROR(SUMIFS({WL}!$U$2:$U${wl_lr},{WL}!$Y$2:$Y${wl_lr},$A$4,{WL}!$X$2:$X${wl_lr},$A{er}),0)", f_p_w)
        ws_led.write_number(ri, 26, float(exp_map.get(h, 0.0)), f_b_c)
        ws_led.write_number(ri, 27, float(int_map.get(h, 0.0)), f_b_c)
        ws_led.write_formula(ri, 28, f"=IFERROR(SUMIFS({RV}!$N$2:$N${rev_lr},{RV}!$C$2:$C${rev_lr},$A{er},{RV}!$A$2:$A${rev_lr},$A$4),0)", f_p_c)

        # Closing Effective (AD..AG)
        ws_led.write_formula(ri, 29, f"=IFERROR(B{er}+F{er}+J{er}+N{er}-R{er}-V{er},0)", f_s_i)
        ws_led.write_formula(ri, 30, f"=IFERROR(C{er}+G{er}+K{er}+O{er}-S{er}-W{er}-Z{er},0)", f_s_w)
        ws_led.write_formula(ri, 31, f'=IFERROR(AG{er}/AE{er},"")', f_s_c)
        ws_led.write_formula(ri, 32, f"=IFERROR(E{er}+I{er}+M{er}+Q{er}-U{er}-Y{er}-AA{er}+AB{er},0)", f_s_c)

        # Closing Current (AH..AI) linked via Cl. Month (Col S)
        ws_led.write_formula(ri, 33, f'=IFERROR(AI{er}/AE{er},"")', f_g_c)
        ws_led.write_formula(ri, 34, f"=IFERROR(SUMIFS({IO}!$K$2:$K${io_lr},{IO}!$S$2:$S${io_lr},$A$4,{IO}!$N$2:$N${io_lr},$A{er},{IO}!$P$2:$P${io_lr},$B$3),0)", f_g_c)

        # Actual P/L & Sale % (AJ..AL)
        ws_led.write_formula(ri, 35, f"=IF(AI{er}>0,IFERROR(AI{er}-AG{er},0),0)", f_g_c)
        ws_led.write_formula(ri, 36, f"=IFERROR(ROUND(AJ{er}/AI{er},4),0)", f_g_p)
        ws_led.write_formula(ri, 37, f"=IFERROR((U{er}+Y{er})/(E{er}+I{er}+M{er}+Q{er}),0)", f_g_p)

    # Ledger Total Row
    l_last = 4 + len(handlers)
    ti = 4 + len(handlers)
    tr = ti + 1
    ws_led.set_row(ti, 21)
    ws_led.write(ti, 0, "Total", f_th)
    for ci, cl, fm in [
        (1, "B", f_tb_i), (2, "C", f_tb_w), (4, "E", f_tb_c), (5, "F", f_tb_i), (6, "G", f_tb_w), (8, "I", f_tb_c),
        (9, "J", f_tb_i), (10, "K", f_tb_w), (12, "M", f_tb_c), (13, "N", f_tb_i), (14, "O", f_tb_w), (16, "Q", f_tb_c),
        (17, "R", f_tp_i), (18, "S", f_tp_w), (20, "U", f_tp_c), (21, "V", f_tp_i), (22, "W", f_tp_w), (24, "Y", f_tp_c),
        (25, "Z", f_tp_w), (26, "AA", f_tb_c), (27, "AB", f_tb_c), (28, "AC", f_tp_c),
        (29, "AD", f_ts_i), (30, "AE", f_ts_w), (32, "AG", f_ts_c), (34, "AI", f_tg_c), (35, "AJ", f_tg_c),
    ]:
        ws_led.write_formula(ti, ci, f"=SUM({cl}5:{cl}{l_last})", fm)
    for ci, nc, dc, fm in [
        (3, "E", "C", f_tb_c), (7, "I", "G", f_tb_c), (11, "M", "K", f_tb_c), (15, "Q", "O", f_tb_c),
        (19, "U", "S", f_tp_c), (23, "Y", "W", f_tp_c), (31, "AG", "AE", f_ts_c), (33, "AI", "AE", f_tg_c),
    ]:
        ws_led.write_formula(ti, ci, f'=IFERROR({nc}{tr}/{dc}{tr},"")', fm)
    ws_led.write_formula(ti, 36, f"=IFERROR(ROUND(AJ{tr}/AI{tr},4),0)", f_tg_p)
    ws_led.write_formula(ti, 37, f"=IFERROR((U{tr}+Y{tr})/(E{tr}+I{tr}+M{tr}+Q{tr}),0)", f_tg_p)
    ws_led.conditional_format(4, 36, ti, 36, {"type": "cell", "criteria": ">", "value": 0, "format": f_pos})
    ws_led.conditional_format(4, 36, ti, 36, {"type": "cell", "criteria": "<", "value": 0, "format": f_neg})
    ws_led.set_column(0, 0, 24)
    for c in range(1, 38):
        ws_led.set_column(c, c, 9 if c in [1, 5, 9, 13, 17, 21, 29] else (11 if c in [2, 6, 10, 14, 18, 22, 25, 30, 36, 37] else (13 if c in [3, 7, 11, 15, 19, 23, 31, 33] else 16)))
    ws_led.freeze_panes(4, 1)

    # ==========================================================================
    # SHEET 2: GOODS IN-OUT SUMMARY (12 MONTHS LIVE SUMIFS)
    # ==========================================================================
    ws_gio = wb.add_worksheet("Goods In-Out Summary")
    ws_gio.hide_gridlines(2)
    ws_gio.set_row(1, 25)
    ws_gio.merge_range(1, 0, 1, 16, "Goods In-Out Summary (Live Monthly Movement)", f_ban)
    ws_gio.set_row(2, 20)
    ws_gio.write(2, 0, "Month", f_hdr)
    ws_gio.merge_range(2, 1, 2, 3, "Opening", f_gb1)
    ws_gio.merge_range(2, 4, 2, 6, "Inward", f_gb1)
    ws_gio.merge_range(2, 7, 2, 11, "Outward", f_gp1)
    ws_gio.merge_range(2, 12, 2, 14, "Balance", f_gst)
    ws_gio.merge_range(2, 15, 2, 16, "Current Stock", f_ggr)

    gio_sub = ["Month", "Pcs", "Weight", "Cost Amt $", "Pcs", "Weight", "Cost Amt $",
               "Pcs", "Weight", "Cost Amt $", "Sold Amt $", "P/L $", "Pcs", "Weight", "Cost Amt $", "Cost Amt $", "P/L %"]
    for ci, lbl in enumerate(gio_sub):
        ws_gio.write(3, ci, lbl, f_hdr)

    for idx, m in enumerate(MONTHS_LIST):
        ri = 4 + idx
        er = ri + 1
        ws_gio.write(ri, 0, m, f_txt)
        # Opening (Status Type = "Opening")
        ws_gio.write_formula(ri, 1, f'=IFERROR(SUMIFS({IO}!$O$2:$O${io_lr},{IO}!$R$2:$R${io_lr},$A{er},{IO}!$Q$2:$Q${io_lr},"Opening"),0)', f_num_i)
        ws_gio.write_formula(ri, 2, f'=IFERROR(SUMIFS({IO}!$C$2:$C${io_lr},{IO}!$R$2:$R${io_lr},$A{er},{IO}!$Q$2:$Q${io_lr},"Opening"),0)', f_num_w)
        ws_gio.write_formula(ri, 3, f'=IFERROR(SUMIFS({IO}!$K$2:$K${io_lr},{IO}!$R$2:$R${io_lr},$A{er},{IO}!$Q$2:$Q${io_lr},"Opening"),0)', f_num_c)
        # Inward (Status Type = "Inward")
        ws_gio.write_formula(ri, 4, f'=IFERROR(SUMIFS({IO}!$O$2:$O${io_lr},{IO}!$R$2:$R${io_lr},$A{er},{IO}!$Q$2:$Q${io_lr},"Inward"),0)', f_num_i)
        ws_gio.write_formula(ri, 5, f'=IFERROR(SUMIFS({IO}!$C$2:$C${io_lr},{IO}!$R$2:$R${io_lr},$A{er},{IO}!$Q$2:$Q${io_lr},"Inward"),0)', f_num_w)
        ws_gio.write_formula(ri, 6, f'=IFERROR(SUMIFS({IO}!$K$2:$K${io_lr},{IO}!$R$2:$R${io_lr},$A{er},{IO}!$Q$2:$Q${io_lr},"Inward"),0)', f_num_c)
        # Outward (Status Type = "Outward")
        ws_gio.write_formula(ri, 7,  f'=IFERROR(SUMIFS({IO}!$O$2:$O${io_lr},{IO}!$R$2:$R${io_lr},$A{er},{IO}!$Q$2:$Q${io_lr},"Outward"),0)', f_num_i)
        ws_gio.write_formula(ri, 8,  f'=IFERROR(SUMIFS({IO}!$C$2:$C${io_lr},{IO}!$R$2:$R${io_lr},$A{er},{IO}!$Q$2:$Q${io_lr},"Outward"),0)', f_num_w)
        ws_gio.write_formula(ri, 9,  f'=IFERROR(SUMIFS({IO}!$K$2:$K${io_lr},{IO}!$R$2:$R${io_lr},$A{er},{IO}!$Q$2:$Q${io_lr},"Outward"),0)', f_num_c)
        ws_gio.write_formula(ri, 10, f'=IFERROR(SUMIFS({IO}!$L$2:$L${io_lr},{IO}!$R$2:$R${io_lr},$A{er},{IO}!$Q$2:$Q${io_lr},"Outward"),0)', f_num_c)
        ws_gio.write_formula(ri, 11, f"=K{er}-J{er}", f_num_c)
        # Balance
        ws_gio.write_formula(ri, 12, f"=B{er}+E{er}-H{er}", f_num_i)
        ws_gio.write_formula(ri, 13, f"=C{er}+F{er}-I{er}", f_num_w)
        ws_gio.write_formula(ri, 14, f"=D{er}+G{er}-J{er}", f_num_c)
        # Current Stock (Next Month Opening where Cl. Month == A{er})
        ws_gio.write_formula(ri, 15, f'=IFERROR(SUMIFS({IO}!$K$2:$K${io_lr},{IO}!$S$2:$S${io_lr},$A{er},{IO}!$P$2:$P${io_lr},"Opening"),0)', f_num_c)
        ws_gio.write_formula(ri, 16, f"=IFERROR(L{er}/J{er},0)", f_num_p)

    ws_gio.set_column(0, 0, 15)
    for c in range(1, 17): ws_gio.set_column(c, c, 14)
    ws_gio.freeze_panes(4, 1)

    # ==========================================================================
    # SHEET 3: TOTAL STOCK.REVALUATION (HANDLER-WISE P/L VS REVALUATION)
    # ==========================================================================
    ws_tsr = wb.add_worksheet("TOTAL STOCK.REVALUATION")
    ws_tsr.hide_gridlines(2)
    ws_tsr.set_row(1, 25)
    ws_tsr.merge_range(1, 0, 1, 10, f"TOTAL STOCK & REVALUATION IMPACT — {active_month}", f_ban)
    tsr_hdrs = [
        "Handler", "Pcs", "Weight", "Cost Amount $", "Sold Amount $",
        "P/L Amount $", "P/L %", "Stock Revaluation (+/-) $",
        "Profit Margin Impact %", "P/L Comp With S.REV $", "Net P/L %"
    ]
    for ci, lbl in enumerate(tsr_hdrs):
        ws_tsr.write(3, ci, lbl, f_hdr)

    for idx, h in enumerate(handlers):
        ri = 4 + idx
        er = ri + 1
        ws_tsr.write(ri, 0, h, f_txt)
        ws_tsr.write_formula(ri, 1, f'=IFERROR(SUMIFS({IO}!$O$2:$O${io_lr},{IO}!$N$2:$N${io_lr},$A{er},{IO}!$R$2:$R${io_lr},"{active_month}",{IO}!$Q$2:$Q${io_lr},"Outward"),0)', f_num_i)
        ws_tsr.write_formula(ri, 2, f'=IFERROR(SUMIFS({IO}!$C$2:$C${io_lr},{IO}!$N$2:$N${io_lr},$A{er},{IO}!$R$2:$R${io_lr},"{active_month}",{IO}!$Q$2:$Q${io_lr},"Outward"),0)', f_num_w)
        ws_tsr.write_formula(ri, 3, f'=IFERROR(SUMIFS({IO}!$K$2:$K${io_lr},{IO}!$N$2:$N${io_lr},$A{er},{IO}!$R$2:$R${io_lr},"{active_month}",{IO}!$Q$2:$Q${io_lr},"Outward"),0)', f_num_c)
        ws_tsr.write_formula(ri, 4, f'=IFERROR(SUMIFS({IO}!$L$2:$L${io_lr},{IO}!$N$2:$N${io_lr},$A{er},{IO}!$R$2:$R${io_lr},"{active_month}",{IO}!$Q$2:$Q${io_lr},"Outward"),0)', f_num_c)
        ws_tsr.write_formula(ri, 5, f"=E{er}-D{er}", f_num_c)
        ws_tsr.write_formula(ri, 6, f"=IFERROR(F{er}/D{er},0)", f_num_p)
        ws_tsr.write_formula(ri, 7, f'=IFERROR(SUMIFS({RV}!$N$2:$N${rev_lr},{RV}!$C$2:$C${rev_lr},$A{er},{RV}!$A$2:$A${rev_lr},"{active_month}"),0)', f_num_c)
        ws_tsr.write_formula(ri, 8, f"=IFERROR(H{er}/E{er},0)", f_num_p)
        ws_tsr.write_formula(ri, 9, f"=F{er}+H{er}", f_num_c)
        ws_tsr.write_formula(ri, 10, f"=IFERROR(J{er}/E{er},0)", f_num_p)

    t_ri = 4 + len(handlers)
    t_er = t_ri + 1
    ws_tsr.write(t_ri, 0, "Total", f_tot_t)
    for ci, cl, fm in [(1, "B", f_tot_i), (2, "C", f_tot_w), (3, "D", f_tot_c), (4, "E", f_tot_c), (5, "F", f_tot_c), (7, "H", f_tot_c), (9, "J", f_tot_c)]:
        ws_tsr.write_formula(t_ri, ci, f"=SUM({cl}5:{cl}{t_ri})", fm)
    ws_tsr.write_formula(t_ri, 6, f"=IFERROR(F{t_er}/D{t_er},0)", f_tot_p)
    ws_tsr.write_formula(t_ri, 8, f"=IFERROR(H{t_er}/E{t_er},0)", f_tot_p)
    ws_tsr.write_formula(t_ri, 10, f"=IFERROR(J{t_er}/E{t_er},0)", f_tot_p)
    ws_tsr.conditional_format(4, 10, t_ri, 10, {"type": "cell", "criteria": ">", "value": 0, "format": f_pos})
    ws_tsr.conditional_format(4, 10, t_ri, 10, {"type": "cell", "criteria": "<", "value": 0, "format": f_neg})
    ws_tsr.set_column(0, 0, 24)
    for c in range(1, 11): ws_tsr.set_column(c, c, 16)

    # ==========================================================================
    # SHEET 4: STOCK SUMMARY (MULTI-BLOCK LIVE SUMIFS REPLACING PIVOTS)
    # ==========================================================================
    ws_ss = wb.add_worksheet("Stock Summary")
    ws_ss.hide_gridlines(2)
    ws_ss.set_row(1, 25)
    ws_ss.merge_range(1, 0, 1, 16, f"Stock Summary — Closing of {active_month} (100% Live Formulas)", f_ban)

    # Determine whether closing stock exists (Cl. Month == active_month), else fallback to Opening of active_month
    has_closing = (not df_io.empty) and ((df_io["Cl. Month"] == active_month) & (df_io["Status"] == "Opening")).any()
    stk_month_col = "S" if has_closing else "R"
    stk_subset = df_io[(df_io["Cl. Month" if has_closing else "Month"] == active_month) & (df_io["Status"] == "Opening")] if not df_io.empty else pd.DataFrame()

    def write_summary_block(ws, start_row, start_col, title, group_col_name, io_col_ltr, items):
        ws.merge_range(start_row, start_col, start_row, start_col + 4, title, f_sub)
        for i, h_lbl in enumerate([group_col_name, "Stones", "Weight", "$ / Cts", "Amount $"]):
            ws.write(start_row + 1, start_col + i, h_lbl, f_hdr)
        first_er = start_row + 3
        c_lbl = xlsxwriter.utility.xl_col_to_name(start_col)
        c_wt = xlsxwriter.utility.xl_col_to_name(start_col + 2)
        c_am = xlsxwriter.utility.xl_col_to_name(start_col + 4)

        for idx, item in enumerate(items):
            r_i = start_row + 2 + idx
            er = r_i + 1
            ws.write(r_i, start_col, item, f_txt)
            ws.write_formula(r_i, start_col + 1, f'=IFERROR(SUMIFS({IO}!$O$2:$O${io_lr},{IO}!${io_col_ltr}$2:${io_col_ltr}${io_lr},{c_lbl}{er},{IO}!${stk_month_col}$2:${stk_month_col}${io_lr},"{active_month}",{IO}!$P$2:$P${io_lr},"Opening"),0)', f_num_i)
            ws.write_formula(r_i, start_col + 2, f'=IFERROR(SUMIFS({IO}!$C$2:$C${io_lr},{IO}!${io_col_ltr}$2:${io_col_ltr}${io_lr},{c_lbl}{er},{IO}!${stk_month_col}$2:${stk_month_col}${io_lr},"{active_month}",{IO}!$P$2:$P${io_lr},"Opening"),0)', f_num_w)
            ws.write_formula(r_i, start_col + 3, f'=IFERROR({c_am}{er}/{c_wt}{er},0)', f_num_c)
            ws.write_formula(r_i, start_col + 4, f'=IFERROR(SUMIFS({IO}!$K$2:$K${io_lr},{IO}!${io_col_ltr}$2:${io_col_ltr}${io_lr},{c_lbl}{er},{IO}!${stk_month_col}$2:${stk_month_col}${io_lr},"{active_month}",{IO}!$P$2:$P${io_lr},"Opening"),0)', f_num_c)

        tot_r = start_row + 2 + len(items)
        tot_er = tot_r + 1
        last_er = tot_r
        ws.write(tot_r, start_col, "Total", f_tot_t)
        c_st = xlsxwriter.utility.xl_col_to_name(start_col + 1)
        ws.write_formula(tot_r, start_col + 1, f"=SUM({c_st}{first_er}:{c_st}{last_er})", f_tot_i)
        ws.write_formula(tot_r, start_col + 2, f"=SUM({c_wt}{first_er}:{c_wt}{last_er})", f_tot_w)
        ws.write_formula(tot_r, start_col + 3, f"=IFERROR({c_am}{tot_er}/{c_wt}{tot_er},0)", f_tot_c)
        ws.write_formula(tot_r, start_col + 4, f"=SUM({c_am}{first_er}:{c_am}{last_er})", f_tot_c)
        return tot_r + 3

    def top_vals(col_name, fallback):
        if stk_subset.empty or col_name not in stk_subset.columns:
            return fallback
        vals = [v for v in stk_subset[col_name].dropna().astype(str).unique().tolist() if v.strip()]
        return sorted(vals)[:20] if vals else fallback

    # Left Column Blocks (Col A..E): Handler, Shape
    r_next = write_summary_block(ws_ss, 3, 0, "Handler Wise Stock", "Handler", "N", handlers)
    write_summary_block(ws_ss, r_next, 0, "Shape Wise Stock", "Shape", "B", top_vals("Shape", ["RBC", "Oval", "Pear", "Emerald"]))
    # Middle Column Blocks (Col G..K): Color, Cut Group
    r_mid = write_summary_block(ws_ss, 3, 6, "Color Wise Stock", "Color", "D", top_vals("Color", ["D", "E", "F", "G", "H", "I", "J"]))
    write_summary_block(ws_ss, r_mid, 6, "Cut Group Wise Stock", "Cut Group", "T", top_vals("Cut Group", ["3EX", "EX", "VG", "-"]))
    # Right Column Blocks (Col M..Q): Clarity, Size
    r_rgt = write_summary_block(ws_ss, 3, 12, "Clarity Wise Stock", "Clarity", "E", top_vals("Clarity", ["IF", "VVS1", "VVS2", "VS1", "VS2", "SI1", "SI2"]))
    write_summary_block(ws_ss, r_rgt, 12, "Size Wise Stock", "Size", "U", top_vals("Size", ["0.18 UP", "0.30 UP", "0.50 UP", "1.00 UP"]))

    for base_c in [0, 6, 12]:
        ws_ss.set_column(base_c, base_c, 22)
        ws_ss.set_column(base_c + 1, base_c + 2, 11)
        ws_ss.set_column(base_c + 3, base_c + 4, 15)
        ws_ss.set_column(base_c + 5, base_c + 5, 3)

    # ==========================================================================
    # SHEET 5: REVALUATION BREAKUP (LIVE SUMIFS / COUNTIFS)
    # ==========================================================================
    ws_rb = wb.add_worksheet("Revaluation Breakup")
    ws_rb.hide_gridlines(2)
    ws_rb.set_row(1, 25)
    ws_rb.merge_range(1, 0, 1, 6, f"Stock Revaluation Breakup — {active_month}", f_ban)
    rb_hdrs = ["Handler", "Stones", "Dia. Cts", "Old Cost Amt $", "New Cost Amt $", "PL Amount $", "PL %"]
    for ci, lbl in enumerate(rb_hdrs):
        ws_rb.write(3, ci, lbl, f_hdr)

    for idx, h in enumerate(handlers):
        ri = 4 + idx
        er = ri + 1
        ws_rb.write(ri, 0, h, f_txt)
        ws_rb.write_formula(ri, 1, f'=IFERROR(COUNTIFS({RV}!$C$2:$C${rev_lr},$A{er},{RV}!$A$2:$A${rev_lr},"{active_month}"),0)', f_num_i)
        ws_rb.write_formula(ri, 2, f'=IFERROR(SUMIFS({RV}!$E$2:$E${rev_lr},{RV}!$C$2:$C${rev_lr},$A{er},{RV}!$A$2:$A${rev_lr},"{active_month}"),0)', f_num_w)
        ws_rb.write_formula(ri, 3, f'=IFERROR(SUMIFS({RV}!$I$2:$I${rev_lr},{RV}!$C$2:$C${rev_lr},$A{er},{RV}!$A$2:$A${rev_lr},"{active_month}"),0)', f_num_c)
        ws_rb.write_formula(ri, 4, f'=IFERROR(SUMIFS({RV}!$M$2:$M${rev_lr},{RV}!$C$2:$C${rev_lr},$A{er},{RV}!$A$2:$A${rev_lr},"{active_month}"),0)', f_num_c)
        ws_rb.write_formula(ri, 5, f'=IFERROR(SUMIFS({RV}!$N$2:$N${rev_lr},{RV}!$C$2:$C${rev_lr},$A{er},{RV}!$A$2:$A${rev_lr},"{active_month}"),0)', f_num_c)
        ws_rb.write_formula(ri, 6, f"=IFERROR(F{er}/D{er},0)", f_num_p)

    rb_t = 4 + len(handlers)
    rb_er = rb_t + 1
    ws_rb.write(rb_t, 0, "Total", f_tot_t)
    for ci, cl, fm in [(1, "B", f_tot_i), (2, "C", f_tot_w), (3, "D", f_tot_c), (4, "E", f_tot_c), (5, "F", f_tot_c)]:
        ws_rb.write_formula(rb_t, ci, f"=SUM({cl}5:{cl}{rb_t})", fm)
    ws_rb.write_formula(rb_t, 6, f"=IFERROR(F{rb_er}/D{rb_er},0)", f_tot_p)
    ws_rb.set_column(0, 0, 24)
    for c in range(1, 7): ws_rb.set_column(c, c, 16)

    # ==========================================================================
    # SHEET 6: Y-O-Y COMPARISON (HISTORICAL + LIVE 2026-27)
    # ==========================================================================
    ws_yoy = wb.add_worksheet("Y-O-Y Comparison")
    ws_yoy.hide_gridlines(2)
    ws_yoy.set_row(1, 25)
    ws_yoy.merge_range(1, 0, 1, 15, "Inventory Movement Comparison (Y-O-Y)", f_ban)
    yoy_hdrs = [
        "Year", "Op. Stone", "Op. Carat", "Op. Amount $",
        "Inw. Stone", "Inw. Carat", "Inw. Amount $",
        "Out. Stone", "Out. Carat", "Out. Amount $",
        "Bal. Stone", "Bal. Carat", "Bal. Amount $",
        "Per Day Sale $", "Days to Sale", "Month to Sale"
    ]
    for ci, lbl in enumerate(yoy_hdrs):
        ws_yoy.write(3, ci, lbl, f_hdr)

    hist_yoy = [
        ("2018-19", 41696, 18194.51, 46174745.35, 80877, 36062.93, 91786212.98, 91084, 40668.75, 105506256.95, 365),
        ("2019-20", 31489, 13588.24, 33011741.21, 72857, 38474.74, 101741657.00, 73333, 35090.05, 89845536.38, 366),
        ("2020-21", 31013, 16970.93, 46831108.51, 111649, 55531.55, 159580551.12, 103784, 53596.98, 156785667.47, 365),
    ]
    for idx, row_h in enumerate(hist_yoy):
        ri = 4 + idx
        er = ri + 1
        yr, op_p, op_w, op_a, in_p, in_w, in_a, ou_p, ou_w, ou_a, days = row_h
        ws_yoy.write(ri, 0, yr, f_txt)
        ws_yoy.write_number(ri, 1, op_p, f_num_i); ws_yoy.write_number(ri, 2, op_w, f_num_w); ws_yoy.write_number(ri, 3, op_a, f_num_c)
        ws_yoy.write_number(ri, 4, in_p, f_num_i); ws_yoy.write_number(ri, 5, in_w, f_num_w); ws_yoy.write_number(ri, 6, in_a, f_num_c)
        ws_yoy.write_number(ri, 7, ou_p, f_num_i); ws_yoy.write_number(ri, 8, ou_w, f_num_w); ws_yoy.write_number(ri, 9, ou_a, f_num_c)
        ws_yoy.write_formula(ri, 10, f"=B{er}+E{er}-H{er}", f_num_i)
        ws_yoy.write_formula(ri, 11, f"=C{er}+F{er}-I{er}", f_num_w)
        ws_yoy.write_formula(ri, 12, f"=D{er}+G{er}-J{er}", f_num_c)
        ws_yoy.write_formula(ri, 13, f"=IFERROR(J{er}/{days},0)", f_num_c)
        ws_yoy.write_formula(ri, 14, f"=IFERROR(M{er}/N{er},0)", f_num_w)
        ws_yoy.write_formula(ri, 15, f"=IFERROR(O{er}/30.42,0)", f_num_w)

    # Live 2026-27 row linked to Inward & Outward Details
    cur_ri = 4 + len(hist_yoy)
    cur_er = cur_ri + 1
    ws_yoy.write(cur_ri, 0, "2026-27 (Live)", f_txt)
    ws_yoy.write_formula(cur_ri, 1, f'=IFERROR(SUMIFS({IO}!$O$2:$O${io_lr},{IO}!$R$2:$R${io_lr},"Nov\'2026-27",{IO}!$Q$2:$Q${io_lr},"Opening"),0)', f_num_i)
    ws_yoy.write_formula(cur_ri, 2, f'=IFERROR(SUMIFS({IO}!$C$2:$C${io_lr},{IO}!$R$2:$R${io_lr},"Nov\'2026-27",{IO}!$Q$2:$Q${io_lr},"Opening"),0)', f_num_w)
    ws_yoy.write_formula(cur_ri, 3, f'=IFERROR(SUMIFS({IO}!$K$2:$K${io_lr},{IO}!$R$2:$R${io_lr},"Nov\'2026-27",{IO}!$Q$2:$Q${io_lr},"Opening"),0)', f_num_c)
    ws_yoy.write_formula(cur_ri, 4, f'=IFERROR(SUMIFS({IO}!$O$2:$O${io_lr},{IO}!$Q$2:$Q${io_lr},"Inward"),0)', f_num_i)
    ws_yoy.write_formula(cur_ri, 5, f'=IFERROR(SUMIFS({IO}!$C$2:$C${io_lr},{IO}!$Q$2:$Q${io_lr},"Inward"),0)', f_num_w)
    ws_yoy.write_formula(cur_ri, 6, f'=IFERROR(SUMIFS({IO}!$K$2:$K${io_lr},{IO}!$Q$2:$Q${io_lr},"Inward"),0)', f_num_c)
    ws_yoy.write_formula(cur_ri, 7, f'=IFERROR(SUMIFS({IO}!$O$2:$O${io_lr},{IO}!$Q$2:$Q${io_lr},"Outward"),0)', f_num_i)
    ws_yoy.write_formula(cur_ri, 8, f'=IFERROR(SUMIFS({IO}!$C$2:$C${io_lr},{IO}!$Q$2:$Q${io_lr},"Outward"),0)', f_num_w)
    ws_yoy.write_formula(cur_ri, 9, f'=IFERROR(SUMIFS({IO}!$L$2:$L${io_lr},{IO}!$Q$2:$Q${io_lr},"Outward"),0)', f_num_c)
    ws_yoy.write_formula(cur_ri, 10, f"=B{cur_er}+E{cur_er}-H{cur_er}", f_num_i)
    ws_yoy.write_formula(cur_ri, 11, f"=C{cur_er}+F{cur_er}-I{cur_er}", f_num_w)
    ws_yoy.write_formula(cur_ri, 12, f"=D{cur_er}+G{cur_er}-J{cur_er}", f_num_c)
    ws_yoy.write_formula(cur_ri, 13, f"=IFERROR(J{cur_er}/30,0)", f_num_c)
    ws_yoy.write_formula(cur_ri, 14, f"=IFERROR(M{cur_er}/N{cur_er},0)", f_num_w)
    ws_yoy.write_formula(cur_ri, 15, f"=IFERROR(O{cur_er}/30.42,0)", f_num_w)
    ws_yoy.set_column(0, 0, 16)
    for c in range(1, 16): ws_yoy.set_column(c, c, 15)

    # ==========================================================================
    # SHEETS 7, 8, 9: RAW DATA SHEETS (SOURCE FOR ALL LIVE FORMULAS ABOVE)
    # ==========================================================================
    _write_raw_sheet(wb, "Inward & Outward Details", df_io, MASTER_IO_COLS, {"Date"})
    _write_raw_sheet(wb, "Revaluation Details", reval_al, REVAL_COLS_26, {"Revaluation Date"})
    _write_raw_sheet(wb, "Weight Loss", df_wl, WL_COLS_25, {"Loss Date"})

    wb.close()
    return output.getvalue()


# ==============================================================================
# SIDEBAR — GLOBAL MONTH & STORAGE STATUS
# ==============================================================================
st.sidebar.title("💎 Surat Handlers Platform")
st.sidebar.caption("Upload, Auto-Merge & Formula Workbook")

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
# MAIN TABS (5 TABS)
# ==============================================================================
tab_upload, tab_manual, tab_audit, tab_ledger, tab_export = st.tabs([
    "📤 Monthly Upload & Auto-Merge",
    "✍️ Expense & Interest (Manual)",
    "🔍 Master Data & Audit",
    "📊 Quick Ledger Preview",
    "📥 Full Formula Workbook Export",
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

        next_idx = MONTHS_LIST.index(selected_month) + 1
        next_month = MONTHS_LIST[next_idx] if next_idx < len(MONTHS_LIST) else f"Next_{selected_month}"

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

        csv_bytes = df_io_master.to_csv(index=False).encode("utf-8")
        st.download_button(
            "⬇️ Download Merged Inward & Outward Master (CSV)",
            data=csv_bytes,
            file_name=f"Master_Inward_Outward_{selected_month.replace(chr(39), '')}.csv",
            mime="text/csv",
            key="dl_master_csv",
        )

# ------------------------------------------------------------------------------
# TAB 4: DITTO EXCEL LEDGER VIEW & FORMULA EXPORT
# ------------------------------------------------------------------------------
with tab_ledger:
    if df_io_master.empty:
        st.info("Upload monthly files to generate the Ledger automatically.")
    else:
        m_io = df_io_master[df_io_master["Month"] == selected_month]
        if m_io.empty:
            st.warning(f"No Inward/Outward data found for {selected_month}.")
        else:
            present_h = [h for h in m_io["Handler"].unique() if str(h).strip()]
            ordered_h = [h for h in DEFAULT_HANDLERS if h in present_h] + [h for h in sorted(present_h) if h not in DEFAULT_HANDLERS]

            df_led = build_ledger_table(
                df_io_master, df_reval_master, df_wl_master, df_manual_master,
                selected_month, ordered_h
            )
            st.markdown(render_excel_ledger_html(df_led, selected_month), unsafe_allow_html=True)
            st.caption("Tip: Scroll horizontally to view Closing (Effective), Closing (Current), Actual P/L, and Sale %. Handler column stays fixed on the left.")

            excel_bytes = generate_ledger_excel_bytes(df_led, selected_month)
            st.download_button(
                label=f"⬇️ Download {selected_month} Ledger Only (.xlsx with Live Formulas)",
                data=excel_bytes,
                file_name=f"Ledger_{selected_month.replace(chr(39), '')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                key="dl_ledger_xlsx",
            )

# ------------------------------------------------------------------------------
# TAB 5: OPTION 1 — 100% FORMULA-BASED FULL WORKBOOK (ZERO TEMPLATE NEEDED)
# ------------------------------------------------------------------------------
with tab_export:
    st.subheader(f"📥 Full 9-Sheet Formula Workbook Export — {selected_month}")
    st.info(
        "No Template Required! Click Generate to build a complete 9-sheet Excel file "
        "(`Ledger`, `Goods In-Out Summary`, `TOTAL STOCK.REVALUATION`, `Stock Summary`, "
        "`Revaluation Breakup`, `Y-O-Y Comparison`, and all 3 Raw Data sheets) "
        "with 100% live Excel `SUMIFS` / `COUNTIFS` formulas."
    )

    if df_io_master.empty:
        st.warning("Please upload and merge at least one month's data in Tab 1 first.")
    else:
        st.success(
            f"Merged Data Ready: **{len(df_io_master):,}** Inward/Outward rows | "
            f"**{len(df_reval_master):,}** Revaluation rows | **{len(df_wl_master):,}** Weight Loss rows."
        )

        if st.button("⚡ Generate Full 9-Sheet Formula Workbook (.xlsx)", type="primary", use_container_width=True):
            with st.spinner("Building 9-sheet Excel workbook with live SUMIFS formulas..."):
                try:
                    wb_bytes = generate_full_formula_workbook(
                        df_io_master, df_reval_master, df_wl_master, df_manual_master, selected_month
                    )
                    st.session_state["opt1_workbook_bytes"] = wb_bytes
                    st.success("✅ Full 9-Sheet Formula Workbook is ready!")
                except Exception as e:
                    st.error(f"Error generating workbook: {e}")

        if "opt1_workbook_bytes" in st.session_state:
            st.download_button(
                label=f"⬇️ Download Full Formula Workbook — Surat Handlers ({selected_month}).xlsx",
                data=st.session_state["opt1_workbook_bytes"],
                file_name=f"Surat_Handlers_Full_Report_{selected_month.replace(chr(39), '')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key="dl_opt1_workbook",
            )
