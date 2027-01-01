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
