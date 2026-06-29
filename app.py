
import streamlit as st
import pandas as pd
import io
import re
import zipfile
import warnings
warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Commission Adjustment Tool | Agoda FOS",
    page_icon="✈️",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ─────────────────────────────────────────────────────────────────────────────
# CSS
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
body { background-color: #f4f6fb; }
.block-container { padding-top: 1.5rem !important; }

.hero {
    background: linear-gradient(135deg, #0d1b5e 0%, #1a56a0 60%, #1e88e5 100%);
    border-radius: 14px; padding: 2rem 2.5rem; color: white;
    margin-bottom: 1.8rem; box-shadow: 0 4px 20px rgba(13,27,94,0.25);
}
.hero h1 { margin: 0; font-size: 2rem; font-weight: 700; }
.hero p  { margin: 0.3rem 0 0; opacity: 0.85; font-size: 1rem; }

.stepper-wrap { display: flex; gap: 0; margin-bottom: 1.5rem; }
.step-item {
    flex: 1; text-align: center; padding: 0.6rem 0.3rem;
    font-size: 0.82rem; font-weight: 600;
    border-bottom: 3px solid #d0d7e8; color: #9ea8bd;
}
.step-item.active { color: #1a56a0; border-color: #1a56a0; }
.step-item.done   { color: #2e7d32; border-color: #43a047; }

.card {
    background: white; border-radius: 12px;
    padding: 1.2rem 1.5rem;
    box-shadow: 0 2px 12px rgba(0,0,0,0.07); margin-bottom: 1rem;
}
.card-title {
    font-size: 1.05rem; font-weight: 700;
    color: #0d1b5e; margin-bottom: 0.5rem;
}

.metrics-row { display: flex; gap: 1rem; margin: 1rem 0; flex-wrap: wrap; }
.metric-tile {
    flex: 1; min-width: 130px; background: white;
    border-radius: 10px; padding: 1rem 1.2rem;
    box-shadow: 0 1px 8px rgba(0,0,0,0.08);
    border-top: 3px solid #1a56a0; text-align: center;
}
.metric-tile.green  { border-top-color: #43a047; }
.metric-tile.orange { border-top-color: #fb8c00; }
.metric-tile.red    { border-top-color: #e53935; }
.metric-tile .val   { font-size: 1.6rem; font-weight: 800; color: #0d1b5e; }
.metric-tile .lbl   { font-size: 0.75rem; color: #78909c; margin-top: 0.2rem; }

.warn-box {
    background: #fff8e1; border-left: 4px solid #fb8c00;
    border-radius: 0 8px 8px 0; padding: 1rem 1.2rem; margin: 0.8rem 0;
}
.info-box {
    background: #e3f2fd; border-left: 4px solid #1a56a0;
    border-radius: 0 8px 8px 0; padding: 1rem 1.2rem; margin: 0.8rem 0;
}
.success-box {
    background: #e8f5e9; border-left: 4px solid #43a047;
    border-radius: 0 8px 8px 0; padding: 1rem 1.2rem; margin: 0.8rem 0;
}
.stop-box {
    background: #ffebee; border-left: 4px solid #e53935;
    border-radius: 0 8px 8px 0; padding: 1.2rem 1.5rem; margin: 0.8rem 0;
}

[data-testid="stFileUploader"] {
    border: 2px dashed #90caf9 !important;
    border-radius: 10px !important;
    background: #f0f7ff !important;
}
.stButton > button {
    border-radius: 8px !important;
    font-weight: 700 !important;
    height: 2.8rem !important;
}
.stDownloadButton > button {
    border-radius: 8px !important;
    font-weight: 700 !important;
    font-size: 1rem !important;
    height: 3rem !important;
    background: #1a56a0 !important;
    color: white !important;
    border: none !important;
    box-shadow: 0 3px 12px rgba(26,86,160,0.35) !important;
}
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# SESSION STATE
# ─────────────────────────────────────────────────────────────────────────────
defaults = {
    "step": 1,
    "pnr_df": None,
    "supplier_df": None,
    "working_bytes": None,
    "sql_query": None,
    "output_bytes": None,
    "stats": None,
    "week_label": "",
    "output_filename": "",
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ─────────────────────────────────────────────────────────────────────────────
# HELPERS — UI
# ─────────────────────────────────────────────────────────────────────────────
def render_hero():
    st.markdown("""
    <div class="hero">
      <h1>✈️ Commission Adjustment Tool</h1>
      <p>Agoda FOS Team &nbsp;·&nbsp; AirTrip INT – Sabre – 1KFL &nbsp;·&nbsp; Weekly Commission Reconciliation</p>
    </div>""", unsafe_allow_html=True)


def render_stepper(current):
    labels = [
        ("1", "Upload Files"),
        ("2", "PNR List & SQL"),
        ("3", "Upload CDS Result"),
        ("4", "Download Output"),
    ]
    items = ""
    for i, (num, name) in enumerate(labels, 1):
        cls  = "done"   if i < current  else ("active" if i == current else "")
        icon = "✓"      if i < current  else num
        items += f'<div class="step-item {cls}">{icon} &nbsp; {name}</div>'
    st.markdown(f'<div class="stepper-wrap">{items}</div>', unsafe_allow_html=True)


def reset_all():
    for k in list(st.session_state.keys()):
        del st.session_state[k]


# ─────────────────────────────────────────────────────────────────────────────
# HELPER — Fix Office 365 xlsx for openpyxl
# The working file uses Office 365 XML namespaces (mc:AlternateContent, x14ac, xr...)
# that cause openpyxl to crash. Strip them before loading.
# ─────────────────────────────────────────────────────────────────────────────
def fix_xlsx_for_openpyxl(file_bytes):
    input_zip  = zipfile.ZipFile(io.BytesIO(file_bytes), "r")
    output_buf = io.BytesIO()
    output_zip = zipfile.ZipFile(output_buf, "w", zipfile.ZIP_DEFLATED)

    for item in input_zip.namelist():
        data = input_zip.read(item)
        if item.endswith(".xml") or item.endswith(".rels"):
            try:
                text = data.decode("utf-8")
                if item == "xl/workbook.xml":
                    text = re.sub(
                        r"<mc:AlternateContent[^>]*>.*?</mc:AlternateContent>",
                        "", text, flags=re.DOTALL
                    )
                data = text.encode("utf-8")
            except Exception:
                pass
        output_zip.writestr(item, data)

    input_zip.close()
    output_zip.close()
    output_buf.seek(0)
    return output_buf.getvalue()


# ─────────────────────────────────────────────────────────────────────────────
# HELPER — Parse Supplier File
# ─────────────────────────────────────────────────────────────────────────────
def parse_supplier(file_bytes):
    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, header=None)

    # Extract week label from Row 1, Col G (index 6)
    week_raw = str(df.iloc[0, 6]) if pd.notna(df.iloc[0, 6]) else ""
    # Format: "2026/5/16-2026/5/23" → "20260516-20260523"
    parts = week_raw.split("-")
    if len(parts) == 2:
        def fmt(d):
            d = d.strip()
            seg = d.split("/")
            if len(seg) == 3:
                return f"{seg[0]}{int(seg[1]):02d}{int(seg[2]):02d}"
            return d.replace("/", "")
        week_label = f"{fmt(parts[0])}-{fmt(parts[1])}"
    else:
        week_label = week_raw.replace("/", "")

    # Row 1 = title, Row 2 = headers, Row 3+ = data
    df.columns = df.iloc[1]
    df = df.iloc[2:].reset_index(drop=True)
    df.columns = [
        "Agent", "Status", "Issue Date", "CARRIER", "PNR", "TKT NO.", "PAX TYPE",
        "GROSS", "TAX", "COMM", "Cancel Penalty/Non-refundable",
        "AirTrip Service Fee", "Total Payment", "Refund Request",
        "Date of Refund from BSP", "Note", "Currency",
    ]

    df["GROSS"]    = pd.to_numeric(df["GROSS"], errors="coerce")
    df["COMM"]     = pd.to_numeric(df["COMM"],  errors="coerce")
    df["Currency"] = df["Currency"].ffill()

    # Commission per row = GROSS × COMM  (same as =H*J in template)
    df["Commission to Adjust to CDS"] = (df["GROSS"] * df["COMM"]).round(2).fillna(0)

    return df, week_label, week_raw


# ─────────────────────────────────────────────────────────────────────────────
# HELPER — Build PNR Pivot (non-zero only)
# Group by ['PNR', 'Currency'] so Currency travels with PNR to result
# ─────────────────────────────────────────────────────────────────────────────
def build_pnr_pivot(df_sup):
    df_pivot = (
        df_sup.groupby(["PNR", "Currency"], as_index=False)
              .agg(Sum_Commission=("Commission to Adjust to CDS", "sum"))
    )
    # Filter: keep only PNRs where Sum > 0
    df_nonzero = df_pivot[df_pivot["Sum_Commission"] > 0].reset_index(drop=True)
    return df_nonzero


# ─────────────────────────────────────────────────────────────────────────────
# HELPER — Build SQL Query
# ─────────────────────────────────────────────────────────────────────────────
def build_sql(pnr_list):
    pnr_fmt = "', '".join(pnr_list)
    return (
        "SELECT booking_id, start_date, service_provider_reference, supplier_id,\n"
        "       supplier_name, sub_supplier_name, action_type, transaction_date,\n"
        "       supplier_net_inclusive, supplier_net_inclusive_usd, supplier_currency,\n"
        "       supplier_commission, supplier_commission_usd, source_type, datadate, revenue_entity\n"
        "FROM finance_multiproduct.financial_transactions\n"
        "WHERE product_type = 'FLIGHT'\n"
        f"  AND service_provider_reference IN ('{pnr_fmt}')"
    )


# ─────────────────────────────────────────────────────────────────────────────
# HELPER — Filter CDS Data  (Steps 6.1 & 6.2)
# ─────────────────────────────────────────────────────────────────────────────
def filter_cds(df):
    before = len(df)

    # Step 6.1: Keep only Airtrip INT rows
    df2 = df[df["sub_supplier_name"].str.contains("Airtrip INT", na=False)].copy()
    rm_supplier = before - len(df2)

    # Step 6.2: Remove PAYMENT rows (keep BREAKDOWN only)
    df3 = df2[~df2["source_type"].str.upper().str.contains("PAYMENT", na=False)].copy()
    rm_payment = len(df2) - len(df3)

    return df3, rm_supplier, rm_payment


# ─────────────────────────────────────────────────────────────────────────────
# HELPER — XLookup: PNR → Booking ID
# drop_duplicates keeps ONE row per PNR (safe: same booking_id across action types)
# ─────────────────────────────────────────────────────────────────────────────
def xlookup(df_pnr, df_cds_filtered):
    mapping = (
        df_cds_filtered[["service_provider_reference", "booking_id", "supplier_currency"]]
        .drop_duplicates(subset="service_provider_reference")
        .rename(columns={"service_provider_reference": "PNR"})
    )

    merged    = df_pnr.merge(mapping, on="PNR", how="left")
    matched   = merged[merged["booking_id"].notna()].copy()
    unmatched = merged[merged["booking_id"].isna()].copy()

    return matched, unmatched


# ─────────────────────────────────────────────────────────────────────────────
# HELPER — Build Output Excel
# Uses Option B: write XLOOKUP formula strings for Commission col D & E
# Python only writes VALUES to To upload tab (no formulas)
# ─────────────────────────────────────────────────────────────────────────────
def build_output_excel(working_bytes, supplier_df, cds_filtered, matched_df, week_label, week_raw):
    from openpyxl import load_workbook as lw

    # Fix Office 365 XML before opening
    fixed_bytes = fix_xlsx_for_openpyxl(working_bytes)
    wb = lw(io.BytesIO(fixed_bytes), keep_links=False)

    def clear_from(ws, start_row):
        for row in ws.iter_rows(min_row=start_row, max_row=ws.max_row):
            for cell in row:
                cell.value = None

    def safe(v):
        if isinstance(v, float) and pd.isna(v):
            return None
        return v

    # ── Sheet: Supplier file ──────────────────────────────────────────────────
    # Row 1 = title (keep, update col G), Row 2 = headers (keep), Row 3+ = data
    ws_sup = wb["Supplier file"]
    clear_from(ws_sup, 3)
    ws_sup.cell(row=1, column=7, value=week_raw)   # update week label col G

    for ri, row_vals in enumerate(supplier_df.values, start=3):
        for ci, val in enumerate(row_vals, start=1):
            ws_sup.cell(row=ri, column=ci, value=safe(val))
        # Col R (index 18) = formula =H{row}*J{row}
        ws_sup.cell(row=ri, column=18, value=f"=H{ri}*J{ri}")

    # ── Sheet: CDS ───────────────────────────────────────────────────────────
    # Row 1 = headers (keep), Row 2+ = filtered data (same order as Metabase)
    ws_cds = wb["CDS"]
    clear_from(ws_cds, 2)
    for ri, row_vals in enumerate(cds_filtered.values, start=2):
        for ci, val in enumerate(row_vals, start=1):
            ws_cds.cell(row=ri, column=ci, value=safe(val))

    # ── Sheet: Commission ────────────────────────────────────────────────────
    # Row 1 = batch label (update col B), Row 2 = blank, Row 3 = headers (keep)
    # Row 4+ = data, last row = Grand Total
    ws_comm = wb["Commission"]
    clear_from(ws_comm, 4)
    ws_comm.cell(row=1, column=2, value=f"AirTrip to Agoda(1S) Weekly Report_{week_label}")

    for ri, r in enumerate(matched_df.itertuples(index=False), start=4):
        # Col A = PNR value
        ws_comm.cell(row=ri, column=1, value=r.PNR)
        # Col B = Sum of Commission value
        ws_comm.cell(row=ri, column=2, value=r.Sum_Commission)
        # Col C = CONCAT formula (preserves original template formula)
        ws_comm.cell(row=ri, column=3, value=f'=CONCAT("\'",A{ri},"\',")')
        # Col D = XLOOKUP formula → looks up booking_id from CDS tab (Option B ✅)
        ws_comm.cell(row=ri, column=4, value=f"=XLOOKUP(A{ri},CDS!C:C,CDS!A:A)")
        # Col E = XLOOKUP formula → looks up supplier_currency from CDS tab (Option B ✅)
        ws_comm.cell(row=ri, column=5, value=f"=XLOOKUP(A{ri},CDS!C:C,CDS!K:K)")

    # Grand Total row
    last_data_row = 3 + len(matched_df)   # row 3 = header, data starts row 4
    gt_row = last_data_row + 1
    ws_comm.cell(row=gt_row, column=1, value="Grand Total")
    ws_comm.cell(row=gt_row, column=2, value=f"=SUM(B4:B{last_data_row})")

    # ── Sheet: To upload ─────────────────────────────────────────────────────
    # Row 1 = headers (keep), Row 2+ = values only (no formulas)
    # Booking ID comes from Python xlookup (same CDS source as Commission XLOOKUP)
    ws_up = wb["To upload"]
    clear_from(ws_up, 2)
    for ri, r in enumerate(matched_df.itertuples(index=False), start=2):
        ws_up.cell(row=ri, column=1, value=int(r.booking_id))       # Booking ID
        ws_up.cell(row=ri, column=2, value=r.supplier_currency)     # Supplier Currency
        ws_up.cell(row=ri, column=3, value=-r.Sum_Commission)       # Supplier Base Fare (negative)
        ws_up.cell(row=ri, column=4, value=None)                    # Tax (blank)
        ws_up.cell(row=ri, column=5, value=None)                    # Supplier Fee (blank)
        ws_up.cell(row=ri, column=6, value=-r.Sum_Commission)       # Supplier Total Fare (negative)

    # ── Sheet: Detail ────────────────────────────────────────────────────────
    # No changes — leave exactly as is

    # ── Save ─────────────────────────────────────────────────────────────────
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ─────────────────────────────────────────────────────────────────────────────
# RENDER
# ─────────────────────────────────────────────────────────────────────────────
render_hero()
render_stepper(st.session_state.step)

# ═══════════════════════════════════════════════════════════════════════════
# STEP 1 — Upload Files
# ═══════════════════════════════════════════════════════════════════════════
if st.session_state.step == 1:
    st.markdown(
        '<div class="card"><div class="card-title">📤 Step 1 — Upload Files</div></div>',
        unsafe_allow_html=True
    )

    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.markdown("**🗂️ Supplier File** *(AirTrip Weekly Report .xlsx)*")
        sup_up = st.file_uploader(
            "Supplier file", type=["xlsx"],
            key="sup_up", label_visibility="collapsed"
        )
        if sup_up:
            st.success(f"✅ {sup_up.name}")

    with c2:
        st.markdown("**📋 Working File** *(Template .xlsx)*")
        wf_up = st.file_uploader(
            "Working file", type=["xlsx"],
            key="wf_up", label_visibility="collapsed"
        )
        if wf_up:
            st.success(f"✅ {wf_up.name}")

    st.markdown("---")

    if sup_up and wf_up:
        if st.button("⚙️  Process Files & Generate PNR List",
                     type="primary", use_container_width=True):
            with st.spinner("Parsing supplier file and calculating commissions…"):
                try:
                    sup_bytes = sup_up.read()
                    df_sup, week_label, week_raw = parse_supplier(sup_bytes)
                    df_pnr = build_pnr_pivot(df_sup)
                    sql    = build_sql(df_pnr["PNR"].tolist())

                    # Build output filename
                    output_filename = (
                        f"Commission_Adjustment_file_AirTrip_{week_label}.xlsx"
                    )

                    st.session_state.supplier_df    = df_sup
                    st.session_state.working_bytes  = wf_up.read()
                    st.session_state.pnr_df         = df_pnr
                    st.session_state.sql_query      = sql
                    st.session_state.week_label     = week_label
                    st.session_state.week_raw       = week_raw
                    st.session_state.output_filename = output_filename
                    st.session_state.step           = 2
                    st.rerun()
                except Exception as exc:
                    st.error(f"❌ Error processing supplier file: {exc}")
    else:
        st.info("⬆️  Please upload **both** files to continue.")


# ═══════════════════════════════════════════════════════════════════════════
# STEP 2 — PNR List & SQL Query
# ═══════════════════════════════════════════════════════════════════════════
elif st.session_state.step == 2:
    df_pnr     = st.session_state.pnr_df
    week_label = st.session_state.week_label

    # Metrics
    total_pnr = len(df_pnr)
    total_jpy = df_pnr[df_pnr["Currency"] == "JPY"]["Sum_Commission"].sum()
    total_usd = df_pnr[df_pnr["Currency"] == "USD"]["Sum_Commission"].sum()

    st.markdown(f"""
    <div class="metrics-row">
      <div class="metric-tile green">
        <div class="val">{total_pnr}</div>
        <div class="lbl">PNRs with Commission</div>
      </div>
      <div class="metric-tile">
        <div class="val">{total_jpy:,.0f}</div>
        <div class="lbl">Total Commission (JPY)</div>
      </div>
      <div class="metric-tile">
        <div class="val">{total_usd:,.2f}</div>
        <div class="lbl">Total Commission (USD)</div>
      </div>
      <div class="metric-tile orange">
        <div class="val">{week_label}</div>
        <div class="lbl">Report Week</div>
      </div>
    </div>""", unsafe_allow_html=True)

    # PNR Table
    st.markdown(
        '<div class="card"><div class="card-title">🔢 PNR List — Non-Zero Commission</div></div>',
        unsafe_allow_html=True
    )
    df_display = df_pnr.copy()
    df_display.index = range(1, len(df_display) + 1)
    df_display.columns = ["PNR Code", "Currency", "Commission to Adjust to CDS"]
    df_display["Commission to Adjust to CDS"] = df_display["Commission to Adjust to CDS"].apply(
        lambda x: f"{x:,.0f}"
    )
    st.dataframe(df_display, use_container_width=True, height=320)

    # SQL Query
    st.markdown(
        '<div class="card"><div class="card-title">🗄️ Auto-Generated SQL Query for Metabase</div></div>',
        unsafe_allow_html=True
    )
    st.markdown("""
    <div class="info-box">
      📌 <strong>Instructions:</strong>
      Copy the SQL below → Open <strong>Metabase</strong> → Run query →
      Download result as <strong>CSV</strong> → Come back and upload in Step 3
    </div>""", unsafe_allow_html=True)
    st.code(st.session_state.sql_query, language="sql")

    st.markdown("---")
    if st.button("➡️  I have the query result — go to Step 3",
                 type="primary", use_container_width=True):
        st.session_state.step = 3
        st.rerun()

    if st.button("🔄 Start Over", use_container_width=True):
        reset_all()
        st.rerun()


# ═══════════════════════════════════════════════════════════════════════════
# STEP 3 — Upload Metabase CSV
# ═══════════════════════════════════════════════════════════════════════════
elif st.session_state.step == 3:
    st.markdown(
        '<div class="card"><div class="card-title">📥 Step 3 — Upload Metabase Query Result (CSV)</div></div>',
        unsafe_allow_html=True
    )
    st.markdown("""
    <div class="info-box">
      ℹ️ Upload the <strong>CSV file</strong> downloaded from Metabase
      after running the SQL query generated in Step 2.
    </div>""", unsafe_allow_html=True)

    cds_up = st.file_uploader(
        "Metabase query result CSV", type=["csv"],
        key="cds_up", label_visibility="collapsed"
    )
    if cds_up:
        st.success(f"✅ {cds_up.name}")

    st.markdown("---")

    if cds_up:
        if st.button("⚙️  Process & Build Commission Adjust File",
                     type="primary", use_container_width=True):
            with st.spinner("Filtering CDS data, matching Booking IDs, building output file…"):
                try:
                    # Step 5: Filter CDS
                    df_cds_raw = pd.read_csv(cds_up)
                    df_cds_f, rm_sup, rm_pay = filter_cds(df_cds_raw)

                    # Step 6: XLookup
                    matched, unmatched = xlookup(st.session_state.pnr_df, df_cds_f)

                    # Step 6.4: STOP if ANY unmatched PNRs
                    if len(unmatched) > 0:
                        st.session_state.stats = {
                            "total_raw":    len(df_cds_raw),
                            "rm_sup":       rm_sup,
                            "rm_pay":       rm_pay,
                            "after_filter": len(df_cds_f),
                            "matched":      len(matched),
                            "unmatched":    unmatched,
                            "has_unmatched": True,
                        }
                        st.session_state.step = 4
                        st.rerun()

                    # All matched → build output file
                    out_bytes = build_output_excel(
                        working_bytes = st.session_state.working_bytes,
                        supplier_df   = st.session_state.supplier_df,
                        cds_filtered  = df_cds_f,
                        matched_df    = matched,
                        week_label    = st.session_state.week_label,
                        week_raw      = st.session_state.week_raw,
                    )

                    st.session_state.output_bytes = out_bytes
                    st.session_state.stats = {
                        "total_raw":     len(df_cds_raw),
                        "rm_sup":        rm_sup,
                        "rm_pay":        rm_pay,
                        "after_filter":  len(df_cds_f),
                        "matched":       len(matched),
                        "unmatched":     unmatched,
                        "has_unmatched": False,
                    }
                    st.session_state.step = 4
                    st.rerun()

                except Exception as exc:
                    import traceback
                    st.error(f"❌ Error: {exc}")
                    st.code(traceback.format_exc())

    if st.button("⬅️ Back to Step 2", use_container_width=True):
        st.session_state.step = 2
        st.rerun()


# ═══════════════════════════════════════════════════════════════════════════
# STEP 4 — Results & Download
# ═══════════════════════════════════════════════════════════════════════════
elif st.session_state.step == 4:
    s = st.session_state.stats

    # ── CASE A: Unmatched PNRs exist → STOP, show warning, restart only ──────
    if s.get("has_unmatched", False):
        unmatched_df = s["unmatched"]
        n = len(unmatched_df)

        st.markdown(f"""
        <div class="stop-box">
          🚫 <strong>Cannot Generate Output File</strong><br><br>
          <strong>{n} PNR(s)</strong> could not be matched to a Booking ID
          in the CDS query result.<br>
          Please investigate the PNRs below before proceeding.
        </div>""", unsafe_allow_html=True)

        st.markdown(
            '<div class="card"><div class="card-title">⚠️ Unmatched PNRs — Please Investigate</div></div>',
            unsafe_allow_html=True
        )

        ub = unmatched_df[["PNR", "Sum_Commission", "Currency"]].copy()
        ub.columns = ["PNR Code", "Commission to Adjust", "Currency"]
        ub["Commission to Adjust"] = ub["Commission to Adjust"].apply(lambda x: f"{x:,.0f}")
        ub.index = range(1, len(ub) + 1)
        st.dataframe(ub, use_container_width=True)

        st.markdown("""
        <div class="warn-box">
          💡 <strong>Possible reasons:</strong><br>
          &nbsp;&nbsp;• These PNRs are not yet in CDS<br>
          &nbsp;&nbsp;• The Metabase SQL query result may be incomplete<br>
          &nbsp;&nbsp;• Please re-run the Metabase query and try again
        </div>""", unsafe_allow_html=True)

        st.markdown("---")
        # ONLY show Start Over button — no download
        if st.button("🔄 Start Over", type="primary", use_container_width=True):
            reset_all()
            st.rerun()

    # ── CASE B: All matched → show summary + download ─────────────────────────
    else:
        st.markdown(
            '<div class="card"><div class="card-title">📊 Processing Summary</div></div>',
            unsafe_allow_html=True
        )

        st.markdown(f"""
        <div class="metrics-row">
          <div class="metric-tile">
            <div class="val">{s["total_raw"]}</div>
            <div class="lbl">Raw CDS Rows</div>
          </div>
          <div class="metric-tile orange">
            <div class="val">{s["rm_sup"]}</div>
            <div class="lbl">Removed (Non-Airtrip INT)</div>
          </div>
          <div class="metric-tile orange">
            <div class="val">{s["rm_pay"]}</div>
            <div class="lbl">Removed (PAYMENT rows)</div>
          </div>
          <div class="metric-tile green">
            <div class="val">{s["after_filter"]}</div>
            <div class="lbl">CDS Rows After Filter</div>
          </div>
          <div class="metric-tile green">
            <div class="val">{s["matched"]}</div>
            <div class="lbl">PNRs Matched ✅</div>
          </div>
          <div class="metric-tile green">
            <div class="val">0</div>
            <div class="lbl">PNRs Unmatched</div>
          </div>
        </div>""", unsafe_allow_html=True)

        st.markdown("""
        <div class="success-box">
          ✅ <strong>All PNRs successfully matched to Booking IDs!</strong>
          The output file is complete and ready to download.
        </div>""", unsafe_allow_html=True)

        # Output file sheet summary
        st.markdown(
            '<div class="card"><div class="card-title">📁 Output File — Sheet Summary</div></div>',
            unsafe_allow_html=True
        )
        st.markdown(f"""
| Sheet | Status | Details |
|---|---|---|
| 📄 **Detail** | ✅ Unchanged | Background notes & commission rules |
| 📊 **Commission** | ✅ Populated | {s["matched"]} PNRs — col A & B values, col C/D/E XLOOKUP formulas, Grand Total SUM formula |
| ⬆️ **To upload** | ✅ Populated | {s["matched"]} rows — Booking ID, Currency, negative commission values |
| 🗄️ **CDS** | ✅ Populated | {s["after_filter"]} rows — Airtrip INT BREAKDOWN only, same order as Metabase |
| 📋 **Supplier file** | ✅ Populated | Full supplier data, col R formula =H×J per row |
""")

        st.markdown("---")

        # Download button with correct filename
        st.download_button(
            label="⬇️  Download Commission Adjust File",
            data=st.session_state.output_bytes,
            file_name=st.session_state.output_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
        )

        st.markdown(f"""
        <p style="text-align:center; color:#78909c; font-size:0.85rem; margin-top:0.5rem;">
          📄 Filename: <strong>{st.session_state.output_filename}</strong>
        </p>""", unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🔄 Process Another Week", use_container_width=True):
            reset_all()
            st.rerun()
