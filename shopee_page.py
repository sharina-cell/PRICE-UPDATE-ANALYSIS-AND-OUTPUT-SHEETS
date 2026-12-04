import io, datetime as dt
import pandas as pd, streamlit as st, openpyxl
import lazada_engine as le
import shopee_engine as se
from ui_common import load, pick

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def render():
    # ---------------------------------------------------------------- 1. files
    st.header("1. Files")
    f1, f2 = st.columns(2)
    sc_file = f1.file_uploader("Shopee working file / SC report (mass update export)", type=["xlsx"], key="sh_sc")
    ref_file = f2.file_uploader("Masterfile (price reference) – optional, leave empty to use a sheet in the working file",
                                type=["xlsx"], key="sh_ref")
    tpl_file = st.file_uploader("Original Shopee export / mass-update template with its 6 header rows – optional, "
                                "only needed for the RRP update file (skip it if the working file above still has rows 1-6)",
                                type=["xlsx"], key="sh_tpl")
    if not sc_file:
        st.info("Upload the Shopee working file to start."); st.stop()
    sc_raw = sc_file.getvalue()
    if tpl_file:
        tpl_bytes = tpl_file.getvalue()
    else:
        tpl_bytes = sc_raw if se.has_export_header(sc_raw) else None
    sc_wb = load(sc_raw, False)
    ref_wb = load(ref_file.getvalue(), True) if ref_file else load(sc_raw, True)
    ref_label = ref_file.name if ref_file else "working file"

    # ---------------------------------------------------------------- 2. sheets
    st.header("2. Sheets")
    s1, s2 = st.columns(2)
    sc_sheets = [s for s in sc_wb.sheetnames if sc_wb[s].sheet_state == "visible"]
    ref_sheets = [s for s in ref_wb.sheetnames if ref_wb[s].sheet_state == "visible"]
    sc_name = s1.selectbox("Shopee SC sheet", sc_sheets, index=0)
    ref_default = ref_sheets.index("ProcessResult") if "ProcessResult" in ref_sheets else (0 if ref_file else min(1, len(ref_sheets) - 1))
    ref_name = s2.selectbox(f"Masterfile sheet  ({ref_label})", ref_sheets, index=ref_default)
    sc_ws, ref_ws = sc_wb[sc_name], ref_wb[ref_name]

    # ---------------------------------------------------------------- 3. columns
    st.header("3. Masterfile columns")
    hdr_row = st.number_input("Header row in the masterfile", 1, 20, 1)
    opts = le.col_options(ref_ws, int(hdr_row))
    c1, c2, c3, c4 = st.columns(4)
    key_col = pick("SKU reference column", opts, "A", c1)
    status_col = pick("Status column", opts, "R", c2, allow_none=True)
    rrp_col = pick("RRP column", opts, "B", c3)
    srp_col = pick("MD price column (SRP)", opts, "T", c4)

    _vals = le.status_values(ref_ws, se.Config(ref_header_row=int(hdr_row), ref_status=status_col))
    remove_value = st.multiselect("Status value(s) in that column that mean REMOVE", _vals,
                                  default=[v for v in _vals if "remove" in v.lower()], disabled=not status_col)

    with st.expander("Shopee SC sheet columns (defaults match the standard Shopee mass-update export)"):
        sc_opts = le.col_options(sc_ws, se.header_row_of(sc_ws, se.Config()))
        d1, d2, d3, d4 = st.columns(4)
        sc_pid = pick("Product ID", sc_opts, "A", d1)
        sc_pname = pick("Product Name", sc_opts, "B", d2)
        sc_vid = pick("Variation ID", sc_opts, "C", d3)
        sc_vname = pick("Variation Name", sc_opts, "D", d4)
        e1, e2, e3 = st.columns(3)
        sc_parent = pick("Parent SKU", sc_opts, "E", e1)
        sc_sku = pick("SKU", sc_opts, "F", e2)
        sc_price = pick("Price (live)", sc_opts, "G", e3)

    cfg = se.Config(sc_pid=sc_pid, sc_pname=sc_pname, sc_vid=sc_vid, sc_vname=sc_vname, sc_parent=sc_parent,
                    sc_sku=sc_sku, sc_price=sc_price, ref_header_row=int(hdr_row), ref_key=key_col,
                    ref_status=status_col, ref_rrp=rrp_col, ref_srp=srp_col, remove_value=remove_value)

    # ---------------------------------------------------------------- 4. sanity check
    st.header("4. Check the mapping")
    rng = range(int(hdr_row) + 1, int(hdr_row) + 6)
    st.caption("First 5 masterfile rows with the selected columns:")
    st.dataframe(pd.DataFrame({
        "SKU": [ref_ws[f"{key_col}{r}"].value for r in rng],
        "Status": [ref_ws[f"{status_col}{r}"].value if status_col else None for r in rng],
        "RRP": [ref_ws[f"{rrp_col}{r}"].value for r in rng],
        "MD price": [ref_ws[f"{srp_col}{r}"].value for r in rng]}), hide_index=True, width="stretch")
    try:
        res = se.process(sc_ws, ref_ws, cfg)
    except Exception as e:
        st.error(f"Could not process with this mapping: {e}"); st.stop()
    found = int(res["found"].sum())
    m1, m2 = st.columns(2)
    m1.metric("SC rows matched to the masterfile", f"{found:,} / {len(res):,}")
    m2.metric("Rows with status = remove", f"{(res['remarks'] == 'REMOVE').sum():,}")
    if found < 0.5 * len(res):
        st.error("Fewer than half of the rows matched – check the SKU reference column / sheet.")
    n_copied, n_blank = int(res["sku_copied"].sum()), int((res["sku"] == "").sum())
    st.caption(f"Blank SKUs filled from the Parent SKU on the same row: {n_copied:,}.  "
               f"Blank SKUs still empty (no Parent SKU on the row): {n_blank:,}.")

    # ---------------------------------------------------------------- 5. results
    st.header("5. Results")
    counts = res["remarks"].value_counts().reindex(se.REMARKS).fillna(0).astype(int)
    for col, (k, v) in zip(st.columns(len(counts)), counts.items()):
        col.metric(k, f"{v:,}")
    nr = int((res["found"] & res["rrp"].notna() & ~res["rrp_ok"]).sum())
    st.caption(f"{nr:,} matched rows have a live price different from the masterfile RRP (RRP CHECK = FALSE).")
    tabs = st.tabs(["All"] + se.REMARKS + ["RRP differs"])
    show = ["row", "sku", "key", "status", "price", "rrp", "rrp_ok", "srp", "discount", "remarks"]
    for tab, f in zip(tabs, [None] + se.REMARKS + ["rrp"]):
        with tab:
            dd = res if f is None else (res[res["found"] & res["rrp"].notna() & ~res["rrp_ok"]] if f == "rrp"
                                        else res[res["remarks"] == f])
            st.dataframe(dd[show], hide_index=True, width="stretch")

    # ---------------------------------------------------------------- 6. outputs
    st.header("6. Output")
    o1, o2 = st.columns(2)
    md_date = o1.date_input("MD date", dt.date.today())
    default_name = f"{md_date:%b} {md_date.day} MD".upper()
    up_name = o2.text_input("Name of the upload sheet", default_name, key=f"upname_{md_date}", max_chars=31)
    r1, r2 = st.columns(2)
    make_rrp = r1.checkbox("Also create an RRP UPDATE sheet (Price = masterfile RRP)", True)
    rrp_inc = r2.multiselect("Remarks to include in the RRP UPDATE sheet", ["set MD", "no discount", "negative discount"],
                             default=["set MD"], disabled=not make_rrp)
    rrp_rows = se.rrp_candidates(res, rrp_inc) if make_rrp else None
    if make_rrp and tpl_bytes is None:
        st.warning("No Shopee template with the 6 header rows was found. Upload the original export above to get an RRP "
                   "update file with the complete header (Shopee rejects changed headers). Until then the RRP UPDATE sheet "
                   "only has one header row and the standalone RRP download is switched off.")
    n_up = int((res["remarks"] == "set MD").sum())
    st.caption(f"Upload sheet \"{up_name}\": {n_up:,} set MD rows."
               + (f"  RRP UPDATE sheet: {len(rrp_rows):,} rows." if make_rrp else ""))
    if not up_name.strip():
        st.error("Enter a sheet name."); st.stop()

    full = se.write_working_file(openpyxl.load_workbook(io.BytesIO(sc_raw)), sc_name, res, cfg, up_name.strip(), rrp_rows,
                                 template_bytes=tpl_bytes)
    base = sc_file.name.replace(".xlsx", "")
    st.download_button("Download working file (remarks + upload sheet + RRP sheet)", full,
                       file_name=f"{base}_RESULT.xlsx", mime=XLSX)
    b1, b2 = st.columns(2)
    b1.download_button(f"Download upload sheet only ({n_up:,} rows)", se.upload_workbook(res, up_name.strip()),
                       file_name=f"{base}_{up_name.strip().replace(' ', '_')}_UPLOAD.xlsx", mime=XLSX)
    if make_rrp and len(rrp_rows) and tpl_bytes:
        b2.download_button(f"Download RRP update only ({len(rrp_rows):,} rows, full Shopee header)",
                           se.rrp_workbook(sc_ws, rrp_rows, cfg, tpl_bytes),
                           file_name=f"{base}_RRP_UPDATE.xlsx", mime=XLSX)
