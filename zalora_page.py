import io, datetime as dt
import pandas as pd, streamlit as st, openpyxl
import lazada_engine as le
import zalora_engine as ze
from ui_common import load, pick

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def render():
    st.header("1. Files")
    f1, f2 = st.columns(2)
    sc_file = f1.file_uploader("Zalora working file / SC report", type=["xlsx"], key="zl_sc")
    ref_file = f2.file_uploader("Masterfile (price reference) – optional, leave empty to use a sheet in the working file",
                                type=["xlsx"], key="zl_ref")
    if not sc_file:
        st.info("Upload the Zalora working file to start."); st.stop()
    sc_raw = sc_file.getvalue()
    sc_wb = load(sc_raw, False)
    ref_wb = load(ref_file.getvalue(), True) if ref_file else load(sc_raw, True)
    ref_label = ref_file.name if ref_file else "working file"

    st.header("2. Sheets")
    s1, s2 = st.columns(2)
    sc_sheets = [s for s in sc_wb.sheetnames if sc_wb[s].sheet_state == "visible"]
    ref_sheets = [s for s in ref_wb.sheetnames if ref_wb[s].sheet_state == "visible"]
    sc_name = s1.selectbox("Zalora SC sheet", sc_sheets, index=0)
    ref_default = ref_sheets.index("ProcessResult") if "ProcessResult" in ref_sheets else (0 if ref_file else min(1, len(ref_sheets) - 1))
    ref_name = s2.selectbox(f"Masterfile sheet  ({ref_label})", ref_sheets, index=ref_default)
    sc_ws, ref_ws = sc_wb[sc_name], ref_wb[ref_name]

    st.header("3. Masterfile columns")
    hdr_row = st.number_input("Header row in the masterfile", 1, 20, 1)
    opts = le.col_options(ref_ws, int(hdr_row))
    c1, c2, c3 = st.columns(3)
    key_col = pick("SKU reference column", opts, "A", c1)
    status_col = pick("Status column", opts, "R", c2, allow_none=True)
    srp_col = pick("SRP column (price to apply)", opts, "P", c3)

    with st.expander("Zalora SC sheet columns (defaults match the standard Zalora export)"):
        sc_opts = le.col_options(sc_ws, 1)
        d1, d2, d3, d4, d5 = st.columns(5)
        sc_sku = pick("SellerSku", sc_opts, "A", d1)
        sc_price = pick("PriceSg", sc_opts, "D", d2)
        sc_special = pick("TempMarkdownPriceSg", sc_opts, "E", d3)
        sc_start = pick("TempMarkdownFromSg", sc_opts, "F", d4)
        sc_end = pick("TempMarkdownToSg", sc_opts, "G", d5)
    with st.expander("Rules"):
        r1, r2 = st.columns(2)
        as_of = r1.date_input("As-of date", dt.date.today())
        months = r2.number_input("Markdown must run at least N more months to be ALL GOOD", 0, 12, 2)

    cfg = ze.Config(sc_sku=sc_sku, sc_price=sc_price, sc_special=sc_special, sc_start=sc_start, sc_end=sc_end,
                    ref_header_row=int(hdr_row), ref_key=key_col, ref_status=status_col, ref_srp=srp_col,
                    as_of=dt.datetime.combine(as_of, dt.time()), months=int(months))

    st.header("4. Check the mapping")
    rng = range(int(hdr_row) + 1, int(hdr_row) + 6)
    st.caption("First 5 masterfile rows with the selected columns:")
    st.dataframe(pd.DataFrame({"SKU": [ref_ws[f"{key_col}{r}"].value for r in rng],
                               "Status": [ref_ws[f"{status_col}{r}"].value if status_col else None for r in rng],
                               "SRP": [ref_ws[f"{srp_col}{r}"].value for r in rng]}), hide_index=True, width="stretch")
    try:
        res = ze.process(sc_ws, ref_ws, cfg)
    except Exception as e:
        st.error(f"Could not process with this mapping: {e}"); st.stop()
    found = int(res["found"].sum())
    st.metric("SC rows matched to the masterfile", f"{found:,} / {len(res):,}")
    if found < 0.5 * len(res):
        st.error("Fewer than half of the rows matched – check the SKU reference column / sheet.")

    st.header("5. Results")
    counts = res["remarks"].value_counts().reindex(ze.REMARKS).fillna(0).astype(int)
    for col, (k, v) in zip(st.columns(len(counts)), counts.items()):
        col.metric(k, f"{v:,}")
    dups = res[res.duplicated("sku", keep=False)]
    if len(dups):
        st.warning(f"{dups['sku'].nunique()} duplicate SellerSkus found.")
    tabs = st.tabs(["All"] + ze.REMARKS)
    show = ["row", "sku", "key", "status", "price", "special", "sp_end", "srp", "srp_ok", "discount", "remarks"]
    for tab, f in zip(tabs, [None] + ze.REMARKS):
        with tab:
            st.dataframe(res if f is None else res[res["remarks"] == f], column_order=show, hide_index=True, width="stretch")

    st.header("6. Output")
    o1, o2, o3 = st.columns(3)
    default_name = f"TO UPLOAD {as_of:%b} {as_of.day} MD".upper()
    up_name = o1.text_input("Name of the upload sheet", default_name, key=f"zl_name_{as_of}", max_chars=31)
    default_end = (pd.Timestamp(as_of) + pd.DateOffset(months=int(months)) + pd.offsets.MonthEnd(0)).strftime("%Y-%m-%d 23:59:59")
    start_txt = o2.text_input("Markdown start (yyyy-mm-dd hh:mm:ss)", f"{as_of:%Y-%m-%d} 00:00:00")
    end_txt = o3.text_input("Markdown end (yyyy-mm-dd hh:mm:ss)", default_end)
    ok = bool(up_name.strip())
    for lbl, v in (("Start", start_txt), ("End", end_txt)):
        try:
            dt.datetime.strptime(v, "%Y-%m-%d %H:%M:%S")
        except ValueError:
            st.error(f"{lbl} must look like 2026-12-10 00:00:00"); ok = False
    if ok and start_txt >= end_txt:
        st.error("End must be after start."); ok = False
    if not ok:
        st.stop()
    n_up = int(res["remarks"].isin(["UPDATE SRP", "REMOVE SRP"]).sum())
    st.caption(f"Upload sheet \"{up_name}\": {n_up:,} rows (UPDATE SRP {int((res.remarks == 'UPDATE SRP').sum()):,}"
               f" + REMOVE SRP {int((res.remarks == 'REMOVE SRP').sum()):,}).")
    base = sc_file.name.replace(".xlsx", "")
    st.download_button("Download working file (remarks + upload sheet)",
                       ze.write_working_file(openpyxl.load_workbook(io.BytesIO(sc_raw)), sc_name, res, cfg, up_name.strip(), start_txt, end_txt),
                       file_name=f"{base}_RESULT.xlsx", mime=XLSX)
    st.download_button(f"Download upload sheet only ({n_up:,} rows)",
                       ze.upload_workbook(sc_ws, res, cfg, up_name.strip(), start_txt, end_txt),
                       file_name=f"{base}_UPLOAD.xlsx", mime=XLSX)
