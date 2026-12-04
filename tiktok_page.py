import io, datetime as dt
import pandas as pd, streamlit as st, openpyxl
import lazada_engine as le
import tiktok_engine as te
from ui_common import load, pick

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def render():
    st.header("1. Files")
    f1, f2 = st.columns(2)
    sc_file = f1.file_uploader("TikTok working file / SC report", type=["xlsx"], key="tt_sc")
    ref_file = f2.file_uploader("Masterfile (price reference) – optional, leave empty to use a sheet in the working file",
                                type=["xlsx"], key="tt_ref")
    if not sc_file:
        st.info("Upload the TikTok working file to start."); st.stop()
    sc_raw = sc_file.getvalue()
    sc_wb = load(sc_raw, False)
    ref_wb = load(ref_file.getvalue(), True) if ref_file else load(sc_raw, True)
    ref_label = ref_file.name if ref_file else "working file"

    st.header("2. Sheets")
    s1, s2 = st.columns(2)
    sc_sheets = [s for s in sc_wb.sheetnames if sc_wb[s].sheet_state == "visible"]
    ref_sheets = [s for s in ref_wb.sheetnames if ref_wb[s].sheet_state == "visible"]
    sc_name = s1.selectbox("TikTok SC sheet", sc_sheets, index=0)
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
    _vals = le.status_values(ref_ws, te.Config(ref_header_row=int(hdr_row), ref_status=status_col))
    remove_value = st.multiselect("Status value(s) in that column that mean REMOVE", _vals,
                                  default=[v for v in _vals if v.lower() == "remove"], disabled=not status_col)
    forced_txt = st.text_area("Extra SKU colours to mark REMOVE (optional, one per line – e.g. S26-37832-BO573)", "", height=90)
    forced = tuple(x.strip() for x in forced_txt.replace(",", "\n").split("\n") if x.strip())

    with st.expander("TikTok SC sheet columns (defaults match the standard TikTok export)"):
        sc_opts = le.col_options(sc_ws, 1)
        d1, d2, d3, d4 = st.columns(4)
        sc_pid = pick("Product ID", sc_opts, "A", d1)
        sc_skuid = pick("SKU ID", sc_opts, "D", d2)
        sc_price = pick("Retail Price", sc_opts, "F", d3)
        sc_sku = pick("Seller SKU", sc_opts, "G", d4)

    cfg = te.Config(sc_pid=sc_pid, sc_skuid=sc_skuid, sc_price=sc_price, sc_sku=sc_sku, ref_header_row=int(hdr_row),
                    ref_key=key_col, ref_status=status_col, ref_srp=srp_col, remove_value=remove_value, force_remove=forced)

    st.header("4. Check the mapping")
    rng = range(int(hdr_row) + 1, int(hdr_row) + 6)
    st.caption("First 5 masterfile rows with the selected columns:")
    st.dataframe(pd.DataFrame({"SKU": [ref_ws[f"{key_col}{r}"].value for r in rng],
                               "Status": [ref_ws[f"{status_col}{r}"].value if status_col else None for r in rng],
                               "SRP": [ref_ws[f"{srp_col}{r}"].value for r in rng]}), hide_index=True, width="stretch")
    try:
        res = te.process(sc_ws, ref_ws, cfg)
    except Exception as e:
        st.error(f"Could not process with this mapping: {e}"); st.stop()
    found = int(res["found"].sum())
    st.metric("SC rows matched to the masterfile", f"{found:,} / {len(res):,}")
    if found < 0.5 * len(res):
        st.error("Fewer than half of the rows matched – check the SKU reference column / sheet.")

    st.header("5. Results")
    counts = res["remarks"].value_counts().reindex(te.REMARKS).fillna(0).astype(int)
    for col, (k, v) in zip(st.columns(len(counts)), counts.items()):
        col.metric(k, f"{v:,}")
    tabs = st.tabs(["All"] + te.REMARKS)
    show = ["row", "sku", "key", "status", "price", "srp", "discount", "remarks"]
    for tab, f in zip(tabs, [None] + te.REMARKS):
        with tab:
            st.dataframe(res if f is None else res[res["remarks"] == f], column_order=show, hide_index=True, width="stretch")

    st.header("6. Output")
    o1, o2 = st.columns(2)
    md_date = o1.date_input("MD date", dt.date.today())
    up_name = o2.text_input("Name of the upload sheet", f"{md_date:%b} {md_date.day} MD".upper(),
                            key=f"tt_name_{md_date}", max_chars=31)
    if not up_name.strip():
        st.error("Enter a sheet name."); st.stop()
    n_up = int((res["remarks"] == "SET MD").sum())
    st.caption(f"Upload sheet \"{up_name}\": {n_up:,} SET MD rows (Product_id, SKU_id, Deal Price).")
    base = sc_file.name.replace(".xlsx", "")
    st.download_button("Download working file (remarks + upload sheet)",
                       te.write_working_file(openpyxl.load_workbook(io.BytesIO(sc_raw)), sc_name, res, cfg, up_name.strip()),
                       file_name=f"{base}_RESULT.xlsx", mime=XLSX)
    st.download_button(f"Download upload sheet only ({n_up:,} rows)", te.upload_workbook(res, up_name.strip()),
                       file_name=f"{base}_UPLOAD.xlsx", mime=XLSX)
