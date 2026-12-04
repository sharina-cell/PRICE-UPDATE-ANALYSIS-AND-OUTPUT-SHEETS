import io, zipfile, datetime as dt
import pandas as pd, streamlit as st, openpyxl
import lazada_engine as eng

st.set_page_config(page_title="DBC Lazada Price Update", layout="wide")
st.title("DBC Lazada – Price Update")


@st.cache_data(show_spinner=False)
def load(raw: bytes, data_only: bool):
    return openpyxl.load_workbook(io.BytesIO(raw), data_only=data_only)


def pick(label, options: dict, default_letter, col, allow_none=False):
    labels = list(options)
    if allow_none:
        labels = ["(none)"] + labels
    idx = 0
    for i, l in enumerate(labels):
        if options.get(l) == default_letter:
            idx = i
    choice = col.selectbox(label, labels, index=idx)
    return None if choice == "(none)" else options[choice]


# ---------------------------------------------------------------- 1. files
st.header("1. Files")
f1, f2 = st.columns(2)
sc_file = f1.file_uploader("Lazada SC report / working file", type=["xlsx"])
ref_file = f2.file_uploader("Masterfile (price reference) – optional, leave empty to use a sheet in the working file",
                            type=["xlsx"])
if not sc_file:
    st.info("Upload the Lazada working file to start."); st.stop()

sc_raw = sc_file.getvalue()
sc_wb = load(sc_raw, False)
ref_wb = load(ref_file.getvalue(), True) if ref_file else load(sc_raw, True)
ref_label = ref_file.name if ref_file else "working file"

# ---------------------------------------------------------------- 2. sheets
st.header("2. Sheets")
s1, s2 = st.columns(2)
sc_sheets = [s for s in sc_wb.sheetnames if sc_wb[s].sheet_state == "visible"]
ref_sheets = [s for s in ref_wb.sheetnames if ref_wb[s].sheet_state == "visible"]
sc_name = s1.selectbox("Lazada SC sheet", sc_sheets, index=0)
ref_default = 0 if ref_file else min(1, len(ref_sheets) - 1)
ref_name = s2.selectbox(f"Masterfile sheet  ({ref_label})", ref_sheets, index=ref_default)
sc_ws, ref_ws = sc_wb[sc_name], ref_wb[ref_name]

# ---------------------------------------------------------------- 3. columns
st.header("3. Masterfile columns")
hdr_row = st.number_input("Header row in the masterfile", 1, 20, 1)
opts = eng.col_options(ref_ws, int(hdr_row))
c1, c2, c3, c4 = st.columns(4)
key_col = pick("SKU reference column", opts, "A", c1)
status_col = pick("Lazada status column (e.g. LAZADA STATUS)", opts, "AE", c2, allow_none=True)
rrp_col = pick("RRP column", opts, "B", c3)
srp_col = pick("SRP column (price to apply)", opts, "P", c4)

_vals = eng.status_values(ref_ws, eng.Config(ref_header_row=int(hdr_row), ref_status=status_col))
remove_value = st.multiselect("Status value(s) in that column that mean REMOVE", _vals,
                              default=[v for v in _vals if v.lower() == "remove"], disabled=not status_col)

with st.expander("Lazada SC sheet columns (defaults match the standard Lazada export)"):
    sc_opts = eng.col_options(sc_ws, 1)
    d1, d2, d3, d4, d5 = st.columns(5)
    sc_sku = pick("SellerSKU", sc_opts, "H", d1)
    sc_price = pick("Price", sc_opts, "J", d2)
    sc_special = pick("SpecialPrice", sc_opts, "K", d3)
    sc_start = pick("Special start", sc_opts, "L", d4)
    sc_end = pick("Special end", sc_opts, "M", d5)

with st.expander("Rules"):
    r1, r2 = st.columns(2)
    as_of = r1.date_input("As-of date", dt.date.today())
    months = r2.number_input("Special price must run at least N more months to be ALL GOOD", 0, 12, 2)

cfg = eng.Config(sc_sku=sc_sku, sc_price=sc_price, sc_special=sc_special, sc_start=sc_start, sc_end=sc_end,
                 ref_header_row=int(hdr_row), ref_key=key_col, ref_status=status_col,
                 ref_rrp=rrp_col, ref_srp=srp_col, as_of=dt.datetime.combine(as_of, dt.time()), months=int(months), remove_value=remove_value)

# ---------------------------------------------------------------- 4. sanity check of the mapping
st.header("4. Check the mapping")
prev = pd.DataFrame({
    "SKU": [ref_ws[f"{key_col}{r}"].value for r in range(hdr_row + 1, hdr_row + 6)],
    "Status": [ref_ws[f"{status_col}{r}"].value if status_col else None for r in range(hdr_row + 1, hdr_row + 6)],
    "RRP": [ref_ws[f"{rrp_col}{r}"].value for r in range(hdr_row + 1, hdr_row + 6)],
    "SRP": [ref_ws[f"{srp_col}{r}"].value for r in range(hdr_row + 1, hdr_row + 6)]})
st.caption("First 5 masterfile rows with the selected columns:")
st.dataframe(prev, hide_index=True, width="stretch")

try:
    res = eng.process(sc_ws, ref_ws, cfg)
except Exception as e:
    st.error(f"Could not process with this mapping: {e}"); st.stop()

found = int(res["found"].sum())
m1, m2 = st.columns(2)
m1.metric("SC rows matched to the masterfile", f"{found:,} / {len(res):,}")
m2.metric("SKUs with status = remove", f"{(res['remarks'] == 'REMOVE').sum():,}")
if found < 0.5 * len(res):
    st.error("Fewer than half of the rows matched – check the SKU reference column / sheet.")

# ---------------------------------------------------------------- 5. results
st.header("5. Results")
counts = res["remarks"].value_counts().reindex(eng.REMARKS).fillna(0).astype(int)
for col, (k, v) in zip(st.columns(len(counts)), counts.items()):
    col.metric(k, f"{v:,}")
dups = res[res.duplicated("seller_sku", keep=False)]
if len(dups):
    st.warning(f"{dups['seller_sku'].nunique()} duplicate SellerSKUs (Lazada rejects duplicates).")

tabs = st.tabs(["All", "UPDATE SRP", "REMOVE MD", "REMOVE", "#N/A", "Duplicates"])
show = ["row", "seller_sku", "key", "status_lz", "price", "special", "sp_end", "rrp", "srp",
        "rrp_ok", "srp_ok", "discount", "lz_status", "remarks", "reason"]
for tab, f in zip(tabs, [None, "UPDATE SRP", "REMOVE MD", "REMOVE", "#N/A", "dup"]):
    with tab:
        d = dups if f == "dup" else res if f is None else res[res["remarks"] == f]
        st.dataframe(d[show], hide_index=True, width="stretch")

st.header("6. Download")
xlsx = eng.write_output(openpyxl.load_workbook(io.BytesIO(sc_raw)), res, sc_name, cfg)
st.download_button("Working file with REMARKS (xlsx)", xlsx,
                   file_name=sc_file.name.replace(".xlsx", "_RESULT.xlsx"),
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------------------------------------------------------------- 7. Lazada "Edit Price by Custom SKU" file
st.header("7. Final output – Lazada Edit Price file")
tpl = st.file_uploader("Lazada 'Edit Price by Custom SKU' template (xlsx)", type=["xlsx"], key="tpl")
o1, o2, o3 = st.columns(3)
rrp_choice = o1.radio("RRP (column D) to use",
                      ["RRP from masterfile", "Original RRP (current Lazada list price)"])
default_end = (pd.Timestamp(as_of) + pd.DateOffset(months=int(months)) + pd.offsets.MonthEnd(0)).strftime("%Y-%m-%d 23:59:59")
start_txt = o2.text_input("Sale start (yyyy-mm-dd hh:mm:ss)", f"{as_of:%Y-%m-%d} 00:00:00")
end_txt = o3.text_input("Sale end (yyyy-mm-dd hh:mm:ss)", default_end)
p1, p2 = st.columns(2)
incl_inactive = p1.checkbox("Include listings that are inactive on Lazada", True)
max_rows = p2.number_input("Max rows per file (0 = one file)", 0, 100000, 0)

fmt_ok = True
for lbl, v in (("Sale start", start_txt), ("Sale end", end_txt)):
    try:
        dt.datetime.strptime(v, "%Y-%m-%d %H:%M:%S")
    except ValueError:
        st.error(f"{lbl} must look like 2026-12-10 00:00:00"); fmt_ok = False
if fmt_ok and start_txt >= end_txt:
    st.error("Sale end must be after sale start."); fmt_ok = False

if fmt_ok:
    rows = eng.build_edit_rows(res, "masterfile" if rrp_choice.startswith("RRP from") else "original",
                               start_txt, end_txt, incl_inactive)
    dropped = int(res["remarks"].isin(["UPDATE SRP", "REMOVE MD"]).sum()) - len(rows)
    st.caption(f"{len(rows):,} SKUs to upload (UPDATE SRP + REMOVE MD)."
               + (f" {dropped} duplicate / excluded rows left out." if dropped else ""))
    for col, (k, v) in zip(st.columns(4), rows["action"].value_counts().head(4).items()):
        col.metric(k, f"{v:,}")
    st.dataframe(rows.rename(columns={"seller_sku": "Seller SKU", "rrp_out": "RRP", "sale_out": "Sale Amount",
                                      "start_out": "Sale Start", "end_out": "Sale End"}),
                 hide_index=True, width="stretch")
    if not tpl:
        st.info("Upload the Lazada template above to generate the file.")
    elif len(rows):
        parts = eng.write_edit_price(tpl.getvalue(), rows, int(max_rows))
        base = tpl.name.replace(".xlsx", "")
        mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        if len(parts) == 1:
            st.download_button("Download Edit Price file (xlsx)", parts[0][1], file_name=f"{base}_FILLED.xlsx", mime=mime)
        else:
            z = io.BytesIO()
            with zipfile.ZipFile(z, "w") as zf:
                for suf, b in parts:
                    zf.writestr(f"{base}_FILLED{suf}.xlsx", b)
            st.download_button(f"Download {len(parts)} files (zip)", z.getvalue(), file_name=f"{base}_FILLED.zip",
                               mime="application/zip")
