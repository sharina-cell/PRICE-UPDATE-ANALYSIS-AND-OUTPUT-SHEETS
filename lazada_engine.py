"""DBC Lazada price-update engine (v2 - every source column is configurable).

Rules
  SKU COLOR : LEFT(SellerSKU,14) when the SKU starts with 2 letters (RS-, KS-), else LEFT(..,15)
  RRP       : masterfile RRP column            RRP CHECK : RRP == list Price
  Status    : masterfile status column (LAZADA STATUS, col AE) looked up per SKU colour; 'remove' => REMOVE
  SRP       : masterfile SRP column (chosen)   SRP CHECK : SRP == SpecialPrice (the SRP currently running)
  DISCOUNT  : 1 - SRP / Price  (negative = new SRP is above the current list price)

REMARKS (first match wins)
  REMOVE      masterfile status says 'remove'
  #N/A        no new SRP found
  SRP check true + RRP check true:  0% discount -> ALL GOOD
                                    special price ends >= as-of + N months -> ALL GOOD, else UPDATE SRP
  0% discount, SRP check false:     special price running -> REMOVE MD, else ALL GOOD
  negative discount                 -> ALL GOOD
  anything else                     -> UPDATE SRP
"""
from __future__ import annotations
import io, datetime as dt
from dataclasses import dataclass
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as cl

NA = "#N/A"
REMARKS = ["ALL GOOD", "UPDATE SRP", "REMOVE MD", "REMOVE", NA]
NEW_HEADERS = ["SKU COLOR", "RRP", "RRP CHECK", "status", "SRP", "SRP CHECK", "DISCOUNT", "REMARKS"]


@dataclass
class Config:
    # Lazada SC report columns
    sc_sku: str = "H"
    sc_price: str = "J"
    sc_special: str = "K"
    sc_start: str = "L"
    sc_end: str = "M"
    # masterfile (price reference) columns
    ref_header_row: int = 1
    ref_key: str = "A"
    ref_status: str | None = "AE"      # masterfile LAZADA STATUS column (None = not used)
    remove_value: object = ("remove",)  # status text(s) that mean the SKU must be removed (str or list)
    ref_rrp: str = "B"
    ref_srp: str = "P"
    # logic
    as_of: dt.datetime = None
    months: int = 2
    out_start: str = "P"


# ------------------------------------------------------------ helpers
def sku_color(sku) -> str:
    sku = str(sku or "").strip()
    return sku[:14] if len(sku) > 2 and sku[2] == "-" else sku[:15]


def _num(v):
    try:
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return np.nan


def col_options(ws, header_row=1, max_cols=60) -> dict:
    """{'A - Header text': 'A', ...} for the dropdowns. Date headers are shown readably."""
    out = {}
    for c in range(1, min(ws.max_column, max_cols) + 1):
        h = ws.cell(header_row, c).value
        if isinstance(h, (dt.datetime, dt.date)):
            txt = h.strftime("%d %b %Y") + ("  (check year)" if h.year < 2020 else "")
        else:
            txt = "" if h is None else str(h).replace("\n", " ")[:45]
        out[f"{cl(c)} - {txt}" if txt else cl(c)] = cl(c)
    return out


def find_header_and_rows(ws, sku_col):
    """Lazada exports have a header row + 'Optional/Mandatory' + description rows. Real data rows
    have a numeric Product ID / sku.skuId. For any other layout every row with a SKU counts."""
    header = next((r for r in range(1, 15) if str(ws.cell(r, 1).value).strip() == "Product ID"), None)
    rows = []
    if header is None:
        header = 1
        rows = [r for r in range(2, ws.max_row + 1) if ws.cell(r, ci(sku_col)).value]
    else:
        for r in range(header + 1, ws.max_row + 1):
            pid = str(ws.cell(r, 1).value or "").strip()
            sid = str(ws.cell(r, ci("E")).value or "").strip()
            if ws.cell(r, ci(sku_col)).value and (pid.isdigit() or sid.isdigit()):
                rows.append(r)
    return header, rows


# ------------------------------------------------------------ reading
def read_template(ws, cfg: Config) -> pd.DataFrame:
    _, rows = find_header_and_rows(ws, cfg.sc_sku)
    g = lambda r, c: ws.cell(r, ci(c)).value
    df = pd.DataFrame([dict(row=r, status_lz=g(r, "F"), seller_sku=str(g(r, cfg.sc_sku)).strip(),
                            price=_num(g(r, cfg.sc_price)), special=_num(g(r, cfg.sc_special)),
                            sp_start=g(r, cfg.sc_start), sp_end=g(r, cfg.sc_end)) for r in rows])
    df["sp_start"] = pd.to_datetime(df["sp_start"], errors="coerce")
    df["sp_end"] = pd.to_datetime(df["sp_end"], errors="coerce")
    return df


def read_reference(ref_ws, cfg: Config):
    """Masterfile table keyed on SKU colour: rrp, srp and the Lazada status text (row-aligned).
    Pass a workbook loaded with data_only=True so formula cells give values."""
    recs = []
    for r in range(cfg.ref_header_row + 1, ref_ws.max_row + 1):
        key = ref_ws.cell(r, ci(cfg.ref_key)).value
        if key in (None, ""):
            continue
        st = ref_ws.cell(r, ci(cfg.ref_status)).value if cfg.ref_status else None
        recs.append(dict(key=str(key).strip(), rrp=_num(ref_ws.cell(r, ci(cfg.ref_rrp)).value),
                         srp=_num(ref_ws.cell(r, ci(cfg.ref_srp)).value),
                         lz_status=None if st in (None, "") else str(st).strip()))
    return pd.DataFrame(recs, columns=["key", "rrp", "srp", "lz_status"]).drop_duplicates("key", keep="first")  # = MATCH(..,0)


# ------------------------------------------------------------ rules
def _as_set(v):
    v = [v] if isinstance(v, str) else (v or [])
    return {str(x).strip().lower() for x in v}


def status_values(ref_ws, cfg: Config) -> list:
    """Distinct values found in the masterfile status column (for the dropdown)."""
    if not cfg.ref_status:
        return []
    vals = {str(ref_ws.cell(r, ci(cfg.ref_status)).value).strip()
            for r in range(cfg.ref_header_row + 1, ref_ws.max_row + 1)
            if ref_ws.cell(r, ci(cfg.ref_status)).value not in (None, "")}
    return sorted(v for v in vals if v.upper() not in ("#N/A", "N/A", "NA"))


def classify(df: pd.DataFrame, as_of, months=2, remove_value=("remove",)) -> pd.DataFrame:
    as_of = pd.Timestamp(as_of)
    safe_until = as_of + pd.DateOffset(months=months)
    d = df.copy().reset_index(drop=True)
    d["rrp_ok"] = np.isclose(d["rrp"], d["price"])
    d["srp_ok"] = np.isclose(d["special"], d["srp"])
    d["discount"] = np.where(d["price"] > 0, 1 - d["srp"] / d["price"], np.nan)
    rm = _as_set(remove_value)
    running = (d["special"].notna() & (d["sp_start"].isna() | (d["sp_start"] <= as_of))
               & d["sp_end"].notna() & (d["sp_end"] >= as_of)).to_numpy()
    out = []
    for i, r in enumerate(d.itertuples()):
        zero = (not np.isnan(r.discount)) and abs(r.discount) < 1e-9
        if pd.notna(r.lz_status) and str(r.lz_status).strip().lower() in rm:
                                                  out.append(("REMOVE", "Masterfile Lazada status = remove"))
        elif np.isnan(r.srp):                     out.append((NA, "No new SRP in masterfile"))
        elif r.srp_ok and r.rrp_ok and zero:      out.append(("ALL GOOD", "0% discount, special price = SRP"))
        elif r.srp_ok and r.rrp_ok:
            if pd.notna(r.sp_end) and r.sp_end >= safe_until:
                                                  out.append(("ALL GOOD", f"SRP live, ends {months}+ months out"))
            else:                                 out.append(("UPDATE SRP", "SRP live but special price ended / ends this month"))
        elif zero:
            out.append(("REMOVE MD", "0% discount but a special price is running") if running[i]
                       else ("ALL GOOD", "0% discount, nothing running"))
        elif r.discount < 0:                      out.append(("ALL GOOD", "New SRP above current price"))
        else:                                     out.append(("UPDATE SRP", "New SRP not live yet"))
    d["remarks"] = [o[0] for o in out]
    d["reason"] = [o[1] for o in out]
    return d


def process(sc_ws, ref_ws, cfg: Config):
    t = read_template(sc_ws, cfg)
    t["key"] = t["seller_sku"].map(sku_color)
    ref = read_reference(ref_ws, cfg)
    t = t.merge(ref, on="key", how="left")
    t["found"] = t["key"].isin(ref["key"])
    t.loc[~t["found"], ["rrp", "srp"]] = np.nan
    return classify(t, cfg.as_of or dt.datetime.now(), cfg.months, cfg.remove_value)


# ------------------------------------------------------------ output
def write_output(wb, df, sheet, cfg: Config, compact=True) -> bytes:
    """Adds the 8 result columns. Lookups/remarks are values, checks are live formulas.
    compact=True drops Lazada's Optional/Mandatory + description rows (header row 1, data from row 2)."""
    ws = wb[sheet]
    header, _ = find_header_and_rows(ws, cfg.sc_sku)
    offset = 0
    if compact:
        offset = int(df["row"].min()) - (header + 1)
        if offset > 0:
            ws.delete_rows(header + 1, offset)
    base = ci(cfg.out_start)
    L = {name: cl(base + i) for i, name in enumerate(["color", "rrp", "rrpchk", "status", "srp", "srpchk", "disc", "rem"])}
    H, J, K = cfg.sc_sku, cfg.sc_price, cfg.sc_special

    def put(n, key, v):
        c = ws[f"{L[key]}{n}"]; c.value = v
        if v == NA:
            c.data_type = "s"                    # filterable text, not an Excel error value

    for i, h in enumerate(NEW_HEADERS):
        ws.cell(header, base + i, h)
    for r in df.itertuples():
        n = r.row - offset
        ws[f"{J}{n}"].value = None if np.isnan(r.price) else r.price
        ws[f"{K}{n}"].value = None if np.isnan(r.special) else r.special
        put(n, "color", f'=IF(MID({H}{n},3,1)="-",LEFT({H}{n},14),LEFT({H}{n},15))')
        put(n, "rrp", NA if np.isnan(r.rrp) else r.rrp)
        put(n, "rrpchk", f'=IFERROR({L["rrp"]}{n}={J}{n},FALSE)')
        put(n, "status", r.lz_status if pd.notna(r.lz_status) else NA)
        put(n, "srp", NA if np.isnan(r.srp) else r.srp)
        put(n, "srpchk", f'=IFERROR({L["srp"]}{n}={K}{n},FALSE)')
        put(n, "disc", f'=IFERROR(1-{L["srp"]}{n}/{J}{n},"{NA}")')
        ws[f'{L["disc"]}{n}'].number_format = "0.0%"
        put(n, "rem", r.remarks)
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


# ------------------------------------------------------------ Lazada "Edit Price by Custom SKU" upload
def build_edit_rows(df: pd.DataFrame, rrp_source="masterfile", start="", end="", include_inactive=True) -> pd.DataFrame:
    """Rows to upload = remarks UPDATE SRP / REMOVE MD (de-duplicated on SellerSKU).
    D (RRP)  : masterfile RRP, or the original RRP (current Lazada list Price)
    E (sale) : new SRP; blank when SRP is not below RRP (i.e. remove the SRP / RRP-only update)
    F, G     : sale start / end - only when a sale amount exists"""
    a = df[df["remarks"].isin(["UPDATE SRP", "REMOVE MD"])].copy()
    if not include_inactive:
        a = a[a["status_lz"] != "inactive"]
    a = a.drop_duplicates("seller_sku", keep="first")
    a["rrp_out"] = a["rrp"] if rrp_source == "masterfile" else a["price"]
    has_sale = a["srp"] < a["rrp_out"] - 1e-9
    a["sale_out"] = np.where(has_sale, a["srp"].round(2), np.nan)
    a["start_out"] = np.where(has_sale, start, "")
    a["end_out"] = np.where(has_sale, end, "")
    rrp_changes = ~np.isclose(a["rrp_out"], a["price"])
    a["action"] = np.select(
        [has_sale, a["special"].notna() & ~has_sale],
        ["Update SRP" + np.where(rrp_changes, " + RRP", ""), "Remove SRP" + np.where(rrp_changes, " + RRP", "")],
        default="Update RRP only")
    return a[["seller_sku", "rrp_out", "sale_out", "start_out", "end_out", "action", "remarks", "price", "special"]]


def write_edit_price(template_bytes: bytes, rows: pd.DataFrame, max_rows: int = 0, sheet="Main"):
    """Fills the Lazada template (A, D, E, F, G from row 4). Returns [(filename_suffix, bytes), ...]."""
    chunks = [rows] if not max_rows else [rows.iloc[i:i + max_rows] for i in range(0, len(rows), max_rows)] or [rows]
    out = []
    for n, part in enumerate(chunks, 1):
        wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
        ws = wb[sheet]
        for r in range(4, max(ws.max_row, 4) + 1):               # clear example rows (A, D:G only; B/C are system columns)
            for c in "ADEFG":
                ws[f"{c}{r}"].value = None
        for i, x in enumerate(part.itertuples(index=False), start=4):
            ws[f"A{i}"].value = x.seller_sku; ws[f"A{i}"].number_format = "@"
            ws[f"D{i}"].value = None if pd.isna(x.rrp_out) else float(x.rrp_out)
            ws[f"E{i}"].value = None if pd.isna(x.sale_out) else float(x.sale_out)
            for col, v in (("F", x.start_out), ("G", x.end_out)):
                ws[f"{col}{i}"].value = v if v else None
                ws[f"{col}{i}"].number_format = "@"
        last = max(4 + len(part) - 1, 1000)                       # keep the template's validations covering every row
        for dv in ws.data_validations.dataValidation:
            first = str(dv.sqref).split(":")[0]
            if first[0] in "FG":
                dv.sqref = openpyxl.worksheet.cell_range.MultiCellRange(f"{first}:{first[0]}{last}")
        buf = io.BytesIO(); wb.save(buf)
        out.append((f"_part{n}" if len(chunks) > 1 else "", buf.getvalue()))
    return out
