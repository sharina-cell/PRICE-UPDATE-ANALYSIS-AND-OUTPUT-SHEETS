"""DBC Shopee price-update engine.

Same masterfile as Lazada. Columns are configurable; defaults:
  masterfile : SKU colour = A, RRP = B, STATUS = R, MD price (FOR SHOPEE) = T
  SC report  : Product ID A, Name B, Variation ID C, Variation name D, Parent SKU E, SKU F, Price G

REMARKS (first match wins)
  #N/A               SKU blank / not found in masterfile / no MD price
  REMOVE             masterfile status is one of the 'remove' values (e.g. remove, Tiktok OK, Shopee Remove)
  set MD             discount = 1 - SRP / Price  >  0
  no discount        discount == 0
  negative discount  discount <  0   (SRP above the current price)

Outputs: working file (+ columns P..V), Shopee discount-promotion upload sheet (set MD rows),
         optional RRP UPDATE sheet (same columns as the SC report, Price = masterfile RRP).
"""
from __future__ import annotations
import io
from dataclasses import dataclass
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as cl
import lazada_engine as le

NA = le.NA
REMARKS = ["set MD", "no discount", "negative discount", "REMOVE", NA]
NEW_HEADERS = ["SKU COLOR", "STATUS", "RRP", "RRP CHECK", "SRP", "discount", "remarks"]   # cols P..V
UPLOAD_HEADERS = ["Product ID", "Product\xa0Name(Optional)", "Parent\xa0SKU.\xa0Ref.\xa0No.(Optional)",
                  "Variation ID", "Variation\xa0name(Optional)", "SKU\xa0Ref.\xa0No.(Optional)",
                  "Original price (Optional)", "Discount price", "Purchase Limit (Optional)"]


@dataclass
class Config:
    # Shopee SC report
    sc_header_row: int = 1
    sc_pid: str = "A"
    sc_pname: str = "B"
    sc_vid: str = "C"
    sc_vname: str = "D"
    sc_parent: str = "E"
    sc_sku: str = "F"
    sc_price: str = "G"
    # masterfile
    ref_header_row: int = 1
    ref_key: str = "A"
    ref_status: str | None = "R"
    ref_rrp: str = "B"
    ref_srp: str = "T"
    remove_value: object = ("remove", "tiktok ok, shopee remove")
    out_start: str = "P"


def _txt(v):
    return "" if v is None else str(v).strip()


def _tidy(x):
    return int(x) if float(x).is_integer() else x


# ------------------------------------------------------------ reading / rules
def read_sc(ws, cfg: Config) -> pd.DataFrame:
    g = lambda r, c: ws.cell(r, ci(c)).value
    recs = []
    for r in range(cfg.sc_header_row + 1, ws.max_row + 1):
        pid, vid, sku = g(r, cfg.sc_pid), g(r, cfg.sc_vid), g(r, cfg.sc_sku)
        if all(v in (None, "") for v in (pid, vid, sku)):
            continue
        recs.append(dict(row=r, pid=_txt(pid), pname=_txt(g(r, cfg.sc_pname)), vid=_txt(vid),
                         vname=_txt(g(r, cfg.sc_vname)), parent=_txt(g(r, cfg.sc_parent)),
                         sku=_txt(sku), price=le._num(g(r, cfg.sc_price))))
    return pd.DataFrame(recs)


def process(sc_ws, ref_ws, cfg: Config) -> pd.DataFrame:
    d = read_sc(sc_ws, cfg)
    d["key"] = d["sku"].map(lambda s: le.sku_color(s) if s else None)
    ref = le.read_reference(ref_ws, cfg)                       # key, rrp, srp, lz_status (duck-typed cfg)
    d = d.merge(ref, on="key", how="left")
    d["found"] = d["key"].notna() & d["key"].isin(ref["key"])
    d.loc[~d["found"], ["rrp", "srp", "lz_status"]] = np.nan
    d = d.rename(columns={"lz_status": "status"})
    rm = le._as_set(cfg.remove_value)
    d["rrp_ok"] = np.isclose(d["rrp"], d["price"])
    d["discount"] = np.where(d["price"] > 0, 1 - d["srp"] / d["price"], np.nan)
    out = []
    for r in d.itertuples():
        if not r.found:                                            out.append(NA)
        elif pd.notna(r.status) and str(r.status).strip().lower() in rm: out.append("REMOVE")
        elif np.isnan(r.srp) or np.isnan(r.discount):              out.append(NA)
        elif abs(r.discount) < 1e-9:                               out.append("no discount")
        elif r.discount > 0:                                       out.append("set MD")
        else:                                                      out.append("negative discount")
    d["remarks"] = out
    return d


def rrp_candidates(d: pd.DataFrame, include=("set MD",)) -> pd.DataFrame:
    """Rows whose list price differs from the masterfile RRP (not removed / not #N/A)."""
    return d[d["found"] & d["rrp"].notna() & ~d["rrp_ok"] & d["remarks"].isin(include)]


# ------------------------------------------------------------ writing
def _upload_ws(ws, rows: pd.DataFrame):
    ws.append(UPLOAD_HEADERS)
    for x in rows.itertuples():
        ws.append([x.pid, x.pname, x.parent or None, x.vid, x.vname, x.sku, _tidy(x.price),
                   _tidy(round(float(x.srp), 2)), None])


def upload_workbook(d: pd.DataFrame, sheet_name: str) -> bytes:
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet_name
    _upload_ws(ws, d[d["remarks"] == "set MD"])
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


def _rrp_ws(ws, sc_ws, rows: pd.DataFrame, cfg: Config):
    last = ci(cfg.out_start) - 1
    heads = [sc_ws.cell(cfg.sc_header_row, c).value for c in range(1, last + 1)]
    ws.append(heads)
    price_i, fail_i = ci(cfg.sc_price) - 1, next((i for i, h in enumerate(heads) if str(h).strip() == "Fail Reason"), None)
    for x in rows.itertuples():
        vals = [sc_ws.cell(x.row, c).value for c in range(1, last + 1)]
        vals[price_i] = _tidy(x.rrp)
        if fail_i is not None:
            vals[fail_i] = None
        ws.append(vals)


def rrp_workbook(sc_ws, rows: pd.DataFrame, cfg: Config, sheet_name="RRP UPDATE") -> bytes:
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet_name
    _rrp_ws(ws, sc_ws, rows, cfg)
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


def write_working_file(wb, sc_sheet: str, d: pd.DataFrame, cfg: Config, upload_sheet: str,
                       rrp_rows: pd.DataFrame | None = None, rrp_sheet="RRP UPDATE") -> bytes:
    """Fills P..V on the SC sheet (lookups/remarks as values, checks as formulas), then (re)builds the
    upload sheet and, when rrp_rows is given, the RRP UPDATE sheet - placed right after the SC sheet."""
    ws = wb[sc_sheet]
    base = ci(cfg.out_start)
    L = {k: cl(base + i) for i, k in enumerate(["color", "status", "rrp", "chk", "srp", "disc", "rem"])}
    S, G = cfg.sc_sku, cfg.sc_price
    for i, h in enumerate(NEW_HEADERS):
        ws.cell(cfg.sc_header_row, base + i, h)

    def put(n, k, v):
        c = ws[f"{L[k]}{n}"]; c.value = v
        if v == NA:
            c.data_type = "s"

    for x in d.itertuples():
        n = x.row
        put(n, "color", f'=IF(MID({S}{n},3,1)="-",LEFT({S}{n},14),LEFT({S}{n},15))')
        put(n, "status", x.status if pd.notna(x.status) else NA)
        put(n, "rrp", NA if np.isnan(x.rrp) else _tidy(x.rrp))
        put(n, "chk", f'=IF(ISNUMBER({L["rrp"]}{n}),{L["rrp"]}{n}={G}{n},"{NA}")')
        put(n, "srp", NA if np.isnan(x.srp) else _tidy(x.srp))
        put(n, "disc", f'=IFERROR(1-{L["srp"]}{n}/{G}{n},"{NA}")')
        ws[f'{L["disc"]}{n}'].number_format = "0.0%"
        put(n, "rem", x.remarks)

    for name in (upload_sheet, rrp_sheet):
        if name in wb.sheetnames and name != sc_sheet:
            del wb[name]
    pos = wb.sheetnames.index(sc_sheet) + 1
    _upload_ws(wb.create_sheet(upload_sheet, pos), d[d["remarks"] == "set MD"])
    if rrp_rows is not None:
        _rrp_ws(wb.create_sheet(rrp_sheet, pos + 1), ws, rrp_rows, cfg)
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()
