"""DBC Zalora price-update engine (Lazada-style concept).

SC report ('Sheet'): SellerSku A, ShopSku B, Name C, PriceSg D, TempMarkdownPriceSg E,
TempMarkdownFromSg F, TempMarkdownToSg G, ... (A..M). Result columns are added from N:
  N SKU COLOR | O STATUS | P SRP | Q SRP CHECK | R DISCOUNT | S REMARKS
Masterfile (same as the others): SKU colour A, status R, SRP = Dec MD column P.

  SRP CHECK : SRP == TempMarkdownPriceSg (E) - the markdown currently running
  DISCOUNT  : 1 - SRP / PriceSg (D)

REMARKS (first match wins)
  #N/A                  SKU not found / no SRP
  NO DISCOUNT ALL GOOD  discount <= 0 and nothing running  (or SRP already live at 0%)
  REMOVE SRP            discount == 0 but a markdown is currently running
  ALL GOOD              SRP live and the markdown ends at least N months from the as-of date
  UPDATE SRP            SRP live but the markdown ended / ends this month, or the new SRP is not live yet

Output: working file (+ N..S) and the upload sheet = UPDATE SRP + REMOVE SRP rows in the export layout (A..M):
  UPDATE SRP -> E = SRP, F = start, G = end      REMOVE SRP -> E, F, G blank
"""
from __future__ import annotations
import io, datetime as dt
from dataclasses import dataclass
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as cl
import lazada_engine as le

NA = le.NA
REMARKS = ["UPDATE SRP", "REMOVE SRP", "ALL GOOD", "NO DISCOUNT ALL GOOD", NA]
NEW_HEADERS = ["SKU COLOR", "STATUS", "SRP", "SRP CHECK", "DISCOUNT", "REMARKS"]     # cols N..S


@dataclass
class Config:
    sc_header_row: int = 1
    sc_sku: str = "A"
    sc_price: str = "D"
    sc_special: str = "E"
    sc_start: str = "F"
    sc_end: str = "G"
    ref_header_row: int = 1
    ref_key: str = "A"
    ref_status: str | None = "R"
    ref_rrp: str = "B"
    ref_srp: str = "P"
    as_of: dt.datetime = None
    months: int = 2
    out_start: str = "N"


def _tidy(x):
    return int(x) if float(x).is_integer() else x


def process(sc_ws, ref_ws, cfg: Config) -> pd.DataFrame:
    rows = [r for r in range(cfg.sc_header_row + 1, sc_ws.max_row + 1) if sc_ws.cell(r, ci(cfg.sc_sku)).value]
    g = lambda r, c: sc_ws.cell(r, ci(c)).value
    d = pd.DataFrame([dict(row=r, sku=str(g(r, cfg.sc_sku)).strip(), price=le._num(g(r, cfg.sc_price)),
                           special=le._num(g(r, cfg.sc_special)), sp_start=g(r, cfg.sc_start), sp_end=g(r, cfg.sc_end))
                      for r in rows])
    d["sp_start"] = pd.to_datetime(d["sp_start"], errors="coerce")
    d["sp_end"] = pd.to_datetime(d["sp_end"], errors="coerce")
    d["key"] = d["sku"].map(le.sku_color)
    ref = le.read_reference(ref_ws, cfg)
    d = d.merge(ref, on="key", how="left")
    d["found"] = d["key"].isin(ref["key"])
    d.loc[~d["found"], ["rrp", "srp", "lz_status"]] = np.nan
    d = d.rename(columns={"lz_status": "status"})
    as_of = pd.Timestamp(cfg.as_of or dt.datetime.now())
    safe_until = as_of + pd.DateOffset(months=cfg.months)
    d["srp_ok"] = np.isclose(d["special"], d["srp"])
    d["discount"] = np.where(d["price"] > 0, 1 - d["srp"] / d["price"], np.nan)
    running = (d["special"].notna() & (d["sp_start"].isna() | (d["sp_start"] <= as_of))
               & d["sp_end"].notna() & (d["sp_end"] >= as_of)).to_numpy()
    out = []
    for i, r in enumerate(d.itertuples()):
        zero = (not np.isnan(r.discount)) and abs(r.discount) < 1e-9
        if not r.found or np.isnan(r.srp) or np.isnan(r.discount):   out.append(NA)
        elif r.srp_ok and zero:                                      out.append("NO DISCOUNT ALL GOOD")
        elif r.srp_ok:
            out.append("ALL GOOD" if (pd.notna(r.sp_end) and r.sp_end >= safe_until) else "UPDATE SRP")
        elif zero:                                                   out.append("REMOVE SRP" if running[i] else "NO DISCOUNT ALL GOOD")
        elif r.discount < 0:                                         out.append("NO DISCOUNT ALL GOOD")
        else:                                                        out.append("UPDATE SRP")
    d["remarks"] = out
    return d


def _upload_ws(ws, sc_ws, rows: pd.DataFrame, cfg: Config, start: str, end: str):
    last = ci(cfg.out_start) - 1                                    # A..M, same layout as the export
    ws.append([sc_ws.cell(cfg.sc_header_row, c).value for c in range(1, last + 1)])
    e, f, g_ = ci(cfg.sc_special) - 1, ci(cfg.sc_start) - 1, ci(cfg.sc_end) - 1
    for x in rows.itertuples():
        vals = [sc_ws.cell(x.row, c).value for c in range(1, last + 1)]
        if x.remarks == "UPDATE SRP":
            vals[e], vals[f], vals[g_] = _tidy(round(float(x.srp), 2)), start, end
        else:                                                       # REMOVE SRP: clear the running markdown
            vals[e] = vals[f] = vals[g_] = None
        ws.append(vals)


def upload_workbook(sc_ws, d, cfg: Config, sheet_name: str, start: str, end: str) -> bytes:
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet_name
    _upload_ws(ws, sc_ws, d[d["remarks"].isin(["UPDATE SRP", "REMOVE SRP"])], cfg, start, end)
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


def write_working_file(wb, sc_sheet: str, d: pd.DataFrame, cfg: Config, upload_sheet: str, start: str, end: str) -> bytes:
    ws = wb[sc_sheet]
    base = ci(cfg.out_start)
    L = {k: cl(base + i) for i, k in enumerate(["color", "status", "srp", "chk", "disc", "rem"])}
    S, P, E = cfg.sc_sku, cfg.sc_price, cfg.sc_special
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
        put(n, "srp", NA if np.isnan(x.srp) else _tidy(x.srp))
        put(n, "chk", f'=IF(ISNUMBER({L["srp"]}{n}),{L["srp"]}{n}={E}{n},"{NA}")')
        put(n, "disc", f'=IFERROR(1-{L["srp"]}{n}/{P}{n},"{NA}")')
        ws[f'{L["disc"]}{n}'].number_format = "0.0%"
        put(n, "rem", x.remarks)
    if upload_sheet in wb.sheetnames and upload_sheet != sc_sheet:
        del wb[upload_sheet]
    _upload_ws(wb.create_sheet(upload_sheet, wb.sheetnames.index(sc_sheet) + 1), ws, d[d["remarks"].isin(["UPDATE SRP", "REMOVE SRP"])], cfg, start, end)
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()
