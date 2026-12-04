"""DBC TikTok Shop price-update engine (Shopee-style concept).

SC report ('Template' sheet): Product ID A, Category B, Product name C, SKU ID D, Variation Option E,
Retail Price F, Seller SKU G.  Result columns are added from H:
  H SKU COLOR | I STATUS | J SRP | K DISCOUNT | L REMARKS
Masterfile (same as Lazada / Shopee): SKU colour A, status R, SRP = Dec MD column P (not Shopee's col T).

REMARKS (first match wins)
  #N/A         SKU not found in masterfile / no SRP
  REMOVE       masterfile status is one of the 'remove' values, or the style colour is in the manual REMOVE list
  NO DISCOUNT  discount = 1 - SRP / Retail Price  <= 0
  SET MD       discount > 0

Output: working file (+ H..L) and the TikTok deal-price upload sheet (SET MD rows):
  Product_id | SKU_id | Deal Price | (limits left blank)
"""
from __future__ import annotations
import io
from dataclasses import dataclass, field
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as cl
import lazada_engine as le

NA = le.NA
REMARKS = ["SET MD", "NO DISCOUNT", "REMOVE", NA]
NEW_HEADERS = ["SKU COLOR", "STATUS", "SRP", "DISCOUNT", "REMARKS"]          # cols H..L
UPLOAD_HEADERS = ["Product_id (required)", "SKU_id (required)", "Deal Price (required)",
                  "Total Purchase Limit (optional)\n1. Total Purchase Limit ≤ Stock\n2. Blank refers to no limit",
                  "Buyer purchase limit（optional）\n1. 1 ≤ Buyer purchase limit ≤ 99\n2. Blank refers to no limit"]


@dataclass
class Config:
    sc_header_row: int = 1
    sc_pid: str = "A"
    sc_skuid: str = "D"
    sc_price: str = "F"
    sc_sku: str = "G"
    ref_header_row: int = 1
    ref_key: str = "A"
    ref_status: str | None = "R"
    ref_rrp: str = "B"                # not used for remarks; kept so the shared reader works
    ref_srp: str = "P"
    remove_value: object = ("remove",)
    force_remove: tuple = field(default_factory=tuple)   # style colours (or SKU prefixes) to force to REMOVE
    out_start: str = "H"


def _txt(v):
    return "" if v is None else str(v).strip()


def _tidy(x):
    return int(x) if float(x).is_integer() else x


def read_sc(ws, cfg: Config) -> pd.DataFrame:
    g = lambda r, c: ws.cell(r, ci(c)).value
    recs = []
    for r in range(cfg.sc_header_row + 1, ws.max_row + 1):
        pid, sid, sku = g(r, cfg.sc_pid), g(r, cfg.sc_skuid), g(r, cfg.sc_sku)
        if all(v in (None, "") for v in (pid, sid, sku)):
            continue
        recs.append(dict(row=r, pid=_txt(pid), skuid=_txt(sid), sku=_txt(sku), price=le._num(g(r, cfg.sc_price))))
    return pd.DataFrame(recs)


def process(sc_ws, ref_ws, cfg: Config) -> pd.DataFrame:
    d = read_sc(sc_ws, cfg)
    d["key"] = d["sku"].map(lambda s: le.sku_color(s) if s else None)
    ref = le.read_reference(ref_ws, cfg)
    d = d.merge(ref, on="key", how="left")
    d["found"] = d["key"].notna() & d["key"].isin(ref["key"])
    d.loc[~d["found"], ["rrp", "srp", "lz_status"]] = np.nan
    d = d.rename(columns={"lz_status": "status"})
    d["discount"] = np.where(d["price"] > 0, 1 - d["srp"] / d["price"], np.nan)
    rm = le._as_set(cfg.remove_value)
    forced = {x.strip().upper() for x in cfg.force_remove if x and x.strip()}
    out = []
    for r in d.itertuples():
        if not r.found:                                                              out.append(NA)
        elif (pd.notna(r.status) and str(r.status).strip().lower() in rm) or \
                (forced and (r.key.upper() in forced or any(r.sku.upper().startswith(f) for f in forced))):
                                                                                     out.append("REMOVE")
        elif np.isnan(r.srp) or np.isnan(r.discount):                                out.append(NA)
        elif r.discount > 1e-9:                                                      out.append("SET MD")
        else:                                                                        out.append("NO DISCOUNT")
    d["remarks"] = out
    return d


def _upload_ws(ws, rows: pd.DataFrame):
    ws.append(UPLOAD_HEADERS)
    for x in rows.itertuples():
        ws.append([x.pid, x.skuid, _tidy(round(float(x.srp), 2)), None, None])
    ws.row_dimensions[1].height = 140.25
    for c in ws[1]:
        c.font = openpyxl.styles.Font(bold=True)
        c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")


def upload_workbook(d: pd.DataFrame, sheet_name: str) -> bytes:
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet_name
    _upload_ws(ws, d[d["remarks"] == "SET MD"])
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


def write_working_file(wb, sc_sheet: str, d: pd.DataFrame, cfg: Config, upload_sheet: str) -> bytes:
    ws = wb[sc_sheet]
    base = ci(cfg.out_start)
    L = {k: cl(base + i) for i, k in enumerate(["color", "status", "srp", "disc", "rem"])}
    S, P = cfg.sc_sku, cfg.sc_price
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
        put(n, "disc", f'=IFERROR(1-{L["srp"]}{n}/{P}{n},"{NA}")')
        ws[f'{L["disc"]}{n}'].number_format = "0.0%"
        put(n, "rem", x.remarks)
    if upload_sheet in wb.sheetnames and upload_sheet != sc_sheet:
        del wb[upload_sheet]
    _upload_ws(wb.create_sheet(upload_sheet, wb.sheetnames.index(sc_sheet) + 1), d[d["remarks"] == "SET MD"])
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()
