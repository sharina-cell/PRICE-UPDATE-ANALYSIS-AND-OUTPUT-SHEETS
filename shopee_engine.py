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

SKU rule: when the SKU cell is blank, the Parent SKU on the same row is used instead.

Outputs: working file (+ columns P..V), Shopee discount-promotion upload sheet (set MD rows),
         optional RRP UPDATE sheet (same columns as the SC report, Price = masterfile RRP).
"""
from __future__ import annotations
import io, copy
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
def first_data_row(ws, cfg: Config) -> int:
    """Raw Shopee exports have 6 header rows (data from row 7); the analyst's working file has 1 (data from row 2)."""
    for r in range(1, 15):
        v = _txt(ws.cell(r, ci(cfg.sc_pid)).value)
        if v.isdigit() and len(v) >= 6:
            return r
    return cfg.sc_header_row + 1


def header_row_of(ws, cfg: Config) -> int:
    """Row holding the display names ('Product ID', 'Product Name', ...) where the new column headers go."""
    for r in range(1, 10):
        if _txt(ws.cell(r, ci(cfg.sc_pid)).value) == "Product ID":
            return r
    return first_data_row(ws, cfg) - 1


def read_sc(ws, cfg: Config) -> pd.DataFrame:
    g = lambda r, c: ws.cell(r, ci(c)).value
    recs = []
    for r in range(first_data_row(ws, cfg), ws.max_row + 1):
        pid, vid, sku, parent = g(r, cfg.sc_pid), g(r, cfg.sc_vid), g(r, cfg.sc_sku), g(r, cfg.sc_parent)
        if all(v in (None, "") for v in (pid, vid, sku)):
            continue
        copied = not _txt(sku) and bool(_txt(parent))
        recs.append(dict(row=r, pid=_txt(pid), pname=_txt(g(r, cfg.sc_pname)), vid=_txt(vid),
                         vname=_txt(g(r, cfg.sc_vname)), parent=_txt(parent),
                         sku=_txt(sku) or _txt(parent), sku_copied=copied, price=le._num(g(r, cfg.sc_price))))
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


def find_export_sheet(wb) -> str:
    for ws in wb:
        if _txt(ws["A1"].value) == "et_title_product_id":
            return ws.title
    return wb.sheetnames[0]


def has_export_header(raw: bytes) -> bool:
    wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True)
    return any(_txt(ws["A1"].value) == "et_title_product_id" for ws in wb)


def _last_col(ws, nrows) -> int:
    return max((c.column for row in ws.iter_rows(min_row=1, max_row=nrows) for c in row if c.value not in (None, "")), default=1)


def _copy_style(src, dst):
    for attr in ("font", "fill", "border", "alignment", "protection"):
        setattr(dst, attr, copy.copy(getattr(src, attr)))
    dst.number_format = src.number_format


def _copy_block(src_ws, dst_ws, nrows: int, ncols: int):
    """Copy the first nrows rows (values, styles, row heights, merges, column widths) - Shopee rejects changed headers."""
    for r in range(1, nrows + 1):
        for c in range(1, ncols + 1):
            s, d = src_ws.cell(r, c), dst_ws.cell(r, c)
            d.value = s.value
            if s.has_style:
                _copy_style(s, d)
        if src_ws.row_dimensions[r].height:
            dst_ws.row_dimensions[r].height = src_ws.row_dimensions[r].height
    for k, dim in src_ws.column_dimensions.items():
        if dim.width:
            dst_ws.column_dimensions[k].width = dim.width
    for rng in src_ws.merged_cells.ranges:
        if rng.max_row <= nrows:
            dst_ws.merge_cells(str(rng))


def _rrp_ws(ws, sc_ws, rows: pd.DataFrame, cfg: Config, tpl_ws=None):
    """Fills ws. With tpl_ws (the original Shopee export / template) rows 1-6 and all columns are copied verbatim,
    then one row per SKU follows from row 7 with Price = masterfile RRP."""
    if tpl_ws is not None:
        start = first_data_row(tpl_ws, cfg)
        ncols = min(_last_col(tpl_ws, start - 1), ci(cfg.out_start) - 1)     # never copy our P..V analysis columns
        _copy_block(tpl_ws, ws, start - 1, ncols)
        proto = [tpl_ws.cell(start, c) for c in range(1, ncols + 1)]
        heads = [_txt(tpl_ws.cell(header_row_of(tpl_ws, cfg), c).value) for c in range(1, ncols + 1)]
        out_row = start
    else:
        ncols = ci(cfg.out_start) - 1
        heads = [_txt(sc_ws.cell(header_row_of(sc_ws, cfg), c).value) for c in range(1, ncols + 1)]
        ws.append(heads)
        proto, out_row = None, 2
    price_i = ci(cfg.sc_price)
    fail_i = next((i + 1 for i, h in enumerate(heads) if h == "Fail Reason"), None)
    for x in rows.itertuples():
        for c in range(1, ncols + 1):
            v = sc_ws.cell(x.row, c).value
            if c == price_i:
                v = _tidy(x.rrp)
            elif c == fail_i:
                v = None
            cell = ws.cell(out_row, c, v)
            if proto is not None and proto[c - 1].has_style:
                _copy_style(proto[c - 1], cell)
        out_row += 1


def rrp_workbook(sc_ws, rows: pd.DataFrame, cfg: Config, template_bytes: bytes | None = None, sheet_name="RRP UPDATE") -> bytes:
    """Standalone RRP update file. With template_bytes it is the original Shopee template itself (all sheets,
    rows 1-6, all columns) with its data rows replaced - the safest way to avoid a Shopee header rejection."""
    if template_bytes:
        wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
        ws = wb[find_export_sheet(wb)]
        start = first_data_row(ws, cfg)
        proto = [copy.copy(ws.cell(start, c)) for c in range(1, ws.max_column + 1)]
        ncols = min(_last_col(ws, start - 1), ci(cfg.out_start) - 1)
        if ws.max_row >= start:
            ws.delete_rows(start, ws.max_row - start + 1)
        if ws.max_column > ncols:                                              # drop analysis columns if the template was a processed file
            ws.delete_cols(ncols + 1, ws.max_column - ncols)
        heads = [_txt(ws.cell(header_row_of(ws, cfg), c).value) for c in range(1, ncols + 1)]
        fail_i = next((i + 1 for i, h in enumerate(heads) if h == "Fail Reason"), None)
        for k, x in enumerate(rows.itertuples()):
            for c in range(1, ncols + 1):
                v = sc_ws.cell(x.row, c).value
                if c == ci(cfg.sc_price):
                    v = _tidy(x.rrp)
                elif c == fail_i:
                    v = None
                cell = ws.cell(start + k, c, v)
                if proto[c - 1].has_style:
                    _copy_style(proto[c - 1], cell)
    else:
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet_name
        _rrp_ws(ws, sc_ws, rows, cfg)
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


def write_working_file(wb, sc_sheet: str, d: pd.DataFrame, cfg: Config, upload_sheet: str,
                       rrp_rows: pd.DataFrame | None = None, rrp_sheet="RRP UPDATE", template_bytes: bytes | None = None) -> bytes:
    """Fills P..V on the SC sheet (lookups/remarks as values, checks as formulas), copies a blank SKU from the
    Parent SKU, then (re)builds the upload sheet and, when rrp_rows is given, the RRP UPDATE sheet - both placed
    right after the SC sheet. The RRP sheet keeps the ORIGINAL SKU cells (nothing is copied into it)."""
    ws = wb[sc_sheet]
    for name in (upload_sheet, rrp_sheet):
        if name in wb.sheetnames and name != sc_sheet:
            del wb[name]
    pos = wb.sheetnames.index(sc_sheet) + 1
    if rrp_rows is not None:                                   # built first, while SKU cells are still original
        tpl_ws = None
        if template_bytes:
            tpl_wb = openpyxl.load_workbook(io.BytesIO(template_bytes)); tpl_ws = tpl_wb[find_export_sheet(tpl_wb)]
        _rrp_ws(wb.create_sheet(rrp_sheet, pos), ws, rrp_rows, cfg, tpl_ws)

    base = ci(cfg.out_start)
    L = {k: cl(base + i) for i, k in enumerate(["color", "status", "rrp", "chk", "srp", "disc", "rem"])}
    S, G = cfg.sc_sku, cfg.sc_price
    hdr = header_row_of(ws, cfg)
    for i, h in enumerate(NEW_HEADERS):
        ws.cell(hdr, base + i, h)

    def put(n, k, v):
        c = ws[f"{L[k]}{n}"]; c.value = v
        if v == NA:
            c.data_type = "s"

    for x in d.itertuples():
        n = x.row
        if x.sku_copied:
            ws[f"{S}{n}"].value = x.sku                        # blank SKU <- Parent SKU
        put(n, "color", f'=IF(MID({S}{n},3,1)="-",LEFT({S}{n},14),LEFT({S}{n},15))')
        put(n, "status", x.status if pd.notna(x.status) else NA)
        put(n, "rrp", NA if np.isnan(x.rrp) else _tidy(x.rrp))
        put(n, "chk", f'=IF(ISNUMBER({L["rrp"]}{n}),{L["rrp"]}{n}={G}{n},"{NA}")')
        put(n, "srp", NA if np.isnan(x.srp) else _tidy(x.srp))
        put(n, "disc", f'=IFERROR(1-{L["srp"]}{n}/{G}{n},"{NA}")')
        ws[f'{L["disc"]}{n}'].number_format = "0.0%"
        put(n, "rem", x.remarks)

    _upload_ws(wb.create_sheet(upload_sheet, pos), d[d["remarks"] == "set MD"])
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()
