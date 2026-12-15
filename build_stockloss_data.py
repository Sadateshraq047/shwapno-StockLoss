# -*- coding: utf-8 -*-
"""
Shwapno - STOCK LOSS PROFILING data builder
============================================
Reads:
  - the Stock Loss CSVs you already extracted (Jan26_IL.csv, Feb26_IL.csv, ...)
    columns: Outlet Code, Article Code, PHY-EPS QTY, PHY-EPS Value,
             PHY-SAP+Initial QTY, PHY-SAP+Initial Value, Inventory Date
  - the receiving table in MySQL pc2 (plant, material, movement_type, supplier, name_1)
  - DimArticle / DimOutlet / DimSupplier from the same workbook used by
    Receiving Watch / Pricing Watch (SDT_Database_Template (2).xlsx)

Logic
  STOCK LOSS   = NET of every row's PHY-SAP+Initial QTY/Value, signed: negative
                 rows (real loss) and positive rows (excess/overage) are BOTH
                 summed, per Outlet+Article(+Month), so a positive row nets
                 against negative rows in the same group instead of being
                 dropped. The resulting total/row can come out positive (net
                 loss - the usual case), zero, or negative (net excess).
  DISTRIBUTION TYPE per Outlet+Article, from receiving rows whose movement_type
  is a real goods-receipt type (same set as Receiving Watch):
    DSD          -> at least one of those rows has a non-blank supplier
                    (supplier code resolved to a name via DimSupplier, falling
                    back to name_1, falling back to the raw code)
    Centralized  -> rows exist but supplier is blank on all of them
    Supplier not found -> no qualifying receiving rows for that Outlet+Article at all

Writes small gzip JSON files into .\\data for the dashboard (index.html, built
in a follow-up step), plus plain CSVs for your own review:
    data\\meta.json               lookups: outlets, articles, suppliers, months
    data\\stockloss_monthly.json.gz   one record per Outlet+Article+Month
    data\\stockloss_overall.json.gz   one record per Outlet+Article (totals)
    stockloss_profile.csv         same overall data, human-readable
    stockloss_profile_monthly.csv same monthly data, human-readable
    anomalies_log.csv             anything that didn't map cleanly

Run:   py build_stockloss_data.py        (asks for the MySQL password, nothing is saved)
Needs: pip install pandas openpyxl pymysql
"""
import csv
import getpass
import gzip
import json
import math
import os
import re
import time
from collections import defaultdict

import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
CFG = dict(
    host="127.0.0.1", port=3306, user="root", db="pc2",
    stockloss_dir=r"D:\Inventory Loss\_extracted",
    dim_xlsx=r"D:\pc2\SDT_Database_Template (2).xlsx",
    out_dir=os.path.join(HERE, "data"),
    # real goods-receipt movement types (same set Receiving Watch uses) --
    # a return/adjustment row must never be able to create a "supplier"
    receiving_movement_types=["101", "102", "122", "161", "162",
                               "303", "304", "305", "551", "552", "Z03", "Z04"],
    blank_supplier_values=["", "0", "none", "null", "n/a", "na"],
    # keep only these Master Category labels (case-insensitive match against
    # DimArticle's MasterCategory column) - anything else collapses to blank
    # instead of cluttering the dashboard's Master Category filter
    master_categories=["Company goods", "Loose Commodity", "Packed Commodity",
                        "Fresh produce", "General merchandise", "Lifestyle"],
    # focus_start_month: Stock Loss Value/Qty/cards/charts/filters/trend/the
    # Outlet+Supplier loss side all run on every loaded month from here ONWARD
    # - this is a rolling window, not a fixed list: the moment a Dec26 (or
    # Jan27, Feb27, ...) Stock Loss CSV shows up in stockloss_dir it's picked
    # up automatically, no code change needed. Set to None to use every month
    # that's been loaded, with no start cutoff.
    focus_start_month="Jul26",
    # investigating_months: the wider window used ONLY to compute "Months With
    # Loss" and "Loss Incidents" (how chronic/recurring a pair's loss is across
    # the whole investigation so far) - everything else in the dashboard stays
    # scoped to focus_start_month above. None = every month that's been loaded
    # (currently Jan26-Nov26; also grows automatically as new months arrive).
    investigating_months=None,
)
CFG["recv_archive_file"] = os.path.join(HERE, "recv_frozen_archive.json.gz")
CFG["recv_freeze_state_file"] = os.path.join(HERE, "recv_freeze_state.json")
_MASTER_LOOKUP = {m.lower(): m for m in CFG["master_categories"]}


def canonical_master(v):
    v = clean_val(v)
    if v is None:
        return None
    return _MASTER_LOOKUP.get(v.strip().lower())

T0 = time.time()
def log(msg):
    print("[%7.1fs] %s" % (time.time() - T0, msg), flush=True)


# ----------------------------------------------------------------------------- small helpers
def clean_code(s):
    """'2100001.0' -> '2100001' (strip a trailing .0 the same way the other builds do)."""
    s = s.astype("string").str.strip().fillna("")
    return s.str.replace(r"\.0+$", "", regex=True).astype(object)


def _normalize_movement(mt):
    if mt is None:
        return ""
    s = str(mt).strip()
    s = re.sub(r"\.0+$", "", s)  # "101.0" / "101.00" -> "101"
    return s.upper()


def normalize_code(c):
    """'2100001.0' -> '2100001' (codes out of MySQL commonly carry this suffix,
    same issue your other builds' clean_code() fixes for DimArticle). A blank/
    missing code (None, float NaN, or the literal text 'nan'/'none' pandas
    leaves behind) returns '' rather than the string 'NAN' - such a row has no
    real Outlet/Article and must never pass as one downstream."""
    if c is None:
        return ""
    try:
        if isinstance(c, float) and math.isnan(c):
            return ""
    except TypeError:
        pass
    s = str(c).strip()
    if s.lower() in ("nan", "none", "<na>", ""):
        return ""
    s = re.sub(r"\.0+$", "", s)
    return s.upper()


_MON_ORDER = {m: i for i, m in enumerate(
    ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"])}


def month_sort_key(label):
    """'Jan26' -> (26, 0), 'Dec25' -> (25, 11) - so months sort chronologically
    instead of the alphabetical order pandas groupby/sorted() would give them
    ('Apr, Aug, Dec, Feb, Jan, ...'), which silently scrambled the trend chart
    and the dashboard's month-range filter."""
    m = re.match(r"([A-Za-z]{3})(\d{2,4})", str(label).strip())
    if not m:
        return (9999, 99)  # unrecognised labels sort last, don't crash
    mon, yr = m.group(1).title(), int(m.group(2))
    return (yr, _MON_ORDER.get(mon, 99))


def clean_val(v):
    """A blank Excel cell in a dtype=str column still comes back as float NaN,
    not an empty string. Left as-is, NaN ends up written as the bare token
    NaN by json.dump - which is not valid JSON and breaks the dashboard's
    JSON.parse. Turn any such NaN (and the literal strings 'nan'/'none' some
    exports leave behind) into a clean None/''"""
    if v is None:
        return None
    try:
        if isinstance(v, float) and math.isnan(v):
            return None
    except TypeError:
        pass
    s = str(v).strip()
    if s.lower() in ("nan", "none", "<na>", ""):
        return None
    return s


def pick_col(cols, candidates):
    low = {c.lower().strip(): c for c in cols}
    for cand in candidates:
        if cand.lower() in low:
            return low[cand.lower()]
    return None


class Enc:
    """value -> int code (stable across calls), same trick the other builds use
    to keep the JSON small."""
    def __init__(self):
        self.d, self.l = {}, []
    def __call__(self, v):
        if v not in self.d:
            self.d[v] = len(self.l)
            self.l.append(v)
        return self.d[v]


# ----------------------------------------------------------------------------- Stock Loss CSVs
def load_stockloss(stockloss_dir):
    files = sorted(
        {f for f in os.listdir(stockloss_dir) if f.lower().endswith(".csv") and "_il" in f.lower()},
        key=lambda f: month_sort_key(re.sub(r"_\d+$", "", os.path.splitext(f)[0]).replace("_IL", "").replace("_il", "")))
    if not files:
        raise FileNotFoundError(f"No *_IL*.csv files found in {stockloss_dir}")

    frames = []
    for fn in files:
        df = pd.read_csv(os.path.join(stockloss_dir, fn), encoding="utf-8-sig")
        month_label = re.sub(r"_\d+$", "", os.path.splitext(fn)[0]).replace("_IL", "")
        df["__month"] = month_label
        frames.append(df)
    combined = pd.concat(frames, ignore_index=True)
    # normalize codes the same way everywhere (strip a trailing ".0" etc.); a
    # missing/NaN code becomes '' here rather than the literal text "NAN"
    combined["Outlet Code"] = combined["Outlet Code"].map(normalize_code)
    combined["Article Code"] = combined["Article Code"].map(normalize_code)

    # Every outlet's raw Physical Inventory Report carries its own built-in
    # "Grand Total" row at the bottom of the sheet, with a blank Article Code
    # and a Value equal to the SUM of every real SKU row above it for that
    # outlet+month. inventory_loss_extract.py's blank-row skip only catches a
    # literal empty string, not pandas' float NaN, so this total row slips
    # through as if it were a normal SKU row - meaning every outlet's loss is
    # counted TWICE (once via its real rows, once again via this one row).
    # Confirmed against the November/October/September company summary PDFs:
    # summing only the blank-Article-Code rows across all of that month's
    # outlets reproduces the official 100% Physical Inventory stock gap
    # almost exactly, while the real rows alone sum to the identical figure -
    # proof the two are the same total counted twice, not two different
    # figures. Drop these rows entirely rather than keep them "uncounted
    # toward any pair" as before: they were never a real Outlet+Article loss
    # record and always doubled the true total when summed in.
    blank_article = combined["Article Code"] == ""
    if blank_article.any():
        log(f"  Dropping {blank_article.sum()} report-level Grand Total rows "
            f"(blank Article Code - these doubled every outlet's stock loss total).")
        combined = combined[~blank_article].reset_index(drop=True)
    return combined


def filter_loss_rows(df):
    """Net stock variance: EVERY row with a numeric PHY-SAP+Initial QTY, not
    just the negative (loss) ones - a positive row (excess/overage) is kept
    too, instead of being dropped, and nets against loss rows in the same
    Outlet+Article(+Month) group when summed in aggregate_stockloss().

    Sign convention, chosen to match what "Stock Loss Qty/Value" meant before
    (a positive number = loss) while generalizing it to a net figure: this
    flips the raw column's sign (Stock Loss = -1 * PHY-SAP+Initial), so a
    negative raw qty (real loss) still becomes a positive Stock Loss number,
    and a positive raw qty (excess) becomes NEGATIVE here - a pair that nets
    out to more excess than loss over the period shows up as a negative Stock
    Loss Value/Qty, flagging it as net-excess rather than net-loss, rather
    than being silently excluded as it was before.

    Only rows where the qty column failed to parse as a number at all are
    dropped (never by sign)."""
    qty_col, val_col = "PHY-SAP+Initial QTY", "PHY-SAP+Initial Value"
    df = df.copy()
    df[qty_col] = pd.to_numeric(df[qty_col], errors="coerce")
    df[val_col] = pd.to_numeric(df[val_col], errors="coerce")
    loss = df[df[qty_col].notna()].copy()
    loss["Stock Loss Qty"] = -loss[qty_col]
    loss["Stock Loss Value"] = -loss[val_col].fillna(0)
    return loss


def aggregate_stockloss(loss_df):
    monthly = (
        loss_df.groupby(["Outlet Code", "Article Code", "__month"], as_index=False)
        .agg(**{"Stock Loss Qty": ("Stock Loss Qty", "sum"),
                 "Stock Loss Value": ("Stock Loss Value", "sum"),
                 "Loss Incidents": ("Stock Loss Qty", "count")})
        .rename(columns={"__month": "Month"})
    )
    # sort chronologically (not alphabetically) so month_enc() below, and therefore
    # meta.json's "months" list and the dashboard's trend chart / date filter, come out
    # in real calendar order instead of 'Apr, Aug, Dec, Feb, Jan, ...'
    monthly = monthly.sort_values(by="Month", key=lambda s: s.map(month_sort_key)).reset_index(drop=True)
    overall = (
        monthly.groupby(["Outlet Code", "Article Code"], as_index=False)
        .agg(**{"Total Stock Loss Qty": ("Stock Loss Qty", "sum"),
                 "Total Stock Loss Value": ("Stock Loss Value", "sum"),
                 "Months With Loss": ("Month", "nunique"),
                 "Total Loss Incidents": ("Loss Incidents", "sum")})
    )
    return overall, monthly


# ----------------------------------------------------------------------------- Dimensions
def load_dims(dim_xlsx):
    log("Reading DimArticle / DimOutlet / DimSupplier (the big workbook takes a bit)...")
    xl = pd.ExcelFile(dim_xlsx)
    a = xl.parse("DimArticle", dtype=str)
    o = xl.parse("DimOutlet", dtype=str)
    s = xl.parse("DimSupplier", dtype=str) if "DimSupplier" in xl.sheet_names else pd.DataFrame()

    art_code_col = pick_col(a.columns, ["ArticleNo", "Article Code", "Material"])
    art_name_col = pick_col(a.columns, ["ArticleName", "Article Name"])
    art_cat_col = pick_col(a.columns, ["Cat 3", "Category3", "Category"])
    art_master_col = pick_col(a.columns, ["MasterCategory", "Master Category"])

    out_code_col = pick_col(o.columns, ["OutletCode", "Outlet Code"])
    out_name_col = pick_col(o.columns, ["OutletName", "Outlet Name"])
    out_region_col = pick_col(o.columns, ["RegionName", "Region"])
    out_zone_col = pick_col(o.columns, ["Zone"])

    master_series = a[art_master_col] if art_master_col else pd.Series([None] * len(a), index=a.index)
    article_map = {}
    for code, name, cat, master in zip(clean_code(a[art_code_col]), a[art_name_col], a[art_cat_col], master_series):
        if code:
            article_map[code.upper()] = {"name": clean_val(name), "category": clean_val(cat), "master": canonical_master(master)}

    outlet_map = {}
    for code, name, region, zone in zip(
        o[out_code_col].astype("string").str.strip().fillna(""),
        o[out_name_col], o[out_region_col], o[out_zone_col],
    ):
        if code:
            outlet_map[code.upper()] = {"name": clean_val(name), "region": clean_val(region), "zone": clean_val(zone)}

    supplier_map = {}
    if not s.empty:
        sc_col = pick_col(s.columns, ["SupplierCode"])
        sn_col = pick_col(s.columns, ["SupplierName"])
        for code, name in zip(s[sc_col], s[sn_col]):
            code = normalize_code(code)
            name = clean_val(name)
            if code and name:
                supplier_map[code] = name

    log(f"  {len(article_map)} articles, {len(outlet_map)} outlets, {len(supplier_map)} suppliers.")
    return article_map, outlet_map, supplier_map


# ----------------------------------------------------------------------------- Receiving / DSD classification
def fetch_receiving_rows(cfg, password):
    """Kept for reference / manual use - the normal build path below uses
    fetch_receiving_rows_live(), which only pulls the still-open months."""
    import pymysql
    conn = pymysql.connect(host=cfg["host"], port=cfg["port"], user=cfg["user"],
                            password=password, database=cfg["db"])
    try:
        cur = conn.cursor()
        cur.execute("SELECT plant, material, movement_type, supplier, name_1, amt_in_loc_cur FROM receiving")
        return cur.fetchall()
    finally:
        conn.close()


# ----------------------------------------------------------------------------- Jul-onward receiving archive:
# frozen (closed) months are cached locally forever and never re-queried;
# only the still-open month(s) get pulled from MySQL on every rebuild, and the
# script asks (once a month has fully closed) whether to freeze it in.
def month_key(d):
    return "%04d-%02d" % (d.year, d.month)


def month_add(ym, n):
    y, m = int(ym[:4]), int(ym[5:7])
    m += n
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    return "%04d-%02d" % (y, m)


def load_freeze_state(path):
    if not os.path.exists(path):
        return {"frozen_through": None}
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def save_freeze_state(path, state):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(state, f, indent=2)


def load_frozen_archive(path):
    """Returns (rows_with_date) where each row is
    [posting_date_iso, plant, material, movement_type, supplier, name_1, amt]."""
    if not os.path.exists(path):
        return []
    with gzip.open(path, "rt", encoding="utf-8") as f:
        return json.load(f)["rows"]


def append_to_frozen_archive(path, new_rows_with_date):
    existing = load_frozen_archive(path)
    existing.extend(new_rows_with_date)
    with gzip.open(path, "wt", encoding="utf-8") as f:
        json.dump({"columns": ["posting_date", "plant", "material", "movement_type",
                                "supplier", "name_1", "amt_in_loc_cur"],
                   "rows": existing}, f, separators=(",", ":"), default=str)


def fetch_receiving_rows_live(cfg, password, since_date):
    """Only rows with posting_date >= since_date - i.e. the still-open month(s)
    that the frozen archive doesn't cover yet. Returns 7-tuples INCLUDING
    posting_date (needed to decide what's eligible to freeze); the caller
    strips it before handing rows to classify_distribution/etc."""
    import pymysql
    conn = pymysql.connect(host=cfg["host"], port=cfg["port"], user=cfg["user"],
                            password=password, database=cfg["db"])
    try:
        cur = conn.cursor()
        cur.execute(
            "SELECT posting_date, plant, material, movement_type, supplier, name_1, amt_in_loc_cur "
            "FROM receiving WHERE posting_date >= %s", (since_date,))
        return cur.fetchall()
    finally:
        conn.close()


def load_receiving_with_freeze(cfg, password):
    """The normal (non-demo) receiving data path: frozen archive (instant,
    local) + a live MySQL query scoped to only the still-open month(s), with
    a once-a-month prompt to freeze whatever has just closed. Returns a plain
    list of (plant, material, movement_type, supplier, name_1, amt) 6-tuples,
    exactly what classify_distribution/outlet_*_receiving_stats expect - same
    shape as the old unconditional fetch_receiving_rows() call."""
    import datetime as _dt
    state = load_freeze_state(cfg["recv_freeze_state_file"])
    frozen_through = state.get("frozen_through")  # e.g. "2026-09", or None

    frozen_raw = load_frozen_archive(cfg["recv_archive_file"])
    log(f"  Frozen archive: {len(frozen_raw)} rows"
        + (f" (through {frozen_through})." if frozen_through else " (none yet)."))

    live_start_ym = month_add(frozen_through, 1) if frozen_through else "2026-07"
    live_start_date = _dt.date(int(live_start_ym[:4]), int(live_start_ym[5:7]), 1)

    log(f"  Querying MySQL live for posting_date >= {live_start_date} ...")
    live_raw = fetch_receiving_rows_live(cfg, password, live_start_date)
    log(f"  {len(live_raw)} live rows read.")

    today = _dt.date.today()
    current_ym = month_key(today)
    months_present = sorted({month_key(r[0]) for r in live_raw if r[0] is not None})
    closed_months = [m for m in months_present if m < current_ym]
    if closed_months:
        label = closed_months[0] if len(closed_months) == 1 else f"{closed_months[0]}..{closed_months[-1]}"
        ans = input(f"\n{label} now fully closed - freeze into the permanent local "
                    f"archive so it's never re-queried live again? [y/N]: ").strip().lower()
        if ans == "y":
            to_freeze = [r for r in live_raw if month_key(r[0]) in closed_months]
            append_to_frozen_archive(
                cfg["recv_archive_file"],
                [[r[0].isoformat(), r[1], r[2], r[3], r[4], r[5], r[6]] for r in to_freeze])
            state["frozen_through"] = closed_months[-1]
            save_freeze_state(cfg["recv_freeze_state_file"], state)
            live_raw = [r for r in live_raw if month_key(r[0]) not in closed_months]
            frozen_raw = load_frozen_archive(cfg["recv_archive_file"])
            log(f"  Froze {len(to_freeze)} rows through {closed_months[-1]}. "
                f"Archive now {len(frozen_raw)} rows; it won't be queried live again.")
        else:
            log("  Not freezing yet - will ask again next run.")

    frozen_rows = [tuple(r[1:]) for r in frozen_raw]
    live_rows = [tuple(r[1:]) for r in live_raw]
    return frozen_rows + live_rows


def resolve_supplier(supplier, name_1, supplier_map, blank_values):
    """Shared supplier identification, used identically for DSD/Centralized
    classification AND for the outlet-supplier receiving stats below, so the
    two never disagree on what a supplier is called.
    Uses the raw supplier CODE only - a blank/placeholder code means there is
    no supplier at all (that row is Centralized, not DSD). name_1 is NOT used
    as a fallback: it isn't a reliable supplier identifier in this data - on a
    blank-supplier row it often just holds the outlet's own address/location
    text, not a supplier name, which was wrongly surfacing as a fake "supplier"
    and was very likely also why real Centralized deliveries were being
    miscounted as DSD before. supplier_map and name_1 are accepted for
    signature compatibility but unused."""
    sup_code = normalize_code(supplier)
    if sup_code and sup_code.lower() not in blank_values:
        return sup_code
    return None


def classify_distribution(receiving_rows, supplier_map, movement_types, blank_values):
    """
    receiving_rows: iterable of (plant, material, movement_type, supplier, name_1, amt)
    Returns dict: (plant_upper, material_upper) -> {"type": ..., "suppliers": [...]}
    """
    movement_types = set(movement_types)
    blank_values = set(v.lower() for v in blank_values)
    groups = defaultdict(set)
    seen_any_row = set()

    for plant, material, movement_type, supplier, name_1, _amt in receiving_rows:
        if _normalize_movement(movement_type) not in movement_types:
            continue
        if plant is None or material is None:
            continue
        key = (normalize_code(plant), normalize_code(material))
        seen_any_row.add(key)

        display = resolve_supplier(supplier, name_1, supplier_map, blank_values)
        if display:
            groups[key].add(display)

    result = {}
    for key in seen_any_row:
        suppliers = sorted(groups.get(key, set()))
        result[key] = {"type": "DSD", "suppliers": suppliers} if suppliers else {"type": "Centralized", "suppliers": []}
    return result


def outlet_supplier_receiving_stats(receiving_rows, supplier_map, movement_types, blank_values):
    """How many times, and for how much value, has each Outlet actually received
    goods from each named Supplier (any article, qualifying movement types only).
    Returns dict: (outlet_code_upper, supplier_display_name) -> {"count": int, "value": float}.
    This is the raw receiving-side half of the Outlet x Supplier loss/receiving
    table - the loss side is computed separately (and filterably) from the
    Stock Loss data itself."""
    movement_types = set(movement_types)
    blank_values = set(v.lower() for v in blank_values)
    stats = defaultdict(lambda: {"count": 0, "value": 0.0})
    for plant, material, movement_type, supplier, name_1, amt in receiving_rows:
        if _normalize_movement(movement_type) not in movement_types:
            continue
        if plant is None:
            continue
        display = resolve_supplier(supplier, name_1, supplier_map, blank_values)
        if not display:
            continue
        key = (normalize_code(plant), display)
        s = stats[key]
        s["count"] += 1
        try:
            s["value"] += float(amt) if amt is not None else 0.0
        except (TypeError, ValueError):
            pass
    return stats


def outlet_article_receiving_stats(receiving_rows, movement_types):
    """How many times, and for how much value, has each Outlet actually
    received THIS specific article (any supplier, qualifying movement types
    only). Returns dict: (outlet_code_upper, article_code_upper) -> {"count":
    int, "value": float}. Used for the Loss-as-%-of-Received component of the
    Article/Category/Supplier scoring in index.html - unlike
    outlet_supplier_receiving_stats above, this is scoped to one article at a
    time, not lumped across every article a supplier delivers."""
    movement_types = set(movement_types)
    stats = defaultdict(lambda: {"count": 0, "value": 0.0})
    for plant, material, movement_type, _supplier, _name_1, amt in receiving_rows:
        if _normalize_movement(movement_type) not in movement_types:
            continue
        if plant is None or material is None:
            continue
        key = (normalize_code(plant), normalize_code(material))
        if not key[0] or not key[1]:
            continue
        s = stats[key]
        s["count"] += 1
        try:
            s["value"] += float(amt) if amt is not None else 0.0
        except (TypeError, ValueError):
            pass
    return stats


def lookup_distribution(classification, outlet_code, article_code):
    key = (normalize_code(outlet_code), normalize_code(article_code))
    info = classification.get(key)
    if info is None:
        return "Supplier not found", []
    if info["type"] == "Centralized":
        return "Centralized", []
    return "DSD", info["suppliers"]


# ----------------------------------------------------------------------------- Main build
def build(cfg, password, demo_rows=None, demo_stockloss=None, demo_dims=None):
    os.makedirs(cfg["out_dir"], exist_ok=True)

    log("Loading Stock Loss CSVs...")
    combined_all = demo_stockloss if demo_stockloss is not None else load_stockloss(cfg["stockloss_dir"])
    if cfg.get("investigating_months"):
        before = len(combined_all)
        combined_all = combined_all[combined_all["__month"].isin(cfg["investigating_months"])].reset_index(drop=True)
        log(f"  Restricted to investigating window {cfg['investigating_months']}: {before} rows -> {len(combined_all)} rows.")
    loss_df_all = filter_loss_rows(combined_all)

    # all_months_present: every month actually loaded, in chronological order -
    # this IS the investigating window (Jan26-Nov26 today, growing on its own
    # as later months' CSVs appear - no code change needed)
    all_months_present = sorted(combined_all["__month"].dropna().unique().tolist(), key=month_sort_key)
    log(f"  Months loaded: {all_months_present}")

    # focus_months: the months everything else (Value/Qty/cards/charts/filters/
    # trend/Outlet+Supplier loss side) actually runs on - a rolling window from
    # focus_start_month onward, so Dec26 (and beyond) joins automatically the
    # moment its CSV exists, without touching this script again
    if cfg.get("focus_start_month"):
        start_key = month_sort_key(cfg["focus_start_month"])
        focus_months = [m for m in all_months_present if month_sort_key(m) >= start_key]
    else:
        focus_months = all_months_present
    loss_df = loss_df_all[loss_df_all["__month"].isin(focus_months)].reset_index(drop=True)
    log(f"  Focused on {focus_months} for Value/Qty/cards/charts: "
        f"{len(loss_df_all)} rows (loss + excess, net) -> {len(loss_df)} rows.")
    overall, monthly = aggregate_stockloss(loss_df)

    # "Months With Loss" / "Loss Incidents" columns use the WIDER investigating
    # window (e.g. Jan-Nov), not the focus months, so they show how chronic a
    # pair's loss has been across the whole investigation so far
    investigating = (
        loss_df_all.groupby(["Outlet Code", "Article Code"], as_index=False)
        .agg(**{"Investigating Months With Loss": ("__month", "nunique"),
                 "Investigating Loss Incidents": ("Stock Loss Qty", "count")})
    )
    overall = overall.merge(investigating, on=["Outlet Code", "Article Code"], how="left")
    overall["Investigating Months With Loss"] = overall["Investigating Months With Loss"].fillna(0).astype(int)
    overall["Investigating Loss Incidents"] = overall["Investigating Loss Incidents"].fillna(0).astype(int)

    log(f"  {len(combined_all)} investigating rows read, {len(loss_df)} rows netted (loss + excess, focus months), "
        f"{len(overall)} distinct Outlet+Article pairs (focus months).")

    article_map, outlet_map, supplier_map = demo_dims if demo_dims is not None else load_dims(cfg["dim_xlsx"])
    # Master Category stays canonicalized-or-blank here (canonical_master()
    # above), not dropped: the dashboard KPI totals and the all-category
    # chart need every pair, including ones outside the 6-category whitelist
    # or in an excluded Category like "Consumables" - only the per-article-
    # breakdown TABLES restrict themselves to the 6, client-side in
    # index.html (M.articles[i].master is truthy only for those 6).

    if demo_rows is not None:
        rows = demo_rows
        log(f"Using {len(rows)} demo receiving rows.")
    else:
        log("Loading receiving data (frozen archive + live MySQL for the open month(s))...")
        rows = load_receiving_with_freeze(cfg, password)
        log(f"  {len(rows)} receiving rows total.")

    classification = classify_distribution(
        rows, supplier_map, cfg["receiving_movement_types"], cfg["blank_supplier_values"])
    log(f"  {len(classification)} distinct Outlet+Article pairs found in receiving.")
    oa_recv = outlet_article_receiving_stats(rows, cfg["receiving_movement_types"])

    anomalies = []
    outlet_enc, article_enc, supplier_enc, month_enc = Enc(), Enc(), Enc(), Enc()
    overall_recs, monthly_recs = [], []
    overall_rows = []

    for _, r in overall.iterrows():
        outlet, article = str(r["Outlet Code"]).strip(), str(r["Article Code"]).strip()
        dist_type, suppliers = lookup_distribution(classification, outlet, article)
        art_info = article_map.get(article.upper())
        out_info = outlet_map.get(outlet.upper())
        if art_info is None:
            anomalies.append((outlet, article, "Article Code not found in DimArticle"))
        if out_info is None:
            anomalies.append((outlet, article, "Outlet Code not found in DimOutlet"))

        overall_rows.append({
            **r.to_dict(),
            "Distribution Type": dist_type,
            "Supplier(s)": ", ".join(suppliers),
            "Master Category": (art_info or {}).get("master"),
            "Category": (art_info or {}).get("category"),
            "Article Name": (art_info or {}).get("name"),
            "Outlet Name": (out_info or {}).get("name"),
            "Region": (out_info or {}).get("region"),
            "Zone": (out_info or {}).get("zone"),
        })

        oi, ai = outlet_enc(outlet), article_enc(article)
        sup_idx = [supplier_enc(s) for s in suppliers]
        oa_st = oa_recv.get((outlet.upper(), article.upper()), {"count": 0, "value": 0.0})
        overall_recs.append([oi, ai, round(float(r["Total Stock Loss Qty"]), 2),
                              round(float(r["Total Stock Loss Value"]), 2),
                              int(r["Investigating Months With Loss"]), int(r["Investigating Loss Incidents"]),
                              dist_type, sup_idx, oa_st["count"], round(oa_st["value"], 2)])

    for _, r in monthly.iterrows():
        oi, ai = outlet_enc(str(r["Outlet Code"]).strip()), article_enc(str(r["Article Code"]).strip())
        mi = month_enc(r["Month"])
        monthly_recs.append([oi, ai, mi, round(float(r["Stock Loss Qty"]), 2),
                              round(float(r["Stock Loss Value"]), 2), int(r["Loss Incidents"])])

    # Outlet x Supplier: how many times / for how much value has this outlet actually
    # received from this supplier (any article) - the dashboard combines this with the
    # Stock Loss side (which it can filter by month/category) to show which supplier is
    # behind the most loss at which outlet.
    wanted_os_keys = set()
    for r in overall_recs:
        if r[6] == "DSD":
            for si in r[7]:
                wanted_os_keys.add((r[0], si))
    recv_stats = outlet_supplier_receiving_stats(
        rows, supplier_map, cfg["receiving_movement_types"], cfg["blank_supplier_values"])
    outlet_supplier_recs = []
    for oi, si in sorted(wanted_os_keys):
        st = recv_stats.get((outlet_enc.l[oi], supplier_enc.l[si]), {"count": 0, "value": 0.0})
        outlet_supplier_recs.append([oi, si, st["count"], round(st["value"], 2)])
    log(f"  {len(outlet_supplier_recs)} Outlet+Supplier combinations with stock loss.")

    # Full Outlet+Article receiving dataset - EVERY pair that was ever actually
    # received (oa_recv, built straight from the receiving rows with no
    # dependency on the loss side at all), not just the ones that also show up
    # in overall_recs above. This is what lets the dashboard compute a
    # genuinely unconfined Received Value for any filter combination (Outlet,
    # Region, Zone, Master Category, Category, Article, Supplier, Distribution
    # Type) client-side, the same way it already computes Stock Loss Value -
    # by filtering a complete dataset, not by summing a precomputed total that
    # only covers pairs with a matching loss row.
    #
    # dist_type/suppliers here reuse the SAME classification dict the loss
    # side uses: a pair in oa_recv is always also in classification (both are
    # built from the same qualifying receiving rows), so it's always "DSD" or
    # "Centralized" - never "Supplier not found" (that label only applies to a
    # loss pair with ZERO receiving rows at all, which therefore can't appear
    # in oa_recv either).
    receiving_pair_recs = []
    for (out_code, art_code), st in oa_recv.items():
        if not out_code or not art_code:
            continue
        oi, ai = outlet_enc(out_code), article_enc(art_code)
        cls = classification.get((out_code, art_code))
        if cls and cls["suppliers"]:
            dist_type, sup_idx = "DSD", [supplier_enc(s) for s in cls["suppliers"]]
        else:
            dist_type, sup_idx = "Centralized", []
        receiving_pair_recs.append([oi, ai, st["count"], round(st["value"], 2), dist_type, sup_idx])
    log(f"  {len(receiving_pair_recs)} Outlet+Article pairs with any actual receiving "
        f"(unconfined by whether that pair also has a loss row).")

    overall_df = pd.DataFrame(overall_rows)
    overall_csv = os.path.join(cfg["out_dir"], "stockloss_profile.csv")
    monthly_csv = os.path.join(cfg["out_dir"], "stockloss_profile_monthly.csv")
    anomalies_csv = os.path.join(cfg["out_dir"], "anomalies_log.csv")
    overall_df.to_csv(overall_csv, index=False, encoding="utf-8-sig")
    monthly.to_csv(monthly_csv, index=False, encoding="utf-8-sig")
    with open(anomalies_csv, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["Outlet Code", "Article Code", "Issue"])
        w.writerows(sorted(set(anomalies)))

    def outlet_info(code):
        info = outlet_map.get(code.upper(), {})
        return {"code": code, "name": info.get("name"), "region": info.get("region"), "zone": info.get("zone")}

    def article_info(code):
        info = article_map.get(code.upper(), {})
        return {"code": code, "name": info.get("name"), "category": info.get("category"), "master": info.get("master")}

    meta = {
        "generated_at": pd.Timestamp.now().isoformat(),
        "demo": demo_rows is not None,
        "outlets": [outlet_info(c) for c in outlet_enc.l],
        "articles": [article_info(c) for c in article_enc.l],
        "suppliers": supplier_enc.l,
        "months": month_enc.l,
        "total_investigating_months": len(all_months_present),
        "totals": {
            "outlet_article_pairs": len(overall_recs),
            "dsd": sum(1 for r in overall_recs if r[6] == "DSD"),
            "centralized": sum(1 for r in overall_recs if r[6] == "Centralized"),
            "not_found": sum(1 for r in overall_recs if r[6] == "Supplier not found"),
            "total_loss_value": round(float(overall_df["Total Stock Loss Value"].sum()), 2) if len(overall_df) else 0,
            "total_loss_qty": round(float(overall_df["Total Stock Loss Qty"].sum()), 2) if len(overall_df) else 0,
            "receiving_pairs": len(receiving_pair_recs),
            "total_received": round(sum(r[3] for r in receiving_pair_recs), 2),
        },
    }
    def _json_safe(obj):
        """Belt-and-braces: recursively turn any stray float NaN into None so every
        JSON file written below is actually valid JSON (bare NaN tokens, which
        json.dump emits by default, are not)."""
        if isinstance(obj, float) and math.isnan(obj):
            return None
        if isinstance(obj, dict):
            return {k: _json_safe(v) for k, v in obj.items()}
        if isinstance(obj, (list, tuple)):
            return [_json_safe(v) for v in obj]
        return obj

    with open(os.path.join(cfg["out_dir"], "meta.json"), "w", encoding="utf-8") as f:
        json.dump(_json_safe(meta), f, allow_nan=False)
    with gzip.open(os.path.join(cfg["out_dir"], "stockloss_overall.json.gz"), "wt", encoding="utf-8") as f:
        json.dump(_json_safe(overall_recs), f, allow_nan=False)
    with gzip.open(os.path.join(cfg["out_dir"], "stockloss_monthly.json.gz"), "wt", encoding="utf-8") as f:
        json.dump(_json_safe(monthly_recs), f, allow_nan=False)
    with gzip.open(os.path.join(cfg["out_dir"], "stockloss_outlet_supplier.json.gz"), "wt", encoding="utf-8") as f:
        json.dump(_json_safe(outlet_supplier_recs), f, allow_nan=False)
    with gzip.open(os.path.join(cfg["out_dir"], "stockloss_receiving_pairs.json.gz"), "wt", encoding="utf-8") as f:
        json.dump(_json_safe(receiving_pair_recs), f, allow_nan=False)

    log("=" * 60)
    log(f"Outlet+Article pairs with loss : {meta['totals']['outlet_article_pairs']}")
    log(f"  DSD           : {meta['totals']['dsd']}")
    log(f"  Centralized   : {meta['totals']['centralized']}")
    log(f"  Not found     : {meta['totals']['not_found']}")
    log(f"Total stock loss value (all time): {meta['totals']['total_loss_value']:,.0f}")
    log(f"Anomalies logged: {len(set(anomalies))}")
    log("=" * 60)
    log(f"Wrote: {overall_csv}")
    log(f"Wrote: {monthly_csv}")
    log(f"Wrote: {anomalies_csv}")
    log(f"Wrote: {cfg['out_dir']}\\meta.json, stockloss_overall.json.gz, stockloss_monthly.json.gz, "
        f"stockloss_outlet_supplier.json.gz, stockloss_receiving_pairs.json.gz")


def main():
    print("Building the real data from Stock Loss CSVs + MySQL pc2 + Dim workbook.")
    print("Asks for the MySQL password (not saved).")
    password = getpass.getpass("MySQL password: ")
    build(CFG, password)


if __name__ == "__main__":
    main()
