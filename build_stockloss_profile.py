"""
Stock Loss Profiling - data build script (Step 1: combine the data).

What this does:
  1. Reads all the monthly Stock Loss CSVs you already extracted
     (Jan26_IL.csv, Feb26_IL.csv, ... including any _1/_2 split files).
  2. Keeps only the real LOSS rows: PHY-SAP+Initial QTY < 0 (a positive
     value there means excess stock, not loss, so it's excluded).
  3. Aggregates loss by Outlet Code + Article Code (overall, and by month).
  4. Reads your DimArticle / DimOutlet sheets for Category / Region / Zone.
  5. Connects to MySQL pc2 and, for each Outlet+Article, works out:
       - DSD        -> lists every distinct supplier name found
       - Centralized -> receiving rows exist but supplier is blank
       - Supplier not found -> no receiving rows at all for that pair
     using only real goods-receipt movement types (same set as your
     Receiving Watch dashboard), so a return/adjustment row never
     wrongly creates a "supplier".
  6. Writes two CSVs into OUT_DIR:
       stockloss_profile.csv         (one row per Outlet+Article, totals)
       stockloss_profile_monthly.csv (one row per Outlet+Article+Month)
     plus a short anomalies_log.csv for anything that didn't map cleanly.

This script only READS from MySQL (SELECT only) - it never changes any
table. The password is asked for at run time and never saved.

Install once if needed (VS Code terminal):
    py -m pip install pandas openpyxl pymysql
"""

import csv
import getpass
import os
import re
from collections import defaultdict

import pandas as pd

# ------------------------------------------------------------------
# EDIT THESE THREE PATHS FOR YOUR MACHINE
# ------------------------------------------------------------------
STOCKLOSS_DIR = r"D:\Inventory Loss\_extracted"
DIM_WORKBOOK = r"D:\pc2\SDT_Database_Template (2).xlsx"
OUT_DIR = r"D:\pc2\ProjectStockLoss\data"

# Real goods-receipt movement types (same set your Receiving Watch
# dashboard uses). Movement type values in the table can appear as
# "101", "101.0" or "101.00" -- all three are treated as the same code.
RECEIVING_MOVEMENT_TYPES = {
    "101", "102", "122", "161", "162",
    "303", "304", "305", "551", "552", "Z03", "Z04",
}

BLANK_SUPPLIER_VALUES = {"", "0", "none", "null", "n/a", "na"}


# ------------------------------------------------------------------
# Step 1-3: Stock Loss CSVs
# ------------------------------------------------------------------
def load_stockloss(stockloss_dir):
    files = [f for f in os.listdir(stockloss_dir)
             if f.lower().endswith(".csv") and f.lower().endswith("_il.csv")
             or (f.lower().endswith(".csv") and "_il_" in f.lower())]
    files = sorted(set(files))
    if not files:
        raise FileNotFoundError(
            f"No *_IL.csv / *_IL_N.csv files found in {stockloss_dir}")

    frames = []
    for fn in files:
        path = os.path.join(stockloss_dir, fn)
        df = pd.read_csv(path, encoding="utf-8-sig")
        month_label = re.sub(r"_\d+$", "", os.path.splitext(fn)[0]).replace("_IL", "")
        df["__source_file"] = fn
        df["__month"] = month_label
        frames.append(df)

    combined = pd.concat(frames, ignore_index=True)
    return combined


def filter_loss_rows(df):
    """Only keep rows that are real stock LOSS: PHY-SAP+Initial QTY < 0."""
    qty_col = "PHY-SAP+Initial QTY"
    val_col = "PHY-SAP+Initial Value"
    df = df.copy()
    df[qty_col] = pd.to_numeric(df[qty_col], errors="coerce")
    df[val_col] = pd.to_numeric(df[val_col], errors="coerce")
    loss = df[df[qty_col] < 0].copy()
    # express as positive loss magnitudes for the dashboard
    loss["Stock Loss Qty"] = loss[qty_col].abs()
    loss["Stock Loss Value"] = loss[val_col].abs()
    return loss


def aggregate_stockloss(loss_df):
    monthly = (
        loss_df.groupby(["Outlet Code", "Article Code", "__month"], as_index=False)
        .agg(
            **{
                "Stock Loss Qty": ("Stock Loss Qty", "sum"),
                "Stock Loss Value": ("Stock Loss Value", "sum"),
                "Loss Incidents": ("Stock Loss Qty", "count"),
            }
        )
        .rename(columns={"__month": "Month"})
    )

    overall = (
        monthly.groupby(["Outlet Code", "Article Code"], as_index=False)
        .agg(
            **{
                "Total Stock Loss Qty": ("Stock Loss Qty", "sum"),
                "Total Stock Loss Value": ("Stock Loss Value", "sum"),
                "Months With Loss": ("Month", "nunique"),
                "Total Loss Incidents": ("Loss Incidents", "sum"),
            }
        )
    )
    return overall, monthly


# ------------------------------------------------------------------
# Step 4: Dimensions
# ------------------------------------------------------------------
def _first_matching_col(columns, candidates):
    cols_lower = {c.lower().strip(): c for c in columns}
    for cand in candidates:
        if cand.lower() in cols_lower:
            return cols_lower[cand.lower()]
    return None


def load_dimensions(workbook_path):
    xl = pd.ExcelFile(workbook_path)

    article_sheet = next((s for s in xl.sheet_names if "article" in s.lower()), None)
    outlet_sheet = next((s for s in xl.sheet_names if "outlet" in s.lower()), None)
    if article_sheet is None or outlet_sheet is None:
        raise ValueError(
            f"Could not find Article/Outlet sheets in {workbook_path}. "
            f"Sheets found: {xl.sheet_names}")

    dim_article = xl.parse(article_sheet)
    dim_outlet = xl.parse(outlet_sheet)

    art_code_col = _first_matching_col(dim_article.columns, ["Article Code", "ArticleCode", "Material"])
    art_cat_col = _first_matching_col(dim_article.columns, ["Cat 3", "Category3", "Category"])
    art_name_col = _first_matching_col(dim_article.columns, ["Article Name", "ArticleName"])

    out_code_col = _first_matching_col(dim_outlet.columns, ["OutletCode", "Outlet Code"])
    out_name_col = _first_matching_col(dim_outlet.columns, ["OutletName", "Outlet Name"])
    out_region_col = _first_matching_col(dim_outlet.columns, ["RegionName", "Region"])
    out_zone_col = _first_matching_col(dim_outlet.columns, ["Zone"])

    article_map = {}
    for _, r in dim_article.iterrows():
        code = str(r.get(art_code_col, "")).strip()
        if not code or code.lower() == "nan":
            continue
        article_map[code.upper()] = {
            "Category": r.get(art_cat_col) if art_cat_col else None,
            "Article Name (Dim)": r.get(art_name_col) if art_name_col else None,
        }

    outlet_map = {}
    for _, r in dim_outlet.iterrows():
        code = str(r.get(out_code_col, "")).strip()
        if not code or code.lower() == "nan":
            continue
        outlet_map[code.upper()] = {
            "Outlet Name": r.get(out_name_col) if out_name_col else None,
            "Region": r.get(out_region_col) if out_region_col else None,
            "Zone": r.get(out_zone_col) if out_zone_col else None,
        }

    return article_map, outlet_map


# ------------------------------------------------------------------
# Step 5: Receiving / DSD vs Centralized classification
# ------------------------------------------------------------------
def _normalize_movement(mt):
    if mt is None:
        return ""
    s = str(mt).strip()
    s = re.sub(r"\.0+$", "", s)  # "101.0" / "101.00" -> "101"
    return s.upper()


def classify_distribution(receiving_rows):
    """
    receiving_rows: iterable of (plant, material, movement_type, supplier, name_1)
    Returns dict: (plant_upper, material_upper) -> {"type": ..., "suppliers": [...]}
    Only rows whose normalized movement_type is in RECEIVING_MOVEMENT_TYPES
    are considered.
    """
    groups = defaultdict(set)       # key -> set of non-blank supplier names
    seen_any_row = set()            # key -> True if any qualifying row seen at all

    for plant, material, movement_type, supplier, name_1 in receiving_rows:
        if _normalize_movement(movement_type) not in RECEIVING_MOVEMENT_TYPES:
            continue
        if plant is None or material is None:
            continue
        key = (str(plant).strip().upper(), str(material).strip().upper())
        seen_any_row.add(key)

        sup_name = (name_1 if name_1 not in (None, "") else supplier)
        sup_str = "" if sup_name is None else str(sup_name).strip()
        if sup_str.lower() not in BLANK_SUPPLIER_VALUES and sup_str != "":
            groups[key].add(sup_str)

    result = {}
    for key in seen_any_row:
        suppliers = sorted(groups.get(key, set()))
        if suppliers:
            result[key] = {"type": "DSD", "suppliers": suppliers}
        else:
            result[key] = {"type": "Centralized", "suppliers": []}
    return result


def fetch_receiving_rows(host, user, password, database):
    import pymysql
    conn = pymysql.connect(host=host, user=user, password=password, database=database)
    try:
        cur = conn.cursor()
        placeholders = ",".join(["%s"] * 0)  # not used; we filter in python (movement_type formats vary)
        cur.execute(
            "SELECT plant, material, movement_type, supplier, name_1 FROM receiving"
        )
        rows = cur.fetchall()
        return rows
    finally:
        conn.close()


def lookup_distribution(classification, outlet_code, article_code):
    key = (str(outlet_code).strip().upper(), str(article_code).strip().upper())
    info = classification.get(key)
    if info is None:
        return "Supplier not found", ""
    if info["type"] == "Centralized":
        return "Centralized", "Central Distribution Centre"
    return "DSD", ", ".join(info["suppliers"])


# ------------------------------------------------------------------
# Main
# ------------------------------------------------------------------
def main():
    os.makedirs(OUT_DIR, exist_ok=True)

    print("Loading Stock Loss CSVs...")
    combined = load_stockloss(STOCKLOSS_DIR)
    loss_df = filter_loss_rows(combined)
    overall, monthly = aggregate_stockloss(loss_df)
    print(f"  {len(combined)} total rows read, {len(loss_df)} are real loss rows, "
          f"{len(overall)} distinct Outlet+Article pairs with loss.")

    print("Loading DimArticle / DimOutlet...")
    article_map, outlet_map = load_dimensions(DIM_WORKBOOK)
    print(f"  {len(article_map)} articles, {len(outlet_map)} outlets.")

    print("Connecting to MySQL pc2 for receiving data (read-only)...")
    host = input("MySQL host [localhost]: ").strip() or "localhost"
    user = input("MySQL user [root]: ").strip() or "root"
    password = getpass.getpass("MySQL password: ")
    database = input("Database name [pc2]: ").strip() or "pc2"
    rows = fetch_receiving_rows(host, user, password, database)
    print(f"  {len(rows)} receiving rows read.")
    classification = classify_distribution(rows)
    print(f"  {len(classification)} distinct Outlet+Article pairs found in receiving.")

    anomalies = []

    def enrich(row):
        outlet = str(row["Outlet Code"]).strip()
        article = str(row["Article Code"]).strip()
        dist_type, suppliers = lookup_distribution(classification, outlet, article)

        art_info = article_map.get(article.upper())
        out_info = outlet_map.get(outlet.upper())
        if art_info is None:
            anomalies.append((outlet, article, "Article Code not found in DimArticle"))
        if out_info is None:
            anomalies.append((outlet, article, "Outlet Code not found in DimOutlet"))

        return pd.Series({
            "Distribution Type": dist_type,
            "Supplier(s)": suppliers,
            "Category": (art_info or {}).get("Category"),
            "Outlet Name": (out_info or {}).get("Outlet Name"),
            "Region": (out_info or {}).get("Region"),
            "Zone": (out_info or {}).get("Zone"),
        })

    overall = pd.concat([overall, overall.apply(enrich, axis=1)], axis=1)

    overall_path = os.path.join(OUT_DIR, "stockloss_profile.csv")
    monthly_path = os.path.join(OUT_DIR, "stockloss_profile_monthly.csv")
    anomalies_path = os.path.join(OUT_DIR, "anomalies_log.csv")

    overall.to_csv(overall_path, index=False, encoding="utf-8-sig")
    monthly.to_csv(monthly_path, index=False, encoding="utf-8-sig")
    with open(anomalies_path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["Outlet Code", "Article Code", "Issue"])
        w.writerows(sorted(set(anomalies)))

    print("\n" + "=" * 60)
    print(f"Outlet+Article pairs with loss : {len(overall)}")
    print(f"  DSD           : {(overall['Distribution Type'] == 'DSD').sum()}")
    print(f"  Centralized   : {(overall['Distribution Type'] == 'Centralized').sum()}")
    print(f"  Not found     : {(overall['Distribution Type'] == 'Supplier not found').sum()}")
    print(f"Total stock loss value (all time): {overall['Total Stock Loss Value'].sum():,.0f}")
    print(f"Anomalies logged: {len(set(anomalies))}")
    print("=" * 60)
    print(f"Wrote: {overall_path}")
    print(f"Wrote: {monthly_path}")
    print(f"Wrote: {anomalies_path}")


if __name__ == "__main__":
    main()
