# -*- coding: utf-8 -*-
"""
Creates DEMO data in .\\data so you can look at the dashboard before the real build.
Uses the same pipeline as build_stockloss_data.py (only the loaders are replaced
by made-up numbers) -- no MySQL connection or real files needed.
Run:  py make_demo_data.py
"""
import os, sys
import numpy as np
import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_stockloss_data as B

REGIONS = {"Dhaka": "North", "Chattogram": "South", "Rajshahi": "West", "Khulna": "South",
           "Sylhet": "East", "Rangpur": "North"}
CATEGORIES = ["Grocery", "Beverage", "Snacks", "Personal Care", "Baby Care", "Home Care"]
MASTER_CATEGORIES = {"Grocery": "Packed Commodity", "Beverage": "Packed Commodity", "Snacks": "Loose Commodity",
                      "Personal Care": "Lifestyle", "Baby Care": "General merchandise", "Home Care": "Company goods"}
MONTHS = ["Jan26", "Feb26", "Mar26", "Apr26", "May26", "Jun26",
          "Jul26", "Aug26", "Sep26", "Oct26", "Nov26", "Dec26"]


def synth(seed=11, n_out=30, n_art=60):
    rng = np.random.default_rng(seed)

    outlets, outlet_map = [], {}
    for i in range(n_out):
        code = "%s%03d" % ("CDFM"[i % 4], i + 1)
        region = list(REGIONS)[i % len(REGIONS)]
        outlets.append(code)
        outlet_map[code] = {"name": f"{code} Outlet", "region": region, "zone": REGIONS[region]}

    articles, article_map, suppliers_for_article = [], {}, {}
    for i in range(n_art):
        code = "ART%04d" % (1000 + i)
        cat = CATEGORIES[i % len(CATEGORIES)]
        articles.append(code)
        article_map[code] = {"name": f"{cat} Item {i}", "category": cat, "master": MASTER_CATEGORIES[cat]}
        # some articles are DSD (have suppliers), some centralized, some never received
        r = rng.random()
        if r < 0.5:
            suppliers_for_article[code] = [f"Supplier {chr(65 + i % 8)}"]
        elif r < 0.85:
            suppliers_for_article[code] = []  # centralized
        # else: left out entirely -> some outlet-article pairs will be "not found"

    supplier_map = {}  # demo already uses display names directly, no code lookup needed

    # ---- stock loss rows: one per month, some outlet-article combos with a loss
    frames = []
    for m in MONTHS:
        rows = []
        for _ in range(int(rng.integers(150, 300))):
            out = rng.choice(outlets)
            art = rng.choice(articles)
            qty = -float(rng.integers(1, 40))
            val = qty * float(rng.uniform(10, 150))
            rows.append({
                "Outlet Code": out, "Article Code": art,
                "PHY-EPS QTY": qty * rng.uniform(0.7, 1.0), "PHY-EPS Value": val * rng.uniform(0.7, 1.0),
                "PHY-SAP+Initial QTY": qty, "PHY-SAP+Initial Value": val,
                "Inventory Date": f"2026-{MONTHS.index(m)+1:02d}-15",
            })
        # sprinkle in a few excess (positive) rows that must be excluded
        for _ in range(20):
            out, art = rng.choice(outlets), rng.choice(articles)
            qty = float(rng.integers(1, 20))
            rows.append({
                "Outlet Code": out, "Article Code": art,
                "PHY-EPS QTY": qty, "PHY-EPS Value": qty * 50,
                "PHY-SAP+Initial QTY": qty, "PHY-SAP+Initial Value": qty * 50,
                "Inventory Date": f"2026-{MONTHS.index(m)+1:02d}-15",
            })
        df = pd.DataFrame(rows)
        df["__month"] = m
        frames.append(df)
    combined = pd.concat(frames, ignore_index=True)

    # ---- fake receiving rows (several repeated deliveries per combo, with an
    # amount, so "Number of Times Received" / "Received Value" look realistic)
    receiving_rows = []
    for art, sups in suppliers_for_article.items():
        for out in rng.choice(outlets, size=min(len(outlets), 6), replace=False):
            if sups:
                # sup is itself used as the supplier CODE here (resolve_supplier()
                # only trusts a real code now, not name_1 - see build_stockloss_data.py)
                for sup in sups:
                    for _ in range(int(rng.integers(1, 9))):
                        amt = float(rng.uniform(500, 15000))
                        receiving_rows.append((out, art, "101", sup, None, amt))
            else:
                for _ in range(int(rng.integers(1, 9))):
                    amt = float(rng.uniform(500, 15000))
                    receiving_rows.append((out, art, "303", "", "", amt))

    return combined, article_map, outlet_map, supplier_map, receiving_rows


def main():
    combined, article_map, outlet_map, supplier_map, receiving_rows = synth()
    cfg = dict(B.CFG)
    cfg["out_dir"] = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
    B.build(cfg, password=None, demo_rows=receiving_rows, demo_stockloss=combined,
            demo_dims=(article_map, outlet_map, supplier_map))
    print("\nDEMO data written to .\\data -- now double-click open_dashboard.bat")


if __name__ == "__main__":
    main()
