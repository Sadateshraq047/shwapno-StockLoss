STOCK LOSS PROFILING (Shwapno)
==============================
FIRST TIME
 1. Double-click setup_once.bat. Wait for "DONE" (1-3 minutes). It installs packages and makes DEMO data.
 2. Double-click open_dashboard.bat. Your browser opens the dashboard with a yellow DEMO banner.
REAL DATA (each refresh)
 1. Make sure the Stock Loss CSVs (Jan26_IL.csv, Feb26_IL.csv, ...) are up to date in
    D:\Inventory Loss\_extracted (from the Stock Loss extraction project).
 2. Double-click update_dashboard.bat. Type the MySQL password when asked (nothing shows while
    typing; it is never saved).
 3. When it says finished, double-click open_dashboard.bat. The yellow banner is gone.
PUBLISH (GitHub Pages)
 1. FREE accounts need a PUBLIC repo: the data in the data folder becomes public. Decide first.
 2. Create an empty repo on github.com, then double-click setup_github_once.bat and follow it.
 3. Later, publish.bat (or answer Y at the end of update_dashboard.bat).

WHAT COUNTS AS STOCK LOSS
 A row from the Stock Loss CSVs counts as loss only when PHY-SAP+Initial QTY is negative.
 A positive value there is excess stock, not loss, and is excluded entirely (not shown as a
 negative loss, not shown at all).

DSD vs CENTRALIZED (per Outlet + Article)
 Built from the MySQL table "receiving" (plant = outlet, material = article, supplier), using
 only real goods-receipt movement types: 101, 102, 122, 161, 162, 303, 304, 305, 551, 552, Z03, Z04
 (same set as Receiving Watch -- a return/adjustment row can never create a "supplier"). Edit
 receiving_movement_types in build_stockloss_data.py to change the list.
   DSD                 -> at least one qualifying row has a non-blank supplier. The supplier code
                          is resolved to a name via DimSupplier; if not found there, the receiving
                          table's own name_1 is used; if neither, the raw code is shown. A product
                          received from more than one supplier lists all of them.
   Centralized         -> qualifying rows exist but supplier is blank on every one of them.
   Supplier not found  -> no qualifying receiving rows at all for that Outlet+Article.
 Date is NOT part of the match -- only Outlet + Article.

DIMENSIONS
 Category comes from DimArticle's "Cat 3" (falls back to Category3/Category if that column isn't
 there). Region/Zone come from DimOutlet. Workbook: D:\pc2\SDT_Database_Template (2).xlsx (same
 one Receiving Watch and Pricing Watch use).

ANOMALIES
 Any Outlet or Article Code from the Stock Loss CSVs that isn't found in DimOutlet/DimArticle is
 logged (not dropped) in data\anomalies_log.csv so you can see what's going on, same as the Stock
 Loss extraction script does for folder/file issues.

IF SOMETHING FAILS: screenshot the black window and send it to me.
