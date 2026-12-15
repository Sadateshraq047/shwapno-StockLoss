"""
Read-only diagnostic: why is Centralized always 0?

This connects to your MySQL pc2.receiving table (SELECT only, nothing is
changed) and shows:
  1. The distinct movement_type values and how common each is.
  2. For rows with a "qualifying" movement_type (same list as the real build),
     the most common supplier values and how many rows each has.
  3. For rows whose supplier looks blank-ish, what name_1 looks like.

Run it the same way as the real build (same MySQL password prompt), nothing
is written anywhere - it only prints to the screen. Copy/paste the full
output back so we can see what a "Centralized" row's supplier/name_1 field
actually looks like in your real data.
"""
import getpass
import re
from collections import Counter

import pymysql

HOST = "127.0.0.1"
PORT = 3306
USER = "root"
DB = "pc2"

REAL_MOVEMENT_TYPES = {"101", "102", "122", "161", "162",
                       "303", "304", "305", "551", "552", "Z03", "Z04"}


def normalize_movement(mt):
    if mt is None:
        return ""
    s = str(mt).strip().upper()
    s = re.sub(r"\.0+$", "", s)
    return s


def main():
    password = getpass.getpass("MySQL password: ")
    conn = pymysql.connect(host=HOST, port=PORT, user=USER, password=password, database=DB)
    try:
        cur = conn.cursor()

        print("\n=== 1. Distinct movement_type values (top 30 by row count) ===")
        cur.execute("SELECT movement_type, COUNT(*) c FROM receiving GROUP BY movement_type ORDER BY c DESC LIMIT 30")
        for mt, c in cur.fetchall():
            norm = normalize_movement(mt)
            flag = "  <-- counted as a qualifying goods-receipt type" if norm in REAL_MOVEMENT_TYPES else ""
            print(f"  {str(mt):>12}  rows={c:>10}{flag}")

        print("\n=== 2. Among qualifying-movement-type rows, most common supplier values (top 40) ===")
        placeholders = ",".join(["%s"] * len(REAL_MOVEMENT_TYPES))
        cur.execute(
            f"SELECT supplier, COUNT(*) c FROM receiving WHERE movement_type IN ({placeholders}) "
            f"GROUP BY supplier ORDER BY c DESC LIMIT 40",
            tuple(REAL_MOVEMENT_TYPES),
        )
        rows = cur.fetchall()
        for supplier, c in rows:
            print(f"  supplier={supplier!r:>20}  rows={c:>10}")

        print("\n=== 3. For the single most common supplier value above, sample name_1 values ===")
        if rows:
            top_supplier = rows[0][0]
            cur.execute(
                f"SELECT name_1, COUNT(*) c FROM receiving WHERE movement_type IN ({placeholders}) "
                f"AND supplier <=> %s GROUP BY name_1 ORDER BY c DESC LIMIT 10",
                tuple(REAL_MOVEMENT_TYPES) + (top_supplier,),
            )
            for name_1, c in cur.fetchall():
                print(f"  supplier={top_supplier!r} -> name_1={name_1!r}  rows={c:>10}")

        print("\n=== 4. Rows with movement_type qualifying AND supplier is NULL or empty string ===")
        cur.execute(
            f"SELECT COUNT(*) FROM receiving WHERE movement_type IN ({placeholders}) "
            f"AND (supplier IS NULL OR TRIM(supplier) = '')",
            tuple(REAL_MOVEMENT_TYPES),
        )
        print(f"  rows with NULL/empty supplier: {cur.fetchone()[0]}")

        print("\nDone - please copy/paste all of the above back.")
    finally:
        conn.close()


if __name__ == "__main__":
    main()
