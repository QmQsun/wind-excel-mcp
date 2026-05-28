"""Probe: write WSD/WSS/WSET formulas, print the spill shapes Excel returns.

Pinpoint:
  - Does WSD include a header row? Where does the date column sit?
  - WSS multi-code multi-field — rows = codes, cols = fields, headers?
  - WSET — does it include a header row?
  - What does a single-cell WSS look like vs a spilled WSS?
  - What does a date cell look like as .value vs .api.Text?
"""

import sys, time
sys.stdout.reconfigure(encoding="utf-8")
import xlwings as xw

app = xw.App(visible=False, add_book=False)
book = app.books.add()
sht = book.sheets[0]
print(f"Spawned Excel pid={app.pid}")

# Manual calc mode for batched writes
app.calculation = "manual"

CASES = [
    # (label, anchor_cell, formula, expected_max_rows, expected_max_cols)
    ("WSD_single_multi_field", "A1",
     '=WSD("600030.SH","close,volume,pct_chg","2026-04-01","2026-05-23","PriceAdj=B")',
     80, 6),
    ("WSD_multi_single_field", "A100",
     '=WSD("600030.SH,000001.SZ,0700.HK","close","2026-04-01","2026-05-23","PriceAdj=B")',
     80, 6),
    ("WSS_multi_code_multi_field", "A200",
     '=WSS("600030.SH,0700.HK,AAPL.O","close,pe_ttm","tradeDate=20260523")',
     10, 6),
    ("WSS_single_value", "A220", '=WSS("600030.SH","close")', 3, 3),
    ("WSET_csi300_small", "A230",
     '=WSET("indexconstituent","date=2026-05-23;windcode=HSI.HI")',
     120, 8),
    ("TDAYS_small", "A360", '=TDAYS("2026-05-19","2026-05-23")', 10, 3),
]

for label, anchor, formula, _maxr, _maxc in CASES:
    sht.range(anchor).value = formula

app.calculate()
time.sleep(3.0)
app.calculation = "automatic"

for label, anchor, formula, maxr, maxc in CASES:
    print(f"\n=== {label} ===")
    print(f"formula: {formula}")
    top = sht.range(anchor)
    print(f"  {anchor}.value  = {top.value!r}")
    print(f"  {anchor}.Text   = {top.api.Text!r}")
    # Read a small window to see what spilled
    region = sht.range(anchor).expand("table").address
    print(f"  expand('table').address = {region}")
    region_val = sht.range(anchor).expand("table").value
    # Truncate display
    if isinstance(region_val, list):
        rows = region_val if isinstance(region_val[0], list) else [region_val]
        print(f"  rows={len(rows)}, cols={len(rows[0]) if rows and isinstance(rows[0], list) else 1}")
        for i, row in enumerate(rows[:6]):
            print(f"    row[{i}] = {row}")
        if len(rows) > 6:
            print(f"    ... ({len(rows)-6} more rows)")
    else:
        print(f"  scalar value: {region_val!r}")

# Cleanup
book.close()
app.kill()
print("\nDone.")
