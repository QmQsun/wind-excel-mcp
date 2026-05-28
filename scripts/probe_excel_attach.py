"""Probe: attach to running Excel, list books, check WDF.Addin connect state.

Throwaway script — run once to confirm what Excel state we'll see when the
real ExcelSession comes up. Print only.
"""

import sys
sys.stdout.reconfigure(encoding="utf-8")

import xlwings as xw

print(f"xlwings version: {xw.__version__}")
print(f"Excel apps running: {len(xw.apps)}")

if len(xw.apps) == 0:
    print("No Excel running — would need to spawn.")
    sys.exit(0)

for app in xw.apps:
    print(f"\nApp pid={app.pid} visible={app.visible} calculation={app.calculation}")
    print(f"  Books: {[b.name for b in app.books]}")
    # Inspect COM add-ins
    try:
        addins = app.api.COMAddIns
        print(f"  COM add-ins count: {addins.Count}")
        for i in range(1, addins.Count + 1):
            addin = addins.Item(i)
            try:
                print(f"    [{i}] ProgID={addin.ProgID!r} Connect={addin.Connect} Desc={addin.Description!r}")
            except Exception as e:
                print(f"    [{i}] read error: {e}")
    except Exception as e:
        print(f"  COM addin enumeration failed: {e}")
