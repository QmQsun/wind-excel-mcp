"""Probe: spawn a fresh hidden Excel via xlwings and inspect add-in state.

Goal: figure out whether WDF.Addin auto-connects when Excel is spawned via
xlwings, and if not, whether we can flip Connect=True programmatically.
"""

import sys, time
sys.stdout.reconfigure(encoding="utf-8")

import xlwings as xw

print(f"Before spawn — apps running: {len(xw.apps)}")
app = xw.App(visible=False, add_book=False)
print(f"After spawn — apps running: {len(xw.apps)}, pid={app.pid}")

# Give Excel a moment to finish add-in loading
time.sleep(2)

addins = app.api.COMAddIns
print(f"COM add-ins on fresh Excel: {addins.Count}")
wdf_idx = None
for i in range(1, addins.Count + 1):
    a = addins.Item(i)
    try:
        prog = a.ProgID
        conn = a.Connect
        print(f"  [{i}] ProgID={prog!r} Connect={conn}")
        if prog and "wdf" in prog.lower():
            wdf_idx = i
    except Exception as e:
        print(f"  [{i}] read err: {e}")

# Also enumerate the regular (XLA/XLAM) add-ins collection
print("\nApplication.AddIns (XLA/XLAM):")
try:
    xl_addins = app.api.AddIns
    print(f"  count = {xl_addins.Count}")
    for i in range(1, xl_addins.Count + 1):
        a = xl_addins.Item(i)
        try:
            print(f"    [{i}] Name={a.Name!r} Installed={a.Installed} FullName={a.FullName!r}")
        except Exception as e:
            print(f"    [{i}] err: {e}")
except Exception as e:
    print(f"  enumerate failed: {e}")

# Try a Wind formula to see whether it's actually wired
print("\nTrying =WSS formula on a scratch book:")
try:
    book = app.books.add()
    sht = book.sheets[0]
    sht.range("A1").value = '=WSS("600030.SH","close")'
    app.calculate()
    time.sleep(1.5)
    v = sht.range("A1").value
    t = sht.range("A1").api.Text
    print(f"  A1.value={v!r}  A1.Text={t!r}")
except Exception as e:
    print(f"  formula write/read failed: {e}")

# Cleanup
try:
    app.kill()
except Exception:
    try:
        app.quit()
    except Exception:
        pass
print("Done.")
