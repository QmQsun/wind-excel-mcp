"""WST round 2: is the hang a cold-start warmup issue or an `amt` field issue?"""
import sys, time
sys.stdout.reconfigure(encoding="utf-8", line_buffering=True)
sys.path.insert(0, r"C:\Users\znsun\Projects\Wind Excel MCP\wind-excel-mcp\src")
from wind_excel_mcp.core.excel_app import get_session

CODE = "600030.SH"
TODAY = "2026-05-29"
SEQ = [
    ("A: last,volume (warmup)",  f'=WST("{CODE}","last,volume","{TODAY} 09:30:00","{TODAY} 09:35:00","")'),
    ("B: last,volume,amt",       f'=WST("{CODE}","last,volume,amt","{TODAY} 09:30:00","{TODAY} 09:35:00","")'),
    ("C: amt alone",             f'=WST("{CODE}","amt","{TODAY} 09:30:00","{TODAY} 09:35:00","")'),
    ("D: last,volume,amount",    f'=WST("{CODE}","last,volume,amount","{TODAY} 09:30:00","{TODAY} 09:35:00","")'),
]

def run_one(sess, sht, label, formula, max_wait):
    sess.clear_scratch()
    with sess.manual_calc():
        cell = sht.range("A1")
        cell.clear()
        cell.formula = formula
        sess.calculate_full()
    deadline = time.monotonic() + max_wait
    last = ""
    t0 = time.monotonic()
    while time.monotonic() < deadline:
        try:
            last = cell.api.Text
        except Exception as e:
            last = f"<err {e}>"
        if last and "Fetching" not in str(last):
            break
        time.sleep(0.5)
    elapsed = time.monotonic() - t0
    nb = sht.range("A1:D2").value
    print(f"\n[{label}] settled in {elapsed:.1f}s")
    print(f"  {formula}")
    print(f"  A1 = {last!r}")
    print(f"  A1:D2 = {nb}")

def main():
    sess = get_session()
    sht = sess.scratch
    print("session ready")
    for label, formula in SEQ:
        run_one(sess, sht, label, formula, 45)
    sess.shutdown()
    print("\nDONE")

if __name__ == "__main__":
    main()
