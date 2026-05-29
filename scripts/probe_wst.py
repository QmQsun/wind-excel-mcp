"""Probe WST tick formula variants — read RAW cell text (no parsing).

Goal: distinguish 'Fetching...' hang (license/endpoint) vs an error message
(format/permission) vs real data. WST signature per xla:
    WST(code, fields, startDate, endDate, ParamArray Args)  -- uses TIME params.
"""
import sys, time
sys.stdout.reconfigure(encoding="utf-8", line_buffering=True)

sys.path.insert(0, r"C:\Users\znsun\Projects\Wind Excel MCP\wind-excel-mcp\src")
from wind_excel_mcp.core.excel_app import get_session

CODE = "600030.SH"
# 2026-05-28 was a Thursday (trading day). Tick retention is short, so use a recent day.
VARIANTS = [
    # (label, formula)
    ("date+time window",      f'=WST("{CODE}","last,volume,amt","2026-05-28 09:30:00","2026-05-28 09:35:00","")'),
    ("time only (today)",     f'=WST("{CODE}","last,volume,amt","09:30:00","09:35:00","")'),
    ("date only",             f'=WST("{CODE}","last,volume,amt","2026-05-28","2026-05-28","")'),
    ("bid/ask snapshot",      f'=WST("{CODE}","bid1,ask1,bsize1,asize1","2026-05-28 09:30:00","2026-05-28 09:31:00","")'),
    ("today date+time",       f'=WST("{CODE}","last,volume","2026-05-29 09:30:00","2026-05-29 09:35:00","")'),
    ("Fields= opt style",     f'=WST("{CODE}","2026-05-28 09:30:00","2026-05-28 09:35:00","Fields=last,volume")'),
]

def main():
    sess = get_session()
    sht = sess.scratch
    print("session ready")
    for label, formula in VARIANTS:
        sess.clear_scratch()
        with sess.manual_calc():
            cell = sht.range("A1")
            cell.clear()
            cell.formula = formula
            sess.calculate_full()
        # poll raw text up to 18s
        deadline = time.monotonic() + 18
        last = ""
        while time.monotonic() < deadline:
            try:
                last = cell.api.Text
            except Exception as e:
                last = f"<read err {e}>"
            if last and "Fetching" not in str(last):
                break
            time.sleep(0.4)
        # also grab neighbor cells in case it spilled
        try:
            nb = sht.range("A1:E3").value
        except Exception:
            nb = None
        print(f"\n[{label}]\n  {formula}")
        print(f"  A1 raw text = {last!r}")
        print(f"  A1:E3 = {nb}")
    sess.shutdown()
    print("\nDONE")

if __name__ == "__main__":
    main()
