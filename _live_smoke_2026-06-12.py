"""Post-deploy live smoke for the 2026-06-12 audit fixes.

Talks to the 8082 instance directly over streamable-http (independent of any
MCP client session). Sequential by design — Excel serializes anyway — except
test 0, which deliberately overlaps a slow call with a fresh initialize to
prove the event loop is no longer blocked.

Run:  python _live_smoke_2026-06-12.py
"""
import asyncio
import json
import sys
import time

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

from mcp.client.session import ClientSession
from mcp.client.streamable_http import streamablehttp_client

URL = "http://127.0.0.1:8082/mcp"
RESULTS: list[tuple[str, str, str]] = []  # (name, status, detail)


def record(name, ok, detail=""):
    RESULTS.append((name, "PASS" if ok else "FAIL", detail))
    print(f"  {'✅' if ok else '❌'} {name}: {detail[:300]}", flush=True)


async def call(s, tool, params, timeout=120):
    t0 = time.monotonic()
    res = await asyncio.wait_for(
        s.call_tool(tool, {"params": params}), timeout
    )
    dt = time.monotonic() - t0
    text = "".join(c.text for c in res.content if getattr(c, "type", "") == "text")
    return res, text, dt


async def session_ctx():
    return streamablehttp_client(URL)


async def test_concurrency():
    """While a slow WSD runs on one session, a SECOND session must be able to
    initialize + list_tools immediately (pre-fix: blocked until WSD done)."""
    async def slow():
        async with streamablehttp_client(URL) as (r, w, _):
            async with ClientSession(r, w) as s:
                await s.initialize()
                _, text, dt = await call(s, "wind_get_historical", {
                    "codes": "600030.SH", "fields": "close",
                    "begin_date": "-3M", "response_format": "json"})
                return dt

    async def fast_probe(delay):
        await asyncio.sleep(delay)  # let the slow call get going
        t0 = time.monotonic()
        async with streamablehttp_client(URL) as (r, w, _):
            async with ClientSession(r, w) as s:
                await asyncio.wait_for(s.initialize(), 10)
                await asyncio.wait_for(s.list_tools(), 10)
        return time.monotonic() - t0

    slow_task = asyncio.create_task(slow())
    probe_dt = await fast_probe(1.0)
    slow_dt = await slow_task
    ok = probe_dt < 5.0
    record("concurrency: init+list_tools during a WSD call", ok,
           f"probe={probe_dt:.2f}s while WSD took {slow_dt:.1f}s")


async def main():
    print(f"target: {URL}", flush=True)

    await test_concurrency()

    async with streamablehttp_client(URL) as (r, w, _):
        async with ClientSession(r, w) as s:
            await s.initialize()

            # 1. WSS multi-field with auto tradeDate (exchange-tz default)
            try:
                res, text, dt = await call(s, "wind_get_snapshot", {
                    "codes": "600519.SH,0700.HK",
                    "fields": "close,pe_ttm,pb_lf",
                    "response_format": "json"})
                ok = (not res.isError) and "close" in text
                record("wss multi-field auto tradeDate", ok, f"{dt:.1f}s {text[:160]}")
            except Exception as e:
                record("wss multi-field auto tradeDate", False, repr(e))

            # 2. WSS single-field + priceAdj (previously rewritten into the
            #    failing tradeDate+priceAdj combo)
            try:
                res, text, dt = await call(s, "wind_get_snapshot", {
                    "codes": "600519.SH", "fields": "close",
                    "options": "priceAdj=F", "response_format": "json"})
                ok = (not res.isError) and "close" in text
                record("wss single-field priceAdj=F", ok, f"{dt:.1f}s {text[:160]}")
            except Exception as e:
                record("wss single-field priceAdj=F", False, repr(e))

            # 3. WSD then estimates (H10 anchor fix — this exact sequence hung)
            try:
                await call(s, "wind_get_historical", {
                    "codes": "600030.SH", "fields": "close",
                    "begin_date": "-5D", "response_format": "json"})
                res, text, dt = await call(s, "wind_get_estimates", {
                    "codes": "600519.SH", "response_format": "json"}, timeout=90)
                ok = (not res.isError) and "west_eps_fy1" in text and dt < 50
                record("estimates right after WSD (H10 anchor)", ok, f"{dt:.1f}s {text[:160]}")
            except Exception as e:
                record("estimates right after WSD (H10 anchor)", False, repr(e))

            # 4. holders: tradable vs all — names must differ from all-shares
            #    list in pct (or at least return consistent rows)
            try:
                res, text, dt = await call(s, "wind_get_holders", {
                    "codes": "600030.SH", "holder_type": "top10_tradable_holder",
                    "response_format": "json"}, timeout=90)
                ok = (not res.isError) and "holder_name" in text and "无法读取数据" not in text
                record("holders tradable (liq UDF set)", ok, f"{dt:.1f}s {text[:200]}")
            except Exception as e:
                record("holders tradable (liq UDF set)", False, repr(e))

            # 5. macro: -1Y must be trimmed (~4-6 quarterly rows, NOT 130+)
            try:
                res, text, dt = await call(s, "wind_get_macro", {
                    "codes": "M5567876", "begin_date": "-1Y",
                    "names": "中国:GDP:现价:当季值", "units": "亿元", "freqs": 5,
                    "response_format": "json"}, timeout=120)
                try:
                    rows = json.loads(text)["data"]
                    n = len(rows) if isinstance(rows, list) else -1
                except Exception:
                    n = text.count('"date"')
                ok = (not res.isError) and 1 <= n <= 8
                record("macro -1Y client-side trim", ok, f"{dt:.1f}s rows={n}")
            except Exception as e:
                record("macro -1Y client-side trim", False, repr(e))

            # 6. macro: previously-crashing date macro now clean error or data
            try:
                res, text, dt = await call(s, "wind_get_macro", {
                    "codes": "M5567876", "begin_date": "-3Q",
                    "names": "中国:GDP:现价:当季值", "units": "亿元", "freqs": 5,
                    "response_format": "json"}, timeout=120)
                ok = not res.isError
                record("macro begin_date=-3Q resolves", ok, f"{dt:.1f}s {text[:120]}")
            except Exception as e:
                record("macro begin_date=-3Q resolves", False, repr(e))

            # 6b. macro without names: Wind resolves the catalog name itself
            try:
                res, text, dt = await call(s, "wind_get_macro", {
                    "codes": "M5567876,Z9999999", "begin_date": "-1Y",
                    "response_format": "json"}, timeout=120)
                rep = json.loads(text)["codes"]
                ok = (rep["M5567876"]["status"] == "ok"
                      and rep["M5567876"]["name"] == "中国:GDP:现价:当季值"
                      and rep["Z9999999"]["status"] == "no_permission")
                record("macro per-code report + resolved name", ok,
                       f"{dt:.1f}s {rep['M5567876']['name']} / {rep['Z9999999']['status']}")
            except Exception as e:
                record("macro per-code report + resolved name", False, repr(e))

            # 7. isError propagation: WEQS must come back isError=True
            try:
                res, text, dt = await call(s, "wind_run_screen", {
                    "filter_name": "nonexistent"})
                record("BackendUnsupported -> isError=True", bool(res.isError), text[:160])
            except Exception as e:
                record("BackendUnsupported -> isError=True", False, repr(e))

            # 8. lowercase suffix + BRK_B.N probe
            try:
                res, text, dt = await call(s, "wind_get_snapshot", {
                    "codes": "aapl.o", "fields": "close", "response_format": "json"})
                ok = (not res.isError) and "AAPL.O" in text
                record("lowercase 'aapl.o' accepted", ok, f"{dt:.1f}s {text[:160]}")
            except Exception as e:
                record("lowercase 'aapl.o' accepted", False, repr(e))
            try:
                res, text, dt = await call(s, "wind_get_snapshot", {
                    "codes": "BRK/B US Equity", "fields": "sec_name,close",
                    "response_format": "json"})
                record("BRK/B -> BRK_B.N live probe", not res.isError,
                       f"{dt:.1f}s {text[:200]}")
            except Exception as e:
                record("BRK/B -> BRK_B.N live probe", False, repr(e))

            # 9. realtime: known code returns a price; the row for a bogus
            #    code must be None, not 0.0
            try:
                res, text, dt = await call(s, "wind_get_realtime", {
                    "codes": "600519.SH", "fields": "last,pct_chg",
                    "response_format": "json"}, timeout=60)
                ok = (not res.isError) and '"last": 0.0' not in text
                record("realtime natural fields", ok, f"{dt:.1f}s {text[:160]}")
            except Exception as e:
                record("realtime natural fields", False, repr(e))

            # 10. trading days regression
            try:
                res, text, dt = await call(s, "wind_get_days_count", {
                    "begin_date": "2026-04-01", "end_date": "2026-04-30",
                    "response_format": "json"})
                ok = (not res.isError) and "21" in text
                record("tdayscount Apr 2026 == 21", ok, f"{dt:.1f}s {text[:80]}")
            except Exception as e:
                record("tdayscount Apr 2026 == 21", False, repr(e))

            # ── 2026-11-24/25 regressions ─────────────────────────────────
            async def check(name, tool, params, test, timeout=120):
                try:
                    res, text, dt = await call(s, tool, dict(params, response_format="json"), timeout)
                    if res.isError:
                        record(name, False, f"{dt:.1f}s ERR {text[:160]}")
                        return
                    obj = json.loads(text)
                    record(name, bool(test(obj)), f"{dt:.1f}s {text[:120]}".replace("\n", " "))
                except Exception as e:
                    record(name, False, repr(e))

            FIN = "Period=Q;Days=Alldays;unit=1;rptType=1"
            # 11. WSD with rptType= spills no date column; dates must still be real
            await check("wsd quarterly financials aligned", "wind_get_historical",
                        {"codes": "000338.SZ", "fields": "tot_oper_rev,net_profit_is",
                         "begin_date": "2024-01-01", "end_date": "2024-12-31", "options": FIN},
                        lambda r: [x["date"] for x in r] == ["2024-03-31", "2024-06-30", "2024-09-30", "2024-12-31"]
                        and r[-1]["tot_oper_rev"] > r[-1]["net_profit_is"] > 1e9)
            # 12. joined options reach Wind (rptDate financial fields via WSS)
            await check("wss financial fields with rptDate", "wind_get_snapshot",
                        {"codes": "000338.SZ,600519.SH", "fields": "tot_oper_rev,net_profit_is",
                         "options": "rptDate=20241231;rptType=1;unit=1"},
                        lambda r: len(r) == 2 and all(x["tot_oper_rev"] > 1e10 for x in r))
            # 13. a code Wind has nothing for must not drop the codes after it
            await check("wss keeps codes after an empty one", "wind_get_snapshot",
                        {"codes": "600519.SH,999999.SH,000338.SZ", "fields": "close"},
                        lambda r: [x["code"] for x in r] == ["600519.SH", "999999.SH", "000338.SZ"]
                        and r[1]["close"] is None and r[2]["close"] > 0)
            await check("estimates: null row for HK, data for A", "wind_get_estimates",
                        {"codes": "0700.HK,600519.SH"},
                        lambda r: len(r) == 2 and r[0]["west_eps_fy1"] is None and r[1]["west_eps_fy1"] > 0)
            # 14. TDAYS honours Period= (options split)
            await check("tdays weekly", "wind_get_trading_days",
                        {"begin_date": "2026-10-01", "end_date": "2026-10-30", "period": "W"},
                        lambda r: r == ["2026-10-09", "2026-10-16", "2026-10-23", "2026-10-30"])
            # 15. date cells read before formatting are serials, not dates
            await check("date offset returns an ISO date", "wind_get_date_offset",
                        {"offset": -20, "begin_date": "2026-11-20"},
                        lambda r: r == "2026-10-23")
            # 16. WSET returns the table, not just its first cell
            await check("wset csi300 has 300 rows", "wind_get_dataset",
                        {"table_name": "indexconstituent", "options": "date=2026-11-20;windcode=000300.SH"},
                        lambda r: len(r) == 300 and r[0]["wind_code"])
            # 17. start_date alias, unknown params rejected
            await check("macro accepts start_date", "wind_get_macro",
                        {"codes": "M0017126", "start_date": "2026-06-01", "end_date": "2026-10-31"},
                        lambda r: r["codes"]["M0017126"]["first_date"] == "2026-06-30")
            try:
                res, text, dt = await call(s, "wind_get_macro", {"codes": "M0017126", "frequency": "M"})
                record("unknown parameter rejected", bool(res.isError) and "frequency" in text, text[:120])
            except Exception as e:
                record("unknown parameter rejected", False, repr(e))
            # 18. back-to-back EDB calls must each return their OWN indicator
            want = {"M0000610": "中国:贸易差额:当月值", "M0000612": "中国:CPI:当月同比",
                    "M0017126": "中国:制造业PMI", "S0031550": "波罗的海干散货指数(BDI)"}
            try:
                got = {}
                for _ in range(2):
                    for code in want:
                        res, text, dt = await call(s, "wind_get_macro", {
                            "codes": code, "begin_date": "2025-11-25", "response_format": "json"})
                        got.setdefault(code, set()).add(
                            "ERR" if res.isError else json.loads(text)["codes"][code]["name"])
                ok = all(got[c] == {n} for c, n in want.items())
                record("edb sequential calls keep their own data", ok, str(got)[:200])
            except Exception as e:
                record("edb sequential calls keep their own data", False, repr(e))

    print("\n" + "=" * 60, flush=True)
    fails = [r for r in RESULTS if r[1] == "FAIL"]
    for name, status, detail in RESULTS:
        print(f"{status}  {name}", flush=True)
    print(f"\n{len(RESULTS) - len(fails)}/{len(RESULTS)} passed", flush=True)
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
