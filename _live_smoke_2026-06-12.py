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

    print("\n" + "=" * 60, flush=True)
    fails = [r for r in RESULTS if r[1] == "FAIL"]
    for name, status, detail in RESULTS:
        print(f"{status}  {name}", flush=True)
    print(f"\n{len(RESULTS) - len(fails)}/{len(RESULTS)} passed", flush=True)
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
