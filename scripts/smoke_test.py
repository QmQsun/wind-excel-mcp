"""End-to-end smoke test against a live Excel + Wind addin.

Spawns (or attaches to) Excel via xlwings, then calls each implemented handler
with a small known-safe query, printing the result shape + first/last row.

Usage:
    python scripts/smoke_test.py
    python scripts/smoke_test.py --only edb,wsd          # subset
    python scripts/smoke_test.py --keep-excel-open       # do not shutdown
"""
from __future__ import annotations

import os
import sys
import time
import traceback
from datetime import datetime
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8", line_buffering=True)  # type: ignore[attr-defined]
sys.stderr.reconfigure(encoding="utf-8", line_buffering=True)  # type: ignore[attr-defined]
os.environ.setdefault("PYTHONIOENCODING", "utf-8")
# Make logging output land in stream with the section headers, sorted by time
import logging as _logging
_logging.basicConfig(level=_logging.WARNING, format="[%(levelname)s] %(message)s",
                     stream=sys.stdout, force=True)

# Allow running from repo root without install
HERE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(HERE / "src"))


def _argparse() -> tuple[set[str] | None, bool]:
    only: set[str] | None = None
    keep_open = False
    args = sys.argv[1:]
    i = 0
    while i < len(args):
        a = args[i]
        if a == "--only" and i + 1 < len(args):
            only = {x.strip().lower() for x in args[i + 1].split(",") if x.strip()}
            i += 2
        elif a == "--keep-excel-open":
            keep_open = True
            i += 1
        else:
            print(f"unknown arg: {a}", file=sys.stderr)
            sys.exit(2)
    return only, keep_open


def _section(name: str) -> None:
    print(flush=True)
    print("=" * 70, flush=True)
    print(f"  {name}", flush=True)
    print("=" * 70, flush=True)


def _summarize(rows) -> None:
    if rows is None:
        print("  ⚠ None returned")
        return
    if isinstance(rows, (int, float, str)):
        print(f"  scalar = {rows!r}")
        return
    if isinstance(rows, list):
        print(f"  rows = {len(rows)}")
        if rows:
            print(f"  first: {rows[0]}")
            if len(rows) > 1:
                print(f"  last : {rows[-1]}")
        return
    if isinstance(rows, dict):
        print(f"  keys = {list(rows.keys())}")
        for k, v in list(rows.items())[:5]:
            print(f"    {k}: {v}")
        return
    print(f"  unknown type: {type(rows).__name__}")


# Names of handlers that failed UNEXPECTEDLY (drives the exit code — a smoke
# run where handlers break must not exit 0).
_FAILED: list[str] = []


def _run(name: str, fn, only: set[str] | None, expect_error: bool = False) -> None:
    if only and name not in only:
        return
    _section(name)
    t0 = time.monotonic()
    try:
        out = fn()
        dt = time.monotonic() - t0
        print(f"  ✅ ok ({dt:.1f}s)")
        _summarize(out)
    except Exception as e:
        dt = time.monotonic() - t0
        print(f"  ❌ {type(e).__name__} ({dt:.1f}s): {e}")
        if os.environ.get("SMOKE_VERBOSE"):
            traceback.print_exc()
        from wind_excel_mcp.core.exceptions import BackendUnsupported
        if not expect_error and not isinstance(e, BackendUnsupported):
            _FAILED.append(name)
    # Inter-call breathing room — Wind backend can rate-limit / get confused
    # by back-to-back rapid calls. 0.5s pause is invisible to a user.
    time.sleep(0.5)


def main() -> int:
    only, keep_open = _argparse()

    # Late imports so traceback above includes them
    from wind_excel_mcp.core.excel_app import get_session, shutdown_session
    from wind_excel_mcp.core.exceptions import BackendUnsupported
    from wind_excel_mcp.handlers.calendar import handle_calendar
    from wind_excel_mcp.handlers.composite import handle_company_profile
    from wind_excel_mcp.handlers.dataset import handle_dataset
    from wind_excel_mcp.handlers.dates import (
        handle_date_offset,
        handle_days_count,
        handle_trading_days,
    )
    from wind_excel_mcp.handlers.estimates import handle_estimates
    from wind_excel_mcp.handlers.historical import handle_historical
    from wind_excel_mcp.handlers.holders import handle_holders
    from wind_excel_mcp.handlers.macro import handle_macro
    from wind_excel_mcp.handlers.minute_bars import handle_minute_bars
    from wind_excel_mcp.handlers.portfolio import (
        handle_portfolio_report,
        handle_portfolio_series,
        handle_portfolio_snapshot,
    )
    from wind_excel_mcp.handlers.realtime import handle_realtime
    from wind_excel_mcp.handlers.screening import (
        handle_dynamic_screen,
        handle_screen,
    )
    from wind_excel_mcp.handlers.sector import (
        handle_sector_series,
        handle_sector_snapshot,
    )
    from wind_excel_mcp.handlers.snapshot import handle_snapshot
    from wind_excel_mcp.handlers.stock_connect import handle_stock_connect
    from wind_excel_mcp.handlers.ticks import handle_ticks
    from wind_excel_mcp.models.enums import DayType, Periodicity, TradingCalendar
    from wind_excel_mcp.models.inputs import (
        CompanyProfileInput,
        DateOffsetInput,
        DatasetInput,
        DaysCountInput,
        DynamicScreenInput,
        EstimatesInput,
        EventCalendarInput,
        HistoricalInput,
        HoldersInput,
        MacroInput,
        MinuteBarsInput,
        PortfolioReportInput,
        PortfolioSeriesInput,
        PortfolioSnapshotInput,
        RealtimeInput,
        ScreenInput,
        SectorSeriesInput,
        SectorSnapshotInput,
        SnapshotInput,
        StockConnectInput,
        TicksInput,
        TradingDaysInput,
    )

    _section("ExcelSession bring-up")
    t0 = time.monotonic()
    try:
        sess = get_session()
        print(f"  session ready in {time.monotonic() - t0:.1f}s; pid={sess.app.pid}")
    except Exception as e:
        print(f"  ❌ session bring-up failed: {e}")
        traceback.print_exc()
        return 1

    # ── Lightweight calls first ──────────────────────────────────────────
    _run("wsd_a_share", lambda: handle_historical(
        HistoricalInput(
            codes="600030.SH",
            fields="close,volume,pct_chg",
            begin_date="2026-04-01",
            end_date="2026-05-23",
            options="PriceAdj=B",
        )
    ), only)

    _run("wss_a_share_snap", lambda: handle_snapshot(
        SnapshotInput(
            codes="600030.SH,000001.SZ,600519.SH",
            fields="close,pe_ttm,pb_lf",
            options="tradeDate=20260523",
        )
    ), only)

    _run("wset_csi300_top", lambda: handle_dataset(
        DatasetInput(
            table_name="IndexConstituent",
            options="date=2026-05-23;windcode=000300.SH",
        )
    ), only)

    _run("tdays_1m", lambda: handle_trading_days(
        TradingDaysInput(
            begin_date="2026-04-01",
            end_date="2026-04-30",
            day_type=DayType.TRADING,
            period=Periodicity.DAILY,
            calendar=TradingCalendar.SSE,
        )
    ), only)

    _run("tdaysoffset", lambda: handle_date_offset(
        DateOffsetInput(
            offset=-5,
            begin_date="2026-05-23",
            day_type=DayType.TRADING,
            period=Periodicity.DAILY,
            calendar=TradingCalendar.SSE,
        )
    ), only)

    _run("tdayscount", lambda: handle_days_count(
        DaysCountInput(
            begin_date="2026-04-01",
            end_date="2026-04-30",
            day_type=DayType.TRADING,
            calendar=TradingCalendar.SSE,
        )
    ), only)

    # ── RTD ──────────────────────────────────────────────────────────────
    _run("rtd_realtime", lambda: handle_realtime(
        RealtimeInput(
            codes="600030.SH",
            fields="rt_last,rt_pct_chg",
        )
    ), only)

    # ── EDB (the trophy) ─────────────────────────────────────────────────
    _run("edb_cn_gdp_qtr", lambda: handle_macro(
        MacroInput(
            codes="M5567876",
            begin_date="2024-01-01",
            end_date="2026-05-23",
            names=["中国:GDP:现价:当季值"],
            units=["亿元"],
            freqs=[5],
        )
    ), only)

    # ── Intraday: WSI minute bars ───────────────────────────────────────
    _run("wsi_minute_bars", lambda: handle_minute_bars(
        MinuteBarsInput(
            codes="600030.SH",
            fields="open,high,low,close,volume",
            begin_time="2026-05-22 09:30:00",
            end_time="2026-05-22 10:00:00",
            options="BarSize=5",
        )
    ), only)

    # ── Intraday: WST ticks ─────────────────────────────────────────────
    # Wind tick retention = CURRENT trading day only. Requesting a past date
    # hangs at 'Fetching...' forever (probed 2026-05-29). Use today's session.
    _today = datetime.now().strftime("%Y-%m-%d")
    _run("wst_ticks", lambda: handle_ticks(
        TicksInput(
            codes="600030.SH",
            fields="last,volume",
            begin_time=f"{_today} 09:30:00",
            end_time=f"{_today} 09:35:00",
        )
    ), only)

    # ── Analyst estimates (WSS with west_* fields) ──────────────────────
    _run("estimates_csi300_top", lambda: handle_estimates(
        EstimatesInput(
            codes="600519.SH,000858.SZ,600036.SH",
            metrics=["west_eps_fy1", "west_eps_fy2", "west_netprofit_fy1"],
        )
    ), only)

    # ── Holders (WSET TenHolders) ───────────────────────────────────────
    _run("holders_top10", lambda: handle_holders(
        HoldersInput(
            codes="600030.SH",
            holder_type="top10_holder",
            options="rptDate=20241231",
        )
    ), only)

    # ── Calendar: dividend / ipo / restricted / earnings ────────────────
    _run("calendar_dividend", lambda: handle_calendar(
        EventCalendarInput(
            event_type="dividend",
            begin_date="2026-04-01",
            end_date="2026-05-23",
        )
    ), only)

    _run("calendar_ipo", lambda: handle_calendar(
        EventCalendarInput(
            event_type="ipo",
            begin_date="2026-04-01",
            end_date="2026-05-23",
        )
    ), only)

    # ── Stock Connect: per-stock SOUTHBOUND HK Connect hold ─────────────
    # hks_share_HK gives HK-stock held by mainland investors (南向).
    # Verified live: 0700.HK -> 167M shares.
    _run("stock_connect_perstock", lambda: handle_stock_connect(
        StockConnectInput(
            codes="0700.HK,9988.HK",
            options="tradeDate=20260522",
        )
    ), only)

    # ── Composite: wind_company_profile (WSS + WSD x 2) ─────────────────
    _run("company_profile", lambda: handle_company_profile(
        CompanyProfileInput(codes="600030.SH")
    ), only)

    # ── Dynamic screen (WSS + filter) ───────────────────────────────────
    _run("dynamic_screen_top10", lambda: handle_dynamic_screen(
        DynamicScreenInput(
            universe="codes:600519.SH,000858.SZ,600036.SH,601318.SH,600030.SH",
            fields=["close", "pe_ttm", "mkt_cap_ard"],
            filters=[{"field": "pe_ttm", "op": "between", "value": [5, 60]}],
            rank_by="mkt_cap_ard",
            rank_descending=True,
            top_n=3,
        )
    ), only)

    # ── WEQS saved screen (likely 'no such filter on this account') ─────
    _run("weqs_screen", lambda: handle_screen(
        ScreenInput(filter_name="default_screen_001")
    ), only)

    # ── Sector handlers: known BackendUnsupported — verify clean error ──
    _run("sector_series_index", lambda: handle_sector_series(
        SectorSeriesInput(
            codes="000300.SH",
            fields="pe_ttm",
            begin_date="2026-04-01",
            end_date="2026-05-23",
        )
    ), only)

    _run("sector_snap_index", lambda: handle_sector_snapshot(
        SectorSnapshotInput(codes="000300.SH", fields="pe_ttm")
    ), only)

    # ── Portfolio (WPF/WPS/WPD) — requires PMS/AMS license ──────────────
    # expect_error: dummy portfolio + no PMS/AMS license on this account, so
    # failures here are informational and don't flip the exit code.
    _run("portfolio_snapshot", lambda: handle_portfolio_snapshot(
        PortfolioSnapshotInput(
            portfolio_name="test_portfolio",
            fields="nav,return_1d,total_asset",
            options="view=AMS",
        )
    ), only, expect_error=True)

    _run("portfolio_series", lambda: handle_portfolio_series(
        PortfolioSeriesInput(
            portfolio_name="test_portfolio",
            fields="nav,return_acc",
            begin_date="2026-04-01",
            end_date="2026-05-23",
            options="view=AMS;Period=D",
        )
    ), only, expect_error=True)

    _run("portfolio_report", lambda: handle_portfolio_report(
        PortfolioReportInput(
            product_name="test_portfolio",
            table_name="Performance",
            options="view=AMS",
        )
    ), only, expect_error=True)

    # ── Cleanup ──────────────────────────────────────────────────────────
    if not keep_open:
        _section("shutdown")
        shutdown_session()
        print("  session closed")
    else:
        print("\n(keeping Excel open per --keep-excel-open)")

    if _FAILED:
        print(f"\n❌ {len(_FAILED)} handler(s) failed unexpectedly: "
              f"{', '.join(_FAILED)}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
