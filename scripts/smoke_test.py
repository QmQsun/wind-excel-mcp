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
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]
os.environ.setdefault("PYTHONIOENCODING", "utf-8")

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
    print()
    print("=" * 70)
    print(f"  {name}")
    print("=" * 70)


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


def _run(name: str, fn, only: set[str] | None) -> None:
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
    # Inter-call breathing room — Wind backend can rate-limit / get confused
    # by back-to-back rapid calls. 0.5s pause is invisible to a user.
    time.sleep(0.5)


def main() -> int:
    only, keep_open = _argparse()

    # Late imports so traceback above includes them
    from wind_excel_mcp.core.excel_app import get_session, shutdown_session
    from wind_excel_mcp.handlers.dates import (
        handle_date_offset,
        handle_days_count,
        handle_trading_days,
    )
    from wind_excel_mcp.handlers.dataset import handle_dataset
    from wind_excel_mcp.handlers.historical import handle_historical
    from wind_excel_mcp.handlers.macro import handle_macro
    from wind_excel_mcp.handlers.realtime import handle_realtime
    from wind_excel_mcp.handlers.snapshot import handle_snapshot
    from wind_excel_mcp.models.enums import DayType, Periodicity, TradingCalendar
    from wind_excel_mcp.models.inputs import (
        DateOffsetInput,
        DaysCountInput,
        DatasetInput,
        HistoricalInput,
        MacroInput,
        RealtimeInput,
        SnapshotInput,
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
    # M5567876 = China GDP current price; confirmed accessible on this Wind
    # account by the wizard-replica probe. M001620326 returns "无此数据权限"
    # so use it sparingly to validate the error path, not the happy path.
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

    # ── Cleanup ──────────────────────────────────────────────────────────
    if not keep_open:
        _section("shutdown")
        shutdown_session()
        print("  session closed")
    else:
        print("\n(keeping Excel open per --keep-excel-open)")

    return 0


if __name__ == "__main__":
    sys.exit(main())
