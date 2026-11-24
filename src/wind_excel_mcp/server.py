"""wind-excel-mcp server — entry point.

Exposes Wind tools backed by the Excel add-in (no WindPy required).

Tools are declared async and delegate their blocking COM work to the
single-thread Excel executor (core/com_executor.py). mcp 1.27.1 runs sync
tools INLINE on the asyncio event loop — with sync defs, one long Excel
call froze the whole server (other clients, pings, and the cowork proxy's
initialize handshake). The single worker also serializes Excel access.

Run:
    python -m wind_excel_mcp.server          # stdio (default; for Claude Code / MCP clients)
    python -m wind_excel_mcp.server --http   # HTTP on port 8080
    python -m wind_excel_mcp.server --sse    # Server-Sent Events
"""

import logging
import os
import sys

# ============================================================
# Headless bootstrap — MUST run before any FastMCP / uvicorn import.
#
# Under pythonw.exe (no console), sys.stdout / sys.stderr are None.
# uvicorn writes its startup banner to stdout/stderr and crashes
# silently when they're None. Redirect to the --log-file if provided,
# else to NUL, so uvicorn can boot without seeing a None stream.
# (Mirrors the ifind-mcp deployment pattern; needed for the Task
# Scheduler pythonw headless launch.)
# ============================================================
if sys.stdout is None or sys.stderr is None:
    _headless_sink_path = os.devnull
    for _arg in sys.argv:
        if _arg.startswith("--log-file="):
            _headless_sink_path = _arg.split("=", 1)[1]
            break
    _sink = open(_headless_sink_path, "a", encoding="utf-8", buffering=1)
    sys.stdout = _sink
    sys.stderr = _sink

from mcp.server.fastmcp import FastMCP

from .formatters import format_response
from .core.com_executor import run_in_excel_thread

from .models.inputs import (
    SnapshotInput, HistoricalInput, MinuteBarsInput, TicksInput,
    RealtimeInput, DatasetInput, MacroInput, SectorSeriesInput,
    SectorSnapshotInput, ScreenInput, DynamicScreenInput,
    EstimatesInput, HoldersInput, StockConnectInput,
    EventCalendarInput, TradingDaysInput, DateOffsetInput, DaysCountInput,
    CompanyProfileInput,
    PortfolioReportInput, PortfolioSnapshotInput, PortfolioSeriesInput,
)

from .handlers.snapshot import handle_snapshot
from .handlers.historical import handle_historical
from .handlers.minute_bars import handle_minute_bars
from .handlers.ticks import handle_ticks
from .handlers.realtime import handle_realtime
from .handlers.dataset import handle_dataset
from .handlers.macro import format_macro_result, handle_macro
from .handlers.sector import handle_sector_series, handle_sector_snapshot
from .handlers.screening import handle_screen, handle_dynamic_screen
from .handlers.estimates import handle_estimates
from .handlers.holders import handle_holders
from .handlers.stock_connect import handle_stock_connect
from .handlers.calendar import handle_calendar
from .handlers.dates import handle_trading_days, handle_date_offset, handle_days_count
from .handlers.composite import handle_company_profile
from .handlers.portfolio import (
    handle_portfolio_report, handle_portfolio_snapshot, handle_portfolio_series,
)

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

mcp = FastMCP(
    "wind-excel-mcp",
    instructions=(
        "Wind Financial Terminal via Excel add-in. Use this on Wind accounts "
        "that have the Excel license but not the Python/.NET API license. "
        "EDB (wind_get_macro) IS supported here — the handler writes =edb() to "
        "a scratch cell and attaches the wizard-format query payload as the "
        "cell comment; results spill below."
    ),
)


# === Core Data Tools ===

@mcp.tool()
async def wind_get_snapshot(params: SnapshotInput) -> str:
    """Cross-sectional data for securities (WSS, via Excel formula)."""
    data = await run_in_excel_thread(handle_snapshot, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_historical(params: HistoricalInput) -> str:
    """Daily time series data (WSD, via Excel formula)."""
    data = await run_in_excel_thread(handle_historical, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_minute_bars(params: MinuteBarsInput) -> str:
    """Intraday minute bars (WSI, via Excel formula)."""
    data = await run_in_excel_thread(handle_minute_bars, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_ticks(params: TicksInput) -> str:
    """Tick-level data (WST, via Excel formula)."""
    data = await run_in_excel_thread(handle_ticks, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_realtime(params: RealtimeInput) -> str:
    """Real-time quotes (via Excel RTD — `=RTD("wdf.rtq",,...)`).

    Note: this Wind account licenses RTD but NOT the WSQ formula. We use
    RTD instead. Field name vocabulary is RTD-specific (LastPrice, Volume, etc.)."""
    data = await run_in_excel_thread(handle_realtime, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_dataset(params: DatasetInput) -> str:
    """Structured datasets (WSET — indexconstituent / sectorconstituent / IPO / etc., via Excel formula)."""
    data = await run_in_excel_thread(handle_dataset, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_macro(params: MacroInput) -> str:
    """Wind EDB series (macro and industry indicators) by indicator ID.

    Returns the date-indexed data plus a per-code report: status (ok / empty /
    no_permission / quota / skipped / parse_error / excel_error / error),
    Wind's indicator name, unit, source, row count and date range. Check the
    report: a failed code is a null column in the data. JSON shape:
    {"data": [{"date", <code>: value, ...}], "codes": {<code>: {...}}}.
    A quota status means the account-wide EDB limit is hit: stop calling.
    """
    result = await run_in_excel_thread(handle_macro, params)
    return format_macro_result(result, params.response_format.value)


@mcp.tool()
async def wind_get_sector_series(params: SectorSeriesInput) -> str:
    """Sector time series (WSES, single field, via Excel formula)."""
    data = await run_in_excel_thread(handle_sector_series, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_sector_snapshot(params: SectorSnapshotInput) -> str:
    """Sector snapshot (WSEE, single field, via Excel formula)."""
    data = await run_in_excel_thread(handle_sector_snapshot, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_run_screen(params: ScreenInput) -> str:
    """Execute a saved screening scheme (WEQS, via Excel formula)."""
    data = await run_in_excel_thread(handle_screen, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_dynamic_screen(params: DynamicScreenInput) -> str:
    """Dynamic screening: WSS + in-memory filter/rank."""
    data = await run_in_excel_thread(handle_dynamic_screen, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_estimates(params: EstimatesInput) -> str:
    """Analyst estimates (WSS with est_* fields, via Excel formula)."""
    data = await run_in_excel_thread(handle_estimates, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_holders(params: HoldersInput) -> str:
    """Top holders / institutional holdings (WSS or WSET, via Excel formula)."""
    data = await run_in_excel_thread(handle_holders, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_stock_connect(params: StockConnectInput) -> str:
    """Stock Connect (Northbound/Southbound) flows (WSET/WSS, via Excel formula)."""
    data = await run_in_excel_thread(handle_stock_connect, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_calendar(params: EventCalendarInput) -> str:
    """Event calendar — IPO, dividend, earnings, restricted-share (WSET, via Excel formula)."""
    data = await run_in_excel_thread(handle_calendar, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_trading_days(params: TradingDaysInput) -> str:
    """Trading-day sequence (TDAYS, via Excel formula)."""
    data = await run_in_excel_thread(handle_trading_days, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_date_offset(params: DateOffsetInput) -> str:
    """Date ± N trading days (TDAYSOFFSET, via Excel formula)."""
    data = await run_in_excel_thread(handle_date_offset, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_get_days_count(params: DaysCountInput) -> str:
    """Count trading days between dates (TDAYSCOUNT, via Excel formula)."""
    data = await run_in_excel_thread(handle_days_count, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_company_profile(params: CompanyProfileInput) -> str:
    """Composite company profile (WSS + WSD)."""
    data = await run_in_excel_thread(handle_company_profile, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_portfolio_report(params: PortfolioReportInput) -> str:
    """Wind PMS/AMS portfolio report (WPF). Requires PMS/AMS license."""
    data = await run_in_excel_thread(handle_portfolio_report, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_portfolio_snapshot(params: PortfolioSnapshotInput) -> str:
    """Wind PMS/AMS portfolio snapshot (WPS). Requires PMS/AMS license."""
    data = await run_in_excel_thread(handle_portfolio_snapshot, params)
    return format_response(data, params.response_format.value)


@mcp.tool()
async def wind_portfolio_series(params: PortfolioSeriesInput) -> str:
    """Wind PMS/AMS portfolio time series (WPD). Requires PMS/AMS license."""
    data = await run_in_excel_thread(handle_portfolio_series, params)
    return format_response(data, params.response_format.value)


def _use_selector_loop() -> None:
    """Serve on the selector event loop, not Windows' default Proactor.

    When AcceptEx fails, the Proactor loop CLOSES the listening socket and
    never retries (CPython proactor_events.py `_start_serving`: on OSError it
    logs 'Accept failed on a socket' then `sock.close()`). Observed in
    production 2026-10-14: one `WinError 64` left the process alive with port
    8082 dead, so Task Scheduler's restart-on-crash never fired and every
    client got ECONNREFUSED until a manual restart. The selector loop re-raises
    instead (logged and ignored) and keeps accepting — verified by injecting
    the same OSError into both loops. Only the listening side needs this;
    stdio keeps the default.

    The policy API is deprecated in 3.14 and removed in 3.16 — revisit then
    (3.16 equivalent: pass `loop_factory` to the runner).
    """
    if sys.platform != "win32":
        return
    import asyncio
    import warnings
    policy = getattr(asyncio, "WindowsSelectorEventLoopPolicy", None)
    if policy is None or not hasattr(asyncio, "set_event_loop_policy"):
        # Python >= 3.16 removed the policy API. Degrade to the default loop
        # (the old accept-error exposure) rather than refusing to start.
        logger.warning(
            "Event loop: policy API unavailable on %s — running on the default "
            "loop; port it to loop_factory", sys.version.split()[0],
        )
        return
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", DeprecationWarning)
        asyncio.set_event_loop_policy(policy())
    logger.info("Event loop: selector (Proactor drops its listener on accept errors)")


def main():
    if "--http" in sys.argv or "--sse" in sys.argv:
        host = "127.0.0.1"  # loopback only — no LAN exposure / firewall prompt
        port = 8080
        for arg in sys.argv:
            if arg.startswith("--port="):
                port = int(arg.split("=")[1])
            elif arg.startswith("--host="):
                host = arg.split("=", 1)[1]
        transport = "streamable-http" if "--http" in sys.argv else "sse"
        mcp.settings.host = host
        mcp.settings.port = port
        _use_selector_loop()
        mcp.run(transport=transport)
    else:
        mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
