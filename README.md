# wind-excel-mcp

MCP server exposing Wind Financial Terminal data via the **Wind Excel add-in** (`WindFunc.xla` + `WDF.Addin`) — not WindPy.

## When to use this vs wind-mcp

| Your Wind account has... | Use |
|---|---|
| Python/.NET API license (WindPy works) | **wind-mcp** (sibling repo) — faster, cleaner, no Excel dep |
| Only Excel license (WindPy returns `LOGON_NOAUTH`) | **wind-excel-mcp** (this repo) — drives Excel add-in via xlwings |
| Both | Either; wind-mcp is preferred for stateless RPC |

Wind sells data access in tiered subscriptions per client type; auth tokens don't cross.

## Architecture

- Excel.exe (visible or hidden) runs the Wind add-in
- This MCP server attaches via `xlwings`; writes Wind formulas (`=WSD()`, `=WSS()`, `=EDB()`, etc.) on a dedicated hidden scratch sheet
- Manual-calc mode wraps every batched write to avoid RPC busy errors
- 3-layer Wind addin auto-recovery: re-Connect COM addin → toggle xla Installed → AddIns2.Add by file path
- Realtime: `=RTD("wdf.rtq",,code,field)` (WSQ is `#NAME?` on Excel-only tier; RTD is the live channel)
- **EDB: SUPPORTED** via decompiled-xla insight — `=edb()` reads its query from `cell.Comment.Text` as a base64-encoded ZIP-of-JSON. Reverse-engineered 2026-05-29. See `reference/xla/INDEX.md`.

## Tools (22 registered)

Same names as wind-mcp for drop-in compatibility:
- `wind_get_snapshot` (WSS)
- `wind_get_historical` (WSD)
- `wind_get_minute_bars` (WSI), `wind_get_ticks` (WST)
- `wind_get_realtime` (RTD)
- `wind_get_dataset` (WSET)
- `wind_get_macro` (EDB) — **resurrected via comment-payload trick**
- `wind_get_sector_series` (WSES), `wind_get_sector_snapshot` (WSEE)
- `wind_run_screen` (WEQS), `wind_dynamic_screen`
- `wind_get_estimates`, `wind_get_holders`
- `wind_get_stock_connect`, `wind_get_calendar`
- `wind_get_trading_days`, `wind_get_date_offset`, `wind_get_days_count`
- `wind_company_profile`
- `wind_portfolio_report`, `wind_portfolio_snapshot`, `wind_portfolio_series` (require PMS/AMS license; set `WIND_EXCEL_MCP_NO_PORTFOLIO=1` to skip)

## Status (2026-05-29)

All 22 handlers implemented. WSD / EDB / RTD validated live. WSS / WSET / TDAYS code shipped but exhibit `#NA` session-degradation after repeated Excel calls — see `OVERNIGHT_REPORT.md` and `START_HERE.md` for the recommended morning verification flow.

## Run

```bash
pip install -e .
python -m wind_excel_mcp.server          # stdio (Claude Code)
python -m wind_excel_mcp.server --http   # HTTP on 8080
```

### Quick verification

```bash
# unit (codec round-trip, no Excel)
python -m pytest -v

# live end-to-end (spawns Excel; needs Wind logged in)
python scripts/smoke_test.py
python scripts/smoke_test.py --only edb,wsd --keep-excel-open
```

## Requires

- Windows 10/11
- Excel (any modern version)
- Wind Terminal logged in with Excel add-in installed (`WindFunc.xla` registered)
- Python 3.10+
- Dependencies: `mcp[cli]`, `pydantic`, `xlwings`, `pywin32`
- For decompile reproduction: `oletools`

## Reference

- `reference/xla/INDEX.md` — WindFunc.xla decompile findings, WDF.dll exports, EDB JSON schema
- `reference/xla/NewFunc{1,2,3}.bas` — extracted VBA source (read-only; for diagnosis)
- `scripts/dump_xla_vba.py` — re-extract VBA from a fresh xla
- `tests/fixtures/edb_wizard_M5567876.b64` — captured wizard reference (used in round-trip tests)

## License

MIT
