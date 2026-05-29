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

## Deployment mode: ISOLATE vs attach

Set by env var `WIND_EXCEL_MCP_ISOLATE` (default `1`). **Recommended: ISOLATE (`1`).**

| | `ISOLATE=1` (default, recommended) | `ISOLATE=0` (attach) |
|---|---|---|
| Excel used | spawns its own hidden Excel | attaches to your running Excel |
| Safety | high — a crash/heavy call can't touch your workbook | shares your live Excel (a crash takes unsaved work with it) |
| WSD / WSS / WSET / EDB / TDays / holders / stock_connect | ✅ | ✅ |
| **estimates (`west_*`)** | ✅ | ✅ |
| **realtime (RTD)** | ✅ | ✅ |

**ISOLATE supports the full feature set, including estimates and realtime.** Verified live 2026-05-29 in a spawned hidden Excel: `WDF.Addin` COM auto-connects (RTD returned a live MU.O / 600519.SH quote) and `west_*` estimates resolve normally. Both modes still require the Wind **terminal** to be logged in (isolate just doesn't need an Excel *window* open). Prefer ISOLATE: it gives full functionality with your interactive Excel fully insulated from any crash.

(An earlier note claimed estimates/realtime needed attach — that was based on a single transient `Fetching...` and was wrong; corrected 2026-05-29.)

(WEQS / `wind_run_screen` is `BackendUnsupported` regardless of mode — it crashes Excel when driven via COM. Run saved screens manually in the Wind terminal.)

## Status (2026-05-29)

All 22 handlers implemented. Cross-checked value-for-value against **wind-mcp** (WindPy backend) on 2026-05-22 data: `historical`, `snapshot`, `dataset` (CSI300 weights), `days_count`, and `macro` (EDB GDP) **match exactly** — Excel-add-in path is accurate. `estimates` / `holders` returned sane live data but couldn't be cross-checked (the comparison wind-mcp account lacked those WSS indicator permissions). See HANDOFF for the full cross-check table.

Known behavioral notes: EDB ignores `begin_date` (returns the full history; trim client-side); `stock_connect` here is **southbound** (`hks_share_*`, mainland holding of HK stocks), not northbound.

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
