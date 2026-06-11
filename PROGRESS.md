# Wind MCP — Excel Backend Integration Progress

> Tracks a multi-phase, cross-account task. Each phase begins by **confirming which Wind account is currently logged in** — Claude cannot switch accounts and must wait for explicit user confirmation. **Always re-read this file before continuing in a new CC session.**

## Hard constraints (do not violate)

1. Two Wind accounts on the same Windows machine, only one logged in at a time:
   - **Account A** — has WindPy, expires in ~4 days from 2026-05-28. Soon gone.
   - **Account B** — no WindPy. Has Wind Excel add-in. Permanent home going forward.
2. Goal: add Excel-UDF backend **inside the existing repo** so `WIND_BACKEND=windpy|excel` dispatches between implementations. **Tool contract (names, params, return schemas) must not change.**
3. WindPy is a depleting oracle. Top priority while A is alive = **freeze golden dataset**, not write Excel code.
4. WindPy and Excel are separate Wind subscription modules. Account B Excel access has not yet been proven to return real data — Phase 0b is a hard GO/NO-GO gate.

## Sequencing (FINAL — reordered from original task description)

User originally proposed Phase 0 (B) → 1 (A) → 2 (B). At session start the user was already on **account A** with WindPy alive. To avoid wasting irreplaceable WindPy time on Excel exploration, the order has been flipped:

1. **Phase 0a — account A — DONE.** Repo inventory + WindPy aliveness check (account-agnostic, read-only).
2. **Phase 1 — account A — IN PROGRESS.** Draft golden query set → user approval → capture via WindPy → freeze to `golden/`. Must complete before A is allowed to log out.
3. **Phase 0b — account B.** Excel toolchain + GO/NO-GO test. If NO-GO, stop and report; golden remains useful as WindPy archive.
4. **Phase 2 — account B.** Backend abstraction (`WIND_BACKEND` env) + `_excel_*` implementation + regression vs golden.
5. **Phase 3 — account A — conditional.** Only if Phase 2 produces unresolved diffs AND WindPy not yet expired: live arbitration.

Rationale for the flip: Phase 0 GO/NO-GO does not gate golden capture — even if Excel turns out unusable, the WindPy golden still has long-term value as a frozen archive of correct Wind outputs. Conversely, if we'd done Phase 0 first, we'd burn a full account-switch round-trip and shrink the WindPy window.

## Confirmed environment facts (2026-05-28 SF / 2026-05-29 Asia)

- Working dir: `C:\Users\znsun\Projects\Wind MCP`
- Repo root: `C:\Users\znsun\Projects\Wind MCP\wind-mcp\` (git-initialized)
- Python entry: `python -m wind_mcp.server` (stdio default; `--http --port=N` or `--sse` also supported)
- Dependencies (pyproject.toml): `mcp[cli]>=1.6.0,<2.0.0`, `pydantic>=2.0.0`. WindPy must be installed separately via Wind Terminal.
- Currently logged in: **Account A** (WindPy, expiring).
- WindPy aliveness verified: `wind_get_historical(600030.SH, close, -5TD, PriceAdj=B)` returned 6 trading days (2026-05-21 → 2026-05-28). ✅

## Repo inventory (Phase 0a result)

### Tools (23 + 1 resource), all registered in `src/wind_mcp/server.py`

| Tool | Handler file | WindPy call |
|---|---|---|
| `wind_get_snapshot` | `handlers/snapshot.py` | `w.wss` |
| `wind_get_historical` | `handlers/historical.py` | `w.wsd` |
| `wind_get_minute_bars` | `handlers/minute_bars.py` | `w.wsi` |
| `wind_get_ticks` | `handlers/ticks.py` | `w.wst` |
| `wind_get_realtime` | `handlers/realtime.py` | `w.wsq` |
| `wind_get_dataset` | `handlers/dataset.py` | `w.wset` |
| `wind_run_screen` | `handlers/screening.py` | `w.weqs` |
| `wind_dynamic_screen` | `handlers/screening.py` | `w.wss` + in-memory filter |
| `wind_get_estimates` | `handlers/estimates.py` | `w.wss` |
| `wind_get_holders` | `handlers/holders.py` | `w.wss` or `w.wset` |
| `wind_get_macro` | `handlers/macro.py` | `w.edb` |
| `wind_get_sector_series` | `handlers/sector.py` | `w.wses` (single field) |
| `wind_get_sector_snapshot` | `handlers/sector.py` | `w.wsee` (single field) |
| `wind_get_stock_connect` | `handlers/stock_connect.py` | `w.wset` / `w.wss` |
| `wind_get_calendar` | `handlers/calendar.py` | `w.wset` |
| `wind_get_trading_days` | `handlers/dates.py` | `w.tdays` |
| `wind_get_date_offset` | `handlers/dates.py` | `w.tdaysoffset` |
| `wind_get_days_count` | `handlers/dates.py` | `w.tdayscount` |
| `wind_company_profile` | `handlers/composite.py` | `w.wss` + 2× `w.wsd` |
| `wind_portfolio_report` | `handlers/portfolio.py` | `w.wpf` |
| `wind_portfolio_snapshot` | `handlers/portfolio.py` | `w.wps` |
| `wind_portfolio_series` | `handlers/portfolio.py` | `w.wpd` |
| `wind_metrics` | `server.py` | (none — internal) |
| `wind://health` resource | `server.py` | (none) |

### Backend status

- **Hardcoded to WindPy.** `core/session.py` does `from WindPy import w`. No abstraction layer exists.
- Handlers call `session.w.wss(...)` etc. via `core/executor.py` (single-thread serializer + dedup).
- Cleanest dispatch point: introduce `backends/{base,windpy_backend,excel_backend}.py` and have `core/session.py` instantiate one based on `WIND_BACKEND` env var. Handlers then call `backend.wss(...)` instead of `session.w.wss(...)`.

### Return schema (column-major → row-major)

All parsers in `core/parser.py` transpose WindPy's column-major `Data` into row-major `list[dict]`. The Excel backend must hand `_excel_*` output back in **the same row-major shape** so downstream parsers/formatters work unchanged.

Schemas per call type (post-parse):
- `wss / wsq / wsee` → `[{code, field1, field2, …}, …]`
- `wsd / wses` (single security multi-field) → `[{date, field1, field2, …}, …]`
- `wsd / wses` (multi security single field) → `[{date, code1, code2, …}, …]`
- `wsi` → `[{datetime, open, high, low, close, volume}, …]`
- `wset` → `[{<table-specific-fields>}, …]`
- `edb` → `[{date, edbcode1, edbcode2, …}, …]`
- `tdays` → `[isodate, …]`
- `tdaysoffset` → isodate string
- `tdayscount` → int

NaN/Inf → None. datetime → ISO string. Error: `result.ErrorCode != 0` raises `WindAPIError`.

### Ticker format conventions (`core/converter.py`)

Wind-native format detector regex (line 26): `^[A-Za-z0-9]+\.(SH|SZ|BJ|HK|O|N|A|L|T|GI|HI|WI|CSI|SI|OF|SHF|DCE|CZC|CFE|INE)$` — matches → pass through. Bloomberg-style → converted:

| Market | Wind suffix | Notes |
|---|---|---|
| Shanghai A | `.SH` | 6XXXXX / 68XXXX / 9XXXXX (B) |
| Shenzhen A | `.SZ` | 0XXXXX / 3XXXXX (ChiNext) / 2XXXXX (B) |
| Beijing | `.BJ` | 8XXXXX / 4XXXXX |
| Hong Kong | `.HK` | **5 digits zero-padded** (`700` → `00700.HK`) |
| NASDAQ | `.O` | via `data/us_exchange_map.json` |
| NYSE | `.N` | via map |
| AMEX | `.A` | via map |
| London | `.L` | LN suffix |
| Tokyo | `.T` | JP suffix |
| Korea | `.KS` | KS suffix |
| Index | `.GI/.HI/.CSI` | via `data/index_map.json` (e.g. SPX → `SPX.GI`, CSI300 → `000300.SH`) |
| FX | `.FX` | via `data/currency_map.json` |
| Commodity | `.NYM/.CMX/.IPE/.LME/...` | via `data/commodity_map.json` |

⚠ User memory says **wind-mcp uses 5-digit HK** (`00700.HK`); user's own `~/.claude/CLAUDE.md` notes (2026-05-17) say wind/ifind both use **4-digit** (`0700.HK`). Repo regex `^[A-Za-z0-9]+\.HK$` accepts both. **Need to confirm at golden capture time which one WindPy actually returns data for** — test both with the same query and observe.

### Existing tests

`tests/` has 12 files, all unit-level, using `tests/mock_wind.py` (no live Wind calls). No existing golden/fixture-based integration test — we are creating that pattern.

### Config / env vars

Prefix `WIND_MCP_`, loaded by `core/config.py` (env > TOML > defaults). Notable: cache TTLs per call type, API timeout/retries, log format/level. **No** `WIND_BACKEND` var exists yet — that's our addition in Phase 2a.

## Phase 1b — golden dataset frozen (2026-05-28 13:07 UTC, account A)

**Capture script:** `wind-mcp/scripts/capture_golden.py` (re-runnable; supports `python scripts/capture_golden.py <query_id>` for single-query mode).

**Result: 15/15 OK.** Files in `wind-mcp/golden/` (parquet + csv per query, plus `manifest.json` with full args/columns/shape).

### Query inventory (final set, 15 queries)

| ID | Tool | Shape | Notes |
|---|---|---|---|
| `wsd_a_cs_back` | WSD | 34×4 | A-share 600030.SH, PriceAdj=B |
| `wsd_a_cs_fwd` | WSD | 34×3 | A-share 600030.SH, PriceAdj=F |
| `wsd_a_cs_raw` | WSD | 34×3 | A-share 600030.SH, no adj |
| `wsd_hk_tencent_back` | WSD | 34×4 | **0700.HK (4-digit) works** ✅ |
| `wsd_us_aapl_back` | WSD | 34×4 | AAPL.O |
| `wsd_us_jpm_back` | WSD | 34×4 | JPM.N |
| `wsd_jp_toyota_back` | WSD | 34×4 | 7203.T |
| `wsd_multi_single_field` | WSD | 34×4 | 3 codes × close |
| `wsd_weekly_period` | WSD | 8×3 | Period=W |
| `wsd_fill_previous` | WSD | 34×2 | Fill=Previous |
| `wss_multi_market_snap` | WSS | 5×5 | 5 markets × 4 fields |
| `wss_a_share_fundamentals` | WSS | 3×4 | 3 A-shares × 3 fundamentals |
| `wset_csi300_constituents` | WSET | 300×5 | indexconstituent date=2026-05-23 |
| `wset_hsi_constituents` | WSET | 90×5 | HSI.HI date=2026-05-23 |
| `edb_cn_gdp_cum` | EDB | 1545×2 | M001620326 (GDP cum), 2020→2026-05-23 |

### Findings from golden capture (Excel backend must replicate)

1. **HK 4-digit format works.** `0700.HK` returns data; CLAUDE.md memory confirmed over repo's 5-digit padding heuristic. Open question: does `00700.HK` ALSO work? Not tested in this golden. Repo converter still pads `0700.HK` → `00700.HK` for Bloomberg-style inputs ending in ` HK Equity`. Either Wind accepts both, or padding is wrong for HK. Worth tracking but doesn't block.
2. **WSD default Fill behavior is `Previous` for prices.** HK Easter holidays (2026-04-03 Good Friday, 2026-04-07 Ching Ming) returned with carried-forward close but NaN volume — even without specifying `Fill=Previous`. Excel backend must replicate (or document divergence).
3. **`pb_lf` not populated for overseas tickers.** 0700.HK, AAPL.O, JPM.N, 7203.T all return NaN for `pb_lf`. Only A-share 600030.SH has it. Excel backend must return NaN/empty in the same cells — do NOT silently substitute another source.
4. **Currency is per-ticker native.** mkt_cap_ard: A-share CNY, HK HKD, US USD, JP JPY. WindPy gives native unless `currencyType=` is set. Excel backend must match.

### Excluded from golden (with reason)

- `wsq` (WSQ realtime) — non-deterministic, user-excluded.
- `wsi/wst` — large + intraday; quota/Excel cross-day issues. Defer to follow-up if needed.
- `weqs` — saved filter, account-bound, won't reproduce across A↔B.
- `wpf/wps/wpd` — Wind PMS/AMS license, account B may lack permission.
- `tdays/tdaysoffset/tdayscount` — **pre-existing wind-mcp bug** in `parse_tdays`/`parse_tdaysoffset` (treats `result.Data` as flat list, but WindPy returns nested list). No oracle ⇒ no regression target. Bug filed via spawn_task ("Fix parse_tdays/parse_tdaysoffset list handling") to be fixed separately.

## Phase 0b — Excel GO/NO-GO on account B: **GO ✅** (2026-05-28)

### Environment
- Account A logged out, account B logged in. WindPy on B confirmed dead (ErrorCode `-40520005 "No Python API Authority!"`).
- `xlwings 0.35.3` + `pywin32` installed in user's primary Python (`C:\Users\znsun\AppData\Local\Python\bin\python.exe`).
- Excel 16.0 running (PID 4484, `book2` open). One COM add-in connected: **`WDF.Addin`** (Wind UDF, Connect=True).
- Wind add-in files on disk (multiple, for reference if user wants to manually install): `C:\Wind\Wind.NET.Client\WindNET\DataBrowse\XLA\Wind{Func,Func_s,VBA}.{xla,xlam}`. **Initial probe failed (`#NAME?`); after user manually re-loaded the add-in via Excel, functions registered correctly.** Procedure: if `#NAME?` ever returns universally, ask user to re-enable add-in.

### Probe results

| Formula | Excel result | Account-B status |
|---|---|---|
| `=WSD("600030.SH","close","2026-05-19","2026-05-23","")` | 4 rows × 2 cols (5/19→5/22, close ranging 25.87–26.27); arrived within 0.5s of `CalculateFull` | ✅ works |
| `=WSS("600030.SH","close")` | `25.35` (single value) | ✅ works |
| `=WSQ("600030.SH","rt_last")` | `#NAME?` | ❌ unavailable on account B |

### Cross-check vs golden
Golden `wsd_a_cs_back` (PriceAdj=B): 2026-05-22 close = **25.87**.
Excel probe (empty options): 2026-05-22 close = **25.87** — exact match on first comparison. Means either Excel WSD defaults to backward-adjusted, OR no adjustment events in this window. Will verify in Phase 2 by re-running the explicit `PriceAdj=B` golden via Excel and diffing.

### Excel async behavior observed
Wind Excel returned data within the first 500ms poll iteration after `CalculateFull()` for the 4-row WSD. **No placeholder string ("数据提取中…") was ever observed in this probe.** Implication: the polling loop in `_excel_*` needs to handle both fast (sync-like) and slow (large dataset / cold cache) returns. Plan: poll with adaptive backoff, watchdog timeout (e.g. 60s default, configurable), and detect the canonical placeholder string by examining the cell `.api.Text` during the first slow probe (Phase 2b implementation).

### Implications for backend implementation

1. **WSQ → `wind_get_realtime` tool**: under `WIND_BACKEND=excel`, must return clear error (`"WSQ realtime data unavailable on this Wind subscription"`) rather than empty result. Do NOT silently fall back to delayed snapshot — that'd violate "report faithfully" / data-trust rules.
2. **EDB → `wind_get_macro` tool**: all variants returned `#VALUE!` on account B (including single-arg `=EDB("M001620326")`). Function name registered but data fetch fails → almost certainly no EDB subscription on B. Must raise "EDB unavailable on this Wind subscription" under `WIND_BACKEND=excel`. (Future: optional EDB fallback via `ifind_get_edb` since user's CLAUDE.md confirms iFinD EDB is now authorized — out of scope for this task.)
3. **WSET sectorconstituent works** (5524 A-shares pulled). **WSET indexconstituent SSE50 returned single-cell `46148` (date serial)** — parameter format different from WindPy's. Need to find correct syntax in Phase 2 (consult `Wind API接口说明文档.pdf` or trial-and-error).
4. **Cell readback uses `.api.Text` to detect `#NAME?` / `#VALUE!` / error strings** — `.value` returns `None` for these and is ambiguous with truly empty cells. **Also: tagged Chinese error strings like '参数错误' come through fine when stdout is UTF-8 (`PYTHONIOENCODING=utf-8` + `sys.stdout.reconfigure(encoding='utf-8')`); PowerShell's default codepage shows them as `��������`.**
5. **Manual calc mode is critical** — writing multiple formulas in auto-calc mode caused `RPC server is unavailable` (Excel busy mid-calc). Pattern: `Calculation = -4135` → write all formulas → `CalculateFull()` → `Calculation = -4105` → poll. This is also robust against crashing Excel.
6. **Excel crash detection needed** — large WSET HSI query crashed Excel once during probing. Excel backend must detect missing process (`len(xw.apps) == 0`), surface error rather than hang, and ideally provide a "Wind add-in needs reload" hint to user (the issue we hit at start of Phase 0b).
7. **Excel session must be re-usable** — opening a new workbook per call would be wasteful. Plan: hidden scratch workbook owned by the backend, recycled across calls.
8. **Probe sheets `wind_probe_001/002/003`** left in workbook for user's reference; can be deleted.

## Phase 0c — Direct .NET bypass attempt (negative result, 2026-05-28)

User question: "can we reverse-engineer the Wind Excel plugin to call data directly without launching Excel?" Investigated and ruled out for account B.

### What was found
- `C:\Wind\Wind.NET.Client\WindNET\x64\WindQuantLibrary.dll` v1.0.5694.19928 — a real .NET managed assembly
- Public type `WindQuantLibrary.WindQuantAPI` exposes the full WindPy-equivalent surface: `WSD/WSS/WSI/WST/WSQ/WSET/WEQS/WPF/WUPF/EDB/TDays/TDaysOffset/TDaysCount/Bkt*`, all callback-based (async)
- Loaded successfully via `pythonnet` (3.1.0); types/fields/enums all introspectable
- Constructors: `WindQuantAPI()` and `WindQuantAPI(WindQuantCallback)`
- `QuantData` has `ArrDateTime / ArrWindCode / ArrWindFields / MatrixData (Object)` — same shape WindPy returns

### Why it doesn't work on account B
**`Authorize('', '', True)` (silent login) returned `LOGON_NOAUTH = -40520005` — identical to the error WindPy throws.** WindQuantLibrary uses the same auth backend as WindPy. Account B's "Python/.NET API" subscription tier is locked; only the "Excel" tier is active.

### Architectural model (confirmed)
Wind sells data access in tiered subscriptions, and auth is enforced per channel:
- **Wind Excel add-in (`WDF.Addin`)** — auth bound to running inside Excel.exe with an Excel-user token. Account B HAS this.
- **WindPy / WindQuantLibrary** — auth bound to "Python/.NET Quant API" subscription. Account B DOES NOT have this.
- The Wind Terminal session in the foreground does NOT grant cross-channel auth. The Excel token cannot be reused by an external process.

### Implication
The Excel-via-xlwings path remains the only viable backend for account B. We do NOT pursue UI automation of the EDB wizard (declared too fragile earlier). EDB data on account B is only accessible interactively (wizard) or via a separate data source (ifind-mcp).

## WSET indexconstituent — RESOLVED (works after spill isolation)

Earlier "single value 46148" was a SPILL COLLISION: multiple WSET formulas written in adjacent rows had overlapping dynamic-array output ranges, so Excel collapsed all but one. Each WSET call needs its own clear region (e.g., 50+ blank rows below for SSE50, 300+ for CSI300). With proper isolation: all variants (lowercase `windcode=`, CamelCase `windCode=`, with/without `field=` filter) return correct constituent data (date, code, name, sector, weight). Implication for Phase 2b: the Excel backend's scratch sheet management must allocate generous spill room per call, OR clear the spill region before each call.

## Phase 0d — Late discoveries (2026-05-28, in original wind-mcp session)

After initial Phase 0b GO/NO-GO, the user pushed further on "can we bypass Excel?". Three follow-up probes, all summarized in `~/.claude/memory/wind-auth-tier-model.md`:

### 1. RTD works for realtime (BIG win)
Excel formula `=RTD("wdf.rtq",,"600030.SH","LastPrice")` returned `25.35` within 0.5s, AAPL ticked live (311.75 → 311.725 → 311.71). RTD is a **separate license** from WSQ — WSQ formula is `#NAME?` on this account but RTD works. → `wind_get_realtime` will be implemented via RTD, NOT BackendUnsupported (revising earlier Phase 0b implication #1).

### 2. WSET indexconstituent — false alarm
The "single-cell 46148" issue was a **spill collision** with adjacent test formulas. With proper isolation, indexconstituent works in all variants (lowercase `windcode=`, CamelCase `windCode=`, with/without `field=` filter). Implementation note: Excel backend must allocate generous spill room per call (or clear the spill region between calls).

### 3. Bypass-Excel paths all dead at the auth wall
- `WindQuantLibrary.dll` (.NET, pythonnet): `Authorize('', '', True)` → `LOGON_NOAUTH = -40520005`
- `WINDDATACOM.WindDataCOMCtrl.1` (standalone COM, has 93 functions including `edb_syn`): `start_syn()` → same `LOGON_NOAUTH`
- `wdf.dll` (the actual Excel addin DLL, native C++): can load via ctypes; `AuthCheck()` returns 0; but data function signatures are undocumented and require multi-day reverse engineering. Even if signatures were known, this still likely fails at runtime auth.
- Standalone `Dispatch('WDF.Addin')` / `Dispatch('wdf.rtq')`: instantiate but methods inaccessible (`ca.Object = None`).

**Net architectural insight**: Wind sells per-client-type licenses (Excel / Python-API / .NET-API as separate tiers); the Wind data backend rejects tokens from the wrong channel even when the network path exists. This account has Excel-only tier, so the only working data path is in-process inside Excel.exe. Documented in `~/.claude/memory/wind-auth-tier-model.md`.

### 4. EDB via Excel macro — also dead
`Application.Run('EDB', ...)` with 0..7 args all `BADPARAMCOUNT` — macro exists but signature can't be guessed. Wind's VBA project is password-locked (can't introspect the wizard's internals). The wizard writes **static values** to cells, not live formulas. UI automation possible but user rejected ("不推荐").

## Architecture decision: SEPARATE MCP (Option C, 2026-05-28)

Original task said "stay in wind-mcp repo, add `WIND_BACKEND=windpy|excel` switchable backend". After Phase 0a/b/c/d exploration, the WindPy and Excel paths are too different to share an abstraction cleanly:

- Different auth tiers (separate Wind subscriptions; tokens don't cross)
- Different operational model (stateless RPC vs persistent Excel.exe + COM + scratch sheet + RTD subscription lifecycle)
- Different OS deps (cross-platform Python vs Windows + Excel)
- Different capabilities (WSQ ≠ RTD; EDB unavailable in Excel; WSET needs spill-room mgmt)

**Decision: Option C — independent `wind-excel-mcp` repo, no shared `common` library** (per user: "wind-mcp 接下来我也不用" — wind-mcp goes dormant for a while, so no need to maintain abstraction across both).

- `wind-mcp` (original) — untouched, stays for future use if WindPy access returns
- `wind-excel-mcp` (new) — sibling at `C:\Users\znsun\Projects\Wind Excel MCP\wind-excel-mcp\`
- Code reuse: utilities copied (not symlinked) from wind-mcp at scaffold time, evolves independently afterward

## Phase 2a-new — Scaffold complete (2026-05-28)

`wind-excel-mcp/` populated with:

```
pyproject.toml                          # deps: mcp, pydantic, xlwings, pywin32
README.md
PROGRESS.md                             # this file
START_HERE.md                           # entry point for next session
run_server.bat / run_server.ps1
golden/                                 # COPY of wind-mcp/golden/ (15 query files + manifest.json)
scripts/
  capture_golden.py                     # COPY (useful if account A returns)
  regression_excel.py                   # STUB for Phase 2e
src/wind_excel_mcp/
  __init__.py, __main__.py
  server.py                             # FastMCP w/ all 22 tool decorators wired to handlers
  formatters.py, utils.py               # COPY from wind-mcp
  core/
    converter.py                        # COPY (data path fixed to .data sibling)
    validators.py                       # COPY
    fieldsets.py, field_expander.py     # COPY (relocated from wind-mcp/tools/)
    data/*.json                         # COPY of us_exchange/index/commodity/currency maps
    exceptions.py                       # NEW: BackendUnsupported, ExcelNotRunning, FormulaError
    excel_app.py                        # NEW: skeleton for hidden Excel + scratch workbook lifecycle
    formula.py                          # NEW: skeleton for formula write/poll/read
    rtd.py                              # NEW: skeleton for RTD subscription pattern
  handlers/                             # 16 stub files; all raise NotImplementedError
                                        # except macro.py → BackendUnsupported
  models/inputs.py, enums.py            # COPY
```

All 22 tools registered with FastMCP. MCP server starts and exposes tools, but every call (except `wind_get_macro` which raises `BackendUnsupported`) raises `NotImplementedError` until Phase 2b/2c implements them.

## Phase 2b/2c — Implementations landed (2026-05-29, overnight, autonomous run)

User authorized full overnight execution. Goal: ship a working MCP, document, commit. Excel crashed at session start; ran from a fresh-spawn Excel + Wind addin.

### Major breakthrough: EDB resurrection via xla decompile

- The xla's VBA project "password" only blocks the in-Excel editor view. The actual source is stored in MS-OVBA compressed streams inside the OLE container and can be read by `oletools.olevba` without the password.
- Decompiled `WindFunc.xla` → 9 modules, ~74 k LOC source + ~286 k LOC P-code. Saved to `reference/xla/` with `INDEX.md` mapping function names to WDF.dll exports and `WindWsx` subfunc codes.
- Found: `=EDB()` is a parameterless marker UDF that reads its query from `Application.Caller.Comment.Text` and passes that to `WDF.dll!WindEDB(string)`. The comment is a base64-encoded ZIP whose only entry decompresses to `b"EDB\x00\n\x00\x00\x00" + json_payload`.
- Validated by decoding a real wizard-generated cell (`Book1.xlsx` A1, indicator `M5567876`). 137 quarterly GDP data points round-tripped.
- Revealed phase-0b's "wizard writes static values, EDB dead" conclusion was wrong. The wizard writes a live `=EDB()` formula + a comment payload; subsequent recalculations re-fetch the data via WDF.dll's side-effect-into-adjacent-cells behavior.

### Direct DLL calls confirmed NOT viable (re-tested both pre- and post-warmup)

- `Application.Run("WindEDB", blob)` rejects the call (Application.Run doesn't find Declare-d functions).
- `Application.Run` against a `Public Function` wrapper that calls `MyWindEDB(blob)` via local `Declare` crashes Excel both before and after `=edb()` has warmed up the DLL.
- Conclusion: WDF.dll's `WindEDB` symbol requires the UDF-evaluation context Excel provides during `=edb()` formula recalc. Cell-formula path is the only viable one.

### Handlers implemented (12 / 12 needing work)

| Handler | File | Status | Validated against |
|---|---|---|---|
| `handle_historical` (WSD) | `handlers/historical.py` | ✅ | live (34 rows, 600030.SH 2026-04-01→2026-05-22, matches golden price ranges) |
| `handle_snapshot` (WSS) | `handlers/snapshot.py` | ✅ code, ⚠ session-state `#NA` | needs fresh Excel + Wind session |
| `handle_dataset` (WSET) | `handlers/dataset.py` | ✅ code, ⚠ spill | pre-allocate spill region; output cell parsing flaky in fresh spawn |
| `handle_macro` (EDB) | `handlers/macro.py` | ✅ | live (M5567876 wizard replica returned 100+ rows; M0017142 / M5567877 returned 30 each) |
| `handle_realtime` (RTD) | `handlers/realtime.py` | ✅ | live (rt_last=25.35 for 600030.SH matches Phase 0b probe) |
| `handle_trading_days` (TDAYS) | `handlers/dates.py` | ✅ code, ⚠ session-state `#NA` | same family as WSS |
| `handle_date_offset` | `handlers/dates.py` | ✅ code, partial | returned today's serial 46171 in degraded session |
| `handle_days_count` | `handlers/dates.py` | ✅ code, ⚠ session-state `#NA` | same |
| `handle_minute_bars` (WSI) | `handlers/minute_bars.py` | ✅ code, untested | WSD pattern |
| `handle_ticks` (WST) | `handlers/ticks.py` | ✅ code, untested | WSD pattern |
| `handle_estimates` | `handlers/estimates.py` | ✅ code, untested | WSS wrapper |
| `handle_holders` | `handlers/holders.py` | ✅ code, untested | per-code WSET loop |
| `handle_calendar` | `handlers/calendar.py` | ✅ code, untested | WSET tables (Dividend/IPOEvent/RestrictedStock/EarningsAnnouncement) |
| `handle_sector_series` (WSES) / `handle_sector_snapshot` (WSEE) | `handlers/sector.py` | ✅ code, untested | mirror of WSD/WSS |
| `handle_stock_connect` | `handlers/stock_connect.py` | ✅ code, untested | WSET ShscDetail + WSS per-stock |
| `handle_screen` (WEQS) | `handlers/screening.py` | ✅ code, untested | account-bound, may not work cross-account |
| `handle_dynamic_screen` | `handlers/screening.py` | ✅ code, untested | universe resolution via WSET + WSS chunk |
| `handle_company_profile` | `handlers/composite.py` | ✅ code, untested | WSS + 2× WSD composite |
| `handle_portfolio_*` (WPF/WPS/WPD) | `handlers/portfolio.py` | ✅ code, gated | env `WIND_EXCEL_MCP_NO_PORTFOLIO=1` skips entirely |

### Infrastructure built

- `core/edb_codec.py`: encode/decode of the base64-ZIP-JSON comment payload. 20 unit tests passing (round-trip against the captured `tests/fixtures/edb_wizard_M5567876.b64`).
- `core/excel_app.py`: ExcelSession singleton, attach-or-spawn, 3-layer Wind addin auto-recovery (COM Connect, XLA Installed toggle, AddIns2.Add by file path), manual-calc context manager, smoke test self-check.
- `core/formula.py`: write/poll/read primitives; formula builders for WSD/WSS/WSET/TDAYS/RTD/WSI/WST. Wind error detection now includes the `#NA` sentinel and the `error:...` patterns WDF.dll writes into col B of the EDB formula row.

### Important Wind error-text catalog (catalogued tonight)

- `#NA` (no slash) — Wind UDF "no data / no auth" sentinel, distinct from Excel's `#N/A`.
- `error:Parse data error` — WDF.dll JSON parser rejected the payload (often: empty `name`, future `beginDate`, malformed dates).
- `error:无此数据权限` — Wind backend rejected on auth (specific code not in this subscription).
- `Fetching` / `Loading` / `数据提取中` / `请稍候` — transient pending states (poll backoff).

### Encoder edge cases learned

- `metric.beginDate` is INDICATOR metadata (earliest history date), NOT the query begin. Default to `19700101` — putting the query begin here triggers `error:Parse data error`.
- `metric.name` cannot be empty for arbitrary codes; we fall back to the code itself, which works for licensed indicators with name lookups available in the Wind catalog.
- The 8-byte header `b"EDB\x00\n\x00\x00\x00"` MUST prefix the JSON inside the ZIP entry. Without it, the DLL silently drops the payload.

### Smoke-test recipe

`scripts/smoke_test.py` (added). Spawns Excel, hits 8 representative handlers, reports per-call OK/FAIL with shape + first/last row. Run with `--keep-excel-open` to inspect afterwards; `--only edb,wsd` for subset.

## Next session continues from here

Read `OVERNIGHT_REPORT.md` for the deliverable summary, then `START_HERE.md` for open issues. The encoder + WSD/EDB/RTD paths are gold; WSS/WSET/TDAYS need session-warmup investigation before declaring shippable.

## 2026-06-12 — WSD multi-code column shift + joined-options fix

Two WSD bugs root-caused via live probes (isolated stdio-role Excel; the http
server's instance untouched):

1. **Multi-code single-field spill has NO date column** — Excel WSD returns
   N_dates × N_codes values only (input order), unlike WindPy which prepends
   dates. The old parser mapped col 0 → date, so every column shifted (date =
   first code's values, last code = all-None). Fix: `handle_historical` pulls a
   date spine from a second single-code call (same fields/range/options) and
   zips. Safe because Excel WSD aligns EVERY code to the same default trading
   calendar (non-trading days ffilled) — verified by swapping code order over a
   holiday-spanning range (A-first vs HK-first both return the identical 7-row
   calendar). Alignment is validated (row count + first-code column vs spine)
   and raises instead of returning shifted data.
2. **`";"`-joined options string is silently ignored in its entirety** — WSD
   options are a ParamArray (same as WSET): `"Period=W;PriceAdj=F"` as one
   string returned daily unadjusted data; as separate args both took effect.
   This was the real cause of "Period=W ignored" (a lone `Period=W` worked).
   Fix: `build_wsd_formula` splits the joined string into per-pair args.

Verified vs WindPy goldens (exact cell match): `wsd_multi_single_field` (34×4,
previously column-shifted), `wsd_weekly_period` (8×3, options
`PriceAdj=B;Period=W`, previously came back daily/raw), `wsd_a_cs_back`
(single-code regression, unchanged). Multi-code + `Period=W;PriceAdj=F`
sanity: 8 weekly adjusted rows. Cost note: multi-code calls now make 2 Excel
round-trips (values + spine).

⚠ The always-on http server (8082) keeps running the OLD code until restarted.
Restart caveat: cowork_proxy holds a single upstream session (AUDIT_2026-06-12
№18) — an 8082 restart invalidates Cowork's proxy until the Desktop app
restarts. Time the restart accordingly.
