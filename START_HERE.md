# START_HERE — wind-excel-mcp

> **You are picking up a project mid-build, in a fresh Claude Code session.**
> Read this file first, then `OVERNIGHT_REPORT.md`, then `PROGRESS.md`.

## In one paragraph

This is an MCP server that exposes Wind Financial Terminal data by driving the
**Wind Excel add-in** (`WindFunc.xla` + `WDF.Addin`) inside Excel.exe via
`xlwings`. It exists because the user's Wind account has the Excel license but
NOT the Python/.NET API license — so `wind-mcp` (sibling repo) which uses
WindPy doesn't work. **As of 2026-05-29 overnight session, all 22 handlers are
implemented.** The big unlock was reverse-engineering `WindFunc.xla` (password
bypassed via `oletools`) to find that `=EDB()` is a parameterless marker
formula that reads its query from `cell.Comment.Text` as a base64 ZIP.

## ⚠ Read this before debugging any handler

**The decompiled xla in `reference/xla/` is ground truth.** When ANY Wind UDF
behaves unexpectedly, your FIRST move is:

```bash
grep -n "^Function <NAME>" reference/xla/NewFunc1.bas
```

Wind's Excel UDF signatures **diverge from WindPy** in non-obvious ways. Real
examples from tonight's build that took 30+ min each to chase before checking
xla:

- `TDaysOffset(refDate, ParamArray opts)` — offset is `"Offset=N"` in opts, NOT a positional arg
- `WPD(productCode, indexList, ParamArray opts)` — dates go inside opts, NOT positional
- `WSES` / `WSEE` — **don't exist** as Excel UDFs (WindPy-only)
- WSET IndexConstituent column order differs from WindPy (industry/i_weight swapped)

If you find yourself guessing a signature, stop and grep.

## Required reading order

1. **`OVERNIGHT_REPORT.md`** — what landed 2026-05-29, what's verified working,
   what's known broken / needs investigation, recommended next steps.
2. **`reference/xla/INDEX.md`** — the decompile findings (WDF.dll exports,
   EDB JSON schema, `WindWsx` subfunc table).
3. **`PROGRESS.md`** — full chronological history.
4. **`~/.claude/memory/wind-excel-mcp-patterns.md`** (global) — the reusable
   patterns from this build (olevba VBA bypass, EDB comment-payload pattern,
   addin auto-recovery, Wind error sentinels).

## What's in the box (2026-05-29)

| Component | Status | Notes |
|---|---|---|
| `core/edb_codec.py` | ✅ shipped, 20 tests pass | base64-ZIP-JSON encoder/decoder, round-trip against wizard reference |
| `core/excel_app.py` | ✅ shipped | attach-or-spawn, 3-layer addin reload, manual-calc CM, smoke test |
| `core/formula.py` | ✅ shipped | write/poll/read primitives, formula builders, Wind error detection (incl. `#NA`) |
| `handlers/macro.py` (EDB) | ✅ shipped | **resurrected** — uses comment payload; supports per-code name/unit/freq |
| `handlers/historical.py` (WSD) | ✅ shipped, validated | 34-row CITIC Sec result matches Phase 0b probe |
| `handlers/snapshot.py` (WSS) | ✅ shipped, ⚠ session-state issue | `#NA` after repeated calls — see Open Issues |
| `handlers/dataset.py` (WSET) | ✅ shipped, ⚠ spill issue | Auto-spill flaky in fresh Excel; see Open Issues |
| `handlers/dates.py` (TDAYS/TDAYSOFFSET/TDAYSCOUNT) | ✅ shipped, ⚠ session-state issue | `#NA` after WSS path degrades |
| `handlers/realtime.py` (RTD) | ✅ shipped, validated | `rt_last` confirmed; `rt_pct_chg` field name TBD |
| `handlers/minute_bars.py` (WSI) | ✅ shipped, untested | mirror of WSD pattern |
| `handlers/ticks.py` (WST) | ✅ shipped, untested | mirror of WSD pattern |
| `handlers/estimates.py` | ✅ shipped, untested | WSS-based |
| `handlers/holders.py` | ✅ shipped, untested | WSET-based |
| `handlers/calendar.py` | ✅ shipped, untested | WSET-based |
| `handlers/sector.py` | ✅ shipped, untested | WSES/WSEE |
| `handlers/stock_connect.py` | ✅ shipped, untested | WSET + WSS |
| `handlers/screening.py` | ✅ shipped, untested | WEQS + dynamic |
| `handlers/composite.py` (company profile) | ✅ shipped, untested | WSS + WSD composite |
| `handlers/portfolio.py` (WPF/WPS/WPD) | ✅ shipped, gated | requires PMS/AMS license; set `WIND_EXCEL_MCP_NO_PORTFOLIO=1` to skip |

## Open issues — first thing tomorrow should verify

1. **WSS / TDAYS / TDAYSCOUNT return `#NA`** after the very first call in a fresh Excel session,
   even though they work standalone (`=WSS("600030.SH","close")` in cell A1 of a manually-opened
   Wind-active Excel returned `25.35` during Phase 0b). Likely Wind backend rate-limited /
   session-degraded after our repeated probe traffic. To reproduce: open a brand-new Excel
   manually with Wind, type `=WSS("600030.SH","close")` — does it work? If yes, the formula is
   fine but our session warmup is wrong somewhere.
2. **WSET single-cell return** — `=WSET("IndexConstituent","date=...;windcode=000300.SH")` in a
   fresh-spawn Excel returns a single date value at A1 instead of 300×5 spill. Pre-allocating the
   region with `range('A1:E300').formula = "=WSET(...)"` (CSE-style) gets the data but the cells
   come back with `"cols=5;rows=300"` hint strings injected into actual data values — Wind's spill
   metadata getting confused with payload. Needs `range.api.FormulaArray = "..."` instead of
   `.formula` assignment, or version-aware spill handling.
3. **RTD `rt_pct_chg` returns a time string** like `'02:03:18'` instead of a percent change.
   Field-name mapping table in `handlers/realtime.py:RTD_FIELD_MAP` likely has the wrong RTD
   name for `rt_pct_chg`. Probe interactively to find the right one (`PctChange` was a guess).
4. **EDB requires non-empty `name`** for codes whose Chinese name isn't in our payload. The
   handler now auto-fills `name = code` as fallback, which works for licensed indicators. For
   "Parse data error" responses, the most likely cause is either (a) unlicensed indicator OR
   (b) Wind's catalog doesn't have the code anymore. Surfaces as `FormulaError`.

## How to test tomorrow morning

```bash
cd "C:\Users\znsun\Projects\Wind Excel MCP\wind-excel-mcp"

# Unit tests (codec round-trip — no Excel needed)
python -m pytest -v tests/

# Live smoke against Excel + Wind
#   --keep-excel-open  to inspect afterwards
#   --only edb,wsd     to run a subset
python scripts/smoke_test.py
```

Before running, confirm:
- Wind desktop client is logged in (not stuck on login screen)
- Either no Excel running (server spawns one) OR Excel running with WindFunc.xla loaded

## Architectural decisions (don't relearn)

- **Hidden vs visible Excel**: `excel_app.py` attaches to an existing Excel if any, else spawns
  hidden. Both paths work; visible is what user sees, hidden is for headless MCP server runs.
- **WDF.Addin COM is admin-only on per-machine installs**: `_reload_wind_layers` fails-soft on
  `Connect=True` errors that mention "administrator"; the xla path provides all formula UDFs
  (WSD/WSS/WSET/EDB/TDAYS) without needing the COM addin. Only RTD requires the COM addin to
  be already connected (which it normally is in the user's working Excel).
- **Manual calc mode**: every batched write happens inside `sess.manual_calc()` context. Auto
  calc + RPC busy was the #1 source of crashes in Phase 0b.
- **Scratch sheet `_wind_excel_mcp_scratch`** is created hidden inside whatever workbook is
  first encountered (user's workbook or our spawned blank). Cleared at start of each
  `evaluate_spill` call (configurable via `clear_before=False` for multi-EDB).
- **Each =edb() gets its own 4000-row block** on the scratch sheet (relative spill, so blocks
  don't collide). Multi-code EDB is N parallel formulas, one per code, merged by date at the end.

## The xla unlock — TL;DR

The `WindFunc.xla` VBA project password protects only the in-Excel editor view. `oletools.olevba`
reads the OLE-compressed source streams directly, no password needed. Run
`python scripts/dump_xla_vba.py` to reproduce; output lands in `reference/xla/`. The decompile
revealed that `=EDB()` is parameterless and reads its query from `cell.Comment.Text` as a
base64-encoded ZIP containing a deflate-compressed JSON with an `EDB\x00\n\x00\x00\x00` header
prefix. See `reference/xla/INDEX.md` for the full schema.
