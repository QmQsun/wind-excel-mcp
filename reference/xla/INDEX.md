# WindFunc.xla — Decompile Findings

> Reverse-engineered 2026-05-29 overnight. The xla's VBA project password was
> bypassed via `oletools.olevba` (which reads OLE streams directly — the
> "password" only protects the in-Excel VBA editor view, not the source).
> Wind customer service had explicitly authorized this for the project owner
> as part of debugging EDB access.

## Files

| File | Type | Lines | Size | Notes |
|---|---|---:|---:|---|
| `ThisWorkbook.cls` | Class | 82 | 2 KB | `Workbook_Open` / `App_WorkbookOpen` events |
| `Sheet1.cls` `Sheet2.cls` `Sheet3.cls` | Class | 8 each | — | empty |
| `CWchartExec.cls` | Class | 587 | 24 KB | chart execution wrapper |
| `NewFunc1.bas` | Module | 2,390 | 89 KB | DLL `Declare` block + dispatcher UDFs (WSD/WSS/WSET/EDB/WindChart/HisQuote/...) |
| `NewFunc2.bas` | Module | 65,359 | 3.6 MB | bulk wrapper UDFs (~9 k functions) |
| `NewFunc3.bas` | Module | 5,896 | 333 KB | overflow + specialized wrappers |
| `VBA_P-code.txt.bas` | (P-code) | 286,320 | 7 MB | olevba's bytecode disassembly (debug aid) |

Total: ~74 k LOC of real source, ~286 k LOC of P-code.

## WDF.dll exports (NewFunc1.bas:1–141)

All UDFs in this xla are thin wrappers around DLL functions in
`C:\Wind\Wind.NET.Client\WindNET\x64\WDF.dll`. The Declare block enumerates the
full surface:

| DLL function | Signature | Used by |
|---|---|---|
| `WindFunc` | `(FuncCode, ParamCount, XY, Param1..Param11) As Variant` | generic single-value dispatcher |
| `WindFunc2` | same shape | variant 2 |
| `WindFuncWithItem` | same shape | with item dimension |
| `WindFuncItemDist` | same shape | item-distributed |
| `WindBCHZFunc` | `(Param1..Param5)` | (specialized) |
| `SafeWindCode` | `(code, CodeType)` | code normalization |
| `WindHisQuote` | `(param)` | WSD multi-value |
| `TD_` | `(DealDate As Date)` | trading day lookup |
| `BatchWindFuncsAPI` | `(AFuncDatas)` | batched call |
| **`WindEDB`** | **`(data As String) As Variant`** | **EDB — sole entry** |
| `WindWsd` | `(param)` | WSD multi-value |
| `WindWSI` | `(CodeType)` | minute bars |
| `WindWST` | `(CodeType)` | tick |
| `WindWsx` | `(Subfunc As Long, param)` | sub-function dispatcher (see Subfunc table below) |
| `WindWfr` | `(param)` | financial report |
| `To_TradeCodeAPI` | `(ShortName)` | name→trade code |
| `To_WindCodeAPI` | `(ShortName)` | name→WindCode |
| `To_WindCodeOMKTAPI` | `(ShortName, Market)` | name+market→WindCode |
| `IsAStock` `IsIndStock` `IsAorIndexStock` `IsHKStock` | `(CodeType)` | classification |
| `RemoveTabChar` | `(str)` | utility |
| `WDFTMProcedure_` | `()` | (internal lifecycle) |

The DLL also exports `WebEdbWindEDB` (real implementation of EDB) and a
`WebEdbOnBeginShutdown` lifecycle hook — exposed in the crash dump when we
attempted to call `WindEDB` from outside `=EDB()` cell-formula context.

## `WindWsx` Subfunc table (decoded from .bas)

```
Subfunc=3   WSD          (multi-value historical)
Subfunc=19  WPD          (portfolio time series)
Subfunc=20  WPS          (portfolio snapshot)
Subfunc=22  WindChart
…           (others observable in NewFunc1/2.bas — extract on demand)
```

## EDB — the crown jewel

The user-facing `=EDB()` UDF (NewFunc1.bas:497) is parameterless and reads
its parameters from `cell.Comment.Text`:

```vba
Function EDB()
    Dim cell As Range
    Set cell = Application.Caller
On Error GoTo Handler
    Dim str As String
    str = cell.Comment.Text         ' <- side-channel parameter delivery
    EDB = WindEDB(str)              ' <- DLL call with the comment as a String
    Exit Function
Handler:
    EDB = WindEDB("")
End Function
```

### EDB comment payload format

The `cell.Comment.Text` value is a **base64-encoded ZIP container** whose
single entry (filename `"0"`) is the deflate-compressed JSON of the query.
Decoded structure (validated against a wizard-generated cell for `M5567876`):

```json
{
  "exportConfig":      { "blankTo":1, "blankValue":"0", "defaultLanguage":"cn",
                          "displayMode":"dmIndication", "infoKeepUpdate":0,
                          "isAsc":false, "isHideBlank":true, "useLunar":false },
  "exportTitleOption": { "selectedTitleKeyList":["restoreName","freq","unit","code","source"],
                          "description":true, "frequency":true, "identifier":true,
                          "source":true, "units":true,
                          /* a dozen false-by-default flags omitted here */ },
  "metric": [{
    "code":      "M5567876",                              // EDB ID (required)
    "name":      "中国:GDP:现价:当季值",                    // optional metadata
    "unit":      "亿元",                                   // optional metadata
    "freq":      5,                                       // frequency code
    "beginDate": "19920331",                              // history horizon (metadata)
    "key":       "c424c367-2598-4e8d-b1f2-8bd2766a9dbe",  // UUID (treat as per-call unique)
    "_dataDigits":2, "expanded":false, "extractTag":true, "groupTag":false,
    "parentId":0, "restore":false, "rtName":false, "changeRecord":[]
  }],
  "refreshType": 0,
  "timeFrameSetting": {
    "obsFrom":     "20240529",       // YYYYMMDD start
    "obsTo":       "20260529",       // YYYYMMDD end
    "lastObs":     24,               // last-N-observations cap
    "lastType":    "ltObservations", // ltObservations | ltAllObservations | …
    "periodType":  "ptFullPeriod",
    "checkValid":  false
  }
}
```

### How the spill works

When Excel evaluates `=EDB()`:
1. VBA reads the cell's comment payload.
2. `WDF.dll!WindEDB(payload)` makes a Web call to Wind's EDB backend.
3. The DLL writes **into the calling cell's row block** as a side effect:
   - row 0 (the formula cell): `"Wind"` placeholder string
   - rows 1..5: 2-column metadata (指标名称 / 频率 / 单位 / 指标ID / 来源)
   - rows 6..N: time series data (col A = date, col B = value)
4. The cell where `=EDB()` lives stays a formula; the surrounding rows are
   **static** until the next recalc fires `=EDB()` again.

This **must** happen inside `=EDB()` UDF context. Calling `WindEDB(payload)`
directly via VBA `Declare` (or `Application.Run` against a wrapper that
calls it) **crashes Excel** — the DLL relies on `Application.Caller`-bound
state that only the formula-eval pump sets up. (Validated twice 2026-05-29.)

### Implementation contract for `core.edb_codec` + `handlers.macro`

1. `encode_edb_comment(code, begin, end, freq=0, name="", unit="")` returns the
   base64 string. The blob is structured exactly as Wind's wizard produces it
   so the DLL accepts it.
2. The handler writes `=edb()` to a scratch cell, calls `cell.api.AddComment`
   with the encoded string, runs `CalculateFull`, sleeps for the EDB network
   round-trip (1-3 s typical), then reads the spilled region relative to the
   caller cell:
   - skip 1 placeholder row
   - skip 5 metadata rows
   - read N data rows × 2 cols until first empty row
3. Multi-code EDB = N separate `=edb()` cells, each on its own row block with
   ≥ generous clearance. Spill is **relative to caller**, not absolute, so
   multiple queries can coexist on one sheet.

## Reproduction

```bash
pip install oletools
python scripts/dump_xla_vba.py
```

By default reads `C:\Wind\…\WindFunc.xla` and writes here.
