# Wind Excel per-field UDF catalog (10 000+ functions)

> Captured from `WindFunc.xla` decompile, 2026-05-29.
>
> Wind Excel's design philosophy is fundamentally different from WindPy. Instead
> of one generic `=WSD(code, field, ...)` dispatcher handling everything, the
> Excel addin ships **one named UDF per field/metric**, totalling 10 303
> Function definitions across NewFunc1/2/3.bas.

## The "generic dispatcher" tier (small)

These are the high-level dispatchers most users know:

| UDF | Role | Signature (per xla NewFunc1.bas) |
|---|---|---|
| `=WSD` | Multi-field time series | `(code, fields, begin, end, ...opts)` |
| `=WSS` | Cross-sectional multi-field snapshot | `(code, fields, ...opts)` |
| `=WSI` / `=WST` | Minute bars / ticks | `(code, fields, begin, end, ...opts)` |
| `=WSET` | Structured tables (constituents, etc.) | `(viewName, ...opts)` |
| `=EDB` | Macro indicators | `()` — params in `cell.Comment.Text` (base64-ZIP) |
| `=WEQS` | Saved screening | `(filterName, opts, opts, opts)` |
| `=TDays` / `=TDaysCount` | Calendar | `(begin, end, ...opts)` |
| `=TDaysOffset` | Calendar offset | `(refDate, ...opts)` — offset in `"Offset=N"` |
| `=WPF` / `=WPS` / `=WPD` | PMS/AMS portfolio | various; see xla |
| `=WindChart` | Embed Wind chart | `(chartType, code, begin, end, indexList, ...)` |

## The "per-field UDF" tier (huge — ~10 k functions)

The xla also exposes one named Function per metric. This lets users write
human-readable single-cell formulas like `=S_Val_PE("600030.SH","20260522")`
instead of `=WSS("600030.SH","pe_ttm","tradeDate=20260522")`. Both routes
hit WDF.dll and return the same value; the named UDFs are a UX shortcut.

### Breakdown by prefix

| Prefix | Asset class | Function count |
|---|---|---:|
| `s_*` / `S_*` | per-security (equity-centric) | **3 756** |
| `i_*` / `I_*` | per-index (aggregate at index level) | **64** |
| `b_*` / `B_*` | per-bond | 1 264 |
| `f_*` / `F_*` | per-fund | 1 792 |
| `w_*` / `W_*` | per-warrant / other | 539 |

### Important `i_*` sub-categories (index aggregates — WSES/WSEE-equivalent)

`s_*`/`i_*` follow a 3-part naming convention `<asset>_<category>_<field>`:

| Sub-category | Count | Examples | Use case |
|---|---:|---|---|
| `i_dq_*` | 16 | I_DQ_Close, I_DQ_Open, I_DQ_High, I_DQ_Low, I_DQ_Volume | Index OHLCV |
| `i_pq_*` | 15 | I_PQ_Close, I_PQ_Open, … | Index pre-adjusted OHLCV |
| `i_val_*` | 21 | i_val_mv, i_val_pe_ttm_issuer, i_val_pb_lf_issuer, **i_val_pe_ttmwgt**, i_val_pe_percentile, i_val_pe_median, i_val_pe_nonnegative | Index valuation aggregates — **the closest thing to WindPy's `w.wsee('000300.SH','pe_ttm',...)`** |
| `i_info_*` | 17 | i_info_basedate, i_info_basevalue, i_info_numberofconstituents, i_info_methodology, i_info_launchdate | Index metadata |
| `i_anal_*` | 12 | i_anal_basis, i_anal_capytm, i_anal_capduration | Index analytics |
| `i_tech_*` | 4 | i_tech_upnum, i_tech_downnum, i_tech_limitupnum, i_tech_limitdownnum | Index breadth (advances / declines) |
| `i_div_*` | 1 | i_div_compindex | Index dividend |
| `i_risk_*` | 2 | i_risk_returnyearly, i_risk_returnyearly_naturalday | Index return stats |

### Important `s_*` sub-categories (per-security; equivalent to WSS field set)

| Sub-category | Count | Notable examples |
|---|---:|---|
| `s_stmnote_*` | 928 | Financial statement footnotes (bank, insurance, etc.) |
| `s_stm07_*` | 376 | Statement extracts (post-2007 standard) |
| `s_fa_*` | 329 | Financial analysis: S_FA_EPS_basic, S_FA_ROE, S_FA_NetProfit |
| `s_info_*` | 314 | S_Info_Name, S_Info_Code, S_Info_WindCode, S_Info_Industry |
| `s_est_*` | 149 | Analyst estimates: s_est_cagr_sales, S_Est_InstNum |
| `s_west_*` | 235 | Wind Estimate System: s_west_avgbps, s_west_mediandps |
| `s_ipo_*` | 232 | IPO data: S_IPO_PE, S_IPO_Price |
| `s_esg_*` | 104 | ESG ratings: s_esg_rating, s_esg_rating_casvi |
| `s_holder_*` | 84 | Top holders |
| `s_val_*` | 87 | S_Val_PE, S_Val_PB, S_Val_PCF |
| `s_pq_*` | 74 | Pre-adjusted OHLCV |
| `s_dq_*` | 61 | Day quote: S_DQ_Close, S_DQ_Open, S_DQ_Volume |
| `s_techind_*` | 62 | Technical indicators: BBI, DDI, DMA, … |
| `s_share_*` | 97 | Share structure: S_Share_Total, S_Share_LiqA |
| `s_risk_*` | 36 | Risk stats: Beta, Stdev, Sharpe |
| `s_rating_*` | 17 | Analyst ratings, target prices |
| `s_yoy_*` | 12 | Year-on-year growth: NetProfit, Equity, EBT |

### Mapping WindPy → Wind Excel (per-field UDF lookup pattern)

| WindPy field | Wind Excel UDF | Signature |
|---|---|---|
| `w.wss('600030.SH','close')` | `=S_DQ_Close("600030.SH","tradeDate")` | `(code, date, opts)` |
| `w.wss('600030.SH','pe_ttm')` | `=S_Val_PE("600030.SH","tradeDate")` | `(code, date, opts)` |
| `w.wss('600030.SH','roe_ttm2')` | `=S_FA_ROE("600030.SH","reportPeriod")` | `(code, period, opts)` |
| `w.wsee('000300.SH','pe_ttm')` | `=i_val_pe_ttmwgt("000300.SH","tradeDate")` ✅ confirmed | `(indexCode, date, opts)` |
| `w.wses('000300.SH','pe_ttm', begin, end)` | `=WSD("000300.SH","pe_ttm",begin,end)` (WSD does accept index codes for aggregate fields) | — |
| `w.wses('a001010100','sec_close_avg',...)` | **No direct UDF** — must do constituent expansion | — |

### When to use which path

- **Single value, exploring**: per-field UDF (`=S_Val_PE(...)`) is more readable.
- **Multi-field grid for many codes**: `=WSS` saves repetition.
- **Multi-day time series**: `=WSD` (or per-field UDF wrapped in a fill-down).
- **Programmatic / Python-driven (this MCP)**: always use the dispatchers (WSD/WSS/WSET/EDB) — they're easier to build formula strings for and have predictable spill shapes.

## How to discover the right field's UDF name

In the xla:

```bash
grep -in "^Function.*<keyword>" reference/xla/NewFunc2.bas | head
```

Or in Excel: type `=S_` or `=I_` in a cell and AutoComplete shows all
matching named UDFs. The Wind Code Generator (Wind 终端 / Excel 工具栏)
also lists them grouped by field family.

## In-context for this MCP

- We use the **dispatcher tier** (WSD/WSS/WSET/EDB/RTD/...) exclusively in
  the handlers — formula strings are simpler and the schemas are uniform.
- The per-field UDFs are documented here as a **fallback diagnostic tool**:
  if a generic WSS call returns `#NA` for a field, try the dedicated UDF
  to disambiguate "field not licensed" vs "WSS dispatch quirk".
