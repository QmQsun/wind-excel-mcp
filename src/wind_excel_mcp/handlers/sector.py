"""Sector / index aggregate handlers — WSES (time series) + WSEE (snapshot).

UNSUPPORTED as generic dispatchers in wind-excel-mcp. Confirmed empirically
(2026-05-29) that `=WSES(...)` and `=WSEE(...)` return `#NAME?` in Wind Excel
— they are WindPy-only. xla decompile shows the Wind Excel addin chose a
totally different design for sector/index aggregates: instead of one
generic dispatcher, it ships **per-field UDFs** — ~64 `i_*` index-aggregate
functions and ~3756 `s_*` per-security functions.

How to actually pull sector/index aggregates on the Excel-only tier:

  ┌──────────────────────────────────────────────────────────────────┐
  │ User wants                          │ Path on Wind Excel         │
  ├──────────────────────────────────────────────────────────────────┤
  │ Index TIME SERIES (e.g. CSI300      │ wind_get_historical (WSD)  │
  │   PE history)                       │   with the index code      │
  │   w.wses("000300.SH","pe_ttm",…)    │ =WSD("000300.SH","pe_ttm", │
  │                                     │       begin, end, "")      │
  ├──────────────────────────────────────────────────────────────────┤
  │ Index SNAPSHOT (e.g. CSI300         │ wind_get_snapshot (WSS)    │
  │   weighted PE today)                │   with the index code      │
  │   w.wsee("000300.SH","pe_ttm",…)    │ =WSS("000300.SH","pe_ttm", │
  │                                     │       "tradeDate=…")       │
  │                                     │ or per-field UDF:          │
  │                                     │ =i_val_pe_ttmwgt(code,date)│
  ├──────────────────────────────────────────────────────────────────┤
  │ SECTOR TIME SERIES (e.g. all A      │ NO direct UDF — 3-step:    │
  │   shares avg close)                 │   1. wind_get_dataset      │
  │   w.wses("a001010100",              │      (SectorConstituent)   │
  │          "sec_close_avg",…)         │   2. wind_get_historical   │
  │                                     │      on constituents       │
  │                                     │   3. aggregate client-side │
  ├──────────────────────────────────────────────────────────────────┤
  │ SECTOR SNAPSHOT                     │ Same 3-step pattern,       │
  │   w.wsee("a001010100",…)            │ but step 2 = WSS instead.  │
  └──────────────────────────────────────────────────────────────────┘
"""
from __future__ import annotations

from ..core.exceptions import BackendUnsupported
from ..models.inputs import SectorSeriesInput, SectorSnapshotInput


_INDEX_SUFFIXES = (".SH", ".SZ", ".HI", ".CSI", ".GI", ".WI")


def _is_index_code(code: str) -> bool:
    """True if the code looks like an index (vs an a-prefixed sector code)."""
    c = code.strip().upper()
    if c.startswith("A") and c[1:].isdigit() and len(c) >= 7:
        return False  # a001010100 style sector code
    return any(c.endswith(suffix) for suffix in _INDEX_SUFFIXES)


def handle_sector_series(params: SectorSeriesInput) -> list[dict]:
    codes = params.codes if isinstance(params.codes, list) else [params.codes]
    all_index = all(_is_index_code(c) for c in codes)

    if all_index:
        raise BackendUnsupported(
            "WSES is not exposed as an Excel UDF. For INDEX time-series, "
            "call wind_get_historical (WSD) with the index code — Excel WSD "
            "accepts index codes natively for aggregate fields like pe_ttm, "
            "pb_lf, dividend_yield, etc. "
            f"Try: wind_get_historical(codes='{codes[0]}', "
            f"fields='{params.fields}', begin_date='{params.begin_date}', "
            f"end_date='{params.end_date}').",
            suggestion="wind_get_historical",
        )

    raise BackendUnsupported(
        "WSES with a sector code (e.g. 'a001010100') has no direct Excel "
        "equivalent. Three-step workaround: (1) wind_get_dataset(table_name="
        "'SectorConstituent', options='sectorid=<code>;date=<date>') to get "
        "the constituents, (2) wind_get_historical for each constituent, "
        "(3) aggregate client-side (mean / weighted / etc).",
        suggestion="wind_get_dataset + wind_get_historical + client-side aggregation",
    )


def handle_sector_snapshot(params: SectorSnapshotInput) -> list[dict]:
    codes = params.codes if isinstance(params.codes, list) else [params.codes]
    all_index = all(_is_index_code(c) for c in codes)

    if all_index:
        raise BackendUnsupported(
            "WSEE is not exposed as an Excel UDF. For INDEX snapshots, call "
            "wind_get_snapshot (WSS) with the index code — Excel WSS accepts "
            "index codes natively for aggregate fields. "
            f"Try: wind_get_snapshot(codes='{codes[0]}', "
            f"fields='{params.fields}').",
            suggestion="wind_get_snapshot",
        )

    raise BackendUnsupported(
        "WSEE with a sector code has no direct Excel equivalent. Use the "
        "(1) wind_get_dataset SectorConstituent → (2) wind_get_snapshot → "
        "(3) client-side aggregation pattern.",
        suggestion="wind_get_dataset + wind_get_snapshot + client-side aggregation",
    )
