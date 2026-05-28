"""Sector aggregate handlers — WSES (time series) + WSEE (snapshot).

UNSUPPORTED in wind-excel-mcp: confirmed empirically (2026-05-29) that
`=WSES(...)` and `=WSEE(...)` return `#NAME?` in Wind Excel — they are
WindPy-only sector functions, NOT exposed as Excel UDFs by the WindFunc.xla
add-in (verified by scanning every module of the decompiled xla; no
Function WSES / Function WSEE definition anywhere).

Workarounds for sector aggregates on the Excel-only license tier:
  - Sector constituents → use wind_get_dataset with table_name='SectorConstituent'
  - Per-stock metrics → wind_get_snapshot (WSS) on the constituents, aggregate
    client-side
  - Index-level series → wind_get_historical (WSD) on the index code
"""
from __future__ import annotations

from ..core.exceptions import BackendUnsupported
from ..models.inputs import SectorSeriesInput, SectorSnapshotInput


def handle_sector_series(params: SectorSeriesInput) -> list[dict]:
    raise BackendUnsupported(
        "WSES (sector time series) is not exposed as an Excel UDF by Wind's "
        "WindFunc.xla — only WindPy has it. Pull index/sector aggregates via "
        "wind_get_historical on the index code, or fetch constituents via "
        "wind_get_dataset(table_name='SectorConstituent') and aggregate client-side.",
        suggestion="wind_get_historical or wind_get_dataset",
    )


def handle_sector_snapshot(params: SectorSnapshotInput) -> list[dict]:
    raise BackendUnsupported(
        "WSEE (sector snapshot) is not exposed as an Excel UDF by Wind's "
        "WindFunc.xla — only WindPy has it. Use wind_get_snapshot on "
        "sector constituents and aggregate client-side.",
        suggestion="wind_get_snapshot",
    )
