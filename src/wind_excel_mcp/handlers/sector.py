"""Sector aggregate handlers — WSES (time series) and WSEE (snapshot)."""
from __future__ import annotations

import math
from datetime import date, datetime
from typing import Any

from ..core.excel_app import get_session
from ..core.formula import _q, evaluate_spill
from ..core.validators import validate_sector_codes
from ..models.inputs import SectorSeriesInput, SectorSnapshotInput


def _to_iso(v: Any) -> str:
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    return str(v).strip() if v is not None else ""


def _safe(v: Any) -> Any:
    if v is None:
        return None
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return None
    return v


def _build_wses_formula(codes: list[str], field: str, begin: str, end: str, options: str) -> str:
    c = ",".join(codes)
    return f'=WSES({_q(c)},{_q(field)},{_q(begin)},{_q(end)},{_q(options)})'


def _build_wsee_formula(codes: list[str], field: str, options: str) -> str:
    c = ",".join(codes)
    return f'=WSEE({_q(c)},{_q(field)},{_q(options)})'


def handle_sector_series(params: SectorSeriesInput) -> list[dict]:
    codes = validate_sector_codes(params.codes)
    formula = _build_wses_formula(
        codes, params.fields, params.begin_date, params.end_date, params.options
    )
    rows = evaluate_spill(
        formula,
        address="A1",
        expected_rows=8000,
        expected_cols=len(codes) + 2,
        timeout_s=60.0,
        session=get_session(),
    )
    out = []
    for r in rows:
        if not r or r[0] is None:
            continue
        d: dict[str, Any] = {"date": _to_iso(r[0])}
        for i, code in enumerate(codes):
            d[code] = _safe(r[i + 1] if i + 1 < len(r) else None)
        out.append(d)
    return out


def handle_sector_snapshot(params: SectorSnapshotInput) -> list[dict]:
    codes = validate_sector_codes(params.codes)
    formula = _build_wsee_formula(codes, params.fields, params.options)
    rows = evaluate_spill(
        formula,
        address="A1",
        expected_rows=max(20, len(codes) + 5),
        expected_cols=3,
        timeout_s=45.0,
        session=get_session(),
    )
    out = []
    for r in rows:
        if not r or r[0] is None:
            continue
        out.append({"code": str(r[0]).strip(), params.fields: _safe(r[1] if len(r) > 1 else None)})
    return out
