"""wind_get_ticks (WST) handler — Excel formula path."""
from __future__ import annotations

import math
from datetime import date, datetime
from typing import Any

from ..core.converter import ensure_wind_codes
from ..core.excel_app import get_session
from ..core.field_expander import expand_fields
from ..core.formula import build_wst_formula, evaluate_spill
from ..core.validators import validate_wind_codes
from ..models.inputs import TicksInput


def _to_iso_datetime(v: Any) -> str:
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    return str(v).strip() if v is not None else ""


def _safe(v: Any) -> Any:
    if v is None:
        return None
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return None
    return v


def handle_ticks(params: TicksInput) -> list[dict]:
    codes_raw = ensure_wind_codes(params.codes)
    if isinstance(codes_raw, str):
        codes_raw = [c.strip() for c in codes_raw.split(",") if c.strip()]
    codes = validate_wind_codes(codes_raw)
    if len(codes) > 1:
        raise ValueError("WST supports a single code per call; got multiple.")
    code = codes[0]

    fields = expand_fields(params.fields)
    formula = build_wst_formula(
        code, fields, params.begin_time, params.end_time, params.options
    )
    rows = evaluate_spill(
        formula,
        address="A1",
        expected_rows=200_000,
        expected_cols=len(fields) + 2,
        # 30s cap. Two ways a WST request hangs at 'Fetching...' forever
        # (probed live 2026-05-29):
        #   1. begin/end on a PAST date — Wind tick retention is the CURRENT
        #      trading day only; any prior date never resolves.
        #   2. certain field COMBINATIONS (e.g. last,volume,amt together) hang
        #      even though each field works alone — a Wind backend quirk.
        # Capping prevents one bad WST request from poisoning the session.
        timeout_s=30.0,
        session=get_session(),
    )
    out: list[dict] = []
    for r in rows:
        if not r or r[0] is None:
            continue
        d: dict[str, Any] = {"datetime": _to_iso_datetime(r[0])}
        for i, f in enumerate(fields):
            v = r[i + 1] if i + 1 < len(r) else None
            d[f] = _safe(v)
        out.append(d)
    return out
