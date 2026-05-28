"""wind_get_snapshot (WSS) handler — Excel formula path.

Wind Excel `=WSS(codes, fields, options)` returns a cross-sectional grid:

    N_codes × (1 + N_fields)
        col 0   = code
        cols 1+ = field values aligned to input field order

Output schema (matches wind-mcp's WindPy parser for golden parity):

    [{code, field1, field2, …}, …]
"""
from __future__ import annotations

import math
from typing import Any

from ..core.converter import ensure_wind_codes
from ..core.excel_app import get_session
from ..core.field_expander import expand_fields
from ..core.formula import build_wss_formula, evaluate_spill
from ..core.validators import validate_wind_codes
from ..models.inputs import SnapshotInput


def _coerce_codes_list(codes: str | list[str]) -> list[str]:
    raw = ensure_wind_codes(codes)
    if isinstance(raw, str):
        raw = [c.strip() for c in raw.split(",") if c.strip()]
    return validate_wind_codes(raw)


def _safe_num(v: Any) -> Any:
    if v is None:
        return None
    if isinstance(v, (int, float)):
        if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
            return None
        return v
    if isinstance(v, str):
        s = v.strip()
        if not s:
            return None
        try:
            return float(s)
        except ValueError:
            return s  # legit string field (e.g. industry classifier)
    return v


def handle_snapshot(params: SnapshotInput) -> list[dict]:
    codes = _coerce_codes_list(params.codes)
    fields = expand_fields(params.fields)

    formula = build_wss_formula(codes, fields, params.options)
    sess = get_session()

    rows = evaluate_spill(
        formula,
        address="A1",
        expected_rows=max(20, len(codes) + 5),
        expected_cols=len(fields) + 2,
        timeout_s=45.0,
        session=sess,
    )
    if not rows:
        return []

    out: list[dict] = []
    for r in rows:
        if not r or r[0] is None:
            continue
        d: dict[str, Any] = {"code": str(r[0]).strip()}
        for i, f in enumerate(fields):
            v = r[i + 1] if i + 1 < len(r) else None
            d[f] = _safe_num(v)
        out.append(d)
    return out
