"""wind_get_historical (WSD) handler — Excel formula path.

Wind Excel `=WSD(codes, fields, begin, end, options)` returns a spill array:

  - Multi-field single-code:   N_dates × (1 + N_fields)
        col 0 = date, cols 1..N = fields in input order
  - Single-field multi-code:   N_dates × (1 + N_codes)
        col 0 = date, cols 1..N = codes in input order
  - Multi-field multi-code:    NOT SUPPORTED by Wind WSD — caller must split.

Output schema (matches wind-mcp's WindPy parser for golden parity):
  - Multi-field:  [{date, field1, field2, …}, …]
  - Multi-code:   [{date, code1, code2, …}, …]
"""
from __future__ import annotations

from datetime import date, datetime
from typing import Any

from ..core.converter import ensure_wind_codes
from ..core.excel_app import get_session
from ..core.field_expander import expand_fields
from ..core.formula import build_wsd_formula, evaluate_spill
from ..core.validators import validate_date_range, validate_wind_codes
from ..models.inputs import HistoricalInput


def _to_iso(d: Any) -> str:
    if isinstance(d, datetime):
        return d.strftime("%Y-%m-%d")
    if isinstance(d, date):
        return d.strftime("%Y-%m-%d")
    if d is None:
        return ""
    return str(d).strip()


def _coerce_codes_list(codes: str | list[str]) -> list[str]:
    raw = ensure_wind_codes(codes)
    if isinstance(raw, str):
        raw = [c.strip() for c in raw.split(",") if c.strip()]
    return validate_wind_codes(raw)


def handle_historical(params: HistoricalInput) -> list[dict]:
    validate_date_range(params.begin_date, params.end_date)
    codes = _coerce_codes_list(params.codes)
    fields = expand_fields(params.fields)

    if len(codes) > 1 and len(fields) > 1:
        raise ValueError(
            "Wind WSD does not support multi-code AND multi-field in one call. "
            f"Got {len(codes)} codes × {len(fields)} fields. "
            "Either split into per-code or per-field calls, or use wind_get_snapshot (WSS) "
            "for cross-sectional multi-code multi-field."
        )

    formula = build_wsd_formula(
        codes, fields, params.begin_date, params.end_date, params.options
    )

    sess = get_session()
    rows = evaluate_spill(
        formula,
        address="A1",
        expected_rows=8000,         # cover ~30 years of daily data + buffer
        expected_cols=max(2, max(len(fields), len(codes)) + 1),
        timeout_s=60.0,
        session=sess,
    )

    if not rows:
        return []

    # Determine column headers: if multi-code → codes, else fields
    headers = codes if len(codes) > 1 else fields

    out: list[dict] = []
    for r in rows:
        if not r or r[0] is None:
            continue
        # r[0] = date; r[1..] = values aligned to headers
        d: dict[str, Any] = {"date": _to_iso(r[0])}
        for i, h in enumerate(headers):
            val = r[i + 1] if i + 1 < len(r) else None
            d[h] = _safe_num(val)
        out.append(d)
    return out


def _safe_num(v: Any) -> Any:
    """Pass through floats/ints; NaN/inf → None; strings (e.g. Wind error tags) → None."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        try:
            import math
            if math.isnan(v) or math.isinf(v):
                return None
        except Exception:
            pass
        return v
    if isinstance(v, str):
        s = v.strip()
        if not s or s in ("None", "—", "—"):
            return None
        # Try to coerce numeric strings (some Wind outputs come as text)
        try:
            return float(s)
        except ValueError:
            return None
    return v
