"""wind_get_estimates handler — analyst estimates via WSS."""
from __future__ import annotations

from ..core.converter import ensure_wind_codes
from ..core.excel_app import get_session
from ..core.formula import build_wss_formula, evaluate_spill
from ..core.validators import validate_wind_codes
from ..models.inputs import EstimatesInput
from .snapshot import _safe_num


def handle_estimates(params: EstimatesInput) -> list[dict]:
    raw = ensure_wind_codes(params.codes)
    if isinstance(raw, str):
        raw = [c.strip() for c in raw.split(",") if c.strip()]
    codes = validate_wind_codes(raw)
    fields = list(params.metrics)

    formula = build_wss_formula(codes, fields, params.options)
    rows = evaluate_spill(
        formula,
        address="A1",
        expected_rows=max(20, len(codes) + 5),
        expected_cols=len(fields) + 2,
        timeout_s=45.0,
        session=get_session(),
    )

    out = []
    for r in rows:
        if not r or r[0] is None:
            continue
        d = {"code": str(r[0]).strip()}
        for i, f in enumerate(fields):
            d[f] = _safe_num(r[i + 1] if i + 1 < len(r) else None)
        out.append(d)
    return out
