"""wind_get_estimates handler — analyst estimates via WSS."""
from __future__ import annotations

from datetime import datetime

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

    # est_* fields require year= and/or tradingDate= options or Wind returns
    # '无法读取数据!'. Default to current fiscal year + most recent trade date
    # if caller didn't specify.
    opts = params.options or ""
    if "year=" not in opts.lower():
        opts = (opts + ";" if opts else "") + f"year={datetime.now().year}"
    if "tradingdate=" not in opts.lower() and "tradedate=" not in opts.lower():
        opts += f";tradingDate={datetime.now().strftime('%Y%m%d')}"

    formula = build_wss_formula(codes, fields, opts)
    rows = evaluate_spill(
        formula,
        address="A1",
        expected_rows=max(20, len(codes) + 5),
        expected_cols=len(fields) + 2,
        timeout_s=45.0,
        session=get_session(),
    )

    # WSS spills (N_codes × N_fields) with no code column — align by index
    out = []
    for i, code in enumerate(codes):
        if i >= len(rows):
            break
        r = rows[i]
        if not r:
            continue
        d = {"code": code}
        for j, f in enumerate(fields):
            d[f] = _safe_num(r[j] if j < len(r) else None)
        out.append(d)
    return out
