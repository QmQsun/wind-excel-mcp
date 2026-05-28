"""wind_get_stock_connect handler — Northbound/Southbound flows."""
from __future__ import annotations

from ..core.excel_app import get_session
from ..core.formula import build_wset_formula, build_wss_formula, evaluate_spill
from ..core.converter import ensure_wind_codes
from ..core.validators import validate_wind_codes
from ..models.inputs import StockConnectInput
from .dataset import _looks_like_header_row, _safe, _to_iso


def _coerce_codes_list(codes):
    raw = ensure_wind_codes(codes)
    if isinstance(raw, str):
        raw = [c.strip() for c in raw.split(",") if c.strip()]
    return validate_wind_codes(raw)


def handle_stock_connect(params: StockConnectInput) -> list[dict]:
    sess = get_session()

    if params.codes:
        codes = _coerce_codes_list(params.codes)
        fields = "share_hk_hold,ratio_hk_hold,share_hk_hold_chg_1d,share_hk_hold_chg_5d"
        formula = build_wss_formula(codes, fields, params.options)
        rows = evaluate_spill(
            formula,
            address="A1",
            expected_rows=max(20, len(codes) + 5),
            expected_cols=6,
            timeout_s=45.0,
            session=sess,
        )
        headers = ["code", "share_hk_hold", "ratio_hk_hold",
                   "share_hk_hold_chg_1d", "share_hk_hold_chg_5d"]
        out = []
        for r in rows:
            if not r or r[0] is None:
                continue
            d = {h: (str(r[i]).strip() if i == 0 else _safe(r[i] if i < len(r) else None))
                 for i, h in enumerate(headers)}
            out.append(d)
        return out

    # Aggregate northbound via WSET 'ShscDetail'
    formula = build_wset_formula("ShscDetail", params.options)
    block = evaluate_spill(
        formula,
        address="A1",
        expected_rows=5000,
        expected_cols=15,
        timeout_s=60.0,
        session=sess,
    )
    if not block:
        return []
    if _looks_like_header_row(block[0]):
        headers = [str(h).strip() if h else f"col{i}" for i, h in enumerate(block[0])]
        body = block[1:]
    else:
        headers = [f"col{i}" for i in range(len(block[0]))]
        body = block
    out = []
    for r in body:
        if not r:
            continue
        d = {}
        for i, h in enumerate(headers):
            v = r[i] if i < len(r) else None
            v = _to_iso(v) if "date" in h.lower() else _safe(v)
            d[h] = v
        out.append(d)
    return out
