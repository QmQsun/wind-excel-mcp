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
from ..core.formula import _classify_cell_text, build_wss_formula, evaluate_spill
from ..core.validators import validate_wind_codes
from ..models.inputs import SnapshotInput
from ..utils import default_trade_date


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
            # Per-cell Wind error text ('无法读取数据!', '无数据', …) is not
            # data; any other string is a legit field value (e.g. industry
            # classifier, trade status).
            return s if _classify_cell_text(s) == "ready" else None
    return v


def handle_snapshot(params: SnapshotInput) -> list[dict]:
    codes = _coerce_codes_list(params.codes)
    fields = expand_fields(params.fields)

    # WSS multi-field only populates ALL fields when a tradeDate is given;
    # without one Wind fills just the first field (+ a stray dup). Default to
    # the most recent trading day if the caller didn't specify one.
    # EXCEPT when priceAdj is present: Wind rejects tradeDate+priceAdj
    # together ('无法读取数据!'), so we must not inject the default — and a
    # multi-field call can't work either way, which we surface up front.
    opts = params.options or ""
    low = opts.lower()
    has_trade_date = "tradedate=" in low or "tradingdate=" in low
    has_price_adj = "priceadj=" in low
    if has_trade_date and has_price_adj:
        raise ValueError(
            "Wind WSS rejects tradeDate= and priceAdj= together "
            "('无法读取数据!'). Pass one or the other."
        )
    if not has_trade_date and not has_price_adj:
        opts = (opts + ";" if opts else "") + f"tradeDate={default_trade_date(codes)}"
    elif has_price_adj and len(fields) > 1:
        raise ValueError(
            "Wind WSS with priceAdj= cannot take a tradeDate (Wind rejects the "
            "combination), but multi-field WSS needs a tradeDate to populate "
            "all fields. Query one field per call when using priceAdj, or drop "
            "priceAdj (snapshot prices are unadjusted by definition)."
        )

    formula = build_wss_formula(codes, fields, opts)
    sess = get_session()

    # Anchor at a deep cell — A1 routinely shares calc-chain context with
    # WSD's prior spill and hangs at 'Fetching...' indefinitely. Empirically
    # H10 with a ClearAll-wiped scratch sheet evaluates within a second.
    rows = evaluate_spill(
        formula,
        address="H10",
        expected_rows=max(20, len(codes) + 5),
        expected_cols=len(fields) + 1,  # WSS spills field values only, no code col
        timeout_s=45.0,
        session=sess,
    )
    if not rows:
        return []

    # Wind Excel WSS spills a (N_codes × N_fields) grid with NO code column —
    # the row position implicitly maps to the input code order. Align by index.
    out: list[dict] = []
    for i, code in enumerate(codes):
        if i >= len(rows):
            break
        r = rows[i]
        if not r:
            continue
        d: dict[str, Any] = {"code": code}
        for j, f in enumerate(fields):
            v = r[j] if j < len(r) else None
            d[f] = _safe_num(v)
        out.append(d)
    return out
