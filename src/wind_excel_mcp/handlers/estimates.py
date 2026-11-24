"""wind_get_estimates handler — analyst estimates via WSS.

⚠ Subscription warning: the est_* / wrating_* field families require Wind's
analyst-estimates database license. On accounts without it, Wind returns
'无法读取数据!' regardless of options. Probed extensively 2026-05-29 on
account B: every combination of year=, tradeDate=, tradingDate= for
est_eps_fy1 / wrating_avg returned the same error, while non-estimate
fields on the same WSS call worked. Handler is correct; failure is at the
license layer.
"""
from __future__ import annotations

from ..core.converter import ensure_wind_codes
from ..core.exceptions import FormulaError, FormulaTimeout
from ..core.excel_app import get_session
from ..core.formula import build_wss_formula, evaluate_grid
from ..core.validators import validate_wind_codes
from ..models.inputs import EstimatesInput
from ..utils import default_trade_date
from .snapshot import _safe_num


def handle_estimates(params: EstimatesInput) -> list[dict]:
    raw = ensure_wind_codes(params.codes)
    if isinstance(raw, str):
        raw = [c.strip() for c in raw.split(",") if c.strip()]
    codes = validate_wind_codes(raw)
    fields = list(params.metrics)

    # Live probe findings (2026-05-29):
    #   - west_* fields work via WSS dispatcher with tradeDate=, but BREAK if
    #     year= is added to options
    #   - wrating_* fields do NOT work via WSS at all — only via direct UDF
    #     (=s_wrating_avg(code, date, period))
    # So we only default tradeDate; if caller passes wrating_* fields here,
    # they'll get '无法读取数据!' and should switch to a per-stock direct
    # UDF call (todo: add separate ratings handler).
    opts = params.options or ""
    if "tradingdate=" not in opts.lower() and "tradedate=" not in opts.lower():
        opts = (opts + ";" if opts else "") + f"tradeDate={default_trade_date(codes)}"

    # Filter out wrating_* fields — they fail WSS; warn caller.
    west_fields = [f for f in fields if not f.lower().startswith("wrating")]
    if not west_fields:
        raise FormulaError(
            "=WSS(...)",
            "All requested fields are wrating_* which don't work via WSS dispatcher. "
            "Pass west_* fields instead, or call =s_wrating_avg(code, date, period) directly."
        )

    formula = build_wss_formula(codes, west_fields, opts)
    # Update local var so the merge step below uses the filtered set
    fields = west_fields
    # H10 is the WSS anchor (see dates.py anchor partition) — A1 shares
    # calc-chain context with WSD's prior spill and hangs at 'Fetching...'.
    try:
        rows = evaluate_grid(
            formula,
            address="H10",
            n_rows=len(codes),
            n_cols=len(fields),
            timeout_s=15.0,  # A-share consensus answers in ~1s
            session=get_session(),
        )
    except FormulaTimeout:
        raise FormulaError(
            formula,
            "Wind returned no consensus data for any requested code within "
            "15s. west_* fields come back empty for HK and US codes on this "
            "account (verified 2026-11-24: 0700.HK, AAPL.O); A-share codes work.",
        )

    # One row per requested code, aligned by position; a code Wind has no
    # consensus for (HK/US) is returned with all-None fields.
    return [
        {"code": code, **{f: _safe_num(rows[i][j]) for j, f in enumerate(fields)}}
        for i, code in enumerate(codes)
    ]
