"""tdays / tdaysoffset / tdayscount handlers — Excel formula path.

Wind Excel calendar functions:
  =TDAYS(begin, end, options)          → spill of trading dates
  =TDAYSOFFSET(offset, begin, options) → single date (offset trading days)
  =TDAYSCOUNT(begin, end, options)     → single int (count of trading days)

`options` examples:
  "Days=Trading"               (default)
  "Days=Weekdays"
  "Days=Alldays"
  "TradingCalendar=NYSE"       (override SSE default)
  "Period=W"                   (weekly endpoints)
"""
from __future__ import annotations

from datetime import date, datetime
from typing import Any

from ..core.exceptions import FormulaError
from ..core.excel_app import get_session
from ..core.formula import (
    build_tdays_formula,
    build_tdayscount_formula,
    build_tdaysoffset_formula,
    evaluate_scalar,
    evaluate_spill,
)
from ..models.inputs import DateOffsetInput, DaysCountInput, TradingDaysInput
from ..utils import excel_serial_to_date


def _to_iso(v: Any) -> str:
    # A date cell read before Wind formatted it is a bare serial (46318.0).
    v = excel_serial_to_date(v)
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    return str(v).strip() if v is not None else ""


def _build_options(params: TradingDaysInput | DateOffsetInput | DaysCountInput) -> str:
    """Compose the Wind options string from Pydantic enums."""
    parts = []
    if params.day_type.value != "Trading":
        parts.append(f"Days={params.day_type.value}")
    cal = getattr(params, "calendar", None)
    if cal is not None and cal.value != "SSE":
        parts.append(f"TradingCalendar={cal.value}")
    period = getattr(params, "period", None)
    if period is not None and period.value != "D":
        parts.append(f"Period={period.value}")
    return ";".join(parts)


def handle_trading_days(params: TradingDaysInput) -> list[str]:
    options = _build_options(params)
    formula = build_tdays_formula(params.begin_date, params.end_date, options)

    # Same anchor strategy as WSS — A1 hangs after a WSD spill nearby.
    block = evaluate_spill(
        formula,
        address="J10",
        expected_rows=20_000,
        expected_cols=2,
        timeout_s=30.0,
        session=get_session(),
    )
    if not block:
        return []
    # Wind TDAYS spills a single column of dates
    return [_to_iso(r[0]) for r in block if r and r[0] is not None]


def handle_date_offset(params: DateOffsetInput) -> str:
    options = _build_options(params)
    formula = build_tdaysoffset_formula(params.offset, params.begin_date, options)
    # Anchor at L10 — distinct from WSD (A1), WSS (H10), WSET (B5), TDAYS (J10),
    # TDAYSCOUNT (N10) so back-to-back calls don't collide on Excel's calc chain.
    val = evaluate_scalar(formula, address="L10", timeout_s=15.0, session=get_session())
    return _to_iso(val)


def handle_days_count(params: DaysCountInput) -> int:
    options = _build_options(params)
    formula = build_tdayscount_formula(params.begin_date, params.end_date, options)
    val = evaluate_scalar(formula, address="N10", timeout_s=15.0, session=get_session())
    if val is None:
        return 0
    try:
        return int(val)
    except (TypeError, ValueError):
        # Anomalous text that slipped past _classify_cell_text — surfacing it
        # beats silently reporting "0 trading days" into downstream date math.
        raise FormulaError(formula, f"TDAYSCOUNT returned non-numeric {val!r}")
