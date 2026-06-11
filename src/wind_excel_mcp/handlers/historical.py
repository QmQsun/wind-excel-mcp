"""wind_get_historical (WSD) handler — Excel formula path.

Wind Excel `=WSD(codes, fields, begin, end, options…)` returns a spill array:

  - Multi-field single-code:   N_dates × (1 + N_fields)
        col 0 = date, cols 1..N = fields in input order
  - Single-field multi-code:   N_dates × N_codes — VALUES ONLY, NO date column
        (Excel quirk, differs from WindPy; verified 2026-06-12). Cols in input
        order. All codes are aligned to the same default trading calendar
        (non-trading days ffilled), regardless of exchange — so a single-code
        call over the same range/options yields the exact same row count. We
        pull the date spine from a second call on codes[0] and validate that
        its value column matches the multi-code spill's first column.
  - Multi-field multi-code:    NOT SUPPORTED by Wind WSD — caller must split.

Output schema (matches wind-mcp's WindPy parser for golden parity):
  - Multi-field:  [{date, field1, field2, …}, …]
  - Multi-code:   [{date, code1, code2, …}, …]
"""
from __future__ import annotations

import logging
from datetime import date, datetime
from typing import Any

from ..core.converter import ensure_wind_codes
from ..core.excel_app import get_session
from ..core.field_expander import expand_fields
from ..core.formula import _classify_cell_text, build_wsd_formula, evaluate_spill
from ..core.validators import validate_date_range, validate_wind_codes
from ..models.inputs import HistoricalInput

logger = logging.getLogger(__name__)

# WSD spills ascending by date, so a full read box means the MOST RECENT rows
# were clipped. ~16k rows ≈ 63 years of daily data.
_MAX_WSD_ROWS = 16000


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
        expected_rows=_MAX_WSD_ROWS,
        expected_cols=max(2, max(len(fields), len(codes)) + 1),
        timeout_s=60.0,
        session=sess,
    )

    if len(rows) >= _MAX_WSD_ROWS:
        logger.warning(
            "WSD spill filled the %d-row read box — result likely truncated "
            "(most recent dates dropped). Narrow the date range.", _MAX_WSD_ROWS
        )

    if not rows:
        return []

    if len(codes) > 1:
        return _assemble_multi_code(rows, codes, fields, params, sess)

    out: list[dict] = []
    for r in rows:
        if not r or r[0] is None:
            continue
        # r[0] = date; r[1..] = values aligned to fields
        d: dict[str, Any] = {"date": _to_iso(r[0])}
        for i, h in enumerate(fields):
            val = r[i + 1] if i + 1 < len(r) else None
            d[h] = _safe_num(val)
        out.append(d)
    return out


def _assemble_multi_code(
    rows: list[list[Any]],
    codes: list[str],
    fields: list[str],
    params: HistoricalInput,
    sess: Any,
) -> list[dict]:
    """Zip the dateless multi-code value spill with a single-code date spine.

    The spine call reuses the same fields/range/options, so Period/PriceAdj
    keep the row calendars identical. Misalignment (row-count mismatch or the
    first code's column disagreeing with the spine's values) raises instead
    of returning silently shifted data.
    """
    spine_formula = build_wsd_formula(
        codes[0], fields, params.begin_date, params.end_date, params.options
    )
    spine = evaluate_spill(
        spine_formula,
        address="A1",
        expected_rows=_MAX_WSD_ROWS,
        expected_cols=3,
        timeout_s=60.0,
        session=sess,
    )
    spine = [r for r in spine if r and r[0] is not None]

    if len(spine) != len(rows):
        raise ValueError(
            f"WSD multi-code alignment failed: value spill has {len(rows)} rows "
            f"but date spine ({codes[0]}) has {len(spine)}. Split into per-code "
            "wind_get_historical calls."
        )
    for i, (s, v) in enumerate(zip(spine, rows)):
        if not _values_match(s[1] if len(s) > 1 else None, v[0] if v else None):
            raise ValueError(
                f"WSD multi-code alignment failed: row {i + 1} first-code value "
                f"{v[0]!r} != spine value {s[1]!r} ({codes[0]}). Split into "
                "per-code wind_get_historical calls."
            )

    out: list[dict] = []
    for s, v in zip(spine, rows):
        d: dict[str, Any] = {"date": _to_iso(s[0])}
        for j, code in enumerate(codes):
            d[code] = _safe_num(v[j] if j < len(v) else None)
        out.append(d)
    return out


def _values_match(a: Any, b: Any) -> bool:
    if a is None and b is None:
        return True
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        import math
        return math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-12)
    return a == b


def _safe_num(v: Any) -> Any:
    """Pass through floats/ints; NaN/inf → None; numeric strings → float;
    Wind error/placeholder text → None; other strings pass through (WSD has
    legit text fields: trade_status, sec_name, industry_sw, …)."""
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
        if not s or s in ("None", "—", "–", "--"):
            return None
        # Try to coerce numeric strings (some Wind outputs come as text)
        try:
            return float(s)
        except ValueError:
            return s if _classify_cell_text(s) == "ready" else None
    return v
