"""wind_get_macro (EDB) handler — RESURRECTED via decompiled xla insight.

The Wind `=EDB()` Excel UDF takes zero arguments. Its parameters arrive
through the cell's COMMENT (a base64-encoded ZIP of a JSON query). When
calculated, the WDF.dll!WindEDB function fetches data from Wind's web
backend and writes results as a SIDE EFFECT into rows beneath the
calling cell:

    anchor cell   :  "Wind" placeholder
    +1 .. +5      :  metadata labels (指标名称/频率/单位/指标ID/来源)
    +6 onward     :  (date, value) data rows, descending date order

Each requested EDB code gets its own anchor cell on a separate row block
of the scratch sheet (Wind's wizard does not support multi-code in a
single payload). Final result merged into one date-indexed row schema:

    [{"date": "2026-03-31", "M001620326": 334192.9, "M0001428": ...}, ...]

Resurrected 2026-05-29 (overnight session) — see reference/xla/INDEX.md
for the reverse-engineering trail.
"""
from __future__ import annotations

import logging
from datetime import date, datetime
from typing import Any

from ..core.edb_codec import encode_edb_comment
from ..core.excel_app import get_session
from ..core.formula import evaluate_edb_spill, _serialized
from ..core.validators import validate_edb_codes, validate_date_range
from ..models.inputs import MacroInput

logger = logging.getLogger(__name__)


# Each EDB query block gets this many rows of clearance on the scratch sheet
# so spill regions never overlap. Wind historical EDB can return 1500+ rows
# for daily series; we over-allocate by 2x.
_ROWS_PER_BLOCK = 4000


def _to_iso(d: Any) -> str:
    """Coerce a Wind date cell to YYYY-MM-DD string."""
    if isinstance(d, datetime):
        return d.strftime("%Y-%m-%d")
    if isinstance(d, date):
        return d.strftime("%Y-%m-%d")
    if isinstance(d, str):
        return d.strip()
    return str(d)


def _per_code_arg(value, n: int, default=None):
    """Broadcast a scalar / list to n entries (one per code)."""
    if value is None:
        return [default] * n
    if isinstance(value, str):
        parts = [p.strip() for p in value.split(",")]
        if len(parts) == 1:
            return [parts[0]] * n
        return (parts + [default] * n)[:n]
    if isinstance(value, list):
        return (list(value) + [default] * n)[:n]
    return [value] * n


@_serialized
def handle_macro(params: MacroInput) -> list[dict]:
    # ── normalize inputs ──────────────────────────────────────────────
    codes = validate_edb_codes(params.codes)
    validate_date_range(params.begin_date, params.end_date)

    begin = params.begin_date or "-1Y"
    end = params.end_date or ""

    names = _per_code_arg(params.names, len(codes), default=None)
    units = _per_code_arg(params.units, len(codes), default="")
    freqs = _per_code_arg(params.freqs, len(codes), default=0)

    # ── drive one =edb() per code, on its own row block ────────────────
    sess = get_session()
    sess.clear_scratch()

    per_code_series: dict[str, dict[str, float]] = {}
    metadata_by_code: dict[str, dict[str, str]] = {}

    for i, code in enumerate(codes):
        row = 1 + i * _ROWS_PER_BLOCK
        anchor_addr = f"A{row}"

        begin_resolved, end_resolved = _resolve_date_macros(begin, end)

        # Wind's WDF.dll parser requires a non-empty 'name' field on the metric.
        # If the caller didn't provide one, use the code itself as a stub — this
        # is enough to clear "error:Parse data error" for licensed indicators.
        name_for_blob = names[i] or code
        unit_for_blob = units[i] or ""
        freq_for_blob = int(freqs[i] or 0)

        blob = encode_edb_comment(
            code, begin_resolved, end_resolved,
            name=name_for_blob, unit=unit_for_blob, freq=freq_for_blob,
        )

        try:
            metadata, data = evaluate_edb_spill(
                blob,
                address=anchor_addr,
                expected_rows=_ROWS_PER_BLOCK - 100,
                clear_before=False,
                session=sess,
            )
        except Exception as e:
            logger.warning("EDB %s failed: %s", code, e)
            per_code_series[code] = {}
            metadata_by_code[code] = {"error": str(e)}
            continue

        metadata_by_code[code] = metadata
        per_code_series[code] = {
            _to_iso(d): float(v) for (d, v) in data if v is not None
        }

    # ── merge per-code series by date into wind-mcp's row schema ────────
    all_dates: set[str] = set()
    for series in per_code_series.values():
        all_dates.update(series.keys())

    # Sort ascending (wind-mcp's golden has ascending dates)
    sorted_dates = sorted(all_dates)
    rows: list[dict] = []
    for d in sorted_dates:
        row_dict: dict[str, Any] = {"date": d}
        for code in codes:
            row_dict[code] = per_code_series.get(code, {}).get(d)
        rows.append(row_dict)

    return rows


# ──────────────────────────────────────────────────────────────────────────────
# Date macro resolution (subset — enough for typical EDB usage)
# ──────────────────────────────────────────────────────────────────────────────


def _resolve_date_macros(begin: str, end: str) -> tuple[str, str]:
    """Resolve Wind-style relative date macros to YYYYMMDD for the EDB encoder.

    Supports: '-NY', '-NM', '-ND' (years/months/days back from today), empty
    end-date → today. Absolute dates pass through (encoder accepts them).
    """
    from datetime import timedelta
    today = datetime.now().date()

    def resolve(s: str) -> str:
        s = s.strip()
        if not s:
            return today.strftime("%Y%m%d")
        if s[:1] in "+-":
            sign = 1 if s[0] == "+" else -1
            try:
                amount = int(s[1:-1])
                unit = s[-1].upper()
            except (ValueError, IndexError):
                return s  # pass through; encoder may reject
            if unit == "D":
                d = today + sign * timedelta(days=amount)
            elif unit == "M":
                d = _add_months(today, sign * amount)
            elif unit == "Y":
                d = _add_months(today, sign * amount * 12)
            else:
                return s
            return d.strftime("%Y%m%d")
        return s  # absolute date; encoder normalizes

    return resolve(begin), resolve(end)


def _add_months(d: date, months: int) -> date:
    """Date arithmetic that respects month-end."""
    y = d.year + (d.month - 1 + months) // 12
    m = (d.month - 1 + months) % 12 + 1
    # Clamp day for shorter months
    import calendar
    day = min(d.day, calendar.monthrange(y, m)[1])
    return date(y, m, day)
