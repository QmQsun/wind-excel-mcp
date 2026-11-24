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

from ..core.edb_codec import _yyyymmdd, encode_edb_comment
from ..core.exceptions import FormulaError
from ..core.excel_app import get_session
from ..core.formula import evaluate_edb_spill, _serialized
from ..core.validators import validate_edb_codes, validate_date_range
from ..models.inputs import MacroInput

logger = logging.getLogger(__name__)


# Read box per =edb() spill. Each code now gets the WHOLE scratch sheet
# (cleared between codes), so this only needs to exceed the longest single
# series Wind can return — ~16k rows ≈ 63 years of daily data. Wind ignores
# obsFrom and returns full history, so daily series can be long.
_MAX_EDB_ROWS = 16000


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

    # Resolve once up front — raises a clear ValueError for macros we can't
    # resolve, BEFORE any Excel work. Normalized to YYYYMMDD for the encoder
    # and YYYY-MM-DD for the client-side trim below.
    begin_resolved, end_resolved = _resolve_date_macros(begin, end)
    begin_ymd = _yyyymmdd(begin_resolved) if begin_resolved else ""
    end_ymd = _yyyymmdd(end_resolved) if end_resolved else ""
    begin_iso = f"{begin_ymd[:4]}-{begin_ymd[4:6]}-{begin_ymd[6:]}" if begin_ymd else ""
    end_iso = f"{end_ymd[:4]}-{end_ymd[4:6]}-{end_ymd[6:]}" if end_ymd else ""

    # ── drive one =edb() per code; clear the scratch between codes ──────
    # Each code anchors at A1 on a freshly cleared sheet: a shared sheet with
    # fixed row blocks let a long spill overflow into the next code's block
    # and contaminate its series (leftover rows below the next, shorter spill
    # were read as data — read_spill_region stops only at an empty row).
    sess = get_session()

    per_code_series: dict[str, dict[str, float]] = {}
    metadata_by_code: dict[str, dict[str, str]] = {}

    for i, code in enumerate(codes):
        # Wind's WDF.dll parser requires a non-empty 'name' field on the metric.
        # If the caller didn't provide one, use the code itself as a stub — this
        # is enough to clear "error:Parse data error" for licensed indicators.
        name_for_blob = names[i] or code
        unit_for_blob = units[i] or ""
        freq_for_blob = int(freqs[i] or 0)

        try:
            blob = encode_edb_comment(
                code, begin_resolved, end_resolved,
                name=name_for_blob, unit=unit_for_blob, freq=freq_for_blob,
            )
            # WDF.dll's 'error:Parse data error' is TRANSIENT: live sequences
            # on 2026-06-12 showed the identical blob failing once and then
            # succeeding seconds later (and vice versa). Retry up to 2x.
            for attempt in (1, 2, 3):
                try:
                    metadata, data = evaluate_edb_spill(
                        blob,
                        address="A1",
                        expected_rows=_MAX_EDB_ROWS,
                        clear_before=True,
                        session=sess,
                    )
                    break
                except Exception as e:
                    if attempt < 3 and "Parse data error" in str(e):
                        logger.warning(
                            "EDB %s attempt %d hit transient parse error — "
                            "retrying", code, attempt,
                        )
                        import time
                        time.sleep(1.0)
                        continue
                    raise
        except Exception as e:
            logger.warning("EDB %s failed: %s", code, e)
            per_code_series[code] = {}
            metadata_by_code[code] = {"error": str(e)}
            continue

        if len(data) >= _MAX_EDB_ROWS - 1 - 5:  # box full ⇒ likely clipped
            logger.warning(
                "EDB %s spill filled the %d-row read box — series may be "
                "truncated.", code, _MAX_EDB_ROWS
            )

        series: dict[str, float] = {}
        for (d, v) in data:
            if v is None:
                continue
            try:
                series[_to_iso(d)] = float(v)
            except (TypeError, ValueError):
                logger.warning("EDB %s: non-numeric value %r at %r skipped",
                               code, v, d)
        logger.info("EDB %s metadata: %s", code, metadata)
        metadata_by_code[code] = metadata
        per_code_series[code] = series

    # Every code failed → surface it. Returning [] looks like "no data in
    # the window" while the real cause (often Wind's 'error:Parse data
    # error') stays buried in server logs. Verified live 2026-06-12: some
    # indicators (e.g. M5567876) REQUIRE the catalog name/freq metadata —
    # the name=code stub is not always enough.
    errors = {c: metadata_by_code.get(c, {}).get("error") for c in codes}
    if codes and all(errors.values()):
        detail = "; ".join(f"{c}: {e}" for c, e in errors.items())
        raise FormulaError(
            "=edb()",
            f"all requested EDB codes failed — {detail}. If the error is "
            "'Parse data error', pass the indicator's catalog metadata: "
            "names= (Chinese catalog name, e.g. '中国:GDP:现价:当季值') and "
            "freqs= (5=quarterly, 4=monthly, 3=weekly, 2=daily).",
        )

    # ── merge per-code series by date into wind-mcp's row schema ────────
    all_dates: set[str] = set()
    for series in per_code_series.values():
        all_dates.update(series.keys())

    # Sort ascending (wind-mcp's golden has ascending dates) and trim to the
    # requested window — Wind's EDB writer ignores obsFrom/obsTo and returns
    # the full history, so the window must be enforced client-side.
    sorted_dates = sorted(all_dates)
    rows: list[dict] = []
    for d in sorted_dates:
        if begin_iso and d < begin_iso:
            continue
        if end_iso and d > end_iso:
            continue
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

    The =EDB() comment payload only takes absolute dates, so every macro the
    validator admits must be resolved HERE (WSD/TDays pass macros through to
    Wind natively; EDB cannot). Supported:

      numeric:  -ND/-NW/-NM/-NQ/-NS/-NY (calendar), -NTD (trading days,
                approximated as ceil(N*7/5)+3 calendar days)
      special:  ED (the end date), LYR (Dec 31 last year), MRQ (most recent
                completed quarter end)
      absolute: YYYYMMDD / YYYY-MM-DD pass through

    Anything else raises ValueError up front — better than the encoder dying
    later with an opaque "cannot parse date".
    """
    from datetime import timedelta
    # EDB observations are China-stamped; resolve "today" on the Shanghai
    # clock. A machine clock behind Shanghai (e.g. SF) would otherwise set
    # the empty-end bound to yesterday-in-China and the new client-side
    # trim would silently drop the newest observation.
    try:
        from zoneinfo import ZoneInfo
        today = datetime.now(ZoneInfo("Asia/Shanghai")).date()
    except Exception:
        today = datetime.now().date()

    def unsupported(s: str) -> ValueError:
        return ValueError(
            f"Unsupported date macro for wind_get_macro: {s!r}. "
            "Use -ND/-NW/-NM/-NQ/-NS/-NY/-NTD, ED/LYR/MRQ, or an absolute date."
        )

    def resolve(s: str, ref_end: str | None = None) -> str:
        s = s.strip()
        if not s:
            return today.strftime("%Y%m%d")
        upper = s.upper()
        if upper == "ED":
            return ref_end or today.strftime("%Y%m%d")
        if upper == "LYR":
            return date(today.year - 1, 12, 31).strftime("%Y%m%d")
        if upper == "MRQ":
            quarters = [
                date(today.year, 3, 31), date(today.year, 6, 30),
                date(today.year, 9, 30), date(today.year, 12, 31),
                date(today.year - 1, 12, 31),
            ]
            return max(q for q in quarters if q < today).strftime("%Y%m%d")
        if s[:1] in "+-":
            sign = 1 if s[0] == "+" else -1
            body = s[1:].upper()
            unit = "TD" if body.endswith("TD") else body[-1:]
            try:
                amount = int(body[: -len(unit)])
            except ValueError:
                raise unsupported(s)
            if unit == "D":
                d = today + sign * timedelta(days=amount)
            elif unit == "TD":  # trading days ≈ calendar days * 7/5 + buffer
                d = today + sign * timedelta(days=-(-amount * 7 // 5) + 3)
            elif unit == "W":
                d = today + sign * timedelta(weeks=amount)
            elif unit == "M":
                d = _add_months(today, sign * amount)
            elif unit == "Q":
                d = _add_months(today, sign * amount * 3)
            elif unit == "S":  # semester (half-year)
                d = _add_months(today, sign * amount * 6)
            elif unit == "Y":
                d = _add_months(today, sign * amount * 12)
            else:
                raise unsupported(s)
            return d.strftime("%Y%m%d")
        import re
        if re.fullmatch(r"\d{4}[-/]?\d{1,2}[-/]?\d{1,2}", s):
            return s  # absolute date; encoder normalizes
        raise unsupported(s)  # incl. report-period macros (LQ1) + macro arithmetic (ED-10D)

    end_resolved = resolve(end)
    return resolve(begin, ref_end=end_resolved), end_resolved


def _add_months(d: date, months: int) -> date:
    """Date arithmetic that respects month-end."""
    y = d.year + (d.month - 1 + months) // 12
    m = (d.month - 1 + months) % 12 + 1
    # Clamp day for shorter months
    import calendar
    day = min(d.day, calendar.monthrange(y, m)[1])
    return date(y, m, day)
