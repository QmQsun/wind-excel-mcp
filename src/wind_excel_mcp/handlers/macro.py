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
import time
from datetime import date, datetime
from typing import Any

from ..core.edb_codec import _yyyymmdd, encode_edb_comment
from ..core.exceptions import FormulaError
from ..core.excel_app import get_session
from ..core.formula import evaluate_edb_spill, _serialized
from ..formatters import format_response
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


# Wind's reply when the account-wide EDB usage quota is exhausted. The quota
# is shared by every session and the user's own terminal, and once hit it
# blocks ALL codes for a day or more (2026-09-26: ~2,400 probes -> 2 days).
_QUOTA_MARK = "使用量已超限"

# A bare "Error!" in the formula cell: the Excel instance itself is broken.
_INSTANCE_BROKEN = "Error!"


# Wind writes an =edb() result relative to the cell that asked for it, even
# after that cell was cleared. Rotating the anchor column per evaluation keeps
# a late write from an earlier query out of the region the next one reads.
_ANCHOR_COLS = ("A", "E", "I", "M", "Q", "U", "Y", "AC")
_anchor_seq = 0


def _next_anchor() -> str:
    global _anchor_seq
    _anchor_seq += 1
    return _ANCHOR_COLS[_anchor_seq % len(_ANCHOR_COLS)] + "1"


def _classify_error(msg: str) -> str:
    if _QUOTA_MARK in msg:
        return "quota"
    if "无此数据权限" in msg or "无权限" in msg:
        # Wind gives this same text for codes that do not exist.
        return "no_permission"
    if "Parse data error" in msg:
        return "parse_error"
    if "not the requested" in msg:
        return "stale_result"
    if _INSTANCE_BROKEN in msg:
        return "excel_error"
    return "error"


def _fetch_one(blob: str, code: str, sess):
    """One =edb() evaluation with the two recoverable failures retried.

    - 'Parse data error' is transient (identical blob fails, then succeeds
      seconds later; verified 2026-06-12): retry up to 2x.
    - A bare 'Error!' in the formula cell with nothing beside it means the
      Excel instance itself is broken (same codes work in a fresh instance;
      seen 2026-10-15): rebuild the session once and retry.
    Returns (metadata, data, session) — the session may have been replaced.
    """
    rebuilt = False
    attempt = 0
    while True:
        attempt += 1
        try:
            metadata, data = evaluate_edb_spill(
                blob,
                address=_next_anchor(),
                expected_rows=_MAX_EDB_ROWS,
                clear_before=True,
                session=sess,
                expected_id=code,
            )
            return metadata, data, sess
        except Exception as e:
            msg = str(e)
            if ("Parse data error" in msg or "not the requested" in msg) and attempt < 3:
                logger.warning("EDB %s attempt %d hit a transient error — "
                               "retrying", code, attempt)
                time.sleep(1.0)
                continue
            if _INSTANCE_BROKEN in msg and not rebuilt:
                logger.warning("EDB %s: formula cell shows 'Error!' — "
                               "rebuilding the Excel session", code)
                rebuilt = True
                sess.shutdown()
                sess = get_session()
                continue
            raise


@_serialized
def handle_macro(params: MacroInput) -> dict:
    """Fetch EDB series. Returns {"data": rows, "codes": per-code report}.

    "data" is the date-indexed table (one column per code). "codes" says, for
    EVERY requested code, whether it worked and what Wind called it — a failed
    code used to be an all-null column with nothing to tell it from "no data".
    """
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
    report: dict[str, dict[str, Any]] = {}
    quota_hit = False

    for i, code in enumerate(codes):
        info: dict[str, Any] = {
            "status": "ok", "name": None, "unit": None, "source": None,
            "rows": 0, "first_date": None, "last_date": None, "error": None,
        }
        report[code] = info
        per_code_series[code] = {}

        if quota_hit:
            # Every further =edb() would be refused and may extend the block.
            info["status"] = "skipped"
            info["error"] = "not requested: EDB usage quota hit earlier in this call"
            continue

        try:
            # Without a caller-supplied name, let Wind resolve the catalog
            # name itself (rtName). Some indicators (M5567876, M0017142)
            # answer 'Parse data error' to a name=code stub otherwise, and
            # this also returns the real 指标名称 instead of echoing ours.
            blob = encode_edb_comment(
                code, begin_resolved, end_resolved,
                name=names[i] or code, unit=units[i] or "",
                freq=int(freqs[i] or 0), rt_name=not names[i],
            )
            metadata, data, sess = _fetch_one(blob, code, sess)
        except Exception as e:
            msg = str(e)
            info["status"] = _classify_error(msg)
            info["error"] = msg
            logger.warning("EDB %s failed (%s): %s", code, info["status"], msg)
            if info["status"] == "quota":
                quota_hit = True
            continue

        logger.info("EDB %s metadata: %s", code, metadata)
        name = metadata.get("指标名称") or None
        info["name"] = None if name == code else name
        info["unit"] = metadata.get("单位") or None
        info["source"] = metadata.get("来源") or None

        if len(data) >= _MAX_EDB_ROWS - 1 - 5:  # box full ⇒ likely clipped
            info["error"] = f"series may be truncated at {_MAX_EDB_ROWS} rows"
            logger.warning("EDB %s spill filled the %d-row read box", code, _MAX_EDB_ROWS)

        series: dict[str, float] = {}
        for (d, v) in data:
            if v is None:
                continue
            try:
                series[_to_iso(d)] = float(v)
            except (TypeError, ValueError):
                logger.warning("EDB %s: non-numeric value %r at %r skipped",
                               code, v, d)
        if not series:
            # Wind answered without an error but with no observations at all.
            info["status"] = "empty"
            info["error"] = "Wind returned no observations for this code"
            continue

        # Wind ignores obsFrom/obsTo and returns the full history, so the
        # requested window is enforced here.
        in_window = {
            d: v for d, v in series.items()
            if (not begin_iso or d >= begin_iso) and (not end_iso or d <= end_iso)
        }
        per_code_series[code] = in_window
        info["rows"] = len(in_window)
        if in_window:
            info["first_date"], info["last_date"] = min(in_window), max(in_window)
        else:
            info["error"] = (
                f"no observations in the requested window; series spans "
                f"{min(series)} to {max(series)}"
            )

    # Nothing usable at all → raise, with the per-code reasons.
    if all(r["status"] != "ok" for r in report.values()):
        detail = "; ".join(f"{c}: [{r['status']}] {r['error']}" for c, r in report.items())
        hint = (
            " QUOTA: the account-wide EDB usage limit is exhausted; it is shared "
            "with the Wind terminal and other sessions and resets on Wind's side "
            "(took ~2 days on 2026-09-26). Stop sending EDB requests."
            if quota_hit else
            " Note Wind reports a code that does not exist as '无此数据权限' too."
        )
        raise FormulaError("=edb()", f"no EDB code returned data — {detail}.{hint}")

    # ── merge per-code series by date (ascending) ───────────────────────
    all_dates: set[str] = set()
    for series in per_code_series.values():
        all_dates.update(series)
    rows = [
        {"date": d, **{c: per_code_series[c].get(d) for c in codes}}
        for d in sorted(all_dates)
    ]
    return {"data": rows, "codes": report}


def format_macro_result(result: dict, fmt: str) -> str:
    """JSON: the result dict as is. Markdown: data table + per-code report."""
    if fmt == "json":
        return format_response(result, "json")
    report_rows = [
        {
            "code": code, "status": r["status"], "name": r["name"],
            "unit": r["unit"], "source": r["source"], "rows": r["rows"],
            "range": f"{r['first_date']} ~ {r['last_date']}" if r["first_date"] else None,
            "note": r["error"],
        }
        for code, r in result["codes"].items()
    ]
    return (
        format_response(result["data"], fmt)
        + "\n\n"
        + format_response(report_rows, fmt)
    )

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
