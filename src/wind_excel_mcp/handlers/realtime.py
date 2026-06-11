"""wind_get_realtime handler — uses RTD (NOT WSQ — WSQ is #NAME? on this Wind tier).

Wind exposes realtime quotes in Excel via `=RTD("wdf.rtq",,code,field)`. RTD is
a different licensing channel from WSQ; it's what works on the Excel-only tier.

Field-name vocabulary confirmed by 2026-05-29 live probe against 600030.SH:

  Working (return numeric values):
    LastPrice, Open, High, Low, PreClose, Change, Volume, Amount

  NOT working (return a clock string like '06:10:40' = update timestamp):
    Bid* / Ask* / BidVol* / AskVol* (level-2 data not in this RTD license)
    PctChange / Change% / etc.  (no percent-change field — must compute)
    Settle / PreSettle, OpenInterest, TickTime, Status, etc.

So for `rt_pct_chg` we compute it client-side as
`100 * (LastPrice - PreClose) / PreClose`.
"""
from __future__ import annotations

import math
import time
from typing import Any

from ..core.converter import ensure_wind_codes
from ..core.excel_app import get_session
from ..core.field_expander import expand_fields
from ..core.formula import build_rtd_formula, write_cell, _serialized
from ..core.validators import validate_wind_codes
from ..models.inputs import RealtimeInput


# Wind `rt_*` mnemonic → confirmed RTD topic field name.
# None means "no native RTD field" — compute or report unavailable.
RTD_FIELD_MAP: dict[str, str | None] = {
    "rt_last":      "LastPrice",
    "rt_close":     "LastPrice",   # alias
    "rt_open":      "Open",
    "rt_high":      "High",
    "rt_low":       "Low",
    "rt_preclose":  "PreClose",
    "rt_chg":       "Change",
    "rt_vol":       "Volume",
    "rt_amt":       "Amount",
    # Computed client-side from LastPrice + PreClose:
    "rt_pct_chg":   None,
    # Not in this RTD license:
    "rt_bid1":      None,  "rt_bid2": None, "rt_bid3": None, "rt_bid4": None, "rt_bid5": None,
    "rt_ask1":      None,  "rt_ask2": None, "rt_ask3": None, "rt_ask4": None, "rt_ask5": None,
    "rt_bsize1":    None,
    "rt_asize1":    None,
}


# Fields we must subscribe to in order to compute the derived ones.
# E.g. rt_pct_chg needs both rt_last and rt_preclose.
DERIVED_DEPS: dict[str, tuple[str, ...]] = {
    "rt_pct_chg": ("rt_last", "rt_preclose"),
}


# Accept natural field names (clients/models often pass `last`, `LastPrice`,
# `close`, `high`, … instead of the `rt_*` mnemonics) → canonical rt_* key.
_FIELD_ALIASES: dict[str, str] = {
    "last": "rt_last", "lastprice": "rt_last", "price": "rt_last", "close": "rt_last",
    "open": "rt_open", "high": "rt_high", "low": "rt_low",
    "preclose": "rt_preclose", "pre_close": "rt_preclose", "prevclose": "rt_preclose",
    "chg": "rt_chg", "change": "rt_chg",
    "vol": "rt_vol", "volume": "rt_vol",
    "amt": "rt_amt", "amount": "rt_amt",
    "pct_chg": "rt_pct_chg", "pctchg": "rt_pct_chg", "pctchange": "rt_pct_chg",
    "changeratio": "rt_pct_chg", "change_pct": "rt_pct_chg", "pchg": "rt_pct_chg",
}


def _canon_field(f: str) -> str:
    """Map an input field name to the canonical rt_* key (alias-tolerant).
    Unknown names pass through unchanged (still resolve to None as before)."""
    k = f.strip().lower()
    if k in RTD_FIELD_MAP:
        return k
    return _FIELD_ALIASES.get(k, f)


def _coerce_codes_list(codes: str | list[str]) -> list[str]:
    raw = ensure_wind_codes(codes)
    if isinstance(raw, str):
        raw = [c.strip() for c in raw.split(",") if c.strip()]
    return validate_wind_codes(raw)


def _safe(v: Any) -> Any:
    if v is None:
        return None
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return None
    if isinstance(v, str):
        s = v.strip()
        if not s:
            return None
        # RTD returns clock-time strings ('HH:MM:SS') for fields it doesn't
        # support — treat as None.
        if len(s) == 8 and s.count(":") == 2:
            return None
        try:
            return float(s)
        except ValueError:
            return s
    return v


@_serialized
def handle_realtime(params: RealtimeInput) -> list[dict]:
    codes = _coerce_codes_list(params.codes)
    in_fields = expand_fields(params.fields)
    canon = {f: _canon_field(f) for f in in_fields}  # original name -> rt_* key

    # Resolve which RTD topics we actually need to subscribe to.
    # For derived fields, include all dependencies in the subscription set.
    needed_rtd_fields: list[str] = []  # in order, deduped
    seen: set[str] = set()
    for f in in_fields:
        cf = canon[f]
        if cf in DERIVED_DEPS:
            for dep in DERIVED_DEPS[cf]:
                tgt = RTD_FIELD_MAP.get(dep)
                if tgt and tgt not in seen:
                    seen.add(tgt)
                    needed_rtd_fields.append(tgt)
        else:
            tgt = RTD_FIELD_MAP.get(cf, cf)  # unknown → pass through, user gets None
            if tgt and tgt not in seen:
                seen.add(tgt)
                needed_rtd_fields.append(tgt)

    sess = get_session()
    sht = sess.scratch
    sess.clear_scratch()

    # Grid: row i = code i, col 1 = code label, cols 2.. = RTD field values
    with sess.manual_calc():
        for i, code in enumerate(codes):
            sht.range((i + 1, 1)).value = code
            for j, rtd_field in enumerate(needed_rtd_fields):
                addr = sht.range((i + 1, j + 2)).address
                write_cell(sht, addr, build_rtd_formula(code, rtd_field))
        sess.calculate_full()

    # RTD subscriptions take ~0.5-1.5s to first tick. Poll adaptively and
    # return as soon as data has arrived, instead of a fixed 1.5s wait.
    def _read_grid() -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        for i, code in enumerate(codes):
            row: dict[str, Any] = {"code": code}
            for j, rtd_field in enumerate(needed_rtd_fields):
                row[rtd_field] = _safe(sht.range((i + 1, j + 2)).value)
            rows.append(row)
        return rows

    def _live(rows: list[dict[str, Any]]) -> bool:
        # Subscription is live once every code has at least one non-zero numeric
        # field (while subscribing, RTD cells read empty / 0).
        return all(
            any(isinstance(v, (int, float)) and v != 0
                for k, v in r.items() if k != "code")
            for r in rows
        )

    def _full(rows: list[dict[str, Any]]) -> bool:
        # Every subscribed field has ticked (non-zero number) for every code.
        return all(
            all(isinstance(r.get(f), (int, float)) and r.get(f) != 0
                for f in needed_rtd_fields)
            for r in rows
        )

    raw = _read_grid()
    if needed_rtd_fields:
        hard_deadline = time.monotonic() + 3.0   # absolute ceiling
        settle_deadline = None                   # grace window once live
        while time.monotonic() < hard_deadline:
            raw = _read_grid()
            if _live(raw):
                if _full(raw):
                    break  # all fields in — return immediately
                # Some field still lagging (e.g. PreClose for derived pct_chg);
                # give it a short grace, then return with what's there.
                if settle_deadline is None:
                    settle_deadline = time.monotonic() + 0.5
                elif time.monotonic() >= settle_deadline:
                    break
            time.sleep(0.1)

    # A subscription that NEVER ticked still reads 0 / empty after the
    # deadline (bad or unentitled code) — and a 0.0 "price" would flow
    # downstream as a real quote. A real security can't have a zero price,
    # so when the subscribed set includes at least one price field and a
    # code's EVERY subscribed field is still 0/None, null that code's row.
    # (Skip the check when only legitimately-zeroable fields like Change /
    # Volume were subscribed — a flat stock would be indistinguishable.)
    _PRICE_FIELDS = {"LastPrice", "PreClose", "Open", "High", "Low"}
    if any(f in _PRICE_FIELDS for f in needed_rtd_fields):
        for rr in raw:
            vals = [rr.get(f) for f in needed_rtd_fields]
            if vals and all(
                v is None or (isinstance(v, (int, float)) and v == 0)
                for v in vals
            ):
                for f in needed_rtd_fields:
                    rr[f] = None

    # Project requested fields back, computing derived ones
    out: list[dict] = []
    for i, code in enumerate(codes):
        rr = raw[i]
        row: dict[str, Any] = {"code": code}
        for f in in_fields:
            cf = canon[f]
            if cf == "rt_pct_chg":
                last = rr.get("LastPrice")
                prev = rr.get("PreClose")
                if isinstance(last, (int, float)) and isinstance(prev, (int, float)) and prev:
                    row[f] = 100.0 * (last - prev) / prev
                else:
                    row[f] = None
            else:
                tgt = RTD_FIELD_MAP.get(cf)
                if tgt is None:
                    # Unsupported on this RTD tier / unknown field
                    row[f] = None
                else:
                    row[f] = rr.get(tgt)
        out.append(row)
    return out
