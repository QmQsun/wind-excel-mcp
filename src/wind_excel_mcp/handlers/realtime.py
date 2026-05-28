"""wind_get_realtime handler — uses RTD (NOT WSQ — WSQ is #NAME? on this Wind tier).

Wind exposes realtime quotes in Excel via `=RTD("wdf.rtq",,code,field)`. This
is a DIFFERENT licensing channel from WSQ. RTD is what works on the
Excel-only license tier.

Field-name mapping: callers pass Wind's `rt_*` mnemonics (rt_last, rt_chg,
rt_pct_chg, rt_vol, rt_amt) which we map to RTD topic field names.
"""
from __future__ import annotations

import math
import time
from typing import Any

from ..core.converter import ensure_wind_codes
from ..core.excel_app import get_session
from ..core.field_expander import expand_fields
from ..core.formula import build_rtd_formula, write_cell
from ..core.validators import validate_wind_codes
from ..models.inputs import RealtimeInput


# Mapping from Wind `rt_*` field names → RTD topic field names.
# Wind documents two parallel naming conventions; RTD names are CamelCase.
# Extend this table as more fields are confirmed against the live feed.
RTD_FIELD_MAP: dict[str, str] = {
    "rt_last":      "LastPrice",
    "rt_close":     "LastPrice",     # alias
    "rt_open":      "Open",
    "rt_high":      "High",
    "rt_low":       "Low",
    "rt_preclose":  "PreClose",
    "rt_chg":       "Change",
    "rt_pct_chg":   "PctChange",
    "rt_vol":       "Volume",
    "rt_amt":       "Amount",
    "rt_bid1":      "Bid1",
    "rt_bid2":      "Bid2",
    "rt_bid3":      "Bid3",
    "rt_bid4":      "Bid4",
    "rt_bid5":      "Bid5",
    "rt_ask1":      "Ask1",
    "rt_ask2":      "Ask2",
    "rt_ask3":      "Ask3",
    "rt_ask4":      "Ask4",
    "rt_ask5":      "Ask5",
    "rt_bsize1":    "BidVol1",
    "rt_asize1":    "AskVol1",
}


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
        try:
            return float(s)
        except ValueError:
            return s
    return v


def handle_realtime(params: RealtimeInput) -> list[dict]:
    codes = _coerce_codes_list(params.codes)
    in_fields = expand_fields(params.fields)
    rtd_fields = [RTD_FIELD_MAP.get(f, f) for f in in_fields]

    sess = get_session()
    sht = sess.scratch
    sess.clear_scratch()

    # Build a (rows × cols) grid: one row per code, one col per field.
    # Cell address pattern: (i+1, j+1) — A1 reserved as a marker.
    with sess.manual_calc():
        for i, code in enumerate(codes):
            sht.range((i + 1, 1)).value = code  # label column
            for j, rtd_field in enumerate(rtd_fields):
                addr = sht.range((i + 1, j + 2)).address
                write_cell(sht, addr, build_rtd_formula(code, rtd_field))
        sess.calculate_full()

    # RTD ticks asynchronously; data arrives shortly after subscribe.
    time.sleep(1.5)

    out: list[dict] = []
    for i, code in enumerate(codes):
        row: dict[str, Any] = {"code": code}
        for j, in_field in enumerate(in_fields):
            v = sht.range((i + 1, j + 2)).value
            row[in_field] = _safe(v)
        out.append(row)
    return out
