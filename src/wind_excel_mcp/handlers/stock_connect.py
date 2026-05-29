"""wind_get_stock_connect — Northbound/Southbound holdings.

Wind Excel exposes Stock Connect data via direct per-stock UDFs, NOT via
the WSS `share_hk_hold` field name (verified 2026-05-29: that field hangs
at 'Fetching...' or returns '无法读取数据' on this Excel tier).

Confirmed working UDFs (from xla NewFunc2.bas + live probe):
  =hks_share_HK(code, tradeDate)    — total HK Connect southbound (港股通)
  =hks_share_HKSH(code, tradeDate)  — Shanghai-Connect southbound
  =hks_share_HKSZ(code, tradeDate)  — Shenzhen-Connect southbound

These return shares held by mainland investors in HK stocks
(e.g. 0700.HK at 2026-05-22 -> 167 272 124 shares).

For an A-share + Northbound view (HK money in A-shares), the per-field
UDF lookup is different and NOT directly available as a simple call.
This handler currently surfaces the southbound (HK-stocks) path.
"""
from __future__ import annotations

import math
from datetime import date, datetime
from typing import Any

from ..core.converter import ensure_wind_codes
from ..core.excel_app import get_session
from ..core.formula import _q, evaluate_scalar
from ..core.validators import validate_wind_codes
from ..models.inputs import StockConnectInput


def _safe(v: Any) -> Any:
    if v is None:
        return None
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return None
    return v


def _to_yyyymmdd(d: str) -> str:
    return d.replace("-", "").strip() if d else ""


def _coerce_codes_list(codes):
    raw = ensure_wind_codes(codes)
    if isinstance(raw, str):
        raw = [c.strip() for c in raw.split(",") if c.strip()]
    return validate_wind_codes(raw)


def handle_stock_connect(params: StockConnectInput) -> list[dict]:
    if not params.codes:
        raise ValueError(
            "wind_get_stock_connect requires 'codes' (one or more wind codes). "
            "Wind Excel has no market-aggregate Stock Connect view via a single "
            "UDF call — query per stock and aggregate client-side."
        )

    codes = _coerce_codes_list(params.codes)

    # Extract tradeDate from options or default to last weekday
    opts = params.options or ""
    trade_date = ""
    for kv in opts.split(";"):
        if "=" in kv:
            k, _, v = kv.partition("=")
            if k.strip().lower() in ("tradedate", "tradingdate"):
                trade_date = v.strip()
    if not trade_date:
        from datetime import timedelta
        d = datetime.now().date() - timedelta(days=1)
        while d.weekday() >= 5:
            d -= timedelta(days=1)
        trade_date = d.strftime("%Y%m%d")
    trade_date = _to_yyyymmdd(trade_date)

    sess = get_session()
    out: list[dict] = []
    for code in codes:
        row: dict[str, Any] = {"code": code, "trade_date": trade_date}
        # Total HK Connect southbound holding (shares)
        try:
            row["hks_share_hk"] = _safe(evaluate_scalar(
                f'=hks_share_HK({_q(code)},{_q(trade_date)})',
                address="A1", timeout_s=15.0, session=sess,
            ))
        except Exception as e:
            row["hks_share_hk"] = None
            row["_error_hk"] = str(e)
        try:
            row["hks_share_hksh"] = _safe(evaluate_scalar(
                f'=hks_share_HKSH({_q(code)},{_q(trade_date)})',
                address="C1", timeout_s=15.0, session=sess,
            ))
        except Exception as e:
            row["hks_share_hksh"] = None
        try:
            row["hks_share_hksz"] = _safe(evaluate_scalar(
                f'=hks_share_HKSZ({_q(code)},{_q(trade_date)})',
                address="E1", timeout_s=15.0, session=sess,
            ))
        except Exception as e:
            row["hks_share_hksz"] = None
        out.append(row)
    return out
