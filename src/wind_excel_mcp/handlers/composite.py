"""wind_company_profile — composite (WSS + WSD x 2)."""
from __future__ import annotations

from datetime import datetime, timedelta
from typing import Any

from ..core.converter import ensure_wind_codes
from ..core.validators import validate_wind_codes
from ..models.inputs import (
    CompanyProfileInput,
    HistoricalInput,
    SnapshotInput,
)
from .historical import handle_historical
from .snapshot import handle_snapshot


# Split into resilient sub-groups so a single license-restricted field
# (e.g. industry_sw, est_*) can't fail the whole composite call. Each group
# is fetched separately; failures are caught and that group's fields
# return None in the merged result.
PROFILE_FIELD_GROUPS: list[tuple[str, str]] = [
    # (label, comma-separated fields)
    ("basic",        "sec_name,exch_eng,founddate,latestissueprice"),
    ("price",        "close,mkt_cap_ard,pe_ttm,pb_lf"),
    ("fundamentals", "roe_ttm2,profit_ttm,or_ttm,yoyprofit,yoy_or,debttoassets,dividendyield2"),
    ("industry",     "industry_sw,industry_gics"),  # often license-restricted
]


def _last_trading_day_iso() -> str:
    """Most recent weekday before today (good-enough proxy for last trade day;
    skips weekends — doesn't catch exchange holidays but rare enough to ignore
    at the company_profile level)."""
    from datetime import timedelta
    d = datetime.now().date() - timedelta(days=1)
    while d.weekday() >= 5:  # Sat=5, Sun=6
        d -= timedelta(days=1)
    return d.strftime("%Y%m%d")


def handle_company_profile(params: CompanyProfileInput) -> dict:
    raw = ensure_wind_codes(params.codes)
    if isinstance(raw, list):
        raw = raw[0] if raw else ""
    codes = validate_wind_codes([raw])
    code = codes[0]

    # Use last weekday, not today — during market hours today's fundamental
    # fields (pe_ttm/pb_lf/etc.) return '无法读取数据!' because they're not
    # finalized yet.
    last_trade_iso = _last_trading_day_iso()

    # 1) Multi-group snapshot — fetch each group independently so a single
    #    license-restricted field doesn't drop the whole call.
    snap_row: dict[str, Any] = {"code": code}
    for label, fields in PROFILE_FIELD_GROUPS:
        try:
            sub = handle_snapshot(
                SnapshotInput(
                    codes=code,
                    fields=fields,
                    options=f"tradeDate={last_trade_iso}",
                    response_format=params.response_format,
                )
            )
            if sub and isinstance(sub[0], dict):
                snap_row.update({k: v for k, v in sub[0].items() if k != "code"})
        except Exception as e:
            # Group failed — fill its fields with None to keep schema consistent
            for f in fields.split(","):
                snap_row[f.strip()] = None
            snap_row[f"_{label}_error"] = str(e)

    # 2) 30-day price history
    today = datetime.now().date()
    begin_30d = (today - timedelta(days=45)).strftime("%Y-%m-%d")
    price_30d = handle_historical(
        HistoricalInput(
            codes=code,
            fields="close,volume,pct_chg",
            begin_date=begin_30d,
            options="PriceAdj=B",
            response_format=params.response_format,
        )
    )

    # 3) 1-year price history (weekly aggregation to keep payload small)
    begin_1y = (today - timedelta(days=365)).strftime("%Y-%m-%d")
    price_1y_weekly = handle_historical(
        HistoricalInput(
            codes=code,
            fields="close",
            begin_date=begin_1y,
            options="PriceAdj=B;Period=W",
            response_format=params.response_format,
        )
    )

    return {
        "code": code,
        "snapshot": snap_row,
        "price_30d": price_30d,
        "price_1y_weekly": price_1y_weekly,
    }
