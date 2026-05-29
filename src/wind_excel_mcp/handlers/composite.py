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


# Compact field set for company profile snapshot
PROFILE_SNAP_FIELDS = (
    "sec_name,industry_sw,exch_eng,founddate,latestissueprice,"
    "close,mkt_cap_ard,pe_ttm,pb_lf,roe_ttm2,profit_ttm,or_ttm,"
    "yoyprofit,yoy_or,debttoassets,dividendyield2"
)


def handle_company_profile(params: CompanyProfileInput) -> dict:
    raw = ensure_wind_codes(params.codes)
    if isinstance(raw, list):
        raw = raw[0] if raw else ""
    codes = validate_wind_codes([raw])
    code = codes[0]

    # 1) Cross-sectional snapshot — needs explicit tradeDate or Wind returns
    # '无法读取数据!' for many fundamental fields under real-time mode.
    today = datetime.now().date()
    snap = handle_snapshot(
        SnapshotInput(
            codes=code,
            fields=PROFILE_SNAP_FIELDS,
            options=f"tradeDate={today.strftime('%Y%m%d')}",
            response_format=params.response_format,
        )
    )
    snap_row = snap[0] if snap else {"code": code}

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
