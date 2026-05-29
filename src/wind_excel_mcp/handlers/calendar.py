"""wind_get_calendar — dividend / IPO / restricted / earnings events.

⚠ Wind Excel has NO 'calendar / event listing' WSET tables. All four
event_type values were probed against multiple plausible WSET table names
(Dividend, DividendAnnouncement, CashDividend, DividendList, IPO, IPOInfo,
IPOEvent, NewStock, Listing, RestrictedStock, ShareLift, UnlockShare) on
2026-05-29 — all return empty.

This matches Wind's overall design philosophy (cf. the 10 303 per-field UDF
catalog in reference/xla/PER_FIELD_UDFS.md): events are exposed as
**per-stock per-field UDFs**, not as market-wide event-list tables. Wind's
Code Generator confirmed this for dividend — the matching functions are
all `s_val_dividendyield*` / `s_stm07_cs*` / `fa_*` per-stock queries, none
of them WSET tables.

Practical replacement for each event_type:

  | event_type   | Wind Excel path                                          |
  |--------------|---------------------------------------------------------|
  | dividend     | wind_get_historical (WSD) with div_* fields per stock:  |
  |              |   fields='div_cash_per_share,div_ex_date,div_pay_date'  |
  | ipo          | wind_get_dataset(table='SectorConstituent') filtered by |
  |              |   listing date, or wind_get_snapshot(code, 'ipo_date')  |
  | restricted   | wind_get_snapshot(code, 's_share_restricted_lifted_*')  |
  | earnings     | wind_get_snapshot(code, 's_profitnotice_*' family) +    |
  |              |   wind_get_dataset(EarningsAnnouncement) if it works    |
"""
from __future__ import annotations

from ..core.exceptions import BackendUnsupported
from ..models.inputs import EventCalendarInput


# Per-event-type guidance for the error message
_EVENT_GUIDANCE = {
    "dividend":   (
        "Use wind_get_historical (WSD) per stock with dividend fields, e.g.: "
        "wind_get_historical(codes='600519.SH', "
        "fields='div_cash_per_share,div_ex_date,div_pay_date', "
        "begin_date='2024-01-01', end_date='2026-05-29')"
    ),
    "ipo": (
        "Wind Excel doesn't expose an 'IPO calendar' table. For listed stocks: "
        "use wind_get_snapshot(codes='600030.SH', fields='ipo_date,ipo_price'). "
        "For 'recent IPOs in this date range', no single-call Wind Excel path exists."
    ),
    "restricted": (
        "Use wind_get_snapshot or wind_get_historical with restricted-share "
        "fields per stock, e.g. 's_share_restricted_lifted_a', "
        "'s_share_restricted_lifted_b', 's_share_restricted_lifted_pct'."
    ),
    "earnings": (
        "Use wind_get_snapshot per stock with the s_profitnotice_* field family "
        "(date, abstract, style, change_ratio, etc.)."
    ),
}


def handle_calendar(params: EventCalendarInput) -> list[dict]:
    et = params.event_type.lower()
    raise BackendUnsupported(
        f"Wind Excel does NOT expose a market-wide '{et}' event-listing table. "
        f"Probed 12+ candidate WSET table names — all return empty. Wind's "
        f"design exposes these events as per-stock per-field UDFs / WSD fields, "
        f"not as a global event dataset. " + _EVENT_GUIDANCE.get(et, ""),
        suggestion=(
            "wind_get_historical" if et == "dividend"
            else "wind_get_snapshot per stock"
        ),
    )
