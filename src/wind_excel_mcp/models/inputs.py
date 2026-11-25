"""
Pydantic input models for all Wind MCP tools.

Every tool has a corresponding input model that validates parameters
and provides clear descriptions for the MCP tool schema.
"""

from pydantic import BaseModel, ConfigDict, Field, model_validator
from .enums import ResponseFormat, Periodicity, BarInterval, DayType, TradingCalendar


# Callers reach for start_date/start_time by habit; the fields are begin_*.
_ALIASES = {"start_date": "begin_date", "start_time": "begin_time"}


class _Input(BaseModel):
    """Base for all tool inputs.

    Unknown parameters are rejected. They used to be dropped silently, so a
    call with `start_date=` ran on the default window and returned the wrong
    range with no error.
    """

    model_config = ConfigDict(extra="forbid")

    @model_validator(mode="before")
    @classmethod
    def _accept_start_aliases(cls, data):
        if isinstance(data, dict):
            for alias, name in _ALIASES.items():
                if alias in data and name in cls.model_fields:
                    if name in data:
                        raise ValueError(f"Pass either {name} or {alias}, not both.")
                    data = {**data, name: data[alias]}
                    del data[alias]
        return data


class SnapshotInput(_Input):
    """Input for wind_get_snapshot (WSS)."""

    codes: str | list[str] = Field(
        ...,
        description="Security codes. e.g. '600030.SH' or ['600030.SH','000001.SZ']. Also accepts Bloomberg format like 'AAPL US Equity'.",
    )
    fields: str | list[str] = Field(
        ...,
        description="Wind field names or FieldSet shortcuts. e.g. 'close,pe_ttm' or ['PRICE','VALUATION'] or 'close,MOMENTUM'",
    )
    options: str = Field(
        default="",
        description=(
            "Optional Wind parameters. e.g. 'tradeDate=20250101' or "
            "'priceAdj=F' — NOT both: Wind rejects tradeDate+priceAdj "
            "together, and priceAdj limits the call to a single field."
        ),
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class HistoricalInput(_Input):
    """Input for wind_get_historical (WSD)."""

    codes: str | list[str] = Field(
        ...,
        description="Security codes. Supports multi-code single-field OR single-code multi-field.",
    )
    fields: str | list[str] = Field(
        ..., description="Field names or FieldSet shortcuts."
    )
    begin_date: str = Field(
        ...,
        description="Start date. Supports: '2024-01-01', '20240101', '-5D', '-1M', 'LYR', etc.",
    )
    end_date: str = Field(
        default="", description="End date. Empty string = today. Supports date macros."
    )
    options: str = Field(
        default="", description="e.g. 'Period=W;PriceAdj=F;Fill=Previous'"
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)

    @model_validator(mode="after")
    def check_date_range(self):
        from ..core.validators import validate_date_range
        validate_date_range(self.begin_date, self.end_date)
        return self


class MinuteBarsInput(_Input):
    """Input for wind_get_minute_bars (WSI)."""

    codes: str | list[str] = Field(..., description="Security codes.")
    fields: str | list[str] = Field(
        default="open,high,low,close,volume",
        description="Field names for minute bars.",
    )
    begin_time: str = Field(
        ..., description="Start datetime. e.g. '2025-03-01 09:30:00'"
    )
    end_time: str = Field(default="", description="End datetime. Empty = now.")
    options: str = Field(
        default="", description="e.g. 'BarSize=5' for 5-min bars. Default is 1-min."
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class TicksInput(_Input):
    """Input for wind_get_ticks (WST)."""

    codes: str = Field(..., description="Single security code. e.g. '600030.SH'")
    fields: str | list[str] = Field(
        default="last,volume,amt", description="Tick data fields."
    )
    begin_time: str = Field(..., description="Start datetime.")
    end_time: str = Field(default="", description="End datetime.")
    options: str = Field(default="")
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class RealtimeInput(_Input):
    """Input for wind_get_realtime (WSQ)."""

    codes: str | list[str] = Field(..., description="Security codes.")
    fields: str | list[str] = Field(
        default="rt_last,rt_chg,rt_pct_chg,rt_vol,rt_amt",
        description="Realtime field names. Wind RT fields start with 'rt_'.",
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class DatasetInput(_Input):
    """Input for wind_get_dataset (WSET)."""

    table_name: str = Field(
        ...,
        description=(
            "WSET report name. Common values: "
            "'SectorConstituent' (板块成分), 'IndexConstituent' (指数成分+权重), "
            "'StockConnect' (沪深港通), 'MarginTrade' (融资融券), "
            "'BlockTrade' (大宗交易), 'RestrictedStock' (限售解禁), "
            "'IPOEvent' (IPO), 'FundPortfolio' (基金持仓)"
        ),
    )
    options: str = Field(
        default="",
        description=(
            "Report parameters. e.g. "
            "'date=2025-03-31;sectorId=a001010100' or "
            "'date=2025-03-31;windcode=000300.SH'"
        ),
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class MacroInput(_Input):
    """Input for wind_get_macro (EDB)."""

    codes: str | list[str] = Field(
        ...,
        description=(
            "Wind EDB indicator IDs: one letter + 7 digits, as in the 指标ID column of the Wind terminal EDB. e.g. "
            "'M5567877' (China CPI YoY), 'S0031550' (BDI). "
            "Use Wind terminal's EDB browser or code generator to find codes."
        ),
    )
    begin_date: str = Field(
        default="-1Y",
        description=(
            "Start date. Absolute (YYYYMMDD / YYYY-MM-DD) or macros "
            "-ND/-NW/-NM/-NQ/-NS/-NY/-NTD, ED/LYR/MRQ."
        ),
    )
    end_date: str = Field(default="", description="End date. Empty = today.")
    options: str = Field(default="")
    names: str | list[str] | None = Field(
        default=None,
        description=(
            "Optional. Leave unset: Wind then resolves each indicator's catalog "
            "name itself and returns it in the per-code report. Pass names (one "
            "per code) only to force specific labels."
        ),
    )
    units: str | list[str] | None = Field(
        default=None,
        description="Optional unit string(s) (e.g. '亿元', '%'); same indexing as names.",
    )
    freqs: int | list[int] | None = Field(
        default=None,
        description=(
            "Optional, rarely needed. Wind frequency code(s) per code as written by "
            "the terminal's own export: 1=daily, 3=weekly, 4=monthly, 5=quarterly."
        ),
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class SectorSeriesInput(_Input):
    """Input for wind_get_sector_series (WSES)."""

    codes: str | list[str] = Field(
        ..., description="Sector codes. e.g. 'a001010100' (全部A股)"
    )
    fields: str = Field(..., description="Single field only. e.g. 'sec_close_avg'")
    begin_date: str = Field(default="-1M")
    end_date: str = Field(default="")
    options: str = Field(default="")
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)

    @model_validator(mode="after")
    def check_constraints(self):
        from ..core.validators import validate_single_field, validate_date_range
        self.fields = validate_single_field(self.fields, "WSES")
        validate_date_range(self.begin_date, self.end_date)
        return self


class SectorSnapshotInput(_Input):
    """Input for wind_get_sector_snapshot (WSEE)."""

    codes: str | list[str] = Field(..., description="Sector codes.")
    fields: str = Field(..., description="Single field only.")
    options: str = Field(default="")
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)

    @model_validator(mode="after")
    def check_single_field(self):
        from ..core.validators import validate_single_field
        self.fields = validate_single_field(self.fields, "WSEE")
        return self


class ScreenInput(_Input):
    """Input for wind_run_screen (WEQS)."""

    filter_name: str = Field(
        ..., description="Name of saved screening scheme in Wind terminal."
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class DynamicScreenInput(_Input):
    """Input for wind_dynamic_screen (WSS+WSET composite)."""

    universe: str = Field(
        ...,
        description=(
            "Universe source. Formats: "
            "'index:000300.SH' (沪深300成分), "
            "'index:000905.SH' (中证500), "
            "'sector:a001010100' (全部A股), "
            "'codes:600030.SH,000001.SZ,...' (custom list)"
        ),
    )
    fields: list[str] = Field(
        ...,
        description=(
            "Fields or FieldSet shortcuts. e.g. ['PRICE','VALUATION','pe_ttm','roe_ttm2']. "
            "FieldSet names are expanded automatically."
        ),
    )
    filters: list[dict] | None = Field(
        default=None,
        description=(
            "Filter conditions. Each dict: {'field': str, 'op': str, 'value': any}. "
            "Operators: gt, gte, lt, lte, eq, neq, between, in. "
            "Example: [{'field':'pe_ttm','op':'between','value':[5,30]}, "
            "{'field':'roe_ttm2','op':'gt','value':15}]"
        ),
    )
    rank_by: str | None = Field(default=None, description="Field to rank by.")
    rank_descending: bool = Field(
        default=True, description="Rank descending (True) or ascending (False)."
    )
    top_n: int | None = Field(
        default=None, ge=1, description="Return only top N results after ranking."
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)

    @model_validator(mode="after")
    def check_universe(self):
        from ..core.validators import validate_universe_format
        validate_universe_format(self.universe)
        return self


class EstimatesInput(_Input):
    """Input for wind_get_estimates."""

    codes: str | list[str] = Field(..., description="Security codes.")
    metrics: list[str] = Field(
        default=[
            # west_* (Wind Estimate System) — Excel field family. NOT 'est_*'.
            # Per-field verification 2026-06-12 (live):
            #   ✅ west_eps_fy1 / fy2 / fy3, west_netprofit_fy1
            #   ❌ west_eps_chg_1w / 1m / 3m — worked 2026-05-29, now return
            #      '无法读取数据' (Wind-side change); excluded from the default
            #      because ONE failing field fails the whole WSS call. Pass
            #      them explicitly to retry.
            #   ❌ west_roe_fy1 (excluded — Wind says '无法读取数据')
            # wrating_* fields don't work via WSS; use direct UDF
            # =s_wrating_avg(code,date,period) for those.
            "west_eps_fy1", "west_eps_fy2", "west_eps_fy3",
            "west_netprofit_fy1",
        ],
        description=(
            "Estimate field names. Wind Excel uses 'west_*' (WIND Estimate System), "
            "NOT 'est_*' (which is WindPy-only)."
        ),
    )
    options: str = Field(default="")
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class HoldersInput(_Input):
    """Input for wind_get_holders."""

    codes: str | list[str] = Field(..., description="Security codes.")
    holder_type: str = Field(
        default="top10_holder",
        description="Type: 'top10_holder', 'top10_tradable_holder', 'fund_holder', 'institutional'",
    )
    options: str = Field(default="")
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class StockConnectInput(_Input):
    """Input for wind_get_stock_connect."""

    codes: str | list[str] | None = Field(
        default=None, description="Security codes. None = full northbound summary."
    )
    begin_date: str = Field(
        default="",
        description=(
            "Holdings date (single-date snapshot), absolute YYYYMMDD / "
            "YYYY-MM-DD. Omit for the last completed trading day."
        ),
    )
    end_date: str = Field(
        default="",
        description="Not supported — this tool is a single-date snapshot.",
    )
    options: str = Field(default="")
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class EventCalendarInput(_Input):
    """Input for wind_get_calendar."""

    event_type: str = Field(
        ...,
        description=(
            "Event type: 'dividend' (分红派息), 'ipo' (新股), "
            "'restricted' (限售解禁), 'earnings' (业绩预告/快报)"
        ),
    )
    begin_date: str = Field(default="", description="Start date.")
    end_date: str = Field(default="", description="End date.")
    options: str = Field(default="")
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class TradingDaysInput(_Input):
    """Input for wind_get_trading_days (tdays)."""

    begin_date: str = Field(..., description="Start date. Supports date macros.")
    end_date: str = Field(default="", description="End date.")
    day_type: DayType = Field(default=DayType.TRADING)
    period: Periodicity = Field(default=Periodicity.DAILY)
    calendar: TradingCalendar = Field(default=TradingCalendar.SSE)
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class DateOffsetInput(_Input):
    """Input for wind_get_date_offset (tdaysoffset)."""

    offset: int = Field(..., description="Offset value. >0 forward, <0 backward.")
    begin_date: str = Field(default="", description="Reference date. Empty = today.")
    day_type: DayType = Field(default=DayType.TRADING)
    period: Periodicity = Field(default=Periodicity.DAILY)
    calendar: TradingCalendar = Field(default=TradingCalendar.SSE)
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class DaysCountInput(_Input):
    """Input for wind_get_days_count (tdayscount)."""

    begin_date: str = Field(..., description="Start date.")
    end_date: str = Field(default="", description="End date.")
    day_type: DayType = Field(default=DayType.TRADING)
    calendar: TradingCalendar = Field(default=TradingCalendar.SSE)
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


# === Composite Tools ===

class CompanyProfileInput(_Input):
    """Input for wind_company_profile."""

    codes: str = Field(
        ...,
        description="Single security code. e.g. '600030.SH' or 'AAPL US Equity'.",
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.JSON)


# === Portfolio Tools ===

class PortfolioReportInput(_Input):
    """Input for wind_portfolio_report (WPF)."""

    product_name: str = Field(
        ..., description="Portfolio/product name in Wind PMS/AMS."
    )
    table_name: str = Field(
        ...,
        description=(
            "Report table name. Common values: "
            "'Performance' (业绩报表), 'MarketPerformance' (市场表现), "
            "'Attribution' (归因分析), 'RiskAnalysis' (风险分析)"
        ),
    )
    options: str = Field(
        default="",
        description=(
            "Report options. e.g. 'view=AMS;Owner=frank;startDate=2024-01-01;endDate=2025-01-01;Currency=CNY'. "
            "view: AMS or PMS. Owner: portfolio owner."
        ),
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class PortfolioSnapshotInput(_Input):
    """Input for wind_portfolio_snapshot (WPS)."""

    portfolio_name: str = Field(
        ..., description="Portfolio name in Wind PMS/AMS."
    )
    fields: str = Field(
        ...,
        description=(
            "WPS fields. e.g. 'nav,return_1d,return_ytd,total_asset,cash_pct'. "
            "For holdings: 'wind_code,sec_name,weight,mkt_value,cost,pnl'."
        ),
    )
    options: str = Field(
        default="",
        description="e.g. 'view=AMS;Owner=frank;date=2025-03-31'",
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)


class PortfolioSeriesInput(_Input):
    """Input for wind_portfolio_series (WPD)."""

    portfolio_name: str = Field(
        ..., description="Portfolio name in Wind PMS/AMS."
    )
    fields: str = Field(
        ...,
        description="WPD fields. e.g. 'nav,return_acc,return_ann,maxdrawdown'.",
    )
    begin_date: str = Field(..., description="Start date.")
    end_date: str = Field(default="", description="End date.")
    options: str = Field(
        default="",
        description=(
            "e.g. 'view=AMS;Owner=frank;Period=D;Fill=Previous;Currency=CNY'. "
            "Period: D/W/M/Q/S/Y."
        ),
    )
    response_format: ResponseFormat = Field(default=ResponseFormat.MARKDOWN)
