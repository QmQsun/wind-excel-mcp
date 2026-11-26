"""
Date macro helpers and code validators.
"""

from datetime import datetime, timedelta


def today_str() -> str:
    """Return today's date as YYYY-MM-DD."""
    return datetime.now().strftime("%Y-%m-%d")


# Exchange suffix → IANA timezone for the exchange's local clock. Used to
# compute "last completed trading day" relative to the EXCHANGE, not the
# machine (this box travels between SF and Asia timezones).
_SUFFIX_TZ = {
    "SH": "Asia/Shanghai", "SZ": "Asia/Shanghai", "BJ": "Asia/Shanghai",
    "HK": "Asia/Hong_Kong",
    "T": "Asia/Tokyo",
    "KS": "Asia/Seoul", "KQ": "Asia/Seoul",
    "TW": "Asia/Taipei", "TWO": "Asia/Taipei",
    "O": "America/New_York", "N": "America/New_York", "A": "America/New_York",
    "L": "Europe/London", "DE": "Europe/Berlin", "PA": "Europe/Paris",
    "MI": "Europe/Rome", "SI": "Asia/Singapore", "AX": "Australia/Sydney",
}


def default_trade_date(codes: list[str] | None = None) -> str:
    """Last COMPLETED trading day as YYYYMMDD, in the exchange's local tz.

    "Yesterday, skipping weekends" — today is avoided on purpose: an
    in-progress / not-yet-settled session makes WSS multi-field return only
    the first field. The exchange tz is inferred from the first code's
    suffix (default Asia/Shanghai); without it, a machine clock behind the
    exchange (e.g. SF querying A-shares Monday evening) lands on Sunday →
    skips to Friday (one day stale), and a clock ahead of the exchange can
    pick a session still in progress. Holidays aren't accounted for (rare);
    pass an explicit tradeDate to override.
    """
    tz_name = "Asia/Shanghai"
    if codes:
        suffix = codes[0].rsplit(".", 1)[-1].upper()
        tz_name = _SUFFIX_TZ.get(suffix, "Asia/Shanghai")
    try:
        from zoneinfo import ZoneInfo
        now = datetime.now(ZoneInfo(tz_name))
    except Exception:  # tzdata missing on this interpreter — fall back to local
        now = datetime.now()
    d = now.date() - timedelta(days=1)
    while d.weekday() >= 5:  # 5=Sat, 6=Sun
        d -= timedelta(days=1)
    return d.strftime("%Y%m%d")


def normalize_date(date_str: str) -> str:
    """
    Normalize date string. Wind macros (e.g., '-1M', 'LYR') are passed through.
    Converts YYYYMMDD to YYYY-MM-DD if needed.
    """
    if not date_str:
        return today_str()

    # Wind date macros — pass through
    if date_str.startswith("-") or date_str.startswith("+"):
        return date_str
    if date_str.upper() in (
        "ED", "SD", "LYR", "LQ1", "LQ2", "LQ3", "MRQ",
        "RYF", "RMF", "LME", "LYE", "IPO",
    ):
        return date_str

    # YYYYMMDD → YYYY-MM-DD
    if len(date_str) == 8 and date_str.isdigit():
        return f"{date_str[:4]}-{date_str[4:6]}-{date_str[6:8]}"

    return date_str


def excel_serial_to_date(v):
    """Excel date serial -> date, for cells read before Wind applied a date
    format (the value is then a bare number such as 46318.0). Anything that
    is not a plausible serial is returned unchanged."""
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return v
    if not 20000 <= v <= 80000:  # 1954 .. 2119
        return v
    from datetime import date
    return date(1899, 12, 30) + timedelta(days=int(v))


def validate_wind_code(code: str) -> bool:
    """Basic validation of Wind security code format."""
    if not code or "." not in code:
        return False
    parts = code.rsplit(".", 1)
    return len(parts) == 2 and len(parts[1]) >= 1
