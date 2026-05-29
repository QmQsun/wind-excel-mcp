"""wind_get_calendar — IPO / dividend / restricted-share / earnings via WSET."""
from __future__ import annotations

from ..core.excel_app import get_session
from ..core.formula import build_wset_formula, evaluate_spill
from ..models.inputs import EventCalendarInput
from .dataset import _looks_like_header_row, _safe, _to_iso


EVENT_TABLE_MAP = {
    "dividend":   "Dividend",
    "ipo":        "IPOEvent",
    "restricted": "RestrictedStock",
    "earnings":   "EarningsAnnouncement",
}


def handle_calendar(params: EventCalendarInput) -> list[dict]:
    table = EVENT_TABLE_MAP.get(params.event_type.lower())
    if not table:
        raise ValueError(
            f"Unknown event_type {params.event_type!r}. "
            f"Valid: {list(EVENT_TABLE_MAP)}"
        )

    opts = params.options
    extra: list[str] = []
    if params.begin_date and "startdate=" not in opts.lower():
        extra.append(f"startDate={params.begin_date}")
    if params.end_date and "enddate=" not in opts.lower():
        extra.append(f"endDate={params.end_date}")
    opts = ";".join([opts] + extra) if extra else opts

    formula = build_wset_formula(table, opts)
    # 30s cap: unknown table_name or bad option keys make Wind stuck at empty
    # forever instead of returning an error. Tight cap fails fast so the
    # caller can correct the table name without ruining the session.
    block = evaluate_spill(
        formula,
        address="A1",
        expected_rows=5000,
        expected_cols=20,
        timeout_s=30.0,
        session=get_session(),
    )
    if not block:
        return []

    if _looks_like_header_row(block[0]):
        headers = [str(h).strip() if h else f"col{i}" for i, h in enumerate(block[0])]
        body = block[1:]
    else:
        headers = [f"col{i}" for i in range(len(block[0]))]
        body = block
    out = []
    for r in body:
        if not r or all(v is None or v == "" for v in r):
            continue
        d = {}
        for i, h in enumerate(headers):
            v = r[i] if i < len(r) else None
            v = _to_iso(v) if "date" in h.lower() else _safe(v)
            d[h] = v
        out.append(d)
    return out
