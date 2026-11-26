"""wind_get_dataset (WSET) handler — Excel formula path.

Wind Excel `=WSET(table, options)` returns a labeled spill array:

    (1 header row) + (N data rows) × M_cols

Headers vary per table. Common tables and their typical columns:
  IndexConstituent     date, wind_code, sec_name, i_weight, industry
  SectorConstituent    date, wind_code, sec_name, …
  IPOEvent             ipo_date, wind_code, sec_name, …
  BlockTrade           trade_date, wind_code, vol, amount, premium, …

Output schema (matches wind-mcp's WindPy parser):

    [{<col_from_header>: value, …}, …]

If the first row's values look like Wind error/placeholder text, the call
is treated as failed. If the first row looks data-like (no leading header
strings), we fall back to generic col1..colN names so the caller still
gets something usable.
"""
from __future__ import annotations

import logging
import math
from datetime import date, datetime
from typing import Any

from ..core.exceptions import FormulaError
from ..core.excel_app import get_session
from ..core.formula import build_wset_formula, evaluate_spill
from ..models.inputs import DatasetInput
from ..utils import excel_serial_to_date

logger = logging.getLogger(__name__)


# Generous spill room — sectorconstituent for "a001010100" hit ~5500 rows once
_DEFAULT_MAX_ROWS = 10000
_DEFAULT_MAX_COLS = 20


# Wind Excel WSET does NOT spill a header row — column order is fixed per
# table_name. Map from (lowercased) table_name → ordered column names that
# match wind-mcp's WindPy parser output for drop-in compatibility.
# NOTE on column order: Wind Excel WSET emits a DIFFERENT column order from
# WindPy WSET for at least IndexConstituent (Excel: date, code, name, industry,
# weight; WindPy: date, code, name, weight, industry). The map below reflects
# the EXCEL order — names match wind-mcp's golden columns for downstream
# compatibility, but positions match what Excel actually spills.
_WSET_HEADERS: dict[str, list[str]] = {
    "indexconstituent":     ["date", "wind_code", "sec_name", "industry", "i_weight"],
    "sectorconstituent":    ["date", "wind_code", "sec_name"],
    "shscdetail":           ["date", "wind_code", "sec_name", "vol", "amount", "net_buy"],
    "ipoevent":             ["wind_code", "sec_name", "ipo_date", "ipo_price", "ipo_pe"],
    "restrictedstock":      ["wind_code", "sec_name", "lifted_date", "lifted_shares",
                              "lifted_value", "lifted_ratio"],
    "dividend":             ["wind_code", "sec_name", "report_period", "dvd_per_share",
                              "ex_date", "pay_date"],
    "earningsannouncement": ["wind_code", "sec_name", "ann_date", "report_period"],
    "tenholders":           ["wind_code", "rpt_date", "holder_name", "holding_shares",
                              "holding_ratio", "shareholder_type"],
    "tentradableholders":   ["wind_code", "rpt_date", "holder_name", "holding_shares",
                              "holding_ratio"],
    "blocktrade":           ["wind_code", "sec_name", "trade_date", "amount",
                              "price", "premium"],
    "margintrade":          ["date", "wind_code", "rzye", "rzmre", "rqye",
                              "rqyl", "rzrqye"],
    "fundportfolio":        ["wind_code", "sec_name", "rpt_date", "fund_name",
                              "stock_holdings", "stock_value", "stock_ratio"],
}


def _to_iso(v: Any) -> Any:
    v = excel_serial_to_date(v)
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    return v


def _safe(v: Any) -> Any:
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return None
    if isinstance(v, str):
        s = v.strip()
        if not s or s == "无数据":
            return None
        return s
    return v


def _looks_like_header_row(row: list[Any]) -> bool:
    """True if the row consists of string-typed labels (not data values)."""
    if not row:
        return False
    n_strings = sum(1 for v in row if isinstance(v, str) and v)
    n_numeric = sum(1 for v in row if isinstance(v, (int, float)))
    return n_strings >= max(1, len(row) // 2) and n_numeric == 0


def _anchor_only(block: list[list[Any]], known_headers) -> bool:
    """One row with a single filled cell, for a table known to have several
    columns: the spill did not happen."""
    if not known_headers or len(known_headers) < 2 or len(block) != 1:
        return False
    return sum(1 for v in block[0] if v is not None and v != "") <= 1


def handle_dataset(params: DatasetInput) -> list[dict]:
    # Use the multi-positional form WITH explicit `field=` whenever we know
    # the table's column set — that's how Wind's own wizard generates these,
    # and empirically it's the only form that reliably triggers array spill
    # (single-string options breaks on `field=...,...` because the commas
    # confuse Wind's option parser; the no-field form returns scalar
    # broadcast in modern Excel).
    known_headers = _WSET_HEADERS.get(params.table_name.strip().lower())
    formula = build_wset_formula(
        params.table_name,
        params.options,
        fields=known_headers,  # auto-injects field=<cols> if known
    )
    sess = get_session()
    # WSET spill is sensitive to cell context (formats, prior calc-chain
    # references). Empirically, anchoring at a deep row with ClearAll-cleared
    # surroundings is the most reliable path; A1 with formats from prior
    # calls broadcasts the scalar instead of spilling.
    # WSET sometimes fills only the anchor cell instead of spilling the table
    # (seen live 2026-11-25: a 300-row index came back as one row holding a
    # bare date). That is never a real table with these columns, so evaluate
    # again rather than return it.
    for attempt, anchor in enumerate(("B5", "AG7", "BM9"), start=1):
        block = evaluate_spill(
            formula,
            address=anchor,
            expected_rows=_DEFAULT_MAX_ROWS,
            expected_cols=_DEFAULT_MAX_COLS,
            timeout_s=120.0,  # WSET can be heavy (sectorconstituent → 5k+ rows)
            session=sess,
            settle_timeout_s=3.0,
            incomplete=lambda b: _anchor_only(b, known_headers),
        )
        if not _anchor_only(block, known_headers):
            break
        logger.warning("WSET %s filled only the anchor cell at %s (attempt %d)",
                       params.table_name, anchor, attempt)
    else:
        raise FormulaError(
            formula,
            "Wind filled only the first cell instead of the table, 3 times in "
            "a row. Retry the call.",
        )
    if not block:
        return []

    first = block[0]
    # Wind WSET in Excel does NOT prepend a header row. Use the known-table
    # column-name map if we recognize the table_name; otherwise fall back to
    # the legacy header-detection heuristic (some lesser-known tables may
    # still emit headers).
    known_headers = _WSET_HEADERS.get(params.table_name.strip().lower())
    if known_headers:
        # Extend to actual column width with col-i fallbacks
        ncols = len(first)
        headers = list(known_headers) + [f"col{i}" for i in range(len(known_headers), ncols)]
        body = block
    elif _looks_like_header_row(first):
        headers = [str(h).strip() if h is not None else f"col{i}" for i, h in enumerate(first)]
        body = block[1:]
    else:
        headers = [f"col{i}" for i in range(len(first))]
        body = block

    out: list[dict] = []
    for r in body:
        if not r or all(v is None or v == "" for v in r):
            continue
        d: dict[str, Any] = {}
        for i, h in enumerate(headers):
            v = r[i] if i < len(r) else None
            v = _to_iso(v) if h.lower().endswith("date") or h.lower() == "date" else _safe(v)
            d[h] = v
        out.append(d)
    return out
