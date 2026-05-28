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

import math
from datetime import date, datetime
from typing import Any

from ..core.excel_app import get_session
from ..core.formula import build_wset_formula, evaluate_spill
from ..models.inputs import DatasetInput


# Generous spill room — sectorconstituent for "a001010100" hit ~5500 rows once
_DEFAULT_MAX_ROWS = 10000
_DEFAULT_MAX_COLS = 20


def _to_iso(v: Any) -> Any:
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


def handle_dataset(params: DatasetInput) -> list[dict]:
    formula = build_wset_formula(params.table_name, params.options)
    sess = get_session()
    block = evaluate_spill(
        formula,
        address="A1",
        expected_rows=_DEFAULT_MAX_ROWS,
        expected_cols=_DEFAULT_MAX_COLS,
        timeout_s=120.0,  # WSET can be heavy (sectorconstituent → 5k+ rows)
        session=sess,
    )
    if not block:
        return []

    first = block[0]
    if _looks_like_header_row(first):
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
