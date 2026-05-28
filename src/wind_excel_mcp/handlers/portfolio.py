"""Wind PMS/AMS portfolio handlers — WPF / WPS / WPD.

These require a Wind PMS/AMS license which most Wind subscribers do NOT have.
We attempt the formula; if Wind returns #NAME? or a permission error, the
formula evaluator raises FormulaError which propagates as a clean MCP error.

If you don't have PMS/AMS and want to skip entirely, set
WIND_EXCEL_MCP_NO_PORTFOLIO=1 to raise BackendUnsupported without touching Excel.
"""
from __future__ import annotations

import os
from typing import Any

from ..core.excel_app import get_session
from ..core.exceptions import BackendUnsupported
from ..core.formula import _q, evaluate_spill
from ..models.inputs import (
    PortfolioReportInput,
    PortfolioSeriesInput,
    PortfolioSnapshotInput,
)
from .dataset import _looks_like_header_row, _safe, _to_iso


def _disabled() -> bool:
    return os.environ.get("WIND_EXCEL_MCP_NO_PORTFOLIO", "").strip() in ("1", "true", "True")


def _spill_to_rows(block: list[list[Any]]) -> list[dict]:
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


def handle_portfolio_report(params: PortfolioReportInput) -> list[dict]:
    if _disabled():
        raise BackendUnsupported(
            "Wind PMS/AMS reports disabled by env (WIND_EXCEL_MCP_NO_PORTFOLIO=1)"
        )
    formula = f'=WPF({_q(params.product_name)},{_q(params.table_name)},{_q(params.options)})'
    block = evaluate_spill(
        formula,
        address="A1",
        expected_rows=5000,
        expected_cols=30,
        timeout_s=120.0,
        session=get_session(),
    )
    return _spill_to_rows(block)


def handle_portfolio_snapshot(params: PortfolioSnapshotInput) -> list[dict]:
    if _disabled():
        raise BackendUnsupported(
            "Wind PMS/AMS portfolios disabled by env (WIND_EXCEL_MCP_NO_PORTFOLIO=1)"
        )
    formula = f'=WPS({_q(params.portfolio_name)},{_q(params.fields)},{_q(params.options)})'
    block = evaluate_spill(
        formula,
        address="A1",
        expected_rows=2000,
        expected_cols=20,
        timeout_s=60.0,
        session=get_session(),
    )
    return _spill_to_rows(block)


def handle_portfolio_series(params: PortfolioSeriesInput) -> list[dict]:
    if _disabled():
        raise BackendUnsupported(
            "Wind PMS/AMS series disabled by env (WIND_EXCEL_MCP_NO_PORTFOLIO=1)"
        )
    # Wind Excel WPD signature (per xla decompile NewFunc1.bas:1292):
    #   WPD(productCode, indexList, ParamArray Paramset)
    # Only 3 positional — dates go INSIDE the options string, NOT as
    # positional args (this differs from WindPy's w.wpd signature).
    opts = params.options or ""
    if params.begin_date and "startdate=" not in opts.lower():
        opts = f"startDate={params.begin_date}" + (";" + opts if opts else "")
    if params.end_date and "enddate=" not in opts.lower():
        opts = (opts + ";" if opts else "") + f"endDate={params.end_date}"

    formula = f'=WPD({_q(params.portfolio_name)},{_q(params.fields)},{_q(opts)})'
    block = evaluate_spill(
        formula,
        address="A1",
        expected_rows=8000,
        expected_cols=20,
        timeout_s=90.0,
        session=get_session(),
    )
    return _spill_to_rows(block)
