"""WSS handlers return one row per requested code, aligned by position.

Offline: evaluate_grid and the Excel session are stubbed out.
"""
from __future__ import annotations

import pytest

from wind_excel_mcp.core.exceptions import FormulaError, FormulaTimeout
from wind_excel_mcp.handlers import estimates, snapshot
from wind_excel_mcp.models.inputs import EstimatesInput, SnapshotInput


def test_snapshot_keeps_codes_after_an_empty_row(monkeypatch):
    seen = {}

    def fake_grid(formula, **kw):
        seen.update(kw)
        return [[1439.0, 21.89], [None, None], [18.66, 12.68]]

    monkeypatch.setattr(snapshot, "evaluate_grid", fake_grid)
    monkeypatch.setattr(snapshot, "get_session", lambda: None)
    out = snapshot.handle_snapshot(SnapshotInput(
        codes="600519.SH,999999.SH,000338.SZ", fields="close,pe_ttm",
    ))
    assert (seen["n_rows"], seen["n_cols"]) == (3, 2)
    assert out == [
        {"code": "600519.SH", "close": 1439.0, "pe_ttm": 21.89},
        {"code": "999999.SH", "close": None, "pe_ttm": None},
        {"code": "000338.SZ", "close": 18.66, "pe_ttm": 12.68},
    ]


def test_estimates_returns_null_row_for_code_without_consensus(monkeypatch):
    monkeypatch.setattr(estimates, "evaluate_grid",
                        lambda formula, **kw: [[None], [67.056]])
    monkeypatch.setattr(estimates, "get_session", lambda: None)
    out = estimates.handle_estimates(EstimatesInput(
        codes="0700.HK,600519.SH", metrics=["west_eps_fy1"],
    ))
    assert out == [
        {"code": "0700.HK", "west_eps_fy1": None},
        {"code": "600519.SH", "west_eps_fy1": 67.056},
    ]


def test_estimates_timeout_explains_hk_us_gap(monkeypatch):
    def boom(formula, **kw):
        raise FormulaTimeout("nothing filled")

    monkeypatch.setattr(estimates, "evaluate_grid", boom)
    monkeypatch.setattr(estimates, "get_session", lambda: None)
    with pytest.raises(FormulaError, match="HK and US"):
        estimates.handle_estimates(EstimatesInput(codes="0700.HK"))
