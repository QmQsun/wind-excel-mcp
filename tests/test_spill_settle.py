"""Reads taken before Wind finished writing must not be returned as results.

Offline: sheet reads are scripted.
"""
from __future__ import annotations

from contextlib import contextmanager
from datetime import date, datetime

import pytest

from wind_excel_mcp.core import formula
from wind_excel_mcp.core.exceptions import FormulaError
from wind_excel_mcp.handlers import dataset, dates, historical
from wind_excel_mcp.models.inputs import DatasetInput, HistoricalInput
from wind_excel_mcp.utils import excel_serial_to_date


class _Sess:
    scratch = object()

    def clear_scratch(self):
        pass

    @contextmanager
    def manual_calc(self):
        yield self

    def calculate_full(self):
        pass


def test_excel_serial_to_date():
    assert excel_serial_to_date(46318.0) == date(2026, 10, 23)
    assert excel_serial_to_date(46346) == date(2026, 11, 20)
    assert excel_serial_to_date(17.0) == 17.0           # a day count, not a date
    assert excel_serial_to_date(1439.1) == 1439.1       # a price
    assert excel_serial_to_date("2026-11-20") == "2026-11-20"


def test_date_offset_serial_is_converted():
    assert dates._to_iso(46318.0) == "2026-10-23"
    assert dates._to_iso(datetime(2026, 10, 23)) == "2026-10-23"


def test_evaluate_spill_returns_the_settled_read(monkeypatch):
    partial = [[46346.0, None, None]]
    full = [[datetime(2026, 11, 20), "0001.HK", "长和"], [datetime(2026, 11, 20), "0002.HK", "中电控股"]]
    reads = [partial, full, full]
    monkeypatch.setattr(formula, "read_spill_region", lambda *a, **k: reads.pop(0) if len(reads) > 1 else reads[0])
    monkeypatch.setattr(formula, "write_cell", lambda *a, **k: object())
    monkeypatch.setattr(formula, "poll_until_ready", lambda *a, **k: "x")
    monkeypatch.setattr(formula.time, "sleep", lambda s: None)
    assert formula.evaluate_spill("=WSET(...)", session=_Sess()) == full


def _dataset(monkeypatch, blocks):
    seq = list(blocks)
    calls = []

    def fake(formula_, **kw):
        calls.append(formula_)
        return seq.pop(0)

    monkeypatch.setattr(dataset, "evaluate_spill", fake)
    monkeypatch.setattr(dataset, "get_session", lambda: None)
    out = dataset.handle_dataset(DatasetInput(
        table_name="indexconstituent", options="date=2026-11-20;windcode=HSI.HI"))
    return out, calls


def test_wset_anchor_only_result_is_retried(monkeypatch):
    anchor_only = [[46346.0, None, None, None, None, None]]
    table = [[datetime(2026, 11, 20), "0001.HK", "长和", "工业", 0.5, None]]
    out, calls = _dataset(monkeypatch, [anchor_only, table])
    assert len(calls) == 2 and out[0]["wind_code"] == "0001.HK"


def test_wset_anchor_only_three_times_raises(monkeypatch):
    anchor_only = [[46346.0, None, None, None, None, None]]
    with pytest.raises(FormulaError, match="only the first cell"):
        _dataset(monkeypatch, [anchor_only, anchor_only, anchor_only])


def _wsd(monkeypatch, wsd_rows, tdays_rows, fields="close,volume", options=""):
    def fake_spill(formula_, **kwargs):
        return tdays_rows if formula_.startswith("=TDAYS") else wsd_rows

    monkeypatch.setattr(historical, "evaluate_spill", fake_spill)
    monkeypatch.setattr(historical, "get_session", lambda: None)
    return historical.handle_historical(HistoricalInput(
        codes="000338.SZ", fields=fields,
        begin_date="2026-11-19", end_date="2026-11-20", options=options,
    ))


def test_wsd_unformatted_date_column_is_not_taken_for_values(monkeypatch):
    # Column 0 holds date serials (read before formatting); fields follow.
    out = _wsd(monkeypatch, [[46345.0, 18.88, 90956011.0], [46346.0, 18.18, 92789639.0]], [])
    assert out == [
        {"date": "2026-11-19", "close": 18.88, "volume": 90956011.0},
        {"date": "2026-11-20", "close": 18.18, "volume": 92789639.0},
    ]


def test_wsd_serial_dates_with_null_last_field_match_the_axis(monkeypatch):
    # Last field empty, so the trailing-column test cannot tell; the date
    # axis from TDAYS settles it.
    out = _wsd(
        monkeypatch,
        [[46345.0, 18.88, None], [46346.0, 18.18, None]],
        [[datetime(2026, 11, 19), None], [datetime(2026, 11, 20), None]],
    )
    assert out == [
        {"date": "2026-11-19", "close": 18.88, "volume": None},
        {"date": "2026-11-20", "close": 18.18, "volume": None},
    ]
