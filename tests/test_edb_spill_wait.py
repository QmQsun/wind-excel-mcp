"""evaluate_edb_spill must not return before Wind has written the result,
and must never hand back another query's late write.

Offline: the sheet reads are scripted.
"""
from __future__ import annotations

from contextlib import contextmanager
from datetime import datetime

import pytest

from wind_excel_mcp.core import formula
from wind_excel_mcp.core.exceptions import FormulaError


class _Sess:
    scratch = object()

    def clear_scratch(self):
        pass

    @contextmanager
    def manual_calc(self):
        yield self

    def calculate_full(self):
        pass


def _labels(code, name):
    return [["指标名称", name], ["频率", "月"], ["单位", "%"], ["指标ID", code], ["来源", "国家统计局"]]


def _run(monkeypatch, reads, expected_id="M0000612", settle=20.0):
    """`reads`: successive results of read_spill_region; the last one repeats."""
    seq = list(reads)
    clock = [0.0]

    def fake_read(sht, cell, **kw):
        return seq.pop(0) if len(seq) > 1 else seq[0]

    def fake_sleep(s):
        clock[0] += s

    monkeypatch.setattr(formula, "read_spill_region", fake_read)
    monkeypatch.setattr(formula, "write_cell", lambda *a, **k: object())
    monkeypatch.setattr(formula, "poll_until_ready", lambda *a, **k: "Wind")
    monkeypatch.setattr(formula.time, "sleep", fake_sleep)
    monkeypatch.setattr(formula.time, "monotonic", lambda: clock[0])
    return formula.evaluate_edb_spill(
        "blob", session=_Sess(), expected_id=expected_id, settle_timeout_s=settle,
    )


ANCHOR = [["Wind", None]]
CPI = ANCHOR + _labels("M0000612", "中国:CPI:当月同比") + [
    [datetime(2026, 10, 31), 0.7], [datetime(2026, 9, 30), 0.9],
]


def test_waits_for_rows_that_arrive_after_the_anchor(monkeypatch):
    # Anchor says "Wind" first; the rows land a few polls later.
    meta, data = _run(monkeypatch, [ANCHOR, ANCHOR, CPI])
    assert meta["指标名称"] == "中国:CPI:当月同比"
    assert [v for _, v in data] == [0.7, 0.9]


def test_waits_until_row_count_stops_growing(monkeypatch):
    partial = CPI[:-1]
    _, data = _run(monkeypatch, [partial, CPI])
    assert len(data) == 2


def test_late_write_from_another_query_is_not_returned(monkeypatch):
    # The region first shows the PREVIOUS query's result, then ours.
    stale = ANCHOR + _labels("M0000610", "中国:贸易差额:当月值") + [[datetime(2026, 10, 31), 1052.77]]
    meta, data = _run(monkeypatch, [stale, stale, CPI])
    assert meta["指标ID"] == "M0000612" and data[0][1] == 0.7


def test_foreign_result_that_never_clears_raises(monkeypatch):
    stale = ANCHOR + _labels("M0000610", "中国:贸易差额:当月值") + [[datetime(2026, 10, 31), 1052.77]]
    with pytest.raises(FormulaError, match="not the requested M0000612"):
        _run(monkeypatch, [stale], settle=2.0)


def test_nothing_ever_written_is_empty_after_the_settle_window(monkeypatch):
    assert _run(monkeypatch, [ANCHOR], settle=2.0) == ({}, [])


def test_error_text_beside_anchor_raises(monkeypatch):
    with pytest.raises(FormulaError, match="无此数据权限"):
        _run(monkeypatch, [[["Wind", "error:无此数据权限"]]])
