"""wind_get_macro per-code report: every requested code is accounted for.

Offline: evaluate_edb_spill and the Excel session are stubbed out.
"""
from __future__ import annotations

from datetime import datetime

import pytest

from wind_excel_mcp.core.exceptions import FormulaError
from wind_excel_mcp.handlers import macro
from wind_excel_mcp.models.inputs import MacroInput


class _FakeSession:
    def __init__(self):
        self.shutdowns = 0

    def shutdown(self):
        self.shutdowns += 1


def _meta(name, unit="%", source="国家统计局"):
    return {"指标名称": name, "频率": "", "单位": unit, "指标ID": "x", "来源": source}


def _run(monkeypatch, answers, codes, **kwargs):
    """`answers`: list consumed one per =edb() evaluation. An Exception is
    raised, anything else is returned as (metadata, data)."""
    sess = _FakeSession()
    queue = list(answers)
    calls = []

    def fake_spill(blob, **kw):
        calls.append(blob)
        a = queue.pop(0)
        if isinstance(a, Exception):
            raise a
        return a

    monkeypatch.setattr(macro, "evaluate_edb_spill", fake_spill)
    monkeypatch.setattr(macro, "get_session", lambda: sess)
    monkeypatch.setattr(macro.time, "sleep", lambda s: None)
    kwargs.setdefault("begin_date", "2026-01-01")
    kwargs.setdefault("end_date", "2026-12-31")
    result = macro.handle_macro(MacroInput(codes=codes, **kwargs))
    return result, calls, sess


def _err(text):
    return FormulaError("=edb()", text)


CPI = (_meta("中国:CPI:当月同比"), [[datetime(2026, 9, 30), 0.9], [datetime(2026, 10, 31), 0.7]])


def test_partial_failure_is_reported_not_silent(monkeypatch):
    result, _, _ = _run(
        monkeypatch, [CPI, _err("error:无此数据权限")], "M0000612,S0059744",
    )
    assert result["data"] == [
        {"date": "2026-09-30", "M0000612": 0.9, "S0059744": None},
        {"date": "2026-10-31", "M0000612": 0.7, "S0059744": None},
    ]
    ok, bad = result["codes"]["M0000612"], result["codes"]["S0059744"]
    assert (ok["status"], ok["name"], ok["unit"], ok["source"]) == (
        "ok", "中国:CPI:当月同比", "%", "国家统计局")
    assert (ok["rows"], ok["first_date"], ok["last_date"]) == (2, "2026-09-30", "2026-10-31")
    assert bad["status"] == "no_permission" and "无此数据权限" in bad["error"]


def test_quota_stops_the_rest_of_the_batch(monkeypatch):
    result, calls, _ = _run(
        monkeypatch,
        [CPI, _err("error:该功能的使用量已超限，请联系客服咨询更多数据获取方式")],
        "M0000612,M0017126,M0017142,S0031550",
    )
    statuses = [r["status"] for r in result["codes"].values()]
    assert statuses == ["ok", "quota", "skipped", "skipped"]
    assert len(calls) == 2  # nothing sent to Wind after the quota reply


def test_all_failed_raises_with_reasons_and_quota_hint(monkeypatch):
    with pytest.raises(FormulaError, match="QUOTA") as ei:
        _run(monkeypatch, [_err("error:该功能的使用量已超限")], "M0000612,M0017126")
    assert "[quota]" in str(ei.value) and "[skipped]" in str(ei.value)


def test_empty_series_is_a_failure_status(monkeypatch):
    result, _, _ = _run(
        monkeypatch, [CPI, (_meta("某指标"), [])], "M0000612,M5525763",
    )
    assert result["codes"]["M5525763"]["status"] == "empty"


def test_data_outside_window_is_ok_with_explanation(monkeypatch):
    old = (_meta("旧指标"), [[datetime(2021, 1, 22), 4394.0]])
    result, _, _ = _run(monkeypatch, [CPI, old], "M0000612,S0114090")
    r = result["codes"]["S0114090"]
    assert r["status"] == "ok" and r["rows"] == 0
    assert "2021-01-22" in r["error"]


def test_parse_error_is_retried(monkeypatch):
    result, calls, _ = _run(
        monkeypatch, [_err("error:Parse data error"), CPI], "M0000612",
    )
    assert result["codes"]["M0000612"]["status"] == "ok" and len(calls) == 2


def test_broken_instance_rebuilds_session_once(monkeypatch):
    result, calls, sess = _run(monkeypatch, [_err("Error!"), CPI], "M0000612")
    assert result["codes"]["M0000612"]["status"] == "ok"
    assert sess.shutdowns == 1 and len(calls) == 2


def test_wind_name_echo_is_not_reported_as_a_name(monkeypatch):
    echo = (_meta("M0000612"), CPI[1])
    result, _, _ = _run(monkeypatch, [echo], "M0000612", names="M0000612")
    assert result["codes"]["M0000612"]["name"] is None


def test_rtname_used_only_when_no_name_given(monkeypatch):
    from wind_excel_mcp.core.edb_codec import decode_edb_comment
    _, calls, _ = _run(monkeypatch, [CPI], "M0000612")
    payload = decode_edb_comment(calls[0])
    assert payload["metric"][0]["rtName"] is True
    assert payload["exportConfig"]["infoKeepUpdate"] == 1
    _, calls, _ = _run(monkeypatch, [CPI], "M0000612", names="中国:CPI:当月同比")
    assert decode_edb_comment(calls[0])["metric"][0]["rtName"] is False


def test_markdown_has_data_table_and_report(monkeypatch):
    result, _, _ = _run(monkeypatch, [CPI], "M0000612")
    md = macro.format_macro_result(result, "markdown")
    assert "| date | M0000612 |" in md and "中国:CPI:当月同比" in md and "| ok |" in md
