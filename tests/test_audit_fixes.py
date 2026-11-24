"""Unit tests for the 2026-06-12 static-audit fixes.

All offline — no Excel session is started. Handler tests only exercise the
pure-Python paths that run BEFORE get_session() (or monkeypatch the data
source out).
"""
from __future__ import annotations

import base64
import io
import struct
import zipfile

import pytest
from pydantic import ValidationError

from wind_excel_mcp.core.converter import ensure_wind_codes
from wind_excel_mcp.core.edb_codec import encode_edb_comment, decode_edb_comment
from wind_excel_mcp.core.field_expander import expand_fields
from wind_excel_mcp.core.validators import validate_wind_codes
from wind_excel_mcp.handlers import screening
from wind_excel_mcp.handlers.historical import _safe_num as hist_safe_num
from wind_excel_mcp.handlers.holders import _safe as holders_safe
from wind_excel_mcp.handlers.macro import _resolve_date_macros
from wind_excel_mcp.handlers.snapshot import _safe_num as snap_safe_num, handle_snapshot
from wind_excel_mcp.handlers.stock_connect import handle_stock_connect
from wind_excel_mcp.models.inputs import (
    DynamicScreenInput,
    SnapshotInput,
    StockConnectInput,
)
from wind_excel_mcp.utils import default_trade_date


# ──────────────────────────────────────────────────────────────────────────────
# screening: ranking
# ──────────────────────────────────────────────────────────────────────────────


def _screen(monkeypatch, rows, **kwargs):
    monkeypatch.setattr(screening, "handle_snapshot", lambda p: list(rows))
    params = DynamicScreenInput(
        universe="codes:600030.SH,000001.SZ,600000.SH",
        fields=["pe"],
        **kwargs,
    )
    return screening.handle_dynamic_screen(params)


def test_screen_none_rows_sort_last_when_descending(monkeypatch):
    rows = [
        {"code": "A", "pe": None},
        {"code": "B", "pe": 5.0},
        {"code": "C", "pe": 10.0},
    ]
    out = _screen(monkeypatch, rows, rank_by="pe", rank_descending=True)
    assert [r["code"] for r in out] == ["C", "B", "A"]


def test_screen_top_n_never_returns_none_rows_first(monkeypatch):
    rows = [
        {"code": "A", "pe": None},
        {"code": "B", "pe": 5.0},
        {"code": "C", "pe": 10.0},
    ]
    out = _screen(monkeypatch, rows, rank_by="pe", rank_descending=True, top_n=2)
    assert [r["code"] for r in out] == ["C", "B"]


def test_screen_none_rows_sort_last_when_ascending(monkeypatch):
    rows = [
        {"code": "A", "pe": None},
        {"code": "B", "pe": 5.0},
        {"code": "C", "pe": 10.0},
    ]
    out = _screen(monkeypatch, rows, rank_by="pe", rank_descending=False)
    assert [r["code"] for r in out] == ["B", "C", "A"]


def test_screen_mixed_str_float_rank_does_not_crash(monkeypatch):
    rows = [
        {"code": "A", "pe": "无法读取数据!"},
        {"code": "B", "pe": 5.0},
        {"code": "C", "pe": 10.0},
    ]
    out = _screen(monkeypatch, rows, rank_by="pe", rank_descending=True)
    assert [r["code"] for r in out] == ["C", "B", "A"]  # string ranks last


def test_screen_all_string_column_still_sorts(monkeypatch):
    rows = [
        {"code": "B", "pe": "beta"},
        {"code": "A", "pe": "alpha"},
        {"code": "C", "pe": "gamma"},
    ]
    out = _screen(monkeypatch, rows, rank_by="pe", rank_descending=False)
    assert [r["code"] for r in out] == ["A", "B", "C"]
    out = _screen(monkeypatch, rows, rank_by="pe", rank_descending=False,
                  top_n=2)
    assert [r["code"] for r in out] == ["A", "B"]


def test_screen_negative_top_n_rejected():
    with pytest.raises(ValidationError):
        DynamicScreenInput(
            universe="codes:600030.SH", fields=["pe"], top_n=-5
        )


# ──────────────────────────────────────────────────────────────────────────────
# converter / validators
# ──────────────────────────────────────────────────────────────────────────────


@pytest.mark.parametrize("raw,expected", [
    ("aapl.o", "AAPL.O"),
    ("0700.hk", "0700.HK"),
    ("7203.t", "7203.T"),
    ("005930.ks", "005930.KS"),
    ("600030.sh", "600030.SH"),
    ("BRK/B US Equity", "BRK_B.N"),
    ("SAP GY Equity", "SAP.DE"),
])
def test_converter_canonicalizes(raw, expected):
    assert ensure_wind_codes(raw) == expected


@pytest.mark.parametrize("raw,expected", [
    (["aapl.o"], ["AAPL.O"]),
    (["BRK_B.N"], ["BRK_B.N"]),
    ("600030.SH,0700.HK", ["600030.SH", "0700.HK"]),
])
def test_validator_accepts_converter_output(raw, expected):
    assert validate_wind_codes(raw) == expected


def test_converter_then_validator_full_chain():
    # The exact inputs the audit found being recognized then rejected.
    for raw in ("aapl.o", "0700.hk", "7203.t", "BRK/B US Equity", "SAP GY Equity"):
        codes = validate_wind_codes(ensure_wind_codes(raw))
        assert len(codes) == 1


def test_company_profile_comma_codes_path():
    # composite.py now routes through validate_wind_codes, which splits commas.
    codes = validate_wind_codes(ensure_wind_codes("600030.SH,0700.HK"))
    assert codes == ["600030.SH", "0700.HK"]


# ──────────────────────────────────────────────────────────────────────────────
# macro: date-macro resolution
# ──────────────────────────────────────────────────────────────────────────────


@pytest.mark.parametrize("m", [
    "-5D", "-30TD", "-2W", "-1M", "-3Q", "-1S", "-1Y", "ED", "LYR", "MRQ",
])
def test_macro_validator_admitted_macros_resolve(m):
    begin, end = _resolve_date_macros(m, "")
    assert len(begin) == 8 and begin.isdigit()
    assert len(end) == 8 and end.isdigit()


def test_macro_ed_means_the_end_date():
    begin, end = _resolve_date_macros("ED", "20260101")
    assert begin == end == "20260101"


def test_macro_resolved_dates_encode_cleanly():
    begin, end = _resolve_date_macros("-3Q", "")
    blob = encode_edb_comment("M5567876", begin, end)  # must not raise
    payload = decode_edb_comment(blob)
    assert payload["timeFrameSetting"]["obsFrom"] == begin


@pytest.mark.parametrize("m", ["IPO", "RYF", "LQ1", "ED-10D"])
def test_macro_unsupported_macros_raise_cleanly(m):
    with pytest.raises(ValueError, match="Unsupported date macro"):
        _resolve_date_macros(m, "")


# ──────────────────────────────────────────────────────────────────────────────
# field_expander
# ──────────────────────────────────────────────────────────────────────────────


def test_expand_fields_drops_empty_items():
    assert expand_fields("close,,pe_ttm") == ["close", "pe_ttm"]
    assert expand_fields("close,pe_ttm,") == ["close", "pe_ttm"]
    assert expand_fields(["close", "  ", "pe_ttm"]) == ["close", "pe_ttm"]


# ──────────────────────────────────────────────────────────────────────────────
# edb_codec: EOCD central-directory offset
# ──────────────────────────────────────────────────────────────────────────────


def test_pack_zip_eocd_offset_points_at_central_directory():
    data = base64.b64decode(encode_edb_comment("M5567876", "2024-01-01", "2026-01-01"))
    eocd_pos = data.rfind(b"PK\x05\x06")
    assert eocd_pos != -1
    cd_offset = struct.unpack("<I", data[eocd_pos + 16:eocd_pos + 20])[0]
    assert data[cd_offset:cd_offset + 4] == b"PK\x01\x02"
    # zipfile must also accept it without the prepended-data heuristic kicking in
    zf = zipfile.ZipFile(io.BytesIO(data))
    assert zf.testzip() is None


# ──────────────────────────────────────────────────────────────────────────────
# value sanitizers
# ──────────────────────────────────────────────────────────────────────────────


def test_holders_safe_filters_wind_error_and_placeholder_text():
    for bad in ("无法读取数据!", "参数错误", "无此数据权限", "无数据", "Fetching...", "##", ""):
        assert holders_safe(bad) is None
    assert holders_safe("香港中央结算有限公司") == "香港中央结算有限公司"
    assert holders_safe(17.67) == 17.67


def test_historical_safe_num_keeps_legit_text_fields():
    assert hist_safe_num("交易") == "交易"          # trade_status value
    assert hist_safe_num("12.5") == 12.5
    assert hist_safe_num("无数据") is None
    assert hist_safe_num("—") is None
    assert hist_safe_num(float("nan")) is None


def test_snapshot_safe_num_filters_wind_error_text():
    assert snap_safe_num("无法读取数据!") is None
    assert snap_safe_num("白酒Ⅱ(申万)") == "白酒Ⅱ(申万)"


# ──────────────────────────────────────────────────────────────────────────────
# snapshot: tradeDate/priceAdj guard (raise paths only — no Excel needed)
# ──────────────────────────────────────────────────────────────────────────────


def test_snapshot_rejects_tradedate_plus_priceadj():
    with pytest.raises(ValueError, match="tradeDate.*priceAdj|priceAdj.*tradeDate"):
        handle_snapshot(SnapshotInput(
            codes="600519.SH", fields="close",
            options="tradeDate=20260601;priceAdj=F",
        ))


def test_snapshot_rejects_priceadj_with_multiple_fields():
    with pytest.raises(ValueError, match="one field per call"):
        handle_snapshot(SnapshotInput(
            codes="600519.SH", fields="close,pe_ttm", options="priceAdj=F",
        ))


# ──────────────────────────────────────────────────────────────────────────────
# stock_connect: declared dates are honored or rejected, never ignored
# ──────────────────────────────────────────────────────────────────────────────


def test_stock_connect_rejects_end_date():
    with pytest.raises(ValueError, match="single-date"):
        handle_stock_connect(StockConnectInput(
            codes="0700.HK", end_date="20260601",
        ))


def test_stock_connect_rejects_macro_begin_date():
    with pytest.raises(ValueError, match="absolute date"):
        handle_stock_connect(StockConnectInput(
            codes="0700.HK", begin_date="-1M",  # explicit macro
        ))


def test_stock_connect_schema_default_is_not_poison():
    # A client echoing the advertised default back must not trigger the
    # macro rejection — the default is now "" (empty = last trading day).
    assert StockConnectInput(codes="0700.HK").begin_date == ""
    schema = StockConnectInput.model_json_schema()
    assert schema["properties"]["begin_date"]["default"] == ""


# ──────────────────────────────────────────────────────────────────────────────
# utils.default_trade_date
# ──────────────────────────────────────────────────────────────────────────────


def test_default_trade_date_shape_and_weekday():
    for codes in (None, ["600030.SH"], ["AAPL.O"], ["0700.HK"], ["7203.T"]):
        d = default_trade_date(codes)
        assert len(d) == 8 and d.isdigit()
        from datetime import datetime
        assert datetime.strptime(d, "%Y%m%d").weekday() < 5


# ──────────────────────────────────────────────────────────────────────────────
# shutdown ordering: threading._register_atexit callbacks must run while the
# executor worker is still alive (plain atexit runs AFTER the worker is
# joined — the bug class found in round-2 verification)
# ──────────────────────────────────────────────────────────────────────────────


def test_threading_register_atexit_runs_before_executor_join(tmp_path):
    import subprocess
    import sys
    import textwrap

    script = tmp_path / "ordering.py"
    script.write_text(textwrap.dedent("""
        import threading
        import concurrent.futures.thread  # registers _python_exit FIRST
        from concurrent.futures import ThreadPoolExecutor

        ex = ThreadPoolExecutor(max_workers=1)
        ex.submit(lambda: None).result()

        def shutdown():
            try:
                ex.submit(lambda: print("WORKER_OK", flush=True)).result(10)
            except Exception as e:
                print("WORKER_FAIL", type(e).__name__, flush=True)

        threading._register_atexit(shutdown)
    """), encoding="utf-8")
    out = subprocess.run(
        # stdin=DEVNULL: inheriting pytest's captured stdin intermittently
        # fails to duplicate on Windows (OSError 50, "request is not supported")
        [sys.executable, str(script)], stdin=subprocess.DEVNULL,
        capture_output=True, text=True, timeout=60,
    )
    assert "WORKER_OK" in out.stdout, out.stdout + out.stderr


# ──────────────────────────────────────────────────────────────────────────────
# EDB code format: M (macro) and S (industry DB) prefixes
# ──────────────────────────────────────────────────────────────────────────────


def test_edb_codes_accept_m_and_s_prefixes():
    from wind_excel_mcp.core.validators import validate_edb_codes
    assert validate_edb_codes("M5567876,S0031550") == ["M5567876", "S0031550"]


def test_edb_codes_accept_any_letter_prefix():
    # Newer Wind EDB IDs use other first letters (seen live 2026-11-24)
    from wind_excel_mcp.core.validators import validate_edb_codes
    codes = ["P2585117", "X0679400", "a3446729", "W0432673"]
    assert validate_edb_codes(codes) == ["P2585117", "X0679400", "A3446729", "W0432673"]


def test_edb_codes_reject_malformed_and_name_them():
    from wind_excel_mcp.core.validators import validate_edb_codes
    # iFinD-style 9-digit IDs, short codes and equity tickers are all rejected
    for bad in ("S002808967", "X123", "600519.SH", "S"):
        with pytest.raises(ValueError, match=r"one letter \+ 7 digits"):
            validate_edb_codes(bad)


def test_edb_codes_mixed_valid_and_invalid_fail_loudly():
    # Previously the bad code was dropped silently and fewer columns came back
    from wind_excel_mcp.core.validators import validate_edb_codes
    with pytest.raises(ValueError, match="S0031550X"):
        validate_edb_codes("S0031550,S0031550X")
