"""Round-trip tests for the EDB cell-comment codec.

The reference blob `tests/fixtures/edb_wizard_M5567876.b64` was extracted from
a real Wind wizard-generated cell (Book1.xlsx, A1 comment) for the China GDP
indicator M5567876, 2024-05-29 → 2026-05-29 quarterly. Schema verified by
inspecting the decoded JSON against the visible cell metadata.
"""
from __future__ import annotations

from pathlib import Path

import pytest

from wind_excel_mcp.core.edb_codec import (
    build_payload,
    decode_edb_comment,
    encode_edb_comment,
    encode_edb_multi,
)

FIXTURE_DIR = Path(__file__).parent / "fixtures"
WIZARD_BLOB = (FIXTURE_DIR / "edb_wizard_M5567876.b64").read_text().strip()


# ──────────────────────────────────────────────────────────────────────────────
# Decode the wizard reference
# ──────────────────────────────────────────────────────────────────────────────


def test_decode_wizard_reference_has_expected_metric():
    payload = decode_edb_comment(WIZARD_BLOB)
    assert payload["metric"][0]["code"] == "M5567876"
    assert payload["metric"][0]["name"].startswith("中国:GDP")
    assert payload["metric"][0]["unit"] == "亿元"
    assert payload["metric"][0]["freq"] == 5  # quarterly


def test_decode_wizard_reference_has_expected_timeframe():
    payload = decode_edb_comment(WIZARD_BLOB)
    tfs = payload["timeFrameSetting"]
    assert tfs["obsFrom"] == "20240529"
    assert tfs["obsTo"] == "20260529"
    assert tfs["periodType"] == "ptFullPeriod"


def test_decode_wizard_reference_has_expected_config():
    payload = decode_edb_comment(WIZARD_BLOB)
    assert payload["exportConfig"]["defaultLanguage"] == "cn"
    assert payload["exportConfig"]["displayMode"] == "dmIndication"
    assert payload["refreshType"] == 0


# ──────────────────────────────────────────────────────────────────────────────
# Encode → decode round-trip (structural equivalence, not byte-equal — UUIDs
# vary by call and Wind's deflate compressor isn't bit-stable)
# ──────────────────────────────────────────────────────────────────────────────


def test_encode_then_decode_preserves_query():
    blob = encode_edb_comment(
        "M5567876",
        "2024-05-29",
        "2026-05-29",
        freq=5,
        name="中国:GDP:现价:当季值",
        unit="亿元",
        key="c424c367-2598-4e8d-b1f2-8bd2766a9dbe",
    )
    payload = decode_edb_comment(blob)
    assert payload["metric"][0]["code"] == "M5567876"
    assert payload["metric"][0]["freq"] == 5
    assert payload["timeFrameSetting"]["obsFrom"] == "20240529"
    assert payload["timeFrameSetting"]["obsTo"] == "20260529"
    assert payload["metric"][0]["key"] == "c424c367-2598-4e8d-b1f2-8bd2766a9dbe"


def test_encode_accepts_iso_dates():
    blob = encode_edb_comment("M0017142", "2020-01-01", "2025-12-31")
    p = decode_edb_comment(blob)
    assert p["timeFrameSetting"]["obsFrom"] == "20200101"
    assert p["timeFrameSetting"]["obsTo"] == "20251231"


def test_encode_accepts_compact_dates():
    blob = encode_edb_comment("M0017142", "20200101", "20251231")
    p = decode_edb_comment(blob)
    assert p["timeFrameSetting"]["obsFrom"] == "20200101"
    assert p["timeFrameSetting"]["obsTo"] == "20251231"


def test_encode_empty_dates_passes_through():
    blob = encode_edb_comment("M0017142", "", "")
    p = decode_edb_comment(blob)
    assert p["timeFrameSetting"]["obsFrom"] == ""
    assert p["timeFrameSetting"]["obsTo"] == ""


# ──────────────────────────────────────────────────────────────────────────────
# Multi-code = N independent comments (one per cell)
# ──────────────────────────────────────────────────────────────────────────────


def test_encode_multi_returns_one_per_code():
    pairs = encode_edb_multi(
        ["M5567876", "M0017142", "M0000272"],
        "2024-01-01",
        "2026-01-01",
    )
    assert len(pairs) == 3
    for (code, blob) in pairs:
        decoded = decode_edb_comment(blob)
        assert decoded["metric"][0]["code"] == code


def test_each_multi_encode_uses_unique_key():
    pairs = encode_edb_multi(["M5567876", "M0017142"], "2024-01-01", "2026-01-01")
    keys = [decode_edb_comment(b)["metric"][0]["key"] for (_, b) in pairs]
    assert len(set(keys)) == len(keys), "UUIDs must differ across calls"


# ──────────────────────────────────────────────────────────────────────────────
# build_payload sanity (the dict-level helper)
# ──────────────────────────────────────────────────────────────────────────────


def test_build_payload_invariants():
    p = build_payload("M5567876", "2024-01-01", "2026-01-01", freq=5)
    # Required keys per the wizard schema
    assert {"exportConfig", "exportTitleOption", "metric", "refreshType", "timeFrameSetting"} <= p.keys()
    assert isinstance(p["metric"], list) and len(p["metric"]) == 1
    assert p["metric"][0]["code"] == "M5567876"


def test_build_payload_rejects_bad_date():
    with pytest.raises(ValueError):
        build_payload("M5567876", "tomorrow", "")


# ──────────────────────────────────────────────────────────────────────────────
# Structural compatibility with the wizard reference — fields that the DLL
# parser is known to care about must always be present
# ──────────────────────────────────────────────────────────────────────────────


REQUIRED_PATHS = [
    ("metric", 0, "code"),
    ("metric", 0, "freq"),
    ("metric", 0, "key"),
    ("timeFrameSetting", "obsFrom"),
    ("timeFrameSetting", "obsTo"),
    ("timeFrameSetting", "periodType"),
    ("exportConfig", "defaultLanguage"),
    ("exportConfig", "displayMode"),
    ("refreshType",),
]


@pytest.mark.parametrize("path", REQUIRED_PATHS, ids=lambda p: ".".join(map(str, p)))
def test_encoded_payload_has_required_path(path):
    blob = encode_edb_comment("M5567876", "2024-01-01", "2026-01-01")
    payload = decode_edb_comment(blob)
    cur = payload
    for k in path:
        cur = cur[k]
    # k may resolve to falsy values (e.g. 0); we just require the path exists
    assert cur is not None
