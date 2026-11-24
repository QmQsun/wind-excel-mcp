"""EDB cell-comment codec.

Wind's `=EDB()` Excel UDF takes zero arguments. Its parameters arrive through
the cell's COMMENT — a base64-encoded ZIP whose single entry is a deflate-
compressed JSON payload describing the query. See `reference/xla/INDEX.md` for
the schema decoded from the wizard-generated comment of a real M5567876 cell.

This module exposes:

    encode_edb_comment(code, begin_date, end_date, …) -> str
        Build a comment payload that the Wind add-in's WDF.dll!WindEDB
        function will accept.

    decode_edb_comment(blob_b64) -> dict
        Reverse — used in unit tests and to inspect existing cells.

Both round-trip against the wizard-emitted reference blob in
`tests/fixtures/edb_wizard_M5567876.b64`.
"""
from __future__ import annotations

import base64
import json
import struct
import uuid
import zlib
from typing import Iterable

# ──────────────────────────────────────────────────────────────────────────────
# Encoder
# ──────────────────────────────────────────────────────────────────────────────


def _yyyymmdd(s: str) -> str:
    """Accept '2024-05-29' / '20240529' / '2024/5/29' → '20240529'."""
    s = s.strip()
    if not s:
        return ""
    digits = "".join(c for c in s if c.isdigit())
    if len(digits) == 8:
        return digits
    if len(digits) == 6:  # YYMMDD — rare; assume 20xx
        return "20" + digits
    raise ValueError(f"cannot parse date: {s!r}")


def build_payload(
    code: str,
    begin_date: str,
    end_date: str,
    *,
    freq: int = 0,
    name: str = "",
    en_name: str = "",
    unit: str = "",
    en_unit: str = "",
    is_asc: bool = False,
    data_digits: int = 2,
    last_obs: int = 0,
    period_type: str = "ptFullPeriod",
    last_type: str = "ltObservations",
    refresh_type: int = 0,
    display_mode: str = "dmIndication",
    default_language: str = "cn",
    key: str | None = None,
    indicator_begin_date: str = "19700101",
    rt_name: bool = False,
) -> dict:
    """Build the EDB query JSON dict.

    `begin_date` / `end_date` define the QUERY window (timeFrameSetting.obsFrom/obsTo).
    `indicator_begin_date` is METADATA about the indicator itself (the wizard
    pulls this from Wind's catalog; we default to "19700101" which is
    earlier than any real Wind EDB indicator). Putting a future date here
    triggers `error:Parse data error` from WDF.dll.

    `rt_name=True` asks Wind to resolve the indicator's catalog name itself
    (metric.rtName + exportConfig.infoKeepUpdate=1), so `name` can be a stub.
    """
    begin = _yyyymmdd(begin_date) if begin_date else ""
    end = _yyyymmdd(end_date) if end_date else ""

    return {
        "exportConfig": {
            "blankTo": 1,
            "blankValue": "0",
            "defaultLanguage": default_language,
            "displayMode": display_mode,
            "infoKeepUpdate": 1 if rt_name else 0,
            "isAsc": is_asc,
            "isHideBlank": True,
            "useLunar": False,
        },
        "exportTitleOption": {
            "allTitleElements": False,
            "country": False,
            "description": True,
            "frequency": True,
            "identifier": True,
            "sample": False,
            "selectedTitleKeyList": ["restoreName", "freq", "unit", "code", "source"],
            "source": True,
            "tableName": False,
            "units": True,
            "updateDate": False,
        },
        "metric": [
            {
                "_dataDigits": data_digits,
                "beginDate": indicator_begin_date,  # indicator metadata, NOT query
                "changeRecord": [],
                "code": code,
                "enName": en_name,
                "enUnit": en_unit,
                "expanded": False,
                "extractTag": True,
                "freq": freq,
                "groupTag": False,
                "key": key or str(uuid.uuid4()),
                "name": name or code,
                "parentId": 0,
                "restore": False,
                "rtName": rt_name,
                "unit": unit,
            }
        ],
        "refreshType": refresh_type,
        "timeFrameSetting": {
            "checkValid": False,
            "lastObs": last_obs,
            "lastType": last_type,
            "obsFrom": begin,
            "obsStartAt": begin,
            "obsTo": end,
            "periodType": period_type,
        },
    }


# Wind's WDF.dll EDB parser expects the deflate-decompressed stream to start
# with an 8-byte header before the JSON body:
#   bytes 0..3:  function tag, null-padded to 4 ("EDB\x00")
#   bytes 4..7:  little-endian uint32 flag/version = 0x0000000A (constant
#                across all observed wizard payloads — likely "JSON, v1")
# Validated against Book1.xlsx wizard output for M5567876.
_EDB_HEADER = b"EDB\x00" + (10).to_bytes(4, "little")


def _pack_zip(json_bytes: bytes) -> bytes:
    """Wrap the EDB-tagged JSON body into a Wind-compatible ZIP container.

    Wind's wizard emits a ZIP local file header with general-purpose bit 3
    set (data descriptor follows the data), filename `"0"`, then central
    directory + EOCD. We mirror that layout exactly — empirically verified
    via Book1.xlsx round-trip.

    The single ZIP entry's payload is `_EDB_HEADER + json_bytes`, then
    deflate-compressed.
    """
    body = _EDB_HEADER + json_bytes
    name = b"0"
    # raw deflate (wbits=-15 → no zlib header / no adler)
    co = zlib.compressobj(6, zlib.DEFLATED, -15)
    deflated = co.compress(body) + co.flush()
    crc = zlib.crc32(body) & 0xFFFFFFFF
    csize, usize = len(deflated), len(body)

    # Local file header — flag=0x0808 (bit 11 utf-8 name; bit 3 data desc)
    lfh = (
        struct.pack(
            "<IHHHHHIIIHH",
            0x04034B50,  # signature
            20,           # version-needed
            0x0808,       # gp bit flag (utf-8 + data descriptor)
            8,            # method = deflate
            0,            # last-mod time
            0,            # last-mod date
            0,            # crc (deferred — bit-3 mode)
            0,            # csize (deferred)
            0,            # usize (deferred)
            len(name),    # filename length
            0,            # extra length
        )
        + name
    )

    # Data descriptor (signature optional but Wind includes it)
    dd = struct.pack("<IIII", 0x08074B50, crc, csize, usize)

    # Central directory header
    cdh = (
        struct.pack(
            "<IHHHHHHIIIHHHHHII",
            0x02014B50,   # signature
            20,           # version-made
            20,           # version-needed
            0x0808,       # gp bit flag
            8,            # method
            0, 0,         # last-mod time/date
            crc, csize, usize,
            len(name),    # filename length
            0, 0,         # extra / comment
            0, 0,         # disk / internal-attrs
            0, 0,         # external-attrs / local-header-offset
        )
        + name
    )

    eocd = struct.pack(
        "<IHHHHIIH",
        0x06054B50,   # signature
        0, 0,         # this-disk / cd-disk
        1, 1,         # entries-this-disk / entries-total
        len(cdh),     # cd size
        len(lfh) + len(deflated) + len(dd),  # cd offset (from file start)
        0,            # comment length
    )

    return lfh + deflated + dd + cdh + eocd


def encode_edb_comment(
    code: str,
    begin_date: str,
    end_date: str,
    **kwargs,
) -> str:
    """Encode an EDB query as a base64 comment string ready for `cell.AddComment`.

    Args:
        code: EDB indicator (e.g. "M5567876")
        begin_date: YYYY-MM-DD or YYYYMMDD; empty → no start bound
        end_date:   YYYY-MM-DD or YYYYMMDD; empty → no end bound
        **kwargs:   passed to `build_payload` (freq, name, unit, …)
    """
    payload = build_payload(code, begin_date, end_date, **kwargs)
    json_bytes = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    zip_bytes = _pack_zip(json_bytes)
    return base64.b64encode(zip_bytes).decode("ascii")


def encode_edb_multi(
    codes: Iterable[str],
    begin_date: str,
    end_date: str,
    **kwargs,
) -> list[tuple[str, str]]:
    """Encode N EDB codes as N independent (code, b64_comment) pairs.

    EDB spills two columns (date + value) per code. The Wind side-effect writer
    operates on a single-code payload; multi-code packing into one comment is
    not the documented path. Caller should place each comment on its own
    formula cell with adequate row clearance.
    """
    out: list[tuple[str, str]] = []
    for c in codes:
        out.append((c, encode_edb_comment(c, begin_date, end_date, **kwargs)))
    return out


# ──────────────────────────────────────────────────────────────────────────────
# Decoder (for tests / inspection)
# ──────────────────────────────────────────────────────────────────────────────


def decode_edb_comment(blob_b64: str) -> dict:
    """Parse a wizard-generated comment back to the original dict.

    Tolerant of ZIPs that lack a central directory (some Wind versions ship
    only the local file header + data + data descriptor).
    """
    data = base64.b64decode(blob_b64)
    if data[:4] != b"PK\x03\x04":
        raise ValueError("not a ZIP container (missing local-file-header sig)")

    # Read LFH
    (_sig, _ver, flag, method, _mt, _md, _crc, _csize, _usize, fnlen, exlen) = struct.unpack(
        "<IHHHHHIIIHH", data[:30]
    )
    payload_start = 30 + fnlen + exlen
    # Whether or not size is in header, streaming-decompress to be safe
    if method != 8:
        raise ValueError(f"unsupported compression method {method}")

    d = zlib.decompressobj(-15)
    raw = d.decompress(data[payload_start:]) + d.flush()

    # Strip the 8-byte EDB header ("EDB\x00" + uint32 flag); tolerate variants
    # where Wind ever ships a different tag (WSD/WSS/…) — caller just gets the
    # JSON body either way.
    if len(raw) >= 8 and raw[3] == 0:
        body = raw[8:]
    else:
        body = raw
    return json.loads(body.decode("utf-8"))


# ──────────────────────────────────────────────────────────────────────────────
# Quick CLI for manual round-trip checks
# ──────────────────────────────────────────────────────────────────────────────


def _main() -> None:  # pragma: no cover
    import sys, pprint

    if len(sys.argv) < 2 or sys.argv[1] == "--help":
        print(
            "usage:\n"
            "  python -m wind_excel_mcp.core.edb_codec decode <b64>\n"
            "  python -m wind_excel_mcp.core.edb_codec encode <code> <begin> <end>\n",
            file=sys.stderr,
        )
        sys.exit(1)

    if sys.argv[1] == "decode":
        pprint.pp(decode_edb_comment(sys.argv[2]))
    elif sys.argv[1] == "encode":
        print(encode_edb_comment(sys.argv[2], sys.argv[3], sys.argv[4]))
    else:
        sys.exit(1)


if __name__ == "__main__":  # pragma: no cover
    _main()
