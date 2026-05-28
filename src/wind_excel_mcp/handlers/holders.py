"""wind_get_holders handler — top holders / institutional via WSET.

Wind has a WSET table family for ownership: 'TenHolders' (top-10 holders),
'TenTradableHolders' (top-10 tradable), 'FundHolderList' (fund holdings),
'InstitutionalHolder'. We map the simplified holder_type input to the
appropriate WSET table.
"""
from __future__ import annotations

from ..core.converter import ensure_wind_codes
from ..core.excel_app import get_session
from ..core.formula import build_wset_formula, evaluate_spill
from ..core.validators import validate_wind_codes
from ..models.inputs import HoldersInput
from .dataset import _looks_like_header_row, _safe, _to_iso


HOLDER_TABLE_MAP = {
    "top10_holder":          "TenHolders",
    "top10_tradable_holder": "TenTradableHolders",
    "fund_holder":           "FundHolderList",
    "institutional":         "InstitutionalHolder",
}


def _coerce_codes_list(codes: str | list[str]) -> list[str]:
    raw = ensure_wind_codes(codes)
    if isinstance(raw, str):
        raw = [c.strip() for c in raw.split(",") if c.strip()]
    return validate_wind_codes(raw)


def _wset_call(table: str, options: str) -> list[dict]:
    formula = build_wset_formula(table, options)
    block = evaluate_spill(
        formula,
        address="A1",
        expected_rows=2000,
        expected_cols=20,
        timeout_s=60.0,
        session=get_session(),
    )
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
            if isinstance(h, str) and "date" in h.lower():
                v = _to_iso(v)
            else:
                v = _safe(v)
            d[h] = v
        out.append(d)
    return out


def handle_holders(params: HoldersInput) -> list[dict]:
    table = HOLDER_TABLE_MAP.get(params.holder_type)
    if not table:
        raise ValueError(
            f"Unknown holder_type {params.holder_type!r}. Valid: {list(HOLDER_TABLE_MAP)}"
        )

    codes = _coerce_codes_list(params.codes)
    all_rows: list[dict] = []
    for code in codes:
        opts = params.options
        if "windcode=" not in opts.lower():
            opts = (opts + ";" if opts else "") + f"windcode={code}"
        rows = _wset_call(table, opts)
        for r in rows:
            r.setdefault("source_code", code)
        all_rows.extend(rows)
    return all_rows
