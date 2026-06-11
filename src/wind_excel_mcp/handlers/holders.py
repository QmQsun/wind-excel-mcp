"""wind_get_holders — top shareholders via per-rank UDFs.

Wind Excel exposes shareholder data through per-stock UDFs with POSITIONAL
arguments (date as a string is the 2nd positional, rank as 3rd):

  =S_Holder_Top10Pct(code, "YYYYMMDD")              total top-10 pct (~49% for 600030.SH)
  =S_Holder_Top10Quantity(code, "YYYYMMDD")          total top-10 shares
  =S_Holder_Pct(code, "YYYYMMDD", rank)              pct of the N-th largest
  =S_Holder_Name(code, "YYYYMMDD", rank)             name of the N-th largest
  =S_Holder_Quantity(code, "YYYYMMDD", rank)         shares of the N-th largest
  =S_Holder_ShareCategory(code, "YYYYMMDD", rank)    category (A/H/restricted)
  =S_Holder_Num(code, "YYYYMMDD")                    total holder count

`rptDate=` options-string form returns '##' (effectively malformed) — Wind's
S_Holder_* family is positional, NOT options-keyed. Verified 2026-05-29.
"""
from __future__ import annotations

from datetime import date, timedelta
from typing import Any

from ..core.converter import ensure_wind_codes
from ..core.excel_app import get_session
from ..core.formula import _classify_cell_text, _q, evaluate_batch
from ..core.validators import validate_wind_codes
from ..models.inputs import HoldersInput


def _most_recent_quarter_end() -> str:
    today = date.today()
    candidates = [
        date(today.year, 3, 31), date(today.year, 6, 30),
        date(today.year, 9, 30), date(today.year, 12, 31),
        date(today.year - 1, 12, 31),
    ]
    return max(d for d in candidates if d < today).strftime("%Y%m%d")


def _coerce_codes_list(codes: str | list[str]) -> list[str]:
    raw = ensure_wind_codes(codes)
    if isinstance(raw, str):
        raw = [c.strip() for c in raw.split(",") if c.strip()]
    return validate_wind_codes(raw)


def _safe(v: Any) -> Any:
    if v is None:
        return None
    if isinstance(v, str):
        s = v.strip()
        if s in ("", "##"):
            return None
        # evaluate_batch returns error/pending cells as their raw text
        # ('无法读取数据!', '参数错误', 'Fetching...', ...) — never holder data.
        if _classify_cell_text(s) != "ready":
            return None
    return v


def _extract_rpt_date(options: str | None) -> str:
    """Pull rptDate=YYYYMMDD from options string; else default."""
    if not options:
        return _most_recent_quarter_end()
    for kv in options.split(";"):
        if "=" in kv:
            k, _, v = kv.partition("=")
            if k.strip().lower() in ("rptdate", "reportdate", "date"):
                d = v.strip().replace("-", "")
                if d:
                    return d
    return _most_recent_quarter_end()


def handle_holders(params: HoldersInput) -> list[dict]:
    if params.holder_type not in ("top10_holder", "top10_tradable_holder"):
        from ..core.exceptions import BackendUnsupported
        raise BackendUnsupported(
            f"holder_type {params.holder_type!r} not yet wired to per-stock UDFs; "
            f"only 'top10_holder' is implemented for the Wind Excel addin. "
            f"For fund holdings, query the holding fund symbol's positions via WSS.",
            suggestion="top10_holder",
        )

    codes = _coerce_codes_list(params.codes)
    rpt_date = _extract_rpt_date(params.options)
    sess = get_session()

    # Determine whether the user wants tradable-only variants. All four
    # columns must come from the SAME list — rank N of the tradable list and
    # rank N of the all-shares list are generally different holders.
    # s_holder_liqpct = 流通股东持股比例 (pct of tradable share capital).
    is_tradable = params.holder_type == "top10_tradable_holder"
    name_fn = "S_Holder_LiqName" if is_tradable else "S_Holder_Name"
    qty_fn = "S_Holder_LiqQuantity" if is_tradable else "S_Holder_Quantity"
    pct_fn = "s_holder_liqpct" if is_tradable else "S_Holder_Pct"
    cat_fn = "S_Holder_LiqShareCategory" if is_tradable else "S_Holder_ShareCategory"

    # Build all per-rank formulas up front, then evaluate in ONE batch
    # (single clear/calc/poll) instead of 40 sequential scalar calls per code.
    # Layout: col A=name, B=shares, C=pct, D=category; each code gets an
    # 11-row stripe (10 ranks + 1 gap) so codes never collide.
    cols = {"holder_name": "A", "holding_shares": "B",
            "holding_ratio": "C", "share_category": "D"}
    fns = {"holder_name": name_fn, "holding_shares": qty_fn,
           "holding_ratio": pct_fn, "share_category": cat_fn}

    formulas: dict[str, str] = {}
    addr_index: dict[str, tuple[str, int, str]] = {}  # addr -> (code, rank, key)
    for ci, code in enumerate(codes):
        for rank in range(1, 11):
            excel_row = ci * 11 + rank
            for key, col in cols.items():
                addr = f"{col}{excel_row}"
                formulas[addr] = f'={fns[key]}({_q(code)},{_q(rpt_date)},{rank})'
                addr_index[addr] = (code, rank, key)

    # 40 UDFs/code at ~0.1s settle each → generous 15s/code cap.
    values = evaluate_batch(
        formulas, timeout_s=max(15.0, 8.0 * len(codes)), session=sess
    )

    # Reassemble into per-(code, rank) rows
    rows_by_key: dict[tuple[str, int], dict[str, Any]] = {}
    for addr, (code, rank, key) in addr_index.items():
        row = rows_by_key.setdefault(
            (code, rank),
            {"source_code": code, "rpt_date": rpt_date, "rank": rank},
        )
        row[key] = _safe(values.get(addr))

    all_rows: list[dict] = []
    for code in codes:
        for rank in range(1, 11):
            row = rows_by_key[(code, rank)]
            # Skip empty ranks (e.g. company has < 10 disclosed holders)
            if row.get("holder_name") is None and row.get("holding_shares") is None:
                continue
            all_rows.append(row)

    return all_rows
