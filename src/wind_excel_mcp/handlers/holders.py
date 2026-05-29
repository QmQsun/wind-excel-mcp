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
from ..core.formula import _q, evaluate_scalar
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
    if isinstance(v, str) and v.strip() in ("", "##", "无数据"):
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

    # Determine whether the user wants tradable-only variants
    is_tradable = params.holder_type == "top10_tradable_holder"

    all_rows: list[dict] = []
    for code in codes:
        # Fetch top-10 shareholders individually (rank 1..10)
        for rank in range(1, 11):
            row: dict[str, Any] = {
                "source_code": code,
                "rpt_date": rpt_date,
                "rank": rank,
            }
            try:
                # Use Liq* (tradable) variants when requested
                if is_tradable:
                    name_fn = "S_Holder_LiqName"
                    qty_fn = "S_Holder_LiqQuantity"
                else:
                    name_fn = "S_Holder_Name"
                    qty_fn = "S_Holder_Quantity"

                row["holder_name"] = _safe(evaluate_scalar(
                    f'={name_fn}({_q(code)},{_q(rpt_date)},{rank})',
                    address=f"A{rank}", timeout_s=10.0, session=sess,
                ))
                row["holding_shares"] = _safe(evaluate_scalar(
                    f'={qty_fn}({_q(code)},{_q(rpt_date)},{rank})',
                    address=f"B{rank}", timeout_s=10.0, session=sess,
                ))
                row["holding_ratio"] = _safe(evaluate_scalar(
                    f'=S_Holder_Pct({_q(code)},{_q(rpt_date)},{rank})',
                    address=f"C{rank}", timeout_s=10.0, session=sess,
                ))
                row["share_category"] = _safe(evaluate_scalar(
                    f'=S_Holder_ShareCategory({_q(code)},{_q(rpt_date)},{rank})',
                    address=f"D{rank}", timeout_s=10.0, session=sess,
                ))
            except Exception as e:
                row["_error"] = str(e)

            # Skip empty ranks (e.g. company has < 10 disclosed holders)
            if row.get("holder_name") is None and row.get("holding_shares") is None:
                continue
            all_rows.append(row)

    return all_rows
