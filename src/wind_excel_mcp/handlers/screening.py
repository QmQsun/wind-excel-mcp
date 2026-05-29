"""wind_run_screen + wind_dynamic_screen."""
from __future__ import annotations

from typing import Any, Callable

from ..core.formula import _q, evaluate_spill
from ..core.excel_app import get_session
from ..models.inputs import DynamicScreenInput, ScreenInput, SnapshotInput
from .snapshot import handle_snapshot
from .dataset import _looks_like_header_row, _safe


def handle_screen(params: ScreenInput) -> list[dict]:
    """WEQS — saved screening scheme.

    Schemes are bound to the running Wind account. We attempt; if no result,
    return empty.
    """
    formula = f'=WEQS({_q(params.filter_name)},"")'
    # Tight 20s cap: WEQS schemes are account-bound; an unknown filter_name
    # hangs at 'Fetching...' indefinitely otherwise, poisoning the session.
    block = evaluate_spill(
        formula,
        address="A1",
        expected_rows=10_000,
        expected_cols=10,
        timeout_s=20.0,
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
    return [
        {h: _safe(r[i] if i < len(r) else None) for i, h in enumerate(headers)}
        for r in body if r
    ]


# ──────────────────────────────────────────────────────────────────────────────
# Dynamic screen (WSS + in-memory filter)
# ──────────────────────────────────────────────────────────────────────────────


def _today_iso() -> str:
    from datetime import datetime
    return datetime.now().strftime("%Y-%m-%d")


def _resolve_universe(universe: str) -> list[str]:
    prefix, _, value = universe.partition(":")
    value = value.strip()
    if prefix == "codes":
        return [c.strip() for c in value.split(",") if c.strip()]
    if prefix == "index":
        from .dataset import handle_dataset
        from ..models.inputs import DatasetInput
        rows = handle_dataset(
            DatasetInput(
                table_name="IndexConstituent",
                options=f"date={_today_iso()};windcode={value}",
            )
        )
        return [r.get("wind_code") for r in rows if r.get("wind_code")]
    if prefix == "sector":
        from .dataset import handle_dataset
        from ..models.inputs import DatasetInput
        rows = handle_dataset(
            DatasetInput(
                table_name="SectorConstituent",
                options=f"date={_today_iso()};sectorid={value}",
            )
        )
        return [r.get("wind_code") for r in rows if r.get("wind_code")]
    raise ValueError(f"Unknown universe prefix: {prefix!r}")


def _make_predicate(f: dict) -> Callable[[dict], bool]:
    field = f["field"]
    op = f["op"].lower()
    value = f["value"]

    def get(r: dict) -> Any:
        return r.get(field)

    if op in ("gt", "gte", "lt", "lte", "eq", "neq"):
        def pred(r: dict) -> bool:
            v = get(r)
            if v is None:
                return False
            try:
                vf = float(v)
                cmp = float(value)
            except (TypeError, ValueError):
                if op == "eq":
                    return v == value
                if op == "neq":
                    return v != value
                return False
            return {"gt": vf > cmp, "gte": vf >= cmp, "lt": vf < cmp,
                    "lte": vf <= cmp, "eq": vf == cmp, "neq": vf != cmp}[op]
        return pred
    if op == "between":
        lo, hi = float(value[0]), float(value[1])
        def between(r: dict) -> bool:
            v = get(r)
            if v is None:
                return False
            try:
                return lo <= float(v) <= hi
            except (TypeError, ValueError):
                return False
        return between
    if op == "in":
        s = set(value)
        return lambda r: get(r) in s
    raise ValueError(f"Unknown filter op: {op!r}")


def handle_dynamic_screen(params: DynamicScreenInput) -> list[dict]:
    codes = _resolve_universe(params.universe)
    if not codes:
        return []

    rows: list[dict] = []
    chunk_size = 500
    for i in range(0, len(codes), chunk_size):
        chunk = codes[i : i + chunk_size]
        snap = handle_snapshot(
            SnapshotInput(
                codes=chunk,
                fields=params.fields,
                options="",
                response_format=params.response_format,
            )
        )
        rows.extend(snap)

    if params.filters:
        for f in params.filters:
            pred = _make_predicate(f)
            rows = [r for r in rows if pred(r)]

    if params.rank_by:
        rows.sort(
            key=lambda r: (r.get(params.rank_by) is None, r.get(params.rank_by) or 0),
            reverse=params.rank_descending,
        )

    if params.top_n is not None:
        rows = rows[: params.top_n]
    return rows
