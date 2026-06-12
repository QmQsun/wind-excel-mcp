"""wind_run_screen + wind_dynamic_screen."""
from __future__ import annotations

from typing import Any, Callable

from ..core.exceptions import BackendUnsupported
from ..models.inputs import DynamicScreenInput, ScreenInput, SnapshotInput
from .snapshot import handle_snapshot


def handle_screen(params: ScreenInput) -> list[dict]:
    """WEQS — saved screening scheme. NOT programmatically supported.

    A saved scheme (e.g. ``=@WEQS("MACD 低位金叉")``) returns its full grid only
    in the user's INTERACTIVE Excel, driven by Excel's own UI calc loop. We
    cannot reproduce that via COM:

      - single-cell ``=WEQS(name,"")`` returns only the anchor (1 row of N)
      - forcing the full grid (FormulaArray over the region, or a
        ``cols=N;rows=M`` size hint + ``CalculateFull``) reliably CRASHES the
        host Excel with an RPC failure — verified twice live on 2026-05-29,
        killing the user's running Wind-connected Excel both times.

    WEQS is an interactive screener, not a fetch-and-fill UDF; it depends on the
    UI calc loop and is hostile to programmatic CalculateFull. We therefore do
    NOT drive it. Users should run their saved screen in the Wind terminal and
    feed the resulting codes to wind_dynamic_screen / wind_get_snapshot.
    """
    raise BackendUnsupported(
        "WEQS (saved screening schemes) cannot be driven programmatically via "
        "the Excel COM bridge. A saved scheme spills its full result only in "
        "interactive Excel; forcing it via CalculateFull crashes the host Excel "
        "(verified twice, 2026-05-29). Run the saved screen manually in the Wind "
        "terminal, then pass the matched codes to wind_dynamic_screen "
        "(universe='codes:600030.SH,000001.SZ,...') or wind_get_snapshot.",
        suggestion="wind_dynamic_screen",
    )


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
        # Sort numeric values first, then strings (each group internally
        # sorted, honoring rank_descending), then None/other LAST regardless
        # of direction. Two separate groups because mixed str/float keys
        # raise TypeError, and a single reverse= on a (is_none, value) tuple
        # key would put None rows FIRST when descending. Strings still sort
        # (lexically) so rank_by on a text field (sec_name, industry_sw)
        # keeps working.
        def _group(r: dict):
            v = r.get(params.rank_by)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return 0
            if isinstance(v, str):
                return 1
            return 2

        nums = [r for r in rows if _group(r) == 0]
        strs = [r for r in rows if _group(r) == 1]
        rest = [r for r in rows if _group(r) == 2]
        nums.sort(key=lambda r: r.get(params.rank_by), reverse=params.rank_descending)
        strs.sort(key=lambda r: r.get(params.rank_by), reverse=params.rank_descending)
        rows = nums + strs + rest

    if params.top_n is not None:
        rows = rows[: params.top_n]
    return rows
