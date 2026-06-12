"""Phase 1b — capture WindPy golden dataset on account A.

Imports wind-mcp handlers directly (sync, no asyncio) and runs them.
Each query result (list[dict] | list | scalar) is saved as parquet + csv +
manifest entry. Re-runnable: existing files are overwritten.

Run from anywhere:
    python scripts/capture_golden.py            # all queries
    python scripts/capture_golden.py wsd_a_cs_back  # one query (smoke test)
"""

from __future__ import annotations

import datetime
import json
import pathlib
import sys
import traceback

REPO = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO / "src"))

import pandas as pd  # noqa: E402

from wind_mcp.handlers.historical import handle_historical  # noqa: E402
from wind_mcp.handlers.snapshot import handle_snapshot  # noqa: E402
from wind_mcp.handlers.dataset import handle_dataset  # noqa: E402
from wind_mcp.handlers.macro import handle_macro  # noqa: E402
from wind_mcp.models.inputs import (  # noqa: E402
    HistoricalInput,
    SnapshotInput,
    DatasetInput,
    MacroInput,
)

GOLDEN = REPO / "golden"
GOLDEN.mkdir(exist_ok=True)

CAPTURE_TS = datetime.datetime.now(datetime.UTC).isoformat(timespec="seconds")


# Each entry: (id, handler, input_cls, kwargs, notes)
QUERIES = [
    # ---- WSD (time series) — 10 queries ----
    ("wsd_a_cs_back", handle_historical, HistoricalInput, dict(
        codes="600030.SH", fields="close,volume,pct_chg",
        begin_date="2026-04-01", end_date="2026-05-23",
        options="PriceAdj=B"),
     "A-share CITIC Sec, backward-adjusted"),

    ("wsd_a_cs_fwd", handle_historical, HistoricalInput, dict(
        codes="600030.SH", fields="close,volume",
        begin_date="2026-04-01", end_date="2026-05-23",
        options="PriceAdj=F"),
     "A-share CITIC Sec, forward-adjusted"),

    ("wsd_a_cs_raw", handle_historical, HistoricalInput, dict(
        codes="600030.SH", fields="close,volume",
        begin_date="2026-04-01", end_date="2026-05-23",
        options=""),
     "A-share CITIC Sec, no adjustment"),

    ("wsd_hk_tencent_back", handle_historical, HistoricalInput, dict(
        codes="0700.HK", fields="close,volume,pct_chg",
        begin_date="2026-04-01", end_date="2026-05-23",
        options="PriceAdj=B"),
     "HK Tencent (4-digit format), backward-adjusted"),

    ("wsd_us_aapl_back", handle_historical, HistoricalInput, dict(
        codes="AAPL.O", fields="close,volume,pct_chg",
        begin_date="2026-04-01", end_date="2026-05-23",
        options="PriceAdj=B"),
     "NASDAQ AAPL, backward-adjusted"),

    ("wsd_us_jpm_back", handle_historical, HistoricalInput, dict(
        codes="JPM.N", fields="close,volume,pct_chg",
        begin_date="2026-04-01", end_date="2026-05-23",
        options="PriceAdj=B"),
     "NYSE JPM, backward-adjusted"),

    ("wsd_jp_toyota_back", handle_historical, HistoricalInput, dict(
        codes="7203.T", fields="close,volume,pct_chg",
        begin_date="2026-04-01", end_date="2026-05-23",
        options="PriceAdj=B"),
     "Japan Toyota, backward-adjusted"),

    ("wsd_multi_single_field", handle_historical, HistoricalInput, dict(
        codes="600030.SH,000001.SZ,0700.HK", fields="close",
        begin_date="2026-04-01", end_date="2026-05-23",
        options="PriceAdj=B"),
     "Multi-code single-field (wide return schema)"),

    ("wsd_weekly_period", handle_historical, HistoricalInput, dict(
        codes="AAPL.O", fields="close,volume",
        begin_date="2026-04-01", end_date="2026-05-23",
        options="PriceAdj=B;Period=W"),
     "Weekly aggregation"),

    ("wsd_fill_previous", handle_historical, HistoricalInput, dict(
        codes="0700.HK", fields="close",
        begin_date="2026-04-01", end_date="2026-05-23",
        options="PriceAdj=B;Fill=Previous"),
     "Fill=Previous gap semantics"),

    # ---- WSS (cross-section) — 2 queries ----
    ("wss_multi_market_snap", handle_snapshot, SnapshotInput, dict(
        codes="600030.SH,0700.HK,AAPL.O,JPM.N,7203.T",
        fields="close,pe_ttm,pb_lf,mkt_cap_ard",
        options="tradeDate=20260523"),
     "Multi-market valuation snapshot"),

    ("wss_a_share_fundamentals", handle_snapshot, SnapshotInput, dict(
        codes="600030.SH,000001.SZ,600519.SH",
        fields="roe_ttm2,profit_ttm,or_ttm",
        options="tradeDate=20260523;unit=1"),
     "A-share fundamentals"),

    # ---- WSET (datasets) — 2 queries ----
    ("wset_csi300_constituents", handle_dataset, DatasetInput, dict(
        table_name="indexconstituent",
        options="date=2026-05-23;windcode=000300.SH"),
     "CSI300 constituents"),

    ("wset_hsi_constituents", handle_dataset, DatasetInput, dict(
        table_name="indexconstituent",
        options="date=2026-05-23;windcode=HSI.HI"),
     "HSI constituents"),

    # ---- EDB (macro) — 1 query ----
    ("edb_cn_gdp_cum", handle_macro, MacroInput, dict(
        codes="M001620326",
        begin_date="2020-01-01", end_date="2026-05-23"),
     "China GDP cumulative current price"),

    # NOTE: tdays / tdaysoffset / tdayscount intentionally omitted.
    # wind-mcp's parse_tdays / parse_tdaysoffset have a pre-existing bug
    # (assumes Data is a flat list[datetime] but WindPy returns
    # list[list[datetime]]). Until that's fixed, no oracle => no regression.
    # See spawn_task: "Fix parse_tdays/parse_tdaysoffset list handling".
]


def save_result(qid: str, result) -> tuple[str, list, list | None]:
    """Save result to disk; return (shape_description, shape_list, columns).

    Stale variants from a previous capture are deleted first — otherwise a
    query that used to return rows but now returns []/scalar leaves its old
    parquet next to the fresh json, and the manifest / regression runner
    would diff against outdated golden rows. Columns come from the
    in-memory DataFrame, never from a file on disk.
    """
    def _unlink_variants():
        for ext in (".parquet", ".csv", ".json"):
            try:
                (GOLDEN / f"{qid}{ext}").unlink()
            except FileNotFoundError:
                pass

    if isinstance(result, list) and result and isinstance(result[0], dict):
        # Write to a temp name FIRST so a failed conversion/write (e.g.
        # pyarrow ArrowInvalid on a mixed float/str column) can't destroy
        # the previous baseline.
        df = pd.DataFrame(result)
        tmp = GOLDEN / f"{qid}.parquet.tmp"
        df.to_parquet(tmp, index=False)
        _unlink_variants()
        tmp.rename(GOLDEN / f"{qid}.parquet")
        df.to_csv(GOLDEN / f"{qid}.csv", index=False, encoding="utf-8-sig")
        return f"DataFrame {df.shape}", list(df.shape), list(df.columns)

    # json paths: serialize first (so a failure can't destroy the old
    # baseline), then swap.
    if isinstance(result, list):
        payload = json.dumps(result, default=str, indent=2, ensure_ascii=False)
        desc, shape = f"list[{len(result)}]", [len(result)]
    else:
        payload = json.dumps({"value": result}, default=str, indent=2,
                             ensure_ascii=False)
        desc, shape = "scalar", [1]
    _unlink_variants()
    (GOLDEN / f"{qid}.json").write_text(payload, encoding="utf-8")
    return desc, shape, None


def main():
    only = sys.argv[1] if len(sys.argv) > 1 else None
    queries = [q for q in QUERIES if (only is None or q[0] == only)]
    if only and not queries:
        print(f"No query with id={only!r}. Available: {[q[0] for q in QUERIES]}")
        sys.exit(2)

    manifest = []
    ok = err = 0
    n = len(queries)
    for i, (qid, handler, input_cls, kwargs, notes) in enumerate(queries, 1):
        print(f"[{i}/{n}] {qid} ... ", end="", flush=True)
        rec = {
            "query_id": qid,
            "backend": "windpy",
            "account": "A",
            "captured_at": CAPTURE_TS,
            "handler": handler.__name__,
            "input_class": input_cls.__name__,
            "args": kwargs,
            "notes": notes,
            "status": None,
            "shape": None,
            "columns": None,
            "error": None,
        }
        try:
            result = handler(input_cls(**kwargs))
            shape_desc, shape, columns = save_result(qid, result)
            rec["status"] = "ok"
            rec["shape"] = shape
            rec["columns"] = columns
            ok += 1
            print(f"OK  {shape_desc}")
        except Exception as e:
            rec["status"] = "error"
            rec["error"] = f"{type(e).__name__}: {e}"
            err += 1
            print(f"ERR {type(e).__name__}: {e}")
            traceback.print_exc()
        manifest.append(rec)

    # Merge with any existing manifest entries we didn't re-run (single-query mode)
    manifest_path = GOLDEN / "manifest.json"
    if only and manifest_path.exists():
        existing = json.loads(manifest_path.read_text(encoding="utf-8"))
        existing_queries = {q["query_id"]: q for q in existing.get("queries", [])}
        for rec in manifest:
            existing_queries[rec["query_id"]] = rec
        manifest = list(existing_queries.values())

    manifest_path.write_text(
        json.dumps({"updated_at": CAPTURE_TS, "queries": manifest},
                   indent=2, default=str, ensure_ascii=False),
        encoding="utf-8",
    )
    print(f"\nDone. OK={ok} ERR={err}. Manifest: {manifest_path}")


if __name__ == "__main__":
    main()
