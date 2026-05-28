"""Phase 2e — regression test the Excel backend against frozen golden dataset.

Skeleton — fill in once core handlers are working (Phase 2b/2c).

Plan:
  1. Load golden/manifest.json
  2. For each query with backend=windpy + status=ok:
     - Skip EDB (BackendUnsupported on Excel)
     - Skip WSQ-based (not in golden anyway; would test via RTD separately)
     - Invoke the equivalent Excel handler with the manifested args
     - Load corresponding golden parquet
     - Diff field-by-field with threshold:
       * Numeric: relative diff >= 1%, OR absolute >= 0.01 for prices <$1
       * String / categorical: exact match
       * Date alignment: must match (else: time-series misalignment flag)
       * NaN/None: both sides must be NaN/None or both non-NaN
  3. For each flag, attempt to hypothesize cause:
     * Adjustment baseline mismatch (PriceAdj=B vs F)
     * Trading calendar diff (HK Easter handled differently)
     * Corp action between capture and re-run
     * Currency unit (CNY vs HKD etc.)
     * Ticker normalization (5-digit vs 4-digit HK)
     * Data latency / vendor-side revision
  4. Write report: golden/regression_<timestamp>.md

Usage:
    python scripts/regression_excel.py            # all queries
    python scripts/regression_excel.py wsd_a_cs_back  # single query
"""

import json
import pathlib
import sys

REPO = pathlib.Path(__file__).resolve().parent.parent
GOLDEN = REPO / "golden"


def main():
    manifest_path = GOLDEN / "manifest.json"
    if not manifest_path.exists():
        print(f"No golden manifest at {manifest_path}", file=sys.stderr)
        sys.exit(2)
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    queries = manifest.get("queries", [])
    print(f"Loaded {len(queries)} golden queries.")
    print("Regression runner not yet implemented (Phase 2e).")
    print()
    print("Queries:")
    for q in queries:
        print(f"  - {q['query_id']:30s} handler={q.get('handler','?')} status={q.get('status')}")


if __name__ == "__main__":
    main()
