"""Re-derive reference/zh/*.md from _raw_dump.json using JSONDecoder.raw_decode.

textData is multi-JSON-value: '[...real cells...][]' or with whitespace.
The single-pass json.loads fails with 'Extra data'. raw_decode handles it.
"""

from __future__ import annotations
import sys
sys.stdout.reconfigure(encoding="utf-8")

import json
import re
from pathlib import Path

REF_DIR = Path(r"C:\Users\znsun\Projects\Wind Excel MCP\wind-excel-mcp\reference\zh")
DUMP = REF_DIR / "_raw_dump.json"
INDEX = REF_DIR / "_index.json"


def parse_multi_json(s: str) -> list:
    """Parse Wind's textData/htmlData. Two known formats:
      1. JSON-array literal (sometimes concatenated, e.g. '[...][...]')
         — use raw_decode loop and flatten lists.
      2. Bare markdown string (no JSON wrapping) — return as a single cell.
    """
    out = []
    if not s:
        return out
    # Heuristic: if it doesn't start with '[' or '{', it's bare markdown.
    head = s.lstrip()
    if not head.startswith(("[", "{", '"')):
        return [s]
    dec = json.JSONDecoder()
    idx = 0
    parsed_any = False
    while idx < len(s):
        try:
            obj, end = dec.raw_decode(s, idx)
        except json.JSONDecodeError:
            break
        parsed_any = True
        if isinstance(obj, list):
            out.extend(obj)
        else:
            out.append(str(obj))
        idx = end
        while idx < len(s) and s[idx] in " \t\n\r":
            idx += 1
    if not parsed_any:
        # Fell through to nothing — treat the whole thing as one cell so the
        # caller still gets the content.
        return [s]
    return out


def slugify(parts: list[str]) -> str:
    raw = "__".join(parts)
    safe = re.sub(r'[\\/:*?"<>|]', "_", raw)
    safe = safe.strip().replace(" ", "_")
    if len(safe) > 120:
        safe = safe[:120]
    return safe


def main():
    dump = json.loads(DUMP.read_text(encoding="utf-8"))
    leaves = []
    for nid, info in dump["by_id"].items():
        node = info["node"]
        path = info["path"]
        title = node.get("title") or ""
        parts = path.split(" > ")
        slug = slugify(parts)
        text_raw = node.get("textData") or ""
        cells = parse_multi_json(text_raw)
        body = "".join(cells)
        header = (
            f"# {title}\n\n"
            f"*Source: Wind ApiHelpCenter zh-CN — `{path}`*\n\n"
            f"*Cells: {len(cells)} · Chars: {len(body):,}*\n\n"
            f"---\n\n"
        )
        md_path = REF_DIR / f"{slug}.md"
        md_path.write_text(header + body, encoding="utf-8")
        leaves.append({
            "slug": slug,
            "id": nid,
            "title": title,
            "path": path,
            "cells": len(cells),
            "md_chars": len(body),
            "md": str(md_path),
        })

    # Sort by size desc and rewrite index
    leaves.sort(key=lambda x: -x["md_chars"])
    INDEX.write_text(json.dumps({
        "updated_at": dump["updated_at"],
        "leaves": leaves,
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    total = sum(l["md_chars"] for l in leaves)
    print(f"✅ Re-derived {len(leaves)} .md files; total {total:,} chars of markdown")
    print(f"   index → {INDEX}")
    print("\nTop 12:")
    for l in leaves[:12]:
        print(f"  {l['md_chars']:>7,} chars  ({l['cells']:>5} cells)  {l['path']}")


if __name__ == "__main__":
    main()
