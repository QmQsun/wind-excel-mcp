"""Fetch the full Wind API Help Center manual (zh-CN) and save to reference/.

API endpoints (no auth):
  GET /apiRefHelp/getMenus?lang=zh-CN
  GET /apiRefHelp/getListByParentId/<parentId>?local=zh-CN

Strategy v2 — full-path slug, no collisions:
  1. Load flat menu list. Identify top-level roots (parentId == None or "0").
  2. DFS from each root, recording the full breadcrumb path on each step.
  3. For every node visited (root, intermediate, or leaf) whose jsonData is
     non-empty, save with slug = path joined by "__".
  4. De-duplicate by node id — if reached via multiple paths, keep the first
     (the one that came from a Chinese-titled root chain).
  5. Persist:
       reference/zh/<slug>.ipynb
       reference/zh/<slug>.md
       reference/zh/<slug>.toc.txt
       reference/zh/_index.json
       reference/zh/_menus.json
       reference/zh/_raw_dump.json
"""

from __future__ import annotations
import sys
sys.stdout.reconfigure(encoding="utf-8")

import json
import re
import time
import urllib.request
from pathlib import Path

BASE = "https://wx.wind.com.cn/ApiHelpCenter/web/apiRefHelp"
REF_DIR = Path(r"C:\Users\znsun\Projects\Wind Excel MCP\wind-excel-mcp\reference\zh")
REF_DIR.mkdir(parents=True, exist_ok=True)


def fetch_json(url: str) -> dict:
    req = urllib.request.Request(url, headers={"User-Agent": "wind-excel-mcp/fetcher"})
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.loads(r.read().decode("utf-8"))


def slugify(parts: list[str]) -> str:
    raw = "__".join(parts)
    safe = re.sub(r'[\\/:*?"<>|]', "_", raw)
    safe = safe.strip().replace(" ", "_")
    if len(safe) > 120:
        safe = safe[:120]
    return safe


def write_outputs(slug: str, title: str, path_str: str, node: dict) -> tuple[Path | None, ...]:
    """Write .md, .ipynb, .toc.txt for a content node."""
    md_path = ipynb_path = toc_path = None
    text_raw = node.get("textData") or ""
    json_raw = node.get("jsonData") or ""
    html_raw = node.get("htmlData") or ""

    if text_raw:
        try:
            parts = json.loads(text_raw)
        except json.JSONDecodeError:
            parts = [text_raw]
        body = "".join(parts) if isinstance(parts, list) else str(parts)
        header = f"# {title}\n\n*Source: Wind ApiHelpCenter zh-CN — `{path_str}`*\n\n---\n\n"
        md_path = REF_DIR / f"{slug}.md"
        md_path.write_text(header + body, encoding="utf-8")

    if json_raw:
        try:
            outer = json.loads(json_raw)
            content_str = outer.get("content") if isinstance(outer, dict) else None
            nb = json.loads(content_str) if content_str else None
        except json.JSONDecodeError:
            nb = None
        if nb is not None:
            ipynb_path = REF_DIR / f"{slug}.ipynb"
            ipynb_path.write_text(json.dumps(nb, ensure_ascii=False, indent=1), encoding="utf-8")

    if html_raw:
        try:
            toc = json.loads(html_raw)
        except json.JSONDecodeError:
            toc = [html_raw]
        toc_path = REF_DIR / f"{slug}.toc.txt"
        toc_path.write_text(
            "\n".join(str(t) for t in (toc if isinstance(toc, list) else [toc])),
            encoding="utf-8")

    return md_path, ipynb_path, toc_path


def main():
    print("→ getMenus zh-CN")
    menus = fetch_json(f"{BASE}/getMenus?lang=zh-CN")["data"]
    print(f"  {len(menus)} flat nodes")
    title_of = {n["id"]: n["title"] for n in menus}

    # Roots: parentId is None or "0"
    roots = [n for n in menus if not n.get("parentId") or n["parentId"] == "0"]
    print(f"  {len(roots)} top-level roots")

    # We can also recurse through ids that getMenus didn't surface as parents
    # (i.e. trust getListByParentId to enumerate). DFS with path.
    visited_ids: set[str] = set()
    saved_leaves: list[dict] = []
    raw_dump: dict = {"updated_at": time.strftime("%Y-%m-%dT%H:%M:%S"), "by_id": {}}

    def dfs(node_id: str, path: list[str]):
        if node_id in visited_ids:
            return
        visited_ids.add(node_id)
        try:
            j = fetch_json(
                f"{BASE}/getListByParentId/{node_id}?local=zh-CN&_={int(time.time()*1000)}"
            )
        except Exception as e:
            print(f"  ERR {node_id}: {e}")
            return
        children = j.get("data") or []
        for c in children:
            cid = c["id"]
            cpath = path + [c.get("title") or cid[:8]]
            json_chars = len(c.get("jsonData") or "")
            text_chars = len(c.get("textData") or "")
            if (json_chars or text_chars) and cid not in raw_dump["by_id"]:
                slug = slugify(cpath)
                path_str = " > ".join(cpath)
                md, ipynb, toc = write_outputs(slug, c.get("title") or "", path_str, c)
                saved_leaves.append({
                    "slug": slug,
                    "id": cid,
                    "title": c.get("title"),
                    "path": path_str,
                    "json_chars": json_chars,
                    "text_chars": text_chars,
                    "md": str(md) if md else None,
                    "ipynb": str(ipynb) if ipynb else None,
                    "toc": str(toc) if toc else None,
                })
                raw_dump["by_id"][cid] = {"path": path_str, "node": c}
            dfs(cid, cpath)

    for r in roots:
        dfs(r["id"], [r["title"]])

    (REF_DIR / "_raw_dump.json").write_text(
        json.dumps(raw_dump, ensure_ascii=False, indent=2), encoding="utf-8")
    (REF_DIR / "_index.json").write_text(
        json.dumps({"updated_at": raw_dump["updated_at"], "leaves": saved_leaves},
                   ensure_ascii=False, indent=2), encoding="utf-8")
    (REF_DIR / "_menus.json").write_text(
        json.dumps(menus, ensure_ascii=False, indent=2), encoding="utf-8")

    total_md = sum(l['text_chars'] for l in saved_leaves)
    total_ipynb = sum(l['json_chars'] for l in saved_leaves)
    print(f"\n✅ Saved {len(saved_leaves)} unique leaves under {REF_DIR}")
    print(f"   total text (.md): {total_md:,} chars")
    print(f"   total jsonData (.ipynb): {total_ipynb:,} chars")


if __name__ == "__main__":
    main()
