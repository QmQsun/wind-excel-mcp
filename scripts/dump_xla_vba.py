"""Reproducibly extract VBA source from password-protected WindFunc.xla.

The xla password protects only the in-Excel VBA editor view. The VBA source is
stored as MS-OVBA-compressed streams inside the OLE2 compound document — those
streams can be decompressed without the password. `oletools.olevba.VBA_Parser`
does exactly that.

Usage:
    pip install oletools
    python scripts/dump_xla_vba.py [path/to/WindFunc.xla] [output_dir]

Defaults:
    src = C:\\Wind\\Wind.NET.Client\\WindNET\\DataBrowse\\XLA\\WindFunc.xla
    out = reference/xla/

This was the key unlock for EDB resurrection (2026-05-29 overnight session) —
see reference/xla/INDEX.md for findings.
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

DEFAULT_SRC = r"C:\Wind\Wind.NET.Client\WindNET\DataBrowse\XLA\WindFunc.xla"
DEFAULT_OUT = Path(__file__).parent.parent / "reference" / "xla"


def main() -> int:
    from oletools.olevba import VBA_Parser  # type: ignore

    src = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_SRC
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else DEFAULT_OUT
    out.mkdir(parents=True, exist_ok=True)

    if not os.path.exists(src):
        print(f"source not found: {src}", file=sys.stderr)
        return 1

    vp = VBA_Parser(src)
    print(f"detect_vba_macros: {vp.detect_vba_macros()}")

    total_lines = 0
    n_modules = 0
    for (_filename, _stream_path, vba_filename, vba_code) in vp.extract_all_macros():
        safe = vba_filename.replace("/", "_").replace(chr(92), "_")
        low = safe.lower()
        if not (low.endswith(".bas") or low.endswith(".cls") or low.endswith(".frm")):
            safe += ".bas"
        target = out / safe
        text = vba_code if isinstance(vba_code, str) else vba_code.decode("latin-1", errors="replace")
        target.write_text(text, encoding="utf-8")
        lines = text.count("\n")
        total_lines += lines
        n_modules += 1
        print(f"  + {vba_filename:45s}  lines={lines:6d}  -> {target.name}")

    vp.close()
    print(f"\nTotal modules: {n_modules}")
    print(f"Total LOC   : {total_lines}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
