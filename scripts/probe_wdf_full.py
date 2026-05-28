"""Full dump of WDF.dll exports + analysis of Wind.Addin.Framework.dll."""

import sys
sys.stdout.reconfigure(encoding="utf-8")

import pefile
import os
import re
from collections import Counter

WDF = r"C:\Wind\Wind.NET.Client\WindNET\x64\WDF.dll"
WAF_CANDIDATES = [
    r"C:\Wind\Wind.NET.Client\WindNET\x64\Wind.Addin.Framework.dll",
    r"C:\Wind\Wind.NET.Client\WindNET\Wind.Addin.Framework.dll",
    r"C:\Wind\Wind.NET.Client\Wind.Addin.Framework.dll",
]


def dump(pe_path: str, max_show: int = 200):
    if not os.path.exists(pe_path):
        print(f"\nNOT FOUND: {pe_path}")
        return
    print(f"\n{'='*80}")
    print(f"  {pe_path}")
    print(f"  size: {os.path.getsize(pe_path):,} bytes")
    print('='*80)
    pe = pefile.PE(pe_path, fast_load=True)
    pe.parse_data_directories(directories=[
        pefile.DIRECTORY_ENTRY['IMAGE_DIRECTORY_ENTRY_EXPORT'],
    ])
    if not hasattr(pe, "DIRECTORY_ENTRY_EXPORT") or pe.DIRECTORY_ENTRY_EXPORT is None:
        print("  no export directory")
        pe.close()
        return
    names = []
    for sym in pe.DIRECTORY_ENTRY_EXPORT.symbols:
        if sym.name is None:
            names.append(f"<ord#{sym.ordinal}>")
        else:
            names.append(sym.name.decode("ascii", errors="replace"))
    print(f"  total exports: {len(names)}")

    # Cluster by prefix (first underscore-separated token, e.g. F_EstCS, F_Fina, etc.)
    prefix_counter = Counter()
    for n in names:
        # take prefix up to second underscore or first digit
        m = re.match(r"^([A-Za-z_]+?)(?:_\d|_[A-Z][a-z])", n)
        if m:
            prefix_counter[m.group(1)] += 1
        else:
            prefix_counter[n] += 1
    print(f"  top prefixes:")
    for pfx, c in prefix_counter.most_common(15):
        print(f"    {pfx:35s} {c}")

    print(f"\n  Full export list ({len(names)} symbols):")
    for i, n in enumerate(names[:max_show]):
        print(f"    [{i:3d}] {n}")
    if len(names) > max_show:
        print(f"    ... ({len(names)-max_show} more)")

    # Search for data-API keywords
    print(f"\n  Hits on data-API keywords:")
    KWS = ["WSD", "WSS", "WSI", "WST", "WSQ", "WSET", "WSES", "WSEE",
           "WEQS", "WPF", "WPS", "WPD", "EDB", "TDays", "Auth", "Login",
           "Logon", "Connect", "Batch", "Func", "RTD", "RTQ", "RealTime",
           "Subscribe", "Init", "Start", "Quit", "Cancel"]
    for kw in KWS:
        hits = [n for n in names if kw.lower() in n.lower()]
        if hits:
            print(f"    [{kw}] ({len(hits)}): " + ", ".join(hits[:8]))
            if len(hits) > 8:
                print(f"           ... and {len(hits)-8} more")

    pe.close()


dump(WDF, max_show=200)

for p in WAF_CANDIDATES:
    if os.path.exists(p):
        dump(p, max_show=400)
        break
else:
    print(f"\nWind.Addin.Framework.dll not found in candidates. Searching...")
    import glob
    for hit in glob.glob(r"C:\Wind\**\Wind.Addin.Framework.dll", recursive=True):
        print(f"  found at: {hit}")
        dump(hit, max_show=400)
        break

print("\nDone.")
