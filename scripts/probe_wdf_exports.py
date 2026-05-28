"""Probe: dump WDF.dll export table + classify symbols.

Goal: determine
  1. Total number of exported functions
  2. Which are C-style (callable from ctypes with guessable signature)
  3. Which are C++ mangled (signature recoverable from the mangled name)
  4. Which are COM standard entry points (DllRegisterServer, DllGetClassObject, etc.)
  5. Are there any WSD / WSS / WSET / EDB / RTD-named functions hinting at a
     direct data API surface?
"""

import sys
sys.stdout.reconfigure(encoding="utf-8")

import pefile
import re
from collections import Counter

DLL = r"C:\Wind\Wind.NET.Client\WindNET\x64\WDF.dll"

pe = pefile.PE(DLL, fast_load=True)
pe.parse_data_directories(directories=[
    pefile.DIRECTORY_ENTRY['IMAGE_DIRECTORY_ENTRY_EXPORT'],
    pefile.DIRECTORY_ENTRY['IMAGE_DIRECTORY_ENTRY_IMPORT'],
])

print(f"=== WDF.dll header ===")
print(f"  Machine: 0x{pe.FILE_HEADER.Machine:04x} "
      f"({'x64' if pe.FILE_HEADER.Machine == 0x8664 else 'x86'})")
print(f"  TimeDateStamp: {pe.FILE_HEADER.TimeDateStamp}")
print(f"  Characteristics: 0x{pe.FILE_HEADER.Characteristics:04x}")
print(f"  ImageBase: 0x{pe.OPTIONAL_HEADER.ImageBase:x}")
print(f"  SizeOfImage: {pe.OPTIONAL_HEADER.SizeOfImage:,} bytes")

if not hasattr(pe, "DIRECTORY_ENTRY_EXPORT") or pe.DIRECTORY_ENTRY_EXPORT is None:
    print("\nNo export directory!")
    sys.exit(0)

exports = pe.DIRECTORY_ENTRY_EXPORT
exp_name = exports.name.decode("ascii", errors="replace") if exports.name else "?"
print(f"  ExportName: {exp_name}")
print(f"  Number of exports: {len(exports.symbols)}")

# Classify
com_entries = {
    "DllCanUnloadNow", "DllGetClassObject", "DllRegisterServer",
    "DllUnregisterServer", "DllInstall", "DllMain",
    "DllGetVersion", "DllGetActivationFactory",
}
data_keywords = re.compile(
    r"(?i)\b(WSD|WSS|WSI|WST|WSQ|WSET|WSES|WSEE|WEQS|WPF|WPS|WPD|WUPF|EDB|TDays|TDaysOffset|TDaysCount|RTQ|RTD|Authorize|Login|Start)\b"
)

categories = {
    "com_standard": [],
    "data_hits": [],
    "cpp_mangled": [],
    "c_named": [],
    "ordinal_only": [],
}

for sym in exports.symbols:
    if sym.name is None:
        categories["ordinal_only"].append(f"ord#{sym.ordinal}")
        continue
    name = sym.name.decode("ascii", errors="replace")
    if name in com_entries:
        categories["com_standard"].append(name)
    elif name.startswith("?"):
        categories["cpp_mangled"].append(name)
    else:
        categories["c_named"].append(name)
    if data_keywords.search(name):
        categories["data_hits"].append(name)

print(f"\n=== Export classification ===")
for cat, lst in categories.items():
    print(f"  {cat:20s} = {len(lst)}")

print(f"\n=== COM-standard entries ===")
for n in categories["com_standard"]:
    print(f"  {n}")

print(f"\n=== Data-keyword hits (first 40) ===")
for n in categories["data_hits"][:40]:
    print(f"  {n}")
if len(categories["data_hits"]) > 40:
    print(f"  ... ({len(categories['data_hits'])-40} more)")

print(f"\n=== C-style named exports (first 40) ===")
for n in categories["c_named"][:40]:
    print(f"  {n}")
if len(categories["c_named"]) > 40:
    print(f"  ... ({len(categories['c_named'])-40} more)")

print(f"\n=== C++ mangled prefix histogram (first chars after '?') ===")
# Top namespaces / class names
mangled_classes = Counter()
for n in categories["cpp_mangled"]:
    # MSVC mangled name: ?funcname@class@namespace@@... we want "class"
    m = re.match(r"^\?([A-Za-z_][\w]*)@([A-Za-z_][\w]*)?", n)
    if m and m.group(2):
        mangled_classes[m.group(2)] += 1
    elif m:
        mangled_classes[m.group(1)] += 1
print("  top owning class/namespace tokens (by # of methods):")
for cls, cnt in mangled_classes.most_common(20):
    print(f"    {cls:40s} {cnt}")

# Look for specific Wind class names
print(f"\n=== Mangled names containing 'WSD' / 'WSS' / 'Auth' / 'wdf' (first 30 each) ===")
for kw in ["WSD", "WSS", "WSET", "WSI", "WST", "WSQ", "EDB", "Auth", "wdf", "WindQ", "WDF"]:
    hits = [n for n in categories["cpp_mangled"] if kw in n]
    if hits:
        print(f"\n  --- '{kw}' ({len(hits)} hits) ---")
        for h in hits[:10]:
            print(f"    {h}")
        if len(hits) > 10:
            print(f"    ... ({len(hits)-10} more)")

# Imports — what does WDF.dll depend on?
print(f"\n=== Imported DLLs ===")
if hasattr(pe, "DIRECTORY_ENTRY_IMPORT") and pe.DIRECTORY_ENTRY_IMPORT:
    for entry in pe.DIRECTORY_ENTRY_IMPORT:
        dll_name = entry.dll.decode("ascii", errors="replace") if entry.dll else "?"
        print(f"  {dll_name}: {len(entry.imports)} symbols")

pe.close()
print("\nDone.")
