"""Restart the 8082 backend when its port stops answering.

The Task Scheduler task restarts the backend only when the process exits.
On 2026-10-14 the process stayed alive with its listening socket closed,
so nothing restarted it. This script is run every 15 minutes by a second
scheduled task ("wind-excel-mcp Health Check") under pythonw (no console).

Healthy = an HTTP GET to /mcp gets any HTTP response (406 is normal: the
endpoint wants an MCP client). The HTTP layer answers even while Excel is
busy, so a long Wind call does not look like an outage.

On two failed probes 20s apart it ends and re-runs the backend task. It
writes to health_check.log only when it acts.

Usage: pythonw scripts/health_check.py [--port 8082] [--dry-run]
"""
from __future__ import annotations

import argparse
import datetime as dt
import subprocess
import time
import urllib.error
import urllib.request
from pathlib import Path

TASK = "wind-excel-mcp HTTP Backend"
LOG = Path(__file__).resolve().parent.parent / "health_check.log"
NO_WINDOW = 0x08000000  # CREATE_NO_WINDOW


def alive(port: int) -> bool:
    try:
        urllib.request.urlopen(f"http://127.0.0.1:{port}/mcp", timeout=10)
        return True
    except urllib.error.HTTPError:
        return True  # any HTTP status means the server is listening
    except Exception:
        return False


def schtasks(*args: str) -> str:
    r = subprocess.run(["schtasks", *args], capture_output=True, text=True,
                       creationflags=NO_WINDOW)
    return (r.stdout + r.stderr).strip()


def log(msg: str) -> None:
    with LOG.open("a", encoding="utf-8") as f:
        f.write(f"{dt.datetime.now():%Y-%m-%d %H:%M:%S} {msg}\n")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=8082)
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()

    if alive(a.port):
        return 0
    time.sleep(20)  # ride out a restart already in progress
    if alive(a.port):
        return 0

    if a.dry_run:
        print(f"port {a.port} not answering twice: would restart '{TASK}'")
        return 1
    log(f"port {a.port} not answering twice; restarting '{TASK}'")
    log("  end: " + schtasks("/end", "/tn", TASK))
    time.sleep(3)
    log("  run: " + schtasks("/run", "/tn", TASK))
    for _ in range(30):
        time.sleep(2)
        if alive(a.port):
            log(f"  port {a.port} answering again")
            return 0
    log(f"  port {a.port} still not answering after 60s")
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
