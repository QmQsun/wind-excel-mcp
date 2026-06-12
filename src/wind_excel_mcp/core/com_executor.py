"""Single dedicated worker thread for all Excel COM work.

mcp 1.27.1's FastMCP runs SYNC tool functions inline on the asyncio event
loop — there is NO thread pool for sync tools (func_metadata.py:
``return fn(**arguments_parsed_dict)``). A long Excel call (evaluate_spill
timeouts up to 120s, multi-code macro even longer) therefore froze the
ENTIRE server: the second client's queued calls, MCP pings, and the cowork
proxy's initialize() handshake. Tools are now declared async in server.py
and delegate the blocking handler body here.

A single worker (max_workers=1) is deliberate:

  - COM/STA: the xlwings/win32com objects are created and used on ONE
    thread only (CoInitialize'd by the initializer), so there are no
    cross-apartment marshaling surprises.
  - Serialization: one Excel can only run one clear->write->calc->read
    sequence at a time; the single worker queues calls in arrival order.
    EXCEL_CALL_LOCK in excel_app.py stays as belt-and-suspenders (it
    becomes load-bearing again if max_workers is ever raised).
"""
from __future__ import annotations

import asyncio
import functools
from concurrent.futures import ThreadPoolExecutor
from typing import Any, Callable, TypeVar

T = TypeVar("T")


_WORKER_IDENT: int | None = None


def _init_com() -> None:
    global _WORKER_IDENT
    import threading
    _WORKER_IDENT = threading.get_ident()
    try:
        import pythoncom
        pythoncom.CoInitialize()
    except Exception:
        pass  # pywin32 absent / already initialized — xlwings copes


def worker_thread_ident() -> int | None:
    """Thread ident of the COM worker (None until its first task ran)."""
    return _WORKER_IDENT


# Known limitation: the worker is non-daemon, so an interpreter exit that
# lands mid-Excel-call waits for that call to finish (bounded by the formula
# timeouts, <=120s). Acceptable; a custom daemon executor isn't worth it.
EXCEL_EXECUTOR = ThreadPoolExecutor(
    max_workers=1, thread_name_prefix="excel-com", initializer=_init_com
)


async def run_in_excel_thread(fn: Callable[..., T], *args: Any, **kwargs: Any) -> T:
    """Run a blocking handler on the dedicated Excel COM thread."""
    loop = asyncio.get_running_loop()
    return await loop.run_in_executor(
        EXCEL_EXECUTOR, functools.partial(fn, *args, **kwargs)
    )
