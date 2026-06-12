"""Hidden Excel app lifecycle + scratch workbook management.

Singleton. The Wind add-in is loaded INSIDE Excel.exe; we drive it via xlwings.

Lifecycle:
  1. Attach to a running Excel if one exists (prefer user's instance — never
     close their workbooks). Otherwise spawn `xw.App(visible=False, add_book=False)`.
  2. Ensure WDF.Addin is loaded. Three-layer fallback:
       a. Re-Connect the COM add-in (if it's registered but Connect=False).
       b. Toggle Application.AddIns("WindFunc").Installed off/on.
       c. Add WindFunc.xla by file path via AddIns2.Add and Install.
       d. If still broken → raise WindAddInNotLoaded (manual recovery).
  3. Create a hidden scratch workbook + scratch sheet.
  4. On shutdown: close the scratch book without prompts; if WE spawned Excel,
     also quit it; if we attached to user's, leave their Excel alone.

Crash recovery: if `len(xw.apps) == 0` mid-call (Excel died, e.g. on a heavy
WSET or a Wind backend hiccup), the next operation attempts a single re-spawn
+ addin reload + smoke test. Two consecutive failures → raise ExcelNotRunning.
"""
from __future__ import annotations

import logging
import os
import subprocess
import tempfile
import threading
import time
from contextlib import contextmanager
from typing import Optional

import xlwings as xw

from .exceptions import (
    ExcelNotRunning,
    WindAddInNotLoaded,
)

logger = logging.getLogger(__name__)


# Global serialization lock for the WHOLE "clear scratch -> write formula ->
# calculate -> read result" sequence. Excel + one scratch sheet can only do one
# such sequence reliably at a time. Since 2026-06-12 handlers run on the
# single-thread COM executor (core/com_executor.py), which already serializes
# them; this RLock stays as belt-and-suspenders and becomes load-bearing if
# the executor is ever widened. RLock: a handler may nest evaluate_* calls.
EXCEL_CALL_LOCK = threading.RLock()


# Tracks the PID of the hidden Excel WE spawned in isolate mode, so a later
# server instance can reap it if this one is Force-killed / crashes (which
# skips atexit and would otherwise orphan the hidden Excel).
#
# One file PER SERVER PROCESS, named <role>_<server-pid>.pid. Role (http:<port>
# vs stdio) keeps the always-on http instance and stdio instances apart; the
# embedded server PID lets a starting instance distinguish "orphan from a dead
# server" (reap) from "live Excel owned by a still-running same-role server"
# (leave alone — the old single-file-per-role scheme let two concurrent stdio
# instances kill each other's live Excel). Deleted on clean shutdown.
def _server_role() -> str:
    import sys
    role = "stdio"
    if "--http" in sys.argv or "--sse" in sys.argv:
        port = "8080"
        for a in sys.argv:
            if a.startswith("--port="):
                port = a.split("=", 1)[1]
        role = f"http_{port}"
    return role


def _orphan_pid_file() -> str:
    return os.path.join(
        tempfile.gettempdir(),
        f"wind_excel_mcp_excel_{_server_role()}_{os.getpid()}.pid",
    )


def _pid_alive(pid: int) -> bool:
    """True if a process with this PID is currently running (Windows).

    NOTE: do NOT use os.kill(pid, 0) here — on Windows that calls
    TerminateProcess and would KILL the process being probed.
    """
    import ctypes
    PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
    STILL_ACTIVE = 259
    ERROR_ACCESS_DENIED = 5
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    h = k32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not h:
        return ctypes.get_last_error() == ERROR_ACCESS_DENIED  # exists, no access
    try:
        code = ctypes.c_ulong()
        if not k32.GetExitCodeProcess(h, ctypes.byref(code)):
            return False
        return code.value == STILL_ACTIVE
    finally:
        k32.CloseHandle(h)


def _owner_is_live_server(pid: int) -> bool:
    """True iff `pid` is a live python/pythonw process actually running
    wind_excel_mcp. A bare liveness check is identity-blind — Windows
    recycles PIDs aggressively, and skipping a reap because some UNRELATED
    process happens to hold the dead server's PID would leave its orphaned
    Excel unreapable (and the stale pidfile blocking every future start).
    """
    if not _pid_alive(pid):
        return False
    try:
        ps = (
            f"$p=Get-CimInstance Win32_Process -Filter 'ProcessId={pid}' "
            f"-ErrorAction SilentlyContinue; if($p){{$p.Name+'|'+$p.CommandLine}}"
        )
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps],
            capture_output=True, timeout=15, text=True,
        ).stdout.strip()
        if not out:
            return False
        name, _, cmdline = out.partition("|")
        return "python" in name.lower() and "wind_excel_mcp" in cmdline.replace("-", "_")
    except Exception as e:
        logger.debug("Owner identity check failed (assuming live): %s", e)
        return True  # fail safe: never kill when unsure


def _kill_if_headless_excel(pid: int) -> None:
    """Force-kill `pid` only if it's still an EXCEL process with NO visible
    main window — a recycled PID or the user's interactive (windowed) Excel
    is never touched."""
    ps = (
        f"$p=Get-Process -Id {pid} -ErrorAction SilentlyContinue;"
        f"if($p -and $p.Name -eq 'EXCEL' -and $p.MainWindowHandle -eq 0)"
        f"{{Stop-Process -Id {pid} -Force}}"
    )
    subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps],
        capture_output=True, timeout=15,
    )


def _reap_prior_orphans() -> None:
    """Kill hidden Excels that PRIOR server instances spawned but never
    cleaned up (Force-kill / crash skips atexit). Scans all pidfiles for this
    role; a file whose owning server process is STILL ALIVE is left alone.
    Only our own isolate-spawned ``visible=False`` Excel PIDs are ever
    recorded, and `_kill_if_headless_excel` re-verifies before killing.
    """
    import glob
    import re
    tmp = tempfile.gettempdir()
    role = _server_role()
    # Current per-process files + a legacy single-per-role file from the
    # pre-2026-06-12 naming (no owner PID embedded — treat as orphaned).
    candidates = glob.glob(
        os.path.join(tmp, f"wind_excel_mcp_excel_{role}_*.pid")
    ) + glob.glob(os.path.join(tmp, f"wind_excel_mcp_excel_{role}.pid"))
    for pf in candidates:
        m = re.search(r"_(\d+)\.pid$", os.path.basename(pf))
        owner_pid = int(m.group(1)) if m and f"_{role}_" in os.path.basename(pf) else None
        # A file bearing OUR pid cannot have been written by this run (reap
        # happens before the first spawn): it's either a revival (our prior
        # Excel is dead/wedged — reap it) or PID reuse onto us from a dead
        # server (its Excel is an orphan — reap it). Never skip.
        if owner_pid is not None and owner_pid != os.getpid() and _owner_is_live_server(owner_pid):
            logger.info(
                "Pidfile %s owned by live wind_excel_mcp server pid=%s — "
                "leaving its Excel alone", pf, owner_pid,
            )
            continue
        try:
            with open(pf) as f:
                excel_pid = int(f.read().strip())
        except Exception:
            excel_pid = None
        if excel_pid is not None:
            try:
                _kill_if_headless_excel(excel_pid)
                logger.info("Reaped prior orphan Excel pid=%s (if still headless)", excel_pid)
            except Exception as e:
                logger.debug("Orphan reap skipped: %s", e)
        try:
            os.remove(pf)
        except Exception:
            pass


def _record_spawned_excel(pid: int) -> None:
    """Persist the PID of the hidden Excel we just spawned, for later reaping."""
    try:
        with open(_orphan_pid_file(), "w") as f:
            f.write(str(pid))
    except Exception as e:
        logger.debug("Could not record spawned Excel pid: %s", e)


# Default WindFunc.xla path on this user's machine; can be overridden by env.
DEFAULT_XLA_PATH = os.environ.get(
    "WIND_EXCEL_MCP_XLA_PATH",
    r"C:\Wind\Wind.NET.Client\WindNET\DataBrowse\XLA\WindFunc.xla",
)

# Isolation mode: when True (default), ALWAYS spawn our own hidden Excel
# instead of attaching to the user's. This is the safer default because:
#   - User's Excel session can't be killed by a heavy WSET / Wind crash
#   - We don't leave a scratch sheet (even hidden) inside their workbook
#   - We don't share session-state with their interactive Wind usage
# Trade-offs (when isolated):
#   - First call is ~2-3 s slower (spawn + addin load)
#   - Extra ~200 MB RAM for our background Excel.exe
#   - Per-machine WDF.Addin COM addin may not auto-connect in our fresh
#     spawn (admin-only); xla path still works for everything except RTD
# Set WIND_EXCEL_MCP_ISOLATE=0 to opt out (prefer attach for speed).
ISOLATE_MODE = os.environ.get("WIND_EXCEL_MCP_ISOLATE", "1") not in ("0", "false", "False", "")

# Excel manual / automatic calc constants
XL_CALC_MANUAL = -4135
XL_CALC_AUTOMATIC = -4105

# Sheet name used for scratch formula evaluation
SCRATCH_SHEET_NAME = "_wind_excel_mcp_scratch"


class ExcelSession:
    """Singleton-style wrapper around an Excel.exe instance with Wind addin."""

    _instance: Optional["ExcelSession"] = None
    _lock = threading.Lock()

    def __init__(self):
        self.app: Optional[xw.App] = None
        self._we_spawned: bool = False  # if True, we own this Excel.exe
        self._workbook: Optional[xw.Book] = None
        self._scratch_sht: Optional[xw.Sheet] = None
        self._mu = threading.RLock()  # serialize formula writes
        # Thread that created the COM objects (STA-bound). shutdown_session
        # routes the teardown back to this thread.
        self._owner_thread: Optional[int] = None

    # ──────────────────────────────────────────────────────────────────────
    # Public API
    # ──────────────────────────────────────────────────────────────────────

    @classmethod
    def get(cls) -> "ExcelSession":
        """Return the singleton, initializing on first use."""
        with cls._lock:
            if cls._instance is None:
                cls._instance = cls()
                cls._instance._connect()
            else:
                # Re-validate; revive on crash
                cls._instance._ensure_alive()
            return cls._instance

    @property
    def scratch(self) -> xw.Sheet:
        """The scratch sheet for formula evaluation."""
        self._ensure_alive()
        assert self._scratch_sht is not None
        return self._scratch_sht

    def clear_scratch(self) -> None:
        """Wipe the scratch sheet contents AND formats AND dynamic-array state.

        Plain xlwings .clear() leaves cached calc-chain references that can
        cause Wind UDFs to broadcast a scalar across a pre-allocated range
        instead of properly spilling. The COM `Cells.ClearContents` +
        `Cells.ClearFormats` combo (== UI "Clear All") makes spill arrays
        re-evaluate cleanly on next CalculateFull. Brief sleep after lets
        Excel's calc engine settle before the next formula write.
        """
        import time as _time
        with self._mu:
            sht = self._scratch_sht
            assert sht is not None
            try:
                sht.api.Cells.ClearContents()
                sht.api.Cells.ClearFormats()
                sht.api.Cells.ClearComments()
            except Exception:
                # Fall back to xlwings .clear() if any COM method missing
                sht.clear()
            _time.sleep(0.15)

    @contextmanager
    def manual_calc(self):
        """Force manual calc mode for the duration. Critical for batched writes.

        Auto-calc mode causes `RPC server is unavailable` when we touch Excel
        mid-calculation (observed during Phase 0b probes).
        """
        with self._mu:
            assert self.app is not None
            prev = self.app.api.Calculation
            self.app.api.Calculation = XL_CALC_MANUAL
            try:
                yield self
            finally:
                # Always restore even on exception, but trap COM errors during
                # restore (Excel may already be dead)
                try:
                    self.app.api.Calculation = prev
                except Exception:
                    pass

    def calculate_full(self) -> None:
        with self._mu:
            assert self.app is not None
            self.app.api.CalculateFull()

    def shutdown(self) -> None:
        """Clean exit: delete OUR scratch sheet from the workbook; quit Excel
        only if WE spawned it (never touch the user's running Excel beyond
        removing the scratch sheet we added).
        """
        # 1. Always try to remove the scratch sheet we added — this is the
        #    only cell-level footprint we leave inside the user's workbook.
        try:
            self._delete_scratch_sheet()
        except Exception as e:
            logger.debug("Scratch sheet delete failed (continuing): %s", e)

        if self._we_spawned and self.app is not None:
            excel_pid = getattr(self.app, "pid", None)
            # We own this Excel process — close all books (no prompts) and quit.
            try:
                self.app.api.DisplayAlerts = False
                for wb in list(self.app.books):
                    try:
                        wb.close()
                    except Exception:
                        pass
            except Exception as e:
                logger.debug("Spawned book cleanup failed: %s", e)
            try:
                self.app.quit()
            except Exception as e:
                logger.debug("App quit failed (continuing): %s", e)
            # Drop the orphan record ONLY once the Excel process is actually
            # gone. If quit failed (e.g. COM teardown ran on the wrong thread
            # or Excel is wedged), the pidfile must SURVIVE — it's the only
            # record the next instance's reaper has.
            if excel_pid is not None:
                gone = False
                for _ in range(20):  # up to ~5s for Excel to exit
                    if not _pid_alive(excel_pid):
                        gone = True
                        break
                    time.sleep(0.25)
                if gone:
                    try:
                        os.remove(_orphan_pid_file())
                    except Exception:
                        pass
                else:
                    logger.warning(
                        "Spawned Excel pid=%s still alive after quit — keeping "
                        "pidfile so a future instance can reap it", excel_pid,
                    )
        # If we attached, leave the user's Excel + workbook entirely alone.

        self.app = None
        self._workbook = None
        self._scratch_sht = None
        ExcelSession._instance = None  # allow re-init

    def _delete_scratch_sheet(self) -> None:
        """Surgical removal of our hidden scratch sheet from the workbook.

        Handles the edge case where the workbook becomes empty after
        removing our sheet (Excel refuses to delete the last sheet — we add
        a placeholder temporarily).
        """
        if self._workbook is None or self.app is None:
            return
        try:
            names = [s.name for s in self._workbook.sheets]
        except Exception:
            return
        if SCRATCH_SHEET_NAME not in names:
            return

        prev_alerts = None
        try:
            prev_alerts = self.app.api.DisplayAlerts
            self.app.api.DisplayAlerts = False

            # If scratch is the only sheet, Excel won't let us delete it.
            # Add a placeholder first, delete scratch, then leave the
            # placeholder (avoid leaving a brand-new empty book they didn't
            # ask for; this only happens when the workbook was already empty).
            if len(names) == 1:
                self._workbook.sheets.add("Sheet1")

            self._workbook.sheets[SCRATCH_SHEET_NAME].delete()
            logger.info("Removed scratch sheet %r", SCRATCH_SHEET_NAME)
        finally:
            if prev_alerts is not None:
                try:
                    self.app.api.DisplayAlerts = prev_alerts
                except Exception:
                    pass

    # ──────────────────────────────────────────────────────────────────────
    # Lifecycle internals
    # ──────────────────────────────────────────────────────────────────────

    def _connect(self) -> None:
        """First-time connect: attach or spawn, ensure Wind, create scratch."""
        self._owner_thread = threading.get_ident()
        self._attach_or_spawn()
        self._ensure_wind_loaded()
        self._ensure_scratch_book()
        if not self._smoke_test():
            # First smoke failed — try ONE reload and retest
            logger.warning("Smoke test failed on first connect; reloading addin")
            self._reload_wind_layers()
            if not self._smoke_test():
                raise WindAddInNotLoaded(
                    "Wind addin loaded but not responding to =WSD smoke test. "
                    "Likely the Wind desktop client is logged out or its data "
                    "session expired. Please confirm Wind client is logged in, "
                    "then retry."
                )
        logger.info("Excel session ready (pid=%s, scratch=%s)",
                    getattr(self.app, "pid", "?"), SCRATCH_SHEET_NAME)

    def _ensure_alive(self) -> None:
        """Cheap health check; auto-revive on crash."""
        try:
            if self.app is None:
                raise ExcelNotRunning("no app handle")
            _ = self.app.api.Calculation  # poke COM
            if self._scratch_sht is None:
                self._ensure_scratch_book()
        except Exception as e:
            logger.warning("Excel session dead (%s); attempting revival", e)
            self.app = None
            self._workbook = None
            self._scratch_sht = None
            self._connect()  # re-init from scratch

    def _attach_or_spawn(self) -> None:
        """Get a working Excel instance.

        Default (ISOLATE_MODE=True): always spawn our own hidden Excel —
        the user's Excel is never touched, so a crash here (heavy WSET,
        Wind backend hiccup, RPC busy) can never corrupt their workbook
        or interrupt their interactive work.

        Opt-in (WIND_EXCEL_MCP_ISOLATE=0): attach to an existing Excel
        if any, falling back to spawn. Faster (~2-3s shaved off first
        call, no extra Excel.exe) but at the cost of safety.
        """
        if ISOLATE_MODE:
            _reap_prior_orphans()  # clean up prior instances' orphaned Excels
            self.app = xw.App(visible=False, add_book=False)
            self._we_spawned = True
            _record_spawned_excel(self.app.pid)
            logger.info("Spawned isolated hidden Excel (pid=%s); user's Excel is untouched", self.app.pid)
            return

        existing = list(xw.apps)
        if existing:
            self.app = xw.apps.active
            self._we_spawned = False
            logger.info("Attached to existing Excel (pid=%s) [ISOLATE off]", self.app.pid)
        else:
            self.app = xw.App(visible=False, add_book=False)
            self._we_spawned = True
            logger.info("Spawned hidden Excel (pid=%s)", self.app.pid)

    def _ensure_wind_loaded(self) -> None:
        """Verify WDF.Addin is connected; reload if not."""
        if self._wind_ready():
            return
        logger.warning("Wind addin not ready; running reload sequence")
        self._reload_wind_layers()
        if not self._wind_ready():
            raise WindAddInNotLoaded(
                "Wind addin could not be loaded after fallback sequence. "
                "Check that 'WDF.Addin' (COM) and 'WindFunc' (xla) are "
                "registered in Excel's Add-Ins dialog. xla path: "
                f"{DEFAULT_XLA_PATH}"
            )

    def _wind_ready(self) -> bool:
        """True if the data path (xla) is loaded.

        The XLA (WindFunc.xla) provides the WSD/WSS/WSET/EDB/TDAYS/... UDFs.
        The COM add-in (WDF.Addin) is required only for RTD (realtime). On
        machines where WDF.Addin is installed per-machine, COM Connect is
        admin-only and we can't toggle it from a non-elevated Python — but
        the xla path still works.

        We return True if the xla is installed (sufficient for formula-driven
        handlers). RTD handlers should additionally call `com_connected()`.
        """
        return self.xla_installed()

    def xla_installed(self) -> bool:
        """True iff WindFunc.xla is registered AND Installed=True."""
        assert self.app is not None
        for a in self.app.api.AddIns:
            try:
                name = str(a.Name or "").lower()
                if "windfunc" in name:
                    return bool(a.Installed)
            except Exception:
                continue
        return False

    def com_connected(self) -> bool:
        """True iff WDF.Addin COM add-in is Connect=True."""
        assert self.app is not None
        for c in self.app.api.COMAddIns:
            try:
                pid = str(c.ProgID or "").lower()
                if "wdf" in pid:
                    return bool(c.Connect)
            except Exception:
                continue
        return False

    def _reload_wind_layers(self) -> None:
        """Multi-layer fallback to bring the Wind data path back online.

        The xla path is the critical one (provides WSD/WSS/WSET/EDB UDFs).
        The COM addin is needed only for RTD. We attempt to revive both but
        fail-soft on COM-side issues (admin-only is normal on per-machine
        installs).
        """
        assert self.app is not None

        # Layer 1: re-Connect the COM add-in (RTD). Admin-only is OK to skip.
        for c in self.app.api.COMAddIns:
            try:
                pid = str(c.ProgID or "").lower()
                if "wdf" in pid:
                    if not c.Connect:
                        try:
                            c.Connect = True
                            logger.info("Connected COMAddIn %s", c.ProgID)
                        except Exception as e:
                            msg = str(e).lower()
                            if "administrator" in msg or "admin" in msg:
                                logger.info(
                                    "COMAddIn %s is per-machine and admin-only; "
                                    "leaving as-is (RTD may be unavailable in this session)",
                                    c.ProgID,
                                )
                            else:
                                logger.warning("COMAddIn Connect=True failed: %s", e)
                    break
            except Exception:
                continue
        time.sleep(0.3)

        # Layer 2: toggle WindFunc.xla Installed
        toggled = False
        for a in self.app.api.AddIns:
            try:
                name = str(a.Name or "").lower()
                if "windfunc" in name:
                    if not a.Installed:
                        try:
                            a.Installed = True
                            logger.info("Set %s.Installed=True", a.Name)
                            toggled = True
                        except Exception as e:
                            logger.warning("AddIns(%s).Installed=True failed: %s", a.Name, e)
                    else:
                        # Try a refresh-toggle to coerce a re-register
                        try:
                            a.Installed = False
                            time.sleep(0.3)
                            a.Installed = True
                            toggled = True
                        except Exception:
                            pass
                    break
            except Exception:
                continue
        if toggled:
            time.sleep(0.5)

        # Layer 3: file-path Add (if XLA was never registered or layer 2 failed)
        if not self.xla_installed() and os.path.exists(DEFAULT_XLA_PATH):
            try:
                new_addin = self.app.api.AddIns2.Add(DEFAULT_XLA_PATH, True)
                new_addin.Installed = True
                logger.info("Added WindFunc.xla from path %s", DEFAULT_XLA_PATH)
                time.sleep(0.5)
            except Exception as e:
                logger.warning("AddIns2.Add(%s) failed: %s", DEFAULT_XLA_PATH, e)

    def _smoke_test(self) -> bool:
        """Quick =WSD call to verify backend data path is alive.

        Wind WSD spills 2 cells (date | value) for a single-code single-field
        single-day call. We check both — the date cell should be a string
        starting with the year, and the value cell should be numeric.

        Returns True on a valid spill; False on #NAME?/#VALUE!/error.
        """
        try:
            sht = self._scratch_sht
            if sht is None:
                self._ensure_scratch_book()
                sht = self._scratch_sht
            assert sht is not None

            # Use a clear region (Z99:AA99) far from anything else
            date_cell = sht.range("Z99")
            value_cell = sht.range("AA99")
            date_cell.clear()
            value_cell.clear()
            date_cell.formula = '=WSD("600030.SH","close","2026-05-19","2026-05-19","")'
            self.app.api.CalculateFull()  # type: ignore[union-attr]
            time.sleep(1.0)

            date_txt = date_cell.api.Text
            value_txt = value_cell.api.Text
            value_val = value_cell.value
            date_cell.clear()
            value_cell.clear()

            err_set = ("#NAME?", "#VALUE!", "#N/A", "#REF!", "#NULL!", "#DIV/0!")
            if date_txt in err_set or value_txt in err_set:
                logger.warning("Smoke test got error: date=%r value=%r", date_txt, value_txt)
                return False
            # Value cell should be numeric; date cell should be non-empty
            if not date_txt or value_val is None:
                logger.warning("Smoke test empty: date=%r value=%r", date_txt, value_val)
                return False
            try:
                float(value_val)
                return True
            except (TypeError, ValueError):
                logger.warning("Smoke test non-numeric value: %r", value_val)
                return False
        except Exception as e:
            logger.warning("Smoke test exception: %s", e)
            return False

    def _ensure_scratch_book(self) -> None:
        """Make sure we have a workbook with a dedicated scratch sheet."""
        assert self.app is not None

        # Prefer the existing visible workbook (user might be using it).
        # But always have OUR OWN sheet inside it for formula evaluation.
        books = list(self.app.books)
        if books:
            self._workbook = books[0]
        else:
            self._workbook = self.app.books.add()

        # Ensure scratch sheet exists
        names = [s.name for s in self._workbook.sheets]
        if SCRATCH_SHEET_NAME in names:
            self._scratch_sht = self._workbook.sheets[SCRATCH_SHEET_NAME]
        else:
            self._scratch_sht = self._workbook.sheets.add(
                SCRATCH_SHEET_NAME, after=self._workbook.sheets[-1]
            )
            # Hide it so the user's UI stays clean (if visible Excel)
            try:
                self._scratch_sht.api.Visible = 0  # xlSheetHidden
            except Exception:
                pass


# ──────────────────────────────────────────────────────────────────────────────
# Module-level convenience
# ──────────────────────────────────────────────────────────────────────────────


def get_session() -> ExcelSession:
    """Get the singleton ExcelSession (creating + connecting on first call)."""
    return ExcelSession.get()


def shutdown_session() -> None:
    """Best-effort shutdown of the singleton.

    The COM objects are STA-bound to the thread that created them
    (`ExcelSession._owner_thread`) — the excel-com worker for the server,
    the main thread for scripts that call handlers directly (smoke_test).
    Route the teardown back to that thread; a cross-apartment direct call
    only happens as a last resort (its COM failures are swallowed, and
    shutdown() keeps the pidfile when Excel didn't actually exit).
    """
    inst = ExcelSession._instance
    if inst is None:
        return
    owner = inst._owner_thread
    if owner is None or owner == threading.get_ident():
        inst.shutdown()
        return
    try:
        from .com_executor import EXCEL_EXECUTOR, worker_thread_ident
        if worker_thread_ident() == owner:
            try:
                EXCEL_EXECUTOR.submit(inst.shutdown).result(timeout=30)
                return
            except TimeoutError:
                # Worker is still running the shutdown — do NOT start a
                # second concurrent teardown on this thread.
                logger.warning("Excel shutdown still running on worker after 30s")
                return
            except RuntimeError:
                pass  # executor already shut down — fall through
    except Exception as e:
        logger.debug("Executor shutdown routing failed: %s", e)
    try:
        inst.shutdown()  # cross-apartment last resort
    except Exception as e:
        logger.debug("Direct shutdown fallback failed: %s", e)


# Register cleanup on process exit so the hidden Excel is quit and the
# scratch sheet removed. NOT via atexit: concurrent.futures registers its
# _python_exit hook through threading._register_atexit, and CPython runs
# those (joining the excel-com worker) BEFORE module atexit callbacks — by
# atexit time the executor is unusable (submit raises RuntimeError) and a
# main-thread COM teardown is cross-apartment. threading._register_atexit
# callbacks run in REVERSE registration order, so importing
# concurrent.futures.thread FIRST and registering ours SECOND guarantees
# shutdown_session runs while the worker is still alive.
import atexit
import concurrent.futures.thread  # noqa: F401  (registers _python_exit first)
if hasattr(threading, "_register_atexit"):
    threading._register_atexit(shutdown_session)
else:  # very old Python — fall back to plain atexit
    atexit.register(shutdown_session)
