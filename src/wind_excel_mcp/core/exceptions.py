"""Exception types for wind-excel-mcp."""


class WindExcelError(Exception):
    """Base for all wind-excel-mcp errors."""


class BackendUnsupported(WindExcelError):
    """The requested tool/operation is not implementable via the Wind Excel add-in
    on this Wind subscription tier.

    Examples on the account used to spec this project (2026-05):
      - wind_get_macro (EDB): function exists but `=EDB(...)` always returns
        `#VALUE!`; only Wind's interactive wizard can fetch EDB data.
        Suggested redirect: mcp__ifind-mcp__ifind_get_edb
    """

    def __init__(self, message: str, suggestion: str | None = None):
        super().__init__(message)
        self.suggestion = suggestion


class ExcelNotRunning(WindExcelError):
    """No Excel.exe instance available (couldn't attach, couldn't start, or it crashed)."""


class WindAddInNotLoaded(WindExcelError):
    """Excel is running but the Wind add-in (WDF.Addin) is not Connect=True.

    Recovery: user must re-enable the add-in via Excel ribbon (File > Options >
    Add-ins) or relaunch Excel. We saw this pattern at the start of Phase 0b on
    account B — the add-in was registered but not connected on a fresh Excel.
    """


class FormulaError(WindExcelError):
    """A Wind formula returned an Excel error (#NAME?, #VALUE!, #N/A, '参数错误', etc.)."""

    def __init__(self, formula: str, error_text: str):
        super().__init__(f"Formula {formula!r} returned: {error_text!r}")
        self.formula = formula
        self.error_text = error_text


class FormulaTimeout(WindExcelError):
    """Polled for data beyond timeout without seeing it leave the placeholder state."""


class RPCBusy(WindExcelError):
    """Excel COM was busy (`RPC server is unavailable`); usually transient,
    indicates we tried to talk to Excel mid-calculation. Caller should retry
    after the in-flight calc completes, or wrap writes in manual-calc mode."""
