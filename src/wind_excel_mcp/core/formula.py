"""Wind formula write + poll + read primitives.

Three top-level helpers cover the call patterns Wind UDFs need:

  evaluate_scalar(formula)              → single cell value (WSS single-pair, TDAYSCOUNT, TDAYSOFFSET, etc.)
  evaluate_spill(formula, …)            → 2-D region as nested list (WSD/WSS/WSET/TDAYS)
  evaluate_edb_spill(comment_blob, …)   → 2-D region driven by =EDB() side-effect spill

The lower-level building blocks (`write_cell`, `poll_until_ready`, `read_spill_region`)
are exposed too for handlers that need fine control.
"""
from __future__ import annotations

import functools
import logging
import re
import time
from typing import Any, Optional

import xlwings as xw

from .excel_app import ExcelSession, get_session, EXCEL_CALL_LOCK
from .exceptions import FormulaError, FormulaTimeout

logger = logging.getLogger(__name__)


def _serialized(fn):
    """Hold the global EXCEL_CALL_LOCK for the whole clear->write->calc->read
    sequence, so concurrent tool calls don't clobber each other's scratch."""
    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        with EXCEL_CALL_LOCK:
            return fn(*args, **kwargs)
    return wrapper


# Excel error-cell texts (.api.Text returns these strings; .value returns None)
_EXCEL_ERROR_TEXTS = {"#NAME?", "#VALUE!", "#N/A", "#REF!", "#NULL!", "#DIV/0!", "#NUM!"}

# Wind-specific error texts (NOT actual Excel errors — Wind UDFs write these
# as literal cell values).
_WIND_ERROR_TEXTS = {"#NA"}

# Strings Wind / the network layer briefly show while data is in-flight.
# Observed: empty cell, "Fetching...", "数据提取中..." (zh), "请稍候..."
_PLACEHOLDER_PATTERNS = (
    re.compile(r"^Fetching", re.IGNORECASE),
    re.compile(r"^Loading", re.IGNORECASE),
    re.compile(r"数据提取中"),
    re.compile(r"请稍候"),
    re.compile(r"^\s*$"),  # truly empty
)

# Substrings that indicate Wind reported a logical error (not a transient state).
# Order: most-specific first.
_WIND_ERROR_SUBSTRS = (
    "无法读取数据",      # 'Cannot read data!' — function not in account's subscription
    "参数错误",
    "无此数据权限",       # 'No data permission' — for this specific code
    "无权限",
    "权限不足",
    "无数据",
    "no authority",
    "no permission",
)


# ──────────────────────────────────────────────────────────────────────────────
# Internal helpers
# ──────────────────────────────────────────────────────────────────────────────


def _classify_cell_text(text: str) -> str:
    """Classify a cell's .api.Text into 'ready' / 'pending' / 'error'."""
    if text is None:
        return "pending"
    if text in _EXCEL_ERROR_TEXTS:
        return "error"
    if text in _WIND_ERROR_TEXTS:
        return "error"
    for pat in _PLACEHOLDER_PATTERNS:
        if pat.search(text):
            return "pending"
    lower = text.lower()
    for sub in _WIND_ERROR_SUBSTRS:
        if sub in text or sub in lower:
            return "error"
    return "ready"


# ──────────────────────────────────────────────────────────────────────────────
# Building blocks (handlers can call these directly for fine control)
# ──────────────────────────────────────────────────────────────────────────────


def write_cell(
    sht: xw.Sheet,
    address: str,
    formula: str,
    *,
    comment: Optional[str] = None,
) -> xw.Range:
    """Write a formula to a cell, optionally attaching a comment.

    Comment is set via the COM AddComment API (deletes any prior comment first).
    Used by the EDB path where parameters travel through the comment.
    """
    cell = sht.range(address)
    cell.clear()
    cell.formula = formula
    if comment is not None:
        # Wind reads comment text directly from the COM Comment object.
        # We must clear any existing comment before AddComment.
        try:
            existing = cell.api.Comment
            if existing is not None:
                cell.api.ClearComments()
        except Exception:
            pass
        cell.api.AddComment(comment)
    return cell


def poll_until_ready(
    cell: xw.Range,
    *,
    timeout_s: float = 30.0,
    poll_interval: float = 0.2,
    initial_wait: float = 0.3,
    confirm_reads: int = 2,
) -> str:
    """Block until cell becomes 'ready' or 'error', or timeout.

    Returns the final cell .api.Text. Raises FormulaError on Excel-error
    text; raises FormulaTimeout if it never leaves the pending state.

    `initial_wait` defaults to 0.3s — needed because `CalculateFull` is
    asynchronous; reading cell.api.Text immediately after may return the
    stale pre-recalc value (a previous formula's spill data) before Excel
    has even started evaluating the new formula. EDB callers should pass
    a larger value (~1.5s) for the known network latency.

    `confirm_reads` requires N consecutive matching 'ready' classifications
    before returning, to guard against the same stale-cache race. The
    default 2 reads ≈ 200ms apart adds ~200ms latency in the happy path
    but eliminates a class of phantom-success failures.
    """
    if initial_wait > 0:
        time.sleep(initial_wait)
    deadline = time.monotonic() + timeout_s
    last_text = ""
    interval = poll_interval
    ready_streak = 0
    last_ready_text = None
    while time.monotonic() < deadline:
        try:
            text = cell.api.Text
        except Exception as e:
            logger.debug("Cell read transient failure: %s", e)
            time.sleep(interval)
            continue
        kind = _classify_cell_text(text)
        last_text = text
        if kind == "error":
            raise FormulaError(cell.formula, text)
        if kind == "ready":
            if last_ready_text == text:
                ready_streak += 1
            else:
                ready_streak = 1
                last_ready_text = text
            if ready_streak >= confirm_reads:
                return text
        else:
            ready_streak = 0
            last_ready_text = None
        time.sleep(interval)
        interval = min(interval * 1.5, 1.0)  # backoff
    raise FormulaTimeout(
        f"Cell {cell.address} stuck at {last_text!r} after {timeout_s}s "
        f"(formula: {cell.formula})"
    )


def read_spill_region(
    sht: xw.Sheet,
    anchor: xw.Range,
    *,
    max_rows: int,
    max_cols: int,
    stop_on_empty_row: bool = True,
) -> list[list[Any]]:
    """Read a 2-D region starting at `anchor`, returning nested lists.

    Trims trailing empty rows. Wind spill arrays don't carry a defined size
    on the formula cell, so we scan a generous box and chop on first
    fully-empty row.
    """
    r0, c0 = anchor.row, anchor.column
    block = sht.range((r0, c0), (r0 + max_rows - 1, c0 + max_cols - 1)).value

    if block is None:
        return []
    if not isinstance(block, list):
        return [[block]]
    if block and not isinstance(block[0], list):
        # 1-D return (single column over rows or single row over cols)
        block = [[v] for v in block]

    if stop_on_empty_row:
        out: list[list[Any]] = []
        for row in block:
            if all(v is None or v == "" for v in row):
                break
            out.append(list(row))
        return out
    return [list(r) for r in block]


def read_cell(cell: xw.Range) -> Any:
    return cell.value


# ──────────────────────────────────────────────────────────────────────────────
# Top-level evaluation pipelines
# ──────────────────────────────────────────────────────────────────────────────


@_serialized
def evaluate_scalar(
    formula: str,
    *,
    address: str = "A1",
    timeout_s: float = 30.0,
    session: Optional[ExcelSession] = None,
    clear_before: bool = True,
) -> Any:
    """Write `formula` to scratch, calc, read single value.

    Used by =WSS(single-code, single-field), =TDAYSCOUNT, =TDAYSOFFSET.

    `clear_before` defaults to True — without it, a previous spill at the
    scratch anchor leaves stale dynamic-array state and the new scalar call
    can hit 'RPC server unavailable' instead of completing.
    """
    sess = session or get_session()
    sht = sess.scratch
    if clear_before:
        sess.clear_scratch()
    with sess.manual_calc():
        cell = write_cell(sht, address, formula)
        sess.calculate_full()
    poll_until_ready(cell, timeout_s=timeout_s)
    return read_cell(cell)


@_serialized
def evaluate_batch(
    formulas: dict[str, str],
    *,
    timeout_s: float = 30.0,
    session: Optional[ExcelSession] = None,
) -> dict[str, Any]:
    """Write many scalar formulas at once, single CalculateFull, read all back.

    `formulas` maps cell address → formula. Returns {address: value}. Unlike
    calling `evaluate_scalar` N times, this pays the clear/calc/poll cost ONCE
    for the whole batch — the win is large when N is in the tens (e.g. holders
    writes 40 per-rank UDFs).

    A cell that ends in a Wind/Excel error state is returned as its raw .Text
    string (callers filter via their own _safe()); it does NOT abort the batch.
    Polling waits until every cell has left the 'pending' (Fetching) state or
    the timeout elapses; cells still pending at timeout return their last text.
    """
    sess = session or get_session()
    sht = sess.scratch
    sess.clear_scratch()
    cells: dict[str, xw.Range] = {}
    with sess.manual_calc():
        for addr, formula in formulas.items():
            cells[addr] = write_cell(sht, addr, formula)
        sess.calculate_full()

    time.sleep(0.3)  # CalculateFull is async; let the first values land
    deadline = time.monotonic() + timeout_s
    pending = set(formulas)
    interval = 0.2
    while pending and time.monotonic() < deadline:
        still_pending = set()
        for addr in pending:
            try:
                kind = _classify_cell_text(cells[addr].api.Text)
            except Exception:
                kind = "pending"
            if kind == "pending":
                still_pending.add(addr)
        pending = still_pending
        if not pending:
            break
        time.sleep(interval)
        interval = min(interval * 1.5, 1.0)

    return {addr: read_cell(cell) for addr, cell in cells.items()}


@_serialized
def evaluate_spill(
    formula: str,
    *,
    address: str = "A1",
    expected_rows: int = 1000,
    expected_cols: int = 20,
    timeout_s: float = 60.0,
    session: Optional[ExcelSession] = None,
    clear_before: bool = True,
    settle_timeout_s: float = 6.0,
    incomplete=None,
) -> list[list[Any]]:
    """Write `formula` to scratch, calc, read the spill region.

    `expected_rows` should be generous — over-allocate to avoid clipping.
    Empty trailing rows are trimmed.
    """
    sess = session or get_session()
    sht = sess.scratch
    if clear_before:
        sess.clear_scratch()
    with sess.manual_calc():
        cell = write_cell(sht, address, formula)
        sess.calculate_full()
    poll_until_ready(cell, timeout_s=timeout_s)

    # The anchor being ready does not mean the whole spill is. A WSET read
    # taken right away has come back as one row holding only the anchor value
    # (verified live 2026-11-25). Return once two reads in a row agree.
    block = read_spill_region(
        sht, cell, max_rows=expected_rows, max_cols=expected_cols
    )
    deadline = time.monotonic() + settle_timeout_s
    while True:
        time.sleep(0.3)
        again = read_spill_region(
            sht, cell, max_rows=expected_rows, max_cols=expected_cols
        )
        # `incomplete(block)`: caller's test for a read that cannot be final.
        settled = again == block and not (incomplete and incomplete(again))
        if settled or time.monotonic() >= deadline:
            return again
        block = again


@_serialized
def evaluate_grid(
    formula: str,
    *,
    address: str,
    n_rows: int,
    n_cols: int,
    timeout_s: float = 45.0,
    session: Optional[ExcelSession] = None,
) -> list[list[Any]]:
    """Evaluate a formula that fills a KNOWN-size grid; return all of it.

    For WSS: one row per code, one column per field. `evaluate_spill` is wrong
    for that shape on two counts (both verified live 2026-11-24):

      - it trims at the first fully-empty row, so one code Wind has nothing
        for silently dropped every code AFTER it;
      - it waits on the anchor cell only, so when the FIRST code was the empty
        one the whole call timed out although later rows had data.

    Here the fixed box is read as is (empty rows stay, as None), and the result
    is ready once any cell holds data and two consecutive reads agree.
    """
    sess = session or get_session()
    sht = sess.scratch
    sess.clear_scratch()
    with sess.manual_calc():
        cell = write_cell(sht, address, formula)
        sess.calculate_full()

    box = sht.range(
        (cell.row, cell.column),
        (cell.row + n_rows - 1, cell.column + n_cols - 1),
    )
    time.sleep(0.3)  # CalculateFull is async; let the first values land
    deadline = time.monotonic() + timeout_s
    interval = 0.2
    last: Any = None
    while time.monotonic() < deadline:
        try:
            text = cell.api.Text
            grid = box.options(ndim=2).value
        except Exception as e:
            logger.debug("Grid read transient failure: %s", e)
            time.sleep(interval)
            continue
        if _classify_cell_text(text) == "error":
            raise FormulaError(formula, text)
        cells = [v for row in grid for v in row]
        pending = any(
            isinstance(v, str) and v.strip() and _classify_cell_text(v) == "pending"
            for v in cells
        )
        has_data = any(v is not None and v != "" for v in cells)
        if has_data and not pending:
            if grid == last:
                return [list(r) for r in grid]
            last = grid
        else:
            last = None
        time.sleep(interval)
        interval = min(interval * 1.5, 1.0)
    raise FormulaTimeout(
        f"No cell of the {n_rows}x{n_cols} result grid at {cell.address} was "
        f"filled within {timeout_s}s (formula: {formula})"
    )


@_serialized
def evaluate_edb_spill(
    comment_blob: str,
    *,
    address: str = "A1",
    expected_rows: int = 5000,
    label_rows: int = 5,
    network_wait_s: float = 1.5,
    timeout_s: float = 60.0,
    session: Optional[ExcelSession] = None,
    clear_before: bool = True,
    expected_id: Optional[str] = None,
    settle_timeout_s: float = 20.0,
) -> tuple[dict[str, str], list[list[Any]]]:
    """Drive `=edb()` with a comment payload; return (metadata, data_rows).

    Wind's `=EDB()` UDF reads parameters from `cell.Comment.Text` and writes
    its result as a side effect into adjacent rows:

        (anchor)        : "Wind" placeholder string
        +1 .. +label_rows : 2-col metadata (key, value) — 指标名称/频率/单位/指标ID/来源
        +(label_rows+1) onward : (date, value) data rows in descending date order

    Returns:
        metadata: dict of the 5 label rows ({"指标名称": "...", "频率": "..."})
        data: list of [date, value] pairs (untransposed; date stays a
              datetime, value a float)
    """
    sess = session or get_session()
    sht = sess.scratch
    if clear_before:
        sess.clear_scratch()
    with sess.manual_calc():
        cell = write_cell(sht, address, "=edb()", comment=comment_blob)
        sess.calculate_full()
    poll_until_ready(cell, timeout_s=timeout_s, initial_wait=network_wait_s)

    # The anchor turning "Wind" does NOT mean the result is there: Wind writes
    # the label and data rows asynchronously, sometimes seconds later. Reading
    # right away returned "empty" for codes that have data — and the late
    # write then landed in the scratch of the NEXT call, which returned it
    # under the wrong code (verified live 2026-11-25). So wait for the label
    # rows, require their 指标ID to be the code we asked for, and only then
    # read the data once its length has stopped changing.
    deadline = time.monotonic() + settle_timeout_s
    last_len = -1
    foreign_id = None
    while True:
        block = read_spill_region(sht, cell, max_rows=expected_rows, max_cols=2)

        # A healthy =edb() cell shows "Wind". A bare "Error!" with nothing
        # beside it means the Excel instance is broken, not that the code is bad.
        if block and block[0] and block[0][0] == "Error!":
            raise FormulaError("=edb()", "Error!")
        # WDF.dll writes errors into col B of the formula cell row, e.g.
        #   ['Wind', 'error:Parse data error'] / ['Wind', 'error:无此数据权限']
        if block and len(block[0]) > 1 and isinstance(block[0][1], str):
            err = block[0][1]
            if err.startswith("error:"):
                raise FormulaError("=edb()", err)

        if len(block) >= 1 + label_rows:
            metadata = {}
            for row in block[1 : 1 + label_rows]:
                k = str(row[0]) if row and row[0] is not None else ""
                v = str(row[1]) if len(row) > 1 and row[1] is not None else ""
                if k:
                    metadata[k] = v
            got_id = metadata.get("指标ID", "")
            if expected_id and got_id and got_id != expected_id:
                foreign_id = got_id  # another query's late write; keep waiting
            elif len(block) == last_len:
                data = block[1 + label_rows :]
                data = [r for r in data
                        if len(r) >= 2 and r[0] is not None and r[1] is not None]
                return metadata, data
            else:
                last_len = len(block)

        if time.monotonic() >= deadline:
            break
        time.sleep(0.4)

    if foreign_id:
        raise FormulaError(
            "=edb()",
            f"result region holds indicator {foreign_id}, not the requested "
            f"{expected_id} (a late write from an earlier query)",
        )
    return {}, []


# ──────────────────────────────────────────────────────────────────────────────
# Wind formula builders
# ──────────────────────────────────────────────────────────────────────────────


def _q(s: str) -> str:
    """Quote a value for an Excel formula (escape embedded double quotes)."""
    return '"' + s.replace('"', '""') + '"'


def _option_args(options: str) -> list[str]:
    """Split a `";"`-joined options string into one quoted arg per pair.

    Wind's dispatcher UDFs take options as a ParamArray; a joined string with
    more than one pair is ignored or rejected (WSD and TDAYS ignore it, see
    build_wsd_formula). Always at least one arg, so the formula shape is stable.
    """
    opts = [p.strip() for p in (options or "").split(";") if p.strip()]
    return [_q(p) for p in opts] or [_q("")]


def build_wsd_formula(
    codes: str | list[str],
    fields: str | list[str],
    begin: str,
    end: str = "",
    options: str = "",
) -> str:
    """`=WSD(codes, fields, begin, end, opt1, opt2, …)`.

    Options are a ParamArray (same as WSET): each `key=value` pair must be its
    own positional arg. A single `";"`-joined string ("Period=W;PriceAdj=F")
    is silently IGNORED in its entirety by WDF.dll — verified 2026-06-12:
    the joined form returned daily unadjusted data, the split form returned
    weekly adjusted. We split the legacy joined string here.
    """
    c = ",".join(codes) if isinstance(codes, list) else codes
    f = ",".join(fields) if isinstance(fields, list) else fields
    args = [_q(c), _q(f), _q(begin), _q(end)] + _option_args(options)
    return "=WSD(" + ",".join(args) + ")"


def build_wss_formula(
    codes: str | list[str],
    fields: str | list[str],
    options: str = "",
) -> str:
    """`=WSS(codes, fields, opt1, opt2, …)` — options split like WSD."""
    c = ",".join(codes) if isinstance(codes, list) else codes
    f = ",".join(fields) if isinstance(fields, list) else fields
    return "=WSS(" + ",".join([_q(c), _q(f)] + _option_args(options)) + ")"


def build_wset_formula(
    table: str,
    options: str = "",
    *,
    fields: list[str] | str | None = None,
) -> str:
    """`=WSET(table, opt1, opt2, …)` — multi-positional ParamArray form.

    Wind's wizard-generated WSET formulas split each `key=value` option into
    its own positional ParamArray arg. We do the same because:

      1. `field=` selects which columns to return AND triggers Wind's full
         array-return path (without it, new Excel sometimes refuses to spill
         and returns a scalar).
      2. Single-string `options="...;field=close,pe_ttm"` fails with
         '参数错误' because Wind parses the comma inside `field=` as the next
         positional arg.

    `options` may still be the legacy `";"`-joined string for callers that
    haven't migrated yet — we split it into individual args here.
    """
    args = [_q(table)]
    # Split the joined options into per-pair args
    if options:
        for pair in options.split(";"):
            pair = pair.strip()
            if pair:
                args.append(_q(pair))
    # Inject field= if caller passed an explicit list
    if fields is not None:
        flist = ",".join(fields) if isinstance(fields, list) else fields
        # Don't double-add if caller already had field= in options
        if not any(a.lower().lstrip('"').startswith("field=") for a in args):
            args.append(_q(f"field={flist}"))
    return "=WSET(" + ",".join(args) + ")"


def build_tdays_formula(begin: str, end: str = "", options: str = "") -> str:
    """`=TDAYS(begin, end, opt1, opt2, …)` — options split like WSD (a joined
    "Period=Q;Days=Alldays" was ignored and returned daily trading days)."""
    return "=TDAYS(" + ",".join([_q(begin), _q(end)] + _option_args(options)) + ")"


def build_tdaysoffset_formula(offset: int, begin: str = "", options: str = "") -> str:
    """`=TDaysOffset(refDate, "Offset=N;…")`.

    Wind's Excel UDF signature differs from WindPy: the offset arrives as
    `Offset=N` inside the options string, NOT as a positional arg. We
    splice `Offset=…` into the existing options (caller's options take
    precedence if they already specify it).
    """
    opts = options or ""
    if "offset=" not in opts.lower():
        opts = f"Offset={offset}" + (";" + opts if opts else "")
    return f'=TDaysOffset({_q(begin)},{_q(opts)})'


def build_tdayscount_formula(begin: str, end: str = "", options: str = "") -> str:
    """`=TDAYSCOUNT(begin, end, opt1, opt2, …)` — options split like WSD."""
    return "=TDAYSCOUNT(" + ",".join([_q(begin), _q(end)] + _option_args(options)) + ")"


def build_rtd_formula(code: str, field: str, server: str = "wdf.rtq") -> str:
    """`=RTD(server,,code,field)` — Wind realtime."""
    return f'=RTD({_q(server)},,{_q(code)},{_q(field)})'


def build_wsi_formula(
    code: str, fields: str | list[str], begin: str, end: str = "", options: str = ""
) -> str:
    """`=WSI(code, fields, begin, end, options)` — minute bars."""
    f = ",".join(fields) if isinstance(fields, list) else fields
    return f'=WSI({_q(code)},{_q(f)},{_q(begin)},{_q(end)},{_q(options)})'


def build_wst_formula(
    code: str, fields: str | list[str], begin: str, end: str = "", options: str = ""
) -> str:
    """`=WST(code, fields, begin, end, options)` — tick."""
    f = ",".join(fields) if isinstance(fields, list) else fields
    return f'=WST({_q(code)},{_q(f)},{_q(begin)},{_q(end)},{_q(options)})'
