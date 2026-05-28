"""RTD (Real-Time Data) helper for wind_get_realtime.

Wind exposes realtime quotes in Excel via `=RTD("wdf.rtq",,"<code>","<field>")`.

Phase 0b probe confirmed (account B, 2026-05-28):
  =RTD("wdf.rtq",,"600030.SH","LastPrice")  → 25.35      (real, ~0.5s)
  =RTD("wdf.rtq",,"AAPL.O","LastPrice")     → 311.71     (live ticking)
  =RTD("wdf.rtq",,"0700.HK","LastPrice")    → 425.00
  =RTD("wdf.rtq",,"600030.SH","ChangePct")  → '23:05:18' (??? — field name suspect;
                                              probably need 'PctChange' or 'pct_chg'
                                              instead; ChangePct may be a time field)

Known unknowns to nail down in Phase 2c:
  - The canonical RTD field name vocabulary. Wind has many: LastPrice, Volume,
    Amount, Open, High, Low, PreClose, Bid1..Bid5, Ask1..Ask5, BidVol1, AskVol1,
    Spread, etc. Need to find a reference list (probably in Wind help).
  - Whether subscriptions persist across calls (likely yes — RTD topics stay
    subscribed in Excel until DisconnectData or sheet clear). For our
    snapshot-style wind_get_realtime tool, subscribe → wait briefly → snapshot
    → DON'T disconnect (allow caching). For dedicated subscription tools (if
    we add them later), explicit lifecycle.
  - Whether RTD cells stuck at 0 means "no data yet" or "auth tier missing".
    Probe started with all cells at 0 then values came at t=0.5s.

Pattern (skeleton — Phase 2c implementation):

    def snapshot_realtime(session, codes: list[str], fields: list[str],
                          wait_s: float = 2.0) -> list[dict]:
        # Allocate cells in scratch sheet, one per (code, field)
        # Write =RTD("wdf.rtq",,code,field) formulas in batch (manual calc)
        # Calculate, then poll cells until all are non-zero OR timeout
        # Snapshot all values into list[dict] in same shape as WSQ output
        # Return; subscriptions stay alive on the sheet for next call
        ...

⚠ Important: WSQ formula (`=WSQ(...)`) is `#NAME?` on this account (not
licensed). RTD is a SEPARATE Excel license that IS active. So
`wind_get_realtime` in this MCP MUST go through RTD, not WSQ. See
[[wind-auth-tier-model]] memory.
"""

from __future__ import annotations
