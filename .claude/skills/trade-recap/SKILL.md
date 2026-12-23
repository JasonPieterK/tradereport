---
name: trade-recap
description: Makes a 9:16 replay video of a closed trade from MT5 history (HTML/XLSX report, CSV, screenshot) with real candles, in one of three styles - Terminal, Night Desk, Ledger. Use when the user asks for a trade recap, trade replay, or a video of a trade.
---

# Trade recap video

One closed trade + real candles -> 1080x1920 MP4 with sound, about 20 s.
Needs Python 3.9+, Pillow, ffmpeg (openpyxl only for .xlsx). Run `scripts/recap.py` from a working folder.

## Steps

1. **Get the trade.** Use only the user's own history. Never invent or "improve" prices, size, times or profit.
   - MT5 desktop: Toolbox > History > right-click > Report > HTML or Open XML. `recap.py list REPORT` numbers the trades.
   - CSV export: needs symbol, type, volume, open time, open price, close time, close price, profit.
   - Screenshot or typed details: write `trade.json` (below). Ask only for what is unreadable.
2. **Ask with the AskUserQuestion tool. This step is mandatory: never render before the user answers.** A request such as "make a recap" does not choose any setting, so do not pick defaults silently. Skip only a setting the user already stated, or all of them if the user says to use the defaults. Put the default first in each question and add "(Recommended)". The tool takes at most 4 questions with 2-4 options each, and the user can always type another value, so ask in two calls. If the tool is not available, ask the same questions in one message and wait.

   First call:
   - Style: `terminal` (phone MT5 screen recording: tick-by-tick candles, one-click panel, History tab at the end), `night` (dark, big P&L, target/stop zones), `ledger` (paper journal story), `all`.
   - Range (`--range`): `trade` (around the trade), `trades` (a few candles before the first open to the last close), `4h` (hours before), `day` (full day).
   - Chart timeframe (`--tf`): automatic (omit the flag), `M1`, `M5`, `M15`. `M30`, `H1`, `H4` can be typed.
   - Length (`--length`): automatic (about 14 s for one trade, 18 s for two; omit the flag), 10, 30. Shorter means faster candles.

   Second call (ask only what applies):
   - Theme (`--theme`, only for `terminal` or `all`): `dark`, `light`.
   - Chart scale (`--scale`, not for `terminal` alone): automatic (omit the flag; a full day uses `fit`), `close`, `normal`, `wide`. `fit` can be typed.
   - Several trades: one video each, or one continuous video (`--pick 1,2 --combine`; same symbol, not overlapping, one price scale). If it is not clear which trades, ask that first.
   - Time zone of the trade times (`--tz`): `WIB`, broker server time, `UTC`.
   - Takeaway line (`--note`, only for `ledger` or `all`): no note, or the user types their own words.

   If more than 4 questions apply, make a third call. Then repeat the chosen settings in one line and render.
3. **Get candles** covering the chosen range up to the last exit: about 40 bars before entry, or from 00:00 (in the trade times' zone) for `day`. Fetch at the chosen timeframe or a finer one (without `--tf`, keep the hold around 15-70 bars).
   - Best (exact broker prices): MT5 > View > Symbols > Bars > choose symbol, timeframe, range > Export Bars.
   - Else the Twelve Data connector: `get_time_series(symbol="XAU/USD", interval="1min", start_date="YYYY-MM-DD HH:MM:SS", end_date=..., outputsize=...)`. Save the returned `result` text unchanged to `candles.csv`. Fetch a few extra hours if the broker's time zone differs.
     Twelve Data forex/metal timestamps are Sydney time (UTC+11 in December, UTC+10 in the southern winter), not UTC. Check by comparing the newest bar with the current time, then convert candles to the same zone as the trade times. MT5 history uses broker server time (often UTC+2/+3): pick the offset at which both fills sit inside candles, and tell the user.
   - A screenshot that shows only close times: the open time must come from the user; if you have to assume it, say so.
   - Else any CSV with `datetime,open,high,low,close`.
4. **Render.**
   `python3 scripts/recap.py video --trade REPORT_OR_JSON --pick N --candles candles.csv --style night --out recaps`
   Full day, two trades in one: `... --pick 1,2 --combine --range day --tf M15 --length 32`
   Ledger only: `--note "What I learned"` (the user's words).
5. **Check, then send.** Extract 3-4 frames with ffmpeg and look: entry and exit markers sit on candles, the final P&L equals the history. If the script reports a time shift or a warning, tell the user.

## trade.json

    {"symbol": "XAUUSD", "side": "buy", "lots": 0.5,
     "entry_time": "YYYY-MM-DD HH:MM:SS", "entry": 0.0,
     "exit_time": "YYYY-MM-DD HH:MM:SS", "exit": 0.0,
     "sl": null, "tp": null, "profit": 0.0}

`commission` and `swap` are optional. Add `"sample": true` only for made-up demo trades; the video then says SAMPLE.

## Symbols

Any symbol works with an MT5 bar export (gold, forex, indices, crypto, CFDs).
With Twelve Data: forex, metals and crypto as `XAU/USD`, `EUR/USD`, `BTC/USD`; US stocks and ETFs by ticker. It has no indices (US30, NAS100) or futures, and its prices differ a little from a broker's. Drop broker suffixes (`XAUUSDm`, `GOLD.i#` -> `XAU/USD`).

## Terminal style

Colours are fixed: sell red, buy blue (buttons, entry line, arrows, trade line, timeline), TP green, SL red. A closing deal's arrow takes the opposite side's colour. Profit is blue and loss red, as MT5 shows it.

Ticks inside a candle are simulated: open, high, low, close and the fills are real, the order between them is not. Say so if asked. Use the broker's symbol name in `trade.json` (for example `GOLD.i#`). `--scale` does not apply to it.

## Rules

- The "Replay" tag stays on every video. Do not remove it or add a real broker's or platform's logo.
- Every video shows a live clock and a timeline in the trade times' zone. Pass `--tz` with its label (default `WIB`); convert broker times to the user's zone first.
- Icons: Phosphor, bundled in `assets/` (MIT).
- Videos are 60 fps.
- Scale-ins and partial closes count as separate trades. For `--combine`, `trade.json` may be a list.
- Fonts download from Google Fonts on first run (open licences); without network a system font is used.
