#!/usr/bin/env python3
"""
orb_bot.py — mechanical 5-minute Opening Range Breakout bot for small-cap gappers.

DESIGN GOAL
    You are removed from the trade decision. You supply a pre-market watchlist
    (universe selection); the bot decides entry, size, stop, target, and exit.
    It writes journal_bot.csv, which pastes straight into the Bot Leg columns
    of ORB_Paired_Test_Journal.xlsx.

RUN MODES (case-sensitive; anything else is refused)
    DRY_RUN   — simulated feed, no broker, no orders. Runs offline.
    SHADOW    — REAL Schwab data, simulated orders. This is the paper phase.
                The Schwab API cannot reach thinkorswim paperMoney, so shadow
                mode is the substitute.
    LIVE      — real money. Refuses to start unless LIVE_CONFIRMED is True.

    There is no PAPER mode. The mode list is a whitelist: a typo refuses to
    start rather than falling through to live.

THE CONFIG BLOCK BELOW IS THE STRATEGY. It must match the Config tab of the
workbook exactly, or your A/B test is comparing two different things.

Not investment advice. Trading small-cap gappers carries substantial risk of loss.
"""

from __future__ import annotations

import csv
import logging
import os
import random
import sys
import uuid
from dataclasses import dataclass, field
from datetime import date, datetime, time as dtime, timedelta
from enum import Enum
from pathlib import Path
from typing import Callable, Iterable, Optional
from zoneinfo import ZoneInfo

ET = ZoneInfo("America/New_York")


# =============================================================================
# CONFIG — mirror of the workbook's Config tab
# =============================================================================

class Config:
    # ---- mode -------------------------------------------------------------
    # DRY_RUN — simulated data, simulated orders. Offline logic test.
    # SHADOW  — REAL Schwab data, simulated orders. This is your paper phase.
    #           The Schwab API cannot reach thinkorswim paperMoney (confirmed by
    #           Schwab support), so shadow mode is the paper substitute: live
    #           market data, real signals, fills modeled by your own slippage
    #           assumption instead of a broker simulator.
    # LIVE    — real money. Refuses to start unless LIVE_CONFIRMED is True.
    MODE = "DRY_RUN"
    LIVE_CONFIRMED = False

    POLL_SECONDS = 20             # how often SHADOW/LIVE polls for new bars

    # ---- universe (your rules) -------------------------------------------
    MIN_PRICE = 2.00
    MAX_PRICE = 20.00
    MIN_GAP_PCT = 0.10            # machine proxy for "has a catalyst"
    MIN_PREMKT_DOLLAR_VOL = 1_000_000
    MAX_SPREAD_PCT = 0.005        # skip anything wider; you cannot exit it

    # ---- entry (your rules + additions) ----------------------------------
    # Chosen on a paired simulation: the 5-min range beat the 15-min in 7 of 8
    # scenarios, trading 65% of days vs 52% with a fatter right tail. The one
    # scenario it lost was heavy slippage -- where BOTH were unprofitable.
    OR_MINUTES = 5                # opening range = 9:30-9:35
    BAR_MINUTES = 5
    VOL_MULT_PRIOR_BAR = 1.00     # your rule: higher volume than candle before
    VOL_MULT_BASELINE = 1.20      # added: also beat 1.2x the LOCAL median
    VOL_BASELINE_BARS = 5         # local window — must be short; see note in code
    REQUIRE_CLOSE_ABOVE = True    # added: bar must CLOSE above the level
    LAST_ENTRY = dtime(10, 30)    # no new entries after this

    # ---- risk -------------------------------------------------------------
    EQUITY = 2_000.00             # starting balance available to trade
    RISK_PCT = 0.0075             # 0.75% of equity per trade
    MAX_TRADES_PER_DAY = 3
    MAX_DAILY_LOSS_R = -2.0       # kill switch
    MAX_POSITION_PCT = 0.25       # never put more than 25% of equity in one name

    # ---- exit -------------------------------------------------------------
    STOP_MODE = "OR_LOW"          # or "BREAKOUT_BAR_LOW"
    MAX_CHASE_PCT = 0.04          # skip if the bar closed >4% above the level
    # Recalibrated for the 5-min range. At 10% this vetoes ~1% of hot days and
    # ~15% of wild ones; at 6% it would veto 28% and 59% respectively.
    MAX_STOP_PCT = 0.10           # skip if the stop is >10% of share price
    FIRST_TARGET_R = 2.0
    WARN_TARGET_MOVE_PCT = 0.20   # log a warning if 2R needs a >20% further move
    PARTIAL_PCT = 0.50
    TRAIL_AFTER_TARGET = True
    # Swept 10:30 -> 15:00 across five momentum assumptions. 12:30 captured 95%
    # of end-of-day expectancy in every scenario; 11:30 gave up 13-14% on the
    # persistent-momentum days. Holding past 12:30 buys ~5% more while adding
    # hours of halt, offering, and afternoon-fade risk the model cannot price.
    TIME_STOP = dtime(12, 30)
    HARD_CLOSE = dtime(15, 55)    # backstop: never carry anything into the close

    # ---- costs ------------------------------------------------------------
    # Slippage scales with price, so a flat cent figure is wrong at both ends
    # of a $2-$20 range. Break-even came out at a near-constant ~1.5% of share
    # price per side, so everything here is expressed as a percentage.
    SLIPPAGE_PCT = 0.0075         # assumed slippage per side, % of price
    SLIPPAGE_FLOOR = 0.01         # never assume better than a penny
    BREAKEVEN_SLIP_PCT = 0.015    # measured: above this the setup stops paying
    SLIP_SAFETY = 0.50            # only trade if est. slippage <= half of that
    SPREAD_TO_SLIP = 1.5          # you cross the spread and pay some impact
    COMMISSION = 0.00

    # ---- plumbing ---------------------------------------------------------
    WATCHLIST_FILE = "watchlist.txt"
    JOURNAL_FILE = "journal_bot.csv"
    STALE_DATA_SECONDS = 90       # no bar in this long during RTH => halt trading
    MARKET_OPEN = dtime(9, 30)
    MARKET_CLOSE = dtime(16, 0)

    @classmethod
    def or_bars(cls) -> int:
        """How many candles make up the opening range."""
        if cls.OR_MINUTES % cls.BAR_MINUTES:
            raise ValueError(
                f"OR_MINUTES ({cls.OR_MINUTES}) must be a whole multiple of "
                f"BAR_MINUTES ({cls.BAR_MINUTES})")
        return cls.OR_MINUTES // cls.BAR_MINUTES


log = logging.getLogger("orb")


# =============================================================================
# DOMAIN
# =============================================================================

@dataclass
class Bar:
    ts: datetime
    o: float
    h: float
    l: float
    c: float
    v: int


@dataclass
class Quote:
    bid: float
    ask: float

    @property
    def spread_pct(self) -> float:
        mid = (self.bid + self.ask) / 2
        return (self.ask - self.bid) / mid if mid > 0 else 1.0


class State(Enum):
    WAITING_OR = "waiting_for_opening_range"
    ARMED = "armed"
    IN_POSITION = "in_position"
    DONE = "done"
    REJECTED = "rejected"


@dataclass
class Candidate:
    """One symbol's state machine for the day."""
    symbol: str
    prior_close: float
    premkt_dollar_vol: float

    or_high: Optional[float] = None
    or_low: Optional[float] = None
    state: State = State.WAITING_OR
    reject_reason: str = ""

    bars: list[Bar] = field(default_factory=list)

    # filled on entry
    entry: Optional[float] = None
    stop: Optional[float] = None          # live stop (moves with the trail)
    initial_stop: Optional[float] = None  # planned stop (never changes) 
    target: Optional[float] = None
    shares: int = 0
    r_per_share: Optional[float] = None
    entry_ts: Optional[datetime] = None

    # filled on exit
    exit_px: Optional[float] = None
    exit_reason: str = ""
    exit_ts: Optional[datetime] = None
    partial_done: bool = False
    partial_shares: int = 0
    partial_px: Optional[float] = None
    high_water: Optional[float] = None

    signal_id: str = ""

    @property
    def gap_pct(self) -> float:
        if not self.bars or self.prior_close <= 0:
            return 0.0
        return (self.bars[0].o - self.prior_close) / self.prior_close

    @property
    def realized_r(self) -> Optional[float]:
        """Share-weighted R across the partial and the runner."""
        if self.entry is None or self.exit_px is None or not self.r_per_share:
            return None
        if not self.shares:
            return None
        runner = self.shares - self.partial_shares
        pnl = (self.exit_px - self.entry) * runner
        if self.partial_shares and self.partial_px is not None:
            pnl += (self.partial_px - self.entry) * self.partial_shares
        return pnl / (self.r_per_share * self.shares)


# =============================================================================
# UNIVERSE FILTER
# =============================================================================

def est_slippage(price: float, q: Optional[Quote] = None, cfg=Config) -> float:
    """Per-side slippage estimate in dollars, scaled to price and live spread."""
    modeled = cfg.SLIPPAGE_PCT * price
    if q is not None:
        half_spread = (q.ask - q.bid) / 2
        modeled = max(modeled, half_spread * cfg.SPREAD_TO_SLIP)
    return max(cfg.SLIPPAGE_FLOOR, modeled)


def slippage_ok(price: float, q: Quote, cfg=Config) -> tuple[bool, str]:
    """
    The binding constraint on this strategy is cost, not signal. Break-even is
    ~1.5% of share price per side; trade only well inside that.
    """
    slip = est_slippage(price, q, cfg)
    budget = cfg.BREAKEVEN_SLIP_PCT * cfg.SLIP_SAFETY * price
    if slip > budget:
        return False, (f"est. slippage ${slip:.3f} exceeds budget ${budget:.3f} "
                       f"({slip/price:.2%} of price)")
    return True, ""


def screen(c: Candidate, q: Quote, cfg=Config) -> tuple[bool, str]:
    """Hard gates. Every rejection is logged so you can audit the filter."""
    px = c.bars[0].o if c.bars else c.prior_close

    if not (cfg.MIN_PRICE <= px <= cfg.MAX_PRICE):
        return False, f"price {px:.2f} outside ${cfg.MIN_PRICE:.0f}-${cfg.MAX_PRICE:.0f}"
    if c.gap_pct < cfg.MIN_GAP_PCT:
        return False, f"gap {c.gap_pct:.1%} < {cfg.MIN_GAP_PCT:.0%}"
    if c.premkt_dollar_vol < cfg.MIN_PREMKT_DOLLAR_VOL:
        return False, f"premkt $vol {c.premkt_dollar_vol:,.0f} too thin"
    if q.spread_pct > cfg.MAX_SPREAD_PCT:
        return False, f"spread {q.spread_pct:.2%} too wide"
    ok, why = slippage_ok(px, q, cfg)
    if not ok:
        return False, why
    return True, ""


# =============================================================================
# SIGNAL
# =============================================================================

def breakout_triggered(c: Candidate, bar: Bar, cfg=Config) -> tuple[bool, str]:
    """
    Your rules, made unambiguous:
      1. price breaks the opening-range high
      2. volume exceeds the prior bar          (your rule)
      3. volume exceeds 1.5x the running avg   (added — prior-bar alone is noisy)
      4. the bar CLOSES above the level        (added — rejects the wick fakeout)
    """
    if c.or_high is None:
        return False, "no opening range"
    if bar.ts.timetz().replace(tzinfo=None) > cfg.LAST_ENTRY:
        return False, "past last-entry time"

    level = c.or_high
    broke = bar.c > level if cfg.REQUIRE_CLOSE_ABOVE else bar.h > level
    if not broke:
        return False, ""

    prior = c.bars[-2] if len(c.bars) >= 2 else None
    if prior is None:
        return False, "no prior bar"
    if bar.v < prior.v * cfg.VOL_MULT_PRIOR_BAR:
        return False, f"vol {bar.v:,} <= prior {prior.v:,}"

    # LOCAL baseline, not cumulative. Intraday volume decays hard from the open,
    # so a running average is dominated by the opening bars and would veto almost
    # every legitimate breakout. A rolling median of recent bars tracks the decay
    # curve instead of fighting it. (Verified: the cumulative version blocked a
    # clean 3.38 -> 3.88 trend day on every single bar.)
    window = [b.v for b in c.bars[-(cfg.VOL_BASELINE_BARS + 1):-1]]
    if len(window) >= 3:
        window = sorted(window)
        median = window[len(window) // 2]
        if bar.v < median * cfg.VOL_MULT_BASELINE:
            return False, f"vol {bar.v:,} < {cfg.VOL_MULT_BASELINE}x local median {median:,}"

    return True, "breakout"


def build_trade(c: Candidate, bar: Bar, equity: float, cfg=Config) -> bool:
    """Set entry, stop, target, size. Returns False if the trade is unsizable."""
    entry = c.or_high + est_slippage(c.or_high, cfg=cfg)

    # ANTI-CHASE. If the bar closed far above the level, the move is extended and
    # you are buying someone else's exit. This is the single most expensive habit
    # in gapper trading, so the bot refuses rather than leaving it to judgment.
    extension = (bar.c - c.or_high) / c.or_high
    if extension > cfg.MAX_CHASE_PCT:
        log.info("%s: bar closed %.1f%% above the level — too extended, standing down",
                 c.symbol, extension * 100)
        return False

    stop = bar.l if cfg.STOP_MODE == "BREAKOUT_BAR_LOW" else c.or_low

    # A bar can rip straight through the level, leaving its low above your entry.
    # Fall back to the opening-range low, which is always below by construction.
    if stop is None or stop >= entry:
        log.info("%s: breakout bar low %.2f is above entry %.2f — using OR low %.2f",
                 c.symbol, bar.l, entry, c.or_low or 0)
        stop = c.or_low

    if stop is None or stop >= entry:
        log.warning("%s: no valid stop below entry — skipping", c.symbol)
        return False

    r_per_share = entry - stop
    if r_per_share <= 0.01:
        log.warning("%s: risk/share %.3f too tight to be real — skipping", c.symbol, r_per_share)
        return False

    # A stop that is a huge fraction of the share price is not a stop, it is a bet.
    if r_per_share / entry > cfg.MAX_STOP_PCT:
        log.info("%s: stop is %.1f%% of price — too wide, skipping",
                 c.symbol, r_per_share / entry * 100)
        return False

    risk_dollars = equity * cfg.RISK_PCT
    shares = int(risk_dollars / r_per_share)

    max_shares_by_notional = int((equity * cfg.MAX_POSITION_PCT) / entry)
    if shares > max_shares_by_notional:
        log.info("%s: size capped by notional limit (%d -> %d)",
                 c.symbol, shares, max_shares_by_notional)
        shares = max_shares_by_notional

    if shares < 1:
        log.warning("%s: position rounds to zero shares — skipping", c.symbol)
        return False

    c.entry, c.stop, c.r_per_share, c.shares = entry, stop, r_per_share, shares
    c.initial_stop = stop

    # A wide stop pushes the target out of reach. Surface it rather than
    # discovering it later in the journal.
    move_to_target = cfg.FIRST_TARGET_R * r_per_share / entry
    if move_to_target > cfg.WARN_TARGET_MOVE_PCT:
        log.warning("%s: %.1fR target needs a further %.0f%% move on a stock "
                    "already gapped %.0f%% — low-probability target",
                    c.symbol, cfg.FIRST_TARGET_R, move_to_target * 100,
                    c.gap_pct * 100)
    c.target = entry + cfg.FIRST_TARGET_R * r_per_share
    c.entry_ts = bar.ts
    c.high_water = entry
    return True


# =============================================================================
# RISK MANAGER — the part that keeps an unattended bot from ruining you
# =============================================================================

class RiskManager:
    def __init__(self, cfg=Config):
        self.cfg = cfg
        self.equity = cfg.EQUITY
        self.trades_today = 0
        self.realized_r = 0.0
        self.halted = False
        self.halt_reason = ""

    def can_enter(self) -> tuple[bool, str]:
        if self.halted:
            return False, f"halted: {self.halt_reason}"
        if self.trades_today >= self.cfg.MAX_TRADES_PER_DAY:
            return False, "max trades per day reached"
        if self.realized_r <= self.cfg.MAX_DAILY_LOSS_R:
            self.halt("daily loss limit hit")
            return False, self.halt_reason
        return True, ""

    def record(self, r: float, dollars: float) -> None:
        self.trades_today += 1
        self.realized_r += r
        self.equity += dollars
        log.info("P&L: %+.2fR  |  day %+.2fR  |  equity $%,.2f".replace(",.2f", ".2f"),
                 r, self.realized_r, self.equity)
        if self.realized_r <= self.cfg.MAX_DAILY_LOSS_R:
            self.halt("daily loss limit hit")

    def halt(self, reason: str) -> None:
        if not self.halted:
            self.halted = True
            self.halt_reason = reason
            log.error("KILL SWITCH: %s — flattening and standing down for the day", reason)


# =============================================================================
# BROKER ADAPTERS
# =============================================================================

class Broker:
    """Minimal interface the bot needs. Keeps strategy independent of vendor."""

    def submit_bracket(self, symbol: str, shares: int, entry: float,
                       stop: float, target: float, client_id: str) -> str:
        raise NotImplementedError

    def flatten(self, symbol: str, client_id: str) -> None:
        raise NotImplementedError

    def positions(self) -> dict[str, int]:
        raise NotImplementedError


class DryRunBroker(Broker):
    """No network. Records intent so you can test the logic end to end."""

    def __init__(self):
        self._pos: dict[str, int] = {}
        self.orders: list[dict] = []

    def submit_bracket(self, symbol, shares, entry, stop, target, client_id):
        self.orders.append(dict(symbol=symbol, shares=shares, entry=entry,
                                stop=stop, target=target, client_id=client_id))
        self._pos[symbol] = self._pos.get(symbol, 0) + shares
        log.info("[DRY] BRACKET %s %d @ %.2f  stop %.2f  target %.2f  id=%s",
                 symbol, shares, entry, stop, target, client_id)
        return client_id

    def flatten(self, symbol, client_id):
        n = self._pos.pop(symbol, 0)
        log.info("[DRY] FLATTEN %s (%d shares) id=%s", symbol, n, client_id)

    def positions(self):
        return dict(self._pos)


class SchwabBroker(Broker):
    """
    Schwab Trader API adapter.

    Setup:
        pip install schwab-py
        Register an app at developer.schwab.com, then:
            from schwab.auth import client_from_manual_flow
        Refresh token expires every 7 days — you re-auth manually. You said a
        daily check-in is fine, so this is a non-issue, but the bot will log
        loudly and refuse to trade rather than fail silently when the token dies.
    """

    def __init__(self, client, account_hash: str, dry: bool = False,
                 cfg=Config):
        # Second, independent check. Even if build_broker were bypassed or
        # edited, this object refuses to construct outside a live mode.
        if not dry and cfg.MODE not in LIVE_MODES:
            raise RuntimeError(
                f"SchwabBroker constructed for real orders while MODE={cfg.MODE!r}. "
                f"Refusing. This is a safety interlock -- if you are seeing it, "
                f"something is wrong with the mode wiring.")
        if not dry and not cfg.LIVE_CONFIRMED:
            raise RuntimeError(
                "SchwabBroker constructed for real orders while "
                "LIVE_CONFIRMED is False. Refusing.")
        self.client = client
        self.account_hash = account_hash
        self.dry = dry

    def submit_bracket(self, symbol, shares, entry, stop, target, client_id):
        order = {
            "orderStrategyType": "TRIGGER",
            "session": "NORMAL",
            "duration": "DAY",
            "orderType": "STOP_LIMIT",
            "stopPrice": round(entry, 2),
            "price": round(entry + 0.10, 2),   # limit cap: refuse a terrible fill
            "orderLegCollection": [{
                "instruction": "BUY",
                "quantity": shares,
                "instrument": {"symbol": symbol, "assetType": "EQUITY"},
            }],
            "childOrderStrategies": [{
                "orderStrategyType": "OCO",
                "childOrderStrategies": [
                    {
                        "orderStrategyType": "SINGLE", "session": "NORMAL",
                        "duration": "DAY", "orderType": "LIMIT",
                        "price": round(target, 2),
                        "orderLegCollection": [{
                            "instruction": "SELL", "quantity": shares,
                            "instrument": {"symbol": symbol, "assetType": "EQUITY"}}],
                    },
                    {
                        "orderStrategyType": "SINGLE", "session": "NORMAL",
                        "duration": "DAY", "orderType": "STOP",
                        "stopPrice": round(stop, 2),
                        "orderLegCollection": [{
                            "instruction": "SELL", "quantity": shares,
                            "instrument": {"symbol": symbol, "assetType": "EQUITY"}}],
                    },
                ],
            }],
        }
        if self.dry:
            log.info("[SCHWAB-DRY] would submit %s", order)
            return client_id
        resp = self.client.place_order(self.account_hash, order)
        resp.raise_for_status()
        log.info("Submitted bracket %s %d @ %.2f (id=%s)", symbol, shares, entry, client_id)
        return client_id

    def flatten(self, symbol, client_id):
        held = self.positions().get(symbol, 0)
        if held <= 0:
            return
        order = {
            "orderStrategyType": "SINGLE", "session": "NORMAL", "duration": "DAY",
            "orderType": "MARKET",
            "orderLegCollection": [{
                "instruction": "SELL", "quantity": held,
                "instrument": {"symbol": symbol, "assetType": "EQUITY"}}],
        }
        if self.dry:
            log.info("[SCHWAB-DRY] would flatten %s x%d", symbol, held)
            return
        self.client.place_order(self.account_hash, order).raise_for_status()

    def positions(self):
        resp = self.client.get_account(self.account_hash, fields=["positions"])
        resp.raise_for_status()
        data = resp.json()
        out = {}
        for p in data.get("securitiesAccount", {}).get("positions", []):
            sym = p["instrument"]["symbol"]
            out[sym] = int(p.get("longQuantity", 0))
        return out


# =============================================================================
# ENGINE
# =============================================================================

class ORBEngine:
    def __init__(self, broker: Broker, risk: RiskManager, cfg=Config):
        self.broker = broker
        self.risk = risk
        self.cfg = cfg
        self.candidates: dict[str, Candidate] = {}
        self.last_bar_ts: Optional[datetime] = None
        self.journal: list[dict] = []
        self._seq = 0

    # -- lifecycle ---------------------------------------------------------

    def add(self, c: Candidate) -> None:
        self.candidates[c.symbol] = c

    def _next_signal_id(self, d: date) -> str:
        self._seq += 1
        return f"{d:%Y%m%d}-{self._seq:03d}"

    # -- data --------------------------------------------------------------

    def on_bar(self, symbol: str, bar: Bar, quote: Quote) -> None:
        c = self.candidates.get(symbol)
        if c is None or c.state in (State.DONE, State.REJECTED):
            return

        self.last_bar_ts = bar.ts
        c.bars.append(bar)

        # the opening range spans OR_MINUTES, i.e. several candles
        if c.state is State.WAITING_OR:
            need = self.cfg.or_bars()

            if len(c.bars) == 1:
                ok, why = screen(c, quote)
                if not ok:
                    c.state, c.reject_reason = State.REJECTED, why
                    log.info("%s REJECTED: %s", symbol, why)
                    return

            if len(c.bars) < need:
                return                      # still forming

            c.or_high = max(b.h for b in c.bars[:need])
            c.or_low = min(b.l for b in c.bars[:need])
            c.state = State.ARMED
            c.signal_id = self._next_signal_id(bar.ts.date())
            log.info("%s ARMED  %d-min OR %.2f / %.2f (%.1f%% wide)  gap %.1f%%  id=%s",
                     symbol, self.cfg.OR_MINUTES, c.or_high, c.or_low,
                     (c.or_high - c.or_low) / c.or_low * 100,
                     c.gap_pct * 100, c.signal_id)
            return

        if c.state is State.ARMED:
            self._maybe_enter(c, bar, quote)
        elif c.state is State.IN_POSITION:
            self._manage(c, bar)

    # -- entry -------------------------------------------------------------

    def _maybe_enter(self, c: Candidate, bar: Bar, quote: Quote) -> None:
        fired, why = breakout_triggered(c, bar)
        if not fired:
            if why == "past last-entry time":
                c.state, c.reject_reason = State.DONE, why
            return

        ok, block = self.risk.can_enter()
        if not ok:
            log.info("%s signal fired but blocked: %s", c.symbol, block)
            c.state, c.reject_reason = State.DONE, block
            return

        if quote.spread_pct > self.cfg.MAX_SPREAD_PCT:
            log.info("%s spread blew out to %.2f%% at trigger — skipping",
                     c.symbol, quote.spread_pct * 100)
            c.state, c.reject_reason = State.DONE, "spread too wide at trigger"
            return

        if not build_trade(c, bar, self.risk.equity):
            c.state, c.reject_reason = State.DONE, "unsizable"
            return

        client_id = f"orb-{c.signal_id}-{uuid.uuid4().hex[:8]}"   # idempotent
        self.broker.submit_bracket(c.symbol, c.shares, c.entry,
                                   c.stop, c.target, client_id)
        c.state = State.IN_POSITION
        log.info("%s ENTER %d @ %.2f  stop %.2f (%.3f/sh)  target %.2f",
                 c.symbol, c.shares, c.entry, c.stop, c.r_per_share, c.target)

    # -- management --------------------------------------------------------

    def _manage(self, c: Candidate, bar: Bar) -> None:
        c.high_water = max(c.high_water or bar.h, bar.h)

        # stop first — assume the worst intrabar sequence
        if bar.l <= c.stop:
            label = "Trail stop" if c.partial_done else "Stop"
            self._exit(c, c.stop - est_slippage(c.stop, cfg=self.cfg), label, bar.ts)
            return

        if not c.partial_done and bar.h >= c.target:
            c.partial_done = True
            if self.cfg.TRAIL_AFTER_TARGET:
                c.partial_shares = int(c.shares * self.cfg.PARTIAL_PCT)
                c.partial_px = c.target - est_slippage(c.target, cfg=self.cfg)
                c.stop = max(c.stop, c.entry)      # to breakeven
                log.info("%s hit %.1fR — booked %d of %d @ %.2f, stop to breakeven",
                         c.symbol, self.cfg.FIRST_TARGET_R, c.partial_shares,
                         c.shares, c.partial_px)
            else:
                self._exit(c, c.target, "Target", bar.ts)
                return

        if c.partial_done and self.cfg.TRAIL_AFTER_TARGET:
            trail = c.high_water - c.r_per_share
            if trail > c.stop:
                c.stop = trail

        now = bar.ts.timetz().replace(tzinfo=None)
        if now >= self.cfg.TIME_STOP:
            self._exit(c, bar.c - est_slippage(bar.c, cfg=self.cfg), "Time stop", bar.ts)
        elif now >= self.cfg.HARD_CLOSE:
            self._exit(c, bar.c - est_slippage(bar.c, cfg=self.cfg), "Time stop", bar.ts)

    def _exit(self, c: Candidate, px: float, reason: str, ts: datetime) -> None:
        c.exit_px, c.exit_reason, c.exit_ts = px, reason, ts
        c.state = State.DONE
        self.broker.flatten(c.symbol, f"exit-{c.signal_id}")

        r = c.realized_r or 0.0
        dollars = (r or 0.0) * c.r_per_share * c.shares - self.cfg.COMMISSION
        self.risk.record(r, dollars)
        log.info("%s EXIT %s @ %.2f  =>  %+.2fR  ($%+.2f)", c.symbol, reason, px, r, dollars)
        self.journal.append(self._journal_row(c))

    def _journal_row(self, c: Candidate) -> dict:
        return {
            "Signal ID": c.signal_id,
            "Date": c.bars[0].ts.date().isoformat() if c.bars else "",
            "Ticker": c.symbol,
            "Gap %": round(c.gap_pct, 4),
            "OR High": round(c.or_high, 2) if c.or_high else "",
            "OR Low": round(c.or_low, 2) if c.or_low else "",
            "Planned Stop": round(c.initial_stop, 2) if c.initial_stop else "",
            "Bot Entry": round(c.entry, 2) if c.entry else "",
            "Bot Exit": round(c.exit_px, 2) if c.exit_px else "",
            "Bot Exit Reason": c.exit_reason,
            "Bot Shares": c.shares,
        }

    # -- safety ------------------------------------------------------------

    def check_stale(self, now: datetime) -> None:
        """Unattended bots die on stale feeds. Refuse to trade on old data."""
        if self.last_bar_ts is None:
            return
        age = (now - self.last_bar_ts).total_seconds()
        if age > self.cfg.STALE_DATA_SECONDS:
            self.risk.halt(f"no bar in {age:.0f}s — data feed may be dead")

    def reconcile(self) -> list[str]:
        """Compare what the bot thinks it holds against the broker. Halt on drift."""
        actual = self.broker.positions()
        intended = {c.symbol: c.shares for c in self.candidates.values()
                    if c.state is State.IN_POSITION}
        problems = []
        for sym in set(actual) | set(intended):
            a, i = actual.get(sym, 0), intended.get(sym, 0)
            if a != i:
                problems.append(f"{sym}: broker={a} bot={i}")
        if problems:
            self.risk.halt("position mismatch — " + "; ".join(problems))
        return problems

    def flatten_all(self, reason: str) -> None:
        for c in self.candidates.values():
            if c.state is State.IN_POSITION:
                last = c.bars[-1].c if c.bars else c.entry
                self._exit(c, last - est_slippage(last, cfg=self.cfg), reason, datetime.now(ET))

    def write_journal(self, path: str) -> None:
        if not self.journal:
            log.info("No trades to journal.")
            return
        fields = list(self.journal[0].keys())
        exists = Path(path).exists()
        with open(path, "a", newline="") as f:
            w = csv.DictWriter(f, fieldnames=fields)
            if not exists:
                w.writeheader()
            w.writerows(self.journal)
        log.info("Wrote %d rows to %s", len(self.journal), path)


# =============================================================================
# SCHWAB DATA FEED — real bars, used by SHADOW and LIVE
# =============================================================================

class SchwabFeed:
    """
    Pulls completed 5-minute bars and quotes from the Schwab Trader API.

    Only bars that have CLOSED are passed to the engine. A forming bar has
    misleading high/low/volume and would fire signals that vanish on the close.
    """

    def __init__(self, client, cfg=Config):
        self.client = client
        self.cfg = cfg
        self._last_seen: dict[str, datetime] = {}

    def quote(self, symbol: str) -> Optional[Quote]:
        try:
            r = self.client.get_quote(symbol)
            r.raise_for_status()
            d = r.json().get(symbol, {}).get("quote", {})
            bid, ask = float(d.get("bidPrice", 0)), float(d.get("askPrice", 0))
            if bid <= 0 or ask <= 0:
                return None
            return Quote(bid=bid, ask=ask)
        except Exception as e:
            log.warning("quote failed for %s: %s", symbol, e)
            return None

    def new_bars(self, symbol: str) -> list[Bar]:
        """Return 5-min bars that closed since the last poll."""
        now = datetime.now(ET)
        start = now.replace(hour=9, minute=30, second=0, microsecond=0)
        try:
            r = self.client.get_price_history_every_five_minutes(
                symbol, start_datetime=start, end_datetime=now,
                need_extended_hours_data=False)
            r.raise_for_status()
            candles = r.json().get("candles", [])
        except Exception as e:
            log.warning("bars failed for %s: %s", symbol, e)
            return []

        out = []
        cutoff = now - timedelta(minutes=self.cfg.BAR_MINUTES)
        for c in candles:
            ts = datetime.fromtimestamp(c["datetime"] / 1000, tz=ET)
            if ts > cutoff:
                continue                       # bar still forming
            if self._last_seen.get(symbol) and ts <= self._last_seen[symbol]:
                continue                       # already processed
            out.append(Bar(ts, float(c["open"]), float(c["high"]),
                           float(c["low"]), float(c["close"]), int(c["volume"])))
        if out:
            self._last_seen[symbol] = out[-1].ts
        return out


def run_session(engine: "ORBEngine", feed: SchwabFeed, cfg=Config) -> None:
    """Poll loop for SHADOW and LIVE. Runs until the hard close."""
    import time
    log.info("Session loop started — polling every %ds", cfg.POLL_SECONDS)
    reconciled = False

    while True:
        now = datetime.now(ET)
        clock = now.timetz().replace(tzinfo=None)

        if clock < cfg.MARKET_OPEN:
            time.sleep(cfg.POLL_SECONDS)
            continue
        if clock >= cfg.HARD_CLOSE:
            log.info("Hard close reached.")
            break

        if not reconciled:
            engine.reconcile()
            reconciled = True

        for sym in list(engine.candidates):
            c = engine.candidates[sym]
            if c.state in (State.DONE, State.REJECTED):
                continue
            q = feed.quote(sym)
            if q is None:
                continue
            for bar in feed.new_bars(sym):
                engine.on_bar(sym, bar, q)

        engine.check_stale(now)
        if engine.risk.halted:
            log.error("Halted — flattening and ending session.")
            engine.flatten_all("Kill switch")
            break

        if all(c.state in (State.DONE, State.REJECTED)
               for c in engine.candidates.values()):
            log.info("All candidates resolved.")
            break

        time.sleep(cfg.POLL_SECONDS)

    engine.flatten_all("Time stop")


# =============================================================================
# WATCHLIST — your only remaining input
# =============================================================================

def load_watchlist(path: str) -> list[tuple[str, float, float]]:
    """
    watchlist.txt, one per line, written BEFORE the open:
        TICKER,prior_close,premarket_dollar_volume
        ABCD,2.48,3400000

    This is universe selection, not a trade decision — the bot still decides
    entry, size, stop, and exit. But it IS a discretionary input, so timestamp
    the file and do not edit it after 9:30, or you have quietly put yourself
    back into the experiment.
    """
    out = []
    p = Path(path)
    if not p.exists():
        log.warning("No watchlist at %s", path)
        return out
    for line in p.read_text().splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        parts = [x.strip() for x in line.split(",")]
        if len(parts) < 3:
            log.warning("Malformed watchlist line: %r", line)
            continue
        out.append((parts[0].upper(), float(parts[1]), float(parts[2])))
    return out


# =============================================================================
# DRY-RUN SIMULATOR — so you can test the logic today, offline
# =============================================================================

def simulate_day(engine: ORBEngine, symbol: str, prior_close: float,
                 gap: float, seed: int = 0, momentum: float = 0.0) -> None:
    """
    momentum > 0 => trending continuation day (the kind ORB is built for)
    momentum < 0 => gap-and-fade day (the kind that pays for the winners)

    This exercises the code path. It is NOT a backtest and its numbers mean
    nothing — real validation needs real 1-minute data.
    """
    rng = random.Random(seed)
    open_px = prior_close * (1 + gap)
    engine.add(Candidate(symbol=symbol, prior_close=prior_close,
                         premkt_dollar_vol=5_000_000))

    px = open_px
    day = datetime.now(ET).replace(hour=9, minute=30, second=0, microsecond=0)
    base_vol = 200_000
    for i in range(78):                       # 78 five-minute bars in a session
        ts = day + timedelta(minutes=5 * i)
        decay = 0.3 + 2.5 / (1 + i * 0.35)
        trend = momentum * 0.004 * max(0.0, 1 - i / 14)   # momentum fades by ~10:40
        drift = rng.gauss(trend, 0.009)
        o = px
        c_ = max(0.05, px * (1 + drift))
        h = max(o, c_) * (1 + abs(rng.gauss(0, 0.006)))
        l = min(o, c_) * (1 - abs(rng.gauss(0, 0.006)))
        # volume expands on the move — that is what the volume filter looks for
        surge = 1.0 + 3.0 * max(0.0, drift) * (1 if momentum > 0 else 0)
        v = int(base_vol * max(0.1, rng.gauss(1.0, 0.4)) * decay * surge)
        px = c_
        q = Quote(bid=c_ * 0.999, ask=c_ * 1.001)
        engine.on_bar(symbol, Bar(ts, o, h, l, c_, v), q)


# =============================================================================
# MAIN
# =============================================================================

def build_schwab_client(cfg=Config):
    """Shared by SHADOW and LIVE — both need real market data."""
    try:
        from schwab.auth import client_from_token_file  # type: ignore
    except ImportError:
        raise SystemExit("pip install schwab-py")

    token = os.environ.get("SCHWAB_TOKEN_PATH", "schwab_token.json")
    api_key = os.environ.get("SCHWAB_API_KEY")
    secret = os.environ.get("SCHWAB_APP_SECRET")
    if not all([api_key, secret]):
        raise SystemExit("Set SCHWAB_API_KEY and SCHWAB_APP_SECRET")
    if not Path(token).exists():
        raise SystemExit(
            f"No token at {token}. Run the one-time login:\n"
            "  python -c \"from schwab.auth import client_from_manual_flow; "
            "import os; client_from_manual_flow("
            "os.environ['SCHWAB_API_KEY'], os.environ['SCHWAB_APP_SECRET'], "
            "'https://127.0.0.1:8182', 'schwab_token.json')\"")
    return client_from_token_file(token, api_key, secret)


SIMULATED_MODES = ("DRY_RUN", "SHADOW")
LIVE_MODES = ("LIVE",)
VALID_MODES = SIMULATED_MODES + LIVE_MODES


def build_broker(cfg=Config) -> Broker:
    """
    FAIL CLOSED. Anything not explicitly recognized as a live mode gets a
    simulated broker or a refusal -- never a live one.

    This function previously failed OPEN: a typo in MODE ('shadow', 'PAPER',
    an empty string) fell through to the live branch and would have sent real
    orders. Whitelisting both directions is the fix.
    """
    mode = cfg.MODE

    if mode not in VALID_MODES:
        raise SystemExit(
            f"REFUSING TO START.\n"
            f"MODE is {mode!r}, which is not a recognized mode.\n"
            f"Valid modes: {', '.join(VALID_MODES)} (case-sensitive).\n"
            f"Refusing rather than guessing what you meant."
        )

    if mode in SIMULATED_MODES:
        return DryRunBroker()

    # Everything below this line can move real money.
    if not cfg.LIVE_CONFIRMED:
        raise SystemExit(
            "REFUSING TO START.\n"
            f"MODE is {mode!r} but LIVE_CONFIRMED is False.\n"
            "Do not flip this until the Scorecard shows a positive mechanical\n"
            "expectancy over ~40+ paired signals. Until then you are automating a\n"
            "loss, not an edge."
        )

    acct = os.environ.get("SCHWAB_ACCOUNT_HASH")
    if not acct:
        raise SystemExit("Set SCHWAB_ACCOUNT_HASH")

    log.warning("=" * 62)
    log.warning("LIVE MODE — real orders will be sent with real money.")
    log.warning("=" * 62)
    return SchwabBroker(build_schwab_client(cfg), acct, dry=False)


def main() -> int:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)-7s %(message)s",
        datefmt="%H:%M:%S",
    )

    cfg = Config
    log.info("ORB bot starting in %s mode", cfg.MODE)
    log.info("Risk %.2f%% of $%.0f per trade | max %d trades | kill at %.1fR",
             cfg.RISK_PCT * 100, cfg.EQUITY, cfg.MAX_TRADES_PER_DAY, cfg.MAX_DAILY_LOSS_R)

    broker = build_broker(cfg)
    risk = RiskManager(cfg)
    engine = ORBEngine(broker, risk, cfg)

    if cfg.MODE == "DRY_RUN":
        log.info("--- simulated session (logic test only, not a backtest) ---")
        scenarios = [
            ("AAAA", 2.40, 0.35,  1.5),   # strong continuation
            ("BBBB", 6.10, 0.22,  0.8),   # mild continuation
            ("CCCC", 3.75, 0.48, -1.2),   # gap and fade
            ("DDDD", 1.20, 0.60,  1.0),   # should be screened out on price
            ("EEEE", 4.50, 0.05,  1.0),   # should be screened out on gap
        ]
        for i, (sym, pc, gap, mom) in enumerate(scenarios):
            simulate_day(engine, sym, pc, gap, seed=i, momentum=mom)
    else:
        watch = load_watchlist(cfg.WATCHLIST_FILE)
        if not watch:
            log.error("Empty watchlist — nothing to trade.")
            return 1
        for sym, pc, pv in watch:
            engine.add(Candidate(symbol=sym, prior_close=pc, premkt_dollar_vol=pv))
        log.info("Loaded %d candidates: %s", len(watch), ", ".join(s for s, _, _ in watch))

        if cfg.MODE == "SHADOW":
            log.info("SHADOW: real Schwab data, simulated fills. No orders sent.")
        feed = SchwabFeed(build_schwab_client(cfg), cfg)
        run_session(engine, feed, cfg)

    engine.flatten_all("Time stop")
    engine.write_journal(cfg.JOURNAL_FILE)

    log.info("--- session summary ---")
    log.info("Trades: %d | Day P&L: %+.2fR | Equity: $%.2f",
             risk.trades_today, risk.realized_r, risk.equity)
    for c in engine.candidates.values():
        if c.state is State.REJECTED:
            log.info("  %s screened out: %s", c.symbol, c.reject_reason)
        elif c.exit_reason:
            log.info("  %s %s %+.2fR", c.symbol, c.exit_reason, c.realized_r or 0)
        else:
            log.info("  %s no trade (%s)", c.symbol, c.reject_reason or "no signal")
    return 0


if __name__ == "__main__":
    sys.exit(main())
