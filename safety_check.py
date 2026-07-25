#!/usr/bin/env python3
"""
safety_check.py — verify the bot cannot place a live order.

Run this yourself. Do not take anyone's word for it, including mine.

    python safety_check.py

Run it again after ANY edit to orb_bot.py, and again on the morning you
first run shadow mode. It exits non-zero if anything fails.
"""
import inspect
import os
import sys

import orb_bot as ob
from orb_bot import (Config, DryRunBroker, SchwabBroker, SchwabFeed,
                     LIVE_MODES, SIMULATED_MODES, VALID_MODES)

FAILURES = []


def check(name, condition, detail=""):
    ok = bool(condition)
    print(f"  [{'PASS' if ok else 'FAIL'}] {name}")
    if detail and not ok:
        print(f"         {detail}")
    if not ok:
        FAILURES.append(name)
    return ok


print("=" * 66)
print("SAFETY CHECK — can this bot place a live order?")
print("=" * 66)

# ---------------------------------------------------------------------------
print("\n1. Mode whitelist (typos must refuse, not fall through)")
saved_mode, saved_conf = Config.MODE, Config.LIVE_CONFIRMED
os.environ.setdefault("SCHWAB_ACCOUNT_HASH", "test")
ob.build_schwab_client = lambda cfg=None: object()   # simulate a set-up machine

for mode in ["PAPER", "shadow", "Shadow", "SHADOWW", "", "dry_run", "live",
             "SHADOW ", " SHADOW", None, 0]:
    Config.MODE, Config.LIVE_CONFIRMED = mode, False
    try:
        b = ob.build_broker(Config)
        safe = isinstance(b, DryRunBroker)
    except (SystemExit, Exception):
        safe = True
    check(f"MODE={mode!r} does not produce a live broker", safe)

# ---------------------------------------------------------------------------
print("\n2. Simulated modes produce a simulated broker")
for mode in SIMULATED_MODES:
    Config.MODE, Config.LIVE_CONFIRMED = mode, False
    b = ob.build_broker(Config)
    check(f"MODE={mode} -> DryRunBroker", isinstance(b, DryRunBroker))

# ---------------------------------------------------------------------------
print("\n3. LIVE_CONFIRMED gate")
for mode in LIVE_MODES:
    Config.MODE, Config.LIVE_CONFIRMED = mode, False
    try:
        ob.build_broker(Config)
        check(f"MODE={mode} + LIVE_CONFIRMED=False refuses", False,
              "It constructed a live broker!")
    except SystemExit:
        check(f"MODE={mode} + LIVE_CONFIRMED=False refuses", True)

# ---------------------------------------------------------------------------
print("\n4. Independent interlock inside SchwabBroker")
Config.MODE, Config.LIVE_CONFIRMED = "SHADOW", False
try:
    SchwabBroker(object(), "x", dry=False)
    check("SchwabBroker refuses to build in SHADOW", False, "It built!")
except RuntimeError:
    check("SchwabBroker refuses to build in SHADOW", True)

Config.MODE, Config.LIVE_CONFIRMED = "LIVE", False
try:
    SchwabBroker(object(), "x", dry=False)
    check("SchwabBroker refuses when LIVE_CONFIRMED=False", False, "It built!")
except RuntimeError:
    check("SchwabBroker refuses when LIVE_CONFIRMED=False", True)

# ---------------------------------------------------------------------------
print("\n5. DryRunBroker has no network path")
src = inspect.getsource(DryRunBroker)
for token in ["requests", "urllib", "socket", "http", "place_order",
              "self.client"]:
    check(f"DryRunBroker contains no {token!r}", token not in src)

# ---------------------------------------------------------------------------
print("\n6. SHADOW-mode data calls are read-only")
feed_src = inspect.getsource(SchwabFeed)
calls = sorted(set(l.split("self.client.")[1].split("(")[0]
                   for l in feed_src.splitlines() if "self.client." in l))
print(f"       API calls used: {', '.join(calls)}")
check("no order/place call in the data feed",
      not any(("order" in c.lower() or "place" in c.lower()) for c in calls))

# ---------------------------------------------------------------------------
print("\n7. Only one construction site for the live broker")
bot_src = inspect.getsource(ob)
sites = bot_src.count("SchwabBroker(")
check("exactly one SchwabBroker( construction site (plus its class def)",
      sites <= 2, f"found {sites}")

# ---------------------------------------------------------------------------
print("\n8. Current saved configuration")
Config.MODE, Config.LIVE_CONFIRMED = saved_mode, saved_conf
print(f"       MODE            = {Config.MODE!r}")
print(f"       LIVE_CONFIRMED  = {Config.LIVE_CONFIRMED}")
check("current config is not live",
      Config.MODE in SIMULATED_MODES or not Config.LIVE_CONFIRMED)

# ---------------------------------------------------------------------------
print("\n" + "=" * 66)
if FAILURES:
    print(f"{len(FAILURES)} CHECK(S) FAILED — do not run this bot:")
    for f in FAILURES:
        print(f"  - {f}")
    sys.exit(1)

print("All checks passed.")
print()
print("What this proves: with MODE set to a simulated value, there is no")
print("code path from a signal to a Schwab order.")
print()
print("What it does NOT prove:")
print("  - that schwab-py itself behaves (third-party library, not audited)")
print("  - that you won't set MODE='LIVE' and LIVE_CONFIRMED=True yourself")
print("  - anything about whether the STRATEGY makes money")
print("=" * 66)
