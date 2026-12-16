#!/usr/bin/env python3
"""Fetch latest prices for data/tickers.json via yfinance and write data/prices.json."""
import json
import sys
from datetime import datetime, timezone
from pathlib import Path

import yfinance as yf

ROOT = Path(__file__).resolve().parent.parent
TICKERS_FILE = ROOT / "data" / "tickers.json"
PRICES_FILE = ROOT / "data" / "prices.json"


def num(v):
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return f if f == f and f > 0 else None  # drop NaN / non-positive


def currency_for(symbol, fast):
    cur = None
    try:
        cur = fast.get("currency")
    except Exception:
        pass
    if cur:
        return str(cur).upper()
    return "CAD" if symbol.upper().endswith((".TO", ".V", ".CN")) else "USD"


def fetch(symbol):
    t = yf.Ticker(symbol)
    fast = t.fast_info
    price = prev = None
    try:
        price = num(fast.get("lastPrice"))
    except Exception:
        pass
    try:
        prev = num(fast.get("previousClose"))
    except Exception:
        pass
    closes = None
    if price is None or prev is None:
        hist = t.history(period="5d")
        closes = [c for c in (num(x) for x in hist["Close"].tolist()) if c is not None] if not hist.empty else []
        if price is None and closes:
            price = closes[-1]
        if prev is None and len(closes) >= 2:
            prev = closes[-2]
    if price is None:
        return None
    return {"symbol": symbol, "price": price, "previousClose": prev, "currency": currency_for(symbol, fast)}


def main():
    tickers = json.loads(TICKERS_FILE.read_text())["tickers"]
    quotes = {}
    for sym in tickers:
        try:
            q = fetch(sym)
        except Exception as e:
            print(f"{sym}: error {e}", file=sys.stderr)
            continue
        if q is None:
            print(f"{sym}: no price found", file=sys.stderr)
            continue
        quotes[sym] = q
    if not quotes:
        sys.exit("No quotes fetched; leaving prices.json untouched.")
    out = {
        "updatedAt": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "source": "yfinance",
        "quotes": quotes,
    }
    PRICES_FILE.write_text(json.dumps(out, indent=2) + "\n")
    print(f"Wrote {len(quotes)}/{len(tickers)} quotes to {PRICES_FILE}")


if __name__ == "__main__":
    main()
