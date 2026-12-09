#!/usr/bin/env python3
"""
import_csv_portfolio.py
=======================

Multi-brokerage CSV portfolio importer for the BC retirement calculator.

Scans ``statements/`` for ``.csv`` exports, auto-detects the platform from the column headers,
drops duplicate / overlapping files, converts USD to CAD, and reconciles market value and
book value (ACB) by retirement bucket:

    RRSP/RRIF  |  TFSA  |  Non-Registered  |  Corporate / HoldCo  |  (cash is kept inside each account)
    plus Real Estate / Mortgages from Quicken.

It prints a summary table and writes ``data/portfolio_snapshot.json``, which
``generate_calculator.py`` picks up automatically to fill ``bc_retirement_calculator.xlsx``.
Everything runs locally; ``statements/`` and ``data/`` are git-ignored.

Supported exports (detected from the headers, not the file name)
---------------------------------------------------------------
* Wealthsimple holdings   Account Name / Account Type, Symbol, Quantity, Market Value (+ currency),
                          Book Value (CAD) or Cost Basis.  Activity files have no balances: skipped.
* TD Direct Investing     Symbol, Description, Quantity, Price, Book Cost, Market Value, Currency.
  (WebBroker)             The 11-column Activity export is recognised and skipped.  TD omits the account
                          type, so name the file with a prefix (td_rrsp_*.csv, td_tfsa_*.csv,
                          td_corp_*.csv, td_nonreg_*.csv), pass --tag, or answer the prompt.
* Interactive Brokers     Flex Query CSV (ClientAccountID, AccountAlias, Symbol, Position, MarkPrice,
                          PositionValue, CostBasisMoney, CurrencyPrimary, EndingCash ...).  Accounts are
                          mapped with ACCOUNT_MAP below (or --map U1234567=TFSA).
* Quicken                 Net Worth / Account Balances / Portfolio Value CSV (hierarchical rows).

Usage
-----
    pip install pandas
    python import_csv_portfolio.py                 # statements/ -> data/portfolio_snapshot.json
    python import_csv_portfolio.py --fx 1.36 --generate
    python import_csv_portfolio.py --demo          # built-in sample data, nothing real is read or kept
    python import_csv_portfolio.py --tag td_misc.csv=TFSA --map U1234567=Corporate --ignore quicken
"""

import argparse
import csv
import hashlib
import io
import json
import re
import sys
import tempfile
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
USD_CAD_RATE = 1.38                                   # USD -> CAD; override with --fx
STATEMENTS_DIR = HERE / "statements"
SNAPSHOT_PATH = HERE / "data" / "portfolio_snapshot.json"

# IBKR: ClientAccountID or AccountAlias -> bucket.  Values: RRSP, TFSA, Non-Registered, Corporate.
# Anything not listed here falls back to the alias text (e.g. "Corp HoldCo") and is flagged if still unknown.
ACCOUNT_MAP = {
    # "U1234567": "Non-Registered",
    # "U7654321": "Corporate",
    # "My RRSP":  "RRSP",
}

BUCKET_LABEL = {"RRSP": "RRSP/RRIF", "TFSA": "TFSA", "NONREG": "Non-Registered", "CORP": "Corporate / HoldCo",
                "REAL_ESTATE": "Real Estate", "MORTGAGE": "Mortgage", "IGNORE": "Ignored"}

# Checked in order, first match wins.  Mirrored in index.html.
RULES = [
    ("TFSA", r"\btfsa\b|tax[- ]?free savings|\bceli\b"),
    ("RRSP", r"\brrsp\b|\brrif\b|\blira\b|\blif\b|\blrsp\b|\bprif\b|\bspousal\b|registered retirement|"
             r"retirement income fund|locked[- ]in|\breer\b|\bferr\b"),
    ("CORP", r"\bcorp\b|corporat|holdco|hold co\b|\binc\b|\bltd\b|\bpc\b|professional corp"),
    ("MORTGAGE", r"mortgage|heloc|line of credit|\bloc\b"),
    ("IGNORE", r"credit card|car loan|auto loan|student loan|vehicle|automobile"),
    ("REAL_ESTATE", r"real estate|property|house|\bhome\b|condo|residence|rental|townhouse|cabin|\bland\b"),
    ("NONREG", r"non[- ]?reg(istered)?|individual|joint|\bcash\b|margin|taxable|personal|brokerage|"
               r"unregistered|chequing|checking|savings|\bhisa\b"),
]
RENTAL_HINT = r"rental|investment property|income property|revenue|tenant|suite|strata unit|\brent\b"
CASH_TEXT = r"\bcash\b|money market|high[- ]interest|\bhisa\b|sweep|chequing|checking|savings account"
CASH_SYMBOLS = {"CASH", "CAD", "USD", "CAD CASH", "USD CASH", "CASH CAD", "CASH USD", "$CASH"}
# Registered/explicit hints only: file names and statement preambles also mention things like "Inc.".
NAME_TAGS = {"rrsp": "RRSP", "rrif": "RRSP", "lira": "RRSP", "lif": "RRSP", "spousal": "RRSP", "tfsa": "TFSA",
             "nonreg": "NONREG", "nr": "NONREG", "margin": "NONREG", "cash": "NONREG", "personal": "NONREG",
             "individual": "NONREG", "joint": "NONREG", "corp": "CORP", "corporate": "CORP", "holdco": "CORP"}


# --------------------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------------------
def classify(text):
    """Bucket code for an account label, or None when nothing matches."""
    t = re.sub(r"[_/]+", " ", str(text or "")).lower()
    for bucket, rx in RULES:
        if re.search(rx, t):
            return bucket
    return None


def normalize_bucket(value):
    """'RRSP', 'rrsp/rrif', 'Non-Registered', 'Corporate / HoldCo' ... -> bucket code (or None)."""
    s = str(value or "").strip()
    if s.upper() in BUCKET_LABEL:
        return s.upper()
    return classify(s)


def hint_from_name(stem):
    """Account type from a file name such as td_rrsp_2026-12.csv."""
    s = stem.lower()
    if re.search(r"non[-_ ]?reg", s):
        return "NONREG"
    for tok in re.split(r"[^a-z0-9]+", s):
        if tok in NAME_TAGS:
            return NAME_TAGS[tok]
    return None


def num(v):
    """'$1,234.50' -> 1234.5, '(12.00)' -> -12.0, '1.5E+03' -> 1500.0 (via Decimal, so no float round-trip), '' -> None."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return None if v != v else float(v)
    s = str(v).strip().replace("−", "-")
    if s in ("", "-", "--", "n/a", "N/A", "NA"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    s = re.sub(r"[\s$,()]|CAD$|USD$", "", s, flags=re.I)
    if not re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?", s):
        return None
    try:
        x = float(Decimal(s))
    except InvalidOperation:
        return None
    return -abs(x) if neg else x


def currency(v, default="CAD"):
    s = re.sub(r"[^A-Z]", "", str(v or "").upper())
    if not s:
        return default
    if s in ("USD", "US", "USDOLLAR", "USD$"):
        return "USD"
    if s in ("CAD", "CA", "C"):
        return "CAD"
    return s


def find_col(low, names, exclude_words=(), used=()):
    """First header equal to one of ``names`` (in priority order), then the first containing one."""
    for n in names:
        for i, h in enumerate(low):
            if h == n and i not in used:
                return i
    for n in names:
        if len(n) < 5:
            continue
        for i, h in enumerate(low):
            if n in h and i not in used and not any(w in h for w in exclude_words):
                return i
    return None


def cell(r, i):
    return r[i].strip() if i is not None and i < len(r) else ""


def mask(acct_id):
    s = re.sub(r"\s", "", str(acct_id or ""))
    return ("…" + s[-4:]) if len(s) > 4 else s


def is_cash_row(symbol, text):
    return symbol.strip().upper() in CASH_SYMBOLS or bool(re.search(CASH_TEXT, text or "", re.I))


def find_header(rows, pred, limit=80):
    for i, r in enumerate(rows[:limit]):
        low = [c.strip().lower() for c in r]
        if any(low) and pred(low):
            return i, low
    return None, None


def stem_key(stem):
    s = re.sub(r"\(\d+\)|\bcopy\b|\d{4}[-_]?\d{2}[-_]?\d{2}|\d{6,8}", " ", stem.lower())
    return re.sub(r"[^a-z]+", "_", s).strip("_")


def holding(src, broker, key, label, bucket, guessed, symbol="", desc="", qty=None, cash=False,
            cur="CAD", mv=0.0, acb=None, acb_cur=None, rental=False, note=""):
    return dict(file=src["name"], broker=broker, key=key, account=label, bucket=bucket, guessed=bool(guessed),
                symbol=symbol, desc=desc, qty=qty, cash=bool(cash), cur=cur, mv=mv, acb=acb,
                acb_cur=acb_cur or cur, rental=bool(rental), note=note)


# --------------------------------------------------------------------------------------
# Wealthsimple
# --------------------------------------------------------------------------------------
def is_activity(low):
    j = " ".join(low)
    return (("trade date" in j and ("action" in j or "net amount" in j))
            or "activity_type" in j or "activity type" in j or ("transaction_date" in j and "net_cash_amount" in j)
            or ("transaction date" in j and "settlement date" in j and "market value" not in j))


def parse_wealthsimple(rows, src, hi, low):
    ci = dict(
        type=find_col(low, ["account type", "account classification"]),
        name=find_col(low, ["account name", "account"]),
        no=find_col(low, ["account number", "account no", "account id", "account #"]),
        sym=find_col(low, ["symbol", "ticker"]),
        desc=find_col(low, ["name", "security name", "security", "description"]),
        sec=find_col(low, ["security type", "asset class"]),
        qty=find_col(low, ["quantity", "shares", "units"]),
        mv=find_col(low, ["market value (cad)", "market value", "total market value", "current value", "value"],
                    ("currency", "unrealized", "%", "change")),
        bv=find_col(low, ["book value (cad)", "book value cad", "book value", "book cost", "cost basis",
                          "adjusted cost base", "acb", "total cost"], ("currency", "per share", "average", "avg")),
    )
    ci["cur"] = find_col(low, ["market value currency", "currency", "market price currency", "curr", "ccy"])
    mv_cad = ci["mv"] is not None and "(cad)" in low[ci["mv"]]
    bv_cad = ci["bv"] is not None and "(cad)" in low[ci["bv"]]
    hint = hint_from_name(Path(src["name"]).stem)
    out = []
    for r in rows[hi + 1:]:
        mv = num(cell(r, ci["mv"]))
        if mv is None:
            continue
        symbol, desc = cell(r, ci["sym"]), cell(r, ci["desc"])
        if re.match(r"\s*(grand\s+)?total", f"{symbol} {desc} {cell(r, ci['name'])}", re.I):
            continue
        atype, aname, ano = cell(r, ci["type"]), cell(r, ci["name"]), cell(r, ci["no"])
        bucket = classify(atype) or classify(aname) or hint
        guessed = bucket is None
        bucket = bucket or "NONREG"
        label = (atype or aname or Path(src["name"]).stem).replace("_", " ").strip()
        if ano:
            label += " " + mask(ano)
        cur = "CAD" if mv_cad else currency(cell(r, ci["cur"]))
        out.append(holding(src, "Wealthsimple", ("Wealthsimple", ano or f"{aname}|{atype}"), label, bucket, guessed,
                           symbol, desc, num(cell(r, ci["qty"])),
                           is_cash_row(symbol, f"{desc} {cell(r, ci['sec'])}"), cur, mv,
                           num(cell(r, ci["bv"])), "CAD" if bv_cad else cur))
    return out, None


# --------------------------------------------------------------------------------------
# TD Direct Investing (WebBroker)
# --------------------------------------------------------------------------------------
def parse_td(rows, src, hi, low):
    ci = dict(
        sym=find_col(low, ["symbol"]), desc=find_col(low, ["description", "security", "name"]),
        qty=find_col(low, ["quantity", "shares", "units"]),
        mv=find_col(low, ["market value", "market value (cad)", "value"], ("currency", "unrealized", "%", "change")),
        bv=find_col(low, ["book cost", "book value", "book cost (cad)", "adjusted cost base", "cost basis", "acb"],
                    ("currency", "per share", "average", "avg")),
        px=find_col(low, ["price", "market price", "last price"]), cur=find_col(low, ["currency", "curr", "ccy"]))
    pre = " ".join(" ".join(r) for r in rows[:hi])
    m = re.search(r"(?:account|acct)[^0-9A-Za-z]{0,6}([0-9][0-9A-Za-z-]{5,})", pre, re.I)
    ano = m.group(1) if m else ""
    stem = Path(src["name"]).stem
    bucket = hint_from_name(stem)
    if bucket is None:                       # registered / explicit words only; "Inc." etc. in a preamble means nothing
        bucket = next((b for b, rx in (("TFSA", r"\btfsa\b"), ("RRSP", r"\brrsp\b|\brrif\b|\blira\b"),
                                       ("NONREG", r"non[- ]?registered|\bmargin\b"),
                                       ("CORP", r"corporate account|\bholdco\b")) if re.search(rx, pre, re.I)), None)
    guessed = bucket is None
    bucket = bucket or "NONREG"
    label = f"TD {BUCKET_LABEL[bucket]}" + (" " + mask(ano) if ano else "")
    key = ("TD", ano or stem_key(stem))
    pre_cur = "USD" if re.search(r"\busd\b|u\.s\. dollar", pre, re.I) else "CAD"
    out = []
    for r in rows[hi + 1:]:
        symbol, desc = cell(r, ci["sym"]), cell(r, ci["desc"])
        if re.match(r"\s*(grand\s+)?total", f"{symbol} {desc}", re.I) or not (symbol or desc):
            continue
        qty, px = num(cell(r, ci["qty"])), num(cell(r, ci["px"]))
        mv = num(cell(r, ci["mv"]))
        if mv is None and qty is not None and px is not None:
            mv = qty * px
        if mv is None:
            continue
        cur = currency(cell(r, ci["cur"]), pre_cur)
        out.append(holding(src, "TD Direct Investing", key, label, bucket, guessed, symbol, desc, qty,
                           is_cash_row(symbol, desc), cur, mv, num(cell(r, ci["bv"])), cur))
    return out, ("account type unknown: tag it (td_rrsp_*.csv, --tag, or the prompt)" if guessed and out else None)


# --------------------------------------------------------------------------------------
# Interactive Brokers (Flex Query)
# --------------------------------------------------------------------------------------
IB_MARKERS = {"BOF", "EOF", "BOA", "EOA", "BOS", "EOS"}


def ibkr_bucket(acct_id, alias, mapping):
    for k in (acct_id, alias):
        if k and k in mapping and normalize_bucket(mapping[k]):
            return normalize_bucket(mapping[k]), False
    for k in (acct_id, alias):                                    # case-insensitive
        for mk, mv in mapping.items():
            if k and mk.lower() == k.lower() and normalize_bucket(mv):
                return normalize_bucket(mv), False
    b = classify(alias)
    return (b, False) if b and b not in ("REAL_ESTATE", "MORTGAGE", "IGNORE") else ("NONREG", True)


def parse_ibkr(rows, src, mapping):
    """Flex Query CSVs repeat a header row per section; HEADER/DATA-prefixed files are handled too."""
    sections, cur_hdr, cur_rows = [], None, []

    def flush():
        if cur_hdr is not None:
            sections.append((cur_hdr, cur_rows))

    for r in rows:
        cells = [c.strip() for c in r]
        if not any(cells) or cells[0] in IB_MARKERS:
            continue
        off = 2 if cells[0] in ("HEADER", "DATA") and len(cells) > 2 else 0
        body = cells[off:]
        if "clientaccountid" in [c.lower() for c in body]:
            flush()
            cur_hdr, cur_rows = [c.lower() for c in body], []
        elif cur_hdr is not None and (off == 0 or cells[0] == "DATA"):
            cur_rows.append(body)
    flush()
    out, notes = [], []
    for hdr, data in sections:
        ci = {n: find_col(hdr, [n]) for n in ["clientaccountid", "accountalias", "symbol", "description", "position",
                                             "quantity", "markprice", "positionvalue", "marketvalue", "costbasismoney",
                                             "currencyprimary", "endingcash", "assetclass", "levelofdetail", "currency"]}
        qty_i = ci["position"] if ci["position"] is not None else ci["quantity"]
        val_i = ci["positionvalue"] if ci["positionvalue"] is not None else ci["marketvalue"]
        cur_i = ci["currencyprimary"] if ci["currencyprimary"] is not None else ci["currency"]
        is_pos = ci["symbol"] is not None and val_i is not None
        is_cash = ci["endingcash"] is not None
        if not (is_pos or is_cash):
            continue
        if ci["levelofdetail"] is not None and any(cell(d, ci["levelofdetail"]).upper() == "SUMMARY" for d in data):
            data = [d for d in data if cell(d, ci["levelofdetail"]).upper() in ("SUMMARY", "")]   # drop LOT rows
        for d in data:
            acct_id, alias = cell(d, ci["clientaccountid"]), cell(d, ci["accountalias"])
            if not acct_id or acct_id.lower() == "clientaccountid":
                continue
            bucket, guessed = ibkr_bucket(acct_id, alias, mapping)
            label = (alias + " " if alias else "IBKR ") + mask(acct_id)
            key = ("IBKR", acct_id)
            cur = currency(cell(d, cur_i))
            if is_pos:
                mv = num(cell(d, val_i))
                if mv is None or cell(d, ci["assetclass"]).upper() == "CASH":   # CASH asset class = FX positions, already in cash
                    continue
                out.append(holding(src, "Interactive Brokers", key, label, bucket, guessed, cell(d, ci["symbol"]),
                                   cell(d, ci["description"]), num(cell(d, qty_i)), False, cur, mv,
                                   num(cell(d, ci["costbasismoney"])), cur))
            else:
                if cur.upper().startswith("BASE"):                              # BASE_SUMMARY duplicates the per-currency rows
                    continue
                cash = num(cell(d, ci["endingcash"]))
                if cash:
                    out.append(holding(src, "Interactive Brokers", key, label, bucket, guessed, f"CASH {cur}",
                                       "Ending cash", cash, True, cur, cash, cash, cur))
    if not out:
        return [], "Flex Query without positions or EndingCash sections"
    if any(h["guessed"] for h in out):
        notes.append("IBKR account not in ACCOUNT_MAP: assumed Non-Registered")
    return out, "; ".join(notes) or None


# --------------------------------------------------------------------------------------
# Quicken (hierarchical Net Worth / Account Balances / Portfolio Value)
# --------------------------------------------------------------------------------------
DATE_HDR = re.compile(r"^\d{1,4}[/-]\d{1,2}[/-]\d{1,4}$")
SKIP_ROW = re.compile(r"^(grand\s+|overall\s+)?total\b|^net worth\b|^total$", re.I)


def parse_quicken(rows, src, hi, low):
    val_i = find_col(low, ["market value", "balance", "current balance", "value", "amount"], ("%", "gain"))
    if val_i is None:
        val_i = next((i for i, h in enumerate(low) if DATE_HDR.match(h)), None)
    cost_i = find_col(low, ["cost basis", "book value", "book cost", "cost"], ("per share", "avg"))
    shares_i = find_col(low, ["shares", "quantity"])
    portfolio = shares_i is not None or low[0] in ("security", "account/security")
    items = []                                          # (indent, name, value, cost, shares)
    for r in rows[hi + 1:]:
        raw = r[0] if r else ""
        name = raw.strip()
        if not name or SKIP_ROW.match(name):
            continue
        items.append((len(raw) - len(raw.lstrip(" \t")), name, num(cell(r, val_i)), num(cell(r, cost_i)),
                      num(cell(r, shares_i))))
    out, stack = [], []                                 # stack of (indent, name)
    for n, (ind, name, val, cost, shares) in enumerate(items):
        next_ind = items[n + 1][0] if n + 1 < len(items) else -1
        group = val is None or next_ind > ind
        while stack and stack[-1][0] > ind:
            stack.pop()
        if group:
            if stack and stack[-1][0] == ind:
                stack.pop()
            stack.append((ind, name))
            continue
        path = [s[1] for s in reversed(stack)]          # nearest group first
        acct = path[0] if (portfolio and path) else name
        texts = ([acct] + path[1:]) if portfolio else ([name] + path)
        bucket = next((b for b in (classify(t) for t in texts) if b), None)
        guessed = bucket is None
        bucket = bucket or "NONREG"
        cur = "USD" if re.search(r"\(usd\)|\busd\b|us dollar", " ".join([name] + path), re.I) else "CAD"
        cash = is_cash_row(name if portfolio else "", name if portfolio else " ".join([name] + path[:1]))
        if bucket == "MORTGAGE":
            val = abs(val)
        out.append(holding(src, "Quicken", ("Quicken", acct.lower()), acct, bucket, guessed,
                           name if portfolio else "", name, shares, cash and bucket not in ("REAL_ESTATE", "MORTGAGE"),
                           cur, val, cost, cur, rental=bool(re.search(RENTAL_HINT, " ".join([name] + path), re.I))))
    return out, ("no accounts found under the header" if not out else None)


# --------------------------------------------------------------------------------------
# Detection + file loading
# --------------------------------------------------------------------------------------
def read_rows(text):
    return [r for r in csv.reader(io.StringIO(text.lstrip("﻿")))]


def parse_source(src, mapping):
    """-> (kind, holdings, message).  kind: ibkr / wealthsimple / td / quicken / activity / unknown."""
    rows = read_rows(src["text"])
    if not rows:
        return "unknown", [], "empty file"
    if any("clientaccountid" in [c.strip().lower() for c in r] for r in rows[:300]):
        h, msg = parse_ibkr(rows, src, mapping)
        return "ibkr", h, msg
    hi, low = find_header(rows, is_activity)
    if hi is not None:
        return "activity", [], "activity / transactions export has no balances: skipped"
    has_mv = lambda l: any(x.startswith("market value") or x == "value" for x in l)
    hi, low = find_header(rows, lambda l: has_mv(l) and ("account type" in l or "account name" in l
                                                         or "account classification" in l) and "symbol" in l)
    if hi is not None:
        return ("wealthsimple",) + parse_wealthsimple(rows, src, hi, low)
    hi, low = find_header(rows, lambda l: "symbol" in l and "quantity" in l
                          and (has_mv(l) or any(x.startswith("book") for x in l)))
    if hi is not None:
        return ("td",) + parse_td(rows, src, hi, low)
    hi, low = find_header(rows, lambda l: len(l) > 1 and any(
        x in ("balance", "current balance", "market value", "cost basis", "value", "amount") or DATE_HDR.match(x)
        for x in l[1:]), limit=40)
    if hi is not None:
        return ("quicken",) + parse_quicken(rows, src, hi, low)
    return "unknown", [], "format not recognised (no market value / balance columns)"


def file_date(src):
    m = re.search(r"(\d{4})[-_]?(\d{2})[-_]?(\d{2})", Path(src["name"]).stem)
    if m:
        try:
            return date(int(m[1]), int(m[2]), int(m[3]))
        except ValueError:
            pass
    return datetime.fromtimestamp(src.get("mtime", 0)).date()


def load_sources(directory):
    srcs = []
    for p in sorted(Path(directory).glob("*.csv")):
        try:
            raw = p.read_bytes()
            try:
                text = raw.decode("utf-8-sig")
            except UnicodeDecodeError:
                text = raw.decode("latin-1")
        except OSError as e:
            print(f"  ! cannot read {p.name}: {e}", file=sys.stderr)
            continue
        srcs.append(dict(name=p.name, text=text, mtime=p.stat().st_mtime))
    return srcs


def import_sources(sources, mapping, tags=None, ignore=(), prompt=False):
    """Parse every source, drop duplicate/overlapping files, return (holdings, report lines, warnings)."""
    tags, report, warnings = {k.lower(): v for k, v in (tags or {}).items()}, [], []
    seen_hash, parsed = {}, []
    for src in sorted(sources, key=lambda s: s["name"].lower()):
        digest = hashlib.sha256(src["text"].encode("utf-8", "replace")).hexdigest()
        if digest in seen_hash:
            report.append((src["name"], "-", 0, f"identical to {seen_hash[digest]}: skipped"))
            continue
        seen_hash[digest] = src["name"]
        kind, hold, msg = parse_source(src, mapping)
        tag = tags.get(src["name"].lower())
        if hold and kind == "td" and tag is None and hold[0]["guessed"] and prompt:
            ans = input(f"  TD file {src['name']!r}: account type? [RRSP/TFSA/NONREG/CORP] (Enter = Non-Registered) ").strip()
            tag = normalize_bucket(ans) if ans else None
        if hold and tag:
            for h in hold:
                h["bucket"], h["guessed"] = tag, False
                h["account"] = h["account"].replace(BUCKET_LABEL["NONREG"], BUCKET_LABEL[tag], 1) if h["broker"].startswith("TD") else h["account"]
            msg = None
        for ig in ignore:
            if hold and ig.lower() in hold[0]["broker"].lower():
                hold, msg = [], f"ignored (--ignore {ig})"
        parsed.append(dict(src=src, kind=kind, hold=hold, msg=msg, eff=(file_date(src), src.get("mtime", 0))))
    # overlapping statements: for each account keep only the newest file that contains it
    best = {}
    for p in parsed:
        for k in {h["key"] for h in p["hold"]}:
            if k not in best or p["eff"] > best[k]["eff"]:
                best[k] = p
    kept = []
    for p in parsed:
        mine = [h for h in p["hold"] if best[h["key"]] is p]
        dropped = {h["account"] for h in p["hold"] if best[h["key"]] is not p}
        msg = p["msg"] or ""
        if dropped:
            newer = ", ".join(sorted({best[h["key"]]["src"]["name"] for h in p["hold"] if best[h["key"]] is not p}))
            msg = (msg + "; " if msg else "") + f"superseded by newer {newer} for {len(dropped)} account(s)"
        report.append((p["src"]["name"], p["kind"], len({h['key'] for h in mine}), msg))
        kept.extend(mine)
    if any(h["broker"] == "Quicken" for h in kept) and len({h["broker"] for h in kept}) > 1:
        warnings.append("Quicken and brokerage files are both loaded: if Quicken tracks the same accounts, they are "
                        "counted twice. Re-run with --ignore quicken (or drop the duplicates in the browser).")
    return kept, sorted(report), warnings


# --------------------------------------------------------------------------------------
# Currency conversion, ACB and reconciliation
# --------------------------------------------------------------------------------------
def build_frame(holdings, fx):
    rows, warnings = [], []
    for h in holdings:
        rate = {"CAD": 1.0, "USD": fx}.get(h["cur"])
        if rate is None:
            warnings.append(f"{h['account']}: {h['symbol'] or h['desc']} is in {h['cur']}; only CAD/USD are converted, row skipped")
            continue
        mv = h["mv"] * rate
        acb_rate = {"CAD": 1.0, "USD": fx}.get(h["acb_cur"], rate)
        if h["acb"] is not None:
            acb, assumed = h["acb"] * acb_rate, False
        else:
            acb, assumed = mv, not h["cash"]               # cash is its own cost base; otherwise assume ACB = MV
        rows.append(dict(source=h["broker"], file=h["file"], account=h["account"], key="|".join(h["key"]),
                         bucket=h["bucket"], symbol=h["symbol"], description=h["desc"], quantity=h["qty"],
                         currency=h["cur"], cash=h["cash"], rental=h["rental"], guessed=h["guessed"],
                         mv_cad=round(mv, 2), acb_cad=round(acb, 2), acb_assumed=assumed))
    cols = ["source", "file", "account", "key", "bucket", "symbol", "description", "quantity", "currency", "cash",
            "rental", "guessed", "mv_cad", "acb_cad", "acb_assumed"]
    return pd.DataFrame(rows, columns=cols), warnings


def summarize(df):
    """Per-account table (market value, cash, ACB, gain) and calculator input totals."""
    if df.empty:
        return pd.DataFrame(), {}, []
    df = df.assign(cash_cad=df["mv_cad"].where(df["cash"], 0.0))
    acc = (df.groupby(["source", "account", "bucket"], sort=False)
             .agg(holdings=("symbol", "size"), cash_cad=("cash_cad", "sum"), mv_cad=("mv_cad", "sum"),
                  acb_cad=("acb_cad", "sum"), assumed=("acb_assumed", "any"), guessed=("guessed", "any"),
                  rental=("rental", "any"))
             .reset_index())
    t, notes = {}, []
    add = lambda k, v: t.__setitem__(k, round(t.get(k, 0.0) + float(v), 2))
    for a in acc.itertuples():
        if a.bucket == "RRSP":
            add("RRSP_Bal", a.mv_cad)
        elif a.bucket == "TFSA":
            add("TFSA_Bal", a.mv_cad)
        elif a.bucket == "CORP":
            add("Corp_Bal", a.mv_cad)
            add("Corp_ACB", a.acb_cad)
        elif a.bucket == "NONREG":
            add("NR_MV", a.mv_cad)
            add("NR_ACB", a.acb_cad)
        elif a.bucket == "REAL_ESTATE":
            add("Rent_Val" if a.rental else "PR_Val", a.mv_cad)
        elif a.bucket == "MORTGAGE":
            if a.rental:
                add("Rent_Mort", abs(a.mv_cad))
            else:
                add("PR_Val", -abs(a.mv_cad))
                notes.append(f'Home mortgage "{a.account}" subtracted from principal-residence equity.')
        if a.assumed and a.bucket in ("NONREG", "CORP"):
            notes.append(f'No book value for some holdings of "{a.account}": ACB assumed equal to market value.')
    return acc, t, notes


def money(v):
    return f"{v:,.0f}"


def print_summary(acc, totals, notes, fx, report, warnings):
    print(f"\nFiles (USD->CAD {fx}):")
    for name, kind, n, msg in report:
        print(f"  {name:<38} {kind:<12} {n} account(s){'  - ' + msg if msg else ''}")
    if acc.empty:
        print("\nNo balances found.")
        return
    show = acc.assign(**{"bucket": acc["bucket"].map(BUCKET_LABEL), "gain": acc["mv_cad"] - acc["acb_cad"]})
    show["account"] = show["account"] + show["guessed"].map({True: " (?)", False: ""})
    show = show[["source", "account", "bucket", "holdings", "cash_cad", "mv_cad", "acb_cad", "gain"]]
    show.columns = ["Source", "Account", "Bucket", "Lines", "Cash CAD", "Market Value CAD", "ACB CAD", "Unrealized"]
    fm = {c: money for c in ["Cash CAD", "Market Value CAD", "ACB CAD", "Unrealized"]}
    print("\nAccounts (? = bucket guessed, please check):")
    print(show.to_string(index=False, formatters=fm))
    by = acc.groupby("bucket").agg(cash=("cash_cad", "sum"), mv=("mv_cad", "sum"), acb=("acb_cad", "sum"))
    print("\nBy bucket:")
    print(f"  {'Bucket':<22}{'Market Value':>15}{'of which cash':>15}{'ACB':>15}{'Unrealized gain':>17}")
    for b in ["RRSP", "TFSA", "NONREG", "CORP", "REAL_ESTATE", "MORTGAGE", "IGNORE"]:
        if b in by.index:
            r = by.loc[b]
            acb = money(r.acb) if b in ("NONREG", "CORP") else "-"
            gain = money(r.mv - r.acb) if b in ("NONREG", "CORP") else "-"
            print(f"  {BUCKET_LABEL[b]:<22}{money(r.mv):>15}{money(r.cash):>15}{acb:>15}{gain:>17}")
    for b, k in (("NONREG", "NR"), ("CORP", "Corp")):
        if b in by.index:
            g = max(0.0, by.loc[b].mv - by.loc[b].acb)
            print(f"  {BUCKET_LABEL[b]}: unrealized gain {money(g)}, taxable at 50% inclusion = {money(g * 0.5)}")
    print("\nCalculator inputs (CAD):")
    for k, v in totals.items():
        note = "  (recorded in the snapshot; the engine taxes corporate wind-up as dividends, not by ACB)" if k == "Corp_ACB" else ""
        print(f"  {k:<10}{v:>16,.2f}{note}")
    for m in dict.fromkeys(notes + warnings):
        print(f"  ! {m}")


def write_snapshot(path, df, acc, totals, fx, report, notes, warnings):
    data = dict(
        generated=datetime.now().isoformat(timespec="seconds"), fx_usd_cad=fx, totals=totals,
        buckets={BUCKET_LABEL[b]: dict(market_value=round(g.mv_cad.sum(), 2), cash=round(g.cash_cad.sum(), 2),
                                       acb=round(g.acb_cad.sum(), 2)) for b, g in acc.groupby("bucket")},
        accounts=[dict(source=a.source, account=a.account, bucket=a.bucket, holdings=int(a.holdings),
                       cash_cad=round(a.cash_cad, 2), mv_cad=round(a.mv_cad, 2), acb_cad=round(a.acb_cad, 2),
                       guessed=bool(a.guessed)) for a in acc.itertuples()],
        holdings=json.loads(df.drop(columns=["key", "file"]).to_json(orient="records")),
        files=[dict(file=n, format=k, accounts=c, note=m) for n, k, c, m in report],
        notes=list(dict.fromkeys(notes + warnings)))
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, indent=2))
    return path


# --------------------------------------------------------------------------------------
# Demo data (entirely made up) and self-check
# --------------------------------------------------------------------------------------
def demo_sources():
    ws_old = """Account Name,Account Type,Account Number,Symbol,Name,Security Type,Quantity,Market Price,Market Price Currency,Book Value (CAD),Market Value,Market Value Currency
My RRSP,RRSP,11111111,XEQT,iShares Core Equity ETF,Exchange Traded Fund,5000,34.00,CAD,150000.00,170000.00,CAD
My TFSA,TFSA,22222222,VFV,Vanguard S&P 500 ETF,Exchange Traded Fund,400,100.00,CAD,30000.00,40000.00,CAD
"""
    ws_new = """Account Name,Account Type,Account Number,Symbol,Name,Security Type,Quantity,Market Price,Market Price Currency,Book Value (CAD),Book Value Currency (CAD),Market Value,Market Value Currency
My RRSP,RRSP,11111111,XEQT,iShares Core Equity ETF,Exchange Traded Fund,5000,35.00,CAD,150000.00,CAD,175000.00,CAD
My RRSP,RRSP,11111111,CAD,Cash,Cash,5000,1.00,CAD,5000.00,CAD,5000.00,CAD
My TFSA,TFSA,22222222,VFV,Vanguard S&P 500 ETF,Exchange Traded Fund,400,115.00,CAD,30000.00,CAD,46000.00,CAD
My TFSA,TFSA,22222222,CAD,Cash,Cash,2000,1.00,CAD,2000.00,CAD,2000.00,CAD
Joint,Non-registered,33333333,AAPL,Apple Inc.,Equity,100,230.00,USD,20000.00,CAD,23000.00,USD
Joint,Non-registered,33333333,XIU,iShares S&P/TSX 60,Exchange Traded Fund,500,40.00,CAD,15000.00,CAD,20000.00,CAD
Savings,Cash,44444444,CAD,Cash,Cash,12000,1.00,CAD,12000.00,CAD,12000.00,CAD
Family Holdings,Corporate,55555555,ZAG,BMO Aggregate Bond,Exchange Traded Fund,4000,14.00,CAD,60000.00,CAD,56000.00,CAD
"""
    td_rrsp = """TD Direct Investing - Holdings
Account: 12345678
As of: 2026-12-08

Symbol,Description,Quantity,Price,Book Cost,Market Value,Currency
TD.TO,TORONTO-DOMINION BANK,1.5E+03,80.00,95000.00,120000.00,CAD
VTI,VANGUARD TOTAL MARKET ETF,2.5E+02,300.00,60000.00,75000.00,USD
CASH,CASH BALANCE,,,3500.00,3500.00,CAD
,Total,,,,,
"""
    td_tfsa = """Symbol,Description,Quantity,Price,Book Cost,Market Value,Currency
XBB.TO,ISHARES CORE CAD BOND,1.0E+03,28.00,27000.00,28000.00,CAD
CASH,CASH BALANCE,,,1200.00,1200.00,CAD
"""
    td_corp = """Symbol,Description,Quantity,Price,Book Cost,Market Value,Currency
ENB.TO,ENBRIDGE INC,2.0E+03,60.00,90000.00,120000.00,CAD
CASH,CASH BALANCE,,,10000.00,10000.00,CAD
"""
    td_activity = """Trade Date,Settle Date,Description,Symbol,Action,Quantity,Price,Commission,Net Amount,Security Type,Currency
2026-11-02,2026-11-04,TORONTO-DOMINION BANK,TD.TO,Buy,100,80.00,9.99,-8009.99,Equity,CAD
"""
    ibkr = """"ClientAccountID","AccountAlias","CurrencyPrimary","Symbol","Description","AssetClass","Position","MarkPrice","PositionValue","CostBasisMoney","LevelOfDetail"
"U1111111","Taxable","USD","SPY","SPDR S&P 500 ETF","STK","100","600","60000","45000","SUMMARY"
"U1111111","Taxable","USD","SPY","SPDR S&P 500 ETF","STK","100","600","60000","45000","LOT"
"U2222222","HoldCo","CAD","XIU","iShares S&P/TSX 60","STK","1000","40","40000","30000","SUMMARY"
"ClientAccountID","AccountAlias","CurrencyPrimary","EndingCash"
"U1111111","Taxable","USD","5000.50"
"U1111111","Taxable","BASE_SUMMARY","6900.69"
"U2222222","HoldCo","CAD","2500"
"""
    quicken = """Net Worth Report
As of 12/08/2026
Account,Balance
Cash and Bank Accounts,
  Credit Union HISA (TFSA),"9,000.00"
Real Estate,
  Principal Residence,"1,600,000.00"
  Rental Condo (rental property),"850,000.00"
Liabilities,
  Home Mortgage,"-300,000.00"
  Rental Mortgage,"-250,000.00"
Total,"1,909,000.00"
"""
    t = datetime(2026, 12, 8).timestamp()
    files = {"wealthsimple_holdings_2026-11-30.csv": ws_old, "wealthsimple_holdings_2026-12-08.csv": ws_new,
             "td_rrsp_holdings.csv": td_rrsp, "td_rrsp_holdings (1).csv": td_rrsp, "td_tfsa_holdings.csv": td_tfsa,
             "td_corp_holdings.csv": td_corp, "td_activity_2026-11.csv": td_activity, "ibkr_flex_2026-12-08.csv": ibkr,
             "quicken_net_worth.csv": quicken}
    return [dict(name=n, text=x, mtime=t) for n, x in files.items()]


DEMO_ACCOUNT_MAP = {"U1111111": "Non-Registered", "HoldCo": "Corporate"}
# fx 1.38.  Hand-computed from the sample rows above.
DEMO_EXPECTED = {
    "RRSP_Bal": 180000 + 120000 + 75000 * 1.38 + 3500,
    "TFSA_Bal": 48000 + 28000 + 1200 + 9000,
    "NR_MV": 23000 * 1.38 + 20000 + 12000 + (60000 + 5000.5) * 1.38,
    "NR_ACB": 20000 + 15000 + 12000 + (45000 + 5000.5) * 1.38,
    "Corp_Bal": 56000 + 130000 + 42500,
    "Corp_ACB": 60000 + 100000 + 32500,
    "PR_Val": 1600000 - 300000,
    "Rent_Val": 850000,
    "Rent_Mort": 250000,
}


def demo_check(totals):
    bad = [(k, v, totals.get(k)) for k, v in DEMO_EXPECTED.items() if abs(totals.get(k, 0) - v) > 0.05]
    return bad


# --------------------------------------------------------------------------------------
def kv_list(items, what):
    out = {}
    for it in items or []:
        if "=" not in it:
            sys.exit(f"{what} expects NAME=VALUE, got {it!r}")
        k, v = it.rsplit("=", 1)
        if not normalize_bucket(v):
            sys.exit(f"{what}: unknown account type {v!r} (use RRSP, TFSA, Non-Registered or Corporate)")
        out[k.strip()] = normalize_bucket(v)
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description="Import brokerage CSV exports into the retirement calculator.")
    ap.add_argument("--dir", default=str(STATEMENTS_DIR), help="folder of CSV exports (default: statements/)")
    ap.add_argument("--out", help="snapshot JSON (default: data/portfolio_snapshot.json; demo: a temp file)")
    ap.add_argument("--fx", type=float, default=USD_CAD_RATE, help="USD->CAD rate (default %(default)s)")
    ap.add_argument("--demo", action="store_true", help="run on built-in sample Wealthsimple/TD/IBKR/Quicken data")
    ap.add_argument("--generate", nargs="?", const="", metavar="XLSX",
                    help="also build the workbook (default data/bc_retirement_calculator.xlsx)")
    ap.add_argument("--tag", action="append", metavar="FILE=TYPE", help="account type for a file, e.g. td_misc.csv=TFSA")
    ap.add_argument("--map", action="append", metavar="ID=TYPE", help="IBKR ClientAccountID/alias -> type (adds to ACCOUNT_MAP)")
    ap.add_argument("--ignore", action="append", metavar="SOURCE", help="skip a source: quicken, wealthsimple, td, interactive")
    ap.add_argument("--no-prompt", action="store_true", help="never ask about unlabeled TD files")
    args = ap.parse_args(argv)

    mapping = dict(ACCOUNT_MAP)
    mapping.update(kv_list(args.map, "--map"))
    tags = kv_list(args.tag, "--tag")
    if args.demo:
        mapping.update(DEMO_ACCOUNT_MAP)
        sources = demo_sources()
        args.fx = args.fx if "--fx" in (argv or sys.argv) else USD_CAD_RATE
        print("DEMO: made-up sample rows, nothing from statements/ is read.")
    else:
        d = Path(args.dir)
        if not d.is_dir():
            sys.exit(f"{d} not found. Create it and drop your exports in: mkdir -p statements")
        sources = load_sources(d)
        if not sources:
            sys.exit(f"No .csv files in {d}")
    holdings, report, warnings = import_sources(sources, mapping, tags, args.ignore or [],
                                                prompt=sys.stdin.isatty() and not args.no_prompt and not args.demo)
    df, fx_warn = build_frame(holdings, args.fx)
    acc, totals, notes = summarize(df)
    print_summary(acc, totals, notes, args.fx, report, warnings + fx_warn)
    if df.empty:
        return 1
    if args.demo and not args.out:
        out = Path(tempfile.mkdtemp(prefix="portfolio_demo_")) / "portfolio_snapshot.json"
    else:
        out = Path(args.out) if args.out else SNAPSHOT_PATH
    write_snapshot(out, df, acc, totals, args.fx, report, notes, warnings + fx_warn)
    print(f"\nWrote {out}" + ("" if args.demo else "  (git-ignored)"))
    status = 0
    if args.demo:
        if abs(args.fx - USD_CAD_RATE) > 1e-9:
            print("Demo self-check skipped (custom --fx).")
        else:
            bad = demo_check(totals)
            for k, want, got in bad:
                print(f"  MISMATCH {k}: expected {want:,.2f}, got {got}")
            print("Demo self-check: " + ("FAIL" if bad else "PASS (all totals match the hand-computed values)"))
            status = 1 if bad else 0
    if args.generate is not None:
        import generate_calculator as gc
        overrides = gc.load_balances(out)
        dest = Path(args.generate) if args.generate else HERE / "data" / "bc_retirement_calculator.xlsx"
        gc.build_workbook(dest, overrides)
        print(f"Wrote {dest}  (your balances; git-ignored)")
    return status


if __name__ == "__main__":
    sys.exit(main())
