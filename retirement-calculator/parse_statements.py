#!/usr/bin/env python3
"""
parse_statements.py
===================

Reads brokerage / net-worth exports dropped into ``statements/`` and totals them by the
calculator's asset buckets, so ``generate_calculator.py`` can start from your real
balances instead of placeholders. Everything runs locally; nothing is uploaded.

Supported (best-effort, by column names rather than fixed layouts):

* Wealthsimple  - Holdings CSV (Account Type, Market Value, Market Value Currency,
                  Book Value (CAD) ...). Activity CSVs have no balances and are skipped.
* TD Direct Investing (WebBroker) - Holdings CSV (Symbol, Quantity, Book Cost,
                  Market Value ...). The account type is read from the lines above the
                  table, or from the file name (e.g. ``td_tfsa_holdings.csv``).
* Interactive Brokers - Activity/Portfolio statement CSV (sectioned: "Account
                  Information", "Net Asset Value", "Open Positions" ...).
* Quicken       - Net Worth / Account Balances / Portfolio Value CSV (Account, Balance).
* Any other CSV with an account column and a market value / balance column.
* PDF statements - text is scanned for account headings and "Total market value" style
                  lines. PDF layouts vary, so always review what it found.

Buckets: RRSP/RRIF (incl. LIRA/LIF/spousal), TFSA, Non-Registered (market value + ACB),
Corporate / HoldCo, Real Estate (principal residence vs. rental) and Mortgages.
USD amounts are converted to CAD with ``--fx`` (USD -> CAD rate, default 1.38).

Usage
-----
    pip install pandas pdfplumber
    python parse_statements.py                     # statements/ -> data/balances.json
    python parse_statements.py --fx 1.36 --generate   # ...and build data/bc_retirement_calculator.xlsx
    python parse_statements.py --dir ~/Downloads/exports --out data/balances.json

``statements/`` and ``data/`` are git-ignored so personal numbers never reach GitHub.
"""

import argparse
import csv
import io
import json
import re
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
DEFAULT_FX = 1.38          # USD -> CAD; edit or pass --fx

# --------------------------------------------------------------------------------------
# Classification rules (checked in order; first match wins). Mirrored in index.html.
# --------------------------------------------------------------------------------------
BUCKET_RULES = [
    ("TFSA", r"\btfsa\b|tax[- ]?free savings|\bcelibataire\b|\bceli\b"),
    ("RRSP", r"\brrsp\b|\brrif\b|\blira\b|\blif\b|\blrsp\b|\bprif\b|spousal|registered retirement|"
             r"retirement income fund|locked[- ]in|\breer\b|\bferr\b|\brpp\b"),
    ("CORP", r"\bcorp\b|corporat|holdco|holdings?\b|\binc\b|\bltd\b|limited|professional corp|"
             r"medical|\bpc\b|company|business"),
    ("MORTGAGE", r"mortgage|heloc|line of credit|\bloc\b"),
    ("REAL_ESTATE", r"real estate|property|house|\bhome\b|condo|residence|rental|townhouse|cabin|\bland\b"),
    ("NONREG", r"non[- ]?registered|individual|joint|\bcash\b|margin|taxable|personal|brokerage|"
               r"\bopen\b|investment account|\bunregistered\b"),
]
RENTAL_HINT = r"rental|investment|income property|revenue|tenant|suite|strata unit|\brent\b"

COLS = {
    "mv": ["market value (cad)", "market value cad", "value (cad)", "value in cad", "market value",
           "total market value", "current market value", "current value", "position value", "value",
           "balance", "current balance", "ending balance", "closing balance", "amount", "total"],
    "acb": ["book value (cad)", "book value cad", "book cost (cad)", "book value", "book cost",
            "adjusted cost base", "cost basis", "acb", "total cost", "cost"],
    "cur": ["market value currency", "currency", "curr", "ccy", "security currency"],
    "acct": ["account type", "account classification", "account name", "account", "account number", "acct"],
    "desc": ["symbol", "description", "security", "name", "instrument", "holding"],
}
ACTIVITY_HINTS = ["transaction", "activity", "trade date", "settlement date", "transaction date", "net amount"]


def classify(text):
    t = (text or "").lower()
    for bucket, rx in BUCKET_RULES:
        if re.search(rx, t):
            return bucket, False
    return "NONREG", True        # default, flagged as a guess


def num(v):
    """'$1,234.50' -> 1234.5, '(12.00)' -> -12.0, '' -> None."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return None if pd.isna(v) else float(v)
    s = str(v).strip()
    if s in ("", "-", "--", "n/a", "N/A"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    s = re.sub(r"[^0-9.\-]", "", s)
    if s in ("", "-", ".", "-."):
        return None
    try:
        x = float(s)
    except ValueError:
        return None
    return -abs(x) if neg else x


def find_col(headers, kind, exclude=()):
    low = [h.strip().lower() for h in headers]
    for cand in COLS[kind]:
        for i, h in enumerate(low):
            if h == cand and i not in exclude:
                return i
    for cand in COLS[kind]:
        if len(cand) < 4:
            continue
        for i, h in enumerate(low):
            if cand in h and i not in exclude and not (kind == "mv" and ("currency" in h or "unrealized" in h)):
                return i
    return None


class Entry(dict):
    """One detected balance: source, account label, bucket, currency, mv/acb (in CAD)."""


def make_entry(source, label, mv, acb, currency, fx, guessed, note=""):
    cur = (currency or "CAD").upper()
    rate = fx if cur.startswith("US") else 1.0
    bucket, g2 = classify(label)
    return Entry(source=source, account=label.strip()[:80], bucket=bucket, currency=cur,
                 mv_cad=round(mv * rate, 2), acb_cad=None if acb is None else round(acb * rate, 2),
                 guessed=bool(guessed or g2), note=note)


# --------------------------------------------------------------------------------------
# CSV parsers
# --------------------------------------------------------------------------------------
def read_rows(path):
    raw = path.read_bytes().decode("utf-8-sig", errors="replace")
    return [r for r in csv.reader(io.StringIO(raw))]


def parse_ibkr(rows, source, fx):
    """Interactive Brokers sectioned CSV: rows look like [Section, Header|Data, ...]."""
    info, nav_total, base_cur = {}, None, "CAD"
    pos_hdr, positions = None, []
    for r in rows:
        if len(r) < 3:
            continue
        sec, kind = r[0].strip(), r[1].strip()
        if sec == "Account Information" and kind == "Data" and len(r) >= 4:
            info[r[2].strip()] = r[3].strip()
        elif sec == "Net Asset Value" and kind == "Header":
            nav_hdr = [c.strip().lower() for c in r]
        elif sec == "Net Asset Value" and kind == "Data" and r[2].strip().lower() == "total":
            idx = next((i for i, h in enumerate(nav_hdr) if "current total" in h), None)
            if idx is None:
                idx = next((i for i, h in enumerate(nav_hdr) if h in ("total", "current")), len(r) - 1)
            nav_total = num(r[idx]) if idx < len(r) else None
        elif sec == "Open Positions" and kind == "Header":
            pos_hdr = [c.strip().lower() for c in r]
        elif sec == "Open Positions" and kind == "Data" and pos_hdr:
            d = dict(zip(pos_hdr, r))
            if d.get("datadiscriminator", "Summary").strip() not in ("Summary", ""):
                continue
            if str(d.get("asset category", "")).lower().startswith("total"):
                continue
            positions.append(d)
    base_cur = info.get("Base Currency", base_cur) or "CAD"
    label = " ".join(v for k, v in info.items() if k in ("Account Type", "Name", "Account Capabilities")) or source
    pos_val = sum((num(p.get("value")) or 0) * (fx if p.get("currency", "").upper() == "USD" else 1) for p in positions)
    pos_acb = sum((num(p.get("cost basis")) or 0) * (fx if p.get("currency", "").upper() == "USD" else 1) for p in positions)
    if nav_total is not None:
        mv = nav_total * (fx if base_cur.upper() == "USD" else 1)
        acb = pos_acb + max(0.0, mv - pos_val)       # cash is its own cost base
    else:
        mv, acb = pos_val, pos_acb
    if mv == 0:
        return [], "IBKR file had no Net Asset Value or Open Positions section"
    _bucket, guessed = classify(label)
    return [make_entry(source, f"IBKR {label}", mv, acb, "CAD", fx, guessed,
                       note="IBKR: NAV total" if nav_total is not None else "IBKR: open positions")], None


def parse_table_csv(rows, source, fx):
    # locate the header row: the first row that has a market-value-like column
    hdr_i = None
    for i, r in enumerate(rows[:60]):
        cells = [c for c in r if c.strip()]
        if len(cells) >= 2 and find_col(r, "mv") is not None:
            hdr_i = i
            break
    if hdr_i is None:
        flat = " ".join(" ".join(r).lower() for r in rows[:5])
        if any(h in flat for h in ACTIVITY_HINTS):
            return [], "activity/transactions file (no balances) - skipped"
        return [], "no market value / balance column found"
    hdr = rows[hdr_i]
    preamble = " ".join(" ".join(r) for r in rows[:hdr_i])
    mv_i = find_col(hdr, "mv")
    acb_i = find_col(hdr, "acb", exclude=(mv_i,))
    cur_i = find_col(hdr, "cur")
    acct_i = find_col(hdr, "acct")
    desc_i = find_col(hdr, "desc", exclude=(acct_i,) if acct_i is not None else ())
    mv_is_cad = "cad" in hdr[mv_i].lower()
    acb_is_cad = acb_i is not None and "cad" in hdr[acb_i].lower()
    low_hdr = " ".join(hdr).lower()
    if any(h in low_hdr for h in ACTIVITY_HINTS) and "market value" not in low_hdr and "balance" not in low_hdr:
        return [], "activity/transactions file (no balances) - skipped"

    data = []
    for r in rows[hdr_i + 1:]:
        if len(r) <= mv_i:
            continue
        mv = num(r[mv_i])
        if mv is None:
            continue
        acct = r[acct_i].strip() if acct_i is not None and acct_i < len(r) else ""
        desc = r[desc_i].strip() if desc_i is not None and desc_i < len(r) else ""
        is_total = bool(re.match(r"\s*(grand\s+)?total", f"{acct} {desc}".strip(), re.I))
        cur = "CAD" if mv_is_cad else (r[cur_i].strip() if cur_i is not None and cur_i < len(r) else "")
        if not cur:
            cur = "USD" if re.search(r"\busd\b|u\.s\.", f"{preamble} {source}", re.I) else "CAD"
        acb = num(r[acb_i]) if acb_i is not None and acb_i < len(r) else None
        data.append(dict(acct=acct, desc=desc, mv=mv, acb=acb, cur=cur, total=is_total))
    if not data:
        return [], "table found but no numeric balances"
    detail = [d for d in data if not d["total"]] or data      # avoid double counting subtotals

    groups = {}
    for d in detail:
        label = d["acct"] or f"{preamble} {Path(source).stem.replace('_', ' ')}"
        if acct_i is not None and d["acct"] and not re.search(r"[a-z]", d["acct"], re.I):
            label = f"{d['acct']} {preamble} {Path(source).stem.replace('_', ' ')}"  # numeric account no.
        if not d["acct"] and d["desc"] and acct_i is None and len(detail) > 1 and _quicken_like(hdr):
            label = d["desc"]
        key = (label, d["cur"].upper())
        g = groups.setdefault(key, dict(mv=0.0, acb=0.0, has_acb=False))
        g["mv"] += d["mv"]
        if d["acb"] is not None:
            g["acb"] += d["acb"]
            g["has_acb"] = True
    out = []
    for (label, cur), g in groups.items():
        acb = g["acb"] if g["has_acb"] else None
        acb_cur = "CAD" if acb_is_cad else cur
        e = make_entry(source, label, g["mv"], None, cur, fx, False)
        if acb is not None:
            e["acb_cad"] = round(acb * (fx if acb_cur.upper().startswith("US") else 1.0), 2)
        out.append(e)
    return out, None


def _quicken_like(hdr):
    low = [h.strip().lower() for h in hdr]
    return any("balance" in h for h in low)


def parse_csv(path, fx):
    rows = read_rows(path)
    if not rows:
        return [], "empty file"
    if sum(1 for r in rows[:80] if len(r) > 1 and r[1].strip() in ("Header", "Data")) >= 3:
        return parse_ibkr(rows, path.name, fx)
    # Quicken exports put the account name in the first, unnamed column.
    for r in rows[:60]:
        if r and r[0].strip() == "" and any("balance" in c.lower() for c in r[1:]):
            r[0] = "Account"
            break
    return parse_table_csv(rows, path.name, fx)


# --------------------------------------------------------------------------------------
# PDF parser (heuristic)
# --------------------------------------------------------------------------------------
PDF_TOTAL = re.compile(r"(total\s+(market\s+)?value|total\s+portfolio(\s+value)?|account\s+value|"
                       r"(closing|ending)\s+(market\s+)?value|net\s+asset\s+value|total\s+assets|"
                       r"total\s+holdings|portfolio\s+total|total\s+account\s+value)", re.I)
PDF_BOOK = re.compile(r"total\s+(book\s+(cost|value)|cost\s+basis|adjusted\s+cost)", re.I)
MONEY = re.compile(r"\(?-?\$?\s?\d{1,3}(?:,\d{3})+(?:\.\d{2})?\)?|\(?-?\$?\s?\d+\.\d{2}\)?")


def parse_pdf(path, fx):
    try:
        import pdfplumber
    except ImportError:
        return [], "pdfplumber not installed (pip install pdfplumber)"
    found = {}
    ctx_label, ctx_cur = Path(path).stem.replace("_", " "), "CAD"
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            for line in (page.extract_text() or "").splitlines():
                low = line.lower()
                bucket, guessed = classify(line)
                if not guessed and len(line) < 120 and not PDF_TOTAL.search(line) and \
                        ("account" in low or re.search(r"tfsa|rrsp|rrif|lira|non-registered|corporate|margin|cash", low)):
                    ctx_label = line.strip()
                    ctx_cur = "USD" if re.search(r"\busd\b|u\.s\.", low) else "CAD"
                if re.search(r"\busd\b|u\.s\.\s*dollar", low):
                    line_cur = "USD"
                elif re.search(r"\bcad\b|canadian\s+dollar", low):
                    line_cur = "CAD"
                else:
                    line_cur = ctx_cur
                amounts = [num(m) for m in MONEY.findall(line)]
                amounts = [a for a in amounts if a is not None]
                if not amounts:
                    continue
                slot = found.setdefault((ctx_label, line_cur), dict(mv=None, acb=None))
                if PDF_BOOK.search(line):
                    slot["acb"] = max(slot["acb"] or 0, amounts[-1])
                elif PDF_TOTAL.search(line):
                    slot["mv"] = max(slot["mv"] or 0, amounts[-1])   # largest total per account = account total
    out = []
    for (label, cur), v in found.items():
        if v["mv"]:
            e = make_entry(path.name, label, v["mv"], v["acb"], cur, fx, True, note="PDF: review")
            out.append(e)
    return out, None if out else "no 'total value' lines recognised"


# --------------------------------------------------------------------------------------
# Aggregation
# --------------------------------------------------------------------------------------
def aggregate(entries):
    t = dict(RRSP_Bal=0.0, TFSA_Bal=0.0, NR_MV=0.0, NR_ACB=0.0, Corp_Bal=0.0,
             PR_Val=0.0, Rent_Val=0.0, Rent_Mort=0.0)
    seen = set()
    warnings = []
    for e in entries:
        b, mv, acb = e["bucket"], e["mv_cad"], e["acb_cad"]
        rental = bool(re.search(RENTAL_HINT, e["account"], re.I))
        if b == "RRSP":
            t["RRSP_Bal"] += mv; seen.add("RRSP_Bal")
        elif b == "TFSA":
            t["TFSA_Bal"] += mv; seen.add("TFSA_Bal")
        elif b == "CORP":
            t["Corp_Bal"] += mv; seen.add("Corp_Bal")
        elif b == "MORTGAGE":
            if rental:
                t["Rent_Mort"] += abs(mv); seen.add("Rent_Mort")
            else:
                t["PR_Val"] -= abs(mv); seen.add("PR_Val")
                warnings.append(f"Home mortgage {e['account']!r} subtracted from principal-residence equity.")
        elif b == "REAL_ESTATE":
            key = "Rent_Val" if rental else "PR_Val"
            t[key] += mv; seen.add(key)
        else:
            t["NR_MV"] += mv; seen.add("NR_MV"); seen.add("NR_ACB")
            if acb is None:
                t["NR_ACB"] += mv
                warnings.append(f"No ACB for {e['account']!r} ({e['source']}); assumed ACB = market value.")
            else:
                t["NR_ACB"] += acb
    return {k: round(v, 2) for k, v in t.items() if k in seen}, warnings


def scan(folder, fx):
    entries, log = [], []
    files = sorted(p for p in Path(folder).iterdir() if p.suffix.lower() in (".csv", ".pdf"))
    for p in files:
        try:
            got, msg = parse_pdf(p, fx) if p.suffix.lower() == ".pdf" else parse_csv(p, fx)
        except Exception as exc:  # keep going on a malformed file
            got, msg = [], f"error: {exc}"
        entries.extend(got)
        log.append(dict(file=p.name, entries=len(got), message=msg or "ok"))
    return entries, log


def main(argv=None):
    ap = argparse.ArgumentParser(description="Total brokerage / net-worth exports by retirement-calculator bucket.")
    ap.add_argument("--dir", default=str(HERE / "statements"), help="folder with .csv/.pdf exports (default: statements/)")
    ap.add_argument("--fx", type=float, default=DEFAULT_FX, help=f"USD->CAD rate (default {DEFAULT_FX})")
    ap.add_argument("--out", default=str(HERE / "data" / "balances.json"), help="output JSON (default: data/balances.json)")
    ap.add_argument("--generate", action="store_true", help="then build data/bc_retirement_calculator.xlsx from the totals")
    args = ap.parse_args(argv)

    folder = Path(args.dir).expanduser()
    if not folder.exists():
        folder.mkdir(parents=True)
        print(f"Created {folder}/ - drop your .csv/.pdf exports there and run again.")
        return 0
    entries, log = scan(folder, args.fx)
    totals, warnings = aggregate(entries)

    print(f"\nFiles in {folder} (USD->CAD {args.fx}):")
    for l in log:
        print(f"  {l['file']:<45} {l['entries']:>3} account(s)  {l['message']}")
    print("\nDetected accounts (CAD):")
    for e in entries:
        flag = "  <- guessed bucket, check" if e["guessed"] else ""
        acb = "" if e["acb_cad"] is None else f"  ACB {e['acb_cad']:>14,.2f}"
        print(f"  {e['bucket']:<11} {e['mv_cad']:>14,.2f}{acb}  {e['account'][:50]} [{e['source']}]{flag}")
    print("\nTotals fed to the calculator:")
    for k, v in totals.items():
        print(f"  {k:<10} {v:>16,.2f}")
    for w in warnings:
        print("  note:", w)
    if not entries:
        print("  (nothing detected)")

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(dict(generated=datetime.now().isoformat(timespec="seconds"), fx_usd_cad=args.fx,
                                   totals=totals, accounts=entries, files=log, notes=warnings), indent=2))
    print(f"\nWrote {out}")

    if args.generate and totals:
        sys.path.insert(0, str(HERE))
        import generate_calculator as gc
        overrides = gc.load_balances(out)
        dest = HERE / "data" / "bc_retirement_calculator.xlsx"
        gc.build_workbook(dest, overrides)
        print(f"Wrote {dest} (with your balances; git-ignored)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
