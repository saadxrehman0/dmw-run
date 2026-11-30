#!/usr/bin/env python3
"""Check every Saudi ticker in the edition's news against the house names sheet (Saad, 30 Nov 2026).

  python check_tickers.py --cand candidates.json [--mapping data/Mapping.xlsx]
  python check_tickers.py --md doc_preview.md

Every "(TICKER AB)" must be a Bloomberg Ticker in Mapping.xlsx (sheet `mapping`), and the company
name written just before it must be that row's long or short English name. A ticker is proven
from the file, never typed from the name or copied from another deck (30 Nov 2026: the run's
PROMEDEX AB was right per the file; a review wrongly doubted it against the team's PROMEDX).
Prints one FLAG line per problem and exits 1 if there is any, else prints OK and exits 0.
Foreign tickers (other exchange codes) are not checked here.
"""
import argparse, json, os, re, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
TICK = re.compile(r"([A-Z][\w&.,'()\- ]{2,120}?)\s*\(([A-Z0-9&]{1,12}) AB\)")


def load(path):
    ws = openpyxl.load_workbook(path, read_only=True)["mapping"]
    rows = ws.iter_rows(values_only=True)
    hdr = [str(c).strip() if c is not None else "" for c in next(rows)]
    ix = {h: i for i, h in enumerate(hdr)}
    for need in ("Code", "Long Name - English", "Short Name - English", "Bloomberg Ticker"):
        if need not in ix:
            sys.exit(f"Mapping.xlsx: column {need!r} not found")
    out = {}
    for r in rows:
        t = r[ix["Bloomberg Ticker"]]
        if not t:
            continue
        tk = str(t).strip().upper().removesuffix(" EQUITY")
        out[tk] = {"code": r[ix["Code"]], "long": str(r[ix["Long Name - English"]] or "").strip(),
                   "short": str(r[ix["Short Name - English"]] or "").strip()}
    return out


def norm(s):
    return re.sub(r"[^a-z0-9]", "", s.lower().replace("company", "co"))


def check(texts, table):
    flags = []
    for where, text in texts:
        for m in TICK.finditer(text):
            name, tk = m.group(1).strip(), f"{m.group(2)} AB"
            row = table.get(tk)
            if not row:
                flags.append(f"{where}: {tk} is not a Bloomberg Ticker in Mapping.xlsx")
                continue
            if not any(n and norm(name).endswith(norm(n)) for n in (row["long"], row["short"])):
                flags.append(f"{where}: {tk} belongs to {row['long']!r} (code {row['code']}), "
                             f"but the text names {name[-60:]!r}")
    return flags


def texts_from(a):
    if a.cand:
        c = json.load(open(a.cand, encoding="utf-8"))
        for sec in ("economic", "corporate"):
            for it in c.get(sec, []):
                yield it.get("id", sec), it.get("en", "") if isinstance(it.get("en"), str) else " ".join(it.get("en", []))
        for k, v in (c.get("markets") or {}).items():
            yield f"markets.{k}", v if isinstance(v, str) else " ".join(v)
    if a.md:
        for i, line in enumerate(open(a.md, encoding="utf-8"), 1):
            yield f"line {i}", line


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--cand"); ap.add_argument("--md")
    ap.add_argument("--mapping", default=os.path.join(REPO, "data", "Mapping.xlsx"))
    a = ap.parse_args(argv)
    if not (a.cand or a.md):
        ap.error("give --cand or --md")
    flags = check(texts_from(a), load(a.mapping))
    for f in flags:
        print("FLAG:", f)
    print("OK" if not flags else f"{len(flags)} ticker problem(s)")
    return 1 if flags else 0


if __name__ == "__main__":
    sys.exit(main())
