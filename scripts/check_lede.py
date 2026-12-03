#!/usr/bin/env python3
"""Fidelity check for the Global bullet's Reuters clause (Saad, 3 Dec 2026).

Reuters lets ANB use its text with minimal edits, never misstating or changing its meaning. This
compares the clause the run wrote with the exact Reuters passage it was lifted from and reports
every edit, so nothing beyond the house-style trims in rules/global-tasi.md goes out unflagged.

  python check_lede.py --clause "Wall Street ended mixed on Wednesday as Nvidia retreated" \
                       --source "Wall Street ended mixed on Wednesday as Nvidia and other ..." \
                       [--out check.json]
  python check_lede.py --json lede.json     {"clause": ..., "source": ..., "url": ..., "site": ...}

Allowed without a flag (rules/global-tasi.md): words dropped from the source (but long drops are
listed for a human look, since cause and context clauses must stay), the figurative verb swapped
for a plain one, "Asian stocks" for the subject, "morning", "mixed" / "closed", the house index
names. Anything else the clause adds, and any number not in the source, is a FLAG.
Exit 0 when clean, 2 when there is a FLAG.
"""
import argparse, difflib, json, re, sys

PLAIN_VERBS = {"rose", "increased", "fell", "declined", "gained", "climbed", "dropped", "slipped",
               "ended", "closed", "were", "was", "edged", "higher", "lower", "mixed"}
HOUSE_WORDS = {"asian", "stocks", "morning", "mixed", "closed", "nikkei", "225", "hang", "seng",
               "csi", "300", "msci", "asia", "pacific", "u.s.", "us", "wall", "street", "the", "on"}
LONG_DROP = 4  # dropped runs of this many words or more are listed for review


def words(s):
    s = s.replace("’", "'").replace("‘", "'").replace("“", '"').replace("”", '"')
    s = re.sub(r"^\s*[A-Z][a-z]{2} \d{1,2} \(Reuters\)\s*[-–—]\s*", "", s)  # dateline
    toks = re.findall(r"[A-Za-z0-9][A-Za-z0-9.'%$-]*", s.lower())
    return [t if t == "u.s." else t.rstrip(".") for t in toks]


def numbers(s):
    return set(re.findall(r"\d+(?:[.,]\d+)?", s))


def check(clause, source):
    c, s = words(clause), words(source)
    sm = difflib.SequenceMatcher(a=s, b=c, autojunk=False)
    added, dropped, swapped = [], [], []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            continue
        src, new = s[i1:i2], c[j1:j2]
        if op == "delete":
            dropped.append(" ".join(src))
        elif op == "insert":
            added.extend(new)
        else:  # replace
            swapped.append({"from": " ".join(src), "to": " ".join(new)})
            added.extend(new)
    flags = []
    bad_added = [w for w in added if w not in PLAIN_VERBS | HOUSE_WORDS]
    if bad_added:
        flags.append(f"words not in the Reuters text: {' '.join(bad_added)}")
    extra_nums = sorted(numbers(clause) - numbers(source) - {"225", "300", "500"})  # index names
    if extra_nums:
        flags.append(f"numbers not in the Reuters text: {', '.join(extra_nums)}")
    if not c:
        flags.append("empty clause")
    review = [d for d in dropped if len(d.split()) >= LONG_DROP]
    ratio = round(sm.ratio(), 3)
    return {"ok": not flags, "flags": flags, "swapped": swapped, "dropped": dropped,
            "review_long_drops": review, "similarity": ratio}


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--clause"); ap.add_argument("--source"); ap.add_argument("--json")
    ap.add_argument("--out")
    a = ap.parse_args(argv)
    if a.json:
        d = json.load(open(a.json, encoding="utf-8"))
        clause, source, meta = d["clause"], d["source"], {k: d.get(k) for k in ("url", "site", "time")}
    elif a.clause and a.source:
        clause, source, meta = a.clause, a.source, {}
    else:
        ap.error("give --json, or --clause and --source")
    r = dict(check(clause, source), clause=clause, source=source, **{k: v for k, v in meta.items() if v})
    txt = json.dumps(r, ensure_ascii=False, indent=1)
    if a.out:
        open(a.out, "w", encoding="utf-8").write(txt)
    print(txt)
    return 0 if r["ok"] else 2


if __name__ == "__main__":
    sys.exit(main())
