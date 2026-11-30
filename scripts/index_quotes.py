#!/usr/bin/env python3
"""Index quotes for the Global bullet, from a fixed chain of sources (30 Nov 2026).

On 30 Nov the S1 session left Hang Seng as TK: the Reuters Asia story gave no Hang Seng move and
the session had no way to read a Yahoo quote (no WebFetch, and WebSearch returns no quote data).
This script reads the quotes itself, with plain HTTPS from the runner, so a missing figure is
filled from the next source instead of left as TK.

Source chain, tried in this order for each index until one passes the checks:
  1. yahoo   Yahoo Finance chart API (query1, then query2), daily series over one month. The prior
             close is the last completed session in the daily series (rules/global-tasi.md), not
             the 1-day chart's previous close.
  2. cnbc    CNBC quote service (last and previous-day close).
  3. google  Google Finance quote page (the quote's data array).
  4. eastmoney  Eastmoney quote API, CSI 300 only. CNBC has no CSI 300 (every candidate symbol
             failed on 30 Nov 2026), so CSI 300 runs Yahoo, Google, Eastmoney: three sources
             for every index. A source with no symbol for an index is skipped.
A source passes when it gives a positive last price and prior close, and the quote is not older
than --max-age-days. With --verify (on by default) the next source that answers is read too, and
a prior close that differs by more than 0.05% is flagged in "warnings".

  python index_quotes.py --out quotes.json                     all six indices
  python index_quotes.py --indices "Hang Seng,CSI 300" --out q.json
  python index_quotes.py --sources cnbc,google --out q.json    skip a source (tests, outages)

Output (JSON): {"fetched_utc", "quotes": {name: {...}}, "moves": {...}, "missing": [...],
"warnings": [...], "log": [...]}. Each quote carries "source" (which source was used), "last",
"prev_close", "change", "pct" (4 dp), "pct_1dp" (half-up), "session_date" (exchange local date of
the last price), "quote_time_pkt" and "traded_today" (False when the market has not traded on
today's local date: a holiday, or not open yet; a closed market drops out of the line).
"moves" is in global_calc.py's shape: us {name: [points_change, close]}, asia {name: [last, prev]}.
"log" lists every attempt in order, with the error for each source that failed.
Exit 0 when every requested index was filled, 2 when any is missing (the JSON is still written).
Standard library only. MSCI Asia Pacific is not here: it comes from the Reuters article.
"""
import argparse, json, re, sys, time
import urllib.error, urllib.parse, urllib.request
from datetime import datetime, timedelta, timezone
from decimal import Decimal as D, ROUND_HALF_UP

PKT = timezone(timedelta(hours=5))
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/131.0.0.0 Safari/537.36")

# house name -> block, exchange UTC offset (hours), symbol per source
INDICES = {
    "Dow Jones":  {"block": "us",   "utc": -5, "yahoo": "^DJI",      "cnbc": ".DJI",    "google": ".DJI:INDEXDJX",       "eastmoney": None},
    "S&P 500":    {"block": "us",   "utc": -5, "yahoo": "^GSPC",     "cnbc": ".SPX",    "google": ".INX:INDEXSP",        "eastmoney": None},
    "Nasdaq":     {"block": "us",   "utc": -5, "yahoo": "^IXIC",     "cnbc": ".IXIC",   "google": ".IXIC:INDEXNASDAQ",   "eastmoney": None},
    "Nikkei 225": {"block": "asia", "utc": 9,  "yahoo": "^N225",     "cnbc": ".N225",   "google": "NI225:INDEXNIKKEI",   "eastmoney": None},
    "Hang Seng":  {"block": "asia", "utc": 8,  "yahoo": "^HSI",      "cnbc": ".HSI",    "google": "HSI:INDEXHANGSENG",   "eastmoney": None},
    "CSI 300":    {"block": "asia", "utc": 8,  "yahoo": "000300.SS", "cnbc": None,      "google": "000300:SHA",          "eastmoney": "1.000300"},
}
SOURCES = ("yahoo", "cnbc", "google", "eastmoney")
VERIFY_TOL_PCT = 0.05


class SourceError(Exception):
    pass


def http_get(url, accept="application/json", timeout=12, tries=2):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": accept,
                                               "Accept-Language": "en-US,en;q=0.9"})
    last = None
    for i in range(tries):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return r.read().decode("utf-8", "replace")
        except urllib.error.HTTPError as e:
            last = f"HTTP {e.code}"
            if e.code not in (429, 500, 502, 503, 504):
                break
        except Exception as e:  # timeouts, DNS, TLS, proxy
            last = f"{type(e).__name__}: {e}"
        if i + 1 < tries:
            time.sleep(2 * (i + 1))
    raise SourceError(last or "no response")


def num(s):
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return float(s)
    s = str(s).replace(",", "").replace("+", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


# ---------- parsers (pure functions, tested offline) ----------

def parse_yahoo(text):
    """Chart API JSON (interval=1d) -> (last, prev_close, quote_epoch, utc_offset_seconds)."""
    try:
        j = json.loads(text)
    except ValueError:
        raise SourceError("yahoo: not JSON")
    ch = j.get("chart") or {}
    if ch.get("error"):
        raise SourceError(f"yahoo: {ch['error'].get('description') or ch['error']}")
    res = (ch.get("result") or [None])[0]
    if not res:
        raise SourceError("yahoo: empty result")
    meta = res.get("meta") or {}
    last, qt, off = num(meta.get("regularMarketPrice")), meta.get("regularMarketTime"), meta.get("gmtoffset", 0)
    if not last or not qt:
        raise SourceError("yahoo: no regularMarketPrice/Time")
    qday = datetime.fromtimestamp(qt + off, timezone.utc).date()
    ts = res.get("timestamp") or []
    closes = (((res.get("indicators") or {}).get("quote") or [{}])[0]).get("close") or []
    prev = None
    for t, c in zip(ts, closes):  # last completed session before the quote's session date
        if c is not None and datetime.fromtimestamp(t + off, timezone.utc).date() < qday:
            prev = c
    if prev is None:
        # Some symbols (000300.SS, 30 Nov 2026) return only the current session's bar even for
        # range=1mo. Then chartPreviousClose is the close just before that one bar, which is the
        # prior session; only safe when no bar predates the quote date.
        cpc = num(meta.get("chartPreviousClose"))
        bars = [t for t, c in zip(ts, closes) if c is not None]
        if cpc and len(bars) <= 1:
            prev = cpc
        else:
            raise SourceError("yahoo: no completed session before the quote date in the daily series")
    return last, float(prev), int(qt), int(off)


def parse_cnbc(text, utc_hours):
    """restQuote JSON -> (last, prev_close, quote_epoch, utc_offset_seconds)."""
    try:
        j = json.loads(text)
    except ValueError:
        raise SourceError("cnbc: not JSON")
    q = ((j.get("FormattedQuoteResult") or {}).get("FormattedQuote") or [None])[0]
    if not q:
        raise SourceError("cnbc: no quote")
    if q.get("code") not in (None, 0, "0"):
        raise SourceError(f"cnbc: code {q.get('code')}")
    last, prev, chg = num(q.get("last")), num(q.get("previous_day_closing")), num(q.get("change"))
    # Before the next US session CNBC rolls previous_day_closing forward to the last close
    # (30 Nov 2026: .DJI last 50,774.94 = previous_day_closing, change +591.99), which would read
    # as a 0.0% move. last - change is the prior close of the session that "last" belongs to.
    if last and chg is not None:
        prev = round(last - chg, 4)
    if not last or not prev:
        raise SourceError("cnbc: no last/previous_day_closing")
    lt = q.get("last_time") or ""
    try:
        dt = datetime.strptime(re.sub(r"\.\d+", "", lt), "%Y-%m-%dT%H:%M:%S%z")
    except ValueError:
        # US indices after the close carry a bare date ("2026-11-27"): stamp 16:00 exchange time.
        # The session date is right; the clock time is nominal, not the real last trade.
        try:
            d = datetime.strptime(lt, "%Y-%m-%d")
        except ValueError:
            raise SourceError(f"cnbc: unreadable last_time {lt!r}")
        tz = timezone(timedelta(hours=utc_hours))
        dt = d.replace(hour=16, tzinfo=tz)
    return last, prev, int(dt.timestamp()), int(dt.utcoffset().total_seconds())


GOOGLE_Q = re.compile(
    r'\["(?P<sym>[^"]+)","(?P<exch>[^"]+)"\],"[^"]*",\d+,[^,\[]*,'
    r'\[(?P<last>-?[\d.]+),(?P<chg>-?[\d.]+),(?P<pct>-?[\d.]+)[^\]]*\],[^,]*,(?P<prev>[\d.]+),'
    r'.{0,120}?\[(?P<ts>\d{9,11})\],"[^"]*",(?P<off>-?\d+)', re.S)


def parse_google(text, utc_hours, sym=None):
    """Google Finance quote page HTML -> (last, prev_close, quote_epoch, utc_offset_seconds).
    The page carries each quote as a data array in an AF_initDataCallback block (30 Nov 2026):
    [mid, [SYM, EXCH], name, 1, null, [last, change, pct, ...], null, prev_close, null, null,
    null, [epoch], tz, utc_offset, ...]. The page also lists related quotes, so match the symbol."""
    want = tuple(sym.split(":", 1)) if sym else None
    for m in GOOGLE_Q.finditer(text):
        if want and (m["sym"], m["exch"]) != want:
            continue
        return float(m["last"]), float(m["prev"]), int(m["ts"]), int(m["off"])
    raise SourceError("google: quote array for the symbol not found on the page")


# ---------- fetchers ----------

def fetch_yahoo(sym, utc_hours):
    q = urllib.parse.quote(sym, safe="")
    errs = []
    for host in ("query1", "query2"):
        try:
            return parse_yahoo(http_get(
                f"https://{host}.finance.yahoo.com/v8/finance/chart/{q}?interval=1d&range=1mo"))
        except SourceError as e:
            errs.append(f"{host}: {e}")
    raise SourceError("; ".join(errs))


def fetch_cnbc(sym, utc_hours):
    errs = []
    for s1 in sym.split("|"):  # candidate symbols, first that CNBC recognises
        url = ("https://quote.cnbc.com/quote-html-webservice/restQuote/symbolType/symbol?symbols="
               + urllib.parse.quote(s1, safe="") + "&requestMethod=itv&noform=1&partnerId=2&fund=1&exthrs=1&output=json")
        try:
            return parse_cnbc(http_get(url), utc_hours)
        except SourceError as e:
            errs.append(f"{s1}: {e}")
    raise SourceError("; ".join(errs))


def fetch_google(sym, utc_hours):
    url = "https://www.google.com/finance/quote/" + urllib.parse.quote(sym, safe=".:") + "?hl=en"
    return parse_google(http_get(url, accept="text/html"), utc_hours, sym)


def parse_eastmoney(text, utc_hours):
    """push2 stock/get JSON -> (last, prev_close, quote_epoch, utc_offset_seconds).
    f43 last and f60 prior close are integers scaled by 10^f59; f86 is the quote time (epoch)."""
    try:
        d = json.loads(text).get("data") or {}
    except ValueError:
        raise SourceError("eastmoney: not JSON")
    try:
        scale = 10 ** int(d.get("f59", 2))
        last, prev, ts = d["f43"] / scale, d["f60"] / scale, int(d["f86"])
    except (KeyError, TypeError, ValueError):
        raise SourceError("eastmoney: no f43/f60/f86 in the reply")
    return float(last), float(prev), ts, int(utc_hours * 3600)


def fetch_eastmoney(sym, utc_hours):
    url = ("https://push2.eastmoney.com/api/qt/stock/get?secid=" + urllib.parse.quote(sym, safe=".")
           + "&fields=f43,f59,f60,f86")
    return parse_eastmoney(http_get(url), utc_hours)


FETCH = {"yahoo": fetch_yahoo, "cnbc": fetch_cnbc, "google": fetch_google, "eastmoney": fetch_eastmoney}


def r1(x):
    return float(D(str(x)).quantize(D("0.1"), ROUND_HALF_UP))


def build_quote(name, src, last, prev, qt, off, now):
    pct = (last / prev - 1) * 100
    local_now = (now + timedelta(seconds=off)).date()
    qdt = datetime.fromtimestamp(qt, timezone.utc)
    sday = (qdt + timedelta(seconds=off)).date()
    return {"source": src, "last": round(last, 2), "prev_close": round(prev, 2),
            "change": round(last - prev, 2), "pct": round(pct, 4), "pct_1dp": r1(pct),
            "session_date": sday.isoformat(),
            "quote_time_pkt": qdt.astimezone(PKT).strftime("%Y-%m-%d %H:%M"),
            "traded_today": sday == local_now}


def run(names, sources, verify=True, max_age_days=5, fetch=None, now=None):
    fetch = fetch or FETCH
    now = now or datetime.now(timezone.utc)
    out = {"fetched_utc": now.strftime("%Y-%m-%d %H:%M:%S"), "sources": list(sources),
           "quotes": {}, "moves": {"us": {}, "asia": {}}, "missing": [], "warnings": [], "log": []}
    for name in names:
        spec = INDICES[name]
        got = None
        for i, src in enumerate(sources):
            if not spec.get(src):
                continue
            try:
                last, prev, qt, off = fetch[src](spec[src], spec["utc"])
                age = (now - datetime.fromtimestamp(qt, timezone.utc)).total_seconds() / 86400
                if last <= 0 or prev <= 0:
                    raise SourceError(f"{src}: non-positive figure")
                if age > max_age_days:
                    raise SourceError(f"{src}: quote is {age:.1f} days old")
                got = build_quote(name, src, last, prev, qt, off, now)
                out["log"].append({"index": name, "source": src, "ok": True})
                break
            except SourceError as e:
                out["log"].append({"index": name, "source": src, "ok": False, "error": str(e)})
            except Exception as e:  # a parser surprise must not stop the chain
                out["log"].append({"index": name, "source": src, "ok": False,
                                   "error": f"{type(e).__name__}: {e}"})
        if not got:
            out["missing"].append(name)
            continue
        if verify:
            for src in sources[sources.index(got["source"]) + 1:]:
                if not spec.get(src):
                    continue
                try:
                    _, prev2, _, _ = fetch[src](spec[src], spec["utc"])
                except Exception:
                    continue
                diff = abs(prev2 / got["prev_close"] - 1) * 100
                got["verified_by"] = {"source": src, "prev_close": round(prev2, 2)}
                if diff > VERIFY_TOL_PCT:
                    out["warnings"].append(
                        f"{name}: prior close {got['prev_close']} ({got['source']}) vs {round(prev2, 2)} "
                        f"({src}), {diff:.2f}% apart; check the daily series before using it")
                break
        out["quotes"][name] = got
        if spec["block"] == "us":
            out["moves"]["us"][name] = [got["change"], got["last"]]
        else:
            out["moves"]["asia"][name] = [got["last"], got["prev_close"]]
        if not got["traded_today"] and spec["block"] == "asia":
            out["warnings"].append(f"{name}: last trade is from {got['session_date']}, not today "
                                   "(holiday or not open yet); a closed market drops out of the line")
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--indices", default=",".join(INDICES), help="comma list of house names")
    ap.add_argument("--sources", default=",".join(SOURCES), help="comma list, in order of preference")
    ap.add_argument("--no-verify", action="store_true", help="skip the second-source prior-close check")
    ap.add_argument("--max-age-days", type=float, default=5)
    ap.add_argument("--out", help="write JSON here (default: stdout)")
    a = ap.parse_args(argv)
    names = [n.strip() for n in a.indices.split(",") if n.strip()]
    bad = [n for n in names if n not in INDICES]
    srcs = [s.strip() for s in a.sources.split(",") if s.strip()]
    bad += [s for s in srcs if s not in FETCH]
    if bad:
        ap.error("unknown: " + ", ".join(bad))
    res = run(names, srcs, verify=not a.no_verify, max_age_days=a.max_age_days)
    js = json.dumps(res, ensure_ascii=False, indent=1)
    if a.out:
        open(a.out, "w", encoding="utf-8").write(js)
    else:
        print(js)
    for n, q in res["quotes"].items():
        print(f"{n}: {q['last']} vs {q['prev_close']} -> {q['pct_1dp']:+.1f}% "
              f"[{q['source']}, {q['quote_time_pkt']} PKT]", file=sys.stderr)
    for n in res["missing"]:
        print(f"{n}: MISSING from every source", file=sys.stderr)
    for w in res["warnings"]:
        print("warning: " + w, file=sys.stderr)
    return 2 if res["missing"] else 0


if __name__ == "__main__":
    sys.exit(main())
