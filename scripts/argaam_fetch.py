#!/usr/bin/env python3
"""Argaam news for the unattended run, through a scripted Edge window (build step 5, 25 Nov 2026).

Headless Claude sessions on the runner have no WebFetch and no browser, and Argaam answers plain
scripts with an empty 202 page. A Playwright-driven Edge (or Chrome) gets through, so this script
opens www.argaam.com in one and runs the fetches inside the page (same origin), returning compact
JSON only (rules/argaam.md: never pull whole pages into a session).

  python argaam_fetch.py feed  --out feed.json [--since-id N] [--text ID,ID]
        the live route: browser/argaam_news.js (RSS feeds + list pages, lock and chart rows skipped)
  python argaam_fetch.py range --start "2026-11-23 09:00" --end "2026-11-24 09:00" --out range.json
        every English article published in the window (PKT), found by walking article IDs (they
        rise with time). Used by replays, and by live runs after a long break when page 1 of the
        lists no longer reaches back far enough.
  python argaam_fetch.py sweep --from-id N [--to-id M] --start "..." --end "..." --skip feed.json --out sweep.json
        every article ID from N to M not already in --skip, kept by the date on its own page
        (catches the Economic list and Arabic-only items; "outside" lists the out-of-window ones)
  python argaam_fetch.py text  --ids ID,ID --out text.json
        headline, publish time and body (first --max-body characters) of the given articles

Article pages carry their publish time in Riyadh time (rules/argaam.md, quirks); output times are
given both as "pub_ast" and "pub_pkt" (PKT = AST + 2 h). Rows flagged "lock": true are paywalled
(the article page shows a teaser and a subscribe box) and are skipped by the run, like the lock rows
on the list pages. "special": true only means Argaam's own byline ("Argaam Special"); it is NOT a
paywall flag (25 Nov 2026: 8 of 16 Argaam Special rows on the list page were free).
Browser: Edge on Windows, Chrome on a Mac (no Edge there); --browser or DMW_BROWSER overrides.
Exit 0 on success, 1 when the browser could not reach Argaam.
"""
import argparse, json, os, re, sys, time
from datetime import datetime, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
PKT_MINUS_AST = timedelta(hours=2)

PAGE_JS = r"""
async ({ids, maxBody}) => {
  const clean = s => (s || '').replace(/[‎‏]/g, '').replace(/\s+/g, ' ').trim();
  const one = async id => {
    let h, st;
    try { const r = await fetch('/en/article/articledetail/id/' + id, {credentials: 'include'}); st = r.status; h = await r.text(); }
    catch (e) { return {id, err: String(e)}; }
    const d = new DOMParser().parseFromString(h, 'text/html');
    const h1 = clean(d.querySelector('h1')?.textContent);
    if (h1 === 'Page Not Found' || st === 404) return {id, missing: true};
    if (!h1) return {id, err: 'empty page ' + st + ' (throttled?)'};
    const pub = (h.match(/(\d{1,2}\/\d{1,2}\/\d{4} \d{1,2}:\d{2}:\d{2} [AP]M)/) || [])[1] || null;
    const art = d.querySelector('div.ck-editor.article');
    const head = clean((d.querySelector('h1')?.closest('section, article, div')?.textContent) || '').slice(0, 600);
    // lock = paywalled for a free reader (the page swaps the body for a teaser and a subscribe box).
    // "Argaam Special" is only Argaam's own byline: half of those rows are free (checked 25 Nov 2026).
    return {id, h: h1, pub, body: clean(art?.textContent).slice(0, maxBody),
            lock: !!d.querySelector('.restricted-article, .subscription-package-article, .locked-article'),
            special: /argaam special/i.test(head)};
  };
  const out = [];
  for (let i = 0; i < ids.length; i += 10) out.push(...await Promise.all(ids.slice(i, i + 10).map(one)));
  return out;
}
"""

FEED_RSS_JS = r"""
async () => {
  const t = await (await fetch('/en/rss/ho-main-news?sectionid=1524')).text();
  const ids = [...t.matchAll(/articledetail\/id\/(\d+)/g)].map(m => +m[1]);
  return ids.length ? Math.max(...ids) : null;
}
"""


def parse_pub(s):
    return datetime.strptime(s, "%m/%d/%Y %I:%M:%S %p") if s else None


class Argaam:
    def __init__(self, channel="msedge", headless=True):
        from playwright.sync_api import sync_playwright
        self._p = sync_playwright().start()
        self.b = self._p.chromium.launch(channel=channel, headless=headless)
        self._open()

    def _open(self):
        """A fresh context and tab on Argaam (also used to recover once Argaam throttles a session)."""
        if getattr(self, "ctx", None):
            self.ctx.close()
        self.ctx = self.b.new_context()
        self.pg = self.ctx.new_page()
        self.pg.goto("https://www.argaam.com/en", timeout=90000, wait_until="domcontentloaded")
        self.pg.wait_for_timeout(4000)
        # The home page reloads itself every few minutes, which kills a long in-page fetch
        # ("Execution context was destroyed", Mac test 25 Nov 2026). Park the tab on the RSS feed
        # (same origin, no scripts) before running fetches there.
        self.pg.goto("https://www.argaam.com/en/rss/ho-main-news?sectionid=1524", timeout=90000,
                     wait_until="domcontentloaded")

    def _eval(self, js, arg=None):
        for attempt in range(3):
            try:
                return self.pg.evaluate(js, arg)
            except Exception as e:  # noqa: BLE001
                if "context was destroyed" not in str(e) or attempt == 2:
                    raise
                self.pg.wait_for_load_state("domcontentloaded")

    def close(self):
        self.b.close()
        self._p.stop()

    def articles(self, ids, max_body=1500):
        ids = [int(i) for i in ids]
        got = {}
        # Argaam starts answering with empty pages after a few hundred quick fetches (Mac test,
        # 25 Nov 2026: a 350-ID window lost its evening items, which a fresh session read fine).
        # Retry the empty ones after a pause; a real missing ID ("Page Not Found") is final.
        todo = ids
        for wait in (0, 5000, 20000, "fresh", 5000):
            if not todo:
                break
            if wait == "fresh":      # a fresh session read the same IDs fine (25 Nov 2026)
                self._open()
            elif wait:
                self.pg.wait_for_timeout(wait)
            for r in self._eval(PAGE_JS, {"ids": todo, "maxBody": max_body}):
                got[r["id"]] = r
            todo = [i for i in todo if got[i].get("err")]
        if todo:
            print(f"argaam: {len(todo)} IDs still unreadable after retries: {todo[:10]}", file=sys.stderr)
        rows = [got[i] for i in ids]
        for r in rows:
            t = parse_pub(r.get("pub"))
            if t:
                r["pub_ast"] = t.strftime("%Y-%m-%d %H:%M")
                r["pub_pkt"] = (t + PKT_MINUS_AST).strftime("%Y-%m-%d %H:%M")
        return rows

    def latest_id(self):
        return self._eval(FEED_RSS_JS)

    def feed(self, since_id=0, text=()):
        js = open(os.path.join(REPO, "browser", "argaam_news.js"), encoding="utf-8").read()
        js = js[: js.rfind("await argaamNews(CFG)")]   # define window.argaamNews only
        self._eval("async () => {" + js + "}")
        return self._eval("cfg => window.argaamNews(cfg)", {"sinceId": since_id, "text": list(text)})

    # ---- ID sweep: every article between two IDs, kept by the date on its own page
    def sweep(self, lo, hi, start_pkt, end_pkt, skip=(), max_body=1500):
        """Open every article ID in [lo, hi] not in skip and keep it by the publish time on its
        own page, never by its ID or a list-page date (30 Nov 2026: Al Rajhi DMTT, ID 1957258,
        sits among 29 Nov IDs but its page is dated 26/11, so it is out of the window).
        This catches what the feeds and the main-news list miss: the Economic list
        (1957249 White Land fees) and Arabic-only articles (1957410 housing bulletin). An ID
        with no English page is tried once on the Arabic site and comes back with "lang": "ar".
        Returns the in-window items, plus "outside" (real articles dated outside the window, for
        the Doc's Left out list with their date, never dropped silently)."""
        skip = {int(i) for i in skip}
        ids = [i for i in range(int(lo), int(hi) + 1) if i not in skip]
        rows = self.articles(ids, max_body) if ids else []
        missing = [int(r["id"]) for r in rows if r.get("missing")]
        ar = self.articles_ar(missing, max_body) if missing else []
        lo_s, hi_s = f"{start_pkt:%Y-%m-%d %H:%M}", f"{end_pkt:%Y-%m-%d %H:%M}"
        keep, outside = [], []
        for r in rows + ar:
            if not r.get("pub_pkt"):
                continue
            r.setdefault("url", f"https://www.argaam.com/{'ar' if r.get('lang') == 'ar' else 'en'}"
                                f"/article/articledetail/id/{r['id']}")
            (keep if lo_s <= r["pub_pkt"] < hi_s else outside).append(r)
        unread = [int(r["id"]) for r in rows if r.get("err")]
        return {"window_pkt": [lo_s, hi_s], "ids": [int(lo), int(hi)], "checked": len(ids),
                "count": len(keep), "items": sorted(keep, key=lambda r: r["pub_pkt"]),
                "outside": [{"id": r["id"], "h": r.get("h"), "pub_pkt": r["pub_pkt"], "url": r["url"],
                             "lang": r.get("lang", "en")} for r in outside],
                "unread": unread}

    def articles_ar(self, ids, max_body=1500):
        """The Arabic-site version of articles() for IDs with no English page. UNVERIFIED layout:
        assumes the Arabic article page uses the same h1, date and body markup as the English
        one; an Arabic row with no headline is reported, not guessed."""
        js = PAGE_JS.replace("'/en/article/articledetail/id/'", "'/ar/article/articledetail/id/'")
        got = self._eval(js, {"ids": [int(i) for i in ids], "maxBody": max_body})
        out = []
        for r in got:
            if r.get("missing") or r.get("err"):
                continue
            t = parse_pub(r.get("pub"))
            if t:
                r["pub_ast"] = t.strftime("%Y-%m-%d %H:%M")
                r["pub_pkt"] = (t + PKT_MINUS_AST).strftime("%Y-%m-%d %H:%M")
            r["lang"] = "ar"
            out.append(r)
        return out

    # ---- ID walk for a time window
    def _time_at(self, i, step=1, tries=12):
        """Publish time (AST) of the first real article at or after id i (IDs have gaps).
        English IDs can have gaps longer than 12 (IDs are shared with Arabic articles): a probe
        that found nothing looks 60 IDs further before giving up. A None here used to be read as
        "before the window" and the search then skipped the whole window (25 Nov 2026, Mac test:
        0 items for 23-24 Nov)."""
        for lo, n in ((i, tries), (i + step * tries, 60)):
            rows = self.articles(range(lo, lo + step * n, step), max_body=0)
            for r in rows:
                if r.get("pub_ast"):
                    return datetime.strptime(r["pub_ast"], "%Y-%m-%d %H:%M"), r["id"]
        return None, None

    def first_id_at_or_after(self, when_ast, hi):
        """Binary search on article IDs for the first one published at or after when_ast."""
        # widen until lo is before the window, doubling the step: a fixed 800-ID step took ~15 min
        # to reach a 3-week-old window on the replays (5 Nov replay, 26 Nov 2026)
        # A probe that reads nothing (t None) says nothing about the window: never take it as
        # "before the window". On the 5 Nov replay one unreadable probe put the window three
        # weeks early and the fetch returned 0 items twice (26 Nov 2026).
        step, lo = 400, hi - 400
        while lo >= 1000:
            t = self._time_near(lo)
            if t is not None and t < when_ast:
                break
            if t is not None:
                hi = lo
            step *= 2
            lo = max(lo - step, 999)
        while hi - lo > 15:
            mid = (lo + hi) // 2
            t = self._time_near(mid, floor=lo)
            if t is None:
                # A blank probe is most often Argaam throttling the session (30 Nov 2026: the
                # live range fetch died twice at ID 1957154 and S4 hit the same wall at 10:03).
                # Retry on a fresh session, then at points a quarter of the way to each edge,
                # before giving up on the window.
                print(f"argaam: no readable article near ID {mid}; retrying on a fresh session",
                      file=sys.stderr)
                self._open()
                for alt in (mid, (lo + mid) // 2, (mid + hi) // 2):
                    t = self._time_near(alt, floor=lo)
                    if t is not None:
                        mid = alt
                        break
            if t is None:
                raise RuntimeError(f"Argaam: no readable article near ID {mid}; window not found")
            if t < when_ast:
                lo = mid
            else:
                hi = mid
        return lo

    def _time_near(self, i, floor=0):
        """_time_at(i), or failing that the time a little below i (still above floor)."""
        for j in (i, i - 150, i - 300):
            if j <= floor:
                break
            t, _ = self._time_at(j)
            if t is not None:
                return t
        return None

    def _widen(self, a, b, start_ast, end_ast, top, step=50, limit=12):
        def inside(ids):
            for r in self.articles(ids, max_body=0):
                if r.get("pub_ast") and start_ast <= datetime.strptime(r["pub_ast"], "%Y-%m-%d %H:%M") < end_ast:
                    return True
            return False
        for _ in range(limit):
            if b >= top + 1 or not inside(range(b, min(b + step, top + 1))):
                break
            b += step
        for _ in range(limit):
            if a <= step or not inside(range(a - step, a)):
                break
            a -= step
        return a, min(b + step, top + 1)

    def range(self, start_pkt, end_pkt, max_body=1500, reuse=None):
        t0 = time.time()
        start_ast, end_ast = start_pkt - PKT_MINUS_AST, end_pkt - PKT_MINUS_AST
        top = self.latest_id() or 0
        if not top:
            raise RuntimeError("no article IDs in the Argaam feed")
        b = self.first_id_at_or_after(end_ast, top) + 30
        a = self.first_id_at_or_after(start_ast, min(b, top))   # the start lies below the end
        # Publish times are not strictly monotonic in ID, so the binary search can stop short
        # (Mac test 25 Nov 2026: the 24 Nov window ended at 18:31 and lost 8 evening items).
        # Widen each edge in steps of 50 IDs until a step holds nothing inside the window.
        t1 = time.time()
        a, b = self._widen(a, b, start_ast, end_ast, top)
        t2 = time.time()
        # IDs an earlier fetch already read (S1's news/argaam.json for an S4 round) are taken from
        # it, not fetched again: S4 round 0 took 508 s re-reading S1's window (18 Nov replay)
        reuse = reuse or {}
        old = {int(r["id"]): r for r in reuse.get("items", []) if r.get("pub_ast") and r.get("id") is not None}
        skip = set(old) | {int(i) for i in reuse.get("no_article", [])}
        new = self.articles([i for i in range(a, b) if i not in skip], max_body) if b > a else []
        no_article = sorted({int(r["id"]) for r in new if not r.get("pub_ast") and not r.get("err")}
                            | (skip - set(old)))
        rows = [r for r in new if r.get("pub_ast")] + [old[i] for i in range(a, b) if i in old]
        print(f"argaam range: search {t1 - t0:.0f}s, widen {t2 - t1:.0f}s, bodies {time.time() - t2:.0f}s "
              f"({len(new)} fetched, {sum(1 for i in range(a, b) if i in skip)} reused)", file=sys.stderr)
        keep, seen = [], set()
        for r in rows:   # the same story can sit under two IDs (news and disclosures)
            if start_pkt.strftime("%Y-%m-%d %H:%M") <= r["pub_pkt"] < end_pkt.strftime("%Y-%m-%d %H:%M") \
                    and (r["h"], r["pub_pkt"]) not in seen:
                seen.add((r["h"], r["pub_pkt"]))
                r.setdefault("url", f"https://www.argaam.com/en/article/articledetail/id/{r['id']}")
                keep.append(r)
        return {"window_pkt": [f"{start_pkt:%Y-%m-%d %H:%M}", f"{end_pkt:%Y-%m-%d %H:%M}"],
                "ids": [a, b], "checked": b - a,
                "maxId": max([int(r["id"]) for r in keep], default=a), "count": len(keep),
                "no_article": no_article,
                "items": sorted(keep, key=lambda r: r["pub_pkt"])}


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("mode", choices=["feed", "range", "text", "sweep"])
    ap.add_argument("--from-id", type=int, default=0, help="sweep: first article ID")
    ap.add_argument("--to-id", type=int, default=0, help="sweep: last article ID (default: the feed's newest)")
    ap.add_argument("--skip", default="", help="sweep: a JSON (feed, range or text output) whose IDs are already read")
    ap.add_argument("--out", required=True)
    ap.add_argument("--since-id", type=int, default=0)
    ap.add_argument("--text", default="")
    ap.add_argument("--ids", default="")
    ap.add_argument("--start"); ap.add_argument("--end")
    ap.add_argument("--max-body", type=int, default=1500)
    ap.add_argument("--reuse", default="", help="range: an earlier argaam JSON whose items are not fetched again")
    ap.add_argument("--browser", default=os.environ.get("DMW_BROWSER") or ("chrome" if sys.platform == "darwin" else "msedge"),
                    help="msedge or chrome (default: Edge on Windows, Chrome on a Mac)")
    ap.add_argument("--headed", action="store_true")
    a = ap.parse_args(argv)
    try:
        g = Argaam(a.browser, headless=not a.headed)
    except Exception as e:  # noqa: BLE001
        print(json.dumps({"error": f"browser could not open Argaam: {e}"}))
        return 1
    try:
        if a.mode == "feed":
            out = g.feed(a.since_id, [x for x in a.text.split(",") if x])
        elif a.mode == "sweep":
            f = "%Y-%m-%d %H:%M"
            skip = set()
            if a.skip and os.path.exists(a.skip):
                j = json.load(open(a.skip, encoding="utf-8"))
                for k in ("items", "feed", "listOnly", "skipped"):
                    skip |= {int(r["id"]) for r in j.get(k, []) if str(r.get("id", "")).isdigit()}
            out = g.sweep(a.from_id, a.to_id or g.latest_id(), datetime.strptime(a.start, f),
                          datetime.strptime(a.end, f), skip, a.max_body)
        elif a.mode == "text":
            out = {"items": g.articles([x for x in a.ids.split(",") if x], a.max_body)}
        else:
            f = "%Y-%m-%d %H:%M"
            reuse = json.load(open(a.reuse, encoding="utf-8")) if a.reuse and os.path.exists(a.reuse) else None
            out = g.range(datetime.strptime(a.start, f), datetime.strptime(a.end, f), a.max_body, reuse)
    finally:
        g.close()
    with open(a.out, "w", encoding="utf-8") as fh:
        json.dump(out, fh, ensure_ascii=False, indent=1)
    n = out.get("count", len(out.get("items", out.get("feed", []))))
    print(f"argaam {a.mode}: {n} items -> {a.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
