"""Offline checks for index_quotes.py: parsers, prior close from the daily series, the fallback
chain, the cross-check and the global_calc moves shape. No network."""
import json, os, sys
from datetime import datetime, timezone
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "..", "scripts"))
import index_quotes as iq  # noqa: E402

HKT = 8 * 3600
NOW = datetime(2026, 11, 30, 5, 0, tzinfo=timezone.utc)          # 10:00 PKT, 13:00 HKT


def ep(y, m, d, hh, mm, off):
    return int(datetime(y, m, d, hh, mm, tzinfo=timezone.utc).timestamp()) - off


def yahoo_json(price, qt, days):
    """days: [(epoch, close)] daily bars, the last one being today's open session."""
    return json.dumps({"chart": {"error": None, "result": [{
        "meta": {"regularMarketPrice": price, "regularMarketTime": qt, "gmtoffset": HKT,
                 "chartPreviousClose": 1.0},
        "timestamp": [t for t, _ in days],
        "indicators": {"quote": [{"close": [c for _, c in days]}]}}]}})


def test_yahoo_prior_close_is_last_completed_session_not_chart_previous_close():
    days = [(ep(2026, 11, 26, 9, 30, HKT), 25500.0), (ep(2026, 11, 27, 9, 30, HKT), 25650.5),
            (ep(2026, 11, 28, 9, 30, HKT), None), (ep(2026, 11, 30, 9, 30, HKT), 25850.0)]
    last, prev, qt, off = iq.parse_yahoo(yahoo_json(25855.2, ep(2026, 11, 30, 12, 59, HKT), days))
    assert (last, prev, off) == (25855.2, 25650.5, HKT)


def test_yahoo_error_and_garbage():
    for bad in ("<html>", json.dumps({"chart": {"error": {"description": "No data found"}}})):
        try:
            iq.parse_yahoo(bad)
            assert False
        except iq.SourceError:
            pass


def test_cnbc_parser_reads_commas_and_offset():
    t = json.dumps({"FormattedQuoteResult": {"FormattedQuote": [{"symbol": ".HSI", "code": 0,
        "last": "25,855.20", "previous_day_closing": "25,650.50",
        "last_time": "2026-11-30T12:59:58.000+0800"}]}})
    last, prev, qt, off = iq.parse_cnbc(t, 8)
    assert (last, prev, off) == (25855.2, 25650.5, HKT)
    assert qt == ep(2026, 11, 30, 12, 59, HKT) + 58


def test_google_parser_reads_the_data_array_for_the_right_symbol():
    # shape seen on the live HSI page, 30 Nov 2026 (a related quote first, then the main one)
    html = ("AF_initDataCallback({key: 'ds:2', data:[[[\"/m/x\",[\"NI225\",\"INDEXNIKKEI\"],\"Nikkei\",1,null,"
            "[59834.62,1123.51,1.91,2,2,2],null,58711.11,null,null,null,[1796011000],\"Asia/Tokyo\",32400]],"
            "[[\"/m/01nj9h\",[\"HSI\",\"INDEXHANGSENG\"],\"Hang Seng Index\",1,null,"
            "[22870.74,175.9707,0.77538,2,2,2],null,22694.77,null,null,null,[1796011500],\"Asia/Hong_Kong\",28800,"
            "null]]]});")
    assert iq.parse_google(html, 8, "HSI:INDEXHANGSENG") == (22870.74, 22694.77, 1796011500, 28800)
    try:
        iq.parse_google(html, 8, "000300:SHA")
        assert False
    except iq.SourceError:
        pass


def test_yahoo_one_bar_series_uses_chart_previous_close():
    # 000300.SS on 30 Nov 2026: range=1mo returned only the current session's bar
    t = json.dumps({"chart": {"error": None, "result": [{
        "meta": {"regularMarketPrice": 4098.181, "regularMarketTime": 1796009424, "gmtoffset": HKT,
                 "chartPreviousClose": 4063.064, "previousClose": None},
        "timestamp": [1796009424], "indicators": {"quote": [{"close": [4098.1806640625]}]}}]}})
    assert iq.parse_yahoo(t)[:2] == (4098.181, 4063.064)


def test_cnbc_bare_date_for_us_after_the_close():
    t = json.dumps({"FormattedQuoteResult": {"FormattedQuote": [{"symbol": ".DJI", "code": 0,
        "last": "50,774.94", "previous_day_closing": "50,182.95", "last_time": "2026-11-27"}]}})
    last, prev, qt, off = iq.parse_cnbc(t, -5)
    assert (last, prev, off) == (50774.94, 50182.95, -5 * 3600)
    assert datetime.fromtimestamp(qt + off, timezone.utc).date().isoformat() == "2026-11-27"


def fake(results):
    """results: {source: tuple or Exception}"""
    def mk(src):
        def f(sym, utc):
            r = results[src]
            if isinstance(r, Exception):
                raise r
            return r
        return f
    return {s: mk(s) for s in results}


def test_chain_falls_back_and_logs_source():
    qt = ep(2026, 11, 30, 12, 59, HKT)
    res = iq.run(["Hang Seng"], ["yahoo", "cnbc", "google"], now=NOW, fetch=fake({
        "yahoo": iq.SourceError("yahoo: HTTP 429"),
        "cnbc": (25855.2, 25650.5, qt, HKT),
        "google": (25856.0, 25650.5, qt, HKT)}))
    q = res["quotes"]["Hang Seng"]
    assert q["source"] == "cnbc" and q["verified_by"]["source"] == "google"
    assert q["pct_1dp"] == 0.8 and q["traded_today"] and not res["missing"] and not res["warnings"]
    assert [(l["source"], l["ok"]) for l in res["log"]] == [("yahoo", False), ("cnbc", True)]
    assert res["moves"]["asia"]["Hang Seng"] == [25855.2, 25650.5]


def test_all_sources_down_is_missing_not_a_number():
    e = iq.SourceError("down")
    res = iq.run(["CSI 300"], list(iq.SOURCES), now=NOW,
                 fetch=fake({"yahoo": e, "cnbc": e, "google": RuntimeError("parser"), "eastmoney": e}))
    assert res["missing"] == ["CSI 300"] and res["quotes"] == {} and len(res["log"]) == 3


def test_stale_quote_moves_to_next_source_and_prior_close_mismatch_is_flagged():
    old = ep(2026, 11, 20, 15, 0, HKT)
    qt = ep(2026, 11, 30, 12, 59, HKT)
    res = iq.run(["Nikkei 225"], ["yahoo", "cnbc", "google"], now=NOW, fetch=fake({
        "yahoo": (50000.0, 49000.0, old, 9 * 3600),
        "cnbc": (50850.0, 50000.0, qt, 9 * 3600),
        "google": (50850.0, 49900.0, qt, 9 * 3600)}))
    assert res["quotes"]["Nikkei 225"]["source"] == "cnbc"
    assert "days old" in res["log"][0]["error"]
    assert any("prior close" in w for w in res["warnings"])


def test_us_moves_shape_and_holiday_flag():
    et = -5 * 3600
    qt = ep(2026, 11, 27, 13, 0, et)     # Friday half day close, read on Monday
    res = iq.run(["S&P 500", "Hang Seng"], ["yahoo"], now=NOW, fetch=fake({
        "yahoo": (6850.0, 6800.0, qt, et)}))
    assert res["moves"]["us"]["S&P 500"] == [50.0, 6850.0]
    assert any("Hang Seng: last trade is from 2026-11-27" in w for w in res["warnings"])
    assert not any(w.startswith("S&P 500") for w in res["warnings"])


def test_half_up_rounding():
    assert iq.r1(0.05) == 0.1 and iq.r1(0.849999) == 0.8 and iq.r1(-0.25) == -0.3


def test_eastmoney_parser_scales_by_f59():
    t = json.dumps({"rc": 0, "data": {"f43": 409818, "f59": 2, "f60": 406306, "f86": 1796009424}})
    assert iq.parse_eastmoney(t, 8) == (4098.18, 4063.06, 1796009424, HKT)


def test_csi300_skips_cnbc_and_has_three_sources():
    spec = iq.INDICES["CSI 300"]
    assert [s for s in iq.SOURCES if spec.get(s)] == ["yahoo", "google", "eastmoney"]
    assert all(len([s for s in iq.SOURCES if v.get(s)]) >= 3 for v in iq.INDICES.values())
    qt = ep(2026, 11, 30, 12, 0, HKT)
    calls = []
    def f(src, r):
        def g(sym, utc):
            calls.append(src)
            if isinstance(r, Exception):
                raise r
            return r
        return g
    e = iq.SourceError("down")
    res = iq.run(["CSI 300"], list(iq.SOURCES), now=NOW, fetch={
        "yahoo": f("yahoo", e), "cnbc": f("cnbc", e), "google": f("google", e),
        "eastmoney": f("eastmoney", (4098.18, 4063.06, qt, HKT))})
    assert "cnbc" not in calls and res["quotes"]["CSI 300"]["source"] == "eastmoney"


def test_cnbc_prior_close_from_change_after_rollover():
    # 30 Nov 2026 10:20 PKT: CNBC had rolled previous_day_closing to Friday's close
    t = json.dumps({"FormattedQuoteResult": {"FormattedQuote": [{"symbol": ".DJI", "code": 0,
        "last": "50,774.94", "previous_day_closing": "50,774.94", "change": "+591.99",
        "last_time": "2026-11-27"}]}})
    assert iq.parse_cnbc(t, -5)[:2] == (50774.94, 50182.95)
