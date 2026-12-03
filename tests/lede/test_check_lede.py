"""Fidelity check for the Reuters clause.  Run: python3 -m pytest tests/lede -q"""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "../../scripts"))
from check_lede import check  # noqa: E402

SRC = ("Dec 2 (Reuters) - Wall Street ended mixed on Wednesday as Nvidia and other AI-related "
       "stocks retreated, while Amgen fueled gains in the healthcare sector.")


def test_trim_only_is_clean():
    r = check("Wall Street ended mixed on Wednesday as Nvidia and other AI-related stocks retreated, "
              "while Amgen fueled gains in the healthcare sector", SRC)
    assert r["ok"] and not r["flags"]


def test_dropped_clause_is_listed_for_review():
    r = check("Wall Street ended mixed on Wednesday as Nvidia and other AI-related stocks retreated", SRC)
    assert r["ok"] and r["review_long_drops"]


def test_added_words_and_numbers_flag():
    r = check("Wall Street ended mixed on Wednesday as Nvidia slumped 3% on chip export fears", SRC)
    assert not r["ok"]
    assert any("words not in" in f for f in r["flags"]) and any("numbers" in f for f in r["flags"])


def test_house_style_asia_opener_is_allowed():
    src = "Asian shares slid on Thursday as tech stocks wobbled and the dollar firmed."
    r = check("Asian stocks fell on Thursday morning as tech stocks wobbled", src)
    assert r["ok"], r["flags"]
