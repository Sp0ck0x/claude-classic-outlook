import pytest

from outlook_mcp.config import load_settings
from outlook_mcp.languages import LANGUAGES, keywords_for, parse_languages
from outlook_mcp.text import clean_body


def test_every_language_pack_is_complete():
    for code, lang in LANGUAGES.items():
        assert lang.name and lang.keywords and lang.reply_markers and lang.from_labels and lang.header_labels, code


def test_parse_languages():
    assert parse_languages("en, LV ,xx") == (["en", "lv"], ["xx"])
    assert parse_languages(["lv", "lv"]) == (["lv"], [])


def test_default_is_english_and_latvian():
    s = load_settings()
    assert s.languages == ["en", "lv"] and "order" in s.keywords and "pasūt" in s.keywords


@pytest.mark.parametrize("value, has_en, has_lv", [("en", True, False), ("lv", False, True), ("en,lv", True, True)])
def test_choose_languages(monkeypatch, value, has_en, has_lv):
    monkeypatch.setenv("OUTLOOK_MCP_LANGUAGES", value)
    kw = load_settings().keywords
    assert ("order" in kw) is has_en and ("pasūt" in kw) is has_lv


def test_unknown_language_is_reported_and_defaults_kept(monkeypatch):
    monkeypatch.setenv("OUTLOOK_MCP_LANGUAGES", "xx")
    s = load_settings()
    assert s.languages == ["en", "lv"] and s.unknown_languages == ["xx"]
    assert s.keywords == keywords_for(["en", "lv"])


@pytest.mark.parametrize("body", [
    "Thanks!\nFrom: Anna <a@x.example>\nSent: Monday\nold",
    "Paldies!\nNo: Anna <a@x.example>\nNosūtīts: pirmdiena\nold",
    "Thanks!\n-----Original Message-----\nold",
    "Paldies!\n-----Sākotnējais ziņojums-----\nold",
])
def test_quoted_history_is_cut_in_every_language(body):
    text, removed = clean_body(body)
    assert removed and "old" not in text
