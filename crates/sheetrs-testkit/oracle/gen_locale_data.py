#!/usr/bin/env python3
"""Writes `crates/sheetrs-core/src/locale_data.rs` from the JSON that `dump_locale.py` wrote.

`gen_locale_data.py <locales.json> <output.rs>`: one entry of the table for each locale of the JSON, so
that a locale is added by dumping it and running this again.
"""

import json
import pathlib
import re
import sys
import unicodedata


def rust_string(text):
    """A Rust string. Every non-ASCII character is written as `\\u{..}` when the text is not in the normal form NFC,
    which Rust does not accept as written."""
    plain = unicodedata.normalize("NFC", text) == text
    out = []
    for c in text:
        if c in ('\\', '"'):
            out.append("\\" + c)
        elif c.isascii() or plain:
            out.append(c)
        else:
            out.append(f"\\u{{{ord(c):x}}}")
    return '"' + "".join(out) + '"'


def rust_char(text):
    assert len(text) == 1, text
    return "'" + text.replace("\\", "\\\\").replace("'", "\\'") + "'"


def array(items):
    return "[" + ", ".join(rust_string(item) for item in items) + "]"


def money_template(section, symbol):
    """A section of the currency format of a locale with `#` for the number and `¤` for its symbol, without its
    color, which the locale may name in its language."""
    section = re.sub(r"\[(?!\$)[^\]]*\]", "", section)
    section = re.sub(r"\[\$([^\]]*?)(-[0-9A-F]+)?\]", lambda m: "¤" if m[1] == symbol else m[1], section)
    section = re.sub("#[#0 ,.\u00a0\u066b\u066c'\u2019\u202f]*[0#]", "#", section, count=1)
    return section.replace('"', "").replace("\\", "")


def date_order(patterns):
    # The first pattern that has a day, a month and a year gives the order.
    full = next((p for p in patterns if all(letter in p for letter in "DMY")), patterns[-1])
    letters = "".join(c for c in full if c in "DMY")
    return {"DMY": "DateOrder::DayMonthYear", "MDY": "DateOrder::MonthDayYear", "YMD": "DateOrder::YearMonthDay"}[letters]


def writes_day_first(code):
    # The code of the day follows the language of the locale: `TT` in German, `JJ` in French.
    return re.sub(r"^(\[[^\]]*\])+", "", code)[:1] in "DTJGP"


def edit_dates(language, item):
    # The date of the edit line with a year of four digits, alone and before a time. In English and
    # Spanish it is the short date of the locale (`AA` is the year in Spanish), and a date alone takes
    # the date separator of the locale, which is not that of the short date in `es_CL`. In the other
    # languages, whose short date names its parts in their own letters, it is the first pattern that
    # dates are accepted in.
    if language in ("en", "es"):
        timed = re.sub("Y+|A+", "YYYY", item["standard_formats"]["date_short"])
        return re.sub("[-/.]", lambda _: item["date_separator"], timed), timed
    pattern = next((p for p in item["date_acceptance_patterns"] if "Y" in p), "M/D/Y")
    pattern = pattern.replace("D", "DD").replace("M", "MM").replace("Y", "YYYY")
    return pattern, pattern


def boolean_words(source):
    # The words that the office writes `=TRUE()` and `=FALSE()` with in each language:
    # ../data/boolean_words_observations.tsv is what observe_locales.py gives for
    # ../data/boolean_words_inputs.txt.
    words = {}
    for line in (pathlib.Path(source).parent / "boolean_words.tsv").read_text(encoding="utf-8").splitlines():
        tags, truth, falsehood = line.split("\t")
        for tag in tags.split(","):
            words[tag] = (truth, falsehood)
    return words


def typed_formats(source):
    # The codes that the office gives what is typed, as observe_typed_formats.py writes them.
    rows = (pathlib.Path(source).parent / "typed_formats.tsv").read_text(encoding="utf-8").splitlines()
    # The XLSX export of the office writes the Arabic separators where a code has a point and a
    # comma, which the office itself reads as other numbers.
    separators = [("\\\u066b", "."), ("\\\u066c", ","), ("\u066b", "."), ("\u066c", ",")]
    found = {}
    for tag, *codes in (row.split("\t") for row in rows):
        for written, meant in separators:
            codes = [code.replace(written, meant) for code in codes]
        found[tag] = codes
    return found


def main():
    source, output = sys.argv[1:3]
    words = boolean_words(source)
    typed = typed_formats(source)
    locales = json.load(open(source, encoding="utf-8"))
    lines = [
        "//! The locales that `LibreOffice` was asked about, written by `gen_locale_data.py` from",
        "//! `data/locales.json`; do not edit by hand.",
        "",
        "use crate::locale::{DateOrder, LocaleData};",
        "",
        "pub(crate) static LOCALES: &[LocaleData] = &[",
    ]
    for item in locales:
        language, country = item["tag"].split("-")
        sections = item["standard_formats"]["currency"].split(";")
        money = [money_template(section, item["currency"]["symbol"]) for section in sections[:2]]
        # A format that names another symbol than that of the currency (`es_US`) is one the office leaves aside:
        # it writes the format that it gives a typed amount.
        if "¤" not in money[0]:
            typed_money = typed[item["tag"]][-1].split(";")
            money = [money_template(section, item["currency"]["symbol"]) for section in typed_money[:2]]
        lines += [
            "    LocaleData {",
            f"        language: {rust_string(language)},",
            f"        country: {rust_string(country)},",
            f"        lcid: {'None' if item['lcid'] is None else 'Some(' + hex(item['lcid']) + ')'},",
            f"        grouping: &{item['grouping']},",
            f"        decimal: {rust_char(item['decimal'])},",
            f"        fraction_of_second: {rust_char(item['time_100sec_separator'])},",
            f"        group: {rust_char(item['group'])},",
            f"        list: {rust_char(item['list'])},",
            f"        am: {rust_string(item['am'])},",
            f"        pm: {rust_string(item['pm'])},",
            f"        day_of_week_separator: {rust_string(item['long_date_day_of_week_separator'])},",
            f"        months: {array(item['months_wide'])},",
            f"        months_short: {array(item['months_abbr'])},",
            f"        days: {array(item['days_wide'])},",
            f"        days_short: {array(item['days_abbr'])},",
            f"        currency_symbol: {rust_string(item['currency']['symbol'])},",
            f"        currency_formats: {array(money)},",
            f"        date_order: {date_order(item['date_acceptance_patterns'])},",
            f"        date_patterns: &{array(item['date_acceptance_patterns'])},",
            f"        boolean_words: ({rust_string(words[item['tag']][0])}, {rust_string(words[item['tag']][1])}),",
            f"        typed_formats: {array(typed[item['tag']])},",
            f"        writes_day_first: {str(writes_day_first(item['standard_formats']['date_short'])).lower()},",
            f"        edit_date: {rust_string(edit_dates(language, item)[0])},",
            f"        edit_date_timed: {rust_string(edit_dates(language, item)[1])},",
            f"        twelve_hour_clock: {str('AM/PM' in item['standard_formats']['time']).lower()},",
            "    },",
        ]
    lines += ["];", ""]
    open(output, "w", encoding="utf-8").write("\n".join(lines))


if __name__ == "__main__":
    main()
