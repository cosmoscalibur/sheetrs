#!/usr/bin/env python3
"""Writes `crates/sheetrs-formula/src/collation_data.rs` from the JSON that `observe_collation.py` wrote.

`gen_collation_data.py <collation.json> <output.rs>`: the root order (the characters with their weights, the ones
that are sorted as others, the pairs of letter and mark that are one character), the order of each locale as what it
changes of the root, and the order that each locale of the observation follows.
"""

import json
import sys

COMMON = 1024


def number(value):
    """A number as Rust writes it when it is long, with a `_` between each three digits."""
    return f"{value:,}".replace(",", "_")


def rust_char(c):
    if c in ("\\", "'"):
        return "'\\" + c + "'"
    return "'" + c + "'" if c.isascii() and c.isprintable() else f"'\\u{{{ord(c):x}}}'"


def rust_str(text):
    return (
        '"'
        + "".join(
            c if c.isascii() and c.isprintable() and c not in '"\\' else f"\\u{{{ord(c):x}}}" for c in text
        )
        + '"'
    )


def entries(rows):
    return [
        f"    ({rust_char(item)}, {number(p)}, {number(s)}, {t})," for item, p, s, t in sorted(rows)
    ]


def expansions(table):
    return [
        f"    ({rust_char(c)}, {rust_str(parts)}, {second}, {third}),"
        for c, (parts, second, third) in sorted(table.items())
    ]


def main():
    source, output = sys.argv[1:3]
    data = json.load(open(source, encoding="utf-8"))
    weights = {item: (p, s, t) for item, p, s, t in data["root"]}
    lines = [
        "//! The order of texts, written by `gen_collation_data.py`; do not edit by hand.",
        "",
        "/// The second level of a letter with no mark.",
        f"pub(crate) const COMMON: u32 = {number(COMMON)};",
        "",
        "/// A character with its first level, its second level and its third level.",
        "pub(crate) type Entry = (char, u32, u32, u8);",
        "",
        "/// What a locale changes of the root order.",
        "pub(crate) struct Order {",
        "    /// The characters whose weights are not the root's, by character.",
        "    pub(crate) patch: &'static [Entry],",
        "    /// The letters that are one letter of their own, with their weights.",
        "    pub(crate) contractions: &'static [(&'static str, u32, u32, u8)],",
        "    /// The characters that this locale sorts as others and the root does not.",
        "    pub(crate) expansions: &'static [(char, &'static str, u8, u8)],",
        "    /// The first level of the ideographs, which are ordered by code point; 0 when they follow every letter.",
        "    pub(crate) ideographs: u32,",
        "    /// Whether the second level is read from the end of the text.",
        "    pub(crate) backward: bool,",
        "    /// Whether ASCII texts order as the table of ASCII says.",
        "    pub(crate) ascii: bool,",
        "}",
        "",
        "/// The characters of the root order, by character.",
        "#[rustfmt::skip]",
        "pub(crate) static ROOT: &[Entry] = &[",
        *entries(data["root"]),
        "];",
        "",
        "/// The characters that the root order sorts as the characters they are written with: the parts and the",
        "/// second and third levels that tell the character from them.",
        "#[rustfmt::skip]",
        "pub(crate) static EXPANSIONS: &[(char, &str, u8, u8)] = &[",
        *expansions(data["expansions"]),
        "];",
        "",
        "/// The pairs of a character and a mark that are written as one character, with that character.",
        "#[rustfmt::skip]",
        "pub(crate) static COMPOSITIONS: &[(char, char, char)] = &[",
        *[
            f"    ({rust_char(a)}, {rust_char(b)}, {rust_char(c)}),"
            for a, b, c in data["compositions"]
        ],
        "];",
        "",
        "/// The weights of the ASCII characters (the first and third levels), as the root order has them.",
        "#[rustfmt::skip]",
        "pub(crate) static ASCII: [(u32, u8); 128] = [",
    ]
    for code in range(128):
        p, s, t = weights.get(chr(code), (0x4000_0000 + code, COMMON, 0))
        assert s == COMMON, code
        lines.append(f"    ({number(p)}, {t}),")
    lines += ["];", ""]
    orders = data["orders"]
    # The order of the root is the first.
    root_tag = data.get("root_tag", "en-US")
    orders.sort(key=lambda order: root_tag not in order["tags"])
    for index, order in enumerate(orders):
        name = f"ORDER_{index}"
        lines += [
            "#[rustfmt::skip]",
            f"static {name}_PATCH: &[Entry] = &[",
            *entries(order["patch"]),
            "];",
            "#[rustfmt::skip]",
            f"static {name}_CONTRACTIONS: &[(&str, u32, u32, u8)] = &[",
            *[
                f"    ({rust_str(item)}, {number(p)}, {number(s)}, {t}),"
                for item, p, s, t in order["contractions"]
            ],
            "];",
            "#[rustfmt::skip]",
            f"static {name}_EXPANSIONS: &[(char, &str, u8, u8)] = &[",
            *expansions(order["expansions"]),
            "];",
            "",
        ]
    lines += [
        "/// The orders that the locales follow.",
        "#[rustfmt::skip]",
        "pub(crate) static ORDERS: &[Order] = &[",
    ]
    for index, order in enumerate(orders):
        name = f"ORDER_{index}"
        ascii_plain = not order["contractions"] and not any(
            ord(item) < 128 for item, *_ in order["patch"]
        )
        lines += [
            "    Order {",
            f"        patch: {name}_PATCH,",
            f"        contractions: {name}_CONTRACTIONS,",
            f"        expansions: {name}_EXPANSIONS,",
            f"        ideographs: {number(order['ideographs'])},",
            f"        backward: {'true' if order['backward'] else 'false'},",
            f"        ascii: {'true' if ascii_plain else 'false'},",
            "    },",
        ]
    lines += [
        "];",
        "",
        "/// The order that each locale follows, as its language, its country and the index in `ORDERS`.",
        "#[rustfmt::skip]",
        "pub(crate) static ORDER_OF: &[(&str, &str, usize)] = &[",
    ]
    placed = []
    for index, order in enumerate(orders):
        for tag in order["tags"]:
            language, _, country = tag.partition("-")
            placed.append((language, country, index))
    lines += [
        f"    ({rust_str(language)}, {rust_str(country)}, {index}),"
        for language, country, index in sorted(placed)
    ]
    lines += ["];", ""]
    open(output, "w", encoding="utf-8").write("\n".join(lines))


if __name__ == "__main__":
    main()
