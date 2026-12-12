#!/usr/bin/env python3
"""Writes `crates/sheetrs-formula/src/collation_data.rs` from the JSON that `observe_collation.py` wrote
(`crates/sheetrs-testkit/data/collation.json`).

`gen_collation_data.py <collation.json> <ideographs.json> <output.rs>`: the sequence of the root order, the characters
that it sorts as others, the pairs of letter and mark that are one character, the combining class of the marks, for
each order that the locales follow the edits that make its sequence from the root's and whether it reads a text as its
canonical decomposition, and the order of the ideographs that each locale follows. The engine numbers a sequence when
a locale uses it (`collation.rs`); the weights of the ASCII characters are written here for the texts that need no
table. Nothing is read from the `unicodedata` of Python: what it gave is in the JSON.
"""

import json
import sys

SPACING = 1 << 16
SPACING_S = 1024
COMMON = SPACING_S
RELATIONS = {"<": 0, "i": 1, "s": 2, "t": 3, "=": 4}
# The first of the codes that name a contraction of the order instead of a character.
CONTRACTION_BASE = 0x10_0000
COPY = 1 << 24
RELATION_SHIFT = 21
IDEOGRAPHS = ""


def number(sequence, empty):
    """The weights of a sequence, as `collation.rs` gives them: the nth class of first level is `n * SPACING`, the
    nth second level inside it `(n + 1) * SPACING_S` (the second level of a character with no first level goes after
    the one of every letter) and the third level counts the changes of case."""
    out = {}
    level = group = tertiary = 0
    marks = False
    for item, relation in sequence:
        if relation in "<i":
            marks = relation == "i"
            level += not marks
            group = tertiary = 0
        elif relation == "s":
            group += 1
            tertiary = 0
        elif relation == "t":
            tertiary += 1
        out[item] = (
            0 if marks else level * SPACING,
            (group + 1 + marks) * SPACING_S,
            tertiary,
        )
    out.update({item: (0, 0, 0) for item in empty})
    return out


def decoded(root, edits):
    out = []
    for edit in edits:
        if edit[0] == "c":
            _, start, length, relation = edit
            out.append((root[start][0], relation))
            out += root[start + 1 : start + length]
        else:
            out.append((edit[1], edit[2]))
    return out


def classes(weights):
    """The characters that share a first level with each character that has one."""
    by_level = {}
    for item, (level, _, _) in weights.items():
        if level:
            by_level.setdefault(level, set()).add(item)
    return {item: frozenset(group) for group in by_level.values() for item in group}


def decomposer(compositions):
    """The function that writes a text with each character that a letter and a mark make as the two, as many times as
    it takes: the decomposition of the characters of the JSON."""
    parts = {joined: pair for pair, joined in compositions}

    def decompose(text):
        return "".join(
            decompose("".join(parts[c])) if c in parts else c for c in text
        )

    return decompose


def own_expansions(order, root_expansions, weights, root_classes, decompose):
    """The expansions of an order: its own, and those of the root whose parts include a letter that the order has
    put in a first level of its own. The root sorts `Ǆ` by `D`, `Z` and a mark, so a locale that tailors `Ž` (Czech)
    sorts it by the letters it has not tailored: its parts are written with the mark apart from the letter."""
    own = classes(weights)

    def tailored(letter):
        """Whether the root takes the letter as its base letter with a mark and the locale does not."""
        base = decompose(letter)[0]
        return (
            len(letter) == 1
            and base != letter
            and root_classes.get(letter) == root_classes.get(base)
            and own.get(letter) != own.get(base)
        )

    found = {c: tuple(v) for c, v in order["expansions"].items()}
    for c, (parts, second, third) in root_expansions.items():
        spelled = decompose(parts)
        if c not in found and spelled != parts and any(tailored(p) for p in parts):
            found[c] = (spelled, second, third)
    return found


def hexadecimal(value):
    """A number as Rust writes it in hexadecimal when it is long, with a `_` between each four digits."""
    digits = f"{value:X}"
    if len(digits) <= 4:
        return "0x" + digits
    digits = digits.zfill(-(-len(digits) // 4) * 4)
    return "0x" + "_".join(digits[at : at + 4] for at in range(0, len(digits), 4))


class Pool:
    """The texts of the parts of the expansions, each once, one after the other."""

    def __init__(self):
        self.text = ""

    def put(self, parts):
        at = self.text.find(parts)
        if at < 0:
            at = len(self.text.encode("utf-8"))
            self.text += parts
        else:
            at = len(self.text[:at].encode("utf-8"))
        assert at < 1 << 16 and len(parts.encode("utf-8")) < 256, parts
        return at


def expansion_entries(table, pool):
    """The lines of a table of expansions: the character, where its parts are in the pool and how long they are, and
    the second and third levels that tell it from them."""
    return [
        f"    ({hexadecimal(ord(c))}, {pool.put(parts)}, {len(parts.encode('utf-8'))}, {second}, {third}),"
        for c, (parts, second, third) in sorted(table.items())
    ]


def number_text(value):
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
            c
            if c.isascii() and c.isprintable() and c not in '"\\'
            else f"\\u{{{ord(c):x}}}"
            for c in text
        )
        + '"'
    )


def lines_of(values, per_line=12):
    """The values of an array, in lines."""
    return [
        "    " + ", ".join(values[start : start + per_line]) + ","
        for start in range(0, len(values), per_line)
    ]


def code(item, contractions):
    """What names an item in the tables: a character of the Basic Multilingual Plane, or a contraction."""
    if len(item) == 1:
        assert ord(item) < 0x10000, item
        return ord(item)
    assert all(ord(c) < 0x10000 for c in item), item
    return CONTRACTION_BASE + contractions.index(item)


def code_word(value, relation):
    return value | RELATIONS[relation] << RELATION_SHIFT


def encoded(edits, contractions):
    """The edits as words of 32 bits: an item of its own is its code and its relation, a copy is a word with the
    length and the relation of its first item and the word with where it starts."""
    out = []
    for edit in edits:
        if edit[0] == "c":
            _, start, length, relation = edit
            out += [COPY | RELATIONS[relation] << RELATION_SHIFT | length, start]
        else:
            _, item, relation = edit
            out.append(code_word(code(item, contractions), relation))
    return out


def is_plain_ascii(sequence, root_weights, weights, contractions, expansions):
    """Whether the texts of ASCII order in this locale as they do in the root: no contraction, no ASCII character of
    its own among the expansions, and the same order, with the same ties and the same characters that count at no
    level, among the ASCII characters."""
    if contractions or any(ord(c) < 128 for c in expansions):
        return False
    ascii_items = [chr(code) for code in range(128) if chr(code) in root_weights]
    if any(c not in weights for c in ascii_items):
        return False

    def ranks(table):
        keys = sorted({table[c] for c in ascii_items})
        return [keys.index(table[c]) for c in ascii_items], [
            table[c] == (0, 0, 0) for c in ascii_items
        ]

    return ranks(root_weights) == ranks(weights)


def split_runs(runs):
    """The runs with none longer than a byte holds."""
    out = []
    for start, length in runs:
        while length > 255:
            out.append((start, 255))
            start, length = start + 255, length - 255
        out.append((start, length))
    return out


def ideograph_lines(data):
    """The orders of the ideographs: the root's as runs of their numbers, and each locale's as runs of the places that
    the root gives them."""
    runs = split_runs(data["root_runs"])
    lines = [
        "/// The ranges of the ideographs, which are numbered from 0 in that order.",
        "pub(crate) const IDEOGRAPH_RANGES: [(u32, u32); {}] = [{}];".format(
            len(data["ranges"]), ", ".join(f"(0x{low:X}, 0x{high:X})" for low, high in data["ranges"])
        ),
        "",
        "/// The runs of consecutive numbers that make an order of the ideographs, and the places of the order where an",
        "/// ideograph is not told apart from the one before it.",
        "pub(crate) struct IdeographOrder {",
        "    pub(crate) starts: &'static [u16],",
        "    pub(crate) lengths: &'static [u8],",
        "    pub(crate) ties: &'static [u16],",
        "    /// Whether the syllables of Hangul are among the ideographs, numbered after them.",
        "    pub(crate) syllables: bool,",
        "}",
        "",
        "/// The order of the ideographs in the root, as the numbers of the ideographs in order.",
        "#[rustfmt::skip]",
        f"pub(crate) static IDEOGRAPH_NUMBERS_STARTS: [u16; {len(runs)}] = [",
        *lines_of([str(start) for start, _ in runs], 16),
        "];",
        "#[rustfmt::skip]",
        f"pub(crate) static IDEOGRAPH_NUMBERS_LENGTHS: [u8; {len(runs)}] = [",
        *lines_of([str(length) for _, length in runs], 32),
        "];",
        "",
    ]
    for at, order in enumerate(data["orders"]):
        runs = split_runs(order["runs"])
        assert all(start < 1 << 16 for start, _ in runs) and all(tie < 1 << 16 for tie in order["ties"])
        lines += [
            "#[rustfmt::skip]",
            f"static IDEOGRAPHS_{at}_STARTS: [u16; {len(runs)}] = [",
            *lines_of([str(start) for start, _ in runs], 16),
            "];",
            "#[rustfmt::skip]",
            f"static IDEOGRAPHS_{at}_LENGTHS: [u8; {len(runs)}] = [",
            *lines_of([str(length) for _, length in runs], 32),
            "];",
            "#[rustfmt::skip]",
            f"static IDEOGRAPHS_{at}_TIES: [u16; {len(order['ties'])}] = [",
            *lines_of([str(tie) for tie in order["ties"]], 16),
            "];",
        ]
    lines += [
        "",
        "/// The orders of the ideographs that the locales follow: the root's, as places, first.",
        "pub(crate) static IDEOGRAPH_ORDERS: [IdeographOrder; {}] = [".format(len(data["orders"])),
    ]
    for at in range(len(data["orders"])):
        lines += [
            "    IdeographOrder {",
            f"        starts: &IDEOGRAPHS_{at}_STARTS,",
            f"        lengths: &IDEOGRAPHS_{at}_LENGTHS,",
            f"        ties: &IDEOGRAPHS_{at}_TIES,",
            f"        syllables: {'true' if data['orders'][at].get('syllables') else 'false'},",
            "    },",
        ]
    lines += ["];", ""]
    return lines


def main():
    source, ideographs_source, output = sys.argv[1:4]
    data = json.load(open(source, encoding="utf-8"))
    ideographs = json.load(open(ideographs_source, encoding="utf-8"))
    root = [(item, relation) for item, relation in data["root"]]
    root_weights = number(root, data["root_empty"])
    root_classes = classes(root_weights)
    compositions = sorted({(a, b): c for a, b, c in data["compositions"]}.items())
    assert len(compositions) == len(data["compositions"])
    decompose = decomposer(compositions)
    expansions = sorted(data["expansions"].items())
    pool = Pool()
    root_tag = data.get("root_tag", "en-US")
    orders = sorted(data["orders"], key=lambda order: root_tag not in order["tags"])
    assert root_tag in orders[0]["tags"]
    ideograph_of = {
        tag: at for at, order in enumerate(ideographs["orders"]) for tag in order["tags"]
    }
    # An order of texts is used with the order of ideographs of each locale that follows it.
    entries = []
    for at, order in enumerate(orders):
        groups = {}
        for tag in order["tags"]:
            groups.setdefault(ideograph_of[tag], []).append(tag)
        for ideograph, tags in sorted(
            groups.items(), key=lambda group: root_tag not in group[1]
        ):
            entries.append((at, ideograph, tags))
    assert root_tag in entries[0][2]

    lines = [
        "//! The order of texts, written by `gen_collation_data.py` from `crates/sheetrs-testkit/data/collation.json`;",
        "//! do not edit by hand.",
        "",
        "use std::sync::OnceLock;",
        "",
        "use crate::collation::Compiled;",
        "",
        "/// The distance between two first levels, and between two second levels.",
        f"pub(crate) const SPACING: u32 = {number_text(SPACING)};",
        f"pub(crate) const SPACING_S: u32 = {number_text(SPACING_S)};",
        "",
        "/// The second level of a letter with no mark.",
        f"pub(crate) const COMMON: u32 = {number_text(COMMON)};",
        "",
        "/// The item of the ideographs, which is where they sort among the letters.",
        f"pub(crate) const IDEOGRAPHS: u32 = 0x{ord(IDEOGRAPHS):X};",
        "",
        "/// The first of the codes that name a contraction of an order instead of a character.",
        f"pub(crate) const CONTRACTION_BASE: u32 = {hexadecimal(CONTRACTION_BASE)};",
        "",
        "/// The word of an edit that copies a run of the root: its length and the relation of its first item, and in the",
        "/// next word where it starts.",
        f"pub(crate) const COPY: u32 = {hexadecimal(COPY)};",
        "",
        "/// Where the relation of an item is in the word that has it.",
        f"pub(crate) const RELATION_SHIFT: u32 = {RELATION_SHIFT};",
        "",
        "/// A character that is sorted as others: where the text of its parts is in `EXPANSION_PARTS`, how many bytes",
        "/// long it is, and the second and third levels that tell the character from them.",
        "pub(crate) type Expansion = (u16, u16, u8, u8, u8);",
        "",
        "/// How an order reads the marks of a letter.",
        "#[derive(Clone, Copy, PartialEq, Eq)]",
        "pub(crate) enum Marks {",
        "    /// As written: two marks in the other order are another text.",
        "    AsWritten,",
        "    /// As the letter and the marks of its canonical decomposition, in the order of the classes of the marks.",
        "    Decomposed,",
        "}",
        "",
        "/// What an order is made of (see `observe_collation.py`).",
        "pub(crate) struct Order {",
        "    /// The edits that make its sequence from the root's.",
        "    pub(crate) edits: &'static [u32],",
        "    /// The characters that count at no level.",
        "    pub(crate) empty: &'static [u16],",
        "    /// The letters that are one letter of their own.",
        "    pub(crate) contractions: &'static [&'static str],",
        "    /// The pairs of marks in which the first counts at no level when the second follows it.",
        "    pub(crate) absorbed: &'static [(u16, u16)],",
        "    /// The characters that are a letter and a mark with the first level of the letter and a second level of their",
        "    /// own, after the second level of the letter with any mark.",
        "    pub(crate) tailored: &'static [u16],",
        "    /// The pairs of a letter of its own that is a letter and a mark and a mark written after it, which is read",
        "    /// before the mark of the letter.",
        "    pub(crate) promoted: &'static [(u16, u16)],",
        "    /// The pairs of a mark that is two marks and the letter after which it is not read as those marks.",
        "    pub(crate) unsplit: &'static [(u16, u16)],",
        "    /// The characters that this locale sorts as others and the root does not.",
        "    pub(crate) expansions: &'static [Expansion],",
        "    /// Whether the second level is read from the end of the text.",
        "    pub(crate) backward: bool,",
        "    /// Whether a capital letter sorts before its lower case letter, which reverses the third level of the",
        "    /// letters that are weighed by the case of what they are written with.",
        "    pub(crate) upper_first: bool,",
        "    /// How the order reads the marks of a letter.",
        "    pub(crate) marks: Marks,",
        "    /// Whether ASCII texts order as the table of ASCII says.",
        "    pub(crate) ascii: bool,",
        "    /// The order of the ideographs, in `IDEOGRAPH_ORDERS`.",
        "    pub(crate) ideographs: usize,",
        "    /// The weights, made when the order is first used.",
        "    pub(crate) compiled: OnceLock<Compiled>,",
        "}",
        "",
        "/// The characters of the root order, in order, and the relation of each to the one before it.",
        "#[rustfmt::skip]",
        f"pub(crate) static ROOT_ITEMS: [u16; {len(root)}] = [",
        *lines_of([f"0x{ord(item):X}" for item, _ in root]),
        "];",
        "#[rustfmt::skip]",
        f"pub(crate) static ROOT_RELATIONS: [u8; {len(root)}] = [",
        *lines_of([str(RELATIONS[relation]) for _, relation in root], 40),
        "];",
        "",
        "/// The characters of the root that count at no level.",
        "#[rustfmt::skip]",
        "pub(crate) static ROOT_EMPTY: &[u16] = &[",
        *lines_of([f"0x{ord(c):X}" for c in data["root_empty"]]),
        "];",
        "",
        "/// The characters that the root order sorts as the characters they are written with: the parts and the",
        "/// second and third levels that tell the character from them.",
        "#[rustfmt::skip]",
        "pub(crate) static EXPANSIONS: &[Expansion] = &[",
        *expansion_entries(dict(expansions), pool),
        "];",
        "",
        "/// The pairs of a character and a mark that are written as one character, with that character.",
        "#[rustfmt::skip]",
        "pub(crate) static COMPOSITIONS: &[(u16, u16, u16)] = &[",
        *[
            f"    (0x{ord(a):X}, 0x{ord(b):X}, 0x{ord(c):X}),"
            for (a, b), c in compositions
        ],
        "];",
        "",
        "/// The characters that decompose to others without being a letter and a mark that compose to them: the first and",
        "/// the second of the characters they decompose to (0 when it is one).",
        "#[rustfmt::skip]",
        "pub(crate) static CANONICAL: &[(u16, u16, u16)] = &[",
        *[
            f"    (0x{ord(c):X}, 0x{ord(first):X}, 0x{ord(second) if second else 0:X}),"
            for c, first, second in sorted(data["canonical"])
        ],
        "];",
        "",
        "/// The marks that have a combining class, as the first and the last character of a run of marks that have the",
        "/// same class, and the class.",
        "pub(crate) static COMBINING: &[(u16, u16, u8)] = &[",
        *[f"    (0x{first:X}, 0x{last:X}, {kind})," for first, last, kind in data["combining"]],
        "];",
        "",
        "/// The weights of the ASCII characters (the first and third levels), as the root order has them.",
        "#[rustfmt::skip]",
        "pub(crate) static ASCII: [(u32, u8); 128] = [",
    ]
    for value in range(128):
        p, s, t = root_weights.get(chr(value), (0x4000_0000 + value, COMMON, 0))
        assert s == COMMON, value
        lines.append(f"    ({number_text(p)}, {t}),")
    lines += ["];", ""]
    lines += ideograph_lines(ideographs)

    placed = []
    for index, order in enumerate(orders):
        sequence = decoded(root, order["edits"])
        contractions = sorted({item for item, _ in sequence if len(item) > 1})
        weights = number(sequence, order["empty"])
        words = encoded(order["edits"], contractions)
        plain = is_plain_ascii(
            sequence, root_weights, weights, contractions, order["expansions"]
        )
        name = f"ORDER_{index}"
        lines += [
            "#[rustfmt::skip]",
            f"static {name}_EDITS: [u32; {len(words)}] = [",
            *lines_of([hexadecimal(w) for w in words], 8),
            "];",
        ]
        own_empty = order["empty"] != data["root_empty"]
        if own_empty:
            lines += [
                "#[rustfmt::skip]",
                f"static {name}_EMPTY: [u16; {len(order['empty'])}] = [",
                *lines_of([f"0x{ord(c):X}" for c in order["empty"]]),
                "];",
            ]
        order["expansions"] = own_expansions(
            order, data["expansions"], weights, root_classes, decompose
        )
        if order["expansions"]:
            lines += [
                "#[rustfmt::skip]",
                f"static {name}_EXPANSIONS: [Expansion; {len(order['expansions'])}] = [",
                *expansion_entries(order["expansions"], pool),
                "];",
            ]
        if order["absorbed"]:
            lines += [
                f"static {name}_ABSORBED: [(u16, u16); {len(order['absorbed'])}] = [",
                *[f"    (0x{ord(a):X}, 0x{ord(b):X})," for a, b in order["absorbed"]],
                "];",
            ]
        if order["tailored"]:
            lines += [
                f"static {name}_TAILORED: [u16; {len(order['tailored'])}] = [",
                "    " + ", ".join(f"0x{ord(c):X}" for c in order["tailored"]) + ",",
                "];",
            ]
        if order["promoted"]:
            lines += [
                f"static {name}_PROMOTED: [(u16, u16); {len(order['promoted'])}] = [",
                *[f"    (0x{ord(a):X}, 0x{ord(b):X})," for a, b in sorted(order["promoted"])],
                "];",
            ]
        if order["unsplit"]:
            lines += [
                f"static {name}_UNSPLIT: [(u16, u16); {len(order['unsplit'])}] = [",
                *[f"    (0x{ord(a):X}, 0x{ord(b):X})," for a, b in sorted(order["unsplit"])],
                "];",
            ]
        lines.append(
            "static {}_CONTRACTIONS: [&str; {}] = [{}];".format(
                name, len(contractions), ", ".join(rust_str(c) for c in contractions)
            )
        )
        lines.append("")
        order["name"], order["plain"], order["own_empty"] = name, plain, own_empty
        items = [item for item, _ in sequence]
        order["upper_first"] = items.index("A") < items.index("a")

    lines += [
        "/// The orders that the locales follow.",
        "#[rustfmt::skip]",
        f"pub(crate) static ORDERS: [Order; {len(entries)}] = [",
    ]
    placed = []
    for index, (at, ideograph, tags) in enumerate(entries):
        order = orders[at]
        name = order["name"]
        lines += [
            "    Order {",
            f"        edits: &{name}_EDITS,",
            f"        empty: &{name}_EMPTY,"
            if order["own_empty"]
            else "        empty: ROOT_EMPTY,",
            f"        contractions: &{name}_CONTRACTIONS,",
            f"        absorbed: &{name}_ABSORBED," if order["absorbed"] else "        absorbed: &[],",
            f"        tailored: &{name}_TAILORED," if order["tailored"] else "        tailored: &[],",
            f"        promoted: &{name}_PROMOTED," if order["promoted"] else "        promoted: &[],",
            f"        unsplit: &{name}_UNSPLIT," if order["unsplit"] else "        unsplit: &[],",
            f"        expansions: &{name}_EXPANSIONS,"
            if order["expansions"]
            else "        expansions: &[],",
            f"        backward: {'true' if order['backward'] else 'false'},",
            f"        upper_first: {'true' if order['upper_first'] else 'false'},",
            f"        marks: Marks::{'Decomposed' if order['normalization'] else 'AsWritten'},",
            f"        ascii: {'true' if order['plain'] else 'false'},",
            f"        ideographs: {ideograph},",
            "        compiled: OnceLock::new(),",
            "    },",
        ]
        for tag in tags:
            language, _, country = tag.partition("-")
            placed.append((language, country, index))
    lines += [
        "];",
        "",
        "/// The order that each locale follows, as its language, its country and the index in `ORDERS`.",
        "#[rustfmt::skip]",
        "pub(crate) static ORDER_OF: &[(&str, &str, usize)] = &[",
    ]
    lines += [
        f"    ({rust_str(language)}, {rust_str(country)}, {index}),"
        for language, country, index in sorted(placed)
    ]
    lines += ["];", ""]
    lines += [
        "/// The texts that the expansions are written with, one after the other.",
        f"pub(crate) static EXPANSION_PARTS: &str = {rust_str(pool.text)};",
        "",
    ]
    open(output, "w", encoding="utf-8").write("\n".join(lines))


if __name__ == "__main__":
    main()
