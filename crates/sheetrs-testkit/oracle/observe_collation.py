#!/usr/bin/env python3
"""Observes the order in which the office puts texts, for each locale, and writes it as the root order plus the
edits that each locale makes to it.

`observe_collation.py <output.json> <tag>...`: the first tag is the root order. For each tag the collator that Calc
compares with (`com.sun.star.i18n.Collator`, first without regard to case and then with case) sorts the letters,
digits, punctuation, symbols, spaces and marks of the Basic Multilingual Plane (the characters are those that the
office's own ICU gives a category of letter, mark, number, separator, punctuation or symbol; the ideographs, the Hangul
syllables and the private use are left out), together with the pairs and the triples of ASCII letters that the locale
sorts as a letter of its own (`ch`, `dzs`, `aa`). An order is a sequence of items, each with its relation to the one
before: `<` a different first level, `i` the first of the characters that have no first level (the marks), `s` the
same first level and a different second, `t` the same first and second levels and a different case or width, `=`
nothing that tells them apart. The ideographs are one more item (`\ue000`) where they sort among the letters. The
output has the sequence of the root and, for each locale, the edits that make its sequence from the root's: `["c",
start, length, relation]` copies the items of the root from `start` (the first one with `relation` to the item
before and the others with the relations they have in the root) and `["l", item, relation]` is an item of its own.
The output also has the pairs of letter and mark that are one character (`compositions`), the combining class of the
marks (`combining`) and, for each locale, whether it reads two marks written in the other order as the same text
(`normalization`) and, among the marks that make one character with a letter, the pairs in which the first counts at
no level when the second follows it unless the first makes a letter of its own with the letter (`absorbed`), and the
letters that are a letter and a mark with the first level of the letter and a second level of their own (`tailored`:
`ė` in Lithuanian, which sorts after the letter with any other mark) and the letters of their own that, followed by a
mark, are read as the letter with that mark and then their own mark (`promoted`: in Vietnamese `ơ` and a circumflex are
`ô` and a horn) and the letters after which a mark that is two marks is not read as those marks (`unsplit`). The output also has the characters that are
canonically the characters they decompose to without being a letter and a mark that compose to them (`canonical`: a
mark that is another one, as U+0341 is U+0301, and a character that Unicode excludes from composition). The pairs of
letter and mark that are one character (`compositions`) include the letters that the root weighs as a letter and a mark
without Unicode decomposing them (`Ø` is `O` and U+0338). The output is the
input of `gen_collation_data.py`, which numbers the sequences.
"""

import difflib
import functools
import importlib.util
import itertools
import json
import os
import shutil
import sys
import tempfile
import unicodedata
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "observe_locale", Path(__file__).with_name("observe_locale.py")
)
locale_probe = importlib.util.module_from_spec(spec)
spec.loader.exec_module(locale_probe)
oracle = locale_probe.oracle
config = locale_probe.config

import uno

IGNORE_CASE = 1
IDEOGRAPHS = "\ue000"
EXCLUDED = [
    (0x3400, 0x4DBF),
    (0x4E00, 0x9FFF),
    (0xA000, 0xA4CF),
    (0xAC00, 0xD7A3),
    (0xD800, 0xF8FF),
    (0xF900, 0xFAFF),
    (0xFFF0, 0xFFFF),
]
LETTERS = "abcdefghijklmnopqrstuvwxyz"


# The categories of `com.sun.star.i18n.UnicodeType` that the tables hold: the letters, the marks, the numbers, the
# separators, the punctuation and the symbols.
KEPT_TYPES = set(range(1, 15)) | set(range(19, 30))


def characters(context):
    """The characters of the Basic Multilingual Plane that the tables hold, by the categories of the office's ICU."""
    classification = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.i18n.CharacterClassification", context
    )
    out = []
    for code in range(0x20, 0x10000):
        if any(low <= code <= high for low, high in EXCLUDED):
            continue
        if classification.getType(chr(code), 0) in KEPT_TYPES:
            out.append(chr(code))
    return out


class Order:
    """The comparisons of one locale."""

    def __init__(self, context, tag):
        language, _, country = tag.partition("-")
        locale = uno.createUnoStruct("com.sun.star.lang.Locale")
        locale.Language, locale.Country = language, country
        self.insensitive, self.sensitive = (
            context.ServiceManager.createInstanceWithContext(
                "com.sun.star.i18n.Collator", context
            )
            for _ in range(2)
        )
        self.insensitive.loadDefaultCollator(locale, IGNORE_CASE)
        self.sensitive.loadDefaultCollator(locale, 0)

    def ci(self, a, b):
        return self.insensitive.compareString(a, b)

    def cs(self, a, b):
        return self.sensitive.compareString(a, b)

    def compare(self, a, b):
        return self.ci(a, b) or self.cs(a, b)

    def probe_with(self, contractions):
        """Chooses the three letters, in order, that the probes are written with: letters that no contraction of
        the locale holds, so that a probe is never read as a letter of its own."""
        safe = [c for c in "qxjykvwpfbmhgdnrstlczaeiou" if not any(c in s for s in contractions)][:3]
        self.low, self.mid, self.high = sorted(safe, key=functools.cmp_to_key(self.ci))

    def normalizes(self):
        """Whether the order reads a text as its canonical decomposition: two marks written in the other order (an
        acute, of class 230, and a dot below, of class 220) are the same text."""
        x = self.low
        return self.ci(x + "\u0301\u0323", x + "\u0323\u0301") == 0

    def reference_mark(self, chars):
        """The mark that sorts last among those that have no first level: a letter with it is after the letter with
        any other mark, unless the letter has a second level of its own that is after all of them."""
        marks = [c for c in chars if unicodedata.combining(c) and self.ignorable(c)]
        return max(marks, key=functools.cmp_to_key(self.ci))

    def tailored(self, joined, reference):
        """The characters that are a letter and a mark and have the first level of the letter and a second level of
        their own, which is after the second level of the letter with any mark (`ė` in Lithuanian)."""
        found = []
        for (letter, mark), c in joined.items():
            same_first = (
                self.ci(c + self.low, letter + self.high) < 0
                and self.ci(c + self.high, letter + self.low) > 0
            )
            if same_first and mark != reference and self.ci(c, letter + reference) > 0:
                found.append(c)
        return sorted(found)

    def promoted(self, joined, marks):
        """The pairs `[character, mark]` of a letter of its own that is a letter and a mark (`ơ` in Vietnamese) and a mark
        of a higher class than the one it is made of that, written after it, are read before it: `ơ` and a circumflex are
        `ô` and a horn, which is not what the letter and the marks written apart are."""
        found = []
        for (letter, mark), c in joined.items():
            same_first = (
                self.ci(c + self.low, letter + self.high) < 0
                and self.ci(c + self.high, letter + self.low) > 0
            )
            if same_first:
                continue
            for after in marks:
                if unicodedata.combining(after) <= unicodedata.combining(mark):
                    continue
                if (
                    self.ci(c + after, letter + after + mark) == 0
                    and self.ci(c + after, letter + mark + after) != 0
                ):
                    found.append([c, after])
        return found

    def unsplit(self, doubles, letters):
        """The pairs `[mark, letter]` of a mark that is two marks (U+0344 is a diaeresis and an acute) that, written after
        the letter, is not the letter followed by those two marks: after `a` in Swedish it sorts before them, after
        `u` it is the same."""
        return [
            [c, letter]
            for c, first, second in doubles
            for letter in letters
            if self.ci(letter + c, letter + first + second) != 0
        ]

    def absorbed(self, marks, letters, tailored):
        """The pairs of marks `[first, second]` in which the first counts at no level when the second follows it (in
        Lithuanian the dot above before an acute, a grave or a tilde): a letter with both is the letter with the
        second, and the first alone is not nothing. A letter that makes a character of its own with the first mark
        (`ė`, of `tailored`) takes no part: the pairs are those of every other letter, which the letters check."""
        x = self.low

        def at(letter, first, second):
            return (
                self.ci(letter + first + second, letter + second) == 0
                and self.ci(letter + first, letter) != 0
                and self.ci(letter + first, letter + second) != 0
            )

        found = [[first, second] for first in marks for second in marks if at(x, first, second)]
        own = {c for c in tailored}
        latin = [m for m in marks if m < "\u0370"]
        for letter in letters:
            for first, second in itertools.product(latin, repeat=2):
                expected = [first, second] in found and unicodedata.normalize("NFC", letter + first) not in own
                assert at(letter, first, second) == expected, (letter, first, second)
        return found

    def ignorable(self, c):
        """Whether the character has no first level: a letter after it is the same as without it."""
        x, m, y = self.low, self.mid, self.high
        return self.ci(x + c + x, x + m) < 0 and self.ci(x + c + y, x + m) > 0

    def empty(self, c):
        """Whether the character counts at no level (a space where the locale ignores spaces)."""
        return self.ci(self.low + c + self.low, self.low + self.low) == 0

    def contractions(self, written_as, signs=()):
        """The strings of letters that the locale sorts as one letter of its own: the pairs and the triples of
        ASCII letters, the strings that the characters written as others are written with (`dž`, which is one
        letter in Bosnian and two in Croatian) and the pairs of signs that sort as one letter, before or after every
        letter that starts with the first sign (the Tibetan vowel signs U+0F71 and U+0F72, which are U+0F73)."""
        # A letter of another script that sorts after every Latin letter in this locale.
        beyond = next(
            c for c in "я\u05d0\u0e01\u4e00" if all(self.ci(c, letter) > 0 for letter in LETTERS)
        )
        # A unit sorts after its first letter followed by any later letter; two letters that are not one do not.
        found = [a + b for a in LETTERS for b in LETTERS if self.ci(a + b, a + beyond) > 0]
        for pair in list(found):
            found += [pair + z for z in LETTERS if self.ci(pair + z, pair + beyond) > 0]
        found += [
            unit
            for unit in sorted(written_as)
            if unit not in found and self.ci(unit, unit[0] + beyond) > 0
        ]
        # A sign that sorts below the second sign of a pair, and one that sorts after it: a pair of two letters sorts
        # between the pair with the first and each of them, and a unit sorts on one side of both.
        for pair in sorted(signs):
            below = [c for c in "0aя\u05d0\u0e01\u0f40\u4e00" if self.ci(c, pair[1]) < 0]
            if pair in found or not below:
                continue
            sides = [self.ci(pair, pair[0] + c) for c in (below[-1], "\uffff")]
            if sides[0] != 0 and (sides[0] > 0) == (sides[1] > 0):
                found.append(pair)
        # The ways of writing a unit in capitals that are units too (`Aa` and `AA` of the Danish `aa`, not `aA`).
        units = []
        for unit in found:
            for letters in itertools.product(*[sorted({c, c.upper()}) for c in unit]):
                variant = "".join(letters)
                if variant == unit or self.ci(variant, variant[0] + beyond) > 0:
                    units.append(variant)
        return units

    def expansions(self, chars):
        """The characters that the locale sorts as the characters they are written with (`ß` as `ss`, `½` as
        `1⁄2`): their first levels are those of the parts."""
        listed = set(chars)
        candidates = {"ß": "ss", "ẞ": "ss", "æ": "ae", "Æ": "ae", "œ": "oe", "Œ": "oe"}
        for c in chars:
            parts = unicodedata.normalize("NFKC", c)
            if len(parts) >= 2 and all(x in listed and x != c for x in parts):
                candidates.setdefault(c, parts)
        found = {}
        for c, parts in candidates.items():
            same_levels = (
                self.ci(c + self.high, parts + self.low) > 0
                and self.ci(c + self.low, parts + self.high) < 0
            )
            # A character that sorts below the characters it is written with is a character of its own.
            if same_levels and self.ci(c, parts) >= 0 and self.cs(c, parts) >= 0:
                found[c] = (parts, int(self.ci(c, parts) > 0), int(self.cs(c, parts) > 0))
        return found

    def behaves_as(self, root, c, parts):
        """Whether `c`, which the root sorts as `parts`, compares with the strings of ASCII letters that begin as
        `parts` do as it does in the root: a locale whose tailoring leaves the characters written as others as they
        are (`Ǆ` is `DŽ` in Czech, where `ž` has a place of its own) has no place for them."""
        base = "".join(
            x for x in unicodedata.normalize("NFKD", parts).lower() if x.isascii() and x.isalpha()
        )
        probes = [base, base + "a", base + "zzz", base[:-1], base[:-1] + "zzzz", "a", "zzzz"]
        return all(
            (self.ci(c, p) > 0) - (self.ci(c, p) < 0) == (root.ci(c, p) > 0) - (root.ci(c, p) < 0)
            and (self.cs(c, p) > 0) - (self.cs(c, p) < 0) == (root.cs(c, p) > 0) - (root.cs(c, p) < 0)
            for p in probes
        )

    def backward(self):
        """Whether the marks are compared from the end of the text (French of Canada)."""
        return self.ci("cóte", "coté") < 0

    def sequence(self, items, ignorable):
        """The items in order, each with its relation to the one before: `<` a different first level (or the first
        item), `s` the same first level and a different second, `t` the same first and second levels and a different
        case or width, `=` nothing that tells them apart."""
        ordered = sorted(items, key=functools.cmp_to_key(self.compare))
        out = []
        previous = None
        for item in ordered:
            if previous is None:
                relation = "<"
            elif ignorable[previous] != ignorable[item]:
                relation = "<"
            elif ignorable[item]:
                relation = (
                    "s"
                    if self.ci(previous, item) < 0
                    else "t"
                    if self.cs(previous, item) < 0
                    else "="
                )
            elif self.ci(previous + self.high, item + self.low) <= 0:
                relation = "<"
            elif self.ci(previous, item) < 0:
                relation = "s"
            elif self.cs(previous, item) < 0:
                relation = "t"
            else:
                relation = "="
            out.append((item, relation))
            previous = item
        return out


def with_ideographs(order, sequence):
    """The sequence with the item of the ideographs before the first letter that sorts after them, or without it
    when they sort after every letter (the ideographs are ordered by code point among themselves)."""
    han = "\u6f22"
    at = next((i for i, (item, _) in enumerate(sequence) if order.ci(item, han) > 0), None)
    if at is None:
        return sequence
    assert sequence[at][1] in "<i", sequence[at]
    return sequence[:at] + [(IDEOGRAPHS, "<")] + sequence[at:]


def marked(sequence, ignorable):
    """The relations with `i` for the first of a run of characters that have no first level."""
    return [
        (item, "i" if relation == "<" and ignorable.get(item) else relation)
        for item, relation in sequence
    ]


def edits_of(root, sequence):
    """The edits that make `sequence` from `root`, both lists of (item, relation)."""
    root_items = [item for item, _ in root]
    items = [item for item, _ in sequence]
    matcher = difflib.SequenceMatcher(None, root_items, items, autojunk=False)
    edits = []

    def literal(at):
        edits.append(["l", *sequence[at]])

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            # A block of the root, cut where the relation of an item is not the one it has in the root.
            start = 0
            for k in range(i2 - i1 + 1):
                cut = k == i2 - i1 or (k and sequence[j1 + k][1] != root[i1 + k][1])
                if cut:
                    if k - start == 1:
                        literal(j1 + start)
                    elif k > start:
                        edits.append(["c", i1 + start, k - start, sequence[j1 + start][1]])
                    start = k
        elif tag in ("replace", "insert"):
            for at in range(j1, j2):
                literal(at)
    return edits


def decoded(root, edits):
    """The sequence that `edits` make: the inverse of `edits_of`."""
    out = []
    for edit in edits:
        if edit[0] == "c":
            _, start, length, relation = edit
            out.append((root[start][0], relation))
            out += root[start + 1 : start + length]
        else:
            out.append((edit[1], edit[2]))
    return out


def combining(known):
    """The ranges of characters that have a combining class, as `[first, last, class]`: the marks that a canonical
    decomposition puts in order."""
    found = []
    for code in sorted(ord(c) for c in known if unicodedata.combining(c)):
        kind = unicodedata.combining(chr(code))
        if found and found[-1][1] == code - 1 and found[-1][2] == kind:
            found[-1][1] = code
        else:
            found.append([code, code, kind])
    return found


def compositions(known):
    """The pairs of a character and a mark that are written as one character, with that character: the one that the
    pair composes to (`A` and a ring are `Å`, not the sign of the angstrom, whose decomposition is `Å`)."""
    found = {}
    for code in range(0x80, 0x10000):
        c = chr(code)
        parts = unicodedata.normalize("NFD", c)
        if len(parts) < 2 or c not in known or unicodedata.normalize("NFC", c) != c:
            continue
        prefix = unicodedata.normalize("NFC", parts[:-1])
        if len(prefix) == 1 and prefix in known and parts[-1] in known:
            found[(prefix, parts[-1])] = c
    return found


def stroked(order, chars, taken):
    """The letters that the root order weighs as another letter with a mark, as `Ø` is `O` with U+0338, without
    Unicode decomposing them: the pairs of a letter and a mark with the character that is equal to both at every level,
    as `compositions` has them."""
    letters = [chr(c) for c in [*range(65, 91), *range(97, 123)]]
    marks = [c for c in chars if "\u0300" <= c < "\u0370" and order.ignorable(c) and not order.empty(c)]
    found = {}
    for c in chars:
        if c.isascii() or c in taken or not unicodedata.category(c).startswith("L"):
            continue
        for letter in letters:
            same_first = (
                order.ci(c + order.low, letter + order.high) < 0
                and order.ci(c + order.high, letter + order.low) > 0
            )
            if not same_first:
                continue
            for mark in marks:
                if order.ci(c, letter + mark) == 0 and order.cs(c, letter + mark) == 0:
                    found.setdefault((letter, mark), c)
                    break
    return found


def canonical(known):
    """The characters whose canonical decomposition is not a character and a mark that compose back to them: a mark that
    is other marks (U+0341 is U+0301) and a character that Unicode excludes from composition (U+0958), with the
    character and the mark, or the two marks, they decompose to (`[c, first, second]`, `second` empty for a mark that
    is one mark)."""
    joined = compositions(known)
    wrote = set(joined.values())
    found = []
    for code in range(0x80, 0x10000):
        c = chr(code)
        parts = unicodedata.normalize("NFD", c)
        if parts == c or c in wrote or c not in known:
            continue
        if len(parts) == 1:
            if unicodedata.combining(c) or unicodedata.category(c).startswith("M"):
                found.append([c, parts, ""])
            continue
        prefix = unicodedata.normalize("NFC", parts[:-1])
        if len(prefix) == 1 and prefix in known and parts[-1] in known:
            found.append([c, prefix, parts[-1]])
        elif all(unicodedata.combining(x) for x in parts) and len(parts) == 2:
            found.append([c, parts[0], parts[1]])
    return found


def observe(context, tag, chars, root_order, root_expansions, written_as, signs, root, marks, joined, doubles):
    """What the order of a locale makes of the root order."""
    order = Order(context, tag)
    contractions = order.contractions(written_as, signs)
    order.probe_with(contractions)
    expansions = order.expansions(chars)
    # The characters that the root sorts as others and this locale leaves so keep no place of their own.
    inherited = {
        c
        for c, (parts, *_) in root_expansions.items()
        if c not in expansions and order.behaves_as(root_order, c, parts)
    }
    items = [c for c in chars if c not in expansions and c not in inherited] + contractions
    flags = {c: order.ignorable(c) for c in chars}
    reference = order.reference_mark(chars)
    tailored = order.tailored(joined, reference)
    flags.update({s: False for s in contractions})
    sequence = marked(with_ideographs(order, order.sequence(items, flags)), flags)
    sequence_empty = sorted(c for c in chars if flags[c] and order.empty(c))
    edits = edits_of(root, sequence)
    assert decoded(root, edits) == sequence
    return {
        "edits": edits,
        "empty": sequence_empty,
        "expansions": {
            c: list(v) for c, v in sorted(expansions.items()) if root_expansions.get(c) != v
        },
        "backward": order.backward(),
        "normalization": order.normalizes(),
        "absorbed": order.absorbed(marks, LETTERS, tailored),
        "tailored": tailored,
        "promoted": order.promoted(joined, [m for m in marks if m < "\u0370"]),
        "unsplit": order.unsplit(doubles, sorted({b for b, _ in joined} | set(LETTERS + LETTERS.upper()))),
    }


def main():
    output, root_tag, *tags = sys.argv[1:]
    tags = [root_tag] + [t for t in tags if t != root_tag]
    work = Path(tempfile.mkdtemp(prefix="collation_", dir=config.WORK))
    office, pipe = locale_probe.start(work, root_tag)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        chars = characters(context)
        root_order = Order(context, root_tag)
        root_order.probe_with(root_order.contractions(set()))
        root_expansions = root_order.expansions(chars)
        signs = {
            parts
            for parts, *_ in root_expansions.values()
            if len(parts) == 2 and not parts.isascii() and all(not c.isascii() for c in parts)
        }
        written_as = {
            unicodedata.normalize("NFKC", parts).lower()
            for parts, *_ in root_expansions.values()
            if len(parts) in (2, 3)
            and parts[0].lower() in LETTERS
            and not parts.isascii()
            and all(
                c.lower() in LETTERS or unicodedata.combining(c)
                for c in unicodedata.normalize("NFD", parts)
            )
        }
        ignorable = {c: root_order.ignorable(c) for c in chars}
        singles = [c for c in chars if c not in root_expansions]
        joined = compositions(set(chars))
        taken = set(joined.values()) | {c for c, *_ in canonical(set(chars))} | set(root_expansions)
        joined.update(stroked(root_order, chars, taken))
        marks = sorted({mark for _, mark in joined})
        root_sequence = marked(
            with_ideographs(root_order, root_order.sequence(singles, ignorable)), ignorable
        )
        root_empty = sorted(c for c in chars if ignorable[c] and root_order.empty(c))
        root = root_sequence
        canon = canonical(set(chars))
        doubles = [(c, a, b) for c, a, b in canon if b and unicodedata.combining(c)]
        result = {
            "root_tag": root_tag,
            "sources": {
                "unicodedata": unicodedata.unidata_version,
                "icu": sorted(
                    p.name
                    for p in Path(os.path.realpath(shutil.which("soffice"))).parent.glob("libicuuc.so.*")
                ),
                "characters": len(chars),
            },
            "root": [[item, relation] for item, relation in root],
            "root_empty": root_empty,
            "expansions": {c: list(v) for c, v in sorted(root_expansions.items())},
            "compositions": [[a, b, c] for (a, b), c in sorted(joined.items())],
            "canonical": canon,
            "combining": combining(chars),
            "orders": [],
        }
        by_signature = {}
        failed = []
        for tag in tags:
            try:
                entry = observe(
                    context, tag, chars, root_order, root_expansions, written_as, signs, root, marks, joined, doubles
                )
            except (AssertionError, StopIteration, ValueError) as error:
                failed.append(f"{tag}: {error!r}")
                continue
            signature = json.dumps(entry, sort_keys=True, ensure_ascii=False)
            by_signature.setdefault(signature, []).append(tag)
            print(tag, len(entry["edits"]), file=sys.stderr)
        result["orders"] = [
            {"tags": group, **json.loads(signature)}
            for signature, group in by_signature.items()
        ]
        with open(output, "w", encoding="utf-8") as out:
            json.dump(result, out, ensure_ascii=False, separators=(",", ":"))
        if failed:
            sys.exit("not observed: " + "; ".join(failed))
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
