#!/usr/bin/env python3
"""Observes the order in which the office puts texts, for each locale, and writes it as the root order plus what
each locale changes of it.

`observe_collation.py <output.json> <tag>...`: the first tag is the root order. For each tag the collator that Calc
compares with (`com.sun.star.i18n.Collator`, first without regard to case and then with case) sorts the letters,
digits, punctuation, symbols, spaces and marks of the Basic Multilingual Plane (the ideographs, the Hangul syllables
and the private use are left to the order of their code points), together with the pairs and the triples of ASCII
letters that the locale sorts as a letter of their own (`ch`, `dzs`, `aa`). The order of a locale is kept as the
weights of a character: a first level (`p`, the base letter; 0 for a mark, which only counts at the second level),
a second (`s`, the marks) and a third (`t`, the case), numbered so that a character that has the same place in the
root order has the same weights, and the file lists only the characters whose weights differ from the root.
The output is the input of `gen_collation_data.py`.
"""

import difflib
import functools
import importlib.util
import json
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
SPACING = 1 << 16
SPACING_S = 1024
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


def characters():
    out = []
    for code in range(0x20, 0x10000):
        if any(low <= code <= high for low, high in EXCLUDED):
            continue
        if unicodedata.category(chr(code))[0] in "LNPSZM":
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

    def ignorable(self, c):
        """Whether the character has no first level: a letter after it is the same as without it."""
        x, m, y = self.low, self.mid, self.high
        return self.ci(x + c + x, x + m) < 0 and self.ci(x + c + y, x + m) > 0

    def empty(self, c):
        """Whether the character counts at no level (a space where the locale ignores spaces)."""
        return self.ci(self.low + c + self.low, self.low + self.low) == 0

    def contractions(self):
        """The strings of ASCII letters that the locale sorts as one letter of their own."""
        # A letter of another script that sorts after every Latin letter in this locale.
        beyond = next(
            c for c in "я\u05d0\u0e01\u4e00" if all(self.ci(c, letter) > 0 for letter in LETTERS)
        )
        # A unit sorts after its first letter followed by any later letter; two letters that are not one do not.
        found = [a + b for a in LETTERS for b in LETTERS if self.ci(a + b, a + beyond) > 0]
        for pair in list(found):
            found += [pair + z for z in LETTERS if self.ci(pair + z, pair + beyond) > 0]
        return found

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


def runs_of(sequence, starts):
    """The sequence split before each item whose relation is one of `starts`."""
    runs = []
    for item, relation in sequence:
        if relation in starts or not runs:
            runs.append([])
        runs[-1].append((item, relation))
    return runs


def fill(candidates, floor, spacing):
    """Strictly increasing numbers for a list in which some places have a number to keep and the others get one
    between their neighbours."""
    out = []
    previous = floor
    pending = 0
    for candidate in candidates:
        if candidate is None:
            out.append(None)
            pending += 1
        else:
            # The places without a number that come before it need room between this one and the last.
            previous = max(candidate, previous + pending + 1)
            out.append(previous)
            pending = 0
    at = 0
    while at < len(out):
        if out[at] is not None:
            at += 1
            continue
        end = at
        while end < len(out) and out[end] is None:
            end += 1
        low = out[at - 1] if at else floor
        high = out[end] if end < len(out) else low + spacing
        count = end - at
        assert high - low > count, (low, high, count)
        for k in range(count):
            out[at + k] = low + (high - low) * (k + 1) // (count + 1)
        at = end
    return out


def number_root(sequence, ignorable, empty):
    """The weights of the root order: the nth first level is `n * SPACING` and the nth second level `(n + 1) * SPACING_S`
    (the second level of a mark, which has no first level, is after the one of every letter)."""
    out = {}
    level = 0
    for run in runs_of(sequence, "<"):
        is_ignorable = ignorable[run[0][0]]
        if not is_ignorable:
            level += 1
        for group, members in enumerate(runs_of(run, "<s")):
            t = 0
            for index, (item, relation) in enumerate(members):
                if index and relation == "t":
                    t += 1
                out[item] = (0 if is_ignorable else level * SPACING, (group + 1 + is_ignorable) * SPACING_S, t)
    out.update({item: (0, 0, 0) for item in empty})
    return out


def number_locale(sequence, ignorable, empty, root_sequence, root):
    """The weights of a locale: those of the root for the items that keep their place in the order, and levels
    between the neighbours for the items that move."""
    root_items = [item for item, _ in root_sequence]
    items = [item for item, _ in sequence]
    matcher = difflib.SequenceMatcher(None, root_items, items, autojunk=False)
    unmoved = set()
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            unmoved.update(items[j1:j2])
    runs = runs_of(sequence, "<")
    shown = [run for run in runs if not ignorable[run[0][0]]]
    ignored = [run for run in runs if ignorable[run[0][0]]]
    candidates = []
    for run in shown:
        kept = [root[item][0] for item, _ in run if item in unmoved and item in root]
        candidates.append(min(kept) if kept else None)
    levels = fill(candidates, 0, SPACING)
    out = {}
    for run, level in list(zip(ignored, [0] * len(ignored))) + list(zip(shown, levels)):
        groups = runs_of(run, "<s")
        kept = []
        for members in groups:
            firsts = [root[item][1] for item, _ in members if item in unmoved and item in root]
            kept.append(min(firsts) if firsts else None)
        seconds = fill(kept, 0, SPACING_S)
        for members, second in zip(groups, seconds):
            t = 0
            for index, (item, relation) in enumerate(members):
                if index and relation == "t":
                    t += 1
                out[item] = (level, second, t)
    out.update({item: (0, 0, 0) for item in empty})
    return out


def ideographs(order, sequence, weights):
    """The first level that the ideographs have: between the classes of the letters that sort before them and
    after them, or 0 when they sort after every one of them. They are ordered by code point among themselves."""
    han = "\u6f22"
    at = next((i for i, (item, _) in enumerate(sequence) if order.ci(item, han) > 0), None)
    if at is None:
        return 0
    low = weights[sequence[at - 1][0]][0] if at else 0
    high = weights[sequence[at][0]][0]
    assert high - low > 1, (low, high)
    return (low + high) // 2


def compositions(known):
    """The pairs of a character and a mark that are written as one character, with that character."""
    found = {}
    for code in range(0x80, 0x10000):
        c = chr(code)
        parts = unicodedata.normalize("NFD", c)
        if len(parts) < 2 or c not in known:
            continue
        prefix = unicodedata.normalize("NFC", parts[:-1])
        if len(prefix) == 1 and prefix in known and parts[-1] in known:
            found[(prefix, parts[-1])] = c
    return found


def observe(context, tag, chars, root_expansions, root_sequence, root):
    """What the order of a locale changes of the root order."""
    order = Order(context, tag)
    contractions = order.contractions()
    order.probe_with(contractions)
    expansions = order.expansions(chars)
    items = [c for c in chars if c not in expansions] + contractions
    flags = {c: order.ignorable(c) for c in chars}
    flags.update({s: False for s in contractions})
    sequence = order.sequence(items, flags)
    empty = {c for c in chars if flags[c] and order.empty(c)}
    weights = number_locale(sequence, flags, empty, root_sequence, root)
    return {
        "patch": [
            [item, *weights[item]]
            for item, _ in sequence
            if len(item) == 1 and root.get(item) != weights[item]
        ],
        "contractions": [[s, *weights[s]] for s in sorted(contractions)],
        "expansions": {
            c: list(v) for c, v in sorted(expansions.items()) if root_expansions.get(c) != v
        },
        "ideographs": ideographs(order, sequence, weights),
        "backward": order.backward(),
    }


def main():
    output, root_tag, *tags = sys.argv[1:]
    tags = [root_tag] + [t for t in tags if t != root_tag]
    work = Path(tempfile.mkdtemp(prefix="collation_", dir=config.WORK))
    office, pipe = locale_probe.start(work, root_tag)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        chars = characters()
        root_order = Order(context, root_tag)
        root_order.probe_with(root_order.contractions())
        ignorable = {c: root_order.ignorable(c) for c in chars}
        root_expansions = root_order.expansions(chars)
        singles = [c for c in chars if c not in root_expansions]
        root_sequence = root_order.sequence(singles, ignorable)
        root_empty = {c for c in chars if ignorable[c] and root_order.empty(c)}
        root = number_root(root_sequence, ignorable, root_empty)
        result = {
            "root_tag": root_tag,
            "root": [[item, *root[item]] for item, _ in root_sequence],
            "expansions": {c: list(v) for c, v in sorted(root_expansions.items())},
            "compositions": [[a, b, c] for (a, b), c in sorted(compositions(set(chars)).items())],
            "orders": {},
        }
        by_signature = {}
        failed = []
        for tag in tags:
            try:
                entry = observe(context, tag, chars, root_expansions, root_sequence, root)
            except (AssertionError, StopIteration, ValueError) as error:
                failed.append(f"{tag}: {error!r}")
                continue
            signature = json.dumps(entry, sort_keys=True, ensure_ascii=False)
            by_signature.setdefault(signature, []).append(tag)
            print(tag, len(entry["patch"]), len(entry["contractions"]), file=sys.stderr)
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
