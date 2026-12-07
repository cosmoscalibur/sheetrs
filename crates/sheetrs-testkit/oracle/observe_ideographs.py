#!/usr/bin/env python3
"""Observes the order in which the office puts the ideographs of the Basic Multilingual Plane, for each locale.

`observe_ideographs.py <output.json> <root-tag> <tag>...`: the ideographs (U+3400 to U+4DBF, U+4E00 to U+9FFF and U+F900
to U+FAFF, numbered from 0 in that order) are sorted with the collator that Calc compares with
(`com.sun.star.i18n.Collator`, without regard to case). The locales of Chinese, Japanese and Korean, which are the
ones whose collation tailors the ideographs, are sorted whole (in Korean the ideographs are among the syllables of
Hangul, which are numbered after the ideographs and sorted with them); for each of the others one ideograph in every
97 is sorted and has to come out in the order of the root's, and the syllables of Hangul in the order of their code
points. An order is written as runs of the places that the root order
gives to the ideographs, `[start, length]`, and as the places of the order where an ideograph is not told apart from
the one before it; the root order is also written as runs of the numbers of the ideographs (`root_runs`). The output is
the input of `gen_collation_data.py`.
"""

import functools
import importlib.util
import json
import sys
import tempfile
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "observe_collation", Path(__file__).with_name("observe_collation.py")
)
collation = importlib.util.module_from_spec(spec)
spec.loader.exec_module(collation)
oracle, config, locale_probe = collation.oracle, collation.config, collation.locale_probe

RANGES = [(0x3400, 0x4DBF), (0x4E00, 0x9FFF), (0xF900, 0xFAFF)]
SYLLABLES = (0xAC00, 0xD7A3)
TAILORED = ("zh", "ja", "ko")
SPREAD = ("ko",)
SAMPLE = 97


def runs_of(places):
    """The places as `[start, length]` runs of consecutive numbers."""
    runs = []
    for place in places:
        if runs and place == runs[-1][0] + runs[-1][1]:
            runs[-1][1] += 1
        else:
            runs.append([place, 1])
    return runs


def sorted_by(order, chars):
    ordered = sorted(chars, key=functools.cmp_to_key(order.ci))
    ties = [i for i in range(1, len(ordered)) if order.ci(ordered[i - 1], ordered[i]) == 0]
    return ordered, ties


def main():
    output, root_tag, *tags = sys.argv[1:]
    tags = [root_tag] + [t for t in tags if t != root_tag]
    work = Path(tempfile.mkdtemp(prefix="ideographs_", dir=config.WORK))
    office, pipe = locale_probe.start(work, root_tag)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        chars = [chr(c) for low, high in RANGES for c in range(low, high + 1)]
        number = {c: i for i, c in enumerate(chars)}
        root_order, root_ties = sorted_by(collation.Order(context, root_tag), chars)
        place = {c: i for i, c in enumerate(root_order)}
        sampled = chars[::SAMPLE]
        root_sample = sorted(sampled, key=place.get)
        orders = [
            {
                "tags": [root_tag],
                "runs": [[0, len(chars)]],
                "ties": root_ties,
            }
        ]
        by_signature = {}
        syllables = [chr(c) for c in range(SYLLABLES[0], SYLLABLES[1] + 1)]
        syllable_place = {c: len(chars) + i for i, c in enumerate(syllables)}
        sampled_syllables = syllables[::SAMPLE]
        for tag in tags[1:]:
            order = collation.Order(context, tag)
            language = tag.partition("-")[0]
            if language not in TAILORED:
                found = sorted(sampled, key=functools.cmp_to_key(order.ci))
                assert found == root_sample, f"{tag} orders the ideographs as no root does"
                found = sorted(sampled_syllables, key=functools.cmp_to_key(order.ci))
                assert found == sampled_syllables, f"{tag} orders the syllables as no root does"
                orders[0]["tags"].append(tag)
                continue
            universe = chars + syllables if language in SPREAD else chars
            ordered, ties = sorted_by(order, universe)
            places = {**place, **syllable_place}
            entry = {"runs": runs_of(places[c] for c in ordered), "ties": ties}
            if language in SPREAD:
                entry["syllables"] = True
            by_signature.setdefault(json.dumps(entry), []).append(tag)
            print(tag, len(entry["runs"]), file=sys.stderr)
        orders += [{"tags": group, **json.loads(entry)} for entry, group in by_signature.items()]
        with open(output, "w") as out:
            json.dump(
                {
                    "count": len(chars),
                    "ranges": RANGES,
                    "sample": SAMPLE,
                    "root_runs": runs_of(number[c] for c in root_order),
                    "orders": orders,
                },
                out,
                separators=(",", ":"),
            )
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
