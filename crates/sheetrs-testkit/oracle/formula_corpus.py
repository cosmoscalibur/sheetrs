#!/usr/bin/env python3
"""Writes random `table:formula` texts for `compile_check.py`.

`formula_corpus.py <seed> <count> <output>` writes `count` texts, one per line, that the seed
decides: pieces of formulas (numbers, names, references, texts, errors, calls, operators,
separators and brackets) put one after the other, some of them with a character cut, doubled or
swapped, behind the prefix of a grammar or none. The same seed gives the same texts.
"""

import random
import sys
from pathlib import Path

PREFIXES = [
    "of:=",
    "of:=",
    "of:=",
    "of:",
    "oooc:=",
    "msoxl:=",
    "=",
    "",
    "ff:=",
    " of:=",
]
NUMBERS = [
    "1",
    "2.5",
    "007",
    "0",
    "1e+1",
    "1e",
    "1e+",
    "1E5",
    ".5",
    "1,2",
    "1.2.3",
    "5%",
    "1e-3",
]
NAMES = [
    "A",
    "AB",
    "ABC",
    "sum",
    "SUM",
    "A1",
    "$A$1",
    "S#REF!UM",
    "x",
    "_n",
    "a.b",
    "COM.MICROSOFT.CONCAT",
]
REFERENCES = [
    "[.A1]",
    "[.A1:.B2]",
    "[.]A1]",
    "[.1]",
    "[.A1",
    "[]",
    "[",
    "]",
    "'a'",
    "'a'.A1",
    "$Sheet1.A1",
    "A:BC",
    "AB:C",
    "1:3",
    "[$S1.A1]",
]
TEXTS = ['"a"', '""', '"a""b"', '"a', '"1"', '"(', "'", "''"]
ERRORS = ["#N/A", "#REF!", "#VALUE!", '#""N/A', "#DIV/0!", "#", "#NAME?"]
CALLS = [
    "SUM(",
    "AND(",
    "PI(",
    "SIN(",
    "ABS(",
    "IF(",
    "sum(",
    "ABS2.5(",
    "COM.MICROSOFT.CONCAT(",
    "NOSUCH(",
    "SUM (",
    "ROUND(",
    "TRUE(",
]
OPERATORS = [
    "+",
    "-",
    "*",
    "/",
    "^",
    "&",
    "=",
    "<",
    ">",
    "<=",
    ">=",
    "<>",
    ":",
    "!",
    "~",
    "%",
    ">>",
]
SEPARATORS = [";", ";", ",", " ", "|", ""]
BRACKETS = ["(", ")", "(", ")", "{", "}", "[", "]"]
GROUPS = [
    NUMBERS,
    NAMES,
    REFERENCES,
    TEXTS,
    ERRORS,
    CALLS,
    OPERATORS,
    SEPARATORS,
    BRACKETS,
]
WEIGHTS = [4, 3, 3, 2, 1, 4, 5, 3, 3]


def piece(rng):
    return rng.choice(rng.choices(GROUPS, WEIGHTS)[0])


def cut(rng, text):
    if not text:
        return text
    at = rng.randrange(len(text))
    how = rng.randrange(4)
    if how == 0:
        return text[:at] + text[at + 1 :]
    if how == 1:
        return text[:at] + text[at] + text[at:]
    if how == 2 and at + 1 < len(text):
        return text[:at] + text[at + 1] + text[at] + text[at + 2 :]
    return text[:at] + rng.choice("()[]{}\"'.;:#!e+-1 aA") + text[at:]


def formula(rng):
    body = "".join(piece(rng) for _ in range(rng.randrange(1, 11)))
    for _ in range(rng.choice([0, 0, 0, 1, 1, 2])):
        body = cut(rng, body)
    text = rng.choice(PREFIXES) + body
    return text.replace("\n", " ").replace("\r", " ")


def main():
    seed, count, target = int(sys.argv[1]), int(sys.argv[2]), Path(sys.argv[3])
    rng = random.Random(seed)
    seen = set()
    texts = []
    while len(texts) < count:
        text = formula(rng)
        if text not in seen:
            seen.add(text)
            texts.append(text)
    target.write_text("\n".join(texts) + "\n", encoding="utf-8")


main()
