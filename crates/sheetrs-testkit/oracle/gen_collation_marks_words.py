#!/usr/bin/env python3
"""Writes the words of `collation_marks_words.txt`: letters written with marks apart from them, whose order
`observe_order.py` asks the office for in every locale.

`gen_collation_marks_words.py <collation.json> <output>`. The words are the letters of the Latin alphabet, a capital
and the letters that locales make of their own, each with one mark and with two marks in both orders; the marks that
Unicode says are other marks (U+0341) and the characters that it leaves out of composition (`canonical` of the input);
and, for the scripts whose letters are written with marks (Greek, Cyrillic, Hebrew, Arabic, the scripts of India, Tibetan,
Japanese), a character with the letter and the mark that it is made of, and the two apart.
"""

import json
from pathlib import Path
import sys
import unicodedata

# Words of the observations of the order of letters written with their marks apart, written by code point.
LEGACY = [
    "d\u017e", "dz\u030c", "D\u017e", "Dz\u030c", "dz", "dza", "d\u017e\u0301", "lj", "lja", "nj", "\u017e",
    "z\u030c", "z", "za", "z\u017e", "e\u0301\u0323", "e\u0323\u0301", "\u1eb9\u0301", "\u1ec7",
    "e\u0323\u0302", "e\u0302\u0323", "a\u0328\u0301", "a\u0301\u0328", "\u0105\u0301", "o\u0302\u0301",
    "o\u0301\u0302", "\u1ed1", "a\u0308\u0323", "a\u0323\u0308", "\u00e4\u0323", "g\u0306\u0301",
    "g\u0301\u0306", "z\u0307\u0301", "z\u0301\u0307", "a\u0301", "a\u0300", "a\u0300\u0301", "a\u0301\u0300",
    "e", "\u00e9", "e\u0301", "ch", "c\u030ch", "\u010d", "c\u030c", "i\u0307", "\u0130", "I\u0307", "iz",
    "\u0131z", "\u0130z",
]
LETTERS = "aceiouzEIÄäÖöÜüÅåÑñÉéÊêƠơƯưĂăÂâ"
ASCII = "aceiouzEI"
ONE = [0x300, 0x301, 0x302, 0x303, 0x304, 0x306, 0x307, 0x308, 0x309, 0x30A, 0x30B, 0x30C, 0x30F, 0x311, 0x31B, 0x323, 0x326, 0x327, 0x328, 0x331, 0x32D]
TWO = [0x300, 0x301, 0x302, 0x303, 0x307, 0x308, 0x323, 0x30C]
# The marks that are other marks: U+0340 is U+0300, U+0341 is U+0301, U+0343 is U+0313, U+0344 is U+0308 and U+0301.
OTHER = [0x340, 0x341, 0x343, 0x344]
SCRIPTS = ("GREEK", "CYRILLIC", "HEBREW", "ARABIC", "DEVANAGARI", "BENGALI", "TIBETAN", "KATAKANA", "HIRAGANA")
PER_SCRIPT = 14


def script(c):
    return unicodedata.name(c, "?").split()[0]


def main():
    data = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    words = list(LEGACY)
    for letter in LETTERS:
        marks = ONE if letter in ASCII else TWO
        words += [letter] + [letter + chr(m) for m in marks]
        words += [letter + chr(m) + chr(n) for m in TWO for n in TWO] if letter in ASCII else []
    for letter in "aeiouz":
        words += [letter + chr(m) for m in OTHER] + [letter + chr(m) + chr(0x323) for m in OTHER[:2]]
    made = list(map(tuple, data["compositions"])) + [(a, b, c) for c, a, b in data["canonical"] if b]
    taken = {}
    for first, second, c in made:
        name = script(first)
        if name in SCRIPTS and len(taken.setdefault(name, [])) < PER_SCRIPT:
            taken[name].append(c)
            words += [c, first + second, first]
    seen, out = set(), []
    for word in words:
        if word not in seen:
            seen.add(word)
            out.append(word)
    with open(sys.argv[2], "w", encoding="utf-8") as file:
        file.write("\n".join(out) + "\n")


if __name__ == "__main__":
    main()
