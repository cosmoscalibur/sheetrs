#!/usr/bin/env python3
"""Writes `crates/sheetrs-formula/src/collation_data.rs`: the Latin letters that carry marks, as the
letter they are written from and the rank of their mark among the marks, in the order that
LibreOffice sorts them (measured with a sort of a column of texts: acute, grave, breve, circumflex,
caron, ring, diaeresis, double acute, tilde, dot above, cedilla, ogonek, macron).

`gen_collation_data.py <output.rs>`
"""

import sys
import unicodedata

MARK_ORDER = [0x301, 0x300, 0x306, 0x302, 0x30C, 0x30A, 0x308, 0x30B, 0x303, 0x307, 0x327, 0x328, 0x304]


def rank(mark):
    return MARK_ORDER.index(mark) + 1 if mark in MARK_ORDER else len(MARK_ORDER) + 1 + (mark & 0xFF)


def main():
    rows = []
    for code in list(range(0xC0, 0x250)) + list(range(0x1E00, 0x1F00)):
        char = chr(code)
        decomposed = unicodedata.normalize("NFD", char)
        if len(decomposed) < 2 or not decomposed[0].isascii() or not decomposed[0].isalpha():
            continue
        marks = [ord(c) for c in decomposed[1:]]
        if any(not unicodedata.combining(chr(m)) for m in marks):
            continue
        rows.append((char, decomposed[0].lower(), rank(marks[0]) * 8 + (len(marks) - 1)))
    rows.sort()
    out = [
        "//! The letters with marks, written by `gen_collation_data.py`; do not edit by hand.",
        "",
        "/// The letter with a mark, the letter it is written from and the rank of its mark.",
        "pub(crate) static MARKED: &[(char, char, u8)] = &[",
    ]
    for char, base, value in rows:
        if value > 255:
            continue
        escaped = char.replace("\\", "\\\\").replace("'", "\\'")
        out.append(f"    ('{escaped}', '{base}', {value}),")
    out += ["];", ""]
    open(sys.argv[1], "w", encoding="utf-8").write("\n".join(out))


if __name__ == "__main__":
    main()
