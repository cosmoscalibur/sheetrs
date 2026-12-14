#!/usr/bin/env python3
"""Writes the tables of the code pages of VBA projects that `sheetrs-xlsx` decodes, from the codecs of Python, which
are built from the mapping tables that Unicode publishes (`Public/MAPPINGS/VENDORS`), with the single bytes that the
oracle decodes otherwise (`OVERRIDES`, seen by `the_code_of_the_modules_is_read_as_the_oracle_reads_it` of `sheetrs-xlsx`).

`gen_codepage_data.py <directory>` writes `cp<number>.bin` for each code page of `CODE_PAGES`: the codes above 0x7F
that the code page defines, in order, each as two bytes of the code (a code of one byte is below 0x100) and two bytes
of the character of the Basic Multilingual Plane it stands for, little endian.
"""

import sys
from pathlib import Path

# The number of each code page and the codec of Python that holds its table.
CODE_PAGES = {
    874: "cp874",
    932: "cp932",
    936: "gbk",
    949: "cp949",
    950: "cp950",
    1250: "cp1250",
    1251: "cp1251",
    1253: "cp1253",
    1254: "cp1254",
    1255: "cp1255",
    1256: "cp1256",
    1257: "cp1257",
    1258: "cp1258",
    10000: "mac_roman",
}

# The single bytes that `LibreOffice` decodes otherwise than the codec, by code page.
OVERRIDES = {
    932: {0x80: 0x5C, 0xA0: 0xA0, 0xFD: 0xA9, 0xFE: 0x2122, 0xFF: 0x2026},
    936: {0x80: 0x20AC},
}


def entries(codec):
    """The codes above 0x7F that `codec` decodes to one character, with the character."""
    found = []
    for code in range(0x80, 0x100):
        try:
            text = bytes([code]).decode(codec)
        except UnicodeDecodeError:
            continue
        if len(text) == 1:
            found.append((code, ord(text)))
    for lead in range(0x81, 0x100):
        for trail in range(0x40, 0x100):
            try:
                text = bytes([lead, trail]).decode(codec)
            except UnicodeDecodeError:
                continue
            if len(text) == 1 and ord(text) <= 0xFFFF:
                found.append(((lead << 8) | trail, ord(text)))
    return found


def main():
    directory = Path(sys.argv[1])
    for number, codec in CODE_PAGES.items():
        table = bytearray()
        found = dict(entries(codec))
        found.update(OVERRIDES.get(number, {}))
        for code, character in sorted(found.items()):
            table += code.to_bytes(2, "little") + character.to_bytes(2, "little")
        (directory / f"cp{number}.bin").write_bytes(bytes(table))


main()
