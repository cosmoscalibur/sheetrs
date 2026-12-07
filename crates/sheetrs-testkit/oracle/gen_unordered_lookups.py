#!/usr/bin/env python3
"""Writes the data and the formulas that `observe_config.py` runs to observe the lookups over lists that are not in order.

`gen_unordered_lookups.py <data> <inputs>`: each case is a list of numbers, written in the call as an inline array and
laid out along a row of its own (columns `M` to `X`). `MATCH` of types 1 and -1 and `LOOKUP` search both, and
`XMATCH` and `XLOOKUP` with the binary search modes search the inline array. The lists repeat values in the first part
and have distinct values in the second; the searched values are between and around them. The same seed gives the same
files.
"""

import random
import sys

COLUMNS = "MNOPQRSTUVWX"


def main():
    data_path, inputs_path = sys.argv[1:3]
    random.seed(20261207)
    data, inputs = [], []
    row = 0

    def case(values, searched):
        nonlocal row
        row += 1
        for at, value in enumerate(values):
            data.append(f"{COLUMNS[at]}{row}\tn:{value}")
        inline = "{" + ",".join(str(value) for value in values) + "}"
        along = f"M{row}:{COLUMNS[len(values) - 1]}{row}"
        for kind in (1, -1):
            inputs.append(f"MATCH({searched},{inline},{kind})")
            inputs.append(f"MATCH({searched},{along},{kind})")
        inputs.append(f"LOOKUP({searched},{inline})")
        inputs.append(f"LOOKUP({searched},{along})")
        results = "{" + ",".join(str(100 + at) for at in range(len(values))) + "}"
        for match_mode in (0, 1, -1):
            for search_mode in (2, -2):
                inputs.append(f"_xlfn.XMATCH({searched},{inline},{match_mode},{search_mode})")
        for match_mode, search_mode in ((0, 2), (1, -2), (-1, 2)):
            inputs.append(f"_xlfn.XLOOKUP({searched},{inline},{results},-1,{match_mode},{search_mode})")

    for _ in range(200):
        size = random.randint(2, 9)
        case([random.randint(1, 4) for _ in range(size)], random.randint(0, 5))
    for size in range(3, 9):
        for _ in range(25):
            values = random.sample([2 * at for at in range(1, size + 1)], size)
            case(values, random.randrange(1, 2 * size + 2, 2))
    with open(data_path, "w", encoding="utf-8") as out:
        out.write("\n".join(data) + "\n")
    with open(inputs_path, "w", encoding="utf-8") as out:
        out.write("\n".join(inputs) + "\n")


main()
