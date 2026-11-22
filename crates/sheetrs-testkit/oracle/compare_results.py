#!/usr/bin/env python3
"""Compares two dumps of `dump_result.py` and prints only counts.

`compare_results.py <reference.tsv> <other.tsv> [<marks.tsv>]` prints, per sheet position and in total, the
number of sheets, formulas, non-empty cells and hidden rows of each side, and the cells that
differ by class: only in the reference, only in the other, kind, formula or constant, numbers
(grouped by relative distance) and texts. A cell that is volatile or depends on one (`fv` in the
dump, or in `marks.tsv` when it is given, which is a dump of `dump_result.py` of the reference) is counted
apart as `volatile`, since the office calculated it again when it loaded each file and the two files were
calculated at different moments. It never prints the content of a cell.
"""

import ast
import sys
from collections import Counter


def load(path):
    sheets, cells = {}, {}
    with open(path, encoding="utf-8") as lines:
        for line in lines:
            parts = line.rstrip("\n").split("\t", 6)
            if parts[0] == "S":
                hidden = ast.literal_eval(parts[4])
                sheets[int(parts[1])] = (
                    int(parts[2]),
                    int(parts[3]),
                    sum(c for _, c in hidden),
                    hidden,
                )
            else:
                cells[(int(parts[1]), int(parts[2]), int(parts[3]))] = (
                    parts[4],
                    parts[5],
                    parts[6],
                )
    return sheets, cells


def bucket(a, b):
    x, y = float(a), float(b)
    if x == y:
        return "equal"
    scale = max(abs(x), abs(y))
    if scale == 0:
        return "zero"
    relative = abs(x - y) / scale
    if relative <= 2.3e-16 * 4:
        return "<=4ulp"
    if relative <= 1e-12:
        return "<=1e-12"
    if relative <= 1e-6:
        return "<=1e-6"
    return ">1e-6"


def main():
    ref_sheets, ref = load(sys.argv[1])
    oth_sheets, oth = load(sys.argv[2])
    marks = load(sys.argv[3])[1] if len(sys.argv) > 3 else {}
    print(f"sheets\treference={len(ref_sheets)}\tother={len(oth_sheets)}")
    ref_f = sum(s[0] for s in ref_sheets.values())
    oth_f = sum(s[0] for s in oth_sheets.values())
    print(f"formulas\treference={ref_f}\tother={oth_f}")
    print(f"cells\treference={len(ref)}\tother={len(oth)}")
    ref_h = sum(s[2] for s in ref_sheets.values())
    oth_h = sum(s[2] for s in oth_sheets.values())
    print(f"hidden_rows\treference={ref_h}\tother={oth_h}")
    different_sheets = Counter()
    for index in sorted(set(ref_sheets) | set(oth_sheets)):
        a, b = ref_sheets.get(index), oth_sheets.get(index)
        if a is None or b is None:
            different_sheets["missing_sheet"] += 1
            continue
        if a[0] != b[0]:
            different_sheets["formula_count"] += 1
        if a[1] != b[1]:
            different_sheets["cell_count"] += 1
        if a[3] != b[3]:
            different_sheets["hidden_runs"] += 1
    print(
        "sheets_with_difference\t"
        + (str(dict(different_sheets)) if different_sheets else "none")
    )
    classes, by_sheet = Counter(), Counter()
    for key, (kind, formula, value) in ref.items():
        other = oth.get(key)
        if other is None:
            classes["only_reference"] += 1
            by_sheet[(key[0], "only_reference")] += 1
            continue
        okind, oformula, ovalue = other
        name = None
        volatile = "v" in formula + oformula + marks.get(key, ("", "", ""))[1]
        if volatile and formula[0] == oformula[0] and (kind, value) != (okind, ovalue):
            name = "volatile"
        elif formula[0] != oformula[0]:
            name = f"formula_flag:{formula[0]}>{oformula[0]}"
        elif kind != okind:
            name = f"kind:{kind}>{okind}"
        elif kind == "n":
            group = bucket(value, ovalue)
            if group != "equal":
                name = f"number:{group}"
        elif value != ovalue:
            name = f"{'error' if kind == 'e' else 'text'}_value"
        if name:
            classes[name] += 1
            by_sheet[(key[0], name)] += 1
    for key in oth:
        if key not in ref:
            classes["only_other"] += 1
            by_sheet[(key[0], "only_other")] += 1
    total = sum(classes.values())
    print(f"cells_different\t{total}")
    for name, count in classes.most_common():
        print(f"class\t{name}\t{count}")
    for (sheet, name), count in sorted(by_sheet.items(), key=lambda item: -item[1])[
        :15
    ]:
        print(f"sheet_class\t{sheet}\t{name}\t{count}")


main()
