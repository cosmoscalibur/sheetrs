#!/usr/bin/env python3
"""Measures how many arguments LibreOffice compiles a call of each function with.

`arity.py <functions.tsv> <output>` reads the listing that `catalog.py` writes
(`crates/sheetrs-formula/data/functions.tsv`) and writes one line per function:
its name in ODS, the fewest arguments and the most that a call of it compiles with, separated by
tabs. A call that does not compile gives a parameter count error (`Err:504`, `Err:508`,
`Err:511`) or a token overflow (`Err:512`); the other errors come from calculating it.
"""

import importlib.util
import sys
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "compile_check", Path(__file__).with_name("compile_check.py")
)
compile_check = importlib.util.module_from_spec(spec)
spec.loader.exec_module(compile_check)

COMPILE_ERRORS = {501, 504, 508, 509, 510, 511, 512, 520}
# A function that is calculated on load (`COM.MICROSOFT.RANDARRAY`) reports a count it does not
# take as `Err:509` on literal arguments and fails on references with an error of its
# calculation; `Err:504` is also what `OFFSET` gives for a literal where it needs a reference.
LITERAL_ERRORS = COMPILE_ERRORS - {504}
DENSE = 40
SPARSE = (100, 200, 254, 255, 256)
REFERENCE = "[.A1]"
LITERAL = "1"


def call(name, count, argument):
    return f"of:={name}({';'.join([argument] * count)})"


def main():
    names = []
    for line in Path(sys.argv[1]).read_text(encoding="utf-8").splitlines():
        name = line.split("\t")[4]
        if name != "-":
            names.append(name)
    counts = [*range(DENSE + 1), *SPARSE]
    formulas = [call(name, count, REFERENCE) for name in names for count in counts]
    formulas += [call(name, count, LITERAL) for name in names for count in counts]
    results = compile_check.check(formulas)
    literals = results[len(names) * len(counts) :]
    with Path(sys.argv[2]).open("w", encoding="utf-8") as out:
        for index, name in enumerate(names):
            span = slice(index * len(counts), (index + 1) * len(counts))
            accepted = [
                count
                for count, (_, error), (_, plain) in zip(
                    counts, results[span], literals[span]
                )
                if error not in COMPILE_ERRORS and plain not in LITERAL_ERRORS
            ]
            fewest = min(accepted)
            dense = [count for count in accepted if count <= DENSE]
            assert dense == list(range(fewest, dense[-1] + 1)), (name, accepted)
            sparse = [count for count in accepted if count > DENSE]
            assert not sparse or sparse[-1] >= 254, (name, accepted)
            out.write(f"{name}\t{fewest}\t{(sparse or dense)[-1]}\n")
        # The function of the data tables takes references only, which the literal calls above reject: a call of 3
        # or 5 references compiles and the other numbers are `Err:504` (`multiple_operations_give_the_values_of_the_oracle`).
        out.write("MULTIPLE.OPERATIONS\t3\t5\n")


main()
