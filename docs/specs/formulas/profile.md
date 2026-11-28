# Profile of the formula engine

Time and peak memory of the stage of formulas (`sheetrs-formula` and `sheetrs-calc`) on the private books of
production. The books are those of `scripts/bench-production.sh` with its seed 7: the two books of `dump`
(`PT2026`, `TC2025`) and seven of "motor usuario". Only aggregates of the books are written here.

## How it is measured

`scripts/bench-formulas.sh measure <round>` runs, for each book and one measurement at a time in the container of
the project (2 CPUs, 4 GiB):

- `formula_phases` (`crates/sheetrs-calc/examples/formula_phases.rs`) three times. It reads the XLSX and then
  times `graph` (the formulas read and their dependencies found, then dropped), `calculate` (`recalculate` with
  `Options::all`, every formula of the workbook), `parse` (the text of every formula) and `print` (every parsed
  formula written again in the grammar of XLSX). The peak of a phase is the high-water mark of the resident set
  of the process, reset before the phase, so it holds what the earlier phases left (the workbook read).
- `calculate_uno.py` (`crates/sheetrs-testkit/oracle`) once: it opens the same book in a headless LibreOffice
  26.8 and calls `calculateAll` three times. Its peak is the one of `soffice.bin` plus the script, reset before
  each phase, so it holds the loaded document.

`scripts/bench-formulas.sh summary <round>` keeps the least time of each phase and the greatest peak. One
session, with another job of the project running on the machine at the same time.

## Parse and print

Every formula of the book: a cell of a shared group is its anchor parsed once and shifted. The peak is the
one of the read workbook plus every parsed formula kept until the print ends, 1.2 KB to 2.0 KB per formula.

| Book | Formulas | Parse | Print | Peak with the parsed formulas |
| --- | --- | --- | --- | --- |
| `PT2026` | 1 258 425 | 1.13 s | 0.82 s | 1629 MiB |
| `TC2025` | 1 277 294 | 2.09 s | 1.52 s | 2686 MiB |
| `usuario 4` | 334 132 | 0.51 s | 0.29 s | 610 MiB |
| `usuario 5` | 505 257 | 1.03 s | 0.62 s | 1191 MiB |

`usuario 10` and `usuario 21` have the figures of `usuario 4` within 2 %, and `usuario 26`, `42` and `61` those of
`usuario 5`. 360 or 361 formulas of each book are not read (see the open defects of [recalculation](recalculation.md)).

## Where the time of the calculation goes

`graph` is the part of the calculation that reads the formulas and finds what they read, on two threads; the rest
is the evaluation of each formula in the order of the graph. Three runs of `formula_phases` on each book of `dump`:

| Book | Graph | Calculation | Share of the graph |
| --- | --- | --- | --- |
| `PT2026` | 0.84 s | 3.36 s | 25 % |
| `TC2025` | 1.46 s | 6.07 s | 24 % |

The flow of production sampled with `perf` (`scripts/profile.sh`, see [performance](../performance.md)) gives the
same split from its side: the evaluation (`Resolution::calculate`) is 19.9 % of the CPU time of that flow on
`TC2025` and the building of the graph (`Graph::of`) 13.2 %, most of it the parse of the formulas. Sampling
`formula_phases` itself (`scripts/profile.sh <book> <label> sheetrs-calc:formula_phases`) needs the profiling
container, which asks for 25 GiB of free disk that the machine did not have in this session, so the share of
each function inside the evaluation is not measured here.

## Contrast with LibreOffice

The calculation of every formula of the book: `recalculate` with `Options::all` against `calculateAll` on the
loaded document (least of three runs each). The office reads the formulas when it loads the book, so its
`calculateAll` does not include reading their text, while `recalculate` parses them for the graph; the columns of read
plus calculation compare the two paths from the file. Peak memory is the whole process in both (the workbook
read, or the document loaded, and the calculation).

| Book | sheetrs calculation | Office `calculateAll` | Ratio | sheetrs read + calculation | Office load + `calculateAll` | Ratio | sheetrs peak | Office peak | Ratio |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `PT2026` | 3.39 s | 1.70 s | 2.00 | 5.85 s | 10.11 s | 0.58 | 311 MiB | 1605 MiB | 0.19 |
| `TC2025` | 5.97 s | 2.63 s | 2.28 | 9.29 s | 13.43 s | 0.69 | 409 MiB | 1865 MiB | 0.22 |
| `usuario 4` | 1.75 s | 0.65 s | 2.69 | 2.79 s | 5.23 s | 0.53 | 126 MiB | 1062 MiB | 0.12 |
| `usuario 5` | 3.35 s | 1.09 s | 3.08 | 4.90 s | 8.10 s | 0.61 | 172 MiB | 1477 MiB | 0.12 |
| `usuario 10` | 1.72 s | 0.66 s | 2.62 | 2.77 s | 5.17 s | 0.53 | 129 MiB | 1046 MiB | 0.12 |
| `usuario 21` | 1.73 s | 0.65 s | 2.66 | 2.77 s | 5.14 s | 0.54 | 120 MiB | 1050 MiB | 0.11 |
| `usuario 26` | 3.36 s | 1.00 s | 3.36 | 4.91 s | 7.96 s | 0.62 | 177 MiB | 1469 MiB | 0.12 |
| `usuario 42` | 3.37 s | 1.00 s | 3.37 | 4.92 s | 7.96 s | 0.62 | 179 MiB | 1474 MiB | 0.12 |
| `usuario 61` | 3.36 s | 1.03 s | 3.28 | 4.91 s | 8.22 s | 0.60 | 180 MiB | 1472 MiB | 0.12 |

The calculation alone takes sheetrs 2.0 to 3.4 times what `calculateAll` takes the office; from the file, read
and calculation take 0.53 to 0.69 of the office's load and calculation, and the peak memory is 0.11 to 0.22 of
the office's. Without the graph, which `calculateAll` has already built when the document loaded, the evaluation
of `PT2026` and `TC2025` is 2.52 s and 4.61 s, 1.5 and 1.8 times the office's.
