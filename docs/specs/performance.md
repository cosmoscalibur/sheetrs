# Performance

The goal for the flow of production, on the private books of production, is that time and peak
memory are at most 15 % of what the office takes (`UNO`, `LibreOffice` 26.8) for the same flow. The
flow is `bench_production` (`crates/sheetrs-ops/examples/bench_production.rs`): read, the operations
that the book needs, calculation, write. A book that is not a workbook of production only goes
through read, calculation and write.

## Output size

The size of the file that the flow writes is a constraint, not a variable to trade: a change that
makes the output of a book more than 5 % larger than the accepted size does not go in, whatever it
saves in time or memory, because the files are stored and storage is billed. Compression level,
dictionary sharing and any other way of paying for speed with bytes are inside this limit.

XLSX export writes each formula of a shared group as the text of its cell, as `LibreOffice` does, so
that the office shows on opening what was written. The flow of production writes 0.55 % (`PT2026`) and
0.56 % (`TC2025`) more bytes and takes about 1 % longer. A compiled artifact that writes a book whose
shared formulas no operation wrote out is above the 5 % limit against the size with shared groups:
`PT2026` 15.5 to 21.1 MB and 6.2 to 7.9 s, `TC2025` 22.5 to 28.1 MB and 8.1 to 9.9 s.

## Size of the binaries

The 5 % of the previous section applies to the output file. The size of the binary carries the tables of the order of
texts and the table of locales, and it is reviewed in the optimization stage. The base is the build of `8e993ef`, before
those tables.

Release builds for `wasm32-wasip1` (bytes of the file) and for `x86_64` (bytes of the file, `size -A` for the sections):

| Build | `sheetrs.wasm` | `sheetrs-runtime.wasm` | `sheetrs` / `.text` / `.rodata` | `sheetrs-runtime` |
| --- | --- | --- | --- | --- |
| `8e993ef`, before the tables | 6 611 227 | 5 267 096 | 9 780 272 / 5 276 192 / 849 084 | 8 035 424 |
| with the tables | 7 509 010 (+13.6 %) | 6 163 530 (+17.0 %) | 11 375 416 / 5 615 152 / 1 317 228 | 9 631 904 |
| with link-time optimisation, Rust 1.99 | 8 227 196 | 6 708 713 | 10 877 424 / 6 723 350 / 1 341 952 | 9 017 776 |

The percentages are over the size of `8e993ef`. The weights of each locale are the edits that make its sequence from
the root's, with the order of the ideographs; an order is numbered once, when the first text that needs it is compared.

A comparison of two texts (`A<B` evaluated, release build, medians of runs) in `en_US`: 218 to 238 ns for 20 words
of ASCII, and 396.6 ns for 144 pairs of 12 words with non-ASCII letters, 6 runs interleaved with the build that
allocated a text for each letter that is not ASCII (932.5 ns). The comparison reuses the buffers of the thread,
looks up the ASCII characters in a table of 128 entries, folds the letters of a text one by one without building a
text, and looks for a composition of a letter and a mark only before a character that is not ASCII. The search of the
order of a locale (`order_of`) is linear over the locales of the table: it measured 837 to 859 ns for `shown_text`,
against 889 to 1 044 ns for a binary search.

## Guard against regressions

`docs/specs/performance-budget.tsv` has, for each book of the rounds of `scripts/bench-production.sh`,
what the office took (`uno_ms`, `uno_mb`, measured once) and the most that sheetrs may take
(`budget_ms`, `budget_mb`): the least time and the greatest peak of the last accepted round, with a
margin of 10 % in time (the machine drifts by up to 8 % between sessions) and 3 % in memory. The
size of the output (`out_bytes`, the accepted round) has a budget of 5 % over it (`budget_bytes`).

```bash
scripts/bench-production.sh sheetrs <round> 7 7    # sheetrs alone, with the books of the seed 7
scripts/bench-production.sh check <round>          # fails when a book is over its budget
```

`check` also prints the size against the accepted one and the share of the office that each book takes, which is the distance to the
goal. A change that lowers a figure lowers its budget in the same commit, so the budget only goes
down until it reaches the goal. The books are private, so the guard runs on the machine of whoever
changes the flow and not in GitHub CI.

## Where the time goes

Sampled with `scripts/profile.sh` (see [CONTRIBUTING.md](../../CONTRIBUTING.md)) on the production
flow of `TC2025` after the changes of this page: shares of the CPU time of all threads, inclusive of
what each step calls.

| Step | Share | What it does |
| --- | --- | --- |
| Deleting columns (`lines::scan_part`) | 27.3 % | Reads, rewrites (`adjust`) and prints again the text of every formula that reads the columns; two threads |
| Calculation (`Resolution::calculate`) | 19.9 % | Evaluates each formula that is due |
| Reading the sheets (`parse_worksheet`) | 15.4 % | Parallel reader |
| Reading the text of formulas (`formula::parse`) | 14.8 % | Called by the deletion, by the graph and by the calculation |
| Building the graph of reads (`Graph::of`) | 13.2 % | Mostly `parse` (10.9 %); built twice, before the first calculation and after the deletions |
| Writing | 5–6 % | In small books the compression (zlib) is 10 % |

## Changes and what they gave

Measured on the same session against the build before each change, with the output of every book
compared byte by byte:

| Change | Time | Peak memory |
| --- | --- | --- |
| The scan that cuts the blocks of a sheet with `memchr` (the regression of the reader since the first reader) | `TC2025` read −0.5 s | none |
| Each rectangle that formulas read once in the graph, and the walk over rectangles | `TC2025` −5.6 %, `usuario 5` −7.5 %, `usuario 4` −8 % | −22 % in `TC2025`, −25 % in `usuario 5` |
| Two threads read the formulas that a deletion rewrites | `TC2025` −18 %, `PT2026` −17 % | +3 % |
| Two threads read what the formulas read, to build the graph | `TC2025` −22 %, `usuario 5` −13 % | +4 % |
| Shared formulas written out in batches of 16 columns that share one text buffer, when a conversion to values needs them as text | none | −8 % in `PT2026` (398 to 367 MB), −2 % in `TC2025` (483 to 472 MB) |
| The attributes of a `<c>` and of an `<f>` element are read in one pass, and each value is resolved only when it is used | read `PT2026` −10.9 %, `TC2025` −9.7 %, `usuario 5` −7.2 % (interleaved A/B); total −1.0 % to −1.8 % | none |
| `lexical::compiles` and the scanner behind it reuse their buffers on each thread, and `well_formed` compares the names of the attributes of an element before it asks `quick_xml` to check them | read `TC2025` −5.4 %, `usuario 5` −5.1 %, `PT2026` −2.4 % (interleaved A/B); total `usuario 5` −3.2 % | none |
| An entry of the graph of 24 bytes (the extent of array formulas in a table of its own) and an index of cells of 12 bytes | none (interleaved A/B: +0.2 % and +1.6 %, the control book +1.7 %) | −0.6 % in `PT2026`, −0.5 % in `TC2025`; the memory the first graph keeps drops 19 MB and 15 MB |
| The graph keeps the parsed expression of at most 1024 shared groups at a time | none (interleaved A/B: −0.3 % and +1.1 %, within the 2 % noise of a control book) | −7.6 % in `PT2026` (369 to 341 MB), −3.1 % in `TC2025` (481 to 466 MB) |
| Names are compared without building their upper case, and an ASCII letter takes a direct path to it | flow `PT2026` −13 %, `TC2025` −18 %; adding, deleting and renaming −25 % to −45 % (interleaved A/B) | none measured |
| The detection of the manifest walks the formulas once for all sheets, and `sheetrs run` without input values detects the outputs only | `manifest` `PT2026` 18.7 to 4.0 s, `TC2025` 33.7 to 6.6 s; `run` 23.0 to 5.8 s and 40.5 to 8.7 s | none measured |
| A deletion follows each formula through its edits once | flow `PT2026` −5 %, `TC2025` −5 % (interleaved A/B) | none measured |
| Release builds with link-time optimisation and one code generation unit | operations flow −7 %, `sheetrs run` −5 %, compiled artifact −1 % (interleaved A/B); `sheetrs` 16 233 904 to 10 877 424 bytes; a test build of the whole workspace with it takes about 34 minutes instead of 6 | none measured |

The peak of the calculation phase of `formula_phases` on `TC2025` has two levels from run to run of the
same build, about 444 MB and about 460 MB (the resident set after the phase about 200 MB and about 255 MB):
the threads that read the formulas and calculate allocate in arenas of the allocator of their own, and how
the memory they free is reused changes with the order in which they run. In an interleaved A/B of the builds of `6c4c891` and `8074422`, the first reached the higher level in 3 of 11
runs and the second in 4 of 10, with the same lower level (medians 444.6 and 445.4 MB), and with
`MALLOC_ARENA_MAX=1` both stay at the lower level (medians 446.1 and 443.2 MB over 6 runs each), so a
difference of about 14 MB (3 %) between two single runs is that change of level. A comparison of peaks of this phase takes the median of
several interleaved runs, never one run of each.

Not done, with the reason: the graph is already built once for hiding rows, the conversions and the
first calculation, and once after the deletions (a count of the builds, 2); 94 % of the formulas that
a deletion reads have to be rewritten (849 431 read, 796 894 changed in `TC2025`), so reading only the
affected ones saves at most 6 % of that step; keeping the parsed formulas for the graph, the
calculation and the deletion costs about 1.8 KB for each formula (905 MB in `usuario 5`, 1.8 GB in
`PT2026`), which is five times the memory of the flow, for a share of at most 11 % of the CPU time.

## Accepted limits

The maintainer accepted these figures. The guard (`scripts/bench-production.sh check`) fails
a change that makes a book slower, larger in memory or larger in its output than the budget of
its row in `performance-budget.tsv`, so each of them can only improve.

| Limit | Figure | Why it stays |
| --- | --- | --- |
| Peak memory of `TC2025` | 16 % of the office (464 MB), over the goal of 15 %; `PT2026` is at 13 % | Accepted by the maintainer. The peak is the graph built for hiding rows (about 170 MB, held until the first deletion) on top of the model (115 MB after the read), and in `TC2025` the graph built again for the last calculation (+55 MB), which the calculation after the deletions needs. Compacting the formula texts that a deletion wrote again left the peak as it was, because it is reached before the deletions. |
| Time of the books of `motor usuario` | 25–27 % of the office, over the goal of 15 % | Not a point of pain for the maintainer. Writing with the fastest compression takes 0.5 s less but makes the file 55 % larger, over the 5 % limit of the output size. |
| Time of the read of `TC2025` and `usuario 5` | 0.24 s and 0.18 s over the reader before the XLSX read fix of 23 November | What remains is spread in pieces of 1 % to 6 % of the read (the scanner of `compiles`, `well_formed`, `calls_any`, decoding), none worth more than 0.05 s alone. |
| The graph built again after the deletions | 0.33 s in `PT2026`, 0.65 s in `TC2025` | The last calculation needs it. Giving it the reads of the deletion saves only the reading of the texts. |
| Dynamic arrays in one sheet | The time grows in proportion to the arrays: 6 ms for 2 000 `SEQUENCE(2)` stacked in a column, 58 ms for 20 000 and 123 ms for 40 000 (release build, `Options::all`, first spill of each in a calculation of everything), see the table below | The peak memory is 3 % to 6 % over the one before the change (`SpillIndex`, the area maps of the graph), 7.1 MB against 6.9 MB at 2 000 arrays. A workbook with that many dynamic arrays is not among the books measured. |

Dynamic arrays in one sheet, the first calculation of everything of a sheet of `SEQUENCE(2)` arrays one cell apart from
each other (`cargo run --release -p sheetrs-calc --example dynamic_arrays -- <count> <column|row> <runs>`; median of 15 runs,
two rounds interleaved, in the container; peak is `VmHWM` of the process), before (`e56df8b`) and after the change that makes
the questions about the areas of the arrays cost the same whatever their number:

| Arrays | Layout | Before | After | Peak before | Peak after |
| --- | --- | --- | --- | --- | --- |
| 1 | column | 0.09–0.11 ms | 0.10–0.11 ms | 5.8 MB | 5.7–5.8 MB |
| 10 | column | 0.11–0.15 ms | 0.10–0.11 ms | 5.6–5.9 MB | 5.7–5.8 MB |
| 100 | column | 1.3–1.4 ms | 0.33–0.34 ms | 5.8 MB | 5.9 MB |
| 500 | column | 28 ms | 2.0 ms | 6.1 MB | 6.3–6.4 MB |
| 1 000 | column | 159–164 ms | 3.5–3.7 ms | 6.4–6.5 MB | 6.7–6.8 MB |
| 2 000 | column | 1.05 s | 6.3–7.0 ms | 6.8–6.9 MB | 7.1 MB |
| 2 000 | row | 1.49–1.51 s | 6.8–7.1 ms | 7.7 MB | 8.2–8.3 MB |
| 5 000 | column | 14.7–14.9 s (1 run) | 15 ms | 7.9–8.1 MB | 9.0 MB |
| 20 000 | column | not run | 58 ms | not run | 21 MB |
| 20 000 | row | not run | 57 ms | not run | 32 MB |
| 40 000 | column | not run | 123 ms | not run | 30 MB |

Before the change the time went with more than the square of the arrays (`spill_blocked` read the areas of every dynamic array of the sheet
for each array, and looked each up by a scan) and the writes of the spills sealed the columns of the sheet once for each array.

## Optimization candidates

Optimization of the compiled workbook and measurements that the changes above left, none of them a defect of the
compiler (whose acceptance is that it gives what the flow without compiling gives).

| Candidate | What it needs |
| --- | --- |
| A workbook with one `INDIRECT` or `OFFSET` in the cone of the outputs is not pruned at all, and the detected manifest makes every formula an output. | A measure of how much a real workbook gains from keeping only the cells that those functions can reach (the rectangle of their base reference plus the offsets that the constants of the formula allow). |
| A place rectangle (`ROW(A:A)`, `ROWS(Aux!A1:A100000)`) keeps the cells it holds, constants included, though only the sheet and the formulas are needed. | `Cone::places` of `sheetrs-calc` saying which call named each rectangle, so that only `ISFORMULA` and `FORMULA` keep cells. |
| The index that finds the formulas that read a cell is built when the first input changes, which costs time and memory proportional to the rectangles. | Whether storing the index in the payload pays for its size. |
| The formula of each cell is stored as its text, so a workbook whose file shares one formula over many cells is larger in the compiled form. | A form that stores the formula once with its cells, or in R1C1; whether the rewrite when loading pays. |
| A query for the formulas that read a cell looks through every rectangle of 64 or more columns one by one. | An index that holds wide rectangles; none of the books measured has more than a few. |
| In `TC2025` the time of the production flow is about 4 % longer between `24a84da` and `cbbcf08` (medians 15.7 s to 16.4 s in 7 interleaved rounds, and 14.7 s to 15.4 s in 3 more; `PT2026`, the peak of memory and the output bytes do not change). The only file of the range that changes the result of the comparison is `crates/sheetrs-core/src/locale.rs`, whose change only simplifies `Locale`, and no function of localization is in the profile, so it may be the layout of the binary and not a change of the code, as the two levels of the peak of the calculation are. | Interleaved rounds of at least ten pairs by phase, `perf stat` of instructions against cycles, and a build that only moves the code, to tell the layout from a real effect. Postponed to the next review of optimization. |
| Links of a column of running totals (`SUM($A$1:A_n)`) grow with the square of the rows, and each formula is read twice, in the graph and in its calculation. | Keeping the links of a range once, as intervals, and calculating by levels; the gain on the production books. |
| The cells of a range, the names and the formulas are copied or read again for each formula that calculates them: a lookup copies its range to compare it, `ROW` and `COLUMN` of a whole column build the vector of all their positions, a text pattern is turned to lower case for each cell compared, `FORMULA` prints the formula each time, `UNIQUE` keeps a key of text for each cell of its span, `TEXTJOIN` that keeps empty cells expands a whole column to every row, `CONCAT` and `TEXTJOIN` copy the range before joining, and the names are looked up, parsed and compiled at each calculation. | Reading the cells of a range without copying them and compiling a name once; the gain on the production books. |
| A formula that reads a chain of more than 1100000 formulas is an error of the recalculation (`ChainTooLong`), more than the rows of a column and within the stack of 2 GiB of the calculation. | Calculating by levels, and the limit of the office on a chain, which is not measured. |
| Time and peak memory against UNO on Windows, macOS and WebAssembly; the guard failing by threshold per platform; the full calculation of the `motor usuario` books besides the calculation on opening. | The UNO of the containers of each platform. |

## Profile of the operations

Each operation of the flow measured alone on the two books of production that have a plan
(`PT2026` and `TC2025`; the books of `motor usuario` only go through read, calculation and
write), with `DETAIL=1` on both sides: `bench_production` applies the plan one operation at a time
and then the operations that the plan has not (a replacement of the key header in the
formulas and texts of the table, a copy of the used range of the table pasted at its right, a name
of the workbook added and deleted, and a rename of the table sheet); `production_uno.py` applies
the same plan, written by `bench_production`, through the public API of `LibreOffice` 26.8. The
peak of each operation is the high-water mark of the resident set, reset before it: of the
process for sheetrs, of the office and its script for UNO, so both hold the whole workbook. One
run of each, in the container of the project (2 CPU), on 28 December 2026.

### Where each operation goes

- Replacing formulas by values costs its own calculation first: 3.8 s and 5.9 s of sheetrs
  calculate the formulas that the file left stale, which the office calculates while it loads, so its
  calculation before the conversion only takes the formulas made dirty since.
- Both sides hide every run of rows with one operation, and delete the columns of one sheet at a time.
- Adding and deleting a name look for the formulas that read a name in the text of every formula
  of the workbook, 0.2 s to 0.5 s; the office answers in 0.1 s to 0.2 s.
- The rename of a sheet is the operation of the largest peak of sheetrs (506 MB and 747 MB): it reads
  and prints again every formula that names the sheet, where the office changes the name in 1 ms.
  The replacement and the copy read the text of each formula of the range too.

### Contrast with LibreOffice

Time in milliseconds and peak in MB of each operation, and the share of the office that sheetrs
takes; the deletion of columns adds the times of its seven sheets and gives the greatest of their
peaks. The calculation before converting has no peak of sheetrs (the run does not record
one for it), and the rename has no share of time because the office takes 1 ms.

| Operation | Book | sheetrs ms | UNO ms | Time | sheetrs MB | UNO MB | Peak |
| --- | --- | --- | --- | --- | --- | --- | --- |
| Delete columns | `PT2026` | 4 407 | 5 732 | 77 % | 360 | 2 506 | 14 % |
| Delete columns | `TC2025` | 5 914 | 8 473 | 70 % | 429 | 2 806 | 15 % |
| Hide rows | `PT2026` | 1 102 | 3 294 | 33 % | 341 | 1 591 | 21 % |
| Hide rows | `TC2025` | 1 839 | 3 467 | 53 % | 436 | 1 862 | 23 % |
| Calculation before converting | `PT2026` | 3 788 | 885 | 428 % | — | 1 602 | — |
| Calculation before converting | `TC2025` | 5 948 | 768 | 774 % | — | 1 872 | — |
| Convert to values | `PT2026` | 2 494 | 1 507 | 165 % | 386 | 1 615 | 24 % |
| Convert to values | `TC2025` | 2 897 | 1 728 | 168 % | 488 | 1 886 | 26 % |
| Find and replace | `PT2026` | 562 | 89 | 631 % | 380 | 2 506 | 15 % |
| Find and replace | `TC2025` | 1 053 | 195 | 540 % | 550 | 2 806 | 20 % |
| Copy and paste | `PT2026` | 655 | 461 | 142 % | 371 | 2 535 | 15 % |
| Copy and paste | `TC2025` | 1 063 | 818 | 130 % | 550 | 2 809 | 20 % |
| Add a name | `PT2026` | 275 | 81 | 340 % | 284 | 2 535 | 11 % |
| Add a name | `TC2025` | 409 | 198 | 207 % | 396 | 2 809 | 14 % |
| Delete a name | `PT2026` | 327 | 81 | 404 % | 284 | 2 535 | 11 % |
| Delete a name | `TC2025` | 521 | 115 | 453 % | 396 | 2 809 | 14 % |
| Rename a sheet | `PT2026` | 183 | 1 | — | 506 | 2 535 | 20 % |
| Rename a sheet | `TC2025` | 291 | 1 | — | 747 | 2 809 | 27 % |

The peak of memory of every operation is at most 27 % of the office's. Deleting columns takes 77 % and 70 % of the
office's time and hiding rows 33 % and 53 %; the calculation before the conversion is the
calculation on load that the office does inside its load, so it is not a cost the office avoids. The
whole flow, read and write included, takes 13.6 s against 25.8 s in `PT2026` and 19.3 s against 34.5 s
in `TC2025` (53 % and 56 %).

## Open defects

The figures of time, memory and size of files and binaries are reviewed in 0.5.1
([issue 151](https://github.com/cosmoscalibur/sheetrs/issues/151)).

| Defect | Figure | Depends on |
| --- | --- | --- |
| The production flow of the books of `dump` is over the budget of its time and far from the goal of 15 % of the office. | 13.6 s against a budget of 10.2 s in `PT2026`, 19.3 s against 13.9 s in `TC2025`; the deletion of columns and the calculations are its largest steps. | Reducing the text that a deletion parses and prints again, and the time of the calculation. |
| A compiled artifact that writes a book whose shared formulas no operation wrote out is above the 5 % limit of the output size and slower than with shared groups. | `PT2026` 15.5 to 21.1 MB and 6.2 to 7.9 s; `TC2025` 22.5 to 28.1 MB and 8.1 to 9.9 s. | Writing shared formulas that the office reads with the values written. |
| The WebAssembly binaries grew with the tables of the order of text. | +13.5 % and +16.9 % over `8e993ef`. | A smaller form of the tables. |
| A test build of the whole workspace with link-time optimisation takes long. | About 34 minutes, against 6 without it. | A profile for tests without it, or less code per unit. |
