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
| The scan that cuts the blocks of a sheet with `memchr` (the regression of the reader since M1) | `TC2025` read −0.5 s | none |
| Each rectangle that formulas read once in the graph, and the walk over rectangles | `TC2025` −5.6 %, `usuario 5` −7.5 %, `usuario 4` −8 % | −22 % in `TC2025`, −25 % in `usuario 5` |
| Two threads read the formulas that a deletion rewrites | `TC2025` −18 %, `PT2026` −17 % | +3 % |
| Two threads read what the formulas read, to build the graph | `TC2025` −22 %, `usuario 5` −13 % | +4 % |
| Shared formulas written out in batches of 16 columns that share one text buffer, when a conversion to values needs them as text | none | −8 % in `PT2026` (398 to 367 MB), −2 % in `TC2025` (483 to 472 MB) |
| The attributes of a `<c>` and of an `<f>` element are read in one pass, and each value is resolved only when it is used | read `PT2026` −10.9 %, `TC2025` −9.7 %, `usuario 5` −7.2 % (interleaved A/B); total −1.0 % to −1.8 % | none |
| `lexical::compiles` and the scanner behind it reuse their buffers on each thread, and `well_formed` compares the names of the attributes of an element before it asks `quick_xml` to check them | read `TC2025` −5.4 %, `usuario 5` −5.1 %, `PT2026` −2.4 % (interleaved A/B); total `usuario 5` −3.2 % | none |
| An entry of the graph of 24 bytes (the extent of array formulas in a table of its own) and an index of cells of 12 bytes | none (interleaved A/B: +0.2 % and +1.6 %, the control book +1.7 %) | −0.6 % in `PT2026`, −0.5 % in `TC2025`; the memory the first graph keeps drops 19 MB and 15 MB |
| The graph keeps the parsed expression of at most 1024 shared groups at a time | none (interleaved A/B: −0.3 % and +1.1 %, within the 2 % noise of a control book) | −7.6 % in `PT2026` (369 to 341 MB), −3.1 % in `TC2025` (481 to 466 MB) |

Not done, with the reason: the graph is already built once for hiding rows, the conversions and the
first calculation, and once after the deletions (a count of the builds, 2); 94 % of the formulas that
a deletion reads have to be rewritten (849 431 read, 796 894 changed in `TC2025`), so reading only the
affected ones saves at most 6 % of that step; keeping the parsed formulas for the graph, the
calculation and the deletion costs about 1.8 KB for each formula (905 MB in `usuario 5`, 1.8 GB in
`PT2026`), which is five times the memory of the flow, for a share of at most 11 % of the CPU time.

## Accepted limits

The maintainer closed M7 with these figures. The guard (`scripts/bench-production.sh check`) fails
a change that makes a book slower, larger in memory or larger in its output than the budget of
its row in `performance-budget.tsv`, so each of them can only improve.

| Limit | Figure | Why it stays |
| --- | --- | --- |
| Peak memory of `TC2025` | 16 % of the office (464 MB), over the goal of 15 %; `PT2026` is at 13 % | Accepted by the maintainer. The peak is the graph built for hiding rows (about 170 MB, held until the first deletion) on top of the model (115 MB after the read), and in `TC2025` the graph built again for the last calculation (+55 MB), which the calculation after the deletions needs. Compacting the formula texts that a deletion wrote again left the peak as it was, because it is reached before the deletions. |
| Time of the books of `motor usuario` | 25–27 % of the office, over the goal of 15 % | Not a point of pain for the maintainer. Writing with the fastest compression takes 0.5 s less but makes the file 55 % larger, over the 5 % limit of the output size. |
| Time of the read of `TC2025` and `usuario 5` | 0.24 s and 0.18 s over the reader before the XLSX read fix of 23 November | What remains is spread in pieces of 1 % to 6 % of the read (the scanner of `compiles`, `well_formed`, `calls_any`, decoding), none worth more than 0.05 s alone. |
| The graph built again after the deletions | 0.33 s in `PT2026`, 0.65 s in `TC2025` | The last calculation needs it. Giving it the reads of the deletion saves only the reading of the texts. |

## Optimization candidates (M8)

Optimization of the compiled workbook and measurements that M7 left, none of them a defect of the
compiler (whose acceptance is that it gives what the flow without compiling gives).

| Candidate | What it needs |
| --- | --- |
| A workbook with one `INDIRECT` or `OFFSET` in the cone of the outputs is not pruned at all, and the detected manifest makes every formula an output. | A measure of how much a real workbook gains from keeping only the cells that those functions can reach (the rectangle of their base reference plus the offsets that the constants of the formula allow). |
| A place rectangle (`ROW(A:A)`, `ROWS(Aux!A1:A100000)`) keeps the cells it holds, constants included, though only the sheet and the formulas are needed. | `Cone::places` of `sheetrs-calc` saying which call named each rectangle, so that only `ISFORMULA` and `FORMULA` keep cells. |
| The index that finds the formulas that read a cell is built when the first input changes, which costs time and memory proportional to the rectangles. | Whether storing the index in the payload pays for its size. |
| The formula of each cell is stored as its text, so a workbook whose file shares one formula over many cells is larger in the compiled form. | A form that stores the formula once with its cells, or in R1C1; whether the rewrite when loading pays. |
| A query for the formulas that read a cell looks through every rectangle of 64 or more columns one by one. | An index that holds wide rectangles; none of the books measured has more than a few. |
| Time and peak memory against UNO on Windows, macOS and WebAssembly; the guard failing by threshold per platform; the full calculation of the `motor usuario` books besides the calculation on opening. | The UNO of the containers of each platform. |

## Profile of M3

Each operation of the flow measured alone on the two books of production that have a plan
(`PT2026` and `TC2025`; the books of `motor usuario` only go through read, calculation and
write), with `DETAIL=1` on both sides: `bench_production` applies the plan one operation at a time
and then a replacement of the key header (`Code` by `Codigo`) in the formulas and texts of the
table, a copy of the used range of the table pasted at its right and a rename of the table
sheet; `production_uno.py` applies the same plan, written by `bench_production`, through the
public API of `LibreOffice` 26.8. The peak of each operation is the high-water mark of the
resident set, reset before it: of the process for sheetrs, of the office and its script for UNO,
so both hold the whole workbook. One run of each, in the container of the project (2 CPU), on
28 November 2026.

### Where each operation goes

- Replacing formulas by values costs its own calculation first: 3.0 s and 3.7 s of sheetrs
  calculate the 830 078 and 625 319 formulas that the file left stale, which the office calculated
  while it loaded (inside its `load` of 8.7 s and 10.4 s), so its calculation before the
  conversion only takes the formulas made dirty since.
- Deleting columns is the operation of the flow where sheetrs is furthest ahead of the office
  (42 % and 48 % of its time): the office moves the cells and the references of every formula of
  the workbook, sheetrs rewrites only the texts that read the columns.
- Hiding rows through the API sets `IsVisible` row by row (10 126 and 11 441 rows), which is
  what the 43 s and 55 s of the office measure; sheetrs hides each run at once, in 0.9 s and 1.5 s,
  close to what building the graph of reads takes alone (`graph_build`, 0.9 s and 1.6 s).
- The rename of a sheet is the operation of the largest peak of sheetrs (100 MB and 180 MB over the
  copy before it): it reads and prints again every formula that names the sheet, where the office
  keeps its formulas as tokens and only changes the name. The replacement and the copy read the
  text of each formula of the range too.

### Contrast with LibreOffice

Time in milliseconds and peak in MB of each operation, and the share of the office that sheetrs
takes; the deletion of columns adds its four sheets and gives the greatest peak.

| Operation | Book | sheetrs ms | UNO ms | Time | sheetrs MB | UNO MB | Peak |
| --- | --- | --- | --- | --- | --- | --- | --- |
| Delete columns | `PT2026` | 2 057 | 4 854 | 42 % | 355 | 2 507 | 14 % |
| Delete columns | `TC2025` | 2 917 | 6 136 | 48 % | 450 | 2 856 | 16 % |
| Hide rows | `PT2026` | 943 | 43 391 | 2 % | 333 | 1 593 | 21 % |
| Hide rows | `TC2025` | 1 547 | 54 920 | 3 % | 427 | 1 852 | 23 % |
| Calculation before converting | `PT2026` | 2 969 | 910 | 326 % | — | 1 597 | — |
| Calculation before converting | `TC2025` | 3 686 | 816 | 452 % | — | 1 856 | — |
| Convert to values | `PT2026` | 2 008 | 1 515 | 133 % | 378 | 1 618 | 23 % |
| Convert to values | `TC2025` | 2 213 | 1 741 | 127 % | 502 | 1 872 | 27 % |
| Find and replace | `PT2026` | 682 | 87 | 784 % | 375 | 2 508 | 15 % |
| Find and replace | `TC2025` | 1 256 | 195 | 644 % | 552 | 2 856 | 19 % |
| Copy and paste | `PT2026` | 692 | 501 | 138 % | 387 | 2 508 | 15 % |
| Copy and paste | `TC2025` | 1 301 | 794 | 164 % | 580 | 2 875 | 20 % |
| Rename a sheet | `PT2026` | 345 | 1 | — | 485 | 2 508 | 19 % |
| Rename a sheet | `TC2025` | 549 | 84 | 654 % | 757 | 2 875 | 26 % |

The peak of memory of every operation is at most 27 % of the office's, and the time of the two
operations that dominate the flow, hiding rows and deleting columns, is under half of it. The
conversion, the replacement, the copy and the rename take longer than in the office, by 0.2 s to
1.1 s each: what they share is reading the text of the formulas they touch, which the office keeps
read; they are candidates of M8 with the cache of parsed formulas that [the changes and what they
gave](#changes-and-what-they-gave) left out for its memory. The calculation before the conversion is
the calculation on load that the office does inside its `load`, so it is not a cost the office
avoids.
