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

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The time of the books of `motor usuario` is 25–26 % of the office, above the goal of 15 %: reading takes 1.0 s, the flow 1.8 s and writing 1.1 s of 3.8 s in `usuario 5`. | M7 | Writing with the fastest compression level takes 0.5 s less but makes the file 55 % larger (11.0 MB to 17.1 MB), far over the 5 % limit of the output size, so it is not an option; the goal has to come from reading and calculation. |
| The peak memory of `TC2025` is 16 % of the office (473 MB), above the goal of 15 %; that of `PT2026` (343 MB) is below it. | M7 | The peak is the graph built for hiding rows (about 145 MB in `PT2026`, 185 MB in `TC2025`, held until the first deletion) on top of the model (115 MB after the read), and in `TC2025` the graph built again for the last calculation (+55 MB). Compacting the texts of the formulas that a deletion wrote again (70 MB and 105 MB unread at the end) left the peak as it was, because the peak is reached before the deletions. |
| The graph of reads is built again after the deletions, and each formula is read again to do it. | M7 | A deletion already reads and adjusts the formulas it changes; giving their reads to the graph is a change of the planner. |
