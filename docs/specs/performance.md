# Performance

The goal for the flow of production, on the private books of production, is that time and peak
memory are at most 15 % of what the office takes (`UNO`, `LibreOffice` 26.8) for the same flow. The
flow is `bench_production` (`crates/sheetrs-ops/examples/bench_production.rs`): read, the operations
that the book needs, calculation, write. A book that is not a workbook of production only goes
through read, calculation and write.

## Guard against regressions

`docs/specs/performance-budget.tsv` has, for each book of the rounds of `scripts/bench-production.sh`,
what the office took (`uno_ms`, `uno_mb`, measured once) and the most that sheetrs may take
(`budget_ms`, `budget_mb`): the least time and the greatest peak of the last accepted round, with a
margin of 10 % in time (the machine drifts by up to 8 % between sessions) and 3 % in memory.

```bash
scripts/bench-production.sh sheetrs <round> 7 7    # sheetrs alone, with the books of the seed 7
scripts/bench-production.sh check <round>          # fails when a book is over its budget
```

`check` also prints the share of the office that each book takes, which is the distance to the
goal. A change that lowers a figure lowers its budget in the same commit, so the budget only goes
down until it reaches the goal. The books are private, so the guard runs on the machine of whoever
changes the flow and not in GitHub CI.

## Where the time goes

Sampled with `scripts/profile.sh` (see [CONTRIBUTING.md](../../CONTRIBUTING.md)) on the production
flow of `TC2025`: shares of the CPU time of all threads, inclusive of what each step calls.

| Step | Share | What it does |
| --- | --- | --- |
| Deleting columns (`lines::change_span`, `delete_runs`) | 17.6 % | Reads, rewrites (`adjust`) and prints again the text of every formula that reads the columns |
| Calculation (`Resolution::calculate`) | 16.6 % | Compiles each formula by reading its text (`parse`), then evaluates |
| Reading the sheets (`parse_worksheet`) | 12.7 % | Parallel reader; `lexical::compiles` per formula is part of it |
| Building the graph of reads (`Graph::of`) | 8.7 % | 4.6 % for hiding rows (`formulas_that_read_rows`), 2.6 % for the calculation |
| Finding the formulas that read a cell (`Graph::next_read`) | 7.7 % | A linear walk over the index of reads, filtered by row, for the rectangles of many columns |
| Reading the text of formulas (`formula::parse`) | 11.3 % | Called by deleting, by the graph and by the calculation: each of them reads the same text again |
| Writing | 5.4 % | |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The time is 18 % to 35 % of the office and the peak memory 10 % to 20 %: above the goal of 15 %, except the memory of the small books. | M7 | The steps above, in the order of their share. |
| The text of a formula is read again by each step that needs its structure (the graph, the calculation, the rewrite of a deletion and the print that follows it). | M7 | A reading kept between steps, or references that a deletion does not rewrite. |
| Hiding rows builds a graph of reads of its own. | M7 | The graph of the calculation is kept between operations; the one of `formulas_that_read_rows` is not that one. |
