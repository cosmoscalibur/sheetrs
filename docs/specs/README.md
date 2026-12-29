# Specifications

Behaviour of `LibreOffice` 26.8 that sheetrs reproduces and that no public specification
states, grouped as the crates are. Each page lists its observations with the test that
shows them, and its open defects: differences between sheetrs and the oracle that are known
and not fixed. Every such difference is a defect.

An open defect is a row of the table of its page with its stage, the layer that owns the behaviour (formula engine,
operations, XLSX reader, ... and, in parentheses, the version for the defects left open for that version or deferred to a later one), what it depends on and why it is open; a fixed
defect is deleted, not relabelled. The maintainer set this form on 2026-11-23.

| Area | Crate | Covers |
| --- | --- | --- |
| [`model/`](model/) | `sheetrs-core` | What a cell holds, dates, storage limits: whatever does not depend on a file format |
| [`io/`](io/) | `sheetrs-io` and the readers | Behaviour common to formats goes in `io/`, behaviour of one format in `io/<format>/` |
| [`io/xlsx/`](io/xlsx/) | `sheetrs-xlsx` | Values, workbook, cell placement, formulas and writing of XLSX |
| [`io/ods/`](io/ods/) | `sheetrs-ods` | Values, workbook, cell placement and formulas of ODS |
| [`io/csv/`](io/csv/) | `sheetrs-csv` | Fields, dates and writing of delimited text |
| [`formulas/`](formulas/) | `sheetrs-testkit` and the formula crates | The text of formulas and what they calculate |
| [`lint/`](lint/) | `sheetrs-lint` | The rules of the linter, what each reports and the data it reads from the model |
| [`ops/`](ops/) | `sheetrs-testkit` and the planner | Operations applied to a workbook |
| [`formulas/profile.md`](formulas/profile.md) | the formula crates | Time and memory of parsing, printing and calculating the formulas of the books of production, against `calculateAll` of the office |
| [`performance.md`](performance.md) | the flow of production | The goal for time and memory, the guard against regressions and where the time goes |

A page belongs to the lowest area whose crate owns the behaviour: a limit of the store is a
`model/` page even when a format triggers it. A behaviour that holds for several formats moves
up to the area they share when the second format shows it.
