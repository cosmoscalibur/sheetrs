# Input and output

Pages here describe behaviour common to several formats; the lexical rules they share are in
`sheetrs-io`. Behaviour of one format is in its folder: [`xlsx/`](xlsx/), [`ods/`](ods/) and
[`csv/`](csv/).

Whatever two formats read differently stays in each folder: the same text is a number in one
format and not in another, and a year before 1 counts differently in each.

## Profile

Opening an XLSX book of production and saving it as XLSX and as ODS, against the office doing the same through
UNO, on the two books of `dump` of `scripts/bench-production.sh`. `open_save` (`crates/sheetrs-ops/examples/open_save.rs`)
times `read`, `write_xlsx` and `write_ods` of one process; `open_save_uno.py` (`crates/sheetrs-testkit/oracle`) times
`loadComponentFromURL` and `storeToURL` with the filters `Calc MS Excel 2007 XML` and `calc8` in a headless
LibreOffice 26.8. The peak of a phase is the high-water mark of the resident set, reset before the phase, so it holds
the workbook read or the document loaded; the office's is `soffice.bin` plus the script. Least time of three runs of
sheetrs and two of the office, greatest peak, one machine, in the container of the project (2 CPUs, 4 GiB):

| Book | Read | Office load | Ratio | Write XLSX | Office store XLSX | Ratio | Write ODS | Office store ODS | Ratio | Peak | Office peak | Ratio |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `PT2026` | 2.41 s | 8.34 s | 0.29 | 2.00 s | 11.52 s | 0.17 | 4.28 s | 8.58 s | 0.50 | 130 MiB | 1951 MiB | 0.07 |
| `TC2025` | 3.30 s | 10.61 s | 0.31 | 2.48 s | 15.97 s | 0.16 | 6.16 s | 11.92 s | 0.52 | 188 MiB | 2609 MiB | 0.07 |

Writing ODS takes sheetrs about twice what writing XLSX takes, and is the phase nearest to the office's.
