# Clean-room rules

The goal is both methodological (behaviour is specified and verified from the
outside) and legal (no work derived from LibreOffice source code, which is
MPL-2.0).

## Allowed sources

- ECMA-376 / ISO 29500 (OOXML) and OASIS ODF 1.3 / 1.4, including OpenFormula.
- Microsoft's public open specifications of the Compound File Binary format (MS-CFB) and of
  the Office VBA file format (MS-OVBA), which describe the container of an XLSX macro
  project.
- Public papers and documentation of the linters whose rules are reproduced
  (PerfectXL and ExceLint).
- Unicode public data (for example CLDR) for locale tables.
- The LibreOffice binary, as a black-box oracle driven through its public UNO
  API. Its source code is never read.

## Not allowed

- Reading, copying or porting LibreOffice source code, including snippets
  found in forums, issues or code review tools.
- Committing private workbooks or content derived from them. Private
  workbooks are referenced by an external path and used only to characterize
  behaviour locally; reports contain aggregates, never cell content.

## Provenance

Every behavioural rule that is not stated in a public specification records
where it came from: the specification section, or the oracle case that showed
it. Oracle observations and their open defects are in [specs](specs/README.md), grouped
as the crates are.

A number is compared with the oracle's to the bit. The only exceptions are the functions of
`crates/sheetrs-testkit/data/numeric_tolerances.tsv`, which may differ by the units of the last place
that each row says (up to 25 for an exception recorded for one input); each is recorded in
[numeric-exceptions.md](numeric-exceptions.md) with its case, observed difference and cause, and needs maintainer
approval.

## Oracle configuration

The oracle runs in a container (`ci/Dockerfile`) in the `C.UTF-8` locale, with a dedicated
LibreOffice user profile, so that results do not depend on the developer's machine or settings. Any LibreOffice option that can change
a result (locale, separators, iteration, precision as shown, case sensitivity,
search criteria, wildcards or regular expressions) is set explicitly by the
test case.
