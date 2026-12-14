# ODS external links

## Observations

| Behaviour | Test |
| --- | --- |
| The office shows a formula with the addresses of the documents it reads as the file writes them, so the documents of a formula are its quoted addresses before `#`, each once. | `lint_data_is_read_as_the_oracle_reads_it` (oracle) and `formulas_name_their_documents_by_address` in `sheetrs-ods` |
| A document is referred to by a formula that holds a quoted address followed by `#` (`['file:///tmp/a.ods'#$Sheet1.A1]`), in the grammars the tests use (`of:`, `oooc:` and none) and outside the text of the formula; the address is read with its doubled quotes as one. A quoted name without `#`, an address inside a text and a link of the table (`table:table-source`) refer to none. A document that several formulas name counts once. | `external_links_are_read_as_the_oracle_reads_them` in `sheetrs-ods` |

## Open defects

- A formula with such a reference is recalculated by LibreOffice, which gives `Err:540` while the
  document cannot be opened; the reader keeps the cached value, flagged stale. Stage: formula engine, cached results on load.
