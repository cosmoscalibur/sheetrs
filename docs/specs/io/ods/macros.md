# ODS macros

## Observations

| Behaviour | Test |
| --- | --- |
| The libraries of the package are those `Basic/script-lc.xml` lists, and the modules of each are those its `Basic/<library>/script-lb.xml` lists. A library holds no module when one of its modules has no file; a name listed twice, as a library or as a module, leaves the package without any library; names that differ only in case make the package unreadable. A listing that is not well-formed XML lists nothing, and the package loads without it; the other libraries stay. | `basic_libraries` in `sheetrs-ods` |
| The libraries that `LibreOffice` saves in a document are the ones it holds when it loads it again. | `saved_basic_libraries` in `sheetrs-ods` |
| The code of a module is the text of the `script:module` element of `Basic/<library>/<module>.xml`, with its entities and character references resolved and its tabs and line ends as they are; the office gives the same text. | `code_of_basic_modules` and `lint_data_read_as_the_oracle` (oracle) in `sheetrs-ods` |

## Open defects

- Scripts in other languages (`Scripts/`) and the scripts that events call in `content.xml` are
  not listed. Blocked by what the oracle exposes (`observe_scripts.py`, `script_observations.tsv`):
  through the API of the document `LibreOffice` gives no script provider to list them (the
  attribute is absent) and reports no bound event for a package that has an `office:event-listeners`
  with a script, with or without `Scripts/python/x.py`; the Basic libraries are the only inventory
  it gives, so a listing of the others would have nothing to be compared with. Stage 0.5.0: open by
  decision of the maintainer until the oracle can read them (a dispatch of the macro dialog needs a
  screen).
