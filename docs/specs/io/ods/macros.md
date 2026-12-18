# ODS macros

## Observations

| Behaviour | Test |
| --- | --- |
| The libraries of the package are those `Basic/script-lc.xml` lists, and the modules of each are those its `Basic/<library>/script-lb.xml` lists. A library holds no module when one of its modules has no file; a name listed twice, as a library or as a module, leaves the package without any library; names that differ only in case make the package unreadable. A listing that is not well-formed XML lists nothing, and the package loads without it; the other libraries stay. | `basic_libraries_are_read_as_the_oracle_reads_them` in `sheetrs-ods` |
| The libraries that `LibreOffice` saves in a document are the ones it holds when it loads it again. | `the_basic_libraries_the_oracle_saves_are_the_ones_it_loads_again` in `sheetrs-ods` |
| The code of a module is the text of the `script:module` element of `Basic/<library>/<module>.xml`, with its entities and character references resolved and its tabs and line ends as they are; the office gives the same text. | `a_basic_library_lists_its_module`, `the_code_of_a_basic_module_is_read`, `a_document_without_basic_has_no_code` and `lint_data_is_read_as_the_oracle_reads_it` (oracle) in `sheetrs-ods` |

## Decision: the inventory of scripts

The maintainer decided on 2026-12-06 that the listing of the scripts of other languages and of those that events call
stays an open defect of version 0.5.0, until the oracle can read them: the dialog of macros that would show them needs
a screen, and the oracle runs without one. The inventory of an ODS document is its Basic libraries until then.

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| Scripts in other languages (`Scripts/`) and the scripts that events call in `content.xml` are not listed. | ODS reader (0.5.0) | an oracle that can read them ([decision](#decision-the-inventory-of-scripts)) | Through the API of the document `LibreOffice` gives no script provider to list them (the attribute is absent) and reports no bound event for a package that has an `office:event-listeners` with a script, with or without `Scripts/python/x.py` (`observe_scripts.py`, `script_observations.tsv`); the Basic libraries are the only inventory it gives, so a listing of the others would have nothing to be compared with. |
