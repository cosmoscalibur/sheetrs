# Data validation

A data validation is the rule that limits what a cell accepts. The model reads it from XLSX
(`<dataValidations>` of the sheet part) and from ODS (`table:content-validations` and the
`table:content-validation-name` of the cells) into `Validation` values of the sheet
(`SheetView::validations`): the rectangles it covers, the kind (any value, whole number, decimal,
date, time, text length, list, custom formula), the operator and the two limits, the items of a
literal list, whether empty cells meet it, whether a list shows its arrow, the alert (shown or not,
`Stop`, `Warning` or `Information`, title and text) and the input message (shown or not, title
and text). The formulas of the limits are bodies, without `=` or `of:=`, in the grammar of the
formulas of the workbook it was read from.

The validation is the one the file had, with its areas moved by the lines that are deleted and
inserted, and its formulas follow the cells and sheets that those operations, a rename and a deletion of a sheet move.
A paste takes the validations of the cells it copies or cuts, as the oracle does: the cells pasted over lose theirs, a
rule that the sheet already has gains their area, and the formulas keep their text when copied and follow the moved
cells when cut (`validations_travel_with_copies_and_cuts_as_in_the_oracle`).

## Behaviour of the model

- XLSX: `type` (`none`, `whole`, `decimal`, `date`, `time`, `textLength`, `list`, `custom`),
  `operator`, `errorStyle`, `allowBlank`, `showDropDown` (true hides the arrow), `showInputMessage`,
  `showErrorMessage`, `errorTitle`, `error`, `promptTitle`, `prompt`, `sqref` (any number of
  areas) and `formula1` and `formula2`. A list whose first formula is a text between quotes is a
  literal list, split at the commas.
- ODS: the condition is read in the grammar `of:` as the office writes it
  (`cell-content-is-whole-number() and cell-content-is-between(1,10)`,
  `cell-content-is-in-list(...)`, `is-true-formula(...)`, `cell-content()<=...`,
  `cell-content-text-length()...`); a definition whose condition is in another grammar or is not
  one of those is left out. The oracle reads `table:display-list="no"` as a hidden arrow,
  `sort-ascending` as a sorted list and every other value (`none`, `unsorted`, one it does not know)
  as a shown one (`display_list_values_read_as_the_oracle`); `ListDisplay` of the model is that.
  `table:allow-empty-cell` is true unless it says `false` (the oracle reads `yes`, `1` and `TRUE` as true).
  A condition is only read by the oracle when the document declares the namespace `of`. The cells that name a validation are joined into rectangles, whatever
  their repeat counts. `table:allow-empty-cell` absent is true, as in the file format, where an
  XLSX `allowBlank` absent is false; the empty cells do not matter to a validation of any value.
- XLSX `extLst`: the `x14:dataValidations` of `ext` (the form for lists that refer to other sheets,
  with the formulas in `xm:f` and the areas in the `xm:sqref` element) are read like the ones of the
  sheet, in the order they come; the oracle reads them too (`ext_validations_cover_the_cells_the_oracle_reads`, `ext_validations_have_the_kind_the_oracle_reads`).
- An operation that moves or pastes cells writes the `x14` validations of an XLSX package with the
  others, as `dataValidation` elements, the form that `LibreOffice` saves a list of another sheet in
  (`a_validation_of_the_extension_moves_with_its_cells` in `sheetrs-ops`). A workbook that no such
  operation edits keeps them as they were read.
- Writing ODS: every validation is written in `table:content-validations` as `val1`, `val2`... with the
  condition in `of:`, `table:allow-empty-cell`, the arrow (`no`, `sort-ascending`, or `unsorted` for a
  list), the base cell (the top-left cell of its areas) and its messages, and each cell it covers names it,
  also an empty one: the runs of rows and columns with the same validation are written with repeat counts,
  so that a whole column is one repeated row. Where areas overlap the later validation applies, as in XLSX.
  The sorted list has no setting in XLSX: written there it is an unsorted list.
- Writing XLSX: a workbook that was read from an XLSX package writes the text of the part as it
  was read, with the validations in it once; a sheet that has no part (read from ODS, or added)
  writes its validations from the model, with the formulas translated to the grammar of XLSX. A
  literal list with an item that has a comma cannot be written in XLSX and gives
  `Error::Unsupported`.

## What the oracle does with a value that does not meet a validation

Observed with `LibreOffice` 26.8 (`observe_validation.py`, `validation_observations.tsv`):

- The API stores the value and keeps it: `setValue(20)` over `whole between 1 and 10`, with every
  alert style and with the alert shown or not, leaves 20 in the cell, as does `.uno:EnterString`
  of a document with a frame. The check is in the input line of the interface, which the oracle
  does not drive (no screen); the alert dialog is not measured.
- A calculation never checks a cell: the results of formulas are not validated, and a value that
  is already in a cell is not removed when a validation is added or read.

## Decision for compiled execution

Execution puts the inputs into the cells as the API does: a value is stored whatever the
validation of its cell says, the result of a formula is never checked, and the validations are
not consulted. Checking a value against its
validation is the work of a person at the interface, which the engine does not replicate, so a
failing validation is not an error of the run. The model gives `Validation::covers` to find the
validation of a cell and the fields above to apply it; a linter that wants to report cells that
fail their validation builds on them.

## Observations

| Behaviour | Test |
| --- | --- |
| `LibreOffice` reads from an XLSX part the type, operator, formulas (`"a,b,c"` is the list `"a";"b";"c"`), alert style, `showErrorMessage`, error and prompt texts, `allowBlank`, `showDropDown` and every area of `sqref`; the model reads the same for the oracle's file. | `a_validation_of_any_value_without_a_prompt_is_not_kept`, `the_validations_are_read_as_the_oracle_reads_them`, `the_observations_check_at_least_twenty_validations` in `sheetrs-xlsx` |
| The oracle saves the same validations in ODS; the reader of ODS gives the model the same validations as the file in XLSX, except for the grammar of the formulas. | `ods_validations_equal_xlsx_ones` in `sheetrs-xlsx`; `a_whole_number_between_condition_is_read_with_its_kind_operator_and_limits`, `a_list_condition_is_read_with_its_items`, `a_list_condition_over_a_range_is_read_as_its_reference`, `a_custom_condition_is_read_with_its_formula`, `a_text_length_condition_is_read_with_its_operator`, `a_decimal_condition_that_differs_from_a_cell_is_read_with_its_operator` in `sheetrs-ods` |
| The oracle reads from the ODS and XLSX that the writers give the same validations, cell by cell, as from the source: through ODS and back to XLSX, to XLSX again, and a model with a whole column, a block over empty and full cells, overlapping areas, a literal list with quotes, a sorted and a hidden list, a custom formula and messages of two lines. | `written_validations_read_as_the_source` and `empty_validated_cells_and_big_areas_are_written` in `sheetrs-xlsx` (oracle) |
| A line break in a message is written in XLSX as a character reference, because the oracle reads one written as it is as a space (found by loading the written file). | same |
| A package read and written keeps its validations once; a workbook read from ODS writes them to XLSX with the formulas in its grammar. | `validations_survive_writing_the_package` and `ods_validations_written_to_xlsx` in `sheetrs-xlsx` |
| Lines that are deleted or inserted move the references of the formulas of a validation as those of a cell, a relative one too: deleting the second row leaves `A2>0` of `A2:A10` as `#REF!>0`. | `the_formulas_of_validations_move_as_the_oracle_moves_them` in `sheetrs-ops`, over `rule_formulas_observations.tsv` from `observe_rule_formulas.py` |
| The relative references of a validation count from its `base`, which copies and cuts keep and which moves with its line when lines are inserted or deleted, so it can be outside the areas; ODS says it as `table:base-cell-address`. | `validations_travel_with_copies_and_cuts_as_in_the_oracle` and `the_formulas_of_validations_move_as_the_oracle_moves_them` in `sheetrs-ops`, over `observe_rule_formulas.py` |
| XLSX does not say the base: the oracle reads the text of a formula from the cell of the areas that comes first by column, then by row, which the model holds as `base`. The oracle writes a formula from the first cell of the first area (in XLSX and in ODS) after loading it, and unchanged from its `base` after a paste; the writers keep the text and the XML of a sheet read from XLSX, and ODS says the `base`, so the references are the same. | `a_validation_of_several_areas_counts_from_the_first_cell_by_column_as_in_the_oracle` and `the_package_of_a_paste_holds_the_validations_and_merged_areas_of_the_model` in `sheetrs-ops` |

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| A validation of an ODS package that the reader leaves out (a condition that is not one of the forms above) is lost when the workbook is written again after a change. | ODS writer (0.5.0) | a workbook with such a form | The reader models the forms documented above. |
