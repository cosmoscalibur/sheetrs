# Rename Sheet and Rename Name

Operations observed through `sheetrs-testkit`, applied by `sheetrs-ops` (`Operation::RenameSheet` and `Operation::RenameName`).

## Observations

### Rename Sheet

| Behaviour | Test |
| --- | --- |
| Every reference to the sheet reads the new name: in the formulas of all sheets (a reference to the sheet, a range that starts or ends on it, a range of sheets), in the names of the workbook and in those of the sheets, whatever case the reference was written in. A name scoped to the sheet stays with it. A name that needs quotes is quoted, an apostrophe by doubling it, also inside a range of sheets. | `renaming_sheet_rewrites_references` in `sheetrs-ops` (oracle) and `renaming_sheet_rewrites_references` in `sheetrs-ops` |
| The text of `INDIRECT` is not a reference and is not rewritten; once the sheet has another name, the old one is a sheet that is not there and the formula gives `#REF!`, in the oracle and in the model after it calculates. | `renaming_sheet_leaves_indirect_text` in `sheetrs-ops` (oracle) |
| No formula is calculated again: a formula keeps its cached result, one that names the sheet included, and a stale formula stays stale. | `renaming_sheet_recalculates_nothing` in `sheetrs-ops` (oracle), which opens an XLSX whose cached results are not the ones the formulas give, and `renaming_sheet_keeps_marks` in `sheetrs-ops` |
| A name that has a character of `/ [ ] : ? * \`, is empty, or starts or ends with an apostrophe leaves the sheet as it was in the oracle, which raises no error; so does a name that another sheet has without regard to case. The model refuses them with `Error::InvalidSheetName` and `Error::SheetExists` and changes nothing. A name that differs from the sheet's own only in case, one with an apostrophe inside, spaces at its ends, `#` or more than 31 characters is accepted by both, and giving the sheet its own name changes nothing. | `unrenamable_sheet_refused` in `sheetrs-ops` (oracle) and `unrenamable_sheet_refused_untouched` in `sheetrs-ops` |
| Two names of sheets, and two defined names, are the same when they are the same in upper case, letter by letter with the full mapping of Unicode (`ﬁ` is `FI`, `ς` is `Σ`, `ı` is `I`, `ſ` is `S`), with `ß` and `ẞ` as one letter that is not `SS`, and the Kelvin, Ohm and Angstrom signs and a few more letters as themselves. A sheet that an operation names is found by that comparison, in every operation, and so are the names of sheets in formulas; the criteria of the functions of the engine use the same letters. | `sheet_names_compare_as_the_office_compares_them` in `sheetrs-core` (the table, `sheet_name_observations.tsv`, is what `observe_sheet_names.py` saw in the oracle), and `a_sheet_is_found_as_the_office_finds_it` and `a_defined_name_is_found_as_the_office_finds_it` in `sheetrs-ops`, which read the same table |
| A sheet that is not there is an error in both; the model gives `Error::NoSuchSheet`. | the two tests above |
| The shared formulas of a sheet that names the renamed one are written out cell by cell with the new name. | `renaming_sheet_writes_out_shared` in `sheetrs-ops` |
| The formulas of the XML around the cells of an XLSX sheet (conditional formats, validations) and the names the package keeps as text (`_xlnm._FilterDatabase`) read the new name, also when the name has characters that XML escapes (`&`, `<`, `>`); the location of a hyperlink is not rewritten; the sheet is written with its new name. | `renaming_sheet_rewrites_package_xml` and `xml_escaped_sheet_name_rewritten` in `sheetrs-ops` |
| What the clipboard holds from the workbook follows the sheet: a block that was cut is still followed by the formulas that read it when it is pasted after the rename, and a block that was copied names the sheet by its new name. | `copied_block_follows_sheet_rename` in `sheetrs-ops` (oracle) and `cut_follows_after_sheet_rename` in `sheetrs-ops` |
| A range of sheets that names a sheet by one end reads its new name in that end. | `renaming_sheet_rewrites_references` in `sheetrs-ops` (oracle) |

### Rename Name

| Behaviour | Test |
| --- | --- |
| The formulas of the cells keep their text. A formula that read the name reads whatever its sheet now means by that text: a name that is not defined gives `#NAME?`, and the name of the workbook when the one of the sheet was renamed. The oracle shows the unresolved text in lower case (`=g`); the model keeps the text it had, and the test compares without case. | `renaming_name_keeps_formula_text` in `sheetrs-ops` (oracle) and `renaming_name_rewrites_only_names` in `sheetrs-ops` |
| The names whose expression reads the renamed one read the new name. An expression binds a name as the oracle binds it: the expression of a name of a sheet reads the names of that sheet before those of the workbook, and the expression of a name of the workbook reads as if it were in the first sheet. So renaming the name of the first sheet changes the expressions of the workbook that read it, and renaming a name of the workbook changes the expressions of the other sheets. | `names_reading_name_renamed` in `sheetrs-ops` (oracle) and `names_that_read_names_follow_the_binding_of_the_names` in `sheetrs-ops` |
| The formulas that read any defined name, not only the renamed one, are calculated again, and so are those that read a name that was not defined and that the renamed name now answers to; the formulas that read none keep their cached result. The model marks those cells without changing their text or writing out the shared formulas. | `renaming_name_keeps_formula_text` in `sheetrs-ops` (oracle) and `renaming_name_rewrites_only_names`, `undefined_name_reader_recalculates` and `renaming_name_marks_shared` in `sheetrs-ops`, and `undefined_name_reader_recalculates` in `sheetrs-ops` (oracle) |
| The oracle accepts the names that `AddName` refuses (`1x`, `a b`, `A1`, an empty one) and, when the scope already has the name, without regard to case, it replaces that name; the model refuses them with `Error::InvalidName` and `Error::NameExists` and changes nothing. A name that is not there is an error in both, and in the model `Error::NoSuchName`; a sheet that is not there is `Error::NoSuchSheet`. | `unchecked_name_rename_refused` in `sheetrs-ops` (oracle) and `unrenamable_name_refused_untouched` in `sheetrs-ops` |
| A name that differs from the name's own only in case is a rename and the oracle shows the new case; the same name in another scope is not a duplicate; the name keeps its place in the list. | `renaming_name_keeps_formula_text` (scenario `case`) in `sheetrs-ops` (oracle) and `unrenamable_name_refused_untouched` in `sheetrs-ops` |
| A plan calculates again before it replaces by values what a rename of a name made stale. | `plan_recalculates_after_name_rename` in `sheetrs-ops` |
| `frame::rewrite_formulas` and `frame::rewrite_element_text` write again the formulas of the elements of a part and nothing else. | `the_formulas_of_an_element_are_rewritten` in `sheetrs-ops` |

## Deliberate differences

The maintainer decided on 2026-11-26 to keep these differences from the oracle: what the oracle does leads to an invalid workbook or to a change that nobody asked for.

| Difference | Why |
| --- | --- |
| A rename to a sheet name that is not valid or that another sheet has, and a rename of a defined name to a name that is not valid or that the scope has, are refused with `Error::InvalidSheetName`, `Error::SheetExists`, `Error::InvalidName` and `Error::NameExists`, and change nothing. The oracle ignores the sheet name without an error, and for a defined name accepts the invalid name and replaces the taken one. | An invalid request is an error, and a name that no formula can write, or a name that replaces another without being asked, makes the workbook invalid. |
| A rename of a name between a `Cut` and its `Paste` keeps the formulas following the cut and the block reads the new name where it read the old one; a rename of a name that `INDIRECT` reads gives `#REF!` as the oracle does, and one that hides a global name is read by `INDIRECT` as the oracle reads it. | `a_rename_of_a_name_between_a_cut_and_its_paste` and `names_read_through_indirect_and_hidden_by_a_local_name` in `sheetrs-ops` (oracle) |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A formula that names a sheet that is not there (the oracle shows `#NAME?` with the text in lower case) is not read again when a sheet takes that name: the oracle keeps it unresolved, and the model resolves the text by name when it calculates. | operations | The model keeps a formula as text, with no mark for a reference that was unresolved when it was written. |
| The parts of an XLSX package that the writer copies as bytes (charts, pivot caches, drawings) and the formulas of the `extLst` of a sheet name the old sheet after a rename; the oracle was not measured on them. | operations | The model reads none of those parts, so the references in them cannot be found. |
| The XLSX that the model writes after a rename is not compared with the one that the oracle saves, and the oracle's handling of the XML around the cells (rewritten formulas, hyperlink location left as text) was read by hand only. | operations | The bench has no reader of the parts of a saved XLSX that compares formulas in both. |
| The ODS that the model writes after a rename is not compared with the oracle's. | operations | The writer of ODS reaches parity with the oracle. |
| The formulas of the XML around the cells that read the renamed name are not rewritten or marked, and the oracle was not measured on them. | operations | The model keeps that XML as text and no probe has a validation that reads a name. |
| The binding of the expression of a name of the workbook as if it were in the first sheet was measured for names loaded from a file and for names defined with a cell of the first sheet as origin; one defined with another origin was not. | operations | The oracle script defines every name with the origin on the first sheet. |
