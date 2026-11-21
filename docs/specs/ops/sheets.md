# Sheets

`Operation::AddSheet`, `MoveSheet`, `HideSheet` and `ShowSheet` of `sheetrs-ops`.

## Observations

| Behaviour | Test |
| --- | --- |
| Add Sheet puts an empty sheet at a position from zero, or last when the position is beyond the last, and Move Sheet leaves a sheet at the position it is given, as the oracle does. | `sheets_are_added_and_moved_to_the_positions_the_oracle_gives` in `sheetrs-ops` (oracle) |
| The names scoped to a sheet follow their sheet when sheets are added or moved. | `a_sheet_is_added_at_a_position_or_last_and_the_names_follow_their_sheets` and `a_sheet_moves_to_a_position_and_the_names_follow_their_sheets` in `sheetrs-ops` |
| A sheet name that exists, without regard to case, is `Error::SheetExists`; one that is empty, starts with an apostrophe or has one of `/ [ : ? * \` is `Error::InvalidSheetName`; an apostrophe inside is accepted. | `a_sheet_is_added_at_a_position_or_last_and_the_names_follow_their_sheets` in `sheetrs-ops` |
| Hide Sheet hides a sheet except the only one shown, which stays shown without an error, and Show Sheet shows it again; a very hidden sheet is shown as visible. | `hiding_a_sheet_keeps_the_last_shown_one_and_showing_undoes_it` in `sheetrs-ops` (oracle) and `hiding_and_showing_a_sheet_keeps_the_last_shown_one` in `sheetrs-ops` |
| The order and visibility of the sheets survive writing and reading XLSX. | `the_order_and_visibility_of_the_sheets_survive_writing_and_reading_xlsx` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A workbook read from XLSX cannot be written after `AddSheet`: the new sheet has no part in the package, and the writer refuses with `Unsupported`. | M3 | The writer has to add the part, its content type, its relationship and its entry in the workbook part. |
| After `MoveSheet` or `AddSheet` the names the package keeps as text (`_xlnm._FilterDatabase`) keep the sheet position they had, and the active tab of the workbook view is not moved. | M3 | The writer has to rewrite `localSheetId` and `activeTab` with the new order. |
| A very hidden sheet is written as hidden, as the oracle does; no oracle test shows a very hidden sheet being shown. | M3 | The bench has no case that loads a very hidden sheet. |
| Names of sheets are compared with `to_lowercase`; the oracle may compare with another Unicode case normalisation. | M3 | It needs a probe with names that differ only by special letters. |
| The formulas are marked to calculate again after adding or moving a sheet, as the oracle recalculates the whole workbook, but no test checks the mark. | M3 | None until a case needs it. |
| A sheet name of 32 characters is accepted, as in the oracle, which cuts it at 31 characters when it saves XLSX; the writer here is not compared for it. | M3 | It needs a saved workbook compared with the oracle. |
| The 3D ranges that cover sheets by position (`S:U`) are not compared after adding or moving a sheet, although the oracle changes which sheets they cover. | M3 | It needs a case with a calculated 3D range on both sides. |
| `SHEET()` and `SHEETS()` after adding or moving a sheet are not compared with the oracle. | M3 | Same case as above. |
| In ODS the visibility of a sheet is written as `table:display`; the writer is not compared with the oracle for it. | M3 | The writer of ODS reaches parity in M3. |
