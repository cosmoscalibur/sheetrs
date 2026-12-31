# Volatile functions

`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `INFO` and `CELL("filename")` read what is outside the document. They
work in two modes.

- `replicate` (nothing set): they read the system as the oracle does, which is Linux in every platform of the engine
  (it emulates `LibreOffice` on Linux): `INFO("system")` is `LINUX`, `INFO("osversion")` is `linux` and
  `INFO("release")` is the version of the crate. The oracle is not compared by value, only by what it gives: a number in
  `[0, 1)` for `RAND`, a whole number between the limits for `RANDBETWEEN`, an array of the size asked for `RANDARRAY` and
  a text for `INFO("system")`, `INFO("osversion")` and `INFO("release")` (the oracle writes the first two numbers of
  its kernel, `Linux 7.2`, and the hash of its build).
- `injected` (a value set in `Environment`, with `Workbook::set_environment`, and the moment in the `Clock` of the calculation):
  the numbers of the random functions depend on the seed, the sheet, the cell and the count of calls in the cell and on
  nothing else, so they are the same each time and in any order of calculation, and the values of `INFO` and the
  location of the document that `CELL("filename")` writes (`'file:///dir/book.xlsx'#$Sheet`, as the oracle writes it) are the ones
  given. The generator is splitmix64, pure and safe; it is not the generator of the oracle, whose seed is not reachable.
  `INFO("directory")` is `#N/A` until it is given.

A browser target (`wasm32-unknown-unknown`) reads no clock, so without a seed the random functions take the moment of the
calculation as one: the same moment gives the same numbers in the same cells.

| Behaviour | Test |
| --- | --- |
| The oracle gives the types and ranges of `replicate`. | `replicated_volatile_functions_give_the_type_and_the_range_of_the_oracle` in `sheetrs-formula` |
| With a seed, a cell gives the same numbers each time, another cell and another seed give others, `RANDBETWEEN` stays between its limits and `RANDARRAY` fills its size. | `an_injected_seed_repeats_the_random_result_of_a_cell`, `an_injected_seed_gives_another_random_result_in_another_cell`, `another_injected_seed_gives_another_random_result`, `two_calls_of_rand_in_one_cell_are_two_numbers`, `two_calls_of_rand_in_one_cell_are_the_same_two_each_time`, `rand_gives_a_number_from_zero_up_to_one`, `randbetween_gives_a_whole_number_between_its_ends`, `randarray_gives_numbers_between_its_ends` in `sheetrs-formula` |
| `INFO` and `CELL("filename")` give what the workbook says. | `the_injected_system_is_what_info_system_gives`, `the_injected_version_is_what_info_osversion_gives`, `the_injected_release_is_what_info_release_gives`, `the_injected_directory_is_what_info_directory_gives`, `the_injected_document_is_what_cell_filename_gives` in `sheetrs-formula` |

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| `replicate` of `CELL("filename")` is `''#$Sheet1`, what the oracle gives a document with no location, where the oracle gives the location of the file it loaded (`'file:///dir/book.xlsx'#$Sheet1`). | Volatile functions | the formula engine | The readers take a stream, not a path; the caller sets the location in `Environment`. |

## `CELL` and `INFO`: when they are calculated again (state and proposal)

`CELL` and `INFO` read what no reference of their formula names: the width, format, protection or alignment of a cell,
the location of the document, the system. `observe_cell_recalc.py` (`cell_recalc_observations.tsv`) saved a document
with the types of `CELL` of the table below, with and without a reference, and the types of `INFO` as XLSX and as ODS with -999 as the
cached result of each formula, loaded it, and read the results after each of these steps: a new width of the column of
the reference, an edit of an unrelated cell, a new number format of the reference, another unrelated edit,
`calculate()` and `calculateAll()`.

- At the load of the XLSX, the office replaced the cache of every `CELL` and `INFO` call measured, whatever its type and
  with or without a reference, and of an expression that holds one (`CELL("type";B2)&""`, `CELL(D1;B2)`), and kept the -999 of
  `B2*2` and `1+1` until `calculateAll()`. The ODS case does not tell: the office replaced the cache of `B2*2` and
  `1+1` too.
- After the load, in both formats, no step but `calculateAll()` changed a result: `CELL("width";B2)` stayed 11 after the
  new width, the unrelated edits and `calculate()`, and was 25 after `calculateAll()`; `CELL("format";B2)` stayed `F0`
  after the format `0.00%` and was `P2` after `calculateAll()`. `the_width_of_a_shown_column_is_not_zero`, `the_oracle_keeps_the_width_of_a_hidden_column_until_a_hard_calculation`, `the_oracle_gives_zero_as_the_width_of_a_hidden_column_after_a_hard_calculation`, `the_sum_over_a_hidden_column_is_the_same_after_a_calculation`, `the_sum_over_a_hidden_column_is_the_same_after_a_hard_calculation`, `hiding_a_column_leaves_the_formulas_as_they_were` in `sheetrs-ops`
  shows the same for a hidden column (a calculation keeps the width, a forced one gives 0).

So the office calculates `CELL` and `INFO` again when it loads a file and when every formula is calculated, and not at
each calculation, as it does `NOW` or `RAND`. The model has one kind of volatile function (`VOLATILE` of
`sheetrs-formula/src/deps.rs`): `CELL` and `INFO` are due at every calculation, as `NOW` is (`a_formula_is_volatile_through_a_call_of_a_volatile_function`, `a_formula_is_volatile_through_a_name_that_is_volatile`, `a_formula_without_a_volatile_call_is_not_volatile` in
`sheetrs-formula`), so after an operation that hides a column the model gives `CELL("width")` of that column as 0 in a
calculation that the office leaves at the old width.

| Type | Calculated again by the oracle | Calculated again by the model | Test |
| --- | --- | --- | --- |
| `CELL` `"width"`, `"format"`, `"color"`, `"parentheses"`, `"prefix"`, `"protect"` | at the load of XLSX and by `calculateAll()`; not after an edit or `calculate()` | at every calculation | `cell_recalc_observations.tsv`; `a_formula_is_volatile_through_a_call_of_a_volatile_function`, `a_formula_is_volatile_through_a_name_that_is_volatile`, `a_formula_without_a_volatile_call_is_not_volatile` |
| `CELL` `"filename"` | the same; its text is the location of the document once it is saved or loaded (`''#$Sheet1` in a new one) | at every calculation; `''#$Sheet1` until the caller gives the location (open defect above) | the same, and `the_injected_system_is_what_info_system_gives`, `the_injected_version_is_what_info_osversion_gives`, `the_injected_release_is_what_info_release_gives`, `the_injected_directory_is_what_info_directory_gives`, `the_injected_document_is_what_cell_filename_gives` |
| `CELL` `"address"`, `"col"`, `"row"`, `"sheet"`, `"type"`, `"contents"` | the same; the result follows the references, which an edit of the cells read makes due anyway | at every calculation | the same |
| `INFO` (the types of `observe_cell_recalc.py`) | the same; `"system"` `LINUX`, `"osversion"` the kernel, `"release"` the build, `"numfile"` 1, `"recalc"` `Automatic`, the others `#N/A` | at every calculation | the same, and `workbook_euro_and_color_functions_give_the_values_of_the_oracle` in `sheetrs-formula` |

Only the types whose result depends on what an operation can change without changing a cell (a width, a format, a
protection, the alignment, the location of the document) differ in a result, and only after an operation followed by a
calculation that is not forced. A compiled run is a load of the workbook, where both calculate the calls again.

Options, for the maintainer to decide:

1. Keep one kind of volatile function. The difference stays for the operations that change a width, a format, a
   protection or an alignment (hiding a column already does), and is documented as a deliberate difference.
2. A second kind, "calculated again at the load and by a forced calculation", for `CELL` and `INFO`: due when a workbook
   is read and in `Options::all`, and not at the other calculations. It matches the observations; it needs a second flag
   in `deps::Reads`, in the entries of the graph and in the frozen graph of the compiled form, and the calculation has to
   know whether it is the one of a load. The other functions of `VOLATILE` have not been measured this way and may
   belong to either kind.
3. By type: volatile only the types of the first two rows. It does not match the oracle, which calculates every type
   measured again at the load and none after an edit.

Recommendation: option 2, after measuring the other functions of `VOLATILE` with the same script, since it would settle
the kind of each. Not measured: whether `INFO("recalc")` follows a document whose calculation is manual (the model
always gives `Automatic`), and whether `INFO("numfile")` counts the documents of a session.

## Observations

| Behaviour | Test |
| --- | --- |
| The generator of the oracle with a given seed is not reproduced. | `LibreOffice` does not take a seed through its public interface, so there is nothing to measure against. |
