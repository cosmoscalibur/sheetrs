# Manifest

The manifest says which cells of a workbook are the inputs of the compiled one and which are its outputs. It is JSON of
version 1 (the `version` field is required, and is always written), written by `sheetrs manifest` for the inputs and outputs it detects, and read by `sheetrs compile --manifest`
once a person has narrowed it. The compiler prunes the workbook to it, and the artifact carries a copy in its payload so that `<program> --manifest` prints its inputs and outputs and the runtime knows the cell of each name or reference that `--input` and `--output` use; the artifact does not prune again.

```json
{
  "version": 1,
  "inputs":  {"names": ["Rate"], "refs": ["Data!A1:A3"]},
  "outputs": {"refs": ["Calc!B1"], "aliases": {"total": "Calc!A1:A3"}},
  "locale": "es-CO",
  "now": "utc",
  "seed": 7,
  "all": true
}
```

`locale` is optional (`en_US` without it): the locale in which the workbook is calculated when it is compiled, which the compiled
form keeps; `sheetrs compile --locale` wins over it.

`now` is optional: the moment that `TODAY` and `NOW` give, both when the workbook is compiled and when the compiled form runs
without a moment of its own (the local clock without it). It is `"local"` (the time zone of the system where the calculation
runs), `"utc"`, an offset from UTC (`"+05:30"`), an ISO 8601 timestamp (`"2026-11-27T14:30:00"`; an offset that it writes is
ignored, and the date and the time written are the moment, in the date system of the workbook) or a serial date (`46000.5`). A
clock, with or without an offset, is read in each call of `NOW` and `TODAY`; a timestamp or a serial date gives the same moment in
every call. A `Z` may close a timestamp, a date alone included, and is ignored with any other offset. A day before the zero of the date
system (1899-12-30 in the 1900 system, 1904-01-01 in the 1904 one) is a negative serial, as `LibreOffice` counts it. `sheetrs compile
--now` wins over it. The compiled form keeps the instruction and not the instant (`local` or an offset are read from the clock in each run; a timestamp or a serial date is the moment of every run), in the canonical spelling of its value: a date alone has its time
(`2026-11-27` is `2026-11-27T00:00:00`), a timestamp has no offset, an offset is `±hh:mm` (`-00:00` is `+00:00`) and a serial is a
number. The program of an artifact reads the clock of the machine it runs on unless `now` fixes a moment; the artifact has no
option of its own for it (see [Running](run.md)).

`seed` is optional: the seed of `RAND`, `RANDBETWEEN` and `RANDARRAY`, both when the workbook is compiled and in every run of the
compiled form (the generator of the system without it); `sheetrs compile --seed` wins over it. `all` is optional (`false`
without it): when it is `true` every formula is calculated, as a forced calculation does, when the workbook is compiled, and not
only what is pending in it; `sheetrs compile --all` sets it. The compiled form does not keep `all` (a run of it calculates what its
inputs change) and keeps `seed` only when it is given.

`inputs` and `outputs` are objects with three optional groups, each of one kind of entry, so that no group mixes kinds:

- `names`: names of the workbook (its defined names, the ones of a workbook and not of a sheet). The data uses the name, and the workbook
  says the cell or the range: the name must stand for one cell or one rectangle of one sheet, as `Rate` for `Data!$B$1`. The name is
  compared without regard to case, and a name that stands for another name, a formula, a whole column or row, cells of several sheets
  or a sheet that the workbook does not have is an error, as is a name that the workbook does not define.
- `refs`: cells and ranges, as `Sheet!A1` or `Sheet!A1:B2` (a sheet name with anything but letters, digits and `_`, or one that starts
  with a digit, is written between `'`, which a quote inside it doubles). The data uses the reference as written.
- `aliases`: an object from the name that the data uses to its cell or range. An alias is a name like the ones of the workbook, only that the
  workbook does not define it. It is not the name of the workbook: an alias that is one (without regard to case) is an error, listed under
  `names` or given another alias; a name of a sheet is another scope, so an alias may be the name of a sheet.

The compiled form states each name with its definition, as an object from the name to its reference (`"names": {"Rate": "Data!B1"}`), the
way an alias is written, so that the artifact does not need the workbook to know the cell of a name. A manifest that states its names
that way is read back as it is, and the definition it states must be the one that the workbook has. The data lists the entries as the
manifest does: the names, then the references, then the aliases, each in the order it was written. The names of `names` are compared without regard to case, the aliases and the references as written; a name and a reference of the same cells are two
entries, each with its own key. A name, a reference or an alias is used
once among the inputs, and once among the outputs; a key written twice in an object is refused. An input takes any value, and the workbook
is always pruned, so the manifest has no type and no pruning flag; a file of another version is refused by its version.

## Observations

| Behaviour | Test |
| --- | --- |
| The manifest reads back as it was written. | `a_manifest_is_read_from_json_as_it_was_written` in `sheetrs-compile` |
| A field that is not part of the format (`prune`, `type` and `sheets` among them), a version other than 1, a reference that is not a cell or a range and a name used twice (as a name, as an alias or as a reference) are refused. A manifest without a `version` is refused. | `manifest_refuses_a_version_that_is_not_the_current_one`, `a_manifest_that_states_no_version_is_refused`, `manifest_refuses_a_field_it_does_not_define`, `manifest_refuses_a_reference_without_a_sheet`, `manifest_refuses_two_inputs_with_the_same_name` in `sheetrs-compile` |
| A reference prints as it was written, with the corners in order; `A1`, `S!`, `S!A:A` (a whole column or row), `'S!A1` and a cell outside the sheet are refused. | `a_reference_is_displayed_as_it_was_parsed`, `a_range_written_backwards_is_displayed_from_its_first_corner`, `a_range_written_backwards_has_the_rows_and_columns_between_its_corners` and `a_text_that_is_not_a_sheet_and_an_area_is_refused_as_a_reference` in `sheetrs-compile` |
| A name listed under `names` takes the cell or the range of the defined name of the workbook, an alias keeps its reference, the compiled form states each name with its definition and is read back, and a name that the workbook does not define or that is not a cell or a range, an alias that is a name of the workbook, a stated definition that is not the one of the workbook, a reference or an alias used twice and a key written twice are refused. | `an_input_and_an_output_that_name_the_workbook_take_its_cell`, `a_name_of_the_workbook_resolves_to_the_reference_that_the_compiled_form_states`, `a_name_states_its_definition_in_the_compiled_form`, `the_manifest_that_a_compiled_form_states_is_read_back`, `an_entry_with_a_reference_keeps_it_and_takes_its_name_as_an_alias`, `a_name_that_the_workbook_does_not_define_is_refused`, `a_name_of_the_workbook_that_is_not_a_cell_or_a_range_is_refused`, `an_alias_that_is_a_name_of_the_workbook_is_refused`, `a_definition_that_is_not_the_one_of_the_workbook_is_refused`, `an_alias_written_twice_is_refused` and `a_reference_that_is_listed_twice_is_refused` in `sheetrs-compile` |
| A name of the workbook is found without regard to case, a name of a sheet does not hide the name of the workbook, a name that stands for a range or for a cell of a sheet with a space gives its reference, and the entry points of a run of a workbook resolve names. | `a_name_that_stands_for_a_range_gives_the_range`, `a_name_that_stands_for_a_cell_of_a_sheet_with_a_space_gives_the_quoted_sheet`, `a_name_is_found_without_regard_to_case`, `a_name_of_a_sheet_does_not_hide_the_name_of_the_workbook`, `a_name_that_is_not_one_cell_or_one_range_of_one_sheet_is_refused` and `the_entry_points_of_a_run_of_a_workbook_resolve_the_names_of_the_manifest` in `sheetrs-compile` |
| The detection lists under `refs` every continuous range of the inputs (or of the outputs) and under `names`, with its definition, every defined name of the workbook that stands for a cell or a range overlapping one of them; a named range of the inputs holds no formula. A name and a reference may cover the same cells. | `detection_lists_every_named_range_of_each_side_and_every_continuous_range`, `a_detected_manifest_with_names_and_references_of_the_same_range_compiles` and `a_name_and_a_reference_of_the_same_cell_are_both_entries` in `sheetrs-compile` |
| An alias may be the name of a sheet. | `an_alias_may_be_the_name_of_a_sheet_that_is_not_one_of_the_workbook` in `sheetrs-compile` |
| Without a declaration, every cell with a formula is an output and every constant that a formula reads, directly or through other formulas, is an input; labels and cells that no formula reads are not. | `detection_takes_formulas_as_outputs`, `detection_takes_the_constants_that_formulas_read_as_inputs` and `detection_leaves_out_the_labels_and_the_cells_nothing_reads` in `sheetrs-compile` |
| Neighbouring cells are one entry: the cells of a column with a formula are a range, and so are the columns that have the same rows. | `detection_takes_formulas_as_outputs`, `detection_takes_the_constants_that_formulas_read_as_inputs` and `detection_leaves_out_the_labels_and_the_cells_nothing_reads` in `sheetrs-compile` |
| A blank cell that a formula names by itself (`=B1+1` with `B1` empty) is an input; a blank cell inside a range is not. When a formula in the cone reads cells that its text does not name (`INDIRECT`, `OFFSET`), every constant of the workbook is an input. | `detection_takes_a_blank_cell_named_alone_as_input` and `detection_takes_every_constant_as_input_when_the_reads_are_unknown` in `sheetrs-compile` |
| `now` reads `local`, `utc`, an offset (`+05:30`), a timestamp and a serial date, and refuses what is none of them. | `now_reads_a_clock`, `now_reads_an_offset`, `now_reads_a_serial` and `now_reads_a_timestamp` and `now_refuses_what_is_not_a_clock_an_offset_a_timestamp_or_a_serial` in `sheetrs-compile` |
| The `seed` of a manifest is the seed of a run and of the compilation, the seed given to a run wins over the manifest's, and a manifest writes it back only when it is given; the `all` of a manifest calculates every formula when it is compiled and makes no run calculate more than its inputs change. | `the_seed_of_the_manifest_is_the_seed_of_a_run`, `the_seed_given_to_a_run_wins_over_the_one_of_the_manifest`, `the_all_of_the_manifest_does_not_make_a_run_calculate_every_formula`, `the_all_of_the_manifest_calculates_the_formulas_the_file_is_trusted_for_when_it_is_compiled`, `the_manifest_of_a_compiled_form_states_its_seed_and_not_the_all_of_the_compilation` and `the_manifest_of_a_compiled_form_states_no_seed_unless_it_is_fixed` in `sheetrs-compile` |
| A manifest writes `now` back in its canonical spelling. | `manifest_now_is_written_in_its_canonical_spelling` in `sheetrs-compile` |
| The offset that a timestamp writes is not part of the moment, and a `Z` may close a date alone. | `a_timestamp_may_end_in_z_with_or_without_a_time` in `sheetrs-compile` |
| The fraction of a second is part of a timestamp, before 1970 as well; leap days count (1900 is not a leap year, 2000 and 2024 are); a day before the zero of the date system is a negative serial. | `a_timestamp_keeps_the_fraction_of_a_second`, `a_timestamp_counts_the_leap_days` and `a_timestamp_before_the_zero_of_the_date_system_is_a_negative_serial` in `sheetrs-compile` | `a_timestamp_is_the_date_and_time_it_writes_whatever_its_offset` in `sheetrs-compile` |
| A timestamp is a serial of the date system of the workbook (1900 or 1904); a serial is the one the workbook has. | `a_timestamp_is_a_day_of_the_1904_system_in_a_workbook_of_that_system`, `a_timestamp_is_a_day_of_the_1900_system_in_a_workbook_of_that_system`, `a_serial_is_the_same_in_the_1904_system` and `compiled_workbook_of_the_1904_system_takes_a_timestamp_in_its_system` in `sheetrs-compile` |
| The `now` of a manifest is written as it is read, and a `now` that does not read, or the key `clock`, is refused. | `manifest_now_is_read_from_its_value`, `manifest_now_is_read_back_as_the_same_manifest`, `manifest_now_is_written_with_the_value_it_was_read_from`, `a_manifest_without_now_has_none`, `a_manifest_without_now_writes_none` and `manifest_refuses_a_now_that_does_not_read`, `manifest_refuses_the_clock_key` in `sheetrs-compile` |
| The payload keeps the instruction of `now` and not the instant, and the one given to the compiler wins. | `payload_keeps_the_now_of_the_manifest`, `the_now_given_to_the_compiler_wins_over_the_one_of_the_manifest` in `sheetrs-compile` |
| A compiled workbook with no `now` reads the local clock in each run, `utc` and an offset are read in each run, a timestamp and a serial date fix the moment, and the moment of a run wins; the test runs in a zone of its own. | `a_compiled_workbook_with_no_moment_reads_the_local_clock`, `a_compiled_workbook_with_the_local_clock_reads_it_in_each_run`, `a_compiled_workbook_with_the_utc_clock_reads_it_in_each_run`, `a_compiled_workbook_with_an_offset_reads_it_in_each_run`, `a_compiled_timestamp_fixes_the_moment_whatever_the_zone_and_the_offset`, `a_compiled_serial_date_fixes_the_moment`, `the_moment_of_a_run_wins_over_the_one_of_the_manifest` in `sheetrs-compile` |
| An input that holds a formula is refused when the workbook is compiled. | `an_input_that_names_no_sheet_is_refused`, `an_input_of_the_wrong_shape_is_refused`, `an_input_that_is_a_cell_with_a_formula_is_refused` in `sheetrs-compile` |
