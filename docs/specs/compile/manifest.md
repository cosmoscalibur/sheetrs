# Manifest

The manifest says which cells of a workbook are the inputs of the compiled one and which are its outputs. It is JSON of
version 1 (the `version` field is optional: a manifest that does not state it is of version 1), written by `sheetrs manifest` for the inputs and outputs it detects, and read by `sheetrs compile --manifest`
once a person has narrowed it. The compiler prunes the workbook to it, and the artifact carries a copy in its payload so that `<program> --manifest` prints its inputs and outputs and the runtime knows the cell of each name or reference that `--input` and `--output` use; the artifact does not prune again.

```json
{
  "version": 1,
  "inputs":  [{"name": "rate", "ref": "Data!B1"}],
  "outputs": [{"name": "total", "ref": "Calc!A1:A3"}],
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

`name` is optional when the entry has a reference (the reference names the entry then). An entry with only a `name` takes the cell or the
range from the workbook: the name must be a defined name of the workbook (not one of a sheet) that stands for one cell or one
rectangle of one sheet, as `IVA` for `Parametros!$B$1` (the name is compared without regard to case, and a name that stands for another
name is not a cell or a range); the compiled form states the reference that the name stood for. A name that
the workbook does not define, or that stands for a formula, a whole column or row or cells of several sheets, is an error. An entry with
a `name` and a `ref` keeps the reference and uses the name as the alias of the data. An entry with neither is refused. An input takes any value, and the workbook is always pruned, so the
manifest has no type and no pruning flag; a file of another version is refused by its version. A reference is `Sheet!A1` or `Sheet!A1:B2`; a sheet name with anything
but letters, digits and `_` (or one that starts with a digit) is written between `'`, which a quote inside it doubles.

## Observations

| Behaviour | Test |
| --- | --- |
| The manifest reads back as it was written. | `a_manifest_is_read_from_json_as_it_was_written` in `sheetrs-compile` |
| A field that is not part of the format (`prune`, `type` and `sheets` among them), a version other than 1, a reference that is not a cell or a range and a name used twice (as a name or as a reference) are refused. A manifest without a `version` is read as version 1. | `manifest_refuses_a_version_that_is_not_the_current_one`, `a_manifest_that_states_no_version_is_of_the_current_one`, `manifest_refuses_a_field_it_does_not_define`, `manifest_refuses_a_reference_without_a_sheet`, `manifest_refuses_two_inputs_with_the_same_name` in `sheetrs-compile` |
| A reference prints as it was written, with the corners in order; `A1`, `S!`, `S!A:A` (a whole column or row), `'S!A1` and a cell outside the sheet are refused. | `a_reference_is_displayed_as_it_was_parsed`, `a_range_written_backwards_is_displayed_from_its_first_corner`, `a_range_written_backwards_has_the_rows_and_columns_between_its_corners` and `a_text_that_is_not_a_sheet_and_an_area_is_refused_as_a_reference` in `sheetrs-compile` |
| An entry with only a name takes the cell or the range of the defined name of the workbook, the compiled form states its reference, an entry with a reference keeps it and takes the name as the alias, and a name that the workbook does not define or that is not a cell or a range, or an entry without a name and a reference, is refused. | `an_input_and_an_output_that_name_the_workbook_take_its_cell`, `a_name_of_the_workbook_resolves_to_the_reference_that_the_compiled_form_states`, `an_entry_with_a_reference_keeps_it_and_takes_its_name_as_an_alias`, `a_name_that_the_workbook_does_not_define_is_refused`, `a_name_of_the_workbook_that_is_not_a_cell_or_a_range_is_refused` and `an_entry_without_a_name_and_without_a_reference_is_refused`, `a_name_that_stands_for_a_range_gives_the_range`, `a_name_that_stands_for_a_cell_of_a_sheet_with_a_space_gives_the_quoted_sheet`, `a_name_is_found_without_regard_to_case`, `a_name_of_a_sheet_does_not_hide_the_name_of_the_workbook`, `a_name_that_is_not_one_cell_or_one_range_of_one_sheet_is_refused` and `the_entry_points_of_a_run_of_a_workbook_resolve_the_names_of_the_manifest` in `sheetrs-compile` |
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
