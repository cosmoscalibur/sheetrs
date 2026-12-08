# Settings of the linter

`Settings::from_toml` of `sheetrs-lint` reads a file in TOML that says which rules run, the least serious severity that is
reported and the parameters of the rules; `Linter::configured` runs what it says. `sheetrs lint` reads it from `--config` or
from `sheetrs-lint.toml` in the current directory (see [command line](../compile/cli.md#lint)). What a file does not write
keeps its default: an empty file is every rule, every severity and the parameters of `Config::default`.

```toml
select = ["perfectxl", "sheetrs/nested-if"]      # every rule when it is not written
ignore = ["perfectxl/hidden-rows"]               # wins over select
severity = "weakness"                            # risk, weakness or observation (the default)

[parameters]
max_sheets = 80
avoid_sheet_names = ["sheet", "copy", "hoja"]
nested_calls = { weakness = 6, risk = 9 }        # a step that is not written keeps its default
excelint_share = 0.1
today = 2026-12-04                               # a TOML date, "2026-12-04" or a serial number of the 1900 system
```

- A selector is the identifier of a rule or a namespace (`perfectxl`, `excelint`, `sheetrs`, with or without the `/`), which
  selects every rule of it. The rules that run are those that `select` names, less those that `ignore` names.
- The keys of `[parameters]` are the fields of `Config`, with their types: whole numbers for the counts, lists of strings,
  `{ weakness, risk }` for the steps (weakness at most risk), a number from 0 to 1 for `excelint_share`, and a TOML date without a time, a text `YYYY-MM-DD` or a serial number for `today`.
- The check is strict: a key that is not a setting or a parameter, a value of another type or out of range, and a selector
  that names no rule are errors that give the line and what is expected. A file that is not TOML gives the error of the
  parser.
- A rule none of whose identifiers is selected does not run, and the walk over the formulas is done only when a rule that
  runs reads them. A rule that reports under several identifiers (the four of the complexity of a formula, the three of
  ExceLint) runs whole when one of them is selected, and only the selected ones are reported; the chain of the complexity
  still ends at the first check that fires, and the share of fixes of ExceLint is counted over the three.
- `severity` drops the findings less serious than it from the report, so the exit code of `sheetrs lint` counts only the
  ones that remain.

## Observations

| Behaviour | Test |
| --- | --- |
| A file selects rules by identifier and by namespace, ignores some and sets the severity and the parameters; an empty file is the defaults. | `a_file_selects_rules_by_name_and_by_namespace_and_sets_parameters`, `an_empty_file_is_every_rule_with_the_defaults` in `sheetrs-lint` |
| Unknown keys and parameters, values of the wrong type or out of range, selectors that name no rule and text that is not TOML are refused with their line. | `what_is_not_a_setting_is_refused_with_its_line` |
| `today` is a serial number or a date `YYYY-MM-DD` that exists, written as text or as a TOML date. | `a_day_is_a_serial_or_a_date`, `a_file_selects_rules_by_name_and_by_namespace_and_sets_parameters` |
| Each rule selected alone reports what it reports in a whole run, so the rules that read formulas say so; a rule that reports under an identifier that it does not declare fails a debug run. | `each_rule_selected_alone_reports_what_it_reports_in_a_whole_run` |
| A rule that is not selected does not run, and the formulas are walked only when a rule that runs reads them. | `a_rule_that_is_not_selected_does_not_run_and_the_formulas_are_walked_only_for_a_rule_that_reads_them` |
| An identifier left out of a rule that reports several, and a severity under the floor, are not reported. | `an_identifier_left_out_of_a_rule_and_a_severity_under_the_floor_are_not_reported` |

## Open defects

| Defect | Stage | Depends on |
| --- | --- | --- |
| The per-sheet overrides of the parameters of the reference are not read. | linter | A key for a sheet in the file and the rules reading their parameters by sheet. |
