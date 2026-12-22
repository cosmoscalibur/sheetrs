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

[sheets."Raw data"]                              # the name of a sheet, without regard to case
ignore = ["sheetrs/long-text"]                   # nothing of these rules is reported about the sheet

[sheets."Raw data".parameters]                   # the others are those of [parameters]
max_text_length = 2000
```

- A selector is the identifier of a rule or a namespace (`perfectxl`, `excelint`, `sheetrs`, with or without the `/`), which
  selects every rule of it. The rules that run are those that `select` names, less those that `ignore` names.
- The keys of `[parameters]` are the fields of `Config`, with their types: whole numbers for the counts, lists of strings,
  `{ weakness, risk }` for the steps (weakness at most risk), a number from 0 to 1 for `excelint_share`.
  The moment that `perfectxl/old-spreadsheet` measures an age to is not a setting: it is the clock of the caller (`--now` of `sheetrs lint`), and a `today` key is a parameter that does not exist.
- The check is strict: a key that is not a setting or a parameter, a value of another type or out of range, and a selector
  that names no rule are errors that give the line and what is expected. A file that is not TOML gives the error of the
  parser.
- A rule none of whose identifiers is selected does not run, and the walk over the formulas is done only when a rule that
  runs reads them. A rule that reports under several identifiers (the four of the complexity of a formula, the three of
  ExceLint) runs whole when one of them is selected, and only the selected ones are reported; the chain of the complexity
  still ends at the first check that fires, and the share of fixes of ExceLint is counted over the three.
- A sheet sets the parameters of the rules that look at it; `max_sheets` is of the workbook, and a sheet that sets it is
  refused. A table of a sheet that the workbook does not have changes nothing.
- `severity` drops the findings less serious than it from the report, so the exit code of `sheetrs lint` counts only the
  ones that remain.

## Observations

| Behaviour | Test |
| --- | --- |
| A file selects rules by identifier and by namespace, ignores some and sets the severity and the parameters; an empty file is the defaults. | `a_file_sets_the_severity`, `a_file_sets_the_limit_of_sheets`, `a_file_sets_the_steps_it_names_and_leaves_the_others`, `a_file_sets_the_names_of_sheets_to_avoid`, `a_file_sets_the_share_of_the_excelint_rules`, `a_file_selects_the_rules_of_a_namespace`, `a_file_selects_a_rule_by_name`, `a_file_ignores_the_rules_it_names`, `a_file_leaves_out_the_rules_that_it_does_not_select`, `an_empty_file_is_the_default_settings`, `an_empty_file_selects_every_rule` in `sheetrs-lint` |
| Unknown keys and parameters, values of the wrong type or out of range, selectors that name no rule and text that is not TOML are refused with their line. | `what_is_not_a_setting_is_refused_with_its_line` |
| A sheet has its own parameters and ignored rules. | `a_sheet_sets_its_own_parameters_and_ignores_rules`, `a_sheet_cannot_set_a_parameter_of_the_workbook` |
| Each rule selected alone reports what it reports in a whole run, so the rules that read formulas say so; a rule that reports under an identifier that it does not declare fails a debug run. | `each_rule_selected_alone_reports_what_it_reports_in_a_whole_run` |
| A rule that is not selected does not run, and the formulas are walked only when a rule that runs reads them. | `only_the_selected_rules_run`, `the_formulas_are_not_walked_for_rules_that_do_not_read_them`, `the_formulas_are_walked_for_a_rule_that_reads_them` |
| An identifier left out of a rule that reports several, and a severity under the floor, are not reported. | `the_identifiers_selected_by_name_are_reported`, `an_identifier_left_out_of_a_rule_is_not_reported`, `a_severity_under_the_floor_is_not_reported`, `an_identifier_left_out_of_a_rule_and_a_severity_floor_apply_together` |

## Open defects

None known.
