//! The rules that read what a formula refers to or calls: constants typed in it, lookups that are approximate or
//! fragile, whole columns and rows, and how many sheets it reads. They walk the tree of the formula, so text
//! inside strings is never code.

use sheetrs_core::CellPos;
use sheetrs_formula::ast::{Area, Expr, Function, Kind};

use crate::groups::report;
use crate::{Config, Rule, RuleId, Scope, Severity, Violation, formulas};

/// The name of the function that `expression` calls, when it calls one of the catalog.
fn called(expression: &Expr) -> Option<(&str, &[sheetrs_formula::ast::Argument])> {
    match &expression.kind {
        Kind::Call {
            function: Function::Known(name),
            arguments,
            ..
        } => Some((name.as_str(), arguments)),
        _ => None,
    }
}

/// Whether the argument is the literal that states the mode: `FALSE` or `0`, as `zero_only` says for
/// `MATCH`, where `FALSE` is not the exact mode.
fn states_exact(argument: Option<&sheetrs_formula::ast::Argument>, zero_only: bool) -> bool {
    let Some(argument) = argument else {
        return false;
    };
    match &argument.value.kind {
        Kind::Number(number) => number.abs() <= 0.0,
        Kind::Boolean(false) => !zero_only,
        _ => false,
    }
}

/// `CALC201`: a number typed in a formula (`A1*1.19`) hides an assumption. One violation for the cell, with each
/// distinct number once, in the order of the text. A number is not reported when it is in `ignore_hardcoded_num_values`,
/// when `ignore_hardcoded_int_values` is on and it is whole, or when `ignore_hardcoded_power_of_ten` is on and it
/// is a positive power of ten (`10`, `0.01`). Numbers in strings and in cell references are not numbers of the tree;
/// a leading minus sign is not part of the number. Cells without a formula are not read.
pub struct HardcodedNumber;

impl Rule for HardcodedNumber {
    fn id(&self) -> RuleId {
        "CALC201"
    }

    fn check(
        &self,
        workbook: &sheetrs_core::Workbook,
        config: &Config,
        found: &mut Vec<Violation>,
    ) {
        formulas::each_tree(workbook, |sheet, pos, expression, _| {
            let mut values: Vec<f64> = Vec::new();
            formulas::walk(expression, &mut |inner| {
                if let Kind::Number(number) = inner.kind
                    && !ignored(number, config)
                    && !values.iter().any(|seen| same(*seen, number))
                {
                    values.push(number);
                }
            });
            if !values.is_empty() {
                let listed: Vec<String> = values.iter().map(ToString::to_string).collect();
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Cell(sheet, pos),
                    severity: Severity::Weakness,
                    message: format!("Hardcoded values found in formula: {}", listed.join(", ")),
                });
            }
        });
    }
}

/// Whether two numbers are the same one, up to the last place: a relative difference, so that `3E-20` is not `0`.
fn same(a: f64, b: f64) -> bool {
    (a - b).abs() <= f64::EPSILON * a.abs().max(b.abs())
}

fn ignored(value: f64, config: &Config) -> bool {
    config
        .ignore_hardcoded_num_values
        .iter()
        .any(|ignored| same(*ignored, value))
        || (config.ignore_hardcoded_int_values && value.fract().abs() <= 0.0)
        // The shortest form of a power of ten in exponent notation has a mantissa of 1.
        || (config.ignore_hardcoded_power_of_ten
            && value > 0.0
            && format!("{value:e}").split('e').next() == Some("1"))
}

/// `CALC204`: a lookup that matches approximately. `VLOOKUP` and `HLOOKUP` when the fourth argument is not the
/// literal `FALSE` or `0`, `MATCH` when the third is not the literal `0`, and `LOOKUP` always. One violation for each
/// function in a cell, however many calls; `XLOOKUP` matches exactly by default and is not reported.
pub struct ApproximateLookup;

impl Rule for ApproximateLookup {
    fn id(&self) -> RuleId {
        "CALC204"
    }

    fn check(&self, workbook: &sheetrs_core::Workbook, _: &Config, found: &mut Vec<Violation>) {
        formulas::each_tree(workbook, |sheet, pos, expression, _| {
            let mut functions: Vec<&'static str> = Vec::new();
            formulas::walk(expression, &mut |inner| {
                let Some((name, arguments)) = called(inner) else {
                    return;
                };
                let approximate = match name {
                    "VLOOKUP" => Some(("VLOOKUP", !states_exact(arguments.get(3), false))),
                    "HLOOKUP" => Some(("HLOOKUP", !states_exact(arguments.get(3), false))),
                    "MATCH" => Some(("MATCH", !states_exact(arguments.get(2), true))),
                    "LOOKUP" => Some(("LOOKUP", true)),
                    _ => None,
                };
                if let Some((name, true)) = approximate
                    && !functions.contains(&name)
                {
                    functions.push(name);
                }
            });
            for name in functions {
                let message = match name {
                    "MATCH" => "MATCH uses approximate match (default). Set 3rd argument to 0 for exact match.".to_owned(),
                    "LOOKUP" => "LOOKUP always uses approximate match. Use XLOOKUP or INDEX/MATCH for exact match.".to_owned(),
                    other => format!(
                        "{other} uses approximate match (default). Add FALSE as 4th argument for exact match."
                    ),
                };
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Cell(sheet, pos),
                    severity: Severity::Weakness,
                    message,
                });
            }
        });
    }
}

/// `VUL604`: a call of `VLOOKUP`, `HLOOKUP` or `LOOKUP`, which depend on column positions or on the order of the
/// data. The mode is not looked at, so an exact `VLOOKUP(..., FALSE)` is reported too. The cells that touch and
/// call the same function are one violation of the sheet, with their box; a cell with two of them is in both.
pub struct ErrorProneFunction;

impl Rule for ErrorProneFunction {
    fn id(&self) -> RuleId {
        "VUL604"
    }

    fn check(&self, workbook: &sheetrs_core::Workbook, _: &Config, found: &mut Vec<Violation>) {
        const NAMES: [&str; 3] = ["VLOOKUP", "HLOOKUP", "LOOKUP"];
        let mut cells: [Vec<(usize, CellPos)>; 3] = [Vec::new(), Vec::new(), Vec::new()];
        formulas::each_tree(workbook, |sheet, pos, expression, _| {
            let mut present = [false; 3];
            formulas::walk(expression, &mut |inner| {
                if let Some((name, _)) = called(inner)
                    && let Some(which) = NAMES.iter().position(|candidate| *candidate == name)
                {
                    present[which] = true;
                }
            });
            for (which, present) in present.iter().enumerate() {
                if *present {
                    cells[which].push((sheet, pos));
                }
            }
        });
        for (name, cells) in NAMES.iter().zip(&cells) {
            report(found, self.id(), Severity::Weakness, cells, |place| {
                format!(
                    "Error-prone function {name}() found in range: {place}. Use XLOOKUP / INDEX+MATCH instead."
                )
            });
        }
    }
}

/// `REF307`: a whole column (`A:A`, `$B:$D`, `Sheet2!A:A`) or a whole row (`1:1`), which makes the calculation
/// slower and picks up what is added below the data. The cells that touch are one violation of the sheet, with
/// their box; columns and rows are grouped apart, and a cell with both counts as a column.
pub struct WholeLineReference;

impl Rule for WholeLineReference {
    fn id(&self) -> RuleId {
        "REF307"
    }

    fn check(&self, workbook: &sheetrs_core::Workbook, _: &Config, found: &mut Vec<Violation>) {
        let (mut columns, mut rows) = (Vec::new(), Vec::new());
        formulas::each_tree(workbook, |sheet, pos, expression, _| {
            let (mut has_columns, mut has_rows) = (false, false);
            formulas::walk(expression, &mut |inner| {
                if let Kind::Reference(reference) = &inner.kind {
                    match reference.area {
                        Area::Columns(..) => has_columns = true,
                        Area::Rows(..) => has_rows = true,
                        _ => {}
                    }
                }
            });
            if has_columns {
                columns.push((sheet, pos));
            } else if has_rows {
                rows.push((sheet, pos));
            }
        });
        report(found, self.id(), Severity::Weakness, &columns, |place| {
            format!(
                "Whole-column reference (e.g., A:A) found in range: {place}. Use bounded ranges for better performance."
            )
        });
        report(found, self.id(), Severity::Weakness, &rows, |place| {
            format!(
                "Whole-row reference (e.g., 1:1) found in range: {place}. Use bounded ranges for better performance."
            )
        });
    }
}

/// `CPX507`: a formula that reads at least `max_sheet_refs` distinct sheets (three by default; the comparison is
/// "at least"). A sheet is a name written before a `!`, names that differ in case are different and the sheet of the
/// formula counts when it is written. Both ends of a range of sheets count.
pub struct ManySheetReferences;

impl Rule for ManySheetReferences {
    fn id(&self) -> RuleId {
        "CPX507"
    }

    fn check(
        &self,
        workbook: &sheetrs_core::Workbook,
        config: &Config,
        found: &mut Vec<Violation>,
    ) {
        formulas::each_tree(workbook, |sheet, pos, expression, _| {
            let mut names: Vec<&str> = Vec::new();
            formulas::walk(expression, &mut |inner| {
                if let Kind::Reference(reference) = &inner.kind
                    && let Some(sheets) = &reference.sheets
                {
                    for name in std::iter::once(&sheets.first).chain(sheets.last.as_ref()) {
                        if !names.contains(&name.as_str()) {
                            names.push(name);
                        }
                    }
                }
            });
            if names.len() >= config.max_sheet_refs {
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Cell(sheet, pos),
                    severity: Severity::Weakness,
                    message: format!("Formula references {} distinct sheets.", names.len()),
                });
            }
        });
    }
}

/// The functions that `VUL606` takes as deprecated, with what replaces them; the list is fixed and does not depend
/// on the version of the program that saved the file.
const DEPRECATED: [(&str, &str); 15] = [
    ("CONCATENATE", "CONCAT / TEXTJOIN"),
    ("LOOKUP", "XLOOKUP / INDEX+MATCH"),
    ("FORECAST", "FORECAST.LINEAR"),
    ("STDEV", "STDEV.S"),
    ("STDEVP", "STDEV.P"),
    ("VAR", "VAR.S"),
    ("VARP", "VAR.P"),
    ("COVAR", "COVARIANCE.P"),
    ("MODE", "MODE.SNGL"),
    ("PERCENTILE", "PERCENTILE.INC"),
    ("PERCENTRANK", "PERCENTRANK.INC"),
    ("QUARTILE", "QUARTILE.INC"),
    ("RANK", "RANK.EQ"),
    ("CEILING", "CEILING.MATH"),
    ("FLOOR", "FLOOR.MATH"),
];

/// `VUL606`: a call of a deprecated function (the fixed list of `DEPRECATED`), which the replacement states better.
/// The replacements are not reported (`STDEV.S` is not `STDEV`). The cells that touch and call the same function are
/// one violation of the sheet, with their box; a cell with several is under each.
pub struct DeprecatedFunction;

impl Rule for DeprecatedFunction {
    fn id(&self) -> RuleId {
        "VUL606"
    }

    fn check(&self, workbook: &sheetrs_core::Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut cells: Vec<Vec<(usize, CellPos)>> = vec![Vec::new(); DEPRECATED.len()];
        formulas::each_tree(workbook, |sheet, pos, expression, _| {
            let mut present = [false; DEPRECATED.len()];
            formulas::walk(expression, &mut |inner| {
                if let Some((name, _)) = called(inner)
                    // XLSX writes `CEILING` and `FLOOR` for what the office calls `CEILING.XCL` and `FLOOR.XCL`.
                    && let Some(which) = DEPRECATED.iter().position(|(old, _)| {
                        *old == name || (name.strip_suffix(".XCL") == Some(old))
                    })
                {
                    present[which] = true;
                }
            });
            for (which, present) in present.iter().enumerate() {
                if *present {
                    cells[which].push((sheet, pos));
                }
            }
        });
        for ((name, replacement), cells) in DEPRECATED.iter().zip(&cells) {
            report(found, self.id(), Severity::Observation, cells, |place| {
                format!(
                    "Deprecated function {name}() found in range: {place}. Use {replacement}() instead."
                )
            });
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, Formula, Value, Workbook};

    use super::*;
    use crate::Linter;

    fn book(formulas: &[(u32, u32, &str)]) -> Workbook {
        let mut workbook = Workbook::new();
        for name in ["Data", "Other", "Third"] {
            let mut sheet = workbook.sheet_builder(name);
            if name == "Data" {
                for (row, col, text) in formulas {
                    sheet
                        .set(
                            CellPos {
                                row: *row,
                                col: *col,
                            },
                            &Cell {
                                value: Value::Number(0.0),
                                formula: Some(Formula::Text((*text).to_owned())),
                                stale: false,
                            },
                        )
                        .expect("cell");
                }
            }
            sheet.finish();
        }
        workbook
    }

    fn messages(workbook: &Workbook, config: Config, rule: RuleId) -> Vec<String> {
        Linter::new(config)
            .lint(workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == rule)
            .map(|violation| violation.message.clone())
            .collect()
    }

    #[test]
    fn hardcoded_numbers_are_listed_once_and_the_ignored_ones_are_left() {
        let workbook = book(&[
            (0, 0, "B1*1.19+1.19+3.14"),
            (1, 0, "B1*100+B2*12+LOG10(B1)"),
            (2, 0, "\"Value: 7.5\"&B1"),
            (3, 0, "B1*-0.07"),
        ]);
        assert_eq!(
            messages(&workbook, Config::default(), "CALC201"),
            [
                "Hardcoded values found in formula: 1.19, 3.14",
                "Hardcoded values found in formula: 0.07",
            ]
        );
    }

    #[test]
    fn a_tiny_number_is_not_the_zero_of_the_list_and_false_with_parentheses_is_not_exact() {
        let workbook = book(&[
            (0, 0, "B1*3E-20+B2*4E-20"),
            (1, 0, "VLOOKUP(B1,D1:E9,2,FALSE())"),
        ]);
        assert_eq!(
            messages(&workbook, Config::default(), "CALC201"),
            ["Hardcoded values found in formula: 0.00000000000000000003, 0.00000000000000000004"]
        );
        assert_eq!(
            messages(&workbook, Config::default(), "CALC204"),
            [
                "VLOOKUP uses approximate match (default). Add FALSE as 4th argument for exact match."
            ]
        );
    }

    #[test]
    fn the_ignore_parameters_change_what_is_reported() {
        let workbook = book(&[(0, 0, "B1*100+B2*7+B3*2.5")]);
        let config = Config {
            ignore_hardcoded_power_of_ten: false,
            ignore_hardcoded_int_values: true,
            ignore_hardcoded_num_values: Vec::new(),
            ..Config::default()
        };
        assert_eq!(
            messages(&workbook, config, "CALC201"),
            ["Hardcoded values found in formula: 2.5"]
        );
        let none = Config {
            ignore_hardcoded_num_values: Vec::new(),
            ignore_hardcoded_power_of_ten: false,
            ..Config::default()
        };
        assert_eq!(
            messages(&workbook, none, "CALC201"),
            ["Hardcoded values found in formula: 100, 7, 2.5"]
        );
    }

    #[test]
    fn lookups_without_an_exact_mode_are_reported_once_per_function() {
        let workbook = book(&[
            (0, 0, "VLOOKUP(B1,D1:E9,2)+VLOOKUP(B2,D1:E9,2,TRUE)"),
            (1, 0, "VLOOKUP(B1,D1:E9,2,FALSE)+HLOOKUP(B1,D1:E9,2,0)"),
            (2, 0, "MATCH(B1,D1:D9)+MATCH(B1,D1:D9,1)"),
            (3, 0, "MATCH(B1,D1:D9,0)+LOOKUP(B1,D1:D9)"),
            (4, 0, "VLOOKUP(B1,D1:E9,2,B2)"),
        ]);
        assert_eq!(
            messages(&workbook, Config::default(), "CALC204"),
            [
                "VLOOKUP uses approximate match (default). Add FALSE as 4th argument for exact match.",
                "MATCH uses approximate match (default). Set 3rd argument to 0 for exact match.",
                "LOOKUP always uses approximate match. Use XLOOKUP or INDEX/MATCH for exact match.",
                "VLOOKUP uses approximate match (default). Add FALSE as 4th argument for exact match.",
            ]
        );
    }

    #[test]
    fn the_lookups_that_depend_on_position_are_grouped_by_function() {
        let workbook = book(&[
            (0, 0, "VLOOKUP(B1,D1:E9,2,FALSE)"),
            (1, 0, "VLOOKUP(B2,D1:E9,2,FALSE)+LOOKUP(B2,D1:D9)"),
            (5, 0, "XLOOKUP(B1,D1:D9,E1:E9)"),
        ]);
        assert_eq!(
            messages(&workbook, Config::default(), "VUL604"),
            [
                "Error-prone function VLOOKUP() found in range: A1:A2. Use XLOOKUP / INDEX+MATCH instead.",
                "Error-prone function LOOKUP() found in range: A2. Use XLOOKUP / INDEX+MATCH instead.",
            ]
        );
    }

    #[test]
    fn whole_columns_and_rows_are_grouped_apart() {
        let workbook = book(&[
            (0, 0, "SUM(B:B)"),
            (1, 0, "SUM(B:B)+SUM(2:2)"),
            (4, 0, "SUM(3:3)"),
            (6, 0, "SUM(B1:B9)"),
        ]);
        assert_eq!(
            messages(&workbook, Config::default(), "REF307"),
            [
                "Whole-column reference (e.g., A:A) found in range: A1:A2. Use bounded ranges for better performance.",
                "Whole-row reference (e.g., 1:1) found in range: A5. Use bounded ranges for better performance.",
            ]
        );
    }

    #[test]
    fn three_distinct_sheets_are_enough() {
        let workbook = book(&[
            (0, 0, "Data!B1+Other!B1+Third!B1"),
            (1, 0, "Other!B1+Other!B2+Third!B1"),
            (2, 0, "Other!B1+Other!B2"),
        ]);
        assert_eq!(
            messages(&workbook, Config::default(), "CPX507"),
            ["Formula references 3 distinct sheets."]
        );
    }

    #[test]
    fn deprecated_functions_are_grouped_and_the_replacements_are_not_reported() {
        let workbook = book(&[
            (0, 0, "STDEV(B1:B9)"),
            (1, 0, "STDEV(B1:B9)+CONCATENATE(B1,B2)"),
            (2, 0, "STDEV.S(B1:B9)"),
            (4, 0, "CEILING(B1,1)"),
        ]);
        assert_eq!(
            messages(&workbook, Config::default(), "VUL606"),
            [
                "Deprecated function CONCATENATE() found in range: A2. Use CONCAT / TEXTJOIN() instead.",
                "Deprecated function STDEV() found in range: A1:A2. Use STDEV.S() instead.",
                "Deprecated function CEILING() found in range: A5. Use CEILING.MATH() instead.",
            ]
        );
    }
}
