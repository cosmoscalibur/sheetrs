//! The rules that read what a formula refers to or calls: constants typed in it, lookups that are approximate or
//! fragile, whole columns and rows, and how many sheets it reads. They walk the tree of the formula, so text
//! inside strings is never code.

use sheetrs_core::{CellPos, Workbook};
use sheetrs_formula::ast::{Area, Expr, Function, Kind};

use crate::groups::report;
use crate::{Config, FormulaCell, Rule, RuleId, Scope, Severity, Violation, formulas};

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

/// `perfectxl/hardcoded-number-in-formula`: a number typed in a formula (`A1*1.19`) hides an assumption. The numbers that the source of the rule
/// documents are left out:
///
/// - `0` and `1` anywhere, and the percentages `10%`, `25%`, `50%`, `75%` and `100%`;
/// - as an operand of `*` or `/`: `0.5`, `2`, `10`, `100`, `1000`, `4`, `7`, `12`, `24`, `30`, `31`, `52`, `53`,
///   `60`, `365`, `366`, `365.25` and `3600`;
/// - a number that is an argument of the functions of [`ARGUMENT_FUNCTIONS`].
///
/// Of the others, the common numbers (`0.25`, `0.5`, `0.75`, `2` to `5`, `7`, `12` and the powers of ten from
/// `0.000001` to `1000000`) are an observation and any other is a risk. One violation of each severity for the
/// cell, with each distinct number once, in the order of the text. Numbers in strings and in references are not
/// numbers of the tree; the sign of a negative number is not part of it. A formula that the model cannot read is
/// not examined.
pub struct HardcodedNumber;

/// The functions whose numeric arguments are not reported as hardcoded.
const ARGUMENT_FUNCTIONS: &[&str] = &[
    "AGGREGATE",
    "SUBTOTAL",
    "HLOOKUP",
    "MATCH",
    "VLOOKUP",
    "XLOOKUP",
    "XMATCH",
    "ADDRESS",
    "DROP",
    "EXPAND",
    "INDEX",
    "OFFSET",
    "SORT",
    "TAKE",
    "DATE",
    "EDATE",
    "EOMONTH",
    "TIME",
    "CEILING",
    "CEILING.MATH",
    "CEILING.PRECISE",
    "FIXED",
    "FLOOR",
    "FLOOR.MATH",
    "FLOOR.PRECISE",
    "ISO.CEILING",
    "ROUND",
    "ROUNDDOWN",
    "ROUNDUP",
    "TRUNC",
    "CHAR",
    "FIND",
    "FINDB",
    "LEFT",
    "LEFTB",
    "MID",
    "MIDB",
    "REPLACE",
    "REPLACEB",
    "REPT",
    "RIGHT",
    "RIGHTB",
    "SEARCH",
    "SEARCHB",
    "SUBSTITUTE",
    "UNICHAR",
    "LARGE",
    "SMALL",
    "PERCENTRANK",
    "PERCENTRANK.INC",
    "PERCENTRANK.EXC",
    "PERCENTILE",
    "PERCENTILE.INC",
    "PERCENTILE.EXC",
    "QUARTILE",
    "QUARTILE.INC",
];

const FACTORS: &[f64] = &[
    0.5, 2.0, 10.0, 100.0, 1000.0, 4.0, 7.0, 12.0, 24.0, 30.0, 31.0, 52.0, 53.0, 60.0, 365.0,
    366.0, 365.25, 3600.0,
];
const PERCENTAGES: &[f64] = &[10.0, 25.0, 50.0, 75.0, 100.0];
const COMMON: &[f64] = &[
    0.25, 0.5, 0.75, 2.0, 3.0, 4.0, 5.0, 7.0, 12.0, 0.000_001, 0.000_01, 0.000_1, 0.001, 0.01, 0.1,
    10.0, 100.0, 1000.0, 10_000.0, 100_000.0,
];

/// Where a number stands in its formula, which decides whether it is left out.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Place<'a> {
    Plain,
    Percent,
    Factor,
    Argument(&'a str),
}

fn is_one_of(list: &[f64], value: f64) -> bool {
    list.iter().any(|listed| same(*listed, value))
}

fn collect_numbers<'a>(
    expression: &'a Expr,
    place: Place<'a>,
    risks: &mut Vec<f64>,
    observations: &mut Vec<f64>,
) {
    use sheetrs_formula::ast::Binary;
    match &expression.kind {
        Kind::Number(number) => {
            let number = *number;
            let left_out = is_one_of(&[0.0, 1.0], number)
                || (place == Place::Percent && is_one_of(PERCENTAGES, number))
                || (place == Place::Factor && is_one_of(FACTORS, number))
                || matches!(place, Place::Argument(name) if ARGUMENT_FUNCTIONS.contains(&name));
            if left_out {
                return;
            }
            let target = if is_one_of(COMMON, number) {
                observations
            } else {
                risks
            };
            if !target.iter().any(|seen| same(*seen, number)) {
                target.push(number);
            }
        }
        Kind::Call {
            function: Function::Known(name),
            arguments,
            ..
        } => {
            for argument in arguments {
                collect_numbers(&argument.value, Place::Argument(name), risks, observations);
            }
        }
        Kind::Call { arguments, .. } => {
            for argument in arguments {
                collect_numbers(&argument.value, Place::Plain, risks, observations);
            }
        }
        Kind::Percent(inner, _) => collect_numbers(inner, Place::Percent, risks, observations),
        Kind::Unary(_, inner) | Kind::Group(inner, _) => {
            collect_numbers(inner, place_for_group(place), risks, observations);
        }
        Kind::Chain { first, links } => {
            // The operators of a chain have one precedence, so they all make factors or none does.
            let side = if links
                .iter()
                .any(|link| matches!(link.operator, Binary::Multiply | Binary::Divide))
            {
                Place::Factor
            } else {
                Place::Plain
            };
            collect_numbers(first, side, risks, observations);
            for link in links {
                collect_numbers(&link.operand, side, risks, observations);
            }
        }
        Kind::Array(rows, _) => {
            for (item, _) in rows.iter().flatten() {
                collect_numbers(item, Place::Plain, risks, observations);
            }
        }
        _ => {}
    }
}

/// A sign or a group keeps a number where it was: `-2` is a factor in `A1*-2`.
fn place_for_group(place: Place<'_>) -> Place<'_> {
    place
}

impl Rule for HardcodedNumber {
    fn id(&self) -> RuleId {
        "perfectxl/hardcoded-number-in-formula"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, found: &mut Vec<Violation>) {
        let FormulaCell {
            sheet,
            pos,
            tree: Some(expression),
            ..
        } = *formula
        else {
            return;
        };
        let (mut risks, mut observations) = (Vec::new(), Vec::new());
        collect_numbers(expression, Place::Plain, &mut risks, &mut observations);
        for (severity, values) in [
            (Severity::Risk, risks),
            (Severity::Observation, observations),
        ] {
            if !values.is_empty() {
                let listed: Vec<String> = values.iter().map(ToString::to_string).collect();
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Cell(sheet, pos),
                    severity,
                    message: format!("Hardcoded values found in formula: {}", listed.join(", ")),
                });
            }
        }
    }
}

/// Whether two numbers are the same one, up to the last place: a relative difference, so that `3E-20` is not `0`.
fn same(a: f64, b: f64) -> bool {
    (a - b).abs() <= f64::EPSILON * a.abs().max(b.abs())
}

/// `perfectxl/approximate-lookup`: a lookup that matches approximately. `VLOOKUP` and `HLOOKUP` when the fourth argument is not the
/// literal `FALSE` or `0`, and `MATCH` when the third is not the literal `0`. One violation for each function in a
/// cell, however many calls; `XLOOKUP` matches exactly by default and `LOOKUP` is reported by `perfectxl/error-prone-function`.
pub struct ApproximateLookup;

impl Rule for ApproximateLookup {
    fn id(&self) -> RuleId {
        "perfectxl/approximate-lookup"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, found: &mut Vec<Violation>) {
        let FormulaCell {
            sheet,
            pos,
            tree: Some(expression),
            ..
        } = *formula
        else {
            return;
        };
        let mut functions: Vec<&'static str> = Vec::new();
        formulas::walk(expression, &mut |inner| {
            let Some((name, arguments)) = called(inner) else {
                return;
            };
            let approximate = match name {
                "VLOOKUP" => Some(("VLOOKUP", !states_exact(arguments.get(3), false))),
                "HLOOKUP" => Some(("HLOOKUP", !states_exact(arguments.get(3), false))),
                "MATCH" => Some(("MATCH", !states_exact(arguments.get(2), true))),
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
                "MATCH" => {
                    "MATCH uses approximate match (default). Set 3rd argument to 0 for exact match."
                        .to_owned()
                }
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
    }
}

/// The functions that `perfectxl/error-prone-function` reports, which lead to errors by how they are designed or used: the arguments that
/// depend on a language, the references that a move does not update and the assumption that data is sorted.
const ERROR_PRONE: &[&str] = &[
    "CELL", "INFO", "OFFSET", "LOOKUP", "VLOOKUP", "HLOOKUP", "TEXT", "INDIRECT",
];

/// `perfectxl/error-prone-function`: a call of one of the functions of [`ERROR_PRONE`], whatever its arguments, so an exact
/// `VLOOKUP(..., FALSE)` is reported too. The cells that touch and call the same function are one violation of the
/// sheet, with their box; a cell with two of them is in both.
#[derive(Default)]
pub struct ErrorProneFunction {
    /// The cells of each function of [`ERROR_PRONE`].
    cells: [Vec<(usize, CellPos)>; ERROR_PRONE.len()],
}

impl Rule for ErrorProneFunction {
    fn id(&self) -> RuleId {
        "perfectxl/error-prone-function"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        let Some(expression) = formula.tree else {
            return;
        };
        let mut present = vec![false; ERROR_PRONE.len()];
        formulas::walk(expression, &mut |inner| {
            if let Some((name, _)) = called(inner)
                && let Some(which) = ERROR_PRONE.iter().position(|candidate| *candidate == name)
            {
                present[which] = true;
            }
        });
        for (which, present) in present.iter().enumerate() {
            if *present {
                self.cells[which].push((formula.sheet, formula.pos));
            }
        }
    }

    fn finish(&mut self, _: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for (name, cells) in ERROR_PRONE.iter().zip(&std::mem::take(&mut self.cells)) {
            report(found, self.id(), Severity::Weakness, cells, |place| {
                format!("Error-prone function {name}() found in range: {place}.")
            });
        }
    }
}

/// `sheetrs/whole-line-reference`: a whole column (`A:A`, `$B:$D`, `Sheet2!A:A`) or a whole row (`1:1`), which makes the calculation
/// slower and picks up what is added below the data. The cells that touch are one violation of the sheet, with
/// their box; columns and rows are grouped apart, and a cell with both counts as a column.
#[derive(Default)]
pub struct WholeLineReference {
    /// The cells that read a whole column.
    columns: Vec<(usize, CellPos)>,
    /// The cells that read a whole row and no whole column.
    rows: Vec<(usize, CellPos)>,
}

impl Rule for WholeLineReference {
    fn id(&self) -> RuleId {
        "sheetrs/whole-line-reference"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        let Some(expression) = formula.tree else {
            return;
        };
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
            self.columns.push((formula.sheet, formula.pos));
        } else if has_rows {
            self.rows.push((formula.sheet, formula.pos));
        }
    }

    fn finish(&mut self, _: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let (columns, rows) = (
            std::mem::take(&mut self.columns),
            std::mem::take(&mut self.rows),
        );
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

/// `sheetrs/many-sheets-read`: a formula that reads at least `max_sheet_refs` distinct sheets (three by default; the comparison is
/// "at least"). A sheet is a name written before a `!`, names that differ in case are different and the sheet of the
/// formula counts when it is written. Both ends of a range of sheets count.
pub struct ManySheetReferences;

impl Rule for ManySheetReferences {
    fn id(&self) -> RuleId {
        "sheetrs/many-sheets-read"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(
        &mut self,
        formula: &FormulaCell<'_>,
        config: &Config,
        found: &mut Vec<Violation>,
    ) {
        let FormulaCell {
            sheet,
            pos,
            tree: Some(expression),
            ..
        } = *formula
        else {
            return;
        };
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
    }
}

/// `perfectxl/multiple-sheet-reference`: a formula with a reference over several sheets (`Sheet1:Sheet3!A1`), which gives the order of the
/// sheets a meaning. One violation for the cell, a risk. A formula that the model cannot read is not examined.
pub struct MultipleSheetReference;

impl Rule for MultipleSheetReference {
    fn id(&self) -> RuleId {
        "perfectxl/multiple-sheet-reference"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, found: &mut Vec<Violation>) {
        let FormulaCell {
            sheet,
            pos,
            tree: Some(expression),
            ..
        } = *formula
        else {
            return;
        };
        let mut three_d = false;
        formulas::walk(expression, &mut |inner| {
            if let Kind::Reference(reference) = &inner.kind
                && reference
                    .sheets
                    .as_ref()
                    .is_some_and(|sheets| sheets.last.is_some())
            {
                three_d = true;
            }
        });
        if three_d {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Cell(sheet, pos),
                severity: Severity::Risk,
                message: "Formula refers to a range of sheets.".to_owned(),
            });
        }
    }
}

/// The functions that `perfectxl/deprecated-function` takes as deprecated, as the source of the rule lists them.
const DEPRECATED: &[&str] = &[
    "BETADIST",
    "BETAINV",
    "BINOMDIST",
    "CEILING",
    "CEILING.PRECISE",
    "CHIDIST",
    "CHIINV",
    "CHITEST",
    "CONCATENATE",
    "CONFIDENCE",
    "COVAR",
    "CRITBINOM",
    "DATEDIF",
    "EXPONDIST",
    "FALSE",
    "FDIST",
    "FINV",
    "FLOOR",
    "FORECAST",
    "FTEST",
    "GAMMADIST",
    "GAMMAINV",
    "HYPGEOMDIST",
    "ISO.CEILING",
    "JIS",
    "LOGINV",
    "LOGNORMDIST",
    "N",
    "MODE",
    "NEGBINOMDIST",
    "NORMDIST",
    "NORMINV",
    "NORMSDIST",
    "NORMSINV",
    "PERCENTILE",
    "PERCENTRANK",
    "POISSON",
    "QUARTILE",
    "RANK",
    "SINGLE",
    "STDEV",
    "STDEVP",
    "T",
    "TDIST",
    "TINV",
    "TRUE",
    "TTEST",
    "VALUE",
    "VAR",
    "VARP",
    "WEIBULL",
    "ZTEST",
];

/// `perfectxl/deprecated-function`: a call of a function of [`DEPRECATED`]. One violation for each function in the workbook, at the first
/// cell that calls it, however many cells do; the replacements are not reported (`STDEV.S` is not `STDEV`). A
/// formula that the model cannot read is not examined.
#[derive(Default)]
pub struct DeprecatedFunction {
    /// The first cell that calls each function of [`DEPRECATED`].
    first: Vec<Option<(usize, CellPos)>>,
    /// The calls of each function of [`DEPRECATED`].
    calls: Vec<usize>,
}

impl Rule for DeprecatedFunction {
    fn id(&self) -> RuleId {
        "perfectxl/deprecated-function"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check(&mut self, _: &Workbook, _: &Config, _: &mut Vec<Violation>) {
        self.first = vec![None; DEPRECATED.len()];
        self.calls = vec![0; DEPRECATED.len()];
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        let Some(expression) = formula.tree else {
            return;
        };
        formulas::walk(expression, &mut |inner| {
            let Kind::Call { function, .. } = &inner.kind else {
                return;
            };
            let (Function::Known(name) | Function::UserDefined(name) | Function::Unknown(name)) =
                function;
            let upper = name.to_ascii_uppercase();
            // XLSX writes `CEILING` and `FLOOR` for what the office calls `CEILING.XCL` and `FLOOR.XCL`.
            let upper = upper.strip_suffix(".XCL").unwrap_or(&upper);
            let upper = upper.strip_prefix("_XLFN.").unwrap_or(upper);
            if let Some(which) = DEPRECATED.iter().position(|listed| *listed == upper) {
                self.first[which].get_or_insert((formula.sheet, formula.pos));
                self.calls[which] += 1;
            }
        });
    }

    fn finish(&mut self, _: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let (first, calls) = (
            std::mem::take(&mut self.first),
            std::mem::take(&mut self.calls),
        );
        let mut hits: Vec<(usize, &str, (usize, CellPos))> = first
            .iter()
            .enumerate()
            .filter_map(|(which, at)| at.map(|at| (which, DEPRECATED[which], at)))
            .collect();
        hits.sort_by_key(|(_, _, (sheet, pos))| (*sheet, pos.row, pos.col));
        for (which, name, (sheet, pos)) in hits {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Cell(sheet, pos),
                severity: Severity::Observation,
                message: format!(
                    "Deprecated function {name}() found ({} calls); the first is here.",
                    calls[which]
                ),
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

    fn severities(workbook: &Workbook, rule: RuleId) -> Vec<(Severity, String)> {
        Linter::new(Config::default())
            .lint(workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == rule)
            .map(|violation| (violation.severity, violation.message.clone()))
            .collect()
    }

    #[test]
    fn hardcoded_numbers_are_graded_and_listed_once() {
        let workbook = book(&[
            (0, 0, "B1*1.19+1.19+3.14"),
            (1, 0, "B1*100+B2*12+LOG10(B1)"),
            (2, 0, "\"Value: 7.5\"&B1"),
            (3, 0, "B1+0.07+3+5"),
        ]);
        assert_eq!(
            severities(&workbook, "perfectxl/hardcoded-number-in-formula"),
            [
                (
                    Severity::Risk,
                    "Hardcoded values found in formula: 1.19, 3.14".to_owned()
                ),
                (
                    Severity::Risk,
                    "Hardcoded values found in formula: 0.07".to_owned()
                ),
                (
                    Severity::Observation,
                    "Hardcoded values found in formula: 3, 5".to_owned()
                ),
            ]
        );
    }

    #[test]
    fn numbers_are_left_out_by_where_they_stand() {
        let workbook = book(&[
            (0, 0, "B1*50%+B2*25%"),
            (1, 0, "B1+365"),
            (2, 0, "B1*365+B2/12"),
            (3, 0, "ROUND(B1,2)+VLOOKUP(B1,D1:E9,2,0)"),
            (4, 0, "B1+0+1"),
            (5, 0, "B1*-2"),
        ]);
        assert_eq!(
            severities(&workbook, "perfectxl/hardcoded-number-in-formula"),
            [(
                Severity::Risk,
                "Hardcoded values found in formula: 365".to_owned()
            )]
        );
    }

    #[test]
    fn a_tiny_number_is_not_the_zero_of_the_list() {
        let workbook = book(&[(0, 0, "B1*3E-20+B2*4E-20")]);
        assert_eq!(
            messages(
                &workbook,
                Config::default(),
                "perfectxl/hardcoded-number-in-formula"
            ),
            ["Hardcoded values found in formula: 0.00000000000000000003, 0.00000000000000000004"]
        );
    }

    #[test]
    fn false_with_parentheses_is_not_exact() {
        let workbook = book(&[(1, 0, "VLOOKUP(B1,D1:E9,2,FALSE())")]);
        assert_eq!(
            messages(&workbook, Config::default(), "perfectxl/approximate-lookup"),
            [
                "VLOOKUP uses approximate match (default). Add FALSE as 4th argument for exact match."
            ]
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
            messages(&workbook, Config::default(), "perfectxl/approximate-lookup"),
            [
                "VLOOKUP uses approximate match (default). Add FALSE as 4th argument for exact match.",
                "MATCH uses approximate match (default). Set 3rd argument to 0 for exact match.",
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
            messages(
                &workbook,
                Config::default(),
                "perfectxl/error-prone-function"
            ),
            [
                "Error-prone function LOOKUP() found in range: A2.",
                "Error-prone function VLOOKUP() found in range: A1:A2.",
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
            messages(&workbook, Config::default(), "sheetrs/whole-line-reference"),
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
            messages(&workbook, Config::default(), "sheetrs/many-sheets-read"),
            ["Formula references 3 distinct sheets."]
        );
    }

    #[test]
    fn a_range_of_sheets_is_a_risk_and_two_sheets_are_not() {
        let workbook = book(&[(0, 0, "SUM(Data:Third!B1)"), (1, 0, "Other!B1+Third!B1")]);
        assert_eq!(
            severities(&workbook, "perfectxl/multiple-sheet-reference"),
            [(
                Severity::Risk,
                "Formula refers to a range of sheets.".to_owned()
            )]
        );
    }

    #[test]
    fn a_deprecated_function_is_reported_once_at_its_first_cell() {
        let workbook = book(&[
            (0, 0, "STDEV(B1:B9)"),
            (1, 0, "STDEV(B1:B9)+CONCATENATE(B1,B2)"),
            (2, 0, "STDEV.S(B1:B9)"),
            (4, 0, "CEILING(B1,1)+N(B1)"),
        ]);
        assert_eq!(
            messages(
                &workbook,
                Config::default(),
                "perfectxl/deprecated-function"
            ),
            [
                "Deprecated function STDEV() found (2 calls); the first is here.",
                "Deprecated function CONCATENATE() found (1 calls); the first is here.",
                "Deprecated function CEILING() found (1 calls); the first is here.",
                "Deprecated function N() found (1 calls); the first is here.",
            ]
        );
    }
}
