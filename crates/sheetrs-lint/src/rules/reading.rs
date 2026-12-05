//! The checks of `PerfectXL` about what a formula reads: a reference that names its own sheet, a cell counted more than
//! once and a reference to a cell that shows an error.

use std::collections::{BTreeMap, BTreeSet};

use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS, ValueRef, Workbook};
use sheetrs_formula::ast::{Area, Expr, Function, Kind, Reference};

use super::consistency::AGGREGATES;
use crate::groups::report;
use crate::{Config, FormulaCell, Rule, RuleId, Scope, Severity, Violation};

/// The rows and columns of an area, first and last of each, whole lines taken to the edge of the sheet.
fn rectangle(area: Area) -> (u32, u32, u32, u32) {
    match area {
        Area::Cell(cell) => (
            cell.row.index,
            cell.col.index,
            cell.row.index,
            cell.col.index,
        ),
        Area::Range(a, b) => (
            a.row.index.min(b.row.index),
            a.col.index.min(b.col.index),
            a.row.index.max(b.row.index),
            a.col.index.max(b.col.index),
        ),
        Area::Columns(a, b) => (0, a.index.min(b.index), MAX_ROWS - 1, a.index.max(b.index)),
        Area::Rows(a, b) => (a.index.min(b.index), 0, a.index.max(b.index), MAX_COLS - 1),
    }
}

/// The rows and columns of an area as `rectangle` gives them, and the sheet its reference names, if it names one.
type Covered<'a> = (Option<&'a str>, (u32, u32, u32, u32));

/// The sheet that a reference reads, by index, when it names one sheet or none.
fn sheet_of(reference: &Reference, own: usize, names: &[String]) -> Option<usize> {
    match &reference.sheets {
        None => Some(own),
        Some(sheets) if sheets.last.is_none() => names
            .iter()
            .position(|name| name.eq_ignore_ascii_case(&sheets.first)),
        Some(_) => None,
    }
}

fn sheet_names(workbook: &Workbook) -> Vec<String> {
    workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect()
}

/// `perfectxl/current-sheet-reference`: a reference that writes the name of the sheet the formula is on, which makes
/// the formula longer and no clearer. An observation; the cells that touch are one violation of the sheet.
#[derive(Default)]
pub struct CurrentSheetReference {
    names: Vec<String>,
    cells: Vec<(usize, CellPos)>,
}

impl Rule for CurrentSheetReference {
    fn id(&self) -> RuleId {
        "perfectxl/current-sheet-reference"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, _: &mut Vec<Violation>) {
        self.names = sheet_names(workbook);
        self.cells.clear();
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        let Some(tree) = formula.tree else { return };
        let mut named = false;
        crate::formulas::walk(tree, &mut |node| {
            if let Kind::Reference(reference) = &node.kind
                && sheet_of(reference, formula.sheet, &self.names) == Some(formula.sheet)
                && reference.sheets.is_some()
            {
                named = true;
            }
        });
        if named {
            self.cells.push((formula.sheet, formula.pos));
        }
    }

    fn finish(&mut self, _: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        report(
            found,
            self.id(),
            Severity::Observation,
            &self.cells,
            |place| format!("References that name their own sheet in range: {place}"),
        );
        self.cells.clear();
    }
}

/// `perfectxl/double-count`: two arguments of one call of `SUM`, `AVERAGE`, `COUNT`, `COUNTA`, `MAX`, `MIN`,
/// `PRODUCT` or `MEDIAN` that cover the same cell, a subtotal taken into a total. A cell that is counted twice is a
/// risk and one that is counted three times or more a weakness, because it is then likelier to be meant. One
/// violation for the cell of the formula. The source does not limit the check to these calls; reading every repeat of
/// a reference (`IF(A1>0,A1,0)`) would report formulas that are right.
pub struct DoubleCount;

impl Rule for DoubleCount {
    fn id(&self) -> RuleId {
        "perfectxl/double-count"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, found: &mut Vec<Violation>) {
        let Some(tree) = formula.tree else { return };
        let mut times = 1;
        crate::formulas::walk(tree, &mut |node| {
            times = times.max(repeats(node));
        });
        if times >= 2 {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Cell(formula.sheet, formula.pos),
                severity: if times == 2 {
                    Severity::Risk
                } else {
                    Severity::Weakness
                },
                message: format!("A cell is counted {times} times in the same call."),
            });
        }
    }
}

/// How many times the arguments of an aggregating call cover their most covered cell; 1 when none repeats.
fn repeats(node: &Expr) -> usize {
    let Kind::Call {
        function: Function::Known(name),
        arguments,
        ..
    } = &node.kind
    else {
        return 1;
    };
    if !AGGREGATES.contains(&name.as_str()) {
        return 1;
    }
    let areas: Vec<Covered<'_>> = arguments
        .iter()
        .filter_map(|argument| match &argument.value.kind {
            Kind::Reference(reference)
                if reference.sheets.as_ref().is_none_or(|s| s.last.is_none()) =>
            {
                Some((
                    reference
                        .sheets
                        .as_ref()
                        .map(|sheets| sheets.first.as_str()),
                    rectangle(reference.area),
                ))
            }
            _ => None,
        })
        .take(50)
        .collect();
    let overlap = |a: &(u32, u32, u32, u32), b: &(u32, u32, u32, u32)| {
        (a.0.max(b.0), a.1.max(b.1), a.2.min(b.2), a.3.min(b.3))
    };
    let meets = |r: &(u32, u32, u32, u32)| r.0 <= r.2 && r.1 <= r.3;
    let same_sheet = |a: Option<&str>, b: Option<&str>| match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => a.eq_ignore_ascii_case(b),
        _ => false,
    };
    let mut most = 1;
    for (first, (sheet_a, a)) in areas.iter().enumerate() {
        for (second, (sheet_b, b)) in areas.iter().enumerate().skip(first + 1) {
            if !same_sheet(*sheet_a, *sheet_b) || !meets(&overlap(a, b)) {
                continue;
            }
            most = most.max(2);
            let both = overlap(a, b);
            for (sheet_c, c) in areas.iter().skip(second + 1) {
                if same_sheet(*sheet_a, *sheet_c) && meets(&overlap(&both, c)) {
                    most = 3;
                }
            }
        }
    }
    most
}

/// `perfectxl/reference-to-excel-error`: a formula that reads a cell that shows an error, so that the error runs on
/// through it and hides what else is wrong. A risk. The cells that touch are one violation of the sheet. A reference
/// over several sheets and the cell of the formula itself are not looked at.
#[derive(Default)]
pub struct ReferenceToError {
    names: Vec<String>,
    errors: Vec<BTreeMap<u32, BTreeSet<u32>>>,
    cells: Vec<(usize, CellPos)>,
}

impl Rule for ReferenceToError {
    fn id(&self) -> RuleId {
        "perfectxl/reference-to-excel-error"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, _: &mut Vec<Violation>) {
        self.names = sheet_names(workbook);
        self.cells.clear();
        self.errors = workbook
            .sheets()
            .map(|view| {
                let mut rows: BTreeMap<u32, BTreeSet<u32>> = BTreeMap::new();
                for (pos, cell) in view.cells() {
                    if matches!(cell.value, ValueRef::Error(_)) {
                        rows.entry(pos.row).or_default().insert(pos.col);
                    }
                }
                rows
            })
            .collect();
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        let Some(tree) = formula.tree else { return };
        let mut reads_error = false;
        crate::formulas::walk(tree, &mut |node| {
            let Kind::Reference(reference) = &node.kind else {
                return;
            };
            let Some(sheet) = sheet_of(reference, formula.sheet, &self.names) else {
                return;
            };
            let (top, left, bottom, right) = rectangle(reference.area);
            reads_error |= self.errors[sheet]
                .range(top..=bottom)
                .any(|(row, columns)| {
                    columns.range(left..=right).any(|column| {
                        !(sheet == formula.sheet
                            && *row == formula.pos.row
                            && *column == formula.pos.col)
                    })
                });
        });
        if reads_error {
            self.cells.push((formula.sheet, formula.pos));
        }
    }

    fn finish(&mut self, _: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        report(found, self.id(), Severity::Risk, &self.cells, |place| {
            format!("Formulas that read a cell with an error in range: {place}")
        });
        self.cells.clear();
        self.errors.clear();
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, ErrorKind, Formula, Value};

    use super::*;
    use crate::Linter;

    fn cell(value: Value, formula: Option<&str>) -> Cell {
        Cell {
            value,
            formula: formula.map(|text| Formula::Text(text.to_owned())),
            stale: false,
        }
    }

    fn found(cells: &[(u32, u32, Cell)], rule: &str) -> Vec<(Severity, String)> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        for (row, col, content) in cells {
            sheet
                .set(
                    CellPos {
                        row: *row,
                        col: *col,
                    },
                    content,
                )
                .expect("cell");
        }
        sheet.finish();
        Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == rule)
            .map(|violation| (violation.severity, violation.message.clone()))
            .collect()
    }

    #[test]
    fn a_reference_that_names_its_own_sheet_is_an_observation() {
        let result = found(
            &[
                (0, 1, cell(Value::Number(0.0), Some("Data!A1+1"))),
                (1, 1, cell(Value::Number(0.0), Some("Other!A1+1"))),
                (2, 1, cell(Value::Number(0.0), Some("A1+1"))),
            ],
            "perfectxl/current-sheet-reference",
        );
        assert_eq!(
            result,
            [(
                Severity::Observation,
                "References that name their own sheet in range: B1".to_owned()
            )]
        );
    }

    #[test]
    fn overlapping_arguments_of_a_sum_are_a_double_count() {
        let result = found(
            &[
                (0, 5, cell(Value::Number(0.0), Some("SUM(A1:A9,A5)"))),
                (1, 5, cell(Value::Number(0.0), Some("SUM(A1:A9,A5,A4:A6)"))),
                (2, 5, cell(Value::Number(0.0), Some("SUM(A1:A4,A5:A9)"))),
                (3, 5, cell(Value::Number(0.0), Some("IF(A1>0,A1,0)"))),
            ],
            "perfectxl/double-count",
        );
        assert_eq!(
            result
                .iter()
                .map(|(severity, _)| *severity)
                .collect::<Vec<_>>(),
            [Severity::Risk, Severity::Weakness]
        );
    }

    #[test]
    fn a_formula_that_reads_an_error_is_a_risk_and_the_error_itself_is_not() {
        let result = found(
            &[
                (0, 0, cell(Value::Error(ErrorKind::DivZero), Some("1/0"))),
                (0, 1, cell(Value::Number(0.0), Some("A1+1"))),
                (1, 1, cell(Value::Number(0.0), Some("SUM(A1:A3)"))),
                (2, 1, cell(Value::Number(0.0), Some("A9+1"))),
            ],
            "perfectxl/reference-to-excel-error",
        );
        assert_eq!(
            result,
            [(
                Severity::Risk,
                "Formulas that read a cell with an error in range: B1:B2".to_owned()
            )]
        );
    }
}
