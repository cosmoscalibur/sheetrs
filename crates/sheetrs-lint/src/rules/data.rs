//! The rules about the values that the cells store: text that is a number, text that is too long and text
//! that has spaces at its ends. They read the value of the cell, whether it is a constant or the result of a
//! formula, except where a rule says it reads constants only.

use std::collections::{BTreeMap, BTreeSet};

use sheetrs_core::{CellPos, ConditionalEntry, ValueRef, Workbook};
use sheetrs_formula::ast::Kind;
use sheetrs_formula::{Context, Defined, TablePlace, expand_tables, parse_as_loaded, reads, visit};

use crate::formulas::{defined_names, dialect_of};
use crate::groups::{report, report_areas};
use crate::{Config, FormulaCell, Rule, RuleId, Scope, Severity, Violation};

/// `perfectxl/excel-error`: a cell whose value is an error (`#DIV/0!`, `#N/A`, `#REF!`). The result of a formula is a risk and an
/// error stored as a constant is a weakness. Reported as a box of touching cells. A conditional format with an
/// error written in the formula of a rule is a weakness too, over its areas.
pub struct ErrorValue;

impl Rule for ErrorValue {
    fn id(&self) -> RuleId {
        "perfectxl/excel-error"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let (mut results, mut literals) = (Vec::new(), Vec::new());
        for (sheet, view) in workbook.sheets().enumerate() {
            for (pos, cell) in view.cells() {
                if matches!(cell.value, ValueRef::Error(_)) {
                    if cell.formula.is_some() {
                        results.push((sheet, pos));
                    } else {
                        literals.push((sheet, pos));
                    }
                }
            }
        }
        report(found, self.id(), Severity::Risk, &results, |place| {
            format!("Error values in range: {place}")
        });
        report(found, self.id(), Severity::Weakness, &literals, |place| {
            format!("Error values typed in range: {place}")
        });
        report_areas(
            found,
            self.id(),
            Severity::Weakness,
            &formats_with_errors(workbook),
            |place| format!("Error values in conditional format rules of range: {place}"),
        );
    }
}

/// The areas of the conditional formats that have an error written in the formula of a rule.
fn formats_with_errors(workbook: &Workbook) -> Vec<(usize, (CellPos, CellPos))> {
    let dialect = dialect_of(workbook);
    let names: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let has_error = |formula: &str| {
        let mut found = false;
        // Every error is written with a `#` or as `Err:`, which spares parsing the other formulas.
        if (formula.contains('#') || formula.contains("Err:"))
            && let Ok(expression) = parse_as_loaded(formula, dialect, context)
        {
            visit(&expression, &mut |kind| {
                found |= matches!(kind, Kind::Error(_) | Kind::ReferenceError(_));
            });
        }
        found
    };
    let mut areas = Vec::new();
    for (sheet, view) in workbook.sheets().enumerate() {
        for format in view.conditional_formats() {
            let written = format.entries.iter().any(|entry| {
                matches!(entry, ConditionalEntry::Condition { first, second, .. }
                    if has_error(first) || has_error(second))
            });
            if written {
                areas.extend(format.areas.iter().map(|&area| (sheet, area)));
            }
        }
    }
    areas
}

/// `sheetrs/number-stored-as-text`: a constant cell whose text is a number once trimmed (`'123`, `007`): `SUM` ignores it and a lookup
/// against a number fails. Text that a formula returns is a result and not stored data, and a number in a cell
/// formatted as text is a number; neither is reported. Reported as a box of touching cells.
pub struct NumberAsText;

impl Rule for NumberAsText {
    fn id(&self) -> RuleId {
        "sheetrs/number-stored-as-text"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut cells = Vec::new();
        for (sheet, view) in workbook.sheets().enumerate() {
            for (pos, cell) in view.cells() {
                if let (ValueRef::Text(text), None) = (cell.value, cell.formula)
                    // `inf` and `nan` parse as numbers and are not numbers for the office.
                    && text.chars().any(|character| character.is_ascii_digit())
                    && text.trim().parse::<f64>().is_ok()
                {
                    cells.push((sheet, pos));
                }
            }
        }
        report(found, self.id(), Severity::Weakness, &cells, |place| {
            format!("Numeric data stored as text in range: {place}")
        });
    }
}

/// `sheetrs/long-text`: a text longer than `max_text_length` characters (not bytes), a constant or a result. Numbers, dates,
/// booleans and errors are not measured. Reported as a box of touching cells, which can hold cells that are
/// not long.
pub struct LongText;

impl Rule for LongText {
    fn id(&self) -> RuleId {
        "sheetrs/long-text"
    }

    fn check(&mut self, workbook: &Workbook, config: &Config, found: &mut Vec<Violation>) {
        let mut cells = Vec::new();
        for (sheet, view) in workbook.sheets().enumerate() {
            let limit = config.of(view.name()).max_text_length;
            for (pos, cell) in view.cells() {
                if let ValueRef::Text(text) = cell.value
                    && text.chars().count() > limit
                {
                    cells.push((sheet, pos));
                }
            }
        }
        report(found, self.id(), Severity::Weakness, &cells, |place| {
            format!("Long text cells in range: {place}")
        });
    }
}

/// `perfectxl/unnecessary-space`: a text that begins or ends with an ASCII white-space character (space, tab, line feed, form feed or
/// carriage return) or that holds two spaces in a row, a constant or a result. A text of white space only, the
/// empty text and the other Unicode spaces (`U+00A0`) are not reported. A risk when a formula reads the cell,
/// directly or through a name, and an observation otherwise.
#[derive(Default)]
pub struct UnnecessarySpace {
    /// The cells to report, in the order of the workbook.
    cells: Vec<(usize, CellPos)>,
    /// The rows of the cells that no formula has read yet, by sheet and column.
    unread: BTreeMap<(usize, u32), BTreeSet<u32>>,
    defined: Vec<Defined>,
    sheets: Vec<String>,
    /// Whether the workbook has tables.
    tables: bool,
}

impl Rule for UnnecessarySpace {
    fn id(&self) -> RuleId {
        "perfectxl/unnecessary-space"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, _: &mut Vec<Violation>) {
        for (sheet, view) in workbook.sheets().enumerate() {
            for (pos, cell) in view.cells() {
                let ValueRef::Text(text) = cell.value else {
                    continue;
                };
                let bytes = text.as_bytes();
                if !text.bytes().all(|byte| byte.is_ascii_whitespace())
                    && (bytes.first().is_some_and(u8::is_ascii_whitespace)
                        || bytes.last().is_some_and(u8::is_ascii_whitespace)
                        || text.contains("  "))
                {
                    self.cells.push((sheet, pos));
                    self.unread
                        .entry((sheet, pos.col))
                        .or_default()
                        .insert(pos.row);
                }
            }
        }
        if !self.cells.is_empty() {
            self.tables = workbook
                .sheets()
                .any(|view| !view.named_tables().is_empty());
            self.defined = defined_names(workbook)
                .into_iter()
                .filter_map(|mut name| {
                    name.expression =
                        expand_tables(workbook, name.expression, name.base, TablePlace::Base)?;
                    Some(name)
                })
                .collect();
            self.sheets = workbook
                .sheets()
                .map(|view| view.name().to_owned())
                .collect();
        }
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        let Some(tree) = formula.tree else {
            return;
        };
        if self.unread.is_empty() {
            return;
        }
        let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
        // A structured reference, or the name of a table standing alone, reads the cells of the
        // table; only a formula that may hold one is copied to write them out.
        let mut may_read_a_table = false;
        visit(tree, &mut |kind| {
            may_read_a_table |= matches!(kind, Kind::TableReference { .. })
                || self.tables && matches!(kind, Kind::Name { .. });
        });
        let expanded;
        let tree = if may_read_a_table {
            let Some(found) = expand_tables(
                formula.workbook,
                tree.clone(),
                formula.pos,
                TablePlace::Cell,
            ) else {
                return;
            };
            expanded = found;
            &expanded
        } else {
            tree
        };
        let read = reads(tree, &sheets, formula.sheet, formula.pos, &self.defined);
        for area in read.areas {
            for sheet in area.sheets.0..=area.sheets.1 {
                let columns = (sheet, area.columns.0)..=(sheet, area.columns.1);
                let mut emptied = Vec::new();
                for (column, rows) in self.unread.range_mut(columns) {
                    let hit: Vec<u32> = rows.range(area.rows.0..=area.rows.1).copied().collect();
                    for row in hit {
                        rows.remove(&row);
                    }
                    if rows.is_empty() {
                        emptied.push(*column);
                    }
                }
                for column in emptied {
                    self.unread.remove(&column);
                }
            }
        }
    }

    fn finish(&mut self, _: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let unread = std::mem::take(&mut self.unread);
        for (sheet, pos) in std::mem::take(&mut self.cells) {
            let is_unread = unread
                .get(&(sheet, pos.col))
                .is_some_and(|rows| rows.contains(&pos.row));
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Cell(sheet, pos),
                severity: if is_unread {
                    Severity::Observation
                } else {
                    Severity::Risk
                },
                message: "Cell contains unnecessary whitespace".to_owned(),
            });
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{
        Cell, CellPos, ConditionOperator, ConditionalFormat, Formula, NamedExpression, Table, Value,
    };

    use super::*;
    use crate::Linter;

    fn text_cell(text: &str, formula: bool) -> Cell {
        Cell {
            value: Value::Text(text.into()),
            formula: formula.then(|| Formula::Text("A1".to_owned())),
            stale: false,
        }
    }

    fn book(cells: &[(u32, u32, Cell)]) -> Workbook {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        for (row, col, cell) in cells {
            sheet
                .set(
                    CellPos {
                        row: *row,
                        col: *col,
                    },
                    cell,
                )
                .expect("cell");
        }
        sheet.finish();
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

    fn numbers_as_text() -> Vec<String> {
        let workbook = book(&[
            (0, 0, text_cell("007", false)),
            (1, 0, text_cell(" 12.5 ", false)),
            (2, 0, text_cell("1,5 kg", false)),
            (3, 0, text_cell("5", true)),
            (0, 3, text_cell("-3", false)),
            (4, 0, text_cell(" ", false)),
            (6, 0, text_cell("inf", false)),
            (7, 0, text_cell("NaN", false)),
        ]);
        messages(
            &workbook,
            Config::default(),
            "sheetrs/number-stored-as-text",
        )
    }

    #[test]
    fn text_that_is_a_number_is_reported_by_ranges() {
        assert_eq!(
            numbers_as_text(),
            [
                "Numeric data stored as text in range: A1:A2",
                "Numeric data stored as text in range: D1",
            ]
        );
    }

    #[test]
    fn a_text_longer_than_the_limit_counts_characters() {
        let config = Config {
            max_text_length: 3,
            ..Config::default()
        };
        let workbook = book(&[
            (0, 0, text_cell("ñññ", false)),
            (1, 0, text_cell("ññññ", false)),
            (2, 0, text_cell("abcde", true)),
        ]);
        assert_eq!(
            messages(&workbook, config, "sheetrs/long-text"),
            ["Long text cells in range: A2:A3"]
        );
    }

    #[test]
    fn spaces_at_the_ends_are_reported_by_cell() {
        let workbook = book(&[
            (0, 0, text_cell("North ", false)),
            (1, 0, text_cell("\tNorth", false)),
            (2, 0, text_cell("North  South", false)),
            (3, 0, text_cell("", false)),
            (4, 0, text_cell("   ", false)),
            (5, 0, text_cell("\u{a0}North", false)),
        ]);
        let found: Vec<_> = Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == "perfectxl/unnecessary-space")
            .map(|violation| violation.scope)
            .collect();
        assert_eq!(
            found,
            [
                Scope::Cell(0, CellPos { row: 0, col: 0 }),
                Scope::Cell(0, CellPos { row: 1, col: 0 }),
                Scope::Cell(0, CellPos { row: 2, col: 0 }),
            ]
        );
    }

    #[test]
    fn an_error_value_is_reported_whether_constant_or_result() {
        use sheetrs_core::ErrorKind;
        let error = |formula: bool| Cell {
            value: Value::Error(ErrorKind::DivZero),
            formula: formula.then(|| Formula::Text("1/0".to_owned())),
            stale: false,
        };
        let workbook = book(&[
            (0, 0, error(false)),
            (1, 0, error(true)),
            (5, 5, text_cell("#DIV/0!", false)),
        ]);
        assert_eq!(
            messages(&workbook, Config::default(), "perfectxl/excel-error"),
            [
                "Error values in range: A2",
                "Error values typed in range: A1"
            ]
        );
    }

    #[test]
    fn a_space_in_a_cell_that_a_formula_reads_is_a_risk() {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        for row in 0..2 {
            sheet
                .set(CellPos { row, col: 0 }, &text_cell(" x", false))
                .expect("cell");
        }
        let reading = Cell {
            value: Value::Number(1.0),
            formula: Some(Formula::Text("LEN(rate)".to_owned())),
            stale: false,
        };
        sheet
            .set(CellPos { row: 0, col: 1 }, &reading)
            .expect("cell");
        sheet.finish();
        workbook.define_name(NamedExpression {
            name: "rate".to_owned(),
            scope: None,
            expression: "S1!$A$2".to_owned(),
            hidden: false,
            base: CellPos { row: 0, col: 0 },
            base_sheet: 0,
        });
        let severities: Vec<_> = Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == "perfectxl/unnecessary-space")
            .map(|violation| violation.severity)
            .collect();
        assert_eq!(severities, [Severity::Observation, Severity::Risk]);
    }

    #[test]
    fn a_space_in_a_cell_read_through_a_structured_reference_is_a_risk() {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        for (row, text) in [(0, "h"), (1, " x")] {
            sheet
                .set(CellPos { row, col: 0 }, &text_cell(text, false))
                .expect("cell");
        }
        let reading = Cell {
            value: Value::Number(1.0),
            formula: Some(Formula::Text("COUNTA(T[h])".to_owned())),
            stale: false,
        };
        sheet
            .set(CellPos { row: 0, col: 2 }, &reading)
            .expect("cell");
        sheet.add_table(Table {
            name: "T".to_owned(),
            area: (CellPos { row: 0, col: 0 }, CellPos { row: 1, col: 0 }),
            header: true,
            totals: false,
            columns: vec!["h".to_owned()],
        });
        sheet.finish();
        let severities: Vec<_> = Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == "perfectxl/unnecessary-space")
            .map(|violation| violation.severity)
            .collect();
        assert_eq!(severities, [Severity::Risk]);
    }

    #[test]
    fn an_error_written_in_a_conditional_format_rule_is_a_weakness() {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        let area = (CellPos { row: 0, col: 0 }, CellPos { row: 1, col: 0 });
        for (first, second) in [("A1>#REF!", ""), ("\"#N/A\"", "")] {
            sheet.add_conditional_format(ConditionalFormat {
                areas: vec![area],
                entries: vec![ConditionalEntry::Condition {
                    operator: ConditionOperator::Expression,
                    first: first.to_owned(),
                    second: second.to_owned(),
                    style: None,
                }],
            });
        }
        sheet.finish();
        let found: Vec<_> = Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == "perfectxl/excel-error")
            .map(|violation| (violation.severity, violation.scope))
            .collect();
        assert_eq!(
            found,
            [(Severity::Weakness, Scope::Range(0, area.0, area.1))]
        );
    }
}
