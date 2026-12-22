//! The values that break the data validation of their cell, judged as the office judges them when it marks
//! invalid data.

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::rc::Rc;

use sheetrs_core::{CellPos, FormulaGrammar, Value, ValueRef, Workbook, uppercase_name};
use sheetrs_core::{Validation, ValidationKind, ValidationOperator};
use sheetrs_formula::ast::{Expr, Kind};
use sheetrs_formula::{
    Context, Defined, Dialect, Site, approx_equal, compile, edit_text, find_name, parse,
    parse_name, reads, resolve, shift, visit,
};

use crate::groups::report;
use crate::{Config, Rule, RuleId, Severity, Violation};

/// `perfectxl/data-validation-rule-not-followed`: a cell whose value, a constant or the cached result of a
/// formula, breaks the validation of its cell. Empty cells are not reported. A validation whose formulas
/// cannot be read, or read the moment of the calculation, is left out. Reported as a box of touching cells.
pub struct InvalidData;

impl Rule for InvalidData {
    fn id(&self) -> RuleId {
        "perfectxl/data-validation-rule-not-followed"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let reader = Reader::of(workbook);
        let mut broken = Vec::new();
        for (sheet, view) in workbook.sheets().enumerate() {
            for validation in view.validations() {
                let Some(rule) = Criteria::of(&reader, validation, sheet) else {
                    continue;
                };
                for (first, last) in &validation.areas {
                    for (pos, cell) in view.cells_in(*first, *last) {
                        if !matches!(cell.value, ValueRef::Empty)
                            && rule.accepts(&reader, pos, &cell.value) == Some(false)
                        {
                            broken.push((sheet, pos));
                        }
                    }
                }
            }
        }
        broken.sort_unstable();
        broken.dedup();
        report(found, self.id(), Severity::Risk, &broken, |place| {
            format!("Values that break their data validation in range: {place}")
        });
    }
}

/// What the formulas of the validations of a workbook are read with.
struct Reader<'a> {
    workbook: &'a Workbook,
    dialect: Dialect,
    names: Vec<&'a str>,
    sheets: Vec<&'a str>,
    defined: Vec<Defined>,
    /// The place and the scope of each name of the workbook, as [`find_name`] takes them.
    scopes: Vec<(&'a str, Option<usize>)>,
    /// The values of the areas that lists take their items from, by sheet, rows and columns.
    lists: RefCell<HashMap<Span, Rc<Listed>>>,
}

/// The sheet, the first and last row and the first and last column of an area.
type Span = (usize, (u32, u32), (u32, u32));

/// The values that a list takes from cells.
#[derive(Default)]
struct Listed {
    /// In increasing order.
    numbers: Vec<f64>,
    /// Uppercased, as names are compared.
    texts: HashSet<String>,
}

impl Listed {
    fn holds_number(&self, number: f64) -> bool {
        let at = self.numbers.partition_point(|listed| *listed < number);
        self.numbers[at.saturating_sub(1)..]
            .iter()
            .take(2)
            .any(|listed| approx_equal(number, *listed))
    }
}

impl<'a> Reader<'a> {
    fn of(workbook: &'a Workbook) -> Self {
        let mut reader = Self {
            workbook,
            dialect: match workbook.formula_grammar() {
                FormulaGrammar::OpenFormula => Dialect::OpenFormula,
                FormulaGrammar::Ooxml | FormulaGrammar::Native => Dialect::Ooxml,
            },
            names: workbook
                .names()
                .iter()
                .map(|name| name.name.as_str())
                .collect(),
            sheets: workbook.sheets().map(|view| view.name()).collect(),
            defined: Vec::new(),
            scopes: workbook
                .names()
                .iter()
                .map(|name| (name.name.as_str(), name.scope))
                .collect(),
            lists: RefCell::default(),
        };
        reader.defined = workbook
            .names()
            .iter()
            .filter_map(|name| {
                Some(Defined {
                    name: name.name.clone(),
                    scope: name.scope,
                    base: name.base,
                    expression: reader.parse_name(&name.expression)?,
                })
            })
            .collect();
        reader
    }

    fn context(&self) -> Context<'_> {
        Context {
            names: &self.names,
            sheets: Some(&self.sheets),
        }
    }

    fn parse(&self, text: &str) -> Option<Expr> {
        parse(text, self.dialect, self.context()).ok()
    }

    fn parse_name(&self, text: &str) -> Option<Expr> {
        parse_name(text, self.dialect, self.context()).ok()
    }

    /// The values of the cells that the reference `expression` reads from the sheet at `sheet`,
    /// which are kept for the next cell when `kept` is set.
    fn listed(&self, expression: &Expr, sheet: usize, kept: bool) -> Option<Rc<Listed>> {
        let Kind::Reference(reference) = &expression.kind else {
            return None;
        };
        let cells = resolve(reference, &self.sheets, sheet)?;
        let span = (cells.sheets.0, cells.rows, cells.columns);
        if let Some(listed) = self.lists.borrow().get(&span) {
            return Some(Rc::clone(listed));
        }
        let view = self.workbook.sheets().nth(cells.sheets.0)?;
        let first = CellPos {
            row: cells.rows.0,
            col: cells.columns.0,
        };
        let last = CellPos {
            row: cells.rows.1,
            col: cells.columns.1,
        };
        let mut listed = Listed::default();
        for (_, cell) in view.cells_in(first, last) {
            match cell.value {
                ValueRef::Number(number) => listed.numbers.push(number),
                ValueRef::Bool(truth) => listed.numbers.push(f64::from(u8::from(truth))),
                ValueRef::Text(text) => {
                    listed.texts.insert(uppercase_name(text));
                }
                ValueRef::Empty | ValueRef::Error(_) => {}
            }
        }
        listed.numbers.sort_unstable_by(f64::total_cmp);
        let listed = Rc::new(listed);
        if kept {
            self.lists.borrow_mut().insert(span, Rc::clone(&listed));
        }
        Some(listed)
    }
}

/// Whether `expression` is a reference that reads the same cells from any cell, or no reference.
fn stays(expression: &Expr) -> bool {
    !matches!(&expression.kind, Kind::Reference(reference) if !reference.area.is_absolute())
}

/// A formula of a validation.
struct Limit {
    expression: Expr,
    /// Whether it gives every cell the same value: it holds no reference, name or call.
    constant: bool,
}

/// The formulas of a validation, read once, and the cell that their relative references count from.
struct Criteria<'a> {
    validation: &'a Validation,
    sheet: usize,
    base: CellPos,
    first: Option<Limit>,
    second: Option<Limit>,
}

impl<'a> Criteria<'a> {
    /// `None` when the validation accepts any value or cannot be judged.
    fn of(reader: &Reader<'_>, validation: &'a Validation, sheet: usize) -> Option<Self> {
        if validation.kind == ValidationKind::Any {
            return None;
        }
        let base = CellPos {
            row: validation.areas.iter().map(|(first, _)| first.row).min()?,
            col: validation.areas.iter().map(|(first, _)| first.col).min()?,
        };
        let read = |text: &str| -> Option<Option<Limit>> {
            if text.is_empty() {
                return Some(None);
            }
            let expression = reader.parse(text)?;
            // The result of one that is volatile depends on when it is asked.
            if reads(&expression, &reader.sheets, sheet, base, &reader.defined).volatile {
                return None;
            }
            let mut constant = true;
            visit(&expression, &mut |kind| {
                constant &= !matches!(
                    kind,
                    Kind::Reference(_)
                        | Kind::Name { .. }
                        | Kind::TableReference { .. }
                        | Kind::Call { .. }
                );
            });
            Some(Some(Limit {
                expression,
                constant,
            }))
        };
        Some(Self {
            validation,
            sheet,
            base,
            first: read(&validation.first)?,
            second: read(&validation.second)?,
        })
    }

    /// `expression`, written for the first cell of the validation, as the cell at `pos` reads it.
    fn moved(&self, expression: &Expr, pos: CellPos) -> Expr {
        shift(
            expression,
            i64::from(pos.row) - i64::from(self.base.row),
            i64::from(pos.col) - i64::from(self.base.col),
        )
    }

    /// The value of `limit` for the cell at `pos`.
    fn value(&self, reader: &Reader<'_>, limit: &Limit, pos: CellPos) -> Value {
        let site = Site {
            workbook: reader.workbook,
            sheet: self.sheet,
            cell: pos,
            now: 0.0,
            resolver: None,
        };
        let moved;
        let expression = if limit.constant {
            &limit.expression
        } else {
            moved = self.moved(&limit.expression, pos);
            &moved
        };
        compile(expression, &reader.sheets, self.sheet).evaluate(&site)
    }

    /// Whether the value of the cell at `pos` meets the validation; `None` when it cannot be told.
    fn accepts(&self, reader: &Reader<'_>, pos: CellPos, value: &ValueRef<'_>) -> Option<bool> {
        // A text that is empty is a blank when it is typed, and a text when a formula gives it.
        let typed_blank = matches!(*value, ValueRef::Text(""))
            && reader
                .workbook
                .sheets()
                .nth(self.sheet)?
                .get(pos)?
                .formula
                .is_none();
        if typed_blank {
            return Some(self.validation.allow_blank);
        }
        let measured = match self.validation.kind {
            ValidationKind::Any => return Some(true),
            ValidationKind::Custom => {
                let result = self.value(reader, self.first.as_ref()?, pos);
                return Some(match result {
                    Value::Number(number) => number != 0.0,
                    Value::Bool(truth) => truth,
                    Value::Empty | Value::EmptyResult | Value::Text(_) | Value::Error(_) => false,
                });
            }
            ValidationKind::List => return self.is_listed(reader, pos, value),
            ValidationKind::TextLength => length(value, reader.workbook),
            ValidationKind::Whole
            | ValidationKind::Decimal
            | ValidationKind::Date
            | ValidationKind::Time => {
                let number = match *value {
                    ValueRef::Number(number) => number,
                    ValueRef::Bool(truth) => f64::from(u8::from(truth)),
                    // An error counts as zero.
                    ValueRef::Error(_) => 0.0,
                    ValueRef::Empty | ValueRef::Text(_) => return Some(false),
                };
                if self.validation.kind == ValidationKind::Whole && number.fract() != 0.0 {
                    return Some(false);
                }
                number
            }
        };
        let limit = |expression: &Option<Limit>| -> Option<f64> {
            match self.value(reader, expression.as_ref()?, pos) {
                Value::Number(number) => Some(number),
                Value::Bool(truth) => Some(f64::from(u8::from(truth))),
                Value::Empty | Value::EmptyResult => Some(0.0),
                Value::Text(_) | Value::Error(_) => None,
            }
        };
        let first = limit(&self.first)?;
        Some(match self.validation.operator {
            ValidationOperator::Equal => approx_equal(measured, first),
            ValidationOperator::NotEqual => !approx_equal(measured, first),
            ValidationOperator::Less => measured < first,
            ValidationOperator::LessEqual => measured <= first,
            ValidationOperator::Greater => measured > first,
            ValidationOperator::GreaterEqual => measured >= first,
            ValidationOperator::Between | ValidationOperator::NotBetween => {
                let second = limit(&self.second)?;
                let inside = measured >= first.min(second) && measured <= first.max(second);
                inside == (self.validation.operator == ValidationOperator::Between)
            }
        })
    }

    /// Whether the value is one of the items of the list, literal or of a range.
    fn is_listed(&self, reader: &Reader<'_>, pos: CellPos, value: &ValueRef<'_>) -> Option<bool> {
        let number = match *value {
            ValueRef::Number(number) => Some(number),
            ValueRef::Bool(truth) => Some(f64::from(u8::from(truth))),
            ValueRef::Empty | ValueRef::Text(_) | ValueRef::Error(_) => None,
        };
        let text = match *value {
            ValueRef::Text(text) => Some(text),
            _ => None,
        };
        if !self.validation.items.is_empty() {
            return Some(self.validation.items.iter().any(|item| {
                let item = item.trim_start();
                match item.parse::<f64>() {
                    Ok(listed) => number.is_some_and(|number| approx_equal(number, listed)),
                    Err(_) => text.is_some_and(|text| uppercase_name(text) == uppercase_name(item)),
                }
            }));
        }
        let source = &self.first.as_ref()?.expression;
        let mut fixed = stays(source);
        let mut expression = self.moved(source, pos);
        if let Kind::Name { text: name, .. } = &expression.kind {
            let found = find_name(name, self.sheet, &reader.scopes)?;
            let defined = reader.workbook.names().get(found)?;
            let named = reader.parse_name(&defined.expression)?;
            fixed = stays(&named);
            expression = shift(
                &named,
                i64::from(pos.row) - i64::from(defined.base.row),
                i64::from(pos.col) - i64::from(defined.base.col),
            );
        }
        // A source that moves with the cell is another area for each one.
        let listed = reader.listed(&expression, self.sheet, fixed)?;
        Some(
            number.is_some_and(|number| listed.holds_number(number))
                || text.is_some_and(|text| listed.texts.contains(&uppercase_name(text))),
        )
    }
}

/// The characters of the value as the office writes it in a cell without a format.
fn length(value: &ValueRef<'_>, workbook: &Workbook) -> f64 {
    let characters = match value {
        ValueRef::Bool(_) => 1,
        ValueRef::Error(error) => error.as_text().len(),
        _ => edit_text("General", value, workbook.locale()).map_or(0, |text| text.chars().count()),
    };
    u32::try_from(characters).map_or(f64::INFINITY, f64::from)
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{AlertStyle, Cell, ErrorAlert, InputMessage, ListDisplay, Value};

    use super::*;
    use crate::Linter;

    const RULE: &str = "perfectxl/data-validation-rule-not-followed";

    fn at(row: u32, col: u32) -> CellPos {
        CellPos { row, col }
    }

    /// A validation of the first ten cells of column `A`, whose second limit is 10.
    fn validation(
        kind: ValidationKind,
        operator: ValidationOperator,
        first: &str,
        items: &[&str],
    ) -> Validation {
        Validation {
            areas: vec![(at(0, 0), at(9, 0))],
            kind,
            operator,
            first: first.to_owned(),
            second: "10".to_owned(),
            items: items.iter().map(|item| (*item).to_owned()).collect(),
            allow_blank: true,
            show_list: ListDisplay::Unsorted,
            error: ErrorAlert {
                shown: true,
                style: AlertStyle::Stop,
                title: String::new(),
                message: String::new(),
            },
            input: InputMessage {
                shown: false,
                title: String::new(),
                message: String::new(),
            },
        }
    }

    /// What the rule says of the values of column `A`, from the top, under a validation of them.
    /// Column `B` holds `7`, `a` and `b`, for the limits and lists that read cells.
    fn said(
        kind: ValidationKind,
        operator: ValidationOperator,
        first: &str,
        items: &[&str],
        values: &[Value],
    ) -> Vec<String> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        let constant = |value: Value| Cell {
            value,
            formula: None,
            stale: false,
        };
        for (row, value) in (0..).zip(values) {
            sheet
                .set(at(row, 0), &constant(value.clone()))
                .expect("cell");
        }
        for (row, value) in (0..).zip([
            Value::Number(7.0),
            Value::Text("a".into()),
            Value::Text("b".into()),
        ]) {
            sheet.set(at(row, 1), &constant(value)).expect("cell");
        }
        sheet.add_validation(validation(kind, operator, first, items));
        sheet.finish();
        Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == RULE)
            .map(|violation| violation.message.clone())
            .collect()
    }

    fn range(place: &str) -> Vec<String> {
        vec![format!(
            "Values that break their data validation in range: {place}"
        )]
    }

    #[test]
    fn a_whole_number_is_between_its_limits_without_a_fraction() {
        let values = [
            Value::Number(5.0),
            Value::Bool(true),
            Value::Number(2.5),
            Value::Text("5".into()),
        ];
        let found = said(
            ValidationKind::Whole,
            ValidationOperator::Between,
            "1",
            &[],
            &values,
        );
        assert_eq!(found, range("A3:A4"));
    }

    #[test]
    fn an_error_compares_as_zero() {
        let values = [Value::Error(sheetrs_core::ErrorKind::Na)];
        let below = said(
            ValidationKind::Decimal,
            ValidationOperator::Less,
            "10",
            &[],
            &values,
        );
        assert_eq!(below, Vec::<String>::new());
    }

    #[test]
    fn a_limit_reads_the_cell_that_moves_with_the_cell_judged() {
        let values = [Value::Number(7.0), Value::Number(7.0)];
        let found = said(
            ValidationKind::Decimal,
            ValidationOperator::Equal,
            "$B$1+ROW(B1)-1",
            &[],
            &values,
        );
        assert_eq!(found, range("A2"));
    }

    #[test]
    fn a_literal_list_reads_text_without_case_and_numbers_as_numbers() {
        let values = [
            Value::Text("A".into()),
            Value::Number(5.0),
            Value::Text("5".into()),
        ];
        let found = said(
            ValidationKind::List,
            ValidationOperator::Between,
            "",
            &["a", " 5"],
            &values,
        );
        assert_eq!(found, range("A3"));
    }

    #[test]
    fn a_list_of_a_range_takes_the_values_of_its_cells() {
        let values = [
            Value::Number(7.0),
            Value::Text("B".into()),
            Value::Text("c".into()),
        ];
        let found = said(
            ValidationKind::List,
            ValidationOperator::Between,
            "$B$1:$B$3",
            &[],
            &values,
        );
        assert_eq!(found, range("A3"));
    }

    #[test]
    fn the_length_of_a_number_is_that_of_its_general_form() {
        let found = said(
            ValidationKind::TextLength,
            ValidationOperator::LessEqual,
            "3",
            &[],
            &[Value::Number(0.1 + 0.2), Value::Number(0.125)],
        );
        // The first is written `0.3`.
        assert_eq!(found, range("A2"));
    }

    #[test]
    fn a_limit_that_reads_the_moment_through_a_name_is_not_judged() {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        sheet
            .set(
                at(0, 0),
                &Cell {
                    value: Value::Number(46_000.0),
                    formula: None,
                    stale: false,
                },
            )
            .expect("cell");
        sheet.add_validation(validation(
            ValidationKind::Date,
            ValidationOperator::LessEqual,
            "today_",
            &[],
        ));
        sheet.finish();
        workbook.define_name(sheetrs_core::NamedExpression {
            name: "today_".to_owned(),
            scope: None,
            expression: "TODAY()".to_owned(),
            base: at(0, 0),
            hidden: false,
        });
        let linter = Linter::default().lint(&workbook);
        assert!(!linter.violations().iter().any(|v| v.rule == RULE));
    }
}
