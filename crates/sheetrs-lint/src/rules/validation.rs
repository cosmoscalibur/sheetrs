//! The values that break the data validation of their cell, judged as the office judges them when it marks
//! invalid data.

use sheetrs_core::{CellPos, FormulaGrammar, Value, ValueRef, Workbook, is_same_name};
use sheetrs_core::{Validation, ValidationKind, ValidationOperator};
use sheetrs_formula::ast::{Expr, Kind};
use sheetrs_formula::{Context, Dialect, Site, approx_equal, evaluate, parse, resolve, shift};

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
                            && rule.accepts(&reader, pos, cell.value) == Some(false)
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
}

impl<'a> Reader<'a> {
    fn of(workbook: &'a Workbook) -> Self {
        Self {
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
        }
    }

    fn parse(&self, text: &str) -> Option<Expr> {
        let context = Context {
            names: &self.names,
            sheets: Some(&self.sheets),
        };
        parse(text, self.dialect, context).ok()
    }
}

/// The formulas of a validation, read once, and the cell that their relative references count from.
struct Criteria<'a> {
    validation: &'a Validation,
    sheet: usize,
    base: CellPos,
    first: Option<Expr>,
    second: Option<Expr>,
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
        let read = |text: &str| -> Option<Option<Expr>> {
            if text.is_empty() {
                return Some(None);
            }
            // The result of one of these depends on when it is asked.
            let upper = text.to_ascii_uppercase();
            if ["TODAY(", "NOW(", "RAND(", "RANDBETWEEN("]
                .iter()
                .any(|call| upper.contains(call))
            {
                return None;
            }
            reader.parse(text).map(Some)
        };
        Some(Self {
            validation,
            sheet,
            base,
            first: read(&validation.first)?,
            second: read(&validation.second)?,
        })
    }

    /// The value of `expression` for the cell at `pos`.
    fn value(&self, reader: &Reader<'_>, expression: &Expr, pos: CellPos) -> Value {
        let moved = shift(
            expression,
            i64::from(pos.row) - i64::from(self.base.row),
            i64::from(pos.col) - i64::from(self.base.col),
        );
        let site = Site {
            workbook: reader.workbook,
            sheet: self.sheet,
            cell: pos,
            now: 0.0,
            resolver: None,
        };
        evaluate(&moved, &site)
    }

    /// Whether the value of the cell at `pos` meets the validation; `None` when it cannot be told.
    fn accepts(&self, reader: &Reader<'_>, pos: CellPos, value: ValueRef<'_>) -> Option<bool> {
        // A text that is empty is a blank when it is typed, and a text when a formula gives it.
        let typed_blank = matches!(value, ValueRef::Text(""))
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
            ValidationKind::List => return self.is_listed(reader, pos, &value),
            ValidationKind::TextLength => length(value),
            ValidationKind::Whole
            | ValidationKind::Decimal
            | ValidationKind::Date
            | ValidationKind::Time => {
                let number = match value {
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
        let limit = |expression: &Option<Expr>| -> Option<f64> {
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
                    Err(_) => text.is_some_and(|text| is_same_name(text, item)),
                }
            }));
        }
        let mut expression = shift(
            self.first.as_ref()?,
            i64::from(pos.row) - i64::from(self.base.row),
            i64::from(pos.col) - i64::from(self.base.col),
        );
        if let Kind::Name { text: name, .. } = &expression.kind {
            let defined = reader
                .workbook
                .names()
                .iter()
                .find(|defined| is_same_name(&defined.name, name))?;
            expression = reader.parse(&defined.expression)?;
        }
        let Kind::Reference(reference) = &expression.kind else {
            return None;
        };
        let cells = resolve(reference, &reader.sheets, self.sheet)?;
        let view = reader.workbook.sheets().nth(cells.sheets.0)?;
        let first = CellPos {
            row: cells.rows.0,
            col: cells.columns.0,
        };
        let last = CellPos {
            row: cells.rows.1,
            col: cells.columns.1,
        };
        Some(
            view.cells_in(first, last)
                .any(|(_, listed)| match listed.value {
                    ValueRef::Number(listed) => {
                        number.is_some_and(|number| approx_equal(number, listed))
                    }
                    ValueRef::Bool(listed) => number
                        .is_some_and(|number| approx_equal(number, f64::from(u8::from(listed)))),
                    ValueRef::Text(listed) => text.is_some_and(|text| is_same_name(text, listed)),
                    ValueRef::Empty | ValueRef::Error(_) => false,
                }),
        )
    }
}

/// The characters of the value as the office writes it in a cell without a format.
fn length(value: ValueRef<'_>) -> f64 {
    let characters = match value {
        ValueRef::Text(text) => text.chars().count(),
        ValueRef::Number(number) => number.to_string().len(),
        ValueRef::Bool(_) => 1,
        ValueRef::Error(error) => error.as_text().len(),
        ValueRef::Empty => 0,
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
        sheet.add_validation(Validation {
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
        });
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
}
