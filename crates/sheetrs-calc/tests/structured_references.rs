//! A recalculation gives, to the structured references of a table, what the oracle calculated:
//! `tables_observations.tsv`, whose sheet is the one `observe_tables.py` builds.

use std::error::Error as StdError;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, FormulaGrammar, Table, Value, ValueRef, Workbook};

type TestResult = Result<(), Box<dyn StdError>>;

const OPTIONS: Options = Options {
    now: Clock::Fixed(46_000.5),
    all: false,
};

const OBSERVED: &str = include_str!("../../sheetrs-testkit/data/tables_observations.tsv");

fn formulas() -> impl Iterator<Item = (&'static str, &'static str)> {
    OBSERVED
        .lines()
        .filter(|line| !line.starts_with("database ranges"))
        .filter_map(|line| {
            let mut fields = line.split('\t');
            Some((fields.next()?, fields.next()?))
        })
}

/// The table `Table1` over `A1:B4` and, in column `D`, a formula for each observation.
fn workbook() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    let constant = |value| Cell {
        value,
        formula: None,
        stale: false,
    };
    let number = |value| constant(Value::Number(value));
    let text = |value: &str| constant(Value::Text(value.into()));
    for (row, (first, second)) in (0..).zip([
        (text("Col"), text("Col2")),
        (number(1.0), number(10.0)),
        (number(2.0), number(20.0)),
        (number(3.0), number(30.0)),
    ]) {
        sheet.set(CellPos { row, col: 0 }, &first)?;
        sheet.set(CellPos { row, col: 1 }, &second)?;
    }
    for (row, (formula, _)) in (0..).zip(formulas()) {
        sheet.set(
            CellPos { row, col: 3 },
            &Cell {
                value: Value::Empty,
                formula: Some(Formula::Text(formula.into())),
                stale: true,
            },
        )?;
    }
    sheet.add_table(Table {
        name: "Table1".to_owned(),
        area: (CellPos { row: 0, col: 0 }, CellPos { row: 3, col: 1 }),
        header: true,
        totals: false,
        columns: vec!["Col".to_owned(), "Col2".to_owned()],
    });
    sheet.finish();
    workbook.set_formula_grammar(FormulaGrammar::Ooxml);
    Ok(workbook)
}

#[test]
fn structured_references_calculate_as_in_the_oracle() -> TestResult {
    let mut workbook = workbook()?;
    recalculate(&mut workbook, OPTIONS)?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let differences: Vec<String> = (0..)
        .zip(formulas())
        .filter_map(|(row, (formula, observed))| {
            let shown = match sheet.get(CellPos { row, col: 3 })?.value {
                ValueRef::Number(number) => number.to_string(),
                ValueRef::Text(text) => text.to_owned(),
                ValueRef::Error(kind) => kind.as_text().to_owned(),
                ValueRef::Bool(flag) => flag.to_string(),
                ValueRef::Empty => String::new(),
            };
            (shown != observed).then(|| format!("{formula}: {shown}, observed {observed}"))
        })
        .collect();
    assert_eq!(differences, Vec::<String>::new());
    Ok(())
}

/// The office accepts the text of the header cell of a column, whatever name the table was read
/// with.
#[test]
fn a_column_is_found_by_the_text_of_its_header_cell() -> TestResult {
    let mut workbook = workbook()?;
    workbook.set_result(0, CellPos { row: 0, col: 0 }, &Value::Text("Nuevo".into()))?;
    workbook.set_result(0, CellPos { row: 0, col: 1 }, &Value::Text("Col".into()))?;
    recalculate(&mut workbook, OPTIONS)?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let sum = sheet.get(CellPos { row: 0, col: 3 }).ok_or("no formula")?;
    // `SUM(Table1[Col])` now reads the second column, whose header says `Col`.
    assert_eq!(sum.value, ValueRef::Number(60.0));
    Ok(())
}
