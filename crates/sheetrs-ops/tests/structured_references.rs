//! A structured reference keeps its text when lines are deleted, and its formula is flagged to be
//! calculated again.

use std::error::Error as StdError;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Table, Value, ValueRef, Workbook};
use sheetrs_ops::{Operation, apply};

#[test]
fn a_deletion_in_a_table_marks_the_formulas_that_read_it_in_another_sheet()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut data = workbook.sheet_builder("Data");
    data.add_table(Table {
        name: "Table1".to_owned(),
        area: (CellPos { row: 0, col: 0 }, CellPos { row: 3, col: 0 }),
        header: true,
        totals: false,
        columns: vec!["Col".to_owned()],
    });
    data.finish();
    let mut report = workbook.sheet_builder("Report");
    report.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(6.0),
            formula: Some(Formula::Text("SUM(Table1[Col])".to_owned())),
            stale: false,
        },
    )?;
    report.finish();
    apply(&mut workbook, &Operation::delete_rows("Data", 1, 1))?;
    let report = workbook.sheet("Report").ok_or("no sheet")?;
    let cell = report.get(CellPos { row: 0, col: 0 }).ok_or("no cell")?;
    assert!(cell.stale);
    let data = workbook.sheet("Data").ok_or("no sheet")?;
    let table = data.named_tables().first().ok_or("no table")?;
    assert_eq!(table.area.1, CellPos { row: 2, col: 0 });
    Ok(())
}

const OBSERVED: &str = include_str!("../../sheetrs-testkit/data/tables_observations.tsv");

/// A workbook with the table of `observe_tables.py`, without its header texts, and the formula
/// `formula` outside it.
fn workbook(formula: &str) -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    let constant = |value| Cell {
        value: Value::Number(value),
        formula: None,
        stale: false,
    };
    for (row, (first, second)) in (1..).zip([(1.0, 10.0), (2.0, 20.0), (3.0, 30.0)]) {
        sheet.set(CellPos { row, col: 0 }, &constant(first))?;
        sheet.set(CellPos { row, col: 1 }, &constant(second))?;
    }
    sheet.set(
        CellPos { row: 9, col: 7 },
        &Cell {
            value: Value::Empty,
            formula: Some(Formula::Text(formula.to_owned())),
            stale: true,
        },
    )?;
    sheet.add_table(Table {
        name: "Table1".to_owned(),
        area: (CellPos { row: 0, col: 0 }, CellPos { row: 3, col: 1 }),
        header: true,
        totals: false,
        columns: vec!["Col".to_owned(), "Col2".to_owned()],
    });
    sheet.finish();
    Ok(workbook)
}

/// What the formulas give after `operation`, against what the oracle showed after the same edit
/// `edit`. The header cells of the workbook are empty, so the sums of every cell are the same.
fn check(edit: &str, operation: &Operation) -> Result<(), Box<dyn StdError>> {
    let prefix = format!("after:{edit}\t");
    let rows = OBSERVED
        .lines()
        .filter_map(|line| line.strip_prefix(prefix.as_str())?.split_once('\t'));
    let mut asked = 0;
    for (formula, observed) in rows {
        let mut workbook = workbook(formula)?;
        apply(&mut workbook, operation)?;
        recalculate(
            &mut workbook,
            Options {
                now: Clock::Fixed(46_000.5),
                all: true,
            },
        )?;
        let sheet = workbook.sheet("S1").ok_or("no sheet")?;
        let (_, cell) = sheet
            .cells_by_column()
            .find(|(_, cell)| cell.formula.is_some())
            .ok_or("no formula")?;
        let shown = match cell.value {
            ValueRef::Number(number) => number.to_string(),
            ValueRef::Error(kind) => kind.as_text().to_owned(),
            other => format!("{other:?}"),
        };
        assert_eq!(shown, observed, "{formula} after {edit}");
        asked += 1;
    }
    assert!(asked > 0, "{edit} was not observed");
    Ok(())
}

#[test]
fn a_table_without_data_rows_reads_as_in_the_oracle() -> Result<(), Box<dyn StdError>> {
    check("data rows deleted", &Operation::delete_rows("S1", 1, 3))
}

#[test]
fn a_column_inserted_in_a_table_is_named_as_in_the_oracle() -> Result<(), Box<dyn StdError>> {
    check("column inserted", &Operation::add_columns("S1", 1, 1))
}

#[test]
fn a_table_whose_totals_row_is_deleted_has_none() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.add_table(Table {
        name: "Table1".to_owned(),
        area: (CellPos { row: 0, col: 0 }, CellPos { row: 3, col: 0 }),
        header: true,
        totals: true,
        columns: vec!["Col".to_owned()],
    });
    sheet.finish();
    apply(&mut workbook, &Operation::delete_rows("S1", 3, 1))?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let table = sheet.named_tables().first().ok_or("no table")?;
    assert!(!table.totals);
    assert_eq!(table.area.1, CellPos { row: 2, col: 0 });
    Ok(())
}

#[test]
fn a_duplicated_sheet_copies_its_tables_with_the_names_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (col, name) in (0..).zip(["Table1", "Table1_2", "data_7", "n_02", "A1_"]) {
        sheet.add_table(Table {
            name: name.to_owned(),
            area: (CellPos { row: 0, col }, CellPos { row: 1, col }),
            header: true,
            totals: false,
            columns: vec!["Col".to_owned()],
        });
    }
    sheet.finish();
    apply(
        &mut workbook,
        &Operation::DuplicateSheet {
            sheet: "S1".to_owned(),
            name: Some("Copy".to_owned()),
            position: 1,
        },
    )?;
    let copy = workbook.sheet("Copy").ok_or("no sheet")?;
    let names: Vec<_> = copy
        .named_tables()
        .iter()
        .map(|table| &table.name)
        .collect();
    assert_eq!(names, ["Table1_3", "Table1_4", "data_8", "n_02_2", "A1__2"]);
    Ok(())
}
