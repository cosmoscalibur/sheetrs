//! A structured reference keeps its text when lines are deleted, and its formula is flagged to be
//! calculated again.

use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;
use std::error::Error as StdError;
use std::io::Cursor;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{
    Cell, CellPos, ErrorKind, Formula, NamedExpression, Table, Value, ValueRef, Workbook,
};
use sheetrs_ops::{CellsRef, Clipboard, Operation};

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
    apply(&mut workbook, &ops::delete_rows("Data", 1..2))?;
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
    check("data rows deleted", &ops::delete_rows("S1", 1..4))
}

#[test]
fn a_column_inserted_in_a_table_is_named_as_in_the_oracle() -> Result<(), Box<dyn StdError>> {
    check("column inserted", &ops::insert_columns("S1", 1..2))
}

#[test]
fn a_duplicated_sheet_copies_its_tables_with_the_names_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    let largest = "t_18446744073709551615";
    let formula = Cell {
        value: Value::Number(1.0),
        formula: Some(Formula::Text("ROWS(Table1)".to_owned())),
        stale: false,
    };
    sheet.set(CellPos { row: 3, col: 0 }, &formula)?;
    for (col, name) in (0..).zip(["Table1", "Table1_2", "data_7", "n_02", "A1_", largest]) {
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
    let copied = format!("{largest}_2");
    assert_eq!(
        names,
        ["Table1_3", "Table1_4", "data_8", "n_02_2", "A1__2", &copied]
    );
    let read = copy.get(CellPos { row: 3, col: 0 }).ok_or("no cell")?;
    assert_eq!(
        read.to_cell().formula,
        Some(Formula::Text("ROWS(Table1)".to_owned()))
    );
    Ok(())
}

/// The table of the oracle cases, at `A1:B3`, with a formula at `G1` that reads its column.
fn table_to_cut() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    let cell = |value, formula: Option<&str>| Cell {
        value,
        formula: formula.map(|text| Formula::Text(text.to_owned())),
        stale: formula.is_some(),
    };
    for (row, (name, number)) in (0..).zip([("Name", None), ("x", Some(1.0)), ("y", Some(2.0))]) {
        sheet.set(
            CellPos { row, col: 0 },
            &cell(Value::Text(name.into()), None),
        )?;
        let value = number.map_or_else(|| Value::Text("Val".into()), Value::Number);
        sheet.set(CellPos { row, col: 1 }, &cell(value, None))?;
    }
    let sum = cell(Value::Number(3.0), Some("SUM(Table1[Val])"));
    sheet.set(CellPos { row: 0, col: 6 }, &sum)?;
    sheet.add_table(Table {
        name: "Table1".to_owned(),
        area: (CellPos { row: 0, col: 0 }, CellPos { row: 2, col: 1 }),
        header: true,
        totals: false,
        columns: vec!["Name".to_owned(), "Val".to_owned()],
    });
    sheet.finish();
    workbook.sheet_builder("Other").finish();
    Ok(workbook)
}

#[test]
fn a_cut_moves_the_tables_that_it_holds_whole_as_the_oracle_does() -> Result<(), Box<dyn StdError>>
{
    let at = |row, col| CellPos { row, col };
    let range = |sheet: &str, first, last| CellsRef {
        sheet: sheet.to_owned(),
        first,
        last,
    };
    // What the oracle answers: the sheet and first cell of the table after each cut and paste.
    let cases = [
        (at(0, 0), at(2, 1), "S1", at(4, 5), "S1", at(4, 5)),
        (at(0, 0), at(3, 2), "S1", at(4, 5), "S1", at(4, 5)),
        (at(0, 0), at(2, 1), "Other", at(0, 0), "Other", at(0, 0)),
        (at(1, 0), at(2, 1), "S1", at(4, 5), "S1", at(0, 0)),
    ];
    for framed in [false, true] {
        for (first, last, to, corner, sheet, start) in cases {
            let mut workbook = table_to_cut()?;
            if framed {
                if to != "S1" {
                    continue;
                }
                let mut written = Cursor::new(Vec::new());
                sheetrs_xlsx::write(&workbook, &mut written)?;
                workbook = sheetrs_xlsx::read(Cursor::new(written.into_inner()))?;
            }
            let clipboard = Clipboard::new();
            let cut = Operation::Cut {
                target: range("S1", first, last).into(),
            };
            sheetrs_ops::apply(&mut workbook, &cut, sheetrs_ops::Clock::Local, &clipboard)?;
            let paste = Operation::Paste {
                target: range(to, corner, corner).into(),
            };
            sheetrs_ops::apply(&mut workbook, &paste, sheetrs_ops::Clock::Local, &clipboard)?;
            if framed {
                let mut written = Cursor::new(Vec::new());
                sheetrs_xlsx::write(&workbook, &mut written)?;
                workbook = sheetrs_xlsx::read(Cursor::new(written.into_inner()))?;
            }
            recalculate(
                &mut workbook,
                Options {
                    now: Clock::Fixed(46_000.5),
                    all: true,
                },
            )?;
            // The formula keeps naming the table, whose column is empty once only a part moved.
            let source = workbook.sheet("S1").ok_or("no sheet")?;
            let sum = source.get(at(0, 6)).ok_or("no cell")?.to_cell();
            assert_eq!(
                sum.formula,
                Some(Formula::Text("SUM(Table1[Val])".to_owned()))
            );
            let expected = if first.row == 0 { 3.0 } else { 0.0 };
            assert_eq!(sum.value, Value::Number(expected), "{to} {corner:?}");
            let found = workbook.sheet(sheet).ok_or("no sheet")?;
            let table = found.named_tables().first().ok_or("no table")?;
            assert_eq!(table.area.0, start, "{to} {corner:?}, framed {framed}");
        }
    }
    Ok(())
}

#[test]
fn a_table_that_loses_a_row_keeps_its_header_and_totals_as_the_oracle_does()
-> Result<(), Box<dyn StdError>> {
    let at = |row, col| CellPos { row, col };
    // The row deleted, and what the oracle then answers for the data, the totals and every cell
    // of the column of a table read from XLSX.
    let cases = [(3, [1.0, 2.0, 3.0]), (2, [1.0, 30.0, 31.0])];
    for (row, expected) in cases {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        for (place, number) in (1..).zip([1.0, 2.0, 30.0]) {
            sheet.set(
                at(place, 0),
                &Cell {
                    value: Value::Number(number),
                    formula: None,
                    stale: false,
                },
            )?;
        }
        let forms = ["Table1[Val]", "Table1[#Totals]", "Table1[#All]"];
        for (col, range) in (2..).zip(forms) {
            sheet.set(
                at(0, col),
                &Cell {
                    value: Value::Number(0.0),
                    formula: Some(Formula::Text(format!("SUM({range})"))),
                    stale: true,
                },
            )?;
        }
        sheet.add_table(Table {
            name: "Table1".to_owned(),
            area: (at(0, 0), at(3, 0)),
            header: true,
            totals: true,
            columns: vec!["Val".to_owned()],
        });
        sheet.finish();
        apply(&mut workbook, &ops::delete_rows("S1", row..row + 1))?;
        recalculate(
            &mut workbook,
            Options {
                now: Clock::Fixed(46_000.5),
                all: true,
            },
        )?;
        let found = workbook.sheet("S1").ok_or("no sheet")?;
        for (col, expected) in (2..).zip(expected) {
            let cell = found.get(at(0, col)).ok_or("no cell")?.to_cell();
            assert_eq!(
                cell.value,
                Value::Number(expected),
                "row {row}, column {col}"
            );
        }
    }
    Ok(())
}

#[test]
fn a_table_that_loses_its_header_row_keeps_declaring_one() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.add_table(Table {
        name: "Table1".to_owned(),
        area: (CellPos { row: 0, col: 0 }, CellPos { row: 3, col: 0 }),
        header: true,
        totals: true,
        columns: vec!["Val".to_owned()],
    });
    sheet.finish();
    apply(&mut workbook, &ops::delete_rows("S1", 0..1))?;
    let found = workbook.sheet("S1").ok_or("no sheet")?;
    let table = found.named_tables().first().ok_or("no table")?;
    assert_eq!(
        (table.area.1.row, table.header, table.totals),
        (2, true, true)
    );
    Ok(())
}

/// The answer of a formula: a number, or `None` for `#REF!`.
type Answer = Option<f64>;

/// The first column deleted, how many, and the specifier and answer of each formula after it.
type Deletion = (u32, u32, [(&'static str, Answer); 6]);

#[test]
fn a_deleted_column_of_a_table_leaves_its_references_as_the_oracle_does()
-> Result<(), Box<dyn StdError>> {
    let at = |row, col| CellPos { row, col };
    let forms = ["[D]", "[C]", "[B]", "[[C]:[D]]", "[[A]:[C]]", "[[D]:[B]]"];
    let lost = "['#REF!]";
    // The columns deleted, and the specifier and answer of each formula as the oracle has them
    // after it.
    let cases: [Deletion; 3] = [
        (
            3,
            1,
            [
                (lost, None),
                ("[C]", Some(300.0)),
                ("[B]", Some(30.0)),
                ("[[C]:['#REF!]]", Some(300.0)),
                ("[[A]:[C]]", Some(333.0)),
                ("[['#REF!]:[B]]", Some(330.0)),
            ],
        ),
        (
            1,
            2,
            [
                ("[D]", Some(3000.0)),
                (lost, None),
                ("[D]", Some(3000.0)),
                ("[['#REF!]:[D]]", Some(3000.0)),
                ("[[A]:['#REF!]]", Some(3003.0)),
                ("[[D]:[D]]", Some(3000.0)),
            ],
        ),
        (
            0,
            1,
            [
                ("[D]", Some(3000.0)),
                ("[C]", Some(300.0)),
                ("[B]", Some(30.0)),
                ("[[C]:[D]]", Some(3300.0)),
                ("[[B]:[C]]", Some(330.0)),
                ("[[D]:[B]]", Some(3330.0)),
            ],
        ),
    ];
    for (first, count, expected) in cases {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        let number = |value| Cell {
            value: Value::Number(value),
            formula: None,
            stale: false,
        };
        for (col, value) in (0..).zip([1.0, 10.0, 100.0, 1000.0]) {
            sheet.set(at(1, col), &number(value))?;
            sheet.set(at(2, col), &number(value * 2.0))?;
        }
        for (row, specifier) in (0..).zip(forms) {
            sheet.set(
                at(row, 7),
                &Cell {
                    value: Value::Number(0.0),
                    formula: Some(Formula::Text(format!("SUM(Table1{specifier})"))),
                    stale: true,
                },
            )?;
        }
        sheet.add_table(Table {
            name: "Table1".to_owned(),
            area: (at(0, 0), at(2, 3)),
            header: true,
            totals: false,
            columns: ["A", "B", "C", "D"].map(str::to_owned).to_vec(),
        });
        sheet.finish();
        apply(
            &mut workbook,
            &ops::delete_columns("S1", first..first + count),
        )?;
        recalculate(
            &mut workbook,
            Options {
                now: Clock::Fixed(46_000.5),
                all: true,
            },
        )?;
        let found = workbook.sheet("S1").ok_or("no sheet")?;
        for (row, (specifier, answer)) in (0..).zip(expected) {
            let cell = found.get(at(row, 7 - count)).ok_or("no cell")?.to_cell();
            let text = format!("SUM(Table1{specifier})");
            assert_eq!(cell.formula, Some(Formula::Text(text)), "column {first}");
            let value = answer.map_or(Value::Error(ErrorKind::Ref), Value::Number);
            assert_eq!(cell.value, value, "column {first}, row {row}");
        }
    }
    Ok(())
}

#[test]
fn a_name_that_reads_a_deleted_column_of_a_table_follows_it() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.add_table(Table {
        name: "Table1".to_owned(),
        area: (CellPos { row: 0, col: 0 }, CellPos { row: 2, col: 1 }),
        header: true,
        totals: false,
        columns: vec!["A".to_owned(), "B #1".to_owned()],
    });
    sheet.finish();
    workbook.define_name(NamedExpression {
        name: "Total".to_owned(),
        expression: "SUM(Table1[A])".to_owned(),
        scope: None,
        hidden: false,
        base: CellPos { row: 0, col: 0 },
        base_sheet: 0,
    });
    apply(&mut workbook, &ops::delete_columns("S1", 0..1))?;
    let name = workbook.names().first().ok_or("no name")?;
    // The `#` of a column name takes a `'` before it.
    assert_eq!(name.expression, "SUM(Table1[B '#1])");
    Ok(())
}

#[test]
fn a_header_text_of_a_deleted_column_takes_no_name_from_another() -> Result<(), Box<dyn StdError>> {
    let at = |row, col| CellPos { row, col };
    let text = |value: &str| Cell {
        value: Value::Text(value.into()),
        formula: None,
        stale: false,
    };
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    // The header cells of the first two columns hold each other's name.
    sheet.set(at(0, 0), &text("Cost"))?;
    sheet.set(at(0, 1), &text("Price"))?;
    sheet.set(
        at(3, 0),
        &Cell {
            value: Value::Number(1.0),
            formula: Some(Formula::Text("SUM(Table1[Price])".to_owned())),
            stale: false,
        },
    )?;
    sheet.add_table(Table {
        name: "Table1".to_owned(),
        area: (at(0, 0), at(2, 2)),
        header: true,
        totals: false,
        columns: ["Price", "Cost", "Qty"].map(str::to_owned).to_vec(),
    });
    sheet.finish();
    apply(&mut workbook, &ops::delete_columns("S1", 1..2))?;
    let found = workbook.sheet("S1").ok_or("no sheet")?;
    let cell = found.get(at(3, 0)).ok_or("no cell")?.to_cell();
    assert_eq!(
        cell.formula,
        Some(Formula::Text("SUM(Table1[Price])".to_owned()))
    );
    Ok(())
}
