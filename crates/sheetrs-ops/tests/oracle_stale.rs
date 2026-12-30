//! After an operation that moves or removes lines, sheets or names, the formulas that the model calculates
//! again are those that `LibreOffice` calculates again: the results that the formulas cached before
//! are numbers that no formula gives, so a result that is still the cache was not calculated.

use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;
use std::fmt::Write as _;
use std::io::Cursor;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::CellPos;
use sheetrs_ops::{Notes, Operation};
use sheetrs_testkit::case::{Case, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;
use sheetrs_testkit::stale::{
    Book, CACHED_NUMBER, Content, column_letters as letters, model_cell, oracle_cell, package,
};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

/// What a step changes: lines of a sheet, or the sheets.
#[derive(Clone, Copy)]
enum Change {
    DeleteRows(u32, u32),
    DeleteColumns(u32, u32),
    AddRows(u32, u32),
    AddColumns(u32, u32),
    DeleteSheet,
    RenameSheet(&'static str),
    MoveSheet(u32),
    AddSheet(&'static str, u32),
    /// Turns the formulas of a rectangle into values.
    Convert(&'static str),
    /// Empties the cells of a rectangle.
    Clear(&'static str),
    /// Removes a name of the workbook.
    DeleteName(&'static str),
    /// Defines a name of the workbook for a cell of `S1`, written as `$A$1`.
    AddName(&'static str, &'static str),
}

/// The corners of a range written as `A1:B2`, or as one cell.
fn corners(range: &str) -> (CellPos, CellPos) {
    let corner = |text: &str| {
        let reference = sheetrs_core::CellRef::from_a1(text).expect("an address");
        CellPos {
            row: reference.row.index,
            col: reference.col.index,
        }
    };
    let (from, to) = range.split_once(':').unwrap_or((range, range));
    (corner(from), corner(to))
}

#[derive(Clone, Copy)]
struct Step {
    sheet: &'static str,
    change: Change,
}

const fn step(sheet: &'static str, change: Change) -> Step {
    Step { sheet, change }
}

/// The step as the oracle and the model apply it.
fn sides(step: Step) -> (Op, Operation) {
    let sheet = step.sheet.to_owned();
    match step.change {
        Change::DeleteRows(..)
        | Change::DeleteColumns(..)
        | Change::AddRows(..)
        | Change::AddColumns(..) => line_sides(&sheet, step.change),
        Change::Convert(_) | Change::Clear(_) => cell_sides(sheet, step.change),
        Change::AddName(name, cell) => (
            Op::AddName {
                name: name.to_owned(),
                expression: format!("$S1.{cell}"),
                sheet: None,
            },
            Operation::AddName {
                target: sheetrs_ops::NameRef {
                    name: name.to_owned(),
                    sheet: None,
                },
                expression: format!("S1!{cell}"),
            },
        ),
        Change::DeleteName(name) => (
            Op::DeleteName {
                name: name.to_owned(),
                sheet: None,
            },
            Operation::delete_name(sheetrs_ops::NameRef {
                name: name.to_owned(),
                sheet: None,
            }),
        ),
        _ => sheet_sides(sheet, step.change),
    }
}

/// The steps that delete or insert lines.
fn line_sides(sheet: &str, change: Change) -> (Op, Operation) {
    let columns =
        |first: u32, count: u32| format!("{}:{}", letters(first), letters(first + count - 1));
    let rows = |first: u32, count: u32| format!("{}:{}", first + 1, first + count);
    match change {
        Change::DeleteRows(first, count) => (
            Op::DeleteRows {
                sheet: sheet.to_owned(),
                rows: rows(first, count),
            },
            ops::delete_rows(sheet, first..first + count),
        ),
        Change::DeleteColumns(first, count) => (
            Op::DeleteColumns {
                sheet: sheet.to_owned(),
                columns: columns(first, count),
            },
            ops::delete_columns(sheet, first..first + count),
        ),
        Change::AddRows(first, count) => (
            Op::AddRows {
                sheet: sheet.to_owned(),
                rows: rows(first, count),
            },
            ops::insert_rows(sheet, first..first + count),
        ),
        Change::AddColumns(first, count) => (
            Op::AddColumns {
                sheet: sheet.to_owned(),
                columns: columns(first, count),
            },
            ops::insert_columns(sheet, first..first + count),
        ),
        _ => unreachable!("only the changes of lines are given"),
    }
}

/// The steps that change the sheets.
fn sheet_sides(sheet: String, change: Change) -> (Op, Operation) {
    match change {
        Change::DeleteSheet => (
            Op::DeleteSheet {
                sheet: sheet.clone(),
            },
            Operation::delete_sheet(&sheet),
        ),
        Change::RenameSheet(name) => (
            Op::RenameSheet {
                sheet: sheet.clone(),
                name: name.to_owned(),
            },
            Operation::RenameSheet {
                sheet,
                name: name.to_owned(),
            },
        ),
        Change::MoveSheet(position) => (
            Op::MoveSheet {
                sheet: sheet.clone(),
                position,
            },
            Operation::MoveSheet {
                sheet,
                position: position as usize,
            },
        ),
        Change::AddSheet(name, position) => (
            Op::AddSheet {
                name: name.to_owned(),
                position,
            },
            Operation::AddSheet {
                name: name.to_owned(),
                position: position as usize,
            },
        ),
        _ => unreachable!("only the changes of sheets are given"),
    }
}

/// The steps that change the cells of a rectangle.
fn cell_sides(sheet: String, change: Change) -> (Op, Operation) {
    match change {
        Change::Convert(range) => {
            let (first, last) = corners(range);
            (
                Op::ToValues {
                    sheet: sheet.clone(),
                    range: range.to_owned(),
                },
                ops::to_values(&sheet, first, last),
            )
        }
        Change::Clear(range) => {
            let (first, last) = corners(range);
            (
                Op::Clear {
                    sheet: sheet.clone(),
                    range: range.to_owned(),
                },
                Operation::Clear {
                    target: sheetrs_ops::CellsRef { sheet, first, last }.into(),
                    notes: Notes::Keep,
                },
            )
        }
        _ => unreachable!("only the changes of cells are given"),
    }
}

/// Formulas of `S1`, in column `K` from row 10, against numbers in `A1:F5`.
const FORMULAS: &[&str] = &[
    "A1+1",
    "D1+1",
    "C1+1",
    "SUM(A1:B1)",
    "SUM(D1:E1)",
    "SUM(A1:E1)",
    "SUM(C1:C3)",
    "SUM(A:A)",
    "SUM(C:C)",
    "SUM(A:E)",
    "SUM(1:1)",
    "SUM(A1:F3)",
    "SUM(B1:B3)+SUM(D1:D3)",
    "SUM(A1:B2)+SUM(C1:C2)",
    "K10+1",
    "K12+1",
    "SUM(K10:K12)",
    "S2!A1+1",
    "N_loses+1",
    "N_moves+1",
    "N_left+1",
    "ROW(A1)+COLUMN(D1)",
    "SUM(A1:A3)*2",
    "INDEX(A1:F1,1,4)",
    "SUM(C1,D1)",
    "SUM(2:3)",
    "N_chain+1",
    "ROW()",
    "COLUMN()",
    "ROWS(A1:B2)",
    "SUM(F1:H1)",
    "SUM(A1:A1)+SUM(D1:D5)",
    "SUM(B:D)",
    "SUM(D:F)",
    "SUM(3:3)",
    "SUM(A3:F3)",
    "K9+1",
    "SUM(K9:K12)",
];

/// Formulas of `S1` that cache a text.
const TEXT_FORMULAS: &[&str] = &["A1&\"x\"", "C1&\"x\"", "K10&\"x\"", "K12&\"x\""];

/// Formulas of `S2`, in column `B`.
const OTHER_FORMULAS: &[&str] = &[
    "S1!C1+1",
    "S1!D1+1",
    "SUM(S1!A1:E1)",
    "B10+1",
    "SUM(S1!A:A)",
    "S1!A1+1",
    "SUM(S1!A1:B2)",
    "SUM(S1!K10:K12)",
    "SUM(S1!1:1)",
    "SUM(N_loses)",
    "SUM(N_left)",
    "SUM(S1!K9:K12)",
    "S1!K12+1",
];

const NAMES: &[(&str, &str)] = &[
    ("N_loses", "S1!$A$1:$E$1"),
    ("N_moves", "S1!$D$1"),
    ("N_left", "S1!$A$1"),
    ("N_chain", "N_moves+1"),
];

/// The cells of `S1`: the numbers and the formulas, in the rows from 10 on.
fn first_cells() -> Vec<(String, Content<'static>)> {
    let mut cells = Vec::new();
    for row in 1..=5_u32 {
        for column in 0..6_u32 {
            cells.push((
                format!("{}{row}", letters(column)),
                Content::Number(f64::from(row * 10 + column + 1)),
            ));
        }
    }
    for (offset, text) in (10_u32..).zip(FORMULAS) {
        cells.push((format!("K{offset}"), Content::Formula(text)));
    }
    let after = 10 + u32::try_from(FORMULAS.len()).unwrap_or(0);
    for (offset, text) in (after..).zip(TEXT_FORMULAS) {
        cells.push((format!("K{offset}"), Content::TextFormula(text)));
    }
    cells
}

fn second_cells() -> Vec<(String, Content<'static>)> {
    let mut cells = vec![("A1".to_owned(), Content::Number(1.0))];
    for (offset, text) in (10_u32..).zip(OTHER_FORMULAS) {
        cells.push((format!("B{offset}"), Content::Formula(text)));
    }
    cells
}

fn third_cells() -> Vec<(String, Content<'static>)> {
    vec![
        ("A1".to_owned(), Content::Number(3.0)),
        ("A2".to_owned(), Content::Formula("A1+1")),
        ("A3".to_owned(), Content::Formula("S2!A1+1")),
    ]
}

fn view<'a>(cells: &'a [(String, Content<'static>)]) -> Vec<(&'a str, Content<'static>)> {
    cells
        .iter()
        .map(|(address, content)| (address.as_str(), *content))
        .collect()
}

/// Formulas of `S3`, in column `E`, that read the same cells of three sheets.
const SEVERAL_SHEETS: &[&str] = &[
    "SUM(S1:S3!A1)",
    "SUM(S1:S3!A1:A5)",
    "SUM(S1:S3!C1)",
    "SUM(S1:S3!A3:A5)",
    "SUM(S1:S2!B2:B4)",
    "SUM(S2:S3!A1:A2)",
    "SUM(S1:S3!B3)",
    "SUM(S1:S3!A6:C6)",
];

/// A package of three sheets of numbers, the last with formulas that read ranges of sheets.
fn several_sheets_bytes(generator: Option<&str>) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let numbers = |base: f64| -> Vec<(String, Content<'static>)> {
        (1..=6_u32)
            .flat_map(|row| {
                (0..3_u32).map(move |column| {
                    (
                        format!("{}{row}", letters(column)),
                        Content::Number(base + f64::from(row * 10 + column)),
                    )
                })
            })
            .collect()
    };
    let (first, second) = (numbers(0.0), numbers(100.0));
    let mut third = numbers(200.0);
    for (offset, text) in (1_u32..).zip(SEVERAL_SHEETS) {
        third.push((format!("E{offset}"), Content::Formula(text)));
    }
    let (first, second, third) = (view(&first), view(&second), view(&third));
    package(&Book {
        generator,
        sheets: &[("S1", &first), ("S2", &second), ("S3", &third)],
        names: &[],
    })
}

fn bytes_of(generator: Option<&str>, several: bool) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    if several {
        return several_sheets_bytes(generator);
    }
    let (first, second, third) = (first_cells(), second_cells(), third_cells());
    let (first, second, third) = (view(&first), view(&second), view(&third));
    package(&Book {
        generator,
        sheets: &[("S1", &first), ("S2", &second), ("S3", &third)],
        names: NAMES,
    })
}

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

struct Scenario {
    name: &'static str,
    generator: Option<&'static str>,
    /// Whether the package is the one of formulas that read ranges of sheets.
    several: bool,
    steps: Vec<Step>,
    /// The sheets that are still there after the steps, and the last row and column that hold
    /// cells.
    reads: &'static [(&'static str, &'static str)],
}

const ALL_SHEETS: &[(&str, &str)] = &[("S1", "A1:N50"), ("S2", "A1:C25"), ("S3", "A1:A6")];

/// A scenario on the sheets of the main package, with the steps that are given.
fn on(name: &'static str, steps: Vec<Step>) -> Scenario {
    Scenario {
        name,
        generator: GENERATOR_THAT_THE_OFFICE_TRUSTS,
        several: false,
        steps,
        reads: ALL_SHEETS,
    }
}

/// A program that `LibreOffice` knows, whose cached texts it trusts.
const GENERATOR_THAT_THE_OFFICE_TRUSTS: Option<&str> = Some("Microsoft Excel");

fn line_scenarios() -> Vec<Scenario> {
    vec![
        on(
            "delete_column",
            vec![step("S1", Change::DeleteColumns(2, 1))],
        ),
        on(
            "delete_columns",
            vec![step("S1", Change::DeleteColumns(2, 2))],
        ),
        on(
            "delete_last_column",
            vec![step("S1", Change::DeleteColumns(5, 1))],
        ),
        on(
            "delete_column_far",
            vec![step("S1", Change::DeleteColumns(20, 1))],
        ),
        on("insert_column", vec![step("S1", Change::AddColumns(2, 1))]),
        on(
            "insert_column_early",
            vec![step("S1", Change::AddColumns(1, 2))],
        ),
        on(
            "insert_column_after",
            vec![step("S1", Change::AddColumns(6, 1))],
        ),
        on("delete_row", vec![step("S1", Change::DeleteRows(2, 1))]),
        on("delete_rows", vec![step("S1", Change::DeleteRows(1, 2))]),
        on(
            "delete_row_far",
            vec![step("S1", Change::DeleteRows(100, 1))],
        ),
        on("insert_row", vec![step("S1", Change::AddRows(2, 1))]),
        on("insert_row_first", vec![step("S1", Change::AddRows(0, 2))]),
        on("insert_row_far", vec![step("S1", Change::AddRows(100, 1))]),
        on(
            "other_sheet_column",
            vec![step("S2", Change::DeleteColumns(0, 1))],
        ),
        on(
            "column_then_row",
            vec![
                step("S1", Change::DeleteColumns(2, 1)),
                step("S1", Change::DeleteRows(2, 1)),
            ],
        ),
        on(
            "insert_then_delete",
            vec![
                step("S1", Change::AddColumns(1, 1)),
                step("S1", Change::DeleteColumns(4, 1)),
            ],
        ),
        on(
            "convert_with_empty_cell",
            vec![step("S1", Change::Convert("K9:K12"))],
        ),
        on(
            "convert_one_formula",
            vec![step("S1", Change::Convert("K18:K18"))],
        ),
        on(
            "convert_other_sheet",
            vec![step("S2", Change::Convert("B10:B12"))],
        ),
        on(
            "convert_then_delete",
            vec![
                step("S1", Change::Convert("K10:K12")),
                step("S1", Change::DeleteColumns(2, 1)),
            ],
        ),
    ]
}

fn other_scenarios() -> Vec<Scenario> {
    vec![
        on("clear_formulas", vec![step("S1", Change::Clear("K10:K12"))]),
        on(
            "delete_name",
            vec![step("S1", Change::DeleteName("N_left"))],
        ),
        on(
            "add_name",
            vec![step("S1", Change::AddName("N_new", "$B$1"))],
        ),
        Scenario {
            name: "delete_chained_name",
            generator: GENERATOR_THAT_THE_OFFICE_TRUSTS,
            several: false,
            steps: vec![step("S1", Change::DeleteName("N_moves"))],
            reads: ALL_SHEETS,
        },
        on("clear_empty_cell", vec![step("S1", Change::Clear("K9:K9"))]),
        on("clear_numbers", vec![step("S1", Change::Clear("A1:B2"))]),
        on(
            "clear_other_sheet",
            vec![step("S2", Change::Clear("A1:A1"))],
        ),
        on(
            "two_columns",
            vec![
                step("S1", Change::DeleteColumns(3, 1)),
                step("S1", Change::DeleteColumns(0, 1)),
            ],
        ),
        Scenario {
            name: "delete_column_unknown_generator",
            generator: None,
            several: false,
            steps: vec![step("S1", Change::DeleteColumns(2, 1))],
            reads: ALL_SHEETS,
        },
        on(
            "add_sheet_last",
            vec![step("S1", Change::AddSheet("S4", 3))],
        ),
        on(
            "add_sheet_first",
            vec![step("S1", Change::AddSheet("S0", 0))],
        ),
        Scenario {
            name: "delete_sheet_middle",
            generator: GENERATOR_THAT_THE_OFFICE_TRUSTS,
            several: false,
            steps: vec![step("S2", Change::DeleteSheet)],
            reads: &[("S1", "A1:N50"), ("S3", "A1:A6")],
        },
        Scenario {
            name: "delete_sheet_last",
            generator: GENERATOR_THAT_THE_OFFICE_TRUSTS,
            several: false,
            steps: vec![step("S3", Change::DeleteSheet)],
            reads: &[("S1", "A1:N50"), ("S2", "A1:C25")],
        },
        Scenario {
            name: "rename_sheet",
            generator: GENERATOR_THAT_THE_OFFICE_TRUSTS,
            several: false,
            steps: vec![step("S2", Change::RenameSheet("T2"))],
            reads: &[("S1", "A1:N50"), ("T2", "A1:C25"), ("S3", "A1:A6")],
        },
        on("move_sheet_same", vec![step("S1", Change::MoveSheet(0))]),
        on("move_sheet_next", vec![step("S2", Change::MoveSheet(1))]),
        Scenario {
            name: "move_sheet_first",
            generator: GENERATOR_THAT_THE_OFFICE_TRUSTS,
            several: false,
            steps: vec![step("S3", Change::MoveSheet(0))],
            reads: ALL_SHEETS,
        },
        Scenario {
            name: "move_sheet_last",
            generator: GENERATOR_THAT_THE_OFFICE_TRUSTS,
            several: false,
            steps: vec![step("S1", Change::MoveSheet(2))],
            reads: ALL_SHEETS,
        },
    ]
}

fn several_scenarios() -> Vec<Scenario> {
    Vec::from(
        [
            ("rows_first", step("S1", Change::AddRows(0, 2))),
            ("rows_inside", step("S1", Change::AddRows(2, 1))),
            ("rows_after", step("S1", Change::AddRows(5, 1))),
            ("rows_far", step("S1", Change::AddRows(100, 1))),
            ("rows_other_sheet", step("S2", Change::AddRows(2, 1))),
            ("rows_own_sheet", step("S3", Change::AddRows(2, 1))),
            ("columns_first", step("S1", Change::AddColumns(0, 1))),
            ("columns_inside", step("S1", Change::AddColumns(1, 1))),
            ("columns_after", step("S1", Change::AddColumns(3, 1))),
        ]
        .map(|(name, change)| Scenario {
            name,
            generator: GENERATOR_THAT_THE_OFFICE_TRUSTS,
            several: true,
            steps: vec![change],
            reads: &[("S3", "A1:H20")],
        }),
    )
}

fn scenarios() -> Vec<Scenario> {
    let mut all = line_scenarios();
    all.extend(other_scenarios());
    all.extend(several_scenarios());
    all
}

/// The cells that differ after the steps of a scenario, from the oracle's file and the model's.
fn differences(
    scenario: &Scenario,
    observed_reads: &sheetrs_testkit::case::Observed,
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let bytes = bytes_of(scenario.generator, scenario.several)?;
    let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    for change in &scenario.steps {
        apply(&mut workbook, &sides(*change).1)?;
    }
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(45_000.0),
            all: false,
        },
    )?;
    let mut found = Vec::new();
    for read in &observed_reads.reads {
        for (row, line) in read.cells.iter().enumerate() {
            for (col, cell) in line.iter().enumerate() {
                let pos = at(u32::try_from(row)?, u32::try_from(col)?);
                let (ours, theirs) = (model_cell(&workbook, &read.sheet, pos), oracle_cell(cell));
                if ours != theirs {
                    let mut line = String::new();
                    let _ = write!(
                        line,
                        "[{}] {}!{}{}: oracle {theirs}, model {ours}",
                        scenario.name,
                        read.sheet,
                        letters(pos.col),
                        pos.row + 1
                    );
                    found.push(line);
                }
            }
        }
    }
    Ok(found)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn formulas_are_stale_after_structure_edits_as_in_the_oracle() -> TestResult {
    let scenarios = scenarios();
    let mut cases = Vec::new();
    for (number, scenario) in scenarios.iter().enumerate() {
        let path = format!("{DIR}/stale_{number}.xlsx");
        std::fs::write(&path, bytes_of(scenario.generator, scenario.several)?)?;
        let mut ops = vec![Op::Open { path, filter: None }];
        ops.extend(scenario.steps.iter().map(|change| sides(*change).0));
        ops.push(Op::Recalculate);
        cases.push(Case {
            name: scenario.name.to_owned(),
            sheets: vec![SheetSpec {
                name: "Dummy".to_owned(),
                cells: std::collections::BTreeMap::new(),
            }],
            ops,
            reads: scenario
                .reads
                .iter()
                .map(|(sheet, range)| Read {
                    sheet: (*sheet).to_owned(),
                    range: (*range).to_owned(),
                })
                .collect(),
        });
    }
    let results = oracle::run(&cases)?.into_observed()?;
    let mut found = Vec::new();
    for (scenario, result) in scenarios.iter().zip(&results) {
        found.extend(differences(scenario, result)?);
    }
    let cached = CACHED_NUMBER;
    assert!(
        found.is_empty(),
        "{} cells differ (a cached result is {cached})\n{}",
        found.len(),
        found.join("\n")
    );
    Ok(())
}

/// The formulas of `S1` that read `TRUE` as the constant, or as the function, with the cell the
/// name `TRUE` is added for.
const READ_AS_CONSTANT: &[(&str, Content<'static>)] = &[
    ("B1", Content::Number(0.0)),
    ("A1", Content::Formula("TRUE+1")),
    ("A2", Content::Formula("IF(TRUE,1,2)")),
    ("A3", Content::Formula("TRUE()+1")),
    ("A4", Content::Formula("NOT(TRUE)+0")),
    ("A5", Content::Formula("_xlfn.SHEET()")),
];

/// The cells of `S1` after the name `TRUE` is added and the workbook is calculated, in the oracle
/// and in the model, that differ; `hard` calculates every formula.
fn differences_after_adding_the_name_true(hard: bool) -> TestResult {
    let bytes = package(&Book {
        generator: GENERATOR_THAT_THE_OFFICE_TRUSTS,
        sheets: &[("S1", READ_AS_CONSTANT)],
        names: &[],
    })?;
    let path = format!("{DIR}/read_as_constant_{hard}.xlsx");
    std::fs::write(&path, &bytes)?;
    let step = step("S1", Change::AddName("TRUE", "$B$1"));
    let calculation = if hard {
        Op::RecalculateHard
    } else {
        Op::Recalculate
    };
    let case = Case {
        name: "read_as_constant".to_owned(),
        sheets: vec![SheetSpec {
            name: "Dummy".to_owned(),
            cells: std::collections::BTreeMap::new(),
        }],
        ops: vec![
            Op::Open {
                path: path.clone(),
                filter: None,
            },
            sides(step).0,
            calculation,
        ],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:B5".to_owned(),
        }],
    };
    let observed = oracle::run(&[case])?.into_observed()?;
    let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes.clone()))?;
    apply(&mut workbook, &sides(step).1)?;
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(45_000.0),
            all: hard,
        },
    )?;
    let mut found = Vec::new();
    for read in observed.iter().flat_map(|one| &one.reads) {
        for (row, line) in read.cells.iter().enumerate() {
            for (col, cell) in line.iter().enumerate() {
                let pos = at(u32::try_from(row)?, u32::try_from(col)?);
                let (ours, theirs) = (model_cell(&workbook, "S1", pos), oracle_cell(cell));
                if ours != theirs {
                    found.push(format!(
                        "{}{}: oracle {theirs}, model {ours}",
                        letters(pos.col),
                        pos.row + 1
                    ));
                }
            }
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn adding_a_name_that_reads_as_a_constant() -> TestResult {
    differences_after_adding_the_name_true(false)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn adding_a_name_that_reads_as_a_constant_then_calculating_everything() -> TestResult {
    differences_after_adding_the_name_true(true)
}
