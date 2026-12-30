//! The attributes of rows and columns and the sheets of a package, written by the model and read
//! again by the oracle: the same files that the oracle opens give the states it has after the same
//! operations.

use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;
use std::collections::BTreeMap;
use std::io::Cursor;

use sheetrs_core::{
    AutoFilter, Cell, CellPos, CellRef, CellStyle, LineAttrs, LineVisibility, Rgb, Size, Value,
    Workbook,
};
use sheetrs_ops::Operation;
use sheetrs_testkit::case::{Case, CellInput, Format, Observed, Op, SheetSpec};
use sheetrs_testkit::oracle;

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

/// Runs of lines, each as its first line and how many follow, as ranges.
fn lines(runs: &[(u32, u32)]) -> Vec<std::ops::Range<u32>> {
    runs.iter()
        .map(|&(first, count)| first..first + count)
        .collect()
}

fn at(address: &str) -> Result<CellPos, Box<dyn std::error::Error>> {
    let reference = CellRef::from_a1(address)?;
    Ok(CellPos {
        row: reference.row.index,
        col: reference.col.index,
    })
}

/// A sheet with a number in column A of ten rows and one in L1, so that its used area spans the
/// rows and columns the cases touch.
fn spec(name: &str) -> SheetSpec {
    let mut cells: BTreeMap<String, CellInput> = (1..=10)
        .map(|row| (format!("A{row}"), CellInput::Number(f64::from(row))))
        .collect();
    cells.insert("L1".to_owned(), CellInput::Number(1.0));
    SheetSpec {
        name: name.to_owned(),
        cells,
    }
}

/// The workbook of the model for sheets built as `spec` builds them.
fn workbook_of(names: &[&str]) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    for name in names {
        let mut builder = workbook.sheet_builder((*name).to_owned());
        for (address, content) in &spec(name).cells {
            if let CellInput::Number(number) = content {
                builder.set(
                    at(address)?,
                    &Cell {
                        value: Value::Number(*number),
                        formula: None,
                        stale: false,
                    },
                )?;
            }
        }
        builder.finish();
    }
    Ok(workbook)
}

/// Points for a size in hundredths of a millimeter.
fn points(hundredths: i32) -> Size {
    Size::Points(f64::from(hundredths) * 72.0 / 2540.0)
}

fn sized(size: i32) -> LineAttrs {
    LineAttrs {
        visibility: LineVisibility::Shown,
        size: Some(points(size)),
        custom: true,
        style: None,
        extra: String::new(),
    }
}

/// A change to rows or columns, by the span the oracle takes: rows are numbers and columns are
/// letters.
#[derive(Clone, Copy)]
enum Edit {
    HideRows(&'static str),
    ShowRows(&'static str),
    AddRows(&'static str),
    DeleteRows(&'static str),
    HideColumns(&'static str),
    ShowColumns(&'static str),
    AddColumns(&'static str),
    DeleteColumns(&'static str),
}

fn row_run(spec: &str) -> Result<(u32, u32), Box<dyn std::error::Error>> {
    let (first, last) = spec.split_once(':').unwrap_or((spec, spec));
    let (first, last): (u32, u32) = (first.parse()?, last.parse()?);
    Ok((first - 1, last - first + 1))
}

fn column_run(spec: &str) -> Result<(u32, u32), Box<dyn std::error::Error>> {
    let (first, last) = spec.split_once(':').unwrap_or((spec, spec));
    let (first, last) = (at(&format!("{first}1"))?.col, at(&format!("{last}1"))?.col);
    Ok((first, last - first + 1))
}

/// The operation of the oracle and the one of the model for `edit` on the sheet `S1`.
fn both_sides(edit: Edit) -> Result<(Op, Operation), Box<dyn std::error::Error>> {
    match edit {
        Edit::HideRows(_) | Edit::ShowRows(_) | Edit::AddRows(_) | Edit::DeleteRows(_) => {
            row_sides(edit)
        }
        _ => column_sides(edit),
    }
}

fn row_sides(edit: Edit) -> Result<(Op, Operation), Box<dyn std::error::Error>> {
    let sheet = "S1".to_owned();
    Ok(match edit {
        Edit::HideRows(span) | Edit::ShowRows(span) => {
            let (first, count) = row_run(span)?;
            let rows = span.to_owned();
            let runs = vec![(first, count)];
            if matches!(edit, Edit::HideRows(_)) {
                (
                    Op::HideRows {
                        sheet: sheet.clone(),
                        rows,
                    },
                    ops::hide_rows(&sheet, lines(&runs)),
                )
            } else {
                (
                    Op::ShowRows {
                        sheet: sheet.clone(),
                        rows,
                    },
                    ops::show_rows(&sheet, lines(&runs)),
                )
            }
        }
        Edit::AddRows(span) => {
            let (first, count) = row_run(span)?;
            (
                Op::AddRows {
                    sheet: sheet.clone(),
                    rows: span.to_owned(),
                },
                ops::insert_rows(&sheet, first..first + count),
            )
        }
        Edit::DeleteRows(span) => {
            let (first, count) = row_run(span)?;
            (
                Op::DeleteRows {
                    sheet: sheet.clone(),
                    rows: span.to_owned(),
                },
                ops::delete_rows(&sheet, first..first + count),
            )
        }
        _ => unreachable!("only the changes of rows are given"),
    })
}

fn column_sides(edit: Edit) -> Result<(Op, Operation), Box<dyn std::error::Error>> {
    let sheet = "S1".to_owned();
    Ok(match edit {
        Edit::HideColumns(span) | Edit::ShowColumns(span) => {
            let (first, count) = column_run(span)?;
            let columns = span.to_owned();
            let runs = vec![(first, count)];
            if matches!(edit, Edit::HideColumns(_)) {
                (
                    Op::HideColumns {
                        sheet: sheet.clone(),
                        columns,
                    },
                    ops::hide_columns(&sheet, lines(&runs)),
                )
            } else {
                (
                    Op::ShowColumns {
                        sheet: sheet.clone(),
                        columns,
                    },
                    ops::show_columns(&sheet, lines(&runs)),
                )
            }
        }
        Edit::AddColumns(span) => {
            let (first, count) = column_run(span)?;
            (
                Op::AddColumns {
                    sheet: sheet.clone(),
                    columns: span.to_owned(),
                },
                ops::insert_columns(&sheet, first..first + count),
            )
        }
        Edit::DeleteColumns(span) => {
            let (first, count) = column_run(span)?;
            (
                Op::DeleteColumns {
                    sheet: sheet.clone(),
                    columns: span.to_owned(),
                },
                ops::delete_columns(&sheet, first..first + count),
            )
        }
        _ => unreachable!("only the changes of columns are given"),
    })
}

/// The heights and widths that every case starts with, in hundredths of a millimeter: rows 3
/// (index 2), 5 and 6, and columns C, E and F.
const ROW_HEIGHTS: [(&str, u32, u32, i32); 2] = [("3", 2, 1, 1_000), ("5:6", 4, 2, 800)];
const COLUMN_WIDTHS: [(&str, u32, u32, i32); 2] = [("C", 2, 1, 3_000), ("E:F", 4, 2, 4_500)];

/// The ops of the oracle that give the starting sizes.
fn starting_ops() -> Vec<Op> {
    let sheet = || "S1".to_owned();
    let mut ops = Vec::new();
    for (rows, _, _, height) in ROW_HEIGHTS {
        ops.push(Op::SetRowHeight {
            sheet: sheet(),
            rows: rows.to_owned(),
            height,
        });
    }
    for (columns, _, _, width) in COLUMN_WIDTHS {
        ops.push(Op::SetColumnWidth {
            sheet: sheet(),
            columns: columns.to_owned(),
            width,
        });
    }
    ops
}

/// The workbook of the model with the starting sizes.
fn starting_workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = workbook_of(&["S1"])?;
    for (_, first, count, height) in ROW_HEIGHTS {
        for row in first..first + count {
            workbook.replace_row_attrs(0, row, row, &sized(height))?;
        }
    }
    for (_, first, count, width) in COLUMN_WIDTHS {
        workbook.replace_column_attrs(0, first, first + count - 1, &sized(width))?;
    }
    Ok(workbook)
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Start {
    /// The workbook as it was built.
    Memory,
    /// The workbook after its ODS package was written and read.
    Ods,
    /// The workbook after its XLSX package was written and read.
    Xlsx,
}

fn write_bytes(workbook: &Workbook, format: Format) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut bytes = Cursor::new(Vec::new());
    match format {
        Format::Ods => sheetrs_ods::write(workbook, &mut bytes)?,
        _ => sheetrs_xlsx::write(workbook, &mut bytes)?,
    }
    Ok(bytes.into_inner())
}

fn read_bytes(bytes: Vec<u8>, format: Format) -> Result<Workbook, Box<dyn std::error::Error>> {
    Ok(match format {
        Format::Ods => sheetrs_ods::read(Cursor::new(bytes))?,
        _ => sheetrs_xlsx::read(Cursor::new(bytes))?,
    })
}

fn extension(format: Format) -> &'static str {
    match format {
        Format::Ods => "ods",
        _ => "xlsx",
    }
}

/// A case that opens the file at `path`, whose sheets are then observed.
fn open_case(name: &str, path: &str) -> Case {
    Case {
        name: name.to_owned(),
        sheets: vec![spec("Dummy")],
        ops: vec![Op::Open {
            path: path.to_owned(),
            filter: None,
        }],
        reads: vec![],
    }
}

/// The indices of the rows and columns of the sheet `S1` that have a size of their own in the
/// model.
fn sized_lines(workbook: &Workbook) -> (Vec<u32>, Vec<u32>) {
    let Some(view) = workbook.sheet("S1") else {
        return (Vec::new(), Vec::new());
    };
    let lines = |runs: &mut dyn Iterator<Item = (u32, u32, &LineAttrs)>| {
        runs.filter(|(_, _, attrs)| attrs.size.is_some())
            .flat_map(|(first, last, _)| first..=last)
            .collect()
    };
    (
        lines(&mut view.row_attrs()),
        lines(&mut view.column_attrs()),
    )
}

/// A file that the model wrote after the changes of a scenario, and what it was written from.
struct Opened {
    number: usize,
    start: Start,
    format: Format,
}

fn scenarios() -> Vec<Vec<Edit>> {
    use Edit::{
        AddColumns, AddRows, DeleteColumns, DeleteRows, HideColumns, HideRows, ShowColumns,
        ShowRows,
    };
    vec![
        vec![HideRows("2:3"), HideColumns("B:C")],
        vec![
            HideRows("3"),
            ShowRows("3"),
            HideColumns("C"),
            ShowColumns("C"),
        ],
        vec![HideRows("2:3"), AddRows("3"), AddRows("1")],
        vec![HideColumns("B:C"), AddColumns("C"), AddColumns("A")],
        vec![AddRows("3:4"), AddColumns("D:E")],
        vec![HideRows("4:6"), DeleteRows("3"), DeleteRows("1:2")],
        vec![HideColumns("D:F"), DeleteColumns("C"), DeleteColumns("A")],
        vec![DeleteRows("5:6"), DeleteColumns("E")],
        vec![
            HideRows("1"),
            HideColumns("A"),
            AddRows("1"),
            AddColumns("A"),
        ],
        vec![
            HideRows("10"),
            HideColumns("L"),
            ShowRows("9:11"),
            ShowColumns("K:M"),
        ],
        // Rows below a row that has a height, and columns right of one that has a width.
        vec![
            AddRows("4"),
            AddRows("7:8"),
            AddColumns("D"),
            AddColumns("G"),
        ],
        vec![HideRows("3"), AddRows("3"), HideRows("5:6"), AddRows("6")],
        // Several columns inserted over runs of widths and of hidden columns.
        vec![HideColumns("D"), AddColumns("D:E")],
        vec![HideColumns("E"), AddColumns("D:F")],
        vec![AddColumns("B:C")],
    ]
}

fn label(edits: &[Edit]) -> String {
    edits
        .iter()
        .map(|edit| match edit {
            Edit::HideRows(s) => format!("hide rows {s}"),
            Edit::ShowRows(s) => format!("show rows {s}"),
            Edit::AddRows(s) => format!("add rows {s}"),
            Edit::DeleteRows(s) => format!("delete rows {s}"),
            Edit::HideColumns(s) => format!("hide columns {s}"),
            Edit::ShowColumns(s) => format!("show columns {s}"),
            Edit::AddColumns(s) => format!("add columns {s}"),
            Edit::DeleteColumns(s) => format!("delete columns {s}"),
        })
        .collect::<Vec<_>>()
        .join(", ")
}

/// What of the state of a sheet a comparison looks at.
#[derive(Clone, Copy)]
enum Aspect {
    /// The hidden rows and columns.
    HiddenLines,
    /// The size of every line, set or not.
    Sizes,
}

/// Compares the sheet `S1` of `reopened` with that of `expected` in what `aspect` says.
fn state_differences(expected: &Observed, reopened: &Observed, aspect: Aspect) -> Vec<String> {
    let (Some(want), Some(got)) = (expected.sheets.first(), reopened.sheets.first()) else {
        return vec!["a sheet is missing".to_owned()];
    };
    let mut found = Vec::new();
    if matches!(aspect, Aspect::HiddenLines) {
        if want.hidden_rows != got.hidden_rows {
            found.push(format!(
                "hidden rows: oracle {:?}, reopened {:?}",
                want.hidden_rows, got.hidden_rows
            ));
        }
        if want.hidden_columns != got.hidden_columns {
            found.push(format!(
                "hidden columns: oracle {:?}, reopened {:?}",
                want.hidden_columns, got.hidden_columns
            ));
        }
        return found;
    }
    for (kind, want, got) in [
        ("row", &want.row_heights, &got.row_heights),
        ("column", &want.column_widths, &got.column_widths),
    ] {
        for index in 0..want.len().max(got.len()) {
            match (want.get(index), got.get(index)) {
                (None, None) => {}
                (Some(a), Some(b)) if a == b => {}
                (a, b) => found.push(format!("{kind} {index}: oracle {a:?}, reopened {b:?}")),
            }
        }
    }
    found
}

/// The state that the files reopened in the oracle have after the scenarios, compared in `aspect`
/// with what the oracle has after the same operations.
fn reopened_differences(aspect: Aspect) -> TestResult {
    let scenarios = scenarios();
    let mut cases: Vec<Case> = scenarios
        .iter()
        .map(|edits| {
            let mut ops = starting_ops();
            for edit in edits {
                ops.push(both_sides(*edit)?.0);
            }
            Ok(Case {
                name: "reference".to_owned(),
                sheets: vec![spec("S1")],
                ops,
                reads: vec![],
            })
        })
        .collect::<Result<_, Box<dyn std::error::Error>>>()?;
    let mut opened: Vec<Opened> = Vec::new();
    for (number, edits) in scenarios.iter().enumerate() {
        for start in [Start::Memory, Start::Ods, Start::Xlsx] {
            let mut workbook = starting_workbook()?;
            match start {
                Start::Memory => {}
                Start::Ods => {
                    workbook = read_bytes(write_bytes(&workbook, Format::Ods)?, Format::Ods)?;
                }
                Start::Xlsx => {
                    workbook = read_bytes(write_bytes(&workbook, Format::Xlsx)?, Format::Xlsx)?;
                }
            }
            for edit in edits {
                apply(&mut workbook, &both_sides(*edit)?.1)?;
            }
            for format in [Format::Ods, Format::Xlsx] {
                let path = format!("{DIR}/lines_{number}_{start:?}.{}", extension(format));
                std::fs::write(&path, write_bytes(&workbook, format)?)?;
                cases.push(open_case("reopened", &path));
                opened.push(Opened {
                    number,
                    start,
                    format,
                });
            }
        }
    }
    // The sizes of a column survive the XLSX file only to the precision of the width in characters
    // that the default font gives, so the reference of each format is what the oracle has after it
    // saves the same state in that format and opens the file.
    let formats = [Format::Ods, Format::Xlsx];
    let saved_at =
        |number: usize, format: Format| format!("{DIR}/reference_{number}.{}", extension(format));
    for (number, edits) in scenarios.iter().enumerate() {
        for format in formats {
            let mut ops = starting_ops();
            for edit in edits {
                ops.push(both_sides(*edit)?.0);
            }
            ops.push(Op::SaveAs {
                format,
                path: saved_at(number, format),
                filter_options: None,
            });
            cases.push(Case {
                name: "reference_saved".to_owned(),
                sheets: vec![spec("S1")],
                ops,
                reads: vec![],
            });
        }
    }
    let first_reference = cases.len();
    for number in 0..scenarios.len() {
        for format in formats {
            cases.push(open_case("reference_reopened", &saved_at(number, format)));
        }
    }
    let observed = oracle::run(&cases)?.into_observed()?;
    let references = &observed[first_reference..];
    let reopened = &observed[scenarios.len()..scenarios.len() + opened.len()];
    let mut found = Vec::new();
    for (opened, observed) in opened.iter().zip(reopened) {
        let format_index = match opened.format {
            Format::Ods => 0,
            _ => 1,
        };
        let reference = &references[opened.number * formats.len() + format_index];
        for difference in state_differences(reference, observed, aspect) {
            found.push(format!(
                "[{}] from {:?} as {}: {difference}",
                label(&scenarios[opened.number]),
                opened.start,
                extension(opened.format)
            ));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn hidden_lines_after_operations_are_those_of_the_oracle() -> TestResult {
    reopened_differences(Aspect::HiddenLines)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn line_sizes_after_operations_are_those_of_the_oracle() -> TestResult {
    reopened_differences(Aspect::Sizes)
}

/// The sheets of a package of three sheets, `B` being the one that the workbook shows.
fn package_of_three() -> Case {
    Case {
        name: "package".to_owned(),
        sheets: vec![spec("A"), spec("B"), spec("C")],
        ops: vec![
            Op::ActivateSheet {
                sheet: "B".to_owned(),
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: format!("{DIR}/package_of_three.xlsx"),
                filter_options: None,
            },
        ],
        reads: vec![],
    }
}

/// Changes to the sheets of the package, as the oracle and the model make them.
fn package_steps() -> Vec<(Vec<Op>, Vec<Operation>)> {
    vec![
        (
            vec![Op::MoveSheet {
                sheet: "C".to_owned(),
                position: 0,
            }],
            vec![Operation::MoveSheet {
                sheet: "C".to_owned(),
                position: 0,
            }],
        ),
        (
            vec![Op::AddSheet {
                name: "N".to_owned(),
                position: 1,
            }],
            vec![Operation::AddSheet {
                name: "N".to_owned(),
                position: 1,
            }],
        ),
        (
            vec![
                Op::HideRows {
                    sheet: "A".to_owned(),
                    rows: "2:3".to_owned(),
                },
                Op::DuplicateSheet {
                    sheet: "A".to_owned(),
                    name: Some("D".to_owned()),
                    position: 3,
                },
            ],
            vec![
                ops::hide_rows("A", 1..3),
                Operation::DuplicateSheet {
                    sheet: "A".to_owned(),
                    name: Some("D".to_owned()),
                    position: 3,
                },
            ],
        ),
        (
            vec![
                Op::AddSheet {
                    name: "N".to_owned(),
                    position: 0,
                },
                Op::MoveSheet {
                    sheet: "B".to_owned(),
                    position: 9,
                },
            ],
            vec![
                Operation::AddSheet {
                    name: "N".to_owned(),
                    position: 0,
                },
                Operation::MoveSheet {
                    sheet: "B".to_owned(),
                    position: 9,
                },
            ],
        ),
    ]
}

/// The name, visibility and hidden rows of each sheet.
fn sheet_states(observed: &Observed) -> Vec<(String, bool, Vec<u32>)> {
    observed
        .sheets
        .iter()
        .map(|state| (state.name.clone(), state.visible, state.hidden_rows.clone()))
        .collect()
}

/// What of the sheets of a workbook a comparison looks at.
#[derive(Clone, Copy)]
enum SheetAspect {
    /// The name, visibility and hidden rows of each sheet.
    States,
    /// The sheet the workbook shows.
    Active,
}

/// The differences between the observations of the oracle and those of a file reopened, in `aspect`.
fn sheet_differences(want: &Observed, got: &Observed, aspect: SheetAspect) -> Option<String> {
    match aspect {
        SheetAspect::States if sheet_states(want) != sheet_states(got) => Some(format!(
            "sheets: oracle {:?}, reopened {:?}",
            sheet_states(want),
            sheet_states(got)
        )),
        SheetAspect::Active if want.active_sheet != got.active_sheet => Some(format!(
            "active sheet: oracle {:?}, reopened {:?}",
            want.active_sheet, got.active_sheet
        )),
        _ => None,
    }
}

fn package_with_sheets_differences(aspect: SheetAspect) -> TestResult {
    let steps = package_steps();
    // The input package is written by the first case, and the others start from the same sheets.
    oracle::run(&[package_of_three()])?.into_observed()?;
    let references: Vec<Case> = steps
        .iter()
        .map(|(ops, _)| {
            let mut all = vec![Op::ActivateSheet {
                sheet: "B".to_owned(),
            }];
            all.extend(ops.iter().cloned());
            Case {
                name: "reference".to_owned(),
                sheets: vec![spec("A"), spec("B"), spec("C")],
                ops: all,
                reads: vec![],
            }
        })
        .collect();
    let references = oracle::run(&references)?.into_observed()?;
    let bytes = std::fs::read(format!("{DIR}/package_of_three.xlsx"))?;
    let mut opens = Vec::new();
    for (number, (_, operations)) in steps.iter().enumerate() {
        let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes.clone()))?;
        for operation in operations {
            apply(&mut workbook, operation)?;
        }
        let path = format!("{DIR}/package_step_{number}.xlsx");
        std::fs::write(&path, write_bytes(&workbook, Format::Xlsx)?)?;
        opens.push(open_case("reopened", &path));
    }
    let reopened = oracle::run(&opens)?.into_observed()?;
    let mut found = Vec::new();
    for (number, (want, got)) in references.iter().zip(&reopened).enumerate() {
        if let Some(difference) = sheet_differences(want, got, aspect) {
            found.push(format!("step {number}: {difference}"));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_sheets_of_a_package_with_sheets_added_copied_and_moved_are_those_of_the_oracle() -> TestResult
{
    package_with_sheets_differences(SheetAspect::States)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_active_sheet_of_a_package_with_sheets_added_copied_and_moved_is_the_one_of_the_oracle()
-> TestResult {
    package_with_sheets_differences(SheetAspect::Active)
}

/// What the model reads from the files that the oracle saves, compared in `aspect` with what the
/// oracle itself reads from them.
fn saved_files_differences(aspect: Aspect) -> TestResult {
    let mut ops = starting_ops();
    for edit in [
        Edit::HideRows("2:3"),
        Edit::HideRows("9"),
        Edit::HideColumns("B"),
        Edit::HideColumns("D:F"),
    ] {
        ops.push(both_sides(edit)?.0);
    }
    let paths = [Format::Ods, Format::Xlsx].map(|format| {
        (
            format,
            format!("{DIR}/saved_by_the_oracle.{}", extension(format)),
        )
    });
    for (format, path) in &paths {
        ops.push(Op::SaveAs {
            format: *format,
            path: path.clone(),
            filter_options: None,
        });
    }
    let case = Case {
        name: "saved".to_owned(),
        sheets: vec![spec("S1")],
        ops,
        reads: vec![],
    };
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let state = observed.sheets.first().ok_or("no sheet")?;
    let mut found = Vec::new();
    for (format, path) in &paths {
        let workbook = read_bytes(std::fs::read(path)?, *format)?;
        let view = workbook.sheet("S1").ok_or("no sheet")?;
        let hidden = |runs: &mut dyn Iterator<Item = (u32, u32, &LineAttrs)>, last: usize| {
            runs.filter(|(_, _, attrs)| attrs.visibility.is_hidden())
                .flat_map(|(first, last, _)| first..=last)
                .filter(|line| (*line as usize) < last)
                .collect::<Vec<u32>>()
        };
        let rows = hidden(&mut view.row_attrs(), state.row_heights.len());
        let columns = hidden(&mut view.column_attrs(), state.column_widths.len());
        if matches!(aspect, Aspect::HiddenLines) {
            if rows != state.hidden_rows {
                found.push(format!(
                    "{format:?}: hidden rows: oracle {:?}, read {rows:?}",
                    state.hidden_rows
                ));
            }
            if columns != state.hidden_columns {
                found.push(format!(
                    "{format:?}: hidden columns: oracle {:?}, read {columns:?}",
                    state.hidden_columns
                ));
            }
            continue;
        }
        let (sized_rows, sized_columns) = sized_lines(&workbook);
        for (kind, lines, runs, want) in [
            ("row", &sized_rows, &state.row_heights, true),
            ("column", &sized_columns, &state.column_widths, false),
        ] {
            for line in lines {
                let size = if want {
                    view.row_attrs_at(*line)
                } else {
                    view.column_attrs_at(*line)
                }
                .and_then(|attrs| attrs.size)
                .map(|size| size.in_points() * 2540.0 / 72.0);
                match (size, runs.get(*line as usize)) {
                    (Some(a), Some(b)) if (a - f64::from(*b)).abs() < 0.5 => {}
                    (a, b) => found.push(format!(
                        "{format:?}: {kind} {line}: read {a:?}, oracle {b:?}"
                    )),
                }
            }
        }
        // Every size that the oracle has set is one that was read.
        let wanted = [2_u32, 4, 5];
        if wanted.iter().any(|row| !sized_rows.contains(row)) {
            found.push(format!("{format:?}: rows read with a size: {sized_rows:?}"));
        }
        if wanted.iter().any(|column| !sized_columns.contains(column)) {
            found.push(format!(
                "{format:?}: columns read with a size: {sized_columns:?}"
            ));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_hidden_lines_of_saved_files_are_as_the_oracle_reads_them() -> TestResult {
    saved_files_differences(Aspect::HiddenLines)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_line_sizes_of_saved_files_are_as_the_oracle_reads_them() -> TestResult {
    saved_files_differences(Aspect::Sizes)
}

/// A package of four sheets with `active` shown, a sheet added at `position` and then a sheet
/// deleted.
struct Removal {
    active: &'static str,
    add_at: Option<usize>,
    delete: &'static str,
}

fn removals() -> [Removal; 10] {
    [
        Removal {
            active: "B",
            add_at: None,
            delete: "A",
        },
        Removal {
            active: "B",
            add_at: None,
            delete: "B",
        },
        Removal {
            active: "B",
            add_at: Some(0),
            delete: "B",
        },
        Removal {
            active: "A",
            add_at: None,
            delete: "A",
        },
        Removal {
            active: "A",
            add_at: Some(0),
            delete: "A",
        },
        Removal {
            active: "D",
            add_at: None,
            delete: "D",
        },
        Removal {
            active: "D",
            add_at: Some(0),
            delete: "D",
        },
        Removal {
            active: "D",
            add_at: None,
            delete: "B",
        },
        Removal {
            active: "B",
            add_at: Some(2),
            delete: "B",
        },
        Removal {
            active: "D",
            add_at: Some(4),
            delete: "D",
        },
    ]
}

fn four() -> Vec<SheetSpec> {
    vec![spec("A"), spec("B"), spec("C"), spec("D")]
}

/// The cases that save the packages of the removals, one each.
fn prepared_cases(removals: &[Removal]) -> Vec<Case> {
    removals
        .iter()
        .enumerate()
        .map(|(number, removal)| Case {
            name: "prepared".to_owned(),
            sheets: four(),
            ops: vec![
                Op::ActivateSheet {
                    sheet: removal.active.to_owned(),
                },
                Op::SaveAs {
                    format: Format::Xlsx,
                    path: format!("{DIR}/removal_{number}.xlsx"),
                    filter_options: None,
                },
            ],
            reads: vec![],
        })
        .collect()
}

/// The cases that make each removal in the oracle.
fn reference_cases(removals: &[Removal]) -> Vec<Case> {
    removals
        .iter()
        .map(|removal| {
            let mut ops = vec![Op::ActivateSheet {
                sheet: removal.active.to_owned(),
            }];
            if let Some(position) = removal.add_at {
                ops.push(Op::AddSheet {
                    name: "N".to_owned(),
                    position: u32::try_from(position).unwrap_or(0),
                });
            }
            ops.push(Op::DeleteSheet {
                sheet: removal.delete.to_owned(),
            });
            Case {
                name: "reference".to_owned(),
                sheets: four(),
                ops,
                reads: vec![],
            }
        })
        .collect()
}

fn removal_differences(aspect: SheetAspect) -> TestResult {
    let removals = removals();
    oracle::run(&prepared_cases(&removals))?.into_observed()?;
    let references = oracle::run(&reference_cases(&removals))?.into_observed()?;
    let mut opens = Vec::new();
    for (number, removal) in removals.iter().enumerate() {
        let bytes = std::fs::read(format!("{DIR}/removal_{number}.xlsx"))?;
        let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
        if let Some(position) = removal.add_at {
            apply(
                &mut workbook,
                &Operation::AddSheet {
                    name: "N".to_owned(),
                    position,
                },
            )?;
        }
        let index = workbook
            .sheets()
            .position(|view| view.name() == removal.delete)
            .ok_or("no sheet")?;
        workbook.remove_sheet(index)?;
        let path = format!("{DIR}/removed_{number}.xlsx");
        std::fs::write(&path, write_bytes(&workbook, Format::Xlsx)?)?;
        opens.push(open_case("reopened", &path));
    }
    let reopened = oracle::run(&opens)?.into_observed()?;
    let mut found = Vec::new();
    for ((want, got), removal) in references.iter().zip(&reopened).zip(&removals) {
        if let Some(difference) = sheet_differences(want, got, aspect) {
            found.push(format!(
                "active {}, add {:?}, delete {}: {difference}",
                removal.active, removal.add_at, removal.delete
            ));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_active_tab_after_adding_and_deleting_sheets_is_the_one_of_the_oracle() -> TestResult {
    removal_differences(SheetAspect::Active)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_sheets_after_adding_and_deleting_sheets_are_those_of_the_oracle() -> TestResult {
    removal_differences(SheetAspect::States)
}

/// A step on the sheets of a workbook, done in the oracle and in the model.
enum SheetStep {
    Activate(&'static str),
    Add(&'static str, usize),
    Duplicate(&'static str, usize),
    Move(&'static str, usize),
    Hide(&'static str),
    Delete(&'static str),
}

/// The step as the oracle does it, and as the model does it when it is an operation.
fn sheet_step_sides(step: &SheetStep) -> (Op, Option<Operation>) {
    let sheet_ref = |sheet: &str| -> sheetrs_ops::Refs {
        sheetrs_ops::SheetRef {
            sheet: sheet.to_owned(),
        }
        .into()
    };
    let position = |at: usize| u32::try_from(at).unwrap_or(u32::MAX);
    match *step {
        SheetStep::Activate(sheet) => (
            Op::ActivateSheet {
                sheet: sheet.to_owned(),
            },
            None,
        ),
        SheetStep::Add(name, at) => (
            Op::AddSheet {
                name: name.to_owned(),
                position: position(at),
            },
            Some(Operation::AddSheet {
                name: name.to_owned(),
                position: at,
            }),
        ),
        SheetStep::Duplicate(sheet, at) => (
            Op::DuplicateSheet {
                sheet: sheet.to_owned(),
                name: Some(format!("{sheet}2")),
                position: position(at),
            },
            Some(Operation::DuplicateSheet {
                sheet: sheet.to_owned(),
                name: Some(format!("{sheet}2")),
                position: at,
            }),
        ),
        SheetStep::Move(sheet, at) => (
            Op::MoveSheet {
                sheet: sheet.to_owned(),
                position: position(at),
            },
            Some(Operation::MoveSheet {
                sheet: sheet.to_owned(),
                position: at,
            }),
        ),
        SheetStep::Hide(sheet) => (
            Op::HideSheet {
                sheet: sheet.to_owned(),
            },
            Some(Operation::Hide {
                target: sheet_ref(sheet),
            }),
        ),
        SheetStep::Delete(sheet) => (
            Op::DeleteSheet {
                sheet: sheet.to_owned(),
            },
            Some(Operation::Delete {
                target: sheet_ref(sheet),
            }),
        ),
    }
}

/// The sequences of steps on four sheets after which the active sheet is compared.
fn sheet_step_scenarios() -> Vec<Vec<SheetStep>> {
    use SheetStep::{Activate, Add, Delete, Duplicate, Hide, Move};
    vec![
        vec![Activate("B"), Hide("B")],
        vec![Activate("A"), Hide("A")],
        vec![Activate("D"), Hide("D")],
        vec![Activate("B"), Hide("C"), Hide("B")],
        vec![Activate("B"), Hide("C"), Hide("D"), Hide("B")],
        vec![Activate("C"), Hide("A"), Hide("D"), Hide("C")],
        vec![Activate("A"), Hide("B"), Hide("A")],
        vec![Activate("D"), Hide("A"), Hide("D")],
        vec![Activate("B"), Add("N", 0)],
        vec![Activate("B"), Add("N", 2), Delete("B")],
        vec![Activate("C"), Move("C", 0)],
        vec![Activate("B"), Move("D", 0), Delete("B")],
        vec![Activate("B"), Duplicate("B", 1), Delete("B")],
        vec![Activate("C"), Move("A", 3), Hide("C")],
        vec![Activate("D"), Hide("C"), Add("N", 3), Delete("D")],
    ]
}

/// Does `steps` on `workbook` as the model does them.
fn do_sheet_steps(workbook: &mut Workbook, steps: &[SheetStep]) -> TestResult {
    for step in steps {
        match (step, sheet_step_sides(step).1) {
            (SheetStep::Activate(sheet), _) => {
                let index = workbook.find_sheet_position(sheet).ok_or("no sheet")?;
                workbook.set_active_sheet(index)?;
            }
            (_, Some(operation)) => apply(workbook, &operation)?,
            (_, None) => {}
        }
    }
    Ok(())
}

/// The name of the sheet the workbook opens on.
fn active_name(workbook: &Workbook) -> Option<String> {
    workbook
        .sheets()
        .nth(workbook.active_sheet())
        .map(|view| view.name().to_owned())
}

fn sheet_step_ops(steps: &[SheetStep]) -> Vec<Op> {
    steps.iter().map(|step| sheet_step_sides(step).0).collect()
}

/// What the oracle observes after each scenario of steps.
fn observed_after_sheet_steps(
    scenarios: &[Vec<SheetStep>],
) -> Result<Vec<Observed>, Box<dyn std::error::Error>> {
    let cases: Vec<Case> = scenarios
        .iter()
        .map(|steps| Case {
            name: "steps".to_owned(),
            sheets: four(),
            ops: sheet_step_ops(steps),
            reads: vec![],
        })
        .collect();
    Ok(oracle::run(&cases)?.into_observed()?)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn active_sheet_follows_sheet_steps() -> TestResult {
    let scenarios = sheet_step_scenarios();
    let observed = observed_after_sheet_steps(&scenarios)?;
    let mut found = Vec::new();
    for (steps, want) in scenarios.iter().zip(&observed) {
        let mut workbook = workbook_of(&["A", "B", "C", "D"])?;
        do_sheet_steps(&mut workbook, steps)?;
        if want.active_sheet != active_name(&workbook) {
            found.push(format!(
                "{:?}: oracle {:?}, model {:?}",
                sheet_step_ops(steps),
                want.active_sheet,
                active_name(&workbook)
            ));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The files that the model writes after the scenarios of steps, reopened in the oracle, compared
/// in `aspect` with what the oracle has after the same steps. The steps start from the package of
/// the four sheets that the oracle saves too; the oracle keeps no active sheet in the ODS packages
/// it saves without a view.
fn reopened_sheet_steps_differences(aspect: SheetAspect) -> TestResult {
    let scenarios = sheet_step_scenarios();
    let observed = observed_after_sheet_steps(&scenarios)?;
    let formats = [Format::Xlsx, Format::Ods];
    let prepared: Vec<Case> = formats
        .iter()
        .map(|format| Case {
            name: "prepared".to_owned(),
            sheets: four(),
            ops: vec![Op::SaveAs {
                format: *format,
                path: format!("{DIR}/active_four.{}", extension(*format)),
                filter_options: None,
            }],
            reads: vec![],
        })
        .collect();
    oracle::run(&prepared)?.into_observed()?;
    let mut found = Vec::new();
    let mut opens = Vec::new();
    let mut labels = Vec::new();
    for format in formats {
        for (number, steps) in scenarios.iter().enumerate() {
            let source = format!("{DIR}/active_four.{}", extension(format));
            let mut read = read_bytes(std::fs::read(&source)?, format)?;
            do_sheet_steps(&mut read, steps)?;
            let mut built = workbook_of(&["A", "B", "C", "D"])?;
            do_sheet_steps(&mut built, steps)?;
            for (start, workbook) in [("read", read), ("built", built)] {
                let path = format!("{DIR}/active_{start}_{number}.{}", extension(format));
                std::fs::write(&path, write_bytes(&workbook, format)?)?;
                opens.push(open_case("reopened", &path));
                labels.push((number, format!("{format:?} {start}")));
            }
        }
    }
    let reopened = oracle::run(&opens)?.into_observed()?;
    for ((number, label), got) in labels.iter().zip(&reopened) {
        let want = &observed[*number];
        if let Some(difference) = sheet_differences(want, got, aspect) {
            found.push(format!(
                "{label} {:?}: {difference}",
                sheet_step_ops(&scenarios[*number])
            ));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_active_sheet_of_files_written_after_sheet_steps_is_the_one_of_the_oracle() -> TestResult {
    reopened_sheet_steps_differences(SheetAspect::Active)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_sheets_of_files_written_after_sheet_steps_are_those_of_the_oracle() -> TestResult {
    reopened_sheet_steps_differences(SheetAspect::States)
}

/// A package of four sheets, one active, some hidden, and the sheet deleted from it.
struct Deletion {
    active: &'static str,
    hidden: &'static [&'static str],
    delete: &'static str,
}

fn deletions() -> Vec<Deletion> {
    let case = |active, hidden, delete| Deletion {
        active,
        hidden,
        delete,
    };
    vec![
        case("B", &[], "B"),
        case("A", &[], "A"),
        case("D", &[], "D"),
        case("C", &[], "A"),
        case("B", &[], "D"),
        case("D", &[], "A"),
        case("A", &[], "C"),
        case("B", &["C"], "B"),
        case("C", &["D"], "C"),
        case("B", &["C", "D"], "B"),
        case("B", &["A"], "B"),
        case("A", &["B", "C", "D"], "A"),
        case("B", &["A", "C", "D"], "B"),
        case("D", &["A", "B", "C"], "D"),
        case("C", &["A", "B", "D"], "C"),
        case("D", &["B", "C"], "D"),
        case("A", &["B", "D"], "A"),
        case("A", &["B"], "B"),
    ]
}

/// The operations that leave the sheet `active` shown and the sheets `hidden` hidden.
fn state_ops(deletion: &Deletion) -> Vec<Op> {
    let mut ops = vec![Op::ActivateSheet {
        sheet: deletion.active.to_owned(),
    }];
    ops.extend(deletion.hidden.iter().map(|sheet| Op::HideSheet {
        sheet: (*sheet).to_owned(),
    }));
    ops
}

fn deletion_differences(aspect: SheetAspect) -> TestResult {
    let deletions = deletions();
    let prepared: Vec<Case> = deletions
        .iter()
        .enumerate()
        .map(|(number, deletion)| {
            let mut ops = state_ops(deletion);
            ops.push(Op::SaveAs {
                format: Format::Xlsx,
                path: format!("{DIR}/deletion_state_{number}.xlsx"),
                filter_options: None,
            });
            Case {
                name: "prepared".to_owned(),
                sheets: four(),
                ops,
                reads: vec![],
            }
        })
        .collect();
    oracle::run(&prepared)?.into_observed()?;
    let references: Vec<Case> = deletions
        .iter()
        .map(|deletion| {
            let mut ops = state_ops(deletion);
            ops.push(Op::DeleteSheet {
                sheet: deletion.delete.to_owned(),
            });
            Case {
                name: "reference".to_owned(),
                sheets: four(),
                ops,
                reads: vec![],
            }
        })
        .collect();
    let references = oracle::run(&references)?.into_observed()?;
    let mut opens = Vec::new();
    for (number, deletion) in deletions.iter().enumerate() {
        let bytes = std::fs::read(format!("{DIR}/deletion_state_{number}.xlsx"))?;
        let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
        apply(&mut workbook, &Operation::delete_sheet(deletion.delete))?;
        let path = format!("{DIR}/deleted_state_{number}.xlsx");
        std::fs::write(&path, write_bytes(&workbook, Format::Xlsx)?)?;
        opens.push(open_case("reopened", &path));
    }
    let reopened = oracle::run(&opens)?.into_observed()?;
    let mut found = Vec::new();
    for ((want, got), deletion) in references.iter().zip(&reopened).zip(&deletions) {
        if let Some(difference) = sheet_differences(want, got, aspect) {
            found.push(format!(
                "active {}, hidden {:?}, delete {}: {difference}",
                deletion.active, deletion.hidden, deletion.delete
            ));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_shown_sheet_after_a_deletion_is_the_one_of_the_oracle() -> TestResult {
    deletion_differences(SheetAspect::Active)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_sheets_after_a_deletion_are_those_of_the_oracle() -> TestResult {
    deletion_differences(SheetAspect::States)
}

/// Four sheets that read each other with single references, runs of sheets and names.
fn reading_sheets() -> Vec<SheetSpec> {
    let sheet = |name: &str, cells: &[(&str, CellInput)]| SheetSpec {
        name: name.to_owned(),
        cells: cells
            .iter()
            .map(|(address, content)| ((*address).to_owned(), content.clone()))
            .collect(),
    };
    let text = |formula: &str| CellInput::Text(formula.to_owned());
    vec![
        sheet(
            "S1",
            &[
                ("B1", CellInput::Number(1.0)),
                ("A1", text("=$S2.B1")),
                ("A2", text("=SUM($S1.B1:$S4.B1)")),
                ("A3", text("=SUM($S2.B1:$S4.B1)")),
                ("A4", text("=SUM($S1.B1:$S3.B1)")),
                ("A5", text("=SUM($S3.B1:B3;$S4.B1)")),
                ("A6", text("=Everywhere")),
                ("A7", text("=OfThree")),
                ("A8", text("=$S3.B1+$S4.B1")),
            ],
        ),
        sheet(
            "S2",
            &[
                ("B1", CellInput::Number(5.0)),
                ("A1", text("=$S1.B1")),
                ("A2", text("=OfTwo")),
                ("A3", text("=$S3.B1")),
            ],
        ),
        sheet(
            "S3",
            &[
                ("B1", CellInput::Number(10.0)),
                ("A1", text("=OfThree")),
                ("A2", text("=$S2.B1")),
                ("A3", text("=SUM($S1.B1:$S4.B1)")),
            ],
        ),
        sheet(
            "S4",
            &[
                ("B1", CellInput::Number(20.0)),
                ("A1", text("=$S3.B1")),
                ("A2", text("=OfFour")),
            ],
        ),
    ]
}

fn name_op(name: &str, expression: &str, sheet: Option<&str>) -> Op {
    Op::AddName {
        name: name.to_owned(),
        expression: expression.to_owned(),
        sheet: sheet.map(str::to_owned),
    }
}

fn reading_names() -> Vec<Op> {
    vec![
        name_op("Everywhere", "$S1.$B$1:$S4.$B$1", None),
        name_op("OfTwo", "$S3.$B$1", Some("S2")),
        name_op("OfThree", "$S2.$B$1", Some("S3")),
        name_op("OfFour", "$S4.$B$1", Some("S4")),
    ]
}

fn reading_reads() -> Vec<sheetrs_testkit::case::Read> {
    let read = |sheet: &str, range: &str| sheetrs_testkit::case::Read {
        sheet: sheet.to_owned(),
        range: range.to_owned(),
    };
    vec![
        read("S1", "A1:A8"),
        read("S2", "A1:A3"),
        read("S3", "A1:A3"),
        read("S4", "A1:A2"),
    ]
}

/// A case that opens `path`, calculates every formula and observes the cells the sheets above
/// have, the names and the sheets.
fn reading_case(
    name: &str,
    path: &str,
    delete: Option<&str>,
    saved: Option<(Format, &str)>,
) -> Case {
    let mut ops = vec![Op::Open {
        path: path.to_owned(),
        filter: None,
    }];
    if let Some(sheet) = delete {
        ops.push(Op::DeleteSheet {
            sheet: sheet.to_owned(),
        });
    }
    if let Some((format, saved)) = saved {
        ops.push(Op::SaveAs {
            format,
            path: saved.to_owned(),
            filter_options: None,
        });
        ops.push(Op::Open {
            path: saved.to_owned(),
            filter: None,
        });
    }
    ops.push(Op::RecalculateHard);
    Case {
        name: name.to_owned(),
        sheets: vec![spec("Dummy")],
        ops,
        reads: Vec::new(),
    }
}

/// What of a workbook after a deleted sheet a comparison looks at.
#[derive(Clone, Copy)]
enum Deleted {
    /// The sheets and the one that the workbook shows.
    Sheets,
    /// The names.
    Names,
    /// The cells that the sheets that remain read.
    Cells,
}

fn package_deletion(aspect: Deleted) -> TestResult {
    let found = package_deletion_differences(Format::Xlsx, aspect)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_sheets_of_a_package_with_a_deleted_sheet_are_those_of_the_oracle() -> TestResult {
    package_deletion(Deleted::Sheets)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_names_of_a_package_with_a_deleted_sheet_are_those_of_the_oracle() -> TestResult {
    package_deletion(Deleted::Names)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_results_of_a_package_with_a_deleted_sheet_are_those_of_the_oracle() -> TestResult {
    package_deletion(Deleted::Cells)
}

/// The formulas of the cells and the names of a workbook, written in the grammar of the workbook
/// in the shape that reading and writing a formula gives.
fn formulas_and_names(workbook: &Workbook) -> Vec<String> {
    use sheetrs_core::FormulaRef;
    use sheetrs_formula::{Context, Dialect, parse_name, print};
    let canonical = |text: &str| {
        let body = text.strip_prefix("of:=").unwrap_or(text);
        sheetrs_formula::parse(body, Dialect::OpenFormula, Context::default()).map_or_else(
            |_| body.to_owned(),
            |expression| print(&expression, Dialect::OpenFormula),
        )
    };
    let mut found = Vec::new();
    for view in workbook.sheets() {
        for (pos, cell) in view.cells_by_column() {
            if let Some(FormulaRef::Text(text)) = cell.formula {
                found.push(format!(
                    "{}!{},{}: {}",
                    view.name(),
                    pos.row,
                    pos.col,
                    canonical(text)
                ));
            }
        }
    }
    let sheets: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    for name in workbook.names() {
        let expression = parse_name(&name.expression, Dialect::OpenFormula, Context::default())
            .map_or_else(
                |_| name.expression.clone(),
                |parsed| print(&parsed, Dialect::OpenFormula),
            );
        found.push(format!(
            "name {} of {:?}: {expression}",
            name.name,
            name.scope.map(|scope| sheets[scope].clone())
        ));
    }
    found.sort();
    found
}

/// The ODS file that the oracle saves after deleting a sheet is read by the model, and its
/// formulas, or its names when `names`, are those that the model has after deleting the same sheet.
fn ods_deletion_differences(names: bool) -> TestResult {
    let input = format!("{DIR}/deletion_in.ods");
    let mut ops = reading_names();
    ops.push(Op::SaveAs {
        format: Format::Ods,
        path: input.clone(),
        filter_options: None,
    });
    oracle::run(&[Case {
        name: "prepared".to_owned(),
        sheets: reading_sheets(),
        ops,
        reads: vec![],
    }])?
    .into_observed()?;
    let bytes = std::fs::read(&input)?;
    let sheets = ["S1", "S2", "S3", "S4"];
    let saved = |number: usize| format!("{DIR}/deletion_ref_{number}.ods");
    let references: Vec<Case> = sheets
        .iter()
        .enumerate()
        .map(|(number, deleted)| {
            let mut case = reading_case("reference", &input, Some(deleted), None);
            case.ops.push(Op::SaveAs {
                format: Format::Ods,
                path: saved(number),
                filter_options: None,
            });
            case
        })
        .collect();
    oracle::run(&references)?.into_observed()?;
    let mut found = Vec::new();
    for (number, deleted) in sheets.iter().enumerate() {
        let mut ours = read_bytes(bytes.clone(), Format::Ods)?;
        apply(&mut ours, &Operation::delete_sheet(deleted))?;
        let theirs = read_bytes(std::fs::read(saved(number))?, Format::Ods)?;
        let (ours, theirs) = (formulas_and_names(&ours), formulas_and_names(&theirs));
        assert!(
            theirs.len() > 4,
            "the file of the oracle has formulas and names"
        );
        let wanted = |line: &String| line.starts_with("name ") == names;
        let ours: Vec<String> = ours.into_iter().filter(wanted).collect();
        let theirs: Vec<String> = theirs.into_iter().filter(wanted).collect();
        if ours != theirs {
            found.push(format!(
                "delete {deleted}:\n  oracle {theirs:#?}\n  ours   {ours:#?}"
            ));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn ods_formulas_after_a_deletion_are_those_of_the_oracle() -> TestResult {
    ods_deletion_differences(false)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn ods_names_after_a_deletion_are_those_of_the_oracle() -> TestResult {
    ods_deletion_differences(true)
}

/// What differs, in what `aspect` says, between the file that the model writes after deleting each
/// sheet of a file the oracle saved, and the file that the oracle saves after deleting the same
/// sheet from it.
fn package_deletion_differences(
    format: Format,
    aspect: Deleted,
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let extension = extension(format);
    let input = format!("{DIR}/deletion_in.{extension}");
    let mut ops = reading_names();
    ops.push(Op::SaveAs {
        format,
        path: input.clone(),
        filter_options: None,
    });
    oracle::run(&[Case {
        name: "prepared".to_owned(),
        sheets: reading_sheets(),
        ops,
        reads: vec![],
    }])?
    .into_observed()?;
    let bytes = std::fs::read(&input)?;
    let sheets = ["S1", "S2", "S3", "S4"];
    let reads_of = |remaining: &[&str]| -> Vec<sheetrs_testkit::case::Read> {
        reading_reads()
            .into_iter()
            .filter(|read| remaining.contains(&read.sheet.as_str()))
            .collect()
    };
    let mut references = Vec::new();
    let mut opens = Vec::new();
    for (number, deleted) in sheets.iter().enumerate() {
        let remaining: Vec<&str> = sheets.iter().copied().filter(|s| s != deleted).collect();
        let saved = format!("{DIR}/deletion_ref_{number}.{extension}");
        let mut reference =
            reading_case("reference", &input, Some(deleted), Some((format, &saved)));
        reference.reads = reads_of(&remaining);
        references.push(reference);
        let mut workbook = read_bytes(bytes.clone(), format)?;
        apply(&mut workbook, &Operation::delete_sheet(deleted))?;
        let path = format!("{DIR}/deletion_ours_{number}.{extension}");
        std::fs::write(&path, write_bytes(&workbook, format)?)?;
        let mut ours = reading_case("reopened", &path, None, None);
        ours.reads = reads_of(&remaining);
        opens.push(ours);
    }
    let references = oracle::run(&references)?.into_observed()?;
    let reopened = oracle::run(&opens)?.into_observed()?;
    assert!(
        references
            .iter()
            .all(|observed| !observed.named_ranges.is_empty()
                && observed.reads.iter().all(|read| !read.cells.is_empty())),
        "the oracle observed names and cells in every case"
    );
    let mut found = Vec::new();
    for ((want, got), deleted) in references.iter().zip(&reopened).zip(sheets) {
        if matches!(aspect, Deleted::Sheets)
            && (want.active_sheet != got.active_sheet || sheet_states(want) != sheet_states(got))
        {
            found.push(format!(
                "delete {deleted}: sheets: oracle {:?} {:?}, reopened {:?} {:?}",
                want.active_sheet,
                sheet_states(want),
                got.active_sheet,
                sheet_states(got)
            ));
        }
        if matches!(aspect, Deleted::Names) && want.named_ranges != got.named_ranges {
            found.push(format!(
                "delete {deleted}: names: oracle {:?}, reopened {:?}",
                want.named_ranges, got.named_ranges
            ));
        }
        if matches!(aspect, Deleted::Cells) {
            for (want_read, got_read) in want.reads.iter().zip(&got.reads) {
                for (row, (a, b)) in want_read.cells.iter().zip(&got_read.cells).enumerate() {
                    if a != b {
                        found.push(format!(
                            "delete {deleted}: {} row {row}: oracle {a:?}, reopened {b:?}",
                            want_read.sheet
                        ));
                    }
                }
            }
        }
    }
    Ok(found)
}

/// What a scenario of the clipboard does with whole lines: the range that is copied or cut and the
/// cell where it is pasted.
struct SizeScenario {
    name: &'static str,
    cut: bool,
    from: &'static str,
    to: &'static str,
}

const fn scenario(
    name: &'static str,
    cut: bool,
    from: &'static str,
    to: &'static str,
) -> SizeScenario {
    SizeScenario {
        name,
        cut,
        from,
        to,
    }
}

/// The reference of the model for the range of the oracle `range`: rows (`3:3`), columns (`C:C`)
/// or cells (`C1:C3`).
fn model_range(range: &str) -> Result<sheetrs_ops::Refs, Box<dyn std::error::Error>> {
    let (from, to) = range.split_once(':').ok_or("a range")?;
    let sheet = "S1".to_owned();
    Ok(if from.chars().all(|c| c.is_ascii_digit()) {
        let (a, b) = (from.parse::<u32>()?, to.parse::<u32>()?);
        sheetrs_ops::RowsRef {
            sheet,
            first: a - 1,
            count: b - a + 1,
        }
        .into()
    } else if from.chars().all(|c| c.is_ascii_uppercase()) {
        let (a, b) = (at(&format!("{from}1"))?.col, at(&format!("{to}1"))?.col);
        sheetrs_ops::ColumnsRef {
            sheet,
            first: a,
            count: b - a + 1,
        }
        .into()
    } else {
        sheetrs_ops::CellsRef {
            sheet,
            first: at(from)?,
            last: at(to)?,
        }
        .into()
    })
}

/// The model after the steps of `scenario`, from the starting sizes.
fn sized_after(scenario: &SizeScenario) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = starting_workbook()?;
    let target = model_range(scenario.from)?;
    let clipboard = sheetrs_ops::Clipboard::new();
    let taken = if scenario.cut {
        Operation::Cut { target }
    } else {
        Operation::Copy { target }
    };
    sheetrs_ops::apply(&mut workbook, &taken, sheetrs_ops::Clock::Local, &clipboard)?;
    let corner = at(scenario.to)?;
    let pasted = Operation::Paste {
        target: sheetrs_ops::CellsRef {
            sheet: "S1".to_owned(),
            first: corner,
            last: corner,
        }
        .into(),
    };
    sheetrs_ops::apply(
        &mut workbook,
        &pasted,
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    Ok(workbook)
}

/// The lines where the sizes of the model differ from those of the oracle. A line without a size
/// of its own has the size of the second line, which nothing touches.
fn size_differences(
    name: &str,
    workbook: &Workbook,
    state: &sheetrs_testkit::case::SheetState,
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let mut found = Vec::new();
    for (kind, sizes, rows) in [
        ("column", &state.column_widths, false),
        ("row", &state.row_heights, true),
    ] {
        let default = f64::from(*sizes.get(1).ok_or("no sizes")?);
        for (line, size) in sizes.iter().enumerate() {
            let index = u32::try_from(line)?;
            let attrs = if rows {
                view.row_attrs_at(index)
            } else {
                view.column_attrs_at(index)
            };
            let ours = attrs
                .and_then(|attrs| attrs.size)
                .map_or(default, |size| size.in_points() * 2540.0 / 72.0);
            if (ours - f64::from(*size)).abs() >= 1.5 {
                found.push(format!(
                    "{name}: {kind} {line}: oracle {size}, ours {ours:.0}"
                ));
            }
        }
    }
    Ok(found)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn copying_whole_lines_carries_their_sizes() -> TestResult {
    let scenarios = [
        scenario("column", false, "C:C", "H1"),
        scenario("columns", false, "E:F", "H1"),
        scenario("cut_column", true, "C:C", "H1"),
        scenario("over_a_sized_column", false, "C:C", "E1"),
        scenario("default_over_a_sized_column", false, "D:D", "E1"),
        scenario("row", false, "3:3", "A12"),
        scenario("rows", false, "5:6", "A12"),
        scenario("cut_row", true, "3:3", "A12"),
        scenario("cells", false, "C1:C3", "H1"),
    ];
    let cases: Vec<Case> = scenarios
        .iter()
        .map(|scenario| {
            let (sheet, range) = ("S1".to_owned(), scenario.from.to_owned());
            let mut ops = starting_ops();
            ops.push(if scenario.cut {
                Op::Cut {
                    sheet: sheet.clone(),
                    range,
                }
            } else {
                Op::Copy {
                    sheet: sheet.clone(),
                    range,
                }
            });
            ops.push(Op::Paste {
                sheet,
                cell: scenario.to.to_owned(),
            });
            Case {
                name: format!("sizes_{}", scenario.name),
                sheets: vec![spec("S1")],
                ops,
                reads: vec![],
            }
        })
        .collect();
    let observed = oracle::run(&cases)?.into_observed()?;
    let mut found = Vec::new();
    for (scenario, observed) in scenarios.iter().zip(&observed) {
        let state = observed.sheets.first().ok_or("no sheet")?;
        found.extend(size_differences(
            scenario.name,
            &sized_after(scenario)?,
            state,
        )?);
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The style each cell of `A1:H14` shows: its own, or the one of its column.
fn shown_styles(
    workbook: &Workbook,
) -> Result<Vec<(String, CellStyle)>, Box<dyn std::error::Error>> {
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let mut shown = Vec::new();
    for row in 0..14 {
        for col in 0..8 {
            let pos = CellPos { row, col };
            let number = view
                .style_at(pos)
                .or_else(|| view.column_attrs_at(col).and_then(|attrs| attrs.style));
            let style = number
                .and_then(|number| workbook.cell_styles().get(number as usize))
                .cloned()
                .unwrap_or_default();
            shown.push((
                format!("{}{}", char::from(b'A' + u8::try_from(col)?), row + 1),
                style,
            ));
        }
    }
    Ok(shown)
}

/// A workbook with a format in `B2`, a background in `B3`, a text color in `C4` and `A1`, and a
/// format on the whole columns `A` and `E`.
fn styled_workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let red = Some(Rgb(0x00ff_0000));
    let format = workbook.style_for(CellStyle::with_format("0.00"));
    let background = workbook.style_for(CellStyle {
        background: red,
        ..CellStyle::default()
    });
    let color = workbook.style_for(CellStyle {
        font_color: red,
        ..CellStyle::default()
    });
    let percent = workbook.style_for(CellStyle::with_format("0%"));
    let mut builder = workbook.sheet_builder("S1");
    for (address, content) in &spec("S1").cells {
        if let CellInput::Number(number) = content {
            builder.set(
                at(address)?,
                &Cell {
                    value: Value::Number(*number),
                    formula: None,
                    stale: false,
                },
            )?;
        }
    }
    builder.set_cell_style(at("B2")?, format);
    builder.set_cell_style(at("B3")?, background);
    builder.set_cell_style(at("C4")?, color);
    builder.set_cell_style(at("A1")?, color);
    let attrs = LineAttrs {
        visibility: LineVisibility::Shown,
        size: None,
        custom: false,
        style: Some(percent),
        extra: String::new(),
    };
    builder.set_column_attrs(0, 0, &attrs);
    builder.set_column_attrs(4, 4, &attrs);
    builder.finish();
    Ok(workbook)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn new_lines_take_the_styles_of_the_oracle() -> TestResult {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&styled_workbook()?, &mut bytes)?;
    let bytes = bytes.into_inner();
    let source = format!("{DIR}/lines_styles_source.xlsx");
    std::fs::write(&source, &bytes)?;
    let cases = [
        ("row_inside", true, 2, 2, "3:4"),
        ("row_first", true, 0, 1, "1:1"),
        ("row_after_last", true, 4, 1, "5:5"),
        ("column_inside", false, 2, 2, "C:D"),
        ("column_first", false, 0, 1, "A:A"),
        ("column_after_styled", false, 5, 1, "F:F"),
        ("column_at_styled", false, 4, 1, "E:E"),
    ];
    for (label, rows, first, count, text) in cases {
        let saved = format!("{DIR}/lines_styles_{label}.xlsx");
        let sheet = "S1".to_owned();
        let theirs = if rows {
            Op::AddRows {
                sheet,
                rows: text.to_owned(),
            }
        } else {
            Op::AddColumns {
                sheet,
                columns: text.to_owned(),
            }
        };
        oracle::run(&[Case {
            name: label.to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells: BTreeMap::new(),
            }],
            ops: vec![
                Op::Open {
                    path: source.clone(),
                    filter: None,
                },
                theirs,
                Op::SaveAs {
                    format: Format::Xlsx,
                    path: saved.clone(),
                    filter_options: None,
                },
            ],
            reads: vec![],
        }])?
        .into_observed()?;
        let theirs = sheetrs_xlsx::read(Cursor::new(std::fs::read(saved)?))?;
        let mut ours = sheetrs_xlsx::read(Cursor::new(bytes.clone()))?;
        let change = if rows {
            ops::insert_rows("S1", first..first + count)
        } else {
            ops::insert_columns("S1", first..first + count)
        };
        apply(&mut ours, &change)?;
        assert_eq!(shown_styles(&ours)?, shown_styles(&theirs)?, "{label}");
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_column_styles_of_an_ods_end_with_their_columns_in_the_oracle() -> TestResult {
    let workbook = styled_workbook()?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let source = format!("{DIR}/lines_styles_source.ods");
    std::fs::write(&source, bytes.into_inner())?;
    let saved = format!("{DIR}/lines_styles_of_ods.xlsx");
    oracle::run(&[Case {
        name: "ods".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: vec![
            Op::Open {
                path: source,
                filter: None,
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: saved.clone(),
                filter_options: None,
            },
        ],
        reads: vec![],
    }])?
    .into_observed()?;
    let theirs = sheetrs_xlsx::read(Cursor::new(std::fs::read(saved)?))?;
    assert_eq!(shown_styles(&theirs)?, shown_styles(&workbook)?);
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_row_styles_of_an_ods_stay_in_their_rows_in_the_oracle() -> TestResult {
    let mut workbook = Workbook::new();
    let percent = workbook.style_for(CellStyle::with_format("0%"));
    let fixed = workbook.style_for(CellStyle::with_format("0.00"));
    let mut builder = workbook.sheet_builder("S1");
    for (address, style) in [
        ("A1", None),
        ("B2", Some(fixed)),
        ("C2", None),
        ("B4", None),
    ] {
        let cell = Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        };
        builder.set(at(address)?, &cell)?;
        if let Some(style) = style {
            builder.set_cell_style(at(address)?, style);
        }
    }
    let attrs = LineAttrs {
        visibility: LineVisibility::Shown,
        size: None,
        custom: false,
        style: Some(percent),
        extra: String::new(),
    };
    builder.set_row_run(1, 1, &attrs);
    builder.set_row_run(5, 6, &attrs);
    builder.finish();
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let source = format!("{DIR}/lines_row_styles_source.ods");
    std::fs::write(&source, bytes.into_inner())?;
    let saved = format!("{DIR}/lines_row_styles.xlsx");
    oracle::run(&[Case {
        name: "rows".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: vec![
            Op::Open {
                path: source,
                filter: None,
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: saved.clone(),
                filter_options: None,
            },
        ],
        reads: vec![],
    }])?
    .into_observed()?;
    let theirs = sheetrs_xlsx::read(Cursor::new(std::fs::read(saved)?))?;
    let expected: Vec<(String, CellStyle)> = shown_styles(&workbook)?
        .into_iter()
        .map(|(address, style)| {
            let row = address[1..].parse::<u32>().unwrap_or(0);
            if address != "B2" && [2, 6, 7].contains(&row) {
                (address, CellStyle::with_format("0%"))
            } else {
                (address, style)
            }
        })
        .collect();
    assert_eq!(shown_styles(&theirs)?, expected);
    Ok(())
}

/// Copies or cuts the range of `case` and pastes it, as the oracle is asked to.
fn move_block(workbook: &mut Workbook, case: &SizeScenario) -> TestResult {
    let clipboard = sheetrs_ops::Clipboard::new();
    let target = model_range(case.from)?;
    let taken = if case.cut {
        Operation::Cut { target }
    } else {
        Operation::Copy { target }
    };
    sheetrs_ops::apply(workbook, &taken, sheetrs_ops::Clock::Local, &clipboard)?;
    let target = if case.to.contains(':') {
        model_range(case.to)?
    } else {
        let corner = at(case.to)?;
        sheetrs_ops::CellsRef {
            sheet: "S1".to_owned(),
            first: corner,
            last: corner,
        }
        .into()
    };
    let pasted = Operation::Paste { target };
    sheetrs_ops::apply(workbook, &pasted, sheetrs_ops::Clock::Local, &clipboard)?;
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn copy_and_cut_carry_the_styles_of_lines_in_the_oracle() -> TestResult {
    let mut workbook = Workbook::new();
    let percent = workbook.style_for(CellStyle::with_format("0%"));
    let fixed = workbook.style_for(CellStyle::with_format("0.00"));
    let mut builder = workbook.sheet_builder("S1");
    for address in ["A1", "B2", "E5", "A10", "C10"] {
        let cell = Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        };
        builder.set(at(address)?, &cell)?;
    }
    let attrs = |style| LineAttrs {
        visibility: LineVisibility::Shown,
        size: None,
        custom: false,
        style: Some(style),
        extra: String::new(),
    };
    builder.set_row_run(1, 1, &attrs(percent));
    builder.set_column_attrs(4, 4, &attrs(fixed));
    builder.finish();
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    let bytes = bytes.into_inner();
    let source = format!("{DIR}/lines_paste_source.xlsx");
    std::fs::write(&source, &bytes)?;
    let scenarios = [
        scenario("copy_from_row", false, "A2:C2", "A6"),
        scenario("cut_from_row", true, "A2:C2", "A6"),
        scenario("copy_from_column", false, "E4:E6", "G4"),
        scenario("cut_from_column", true, "E4:E6", "G4"),
        scenario("plain_over_row", false, "A10:C10", "A2"),
        scenario("plain_over_column", false, "A10:C10", "D5"),
        scenario("column_over_row", false, "E1:E3", "B1"),
    ];
    let mut found = Vec::new();
    for case in &scenarios {
        let saved = format!("{DIR}/lines_paste_{}.xlsx", case.name);
        let (sheet, range) = ("S1".to_owned(), case.from.to_owned());
        let taken = if case.cut {
            Op::Cut {
                sheet: sheet.clone(),
                range,
            }
        } else {
            Op::Copy {
                sheet: sheet.clone(),
                range,
            }
        };
        oracle::run(&[Case {
            name: case.name.to_owned(),
            sheets: vec![SheetSpec {
                name: sheet.clone(),
                cells: BTreeMap::new(),
            }],
            ops: vec![
                Op::Open {
                    path: source.clone(),
                    filter: None,
                },
                taken,
                Op::Paste {
                    sheet,
                    cell: case.to.to_owned(),
                },
                Op::SaveAs {
                    format: Format::Xlsx,
                    path: saved.clone(),
                    filter_options: None,
                },
            ],
            reads: vec![],
        }])?
        .into_observed()?;
        let theirs = sheetrs_xlsx::read(Cursor::new(std::fs::read(saved)?))?;
        let mut ours = sheetrs_xlsx::read(Cursor::new(bytes.clone()))?;
        move_block(&mut ours, case)?;
        let formats = |workbook| -> Result<Vec<(String, String)>, Box<dyn std::error::Error>> {
            Ok(shown_styles(workbook)?
                .into_iter()
                .map(|(address, style)| (address, style.number_format.to_string()))
                .collect())
        };
        let differences: Vec<String> = formats(&ours)?
            .into_iter()
            .zip(formats(&theirs)?)
            .filter(|(ours, theirs)| ours.1 != theirs.1)
            .map(|(ours, theirs)| format!("{} ours {} oracle {}", ours.0, ours.1, theirs.1))
            .collect();
        if !differences.is_empty() {
            found.push(format!("{}: {}", case.name, differences.join(", ")));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn deleted_columns_leave_the_row_styles_of_the_oracle() -> TestResult {
    let mut workbook = Workbook::new();
    let percent = workbook.style_for(CellStyle::with_format("0%"));
    let mut builder = workbook.sheet_builder("S1");
    for address in ["A1", "B2", "D5"] {
        let cell = Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        };
        builder.set(at(address)?, &cell)?;
    }
    let attrs = LineAttrs {
        style: Some(percent),
        ..LineAttrs::default()
    };
    builder.set_row_run(1, 1, &attrs);
    builder.finish();
    let merged = {
        let mut workbook = workbook.clone();
        let areas = (at("F1")?, at("G1")?);
        workbook.add_merged_areas(0, [areas].into_iter())?;
        workbook
    };
    let to_the_end = {
        let mut workbook = workbook.clone();
        let fixed = workbook.style_for(CellStyle::with_format("0.00"));
        let attrs = LineAttrs {
            style: Some(fixed),
            ..LineAttrs::default()
        };
        workbook.replace_column_attrs(0, 5, sheetrs_core::MAX_COLS - 1, &attrs)?;
        workbook
    };
    let every_column = {
        let mut workbook = workbook.clone();
        let fixed = workbook.style_for(CellStyle::with_format("0.00"));
        let attrs = LineAttrs {
            style: Some(fixed),
            ..LineAttrs::default()
        };
        workbook.replace_column_attrs(0, 0, sheetrs_core::MAX_COLS - 1, &attrs)?;
        workbook
    };
    for (label, source_of, first, count, text) in [
        ("one", &workbook, 1, 1, "B:B"),
        ("several", &workbook, 1, 3, "B:D"),
        ("after_content", &workbook, 5, 1, "F:F"),
        ("after_merge", &merged, 1, 1, "B:B"),
        ("column_style_to_the_end", &to_the_end, 1, 1, "B:B"),
        ("style_on_every_column", &every_column, 1, 1, "B:B"),
        ("past_content_of_styled_columns", &to_the_end, 9, 1, "J:J"),
    ] {
        let bytes = write_bytes(source_of, Format::Xlsx)?;
        let source = format!("{DIR}/lines_delete_source_{label}.xlsx");
        std::fs::write(&source, &bytes)?;
        let saved = format!("{DIR}/lines_delete_{label}.xlsx");
        oracle::run(&[Case {
            name: label.to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells: BTreeMap::new(),
            }],
            ops: vec![
                Op::Open {
                    path: source.clone(),
                    filter: None,
                },
                Op::DeleteColumns {
                    sheet: "S1".to_owned(),
                    columns: text.to_owned(),
                },
                Op::SaveAs {
                    format: Format::Xlsx,
                    path: saved.clone(),
                    filter_options: None,
                },
            ],
            reads: vec![],
        }])?
        .into_observed()?;
        let theirs = sheetrs_xlsx::read(Cursor::new(std::fs::read(saved)?))?;
        let mut ours = sheetrs_xlsx::read(Cursor::new(bytes.clone()))?;
        apply(&mut ours, &ops::delete_columns("S1", first..first + count))?;
        assert_eq!(shown_styles(&ours)?, shown_styles(&theirs)?, "{label}");
    }
    Ok(())
}

/// The number format that each cell of the rows `rows` shows in the first columns and the last.
fn formats_of_rows(
    workbook: &Workbook,
    rows: &[u32],
) -> Result<Vec<Vec<String>>, Box<dyn std::error::Error>> {
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    Ok(rows
        .iter()
        .map(|row| {
            (0..13)
                .chain([100, sheetrs_core::MAX_COLS - 1])
                .map(|col| {
                    let pos = CellPos { row: *row, col };
                    view.style_at(pos)
                        .and_then(|number| workbook.cell_styles().get(number as usize))
                        .map_or_else(
                            || "General".to_owned(),
                            |style| style.number_format.to_string(),
                        )
                })
                .collect()
        })
        .collect())
}

/// A workbook with a value in `A1`, `B8`, `F9` and `extra`, and the number formats `formats` in
/// the rows `8`, `9`, `11` and `12`.
fn rows_workbook(
    formats: [Option<&str>; 4],
    extra: &str,
    held: Held,
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let past = workbook.style_for(CellStyle::with_format("0.000"));
    let far = at("J30")?;
    let styles: Vec<Option<u32>> = formats
        .iter()
        .map(|format| format.map(|format| workbook.style_for(CellStyle::with_format(format))))
        .collect();
    let mut builder = workbook.sheet_builder("S1");
    for address in ["A1", "B8", "F9", extra] {
        let cell = Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        };
        builder.set(at(address)?, &cell)?;
    }
    for (row, style) in [7, 8, 10, 11].into_iter().zip(styles) {
        if style.is_some() {
            let attrs = LineAttrs {
                style,
                ..LineAttrs::default()
            };
            builder.set_row_run(row, row, &attrs);
        }
    }
    match held {
        Held::Nothing => {}
        Held::Note => builder.set_note(
            far,
            sheetrs_core::CellNote {
                paragraphs: vec!["n".to_owned()],
                ..sheetrs_core::CellNote::default()
            },
        ),
        Held::Validation => builder.add_validation(sheetrs_core::Validation {
            first: "1".to_owned(),
            ..sheetrs_core::Validation::new(vec![(far, far)], sheetrs_core::ValidationKind::Whole)
        }),
        Held::Condition => builder.add_conditional_format(sheetrs_core::ConditionalFormat {
            areas: vec![(far, far)],
            entries: vec![sheetrs_core::ConditionalEntry::Condition {
                operator: sheetrs_core::ConditionOperator::Greater,
                first: "1".to_owned(),
                second: String::new(),
                style: None,
            }],
        }),
        Held::ColumnsStyled => {
            let attrs = LineAttrs {
                style: Some(past),
                ..LineAttrs::default()
            };
            builder.set_column_attrs(5, sheetrs_core::MAX_COLS - 1, &attrs);
        }
    }
    builder.finish();
    Ok(workbook)
}

/// What a sheet of [`rows_workbook`] holds besides its cells and row styles.
#[derive(Clone, Copy)]
enum Held {
    Nothing,
    Note,
    Validation,
    Condition,
    ColumnsStyled,
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn whole_rows_carry_the_styles_of_the_columns_the_oracle_holds() -> TestResult {
    let percent = Some("0%");
    let fixed = Some("0.00");
    let cases = [
        (
            "plain_over_styled",
            [None, None, percent, percent],
            "B1",
            false,
        ),
        (
            "styled_over_styled",
            [fixed, None, percent, percent],
            "B1",
            false,
        ),
        (
            "styled_over_far",
            [fixed, None, percent, percent],
            "J11",
            false,
        ),
        ("cut_styled", [fixed, percent, None, None], "B1", true),
    ];
    let plain = [fixed, None, percent, percent];
    let cases = cases
        .into_iter()
        .map(|(label, formats, extra, cut)| (label, formats, extra, cut, Held::Nothing, "A11"))
        .chain([
            ("note", plain, "B1", false, Held::Note, "A11"),
            ("validation", plain, "B1", false, Held::Validation, "A11"),
            ("condition", plain, "B1", false, Held::Condition, "A11"),
            ("columns", plain, "B1", false, Held::ColumnsStyled, "A11"),
            ("repeated", plain, "B1", false, Held::Nothing, "11:14"),
        ]);
    for (label, formats, extra, cut, held, to) in cases {
        let workbook = rows_workbook(formats, extra, held)?;
        let bytes = write_bytes(&workbook, Format::Xlsx)?;
        let source = format!("{DIR}/lines_rows_source_{label}.xlsx");
        std::fs::write(&source, &bytes)?;
        let saved = format!("{DIR}/lines_rows_{label}.ods");
        let sheet = "S1".to_owned();
        let range = "8:9".to_owned();
        let taken = if cut {
            Op::Cut {
                sheet: sheet.clone(),
                range,
            }
        } else {
            Op::Copy {
                sheet: sheet.clone(),
                range,
            }
        };
        oracle::run(&[Case {
            name: label.to_owned(),
            sheets: vec![SheetSpec {
                name: sheet.clone(),
                cells: BTreeMap::new(),
            }],
            ops: vec![
                Op::Open {
                    path: source,
                    filter: None,
                },
                taken,
                Op::Paste {
                    sheet,
                    cell: to.to_owned(),
                },
                Op::SaveAs {
                    format: Format::Ods,
                    path: saved.clone(),
                    filter_options: None,
                },
            ],
            reads: vec![],
        }])?
        .into_observed()?;
        let theirs = sheetrs_ods::read(Cursor::new(std::fs::read(saved)?))?;
        let mut ours = sheetrs_xlsx::read(Cursor::new(bytes))?;
        move_block(&mut ours, &scenario("rows", cut, "8:9", to))?;
        let rows = [7, 8, 10, 11, 12, 13];
        assert_eq!(
            formats_of_rows(&ours, &rows)?,
            formats_of_rows(&theirs, &rows)?,
            "{label}"
        );
    }
    Ok(())
}

/// The references of the automatic filter and of the links of the first sheet of the XLSX `bytes`.
fn filter_and_links(bytes: Vec<u8>) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut xml = String::new();
    std::io::Read::read_to_string(
        &mut zip::ZipArchive::new(Cursor::new(bytes))?.by_name("xl/worksheets/sheet1.xml")?,
        &mut xml,
    )?;
    let mut found = Vec::new();
    for tag in ["<autoFilter ", "<hyperlink "] {
        for element in xml.split(tag).skip(1) {
            let element = element.split('>').next().unwrap_or_default();
            let at = element.split("ref=\"").nth(1).ok_or("no reference")?;
            found.push(format!("{tag}{}", at.split('"').next().unwrap_or_default()));
        }
    }
    Ok(found)
}

/// Runs `observe_frame_links.py` into `directory`, on the workbook `source` if one is given, and
/// does each of its operations.
fn frame_cases(
    directory: &str,
    source: Option<&str>,
) -> Result<Vec<FrameCase>, Box<dyn std::error::Error>> {
    let script = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../sheetrs-testkit/oracle/observe_frame_links.py"
    );
    let status = std::process::Command::new("python3")
        .args([script, directory])
        .args(source)
        .status()?;
    assert!(status.success(), "{status}");
    let mut cases = Vec::new();
    for line in std::fs::read_to_string(format!("{directory}/cases.tsv"))?.lines() {
        let [label, operation, first, count] = line.split('\t').collect::<Vec<_>>()[..] else {
            return Err(format!("unreadable case: {line}").into());
        };
        let (first, count): (u32, u32) = (first.parse()?, count.parse()?);
        let before = std::fs::read(format!("{directory}/{label}_before.xlsx"))?;
        let mut ours = sheetrs_xlsx::read(Cursor::new(before))?;
        let sheet = ours.sheets().next().ok_or("no sheet")?.name().to_owned();
        let change = match operation {
            "insert_rows" => ops::insert_rows(&sheet, first..first + count),
            "insert_columns" => ops::insert_columns(&sheet, first..first + count),
            "delete_rows" => ops::delete_rows(&sheet, first..first + count),
            "delete_columns" => ops::delete_columns(&sheet, first..first + count),
            other => return Err(format!("unknown operation: {other}").into()),
        };
        apply(&mut ours, &change)?;
        cases.push(FrameCase {
            label: label.to_owned(),
            ours: write_bytes(&ours, Format::Xlsx)?,
            theirs: std::fs::read(format!("{directory}/{label}_after.xlsx"))?,
        });
    }
    Ok(cases)
}

/// The XLSX that each side writes after the operation `label`.
struct FrameCase {
    label: String,
    ours: Vec<u8>,
    theirs: Vec<u8>,
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn inserted_and_deleted_lines_move_filters_and_links_as_the_oracle_moves_them() -> TestResult {
    for case in frame_cases(&format!("{DIR}/frame_links"), None)? {
        assert_eq!(
            filter_and_links(case.ours)?,
            filter_and_links(case.theirs)?,
            "{}",
            case.label
        );
    }
    Ok(())
}

/// The columns whose button the filter of the first sheet of the XLSX `bytes` hides.
fn hidden_buttons(bytes: Vec<u8>) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut xml = String::new();
    std::io::Read::read_to_string(
        &mut zip::ZipArchive::new(Cursor::new(bytes))?.by_name("xl/worksheets/sheet1.xml")?,
        &mut xml,
    )?;
    Ok(xml
        .split("<filterColumn ")
        .skip(1)
        .filter_map(|element| {
            let tag = element.split('>').next().unwrap_or_default();
            let column = tag.split("colId=\"").nth(1)?.split('"').next()?;
            tag.contains("hiddenButton=").then(|| column.to_owned())
        })
        .collect())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn inserted_and_deleted_lines_keep_the_hidden_buttons_that_the_oracle_keeps() -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    for row in 1..7 {
        for col in 2..9 {
            let value = Value::Number(f64::from(row * 10 + col));
            let cell = Cell {
                value,
                formula: None,
                stale: false,
            };
            builder.set(CellPos { row, col }, &cell)?;
        }
    }
    builder.finish();
    workbook.set_sheet_autofilter(
        0,
        AutoFilter {
            first: at("C2")?,
            last: at("I7")?,
            buttons: true,
            any: false,
            conditions: Vec::new(),
            hidden_buttons: (0..7).collect(),
        },
    );
    let source = format!("{DIR}/frame_buttons.xlsx");
    std::fs::write(&source, write_bytes(&workbook, Format::Xlsx)?)?;
    for case in frame_cases(&format!("{DIR}/frame_buttons"), Some(&source))? {
        assert_eq!(
            hidden_buttons(case.ours)?,
            hidden_buttons(case.theirs)?,
            "{}",
            case.label
        );
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn references_that_a_paste_pushes_off_the_sheet_are_saved_as_the_oracle_saves_them() -> TestResult {
    let formulas = [
        "A1",
        "A$1",
        "$A1",
        "A1:C3",
        "SUM(A1:$C$3)",
        "SUM(A:B)",
        "SUM(1:2)",
        "Sheet1!A1:C3",
    ];
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("Sheet1");
    for (row, formula) in (3..).zip(formulas) {
        let cell = Cell {
            value: Value::Empty,
            formula: Some(sheetrs_core::Formula::Text(formula.to_owned())),
            stale: true,
        };
        builder.set(CellPos { row, col: 3 }, &cell)?;
    }
    builder.finish();
    let source = format!("{DIR}/lost_refs_source.xlsx");
    std::fs::write(&source, write_bytes(&workbook, Format::Xlsx)?)?;
    let saved = format!("{DIR}/lost_refs_saved.xlsx");
    let sheet = "Sheet1".to_owned();
    oracle::run(&[Case {
        name: "lost_refs".to_owned(),
        sheets: vec![SheetSpec {
            name: sheet.clone(),
            cells: BTreeMap::new(),
        }],
        ops: vec![
            Op::Open {
                path: source.clone(),
                filter: None,
            },
            Op::Copy {
                sheet: sheet.clone(),
                range: "D4:D11".to_owned(),
            },
            Op::Paste {
                sheet: sheet.clone(),
                cell: "B1".to_owned(),
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: saved.clone(),
                filter_options: None,
            },
        ],
        reads: vec![],
    }])?
    .into_observed()?;
    let mut ours = sheetrs_xlsx::read(Cursor::new(std::fs::read(&source)?))?;
    let clipboard = sheetrs_ops::Clipboard::new();
    let copy = Operation::Copy {
        target: range_of(&sheet, "D4:D11")?,
    };
    sheetrs_ops::apply(&mut ours, &copy, sheetrs_ops::Clock::Local, &clipboard)?;
    let paste = Operation::Paste {
        target: range_of(&sheet, "B1:B1")?,
    };
    sheetrs_ops::apply(&mut ours, &paste, sheetrs_ops::Clock::Local, &clipboard)?;
    let theirs = sheetrs_xlsx::read(Cursor::new(std::fs::read(saved)?))?;
    let written = sheetrs_xlsx::read(Cursor::new(write_bytes(&ours, Format::Xlsx)?))?;
    let texts = |workbook: &Workbook| -> Vec<(CellPos, Option<sheetrs_core::Formula>)> {
        workbook.sheet(&sheet).map_or_default(|view| {
            view.cells()
                .filter(|(pos, _)| pos.col == 1)
                .map(|(pos, cell)| (pos, cell.to_cell().formula))
                .collect()
        })
    };
    assert_eq!(texts(&written).len(), formulas.len());
    assert_eq!(texts(&written), texts(&theirs));
    Ok(())
}

/// The cells of `range` of `sheet` as the target of an operation.
fn range_of(sheet: &str, range: &str) -> Result<sheetrs_ops::Refs, Box<dyn std::error::Error>> {
    let (from, to) = range.split_once(':').ok_or("a range")?;
    Ok(sheetrs_ops::CellsRef {
        sheet: sheet.to_owned(),
        first: at(from)?,
        last: at(to)?,
    }
    .into())
}
