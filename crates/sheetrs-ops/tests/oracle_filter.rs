//! The rows that a filter hides: how the oracle tells them from the rows hidden by hand when it
//! calculates, when it changes the rows and when it saves and opens ODS and XLSX, and the model
//! does the same.

use std::collections::BTreeMap;
use std::io::Cursor;

use sheetrs_core::{Cell, CellPos, CellRef, Formula, LineAttrs, LineVisibility, Value, Workbook};
use sheetrs_ops::{Operation, apply};
use sheetrs_testkit::case::{Case, CellInput, CellValue, Format, Observed, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

/// The formulas of the column D of `S1`, in the grammar of the oracle: they read the powers of two
/// of `A2:A11`.
const FORMULAS: [&str; 15] = [
    "SUBTOTAL(9;A2:A11)",
    "SUBTOTAL(109;A2:A11)",
    "SUBTOTAL(2;A2:A11)",
    "SUBTOTAL(102;A2:A11)",
    "SUBTOTAL(3;A2:A11)",
    "SUBTOTAL(9;A2:A5;A8:A11)",
    "AGGREGATE(9;0;A2:A11)",
    "AGGREGATE(9;4;A2:A11)",
    "AGGREGATE(9;1;A2:A11)",
    "AGGREGATE(9;5;A2:A11)",
    "AGGREGATE(9;7;A2:A11)",
    "AGGREGATE(15;4;A2:A11;3)",
    "AGGREGATE(15;5;A2:A11;3)",
    "SUM(A2:A11)",
    "D2+D1",
];

/// The rows that the filter of the cases hides: those of the powers 1, 2, 4 and 8, from zero.
const FILTERED_ROWS: (u32, u32) = (1, 4);

fn at(address: &str) -> Result<CellPos, Box<dyn std::error::Error>> {
    let reference = CellRef::from_a1(address)?;
    Ok(CellPos {
        row: reference.row.index,
        col: reference.col.index,
    })
}

fn spec() -> SheetSpec {
    let mut cells: BTreeMap<String, CellInput> =
        BTreeMap::from([("A1".to_owned(), CellInput::Text("h".to_owned()))]);
    for row in 0..10 {
        cells.insert(
            format!("A{}", row + 2),
            CellInput::Number(f64::from(1_u32 << row)),
        );
    }
    for (row, text) in FORMULAS.iter().enumerate() {
        cells.insert(format!("D{}", row + 1), CellInput::Text(format!("={text}")));
    }
    SheetSpec {
        name: "S1".to_owned(),
        cells,
    }
}

/// The workbook of the model for `spec`, calculated.
fn workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    for (address, content) in spec().cells {
        let cell = match content {
            CellInput::Number(number) => Cell {
                value: Value::Number(number),
                formula: None,
                stale: false,
            },
            CellInput::Text(text) => match text.strip_prefix('=') {
                Some(body) => Cell {
                    value: Value::Number(0.0),
                    formula: Some(Formula::Text(
                        body.replace(';', ",")
                            .replace("AGGREGATE(", "_xlfn.AGGREGATE("),
                    )),
                    stale: false,
                },
                None => Cell {
                    value: Value::Text(text.as_str().into()),
                    formula: None,
                    stale: false,
                },
            },
        };
        builder.set(at(&address)?, &cell)?;
    }
    builder.finish();
    recalculate(&mut workbook, true)?;
    Ok(workbook)
}

fn recalculate(workbook: &mut Workbook, all: bool) -> TestResult {
    sheetrs_calc::recalculate(
        workbook,
        sheetrs_calc::Options {
            now: sheetrs_calc::Clock::Fixed(45_000.0),
            all,
        },
    )?;
    Ok(())
}

/// A change of the rows of `S1`, by the span the oracle takes.
#[derive(Clone, Copy)]
enum Step {
    /// The standard filter that keeps the rows whose number in `A1:A11` is above 8.
    Filter,
    /// The same over `A3:A11`, whose first row is the header: the rows 4 and 5 are filtered.
    FilterLower,
    Hide(&'static str),
    Show(&'static str),
    Add(&'static str),
    Delete(&'static str),
}

fn run_of(span: &str) -> Result<(u32, u32), Box<dyn std::error::Error>> {
    let (first, last) = span.split_once(':').unwrap_or((span, span));
    let (first, last): (u32, u32) = (first.parse()?, last.parse()?);
    Ok((first - 1, last - first + 1))
}

fn office_op(step: Step) -> Op {
    let sheet = "S1".to_owned();
    match step {
        Step::Filter | Step::FilterLower => Op::FilterRows {
            sheet,
            range: if matches!(step, Step::Filter) {
                "A1:A11"
            } else {
                "A3:A11"
            }
            .to_owned(),
            column: 0,
            above: 8.0,
        },
        Step::Hide(rows) => Op::HideRows {
            sheet,
            rows: rows.to_owned(),
        },
        Step::Show(rows) => Op::ShowRows {
            sheet,
            rows: rows.to_owned(),
        },
        Step::Add(rows) => Op::AddRows {
            sheet,
            rows: rows.to_owned(),
        },
        Step::Delete(rows) => Op::DeleteRows {
            sheet,
            rows: rows.to_owned(),
        },
    }
}

fn filtered() -> LineAttrs {
    LineAttrs {
        visibility: LineVisibility::Filtered,
        ..LineAttrs::default()
    }
}

/// Does `step` to the model; a filter is the state that the oracle's filter leaves, since the
/// model has no operation that filters.
fn model_step(workbook: &mut Workbook, step: Step) -> TestResult {
    let sheet = "S1".to_owned();
    match step {
        Step::Filter => {
            workbook.replace_row_attrs(0, FILTERED_ROWS.0, FILTERED_ROWS.1, &filtered())?;
        }
        Step::FilterLower => workbook.replace_row_attrs(0, 3, 4, &filtered())?,
        Step::Hide(rows) => {
            let (first, count) = run_of(rows)?;
            apply(
                workbook,
                &Operation::hide_rows(&sheet, first..first + count),
            )?;
        }
        Step::Show(rows) => {
            let (first, count) = run_of(rows)?;
            apply(
                workbook,
                &Operation::show_rows(&sheet, first..first + count),
            )?;
        }
        Step::Add(rows) => {
            let (first, count) = run_of(rows)?;
            apply(
                workbook,
                &Operation::insert_rows(&sheet, first..first + count),
            )?;
        }
        Step::Delete(rows) => {
            let (first, count) = run_of(rows)?;
            apply(
                workbook,
                &Operation::delete_rows(&sheet, first..first + count),
            )?;
        }
    }
    Ok(())
}

/// The rows of `S1` from zero that are hidden by hand and those that a filter hides, in the
/// first `rows` rows.
fn model_rows(workbook: &Workbook, rows: usize) -> (Vec<u32>, Vec<u32>) {
    let mut by_hand = Vec::new();
    let mut by_filter = Vec::new();
    for (first, last, attrs) in workbook
        .sheet("S1")
        .into_iter()
        .flat_map(|view| view.row_attrs())
    {
        let found = match attrs.visibility {
            LineVisibility::Shown => continue,
            LineVisibility::Hidden => &mut by_hand,
            LineVisibility::Filtered => &mut by_filter,
        };
        found.extend((first..=last).filter(|row| (*row as usize) < rows));
    }
    (by_hand, by_filter)
}

/// The rows of the used area that the oracle has hidden by hand and filtered, and how many rows
/// the used area has.
struct OfficeRows {
    by_hand: Vec<u32>,
    by_filter: Vec<u32>,
    used: usize,
}

/// The rows of the oracle, which lists the rows that a filter hides among the hidden ones.
fn office_rows(observed: &Observed) -> Result<OfficeRows, Box<dyn std::error::Error>> {
    let state = observed.sheets.first().ok_or("no sheet")?;
    let by_hand = state
        .hidden_rows
        .iter()
        .copied()
        .filter(|row| !state.filtered_rows.contains(row))
        .collect();
    Ok(OfficeRows {
        by_hand,
        by_filter: state.filtered_rows.clone(),
        used: state.row_heights.len(),
    })
}

fn number_of(cell: &CellValue) -> Option<f64> {
    match cell {
        CellValue::Number { v, .. } => Some(*v),
        _ => None,
    }
}

/// The cells of the column `D` of the oracle and of the model that differ, to the rows `rows`.
fn differing_results(observed: &Observed, workbook: &Workbook, rows: u32) -> Vec<String> {
    let mut found = Vec::new();
    let Some(read) = observed.reads.first() else {
        return vec!["nothing was read".to_owned()];
    };
    for (row, line) in (0..rows).zip(&read.cells) {
        let Some(cell) = line.first() else { continue };
        let ours = workbook
            .sheet("S1")
            .and_then(|view| view.get(CellPos { row, col: 3 }))
            .map(|view| view.to_cell().value);
        let same = match (cell, &ours) {
            (CellValue::Empty, None | Some(Value::Empty)) => true,
            (CellValue::Error { text, .. }, Some(Value::Error(kind))) => kind.as_text() == text,
            (CellValue::Number { v, .. }, Some(Value::Number(n))) => (v - n).abs() < 1e-9,
            _ => false,
        };
        if !same {
            found.push(format!(
                "D{}: oracle {:?}, model {ours:?}",
                row + 1,
                number_of(cell)
            ));
        }
    }
    found
}

fn read_d(rows: u32) -> Read {
    Read {
        sheet: "S1".to_owned(),
        range: format!("D1:D{rows}"),
    }
}

fn scenarios() -> Vec<Vec<Step>> {
    use Step::{Add, Delete, Filter, FilterLower, Hide, Show};
    vec![
        vec![Hide("2:3"), FilterLower],
        vec![Filter, Hide("6:7")],
        vec![],
        vec![Filter],
        vec![Hide("8:9")],
        vec![Filter, Hide("8:9")],
        vec![Filter, Show("3")],
        vec![Filter, Hide("4")],
        vec![Filter, Hide("4"), Hide("3:7")],
        vec![Filter, Hide("8"), Show("2:11")],
        vec![Filter, Show("1:3"), Hide("2"), Hide("12")],
        vec![Filter, Add("4"), Add("8"), Delete("3")],
        vec![Filter, Add("2"), Add("7")],
        vec![Filter, Delete("2:3"), Hide("5")],
        vec![Filter, Delete("5:7")],
    ]
}

fn label(steps: &[Step]) -> String {
    steps
        .iter()
        .map(|step| match step {
            Step::Filter => "filter".to_owned(),
            Step::FilterLower => "filter lower".to_owned(),
            Step::Hide(rows) => format!("hide {rows}"),
            Step::Show(rows) => format!("show {rows}"),
            Step::Add(rows) => format!("add {rows}"),
            Step::Delete(rows) => format!("delete {rows}"),
        })
        .collect::<Vec<_>>()
        .join(", ")
}

fn case(name: &str, ops: Vec<Op>, reads: Vec<Read>) -> Case {
    Case {
        name: name.to_owned(),
        sheets: vec![spec()],
        ops,
        reads,
    }
}

/// The scenarios run in the oracle and in the model, which are then compared by `compare`.
fn compare_scenarios(
    compare: impl Fn(&Observed, &Workbook, &[Step], u32) -> Vec<String>,
) -> TestResult {
    let scenarios = scenarios();
    let rows = 20;
    let cases: Vec<Case> = scenarios
        .iter()
        .map(|steps| {
            let mut ops: Vec<Op> = steps.iter().map(|step| office_op(*step)).collect();
            ops.push(Op::RecalculateHard);
            case("scenario", ops, vec![read_d(rows)])
        })
        .collect();
    let observed = oracle::run(&cases)?.into_observed()?;
    let mut found = Vec::new();
    for (steps, observed) in scenarios.iter().zip(&observed) {
        let mut workbook = workbook()?;
        for step in steps {
            model_step(&mut workbook, *step)?;
        }
        recalculate(&mut workbook, true)?;
        found.extend(compare(observed, &workbook, steps, rows));
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn rows_hidden_by_hand_and_filtered_are_told_apart_as_the_oracle_does() -> TestResult {
    compare_scenarios(|observed, workbook, steps, _| {
        let Ok(theirs) = office_rows(observed) else {
            return vec![format!("[{}] no rows observed", label(steps))];
        };
        let ours = model_rows(workbook, theirs.used);
        if (theirs.by_hand.clone(), theirs.by_filter.clone()) == ours {
            return Vec::new();
        }
        vec![format!(
            "[{}] hidden by hand / filtered: oracle {:?} / {:?}, model {ours:?}",
            label(steps),
            theirs.by_hand,
            theirs.by_filter
        )]
    })
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn filtered_rows_leave_subtotal_aggregate() -> TestResult {
    compare_scenarios(|observed, workbook, steps, rows| {
        differing_results(observed, workbook, rows)
            .into_iter()
            .map(|difference| format!("[{}] {difference}", label(steps)))
            .collect()
    })
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn showing_filtered_row_recalculates() -> TestResult {
    let rows = 20;
    let sequences: [&[Step]; 3] = [
        &[Step::Show("3")],
        &[Step::Hide("3"), Step::Hide("8")],
        &[Step::Hide("8"), Step::Show("8"), Step::Show("2:5")],
    ];
    let cases: Vec<Case> = sequences
        .iter()
        .map(|steps| {
            let mut ops = vec![office_op(Step::Filter), Op::RecalculateHard];
            ops.extend(steps.iter().map(|step| office_op(*step)));
            ops.push(Op::Recalculate);
            case("calculate", ops, vec![read_d(rows)])
        })
        .collect();
    let observed = oracle::run(&cases)?.into_observed()?;
    let mut found = Vec::new();
    for (steps, observed) in sequences.iter().zip(&observed) {
        let mut workbook = workbook()?;
        model_step(&mut workbook, Step::Filter)?;
        recalculate(&mut workbook, true)?;
        for step in *steps {
            model_step(&mut workbook, *step)?;
        }
        recalculate(&mut workbook, false)?;
        for difference in differing_results(observed, &workbook, rows) {
            found.push(format!("[{}] {difference}", label(steps)));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

fn extension(format: Format) -> &'static str {
    match format {
        Format::Ods => "ods",
        _ => "xlsx",
    }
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

fn open_case(path: &str) -> Case {
    case(
        "opened",
        vec![Op::Open {
            path: path.to_owned(),
            filter: None,
        }],
        vec![],
    )
}

/// What the oracle shows of each of the files `paths` that it opens, and what the model shows of
/// the workbooks `read` from them, as the rows hidden by hand and filtered.
fn opened_differences(
    paths: &[(String, Format)],
    read: &[Workbook],
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let cases: Vec<Case> = paths.iter().map(|(path, _)| open_case(path)).collect();
    let observed = oracle::run(&cases)?.into_observed()?;
    let mut found = Vec::new();
    for (((path, _), workbook), observed) in paths.iter().zip(read).zip(&observed) {
        let theirs = office_rows(observed)?;
        let ours = model_rows(workbook, theirs.used);
        if (theirs.by_hand.clone(), theirs.by_filter.clone()) != ours {
            found.push(format!(
                "{path}: hidden by hand / filtered: oracle {:?} / {:?}, model {ours:?}",
                theirs.by_hand, theirs.by_filter
            ));
        }
    }
    Ok(found)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_filtered_rows_of_saved_files_are_as_the_oracle_reads_them() -> TestResult {
    let scenarios: [&[Step]; 7] = [
        &[Step::Filter],
        &[Step::Filter, Step::Hide("8")],
        &[Step::Filter, Step::Hide("8"), Step::Hide("12")],
        &[Step::Filter, Step::Hide("6:7")],
        &[Step::Hide("2:3"), Step::FilterLower],
        &[Step::Hide("3:4"), Step::FilterLower],
        &[Step::Hide("8:9")],
    ];
    let mut ops_by_case = Vec::new();
    let mut paths = Vec::new();
    for (number, steps) in scenarios.iter().enumerate() {
        let mut ops: Vec<Op> = steps.iter().map(|step| office_op(*step)).collect();
        for format in [Format::Ods, Format::Xlsx] {
            let path = format!("{DIR}/filter_saved_{number}.{}", extension(format));
            ops.push(Op::SaveAs {
                format,
                path: path.clone(),
                filter_options: None,
            });
            paths.push((path, format));
        }
        ops_by_case.push(case("save", ops, vec![]));
    }
    oracle::run(&ops_by_case)?.into_observed()?;
    let read: Vec<Workbook> = paths
        .iter()
        .map(|(path, format)| read_bytes(std::fs::read(path)?, *format))
        .collect::<Result<_, _>>()?;
    let found = opened_differences(&paths, &read)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

const WRITTEN_SCENARIOS: [&[Step]; 3] = [
    &[Step::Filter],
    &[Step::Filter, Step::Hide("8"), Step::Hide("4:7")],
    &[Step::Filter, Step::Show("3")],
];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_filtered_rows_of_written_files_are_as_the_oracle_reads_them() -> TestResult {
    let mut paths = Vec::new();
    let mut read = Vec::new();
    for (number, steps) in WRITTEN_SCENARIOS.iter().enumerate() {
        let mut workbook = workbook()?;
        for step in *steps {
            model_step(&mut workbook, *step)?;
        }
        for format in [Format::Ods, Format::Xlsx] {
            let path = format!("{DIR}/filter_written_{number}.{}", extension(format));
            let bytes = write_bytes(&workbook, format)?;
            std::fs::write(&path, &bytes)?;
            read.push(read_bytes(bytes, format)?);
            paths.push((path, format));
        }
    }
    let found = opened_differences(&paths, &read)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The workbooks of the written scenarios, read back from the files in `format`.
fn written_and_read(format: Format) -> Result<Vec<Workbook>, Box<dyn std::error::Error>> {
    let mut read = Vec::new();
    for steps in WRITTEN_SCENARIOS {
        let mut workbook = workbook()?;
        for step in steps {
            model_step(&mut workbook, *step)?;
        }
        read.push(read_bytes(write_bytes(&workbook, format)?, format)?);
    }
    Ok(read)
}

/// Written to ODS the rows are filtered as in the model.
#[test]
fn rows_written_to_ods_are_filtered() -> TestResult {
    for (number, workbook) in written_and_read(Format::Ods)?.iter().enumerate() {
        let (_, by_filter) = model_rows(workbook, 12);
        assert!(!by_filter.is_empty(), "scenario {number}");
    }
    Ok(())
}

/// Written to a package that has no automatic filter they are hidden by hand, which is how the
/// oracle opens them.
#[test]
fn rows_written_to_xlsx_are_hidden_by_hand() -> TestResult {
    for (number, workbook) in written_and_read(Format::Xlsx)?.iter().enumerate() {
        let (by_hand, by_filter) = model_rows(workbook, 12);
        assert!(
            by_filter.is_empty() && !by_hand.is_empty(),
            "scenario {number}"
        );
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn filtered_package_written_after_operations() -> TestResult {
    let mut ops = vec![office_op(Step::Filter), office_op(Step::Hide("8"))];
    let source = format!("{DIR}/filter_source.xlsx");
    ops.push(Op::SaveAs {
        format: Format::Xlsx,
        path: source.clone(),
        filter_options: None,
    });
    oracle::run(&[case("source", ops, vec![])])?.into_observed()?;
    let steps: [&[Step]; 4] = [
        &[],
        &[Step::Show("3")],
        &[Step::Show("8"), Step::Hide("9")],
        &[Step::Add("4"), Step::Delete("2")],
    ];
    let mut paths = Vec::new();
    let mut read = Vec::new();
    for (number, steps) in steps.iter().enumerate() {
        let mut workbook = read_bytes(std::fs::read(&source)?, Format::Xlsx)?;
        for step in *steps {
            model_step(&mut workbook, *step)?;
        }
        for format in [Format::Xlsx, Format::Ods] {
            let path = format!("{DIR}/filter_again_{number}.{}", extension(format));
            let bytes = write_bytes(&workbook, format)?;
            std::fs::write(&path, &bytes)?;
            read.push(read_bytes(bytes, format)?);
            paths.push((path, format));
        }
    }
    let found = opened_differences(&paths, &read)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
