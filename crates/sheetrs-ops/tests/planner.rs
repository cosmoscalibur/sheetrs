//! The planned run against applying the operations one after the other, on random plans over workbooks with
//! several sheets, formulas, defined names, hidden rows and stale caches.

use proptest::prelude::*;
use proptest::strategy::Strategy;
use proptest::test_runner::TestCaseError;
use sheetrs_calc::Clock;
use sheetrs_core::{
    Cell, CellPos, Formula, LineAttrs, LineVisibility, NamedExpression, Value, Workbook,
};
use sheetrs_ops::{
    CellsRef, Clipboard, ColumnsRef, Matching, Notes, Operation, Part, Reference, Refs, RowsRef,
    Search, SheetRef, Stats, execute_unplanned, execute_with, optimize,
};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const SHEETS: [&str; 3] = ["S1", "S2", "S3"];
const NOW: Clock = Clock::Fixed(45_000.5);

/// A small generator of numbers that builds the workbook of a seed.
struct Rng(u64);

impl Rng {
    fn next(&mut self) -> u64 {
        self.0 ^= self.0 >> 12;
        self.0 ^= self.0 << 25;
        self.0 ^= self.0 >> 27;
        self.0.wrapping_mul(0x2545_F491_4F6C_DD1D)
    }

    fn below(&mut self, limit: u32) -> u32 {
        u32::try_from(self.next() % u64::from(limit)).unwrap_or(0)
    }
}

const FORMULAS: [&str; 22] = [
    "SUM(A1:A4)",
    "A2+B2",
    "S2!A1+1",
    "SUM(S2!A1:B8)",
    "SUM(A:A)",
    "SUM(3:3)",
    "SUBTOTAL(109,A1:A8)",
    "COUNT(A1:C3)",
    "SUM(S1:S3!A1:A2)",
    "ROW()+A1",
    "INDIRECT(\"A1\")+1",
    "A1*2",
    "SUM(tot)",
    "D1+D2",
    "SUM(S3!B2:B5)*2",
    "IF(A1>2,B1,C1)",
    "IF(S2!A1>1,\"x\",\"y\")",
    "IF(SUBTOTAL(103,A1:A8)>3,\"x\",\"y\")",
    "IF(INDIRECT(\"A1\")>1,\"x\",\"y\")",
    "IF(SUM(S2!B2:B5)>6,\"x\",\"y\")",
    "S2!A1",
    "IF(SUBTOTAL(103,S3!A1:A8)>3,\"x\",\"y\")",
];

/// Runs of lines, each as its first line and how many follow, as ranges.
fn ranges(runs: &[(u32, u32)]) -> Vec<std::ops::Range<u32>> {
    runs.iter()
        .map(|&(first, count)| first..first + count)
        .collect()
}

fn cell(value: Value, formula: Option<&str>, stale: bool) -> Cell {
    Cell {
        value,
        formula: formula.map(|text| Formula::Text(text.to_owned())),
        stale,
    }
}

fn workbook(seed: u64) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut rng = Rng(seed | 1);
    let mut workbook = Workbook::new();
    for name in SHEETS {
        let mut sheet = workbook.sheet_builder(name);
        for row in 0..8 {
            for col in 0..3 {
                let value = if rng.below(9) == 0 {
                    Value::Text("x".into())
                } else {
                    Value::Number(f64::from(rng.below(5)))
                };
                sheet.set(CellPos { row, col }, &cell(value, None, false))?;
            }
            for col in 3..6 {
                if rng.below(3) == 0 {
                    continue;
                }
                let text = FORMULAS[rng.below(22) as usize];
                let stale = rng.below(6) == 0;
                sheet.set(
                    CellPos { row, col },
                    &cell(Value::Number(f64::from(rng.below(40))), Some(text), stale),
                )?;
            }
        }
        sheet.finish();
    }
    workbook.define_name(NamedExpression {
        name: "tot".to_owned(),
        scope: None,
        expression: "S1!$A$1:$A$4".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    for (index, name) in SHEETS.iter().enumerate() {
        for row in 0..8 {
            if rng.below(7) == 0 {
                workbook.replace_row_attrs(
                    index,
                    row,
                    row,
                    &LineAttrs {
                        visibility: LineVisibility::Hidden,
                        size: None,
                        custom: false,
                        style: None,
                        extra: String::new(),
                    },
                )?;
            }
        }
        let _ = name;
    }
    // A third of the workbooks cache what their formulas calculate, a third do it with some
    // formulas stale, and the others cache numbers that are not the results.
    if seed % 3 != 2 {
        sheetrs_calc::recalculate(
            &mut workbook,
            sheetrs_calc::Options {
                now: NOW,
                all: true,
            },
        )?;
    }
    if seed % 3 == 1 {
        for index in 0..SHEETS.len() {
            for row in 0..8 {
                for col in 3..6 {
                    if rng.below(8) == 0 {
                        workbook.mark_formula_stale(index, CellPos { row, col })?;
                    }
                }
            }
        }
    }
    Ok(workbook)
}

fn sheet() -> impl Strategy<Value = String> {
    prop::sample::select(SHEETS.to_vec()).prop_map(str::to_owned)
}

fn runs(limit: u32) -> impl Strategy<Value = Vec<(u32, u32)>> {
    prop::collection::vec((0..limit, 1..3u32), 1..3)
}

fn reference() -> impl Strategy<Value = Reference> {
    prop_oneof![
        sheet().prop_map(|sheet| Reference::Sheet(SheetRef { sheet })),
        (sheet(), 0..8u32, 1..3u32).prop_map(|(sheet, first, count)| Reference::Rows(RowsRef {
            sheet,
            first,
            count
        })),
        (sheet(), 0..6u32, 1..3u32).prop_map(|(sheet, first, count)| {
            Reference::Columns(ColumnsRef {
                sheet,
                first,
                count,
            })
        }),
        (sheet(), 0..8u32, 0..6u32, 0..3u32, 0..3u32).prop_map(|(sheet, row, col, rows, cols)| {
            Reference::Cells(CellsRef {
                sheet,
                first: CellPos { row, col },
                last: CellPos {
                    row: row + rows,
                    col: col + cols,
                },
            })
        }),
    ]
}

fn search() -> Search {
    Search {
        text: "x".to_owned(),
        matching: Matching::Whole,
        case_sensitive: false,
        by_row: false,
        syntax: sheetrs_ops::Syntax::Text,
        look_in: sheetrs_ops::SearchIn::Values,
        filtered_rows: false,
    }
}

/// A part of a reference.
fn part() -> impl Strategy<Value = Part> {
    prop_oneof![Just(Part::Sheet), Just(Part::Columns), Just(Part::Rows)]
}

/// The cells that a search of a sheet finds: a reference that reads the workbook where it runs.
fn found() -> impl Strategy<Value = Refs> {
    sheet().prop_map(|sheet| Refs::find(SheetRef { sheet }, search()))
}

/// An expression that gives references: a literal, an extension, a part of either, and the cells
/// that a search finds, alone or extended by a literal.
fn refs() -> impl Strategy<Value = Refs> {
    prop_oneof![
        3 => reference().prop_map(Refs::from),
        1 => (reference(), reference()).prop_map(|(a, b)| Refs::Many(vec![a.into(), b.into()])),
        1 => found(),
        2 => (part(), reference()).prop_map(|(part, of)| Refs::select(part, of)),
        1 => (part(), found()).prop_map(|(part, of)| Refs::select(part, of)),
        1 => (reference(), found()).prop_map(|(a, b)| Refs::Many(vec![a.into(), b])),
    ]
}

/// The lines that a reference or a search gives: the rows or the columns of its cells.
fn lines() -> impl Strategy<Value = Refs> {
    let axis = || prop_oneof![Just(Part::Rows), Just(Part::Columns)];
    prop_oneof![
        2 => (axis(), reference()).prop_map(|(part, of)| Refs::select(part, of)),
        1 => (axis(), found()).prop_map(|(part, of)| Refs::select(part, of)),
    ]
}

fn operation() -> impl Strategy<Value = Operation> {
    prop_oneof![
        4 => (sheet(), 0..9u32, 1..3u32).prop_map(|(sheet, first, count)| Operation::delete_rows(&sheet, first..first + count)),
        3 => (sheet(), 0..6u32, 1..3u32).prop_map(|(sheet, first, count)| Operation::delete_columns(&sheet, first..first + count)),
        1 => (sheet(), 0..8u32, 1..3u32).prop_map(|(sheet, first, count)| Operation::insert_rows(&sheet, first..first + count)),
        1 => (sheet(), 0..6u32).prop_map(|(sheet, first)| Operation::insert_columns(&sheet, first..first + 1)),
        2 => (sheet(), runs(9)).prop_map(|(sheet, runs)| Operation::hide_rows(&sheet, ranges(&runs))),
        1 => (sheet(), runs(9)).prop_map(|(sheet, runs)| Operation::show_rows(&sheet, ranges(&runs))),
        1 => (sheet(), runs(6)).prop_map(|(sheet, runs)| Operation::hide_columns(&sheet, ranges(&runs))),
        1 => (sheet(), runs(6)).prop_map(|(sheet, runs)| Operation::show_columns(&sheet, ranges(&runs))),
        3 => (sheet(), 0..8u32, 0..6u32, 0..3u32, 0..3u32).prop_map(
            |(sheet, row, col, rows, cols)| Operation::to_values(&sheet, CellPos { row, col }, CellPos {
                    row: row + rows,
                    col: col + cols,
                })
        ),
        1 => (reference(), any::<bool>()).prop_map(|(target, delete)| Operation::Clear { target: target.into(), notes: if delete { Notes::Delete } else { Notes::Keep } }),
        1 => refs().prop_map(|target| Operation::Clear { target, notes: Notes::Keep }),
        1 => refs().prop_map(|target| Operation::ToValues { target }),
        1 => lines().prop_map(|target| Operation::Delete { target }),
        1 => lines().prop_map(|target| Operation::Insert { target }),
        1 => lines().prop_map(|target| Operation::Hide { target }),
        1 => lines().prop_map(|target| Operation::Show { target }),
        1 => prop_oneof![
            Just(Operation::Calculate { now: NOW }),
            Just(Operation::CalculateAll { now: NOW })
        ],
        1 => (0..1000u32).prop_map(|number| Operation::AddName {
            target: sheetrs_ops::NameRef {
                name: format!("n{number}"),
                sheet: None,
            },
            expression: "S1!$B$1:$B$3".to_owned(),
        }),
        1 => (prop::sample::select(vec!["T1", "S1"]), 0..4usize).prop_map(|(name, position)| {
            Operation::AddSheet { name: name.to_owned(), position }
        }),
        1 => (sheet(), 0..4usize).prop_map(|(sheet, position)| Operation::MoveSheet { sheet, position }),
        1 => prop::sample::select(vec!["tot", "sum_a"]).prop_map(|name| Operation::RenameName {
            target: sheetrs_ops::NameRef {
                name: name.to_owned(),
                sheet: None,
            },
            new_name: "sum_a".to_owned(),
        }),
        1 => sheet().prop_map(|sheet| Operation::FindReplace { within: (Reference::Sheet(SheetRef { sheet })).into(), search: Search {
                text: "1".to_owned(),
                look_in: sheetrs_ops::SearchIn::Formulas,
                ..search()
            }, replacement: "2".to_owned() }),
    ]
}

/// A plan of up to `length` operations.
fn plan_of(length: usize) -> impl Strategy<Value = Vec<Operation>> {
    prop::collection::vec(operation(), 1..=length)
}

/// How many plans each test tries: `SHEETRS_PLAN_SEEDS` raises it for a longer search.
fn cases(default: u32) -> ProptestConfig {
    let cases = std::env::var("SHEETRS_PLAN_SEEDS")
        .ok()
        .and_then(|text| text.parse().ok())
        .unwrap_or(default);
    ProptestConfig::with_cases(cases)
}

/// What running `operations` leaves: the workbook and the counts, or that it failed.
fn outcome(base: &Workbook, operations: &[Operation], planned: bool) -> Option<(u64, Stats)> {
    let mut workbook = base.clone();
    let clipboard = Clipboard::new();
    let stats = if planned {
        execute_with(&mut workbook, operations, NOW, &clipboard)
    } else {
        execute_unplanned(&mut workbook, operations, NOW, &clipboard)
    }
    .ok()?;
    Some((workbook.fingerprint(), stats))
}

/// The cells, formulas and row attributes as lines of text, to tell where two workbooks differ.
fn dump(workbook: &Workbook) -> Vec<String> {
    let mut lines = Vec::new();
    for sheet in workbook.sheets() {
        for (pos, found) in sheet.cells_by_column() {
            let formula = match found.formula {
                Some(sheetrs_core::FormulaRef::Text(text)) => text.to_owned(),
                Some(sheetrs_core::FormulaRef::Shared { index }) => format!("shared {index}"),
                None => String::new(),
            };
            lines.push(format!(
                "{} r{}c{} {:?} [{}] stale={}",
                sheet.name(),
                pos.row,
                pos.col,
                found.value,
                formula,
                found.stale
            ));
        }
        for (first, last, attrs) in sheet.row_attrs() {
            lines.push(format!("{} rows {first}-{last} {attrs:?}", sheet.name()));
        }
        for (first, last, attrs) in sheet.column_attrs() {
            lines.push(format!("{} cols {first}-{last} {attrs:?}", sheet.name()));
        }
    }
    for name in workbook.names() {
        lines.push(format!(
            "name {} {:?} {}",
            name.name, name.scope, name.expression
        ));
    }
    lines
}

fn difference(base: &Workbook, operations: &[Operation]) -> String {
    let (mut left, mut right) = (base.clone(), base.clone());
    let _ = execute_unplanned(&mut left, operations, NOW, &Clipboard::new());
    let _ = execute_with(&mut right, operations, NOW, &Clipboard::new());
    let (left, right) = (dump(&left), dump(&right));
    let only = |label: &str, these: &[String], others: &[String]| -> Vec<String> {
        these
            .iter()
            .filter(|line| !others.contains(line))
            .map(|line| format!("{label}{line}"))
            .collect()
    };
    let mut lines = only("in order only: ", &left, &right);
    lines.extend(only("planned only:  ", &right, &left));
    lines.join("\n")
}

fn agrees(base: &Workbook, operations: &[Operation]) -> bool {
    match (
        outcome(base, operations, false),
        outcome(base, operations, true),
    ) {
        (Some((left, order)), Some((right, planned))) => {
            // Where a formula reads itself, what it holds depends on how often it was calculated.
            order.circular > 0 || planned.circular > 0 || left == right
        }
        (None, None) => true,
        _ => false,
    }
}

fn agreement(base: &Workbook, operations: &[Operation]) -> Result<(), TestCaseError> {
    if agrees(base, operations) {
        return Ok(());
    }
    let plan = optimize(base, operations);
    Err(TestCaseError::fail(format!(
        "in order: {operations:#?}\nplanned: {:#?}\n{}",
        plan.operations(),
        difference(base, operations)
    )))
}

proptest! {
    #![proptest_config(cases(300))]

    #[test]
    fn a_short_plan_gives_what_the_operations_in_order_give(seed in any::<u64>(), operations in plan_of(4)) {
        agreement(&workbook(seed).expect("a workbook"), &operations)?;
    }
}

proptest! {
    #![proptest_config(cases(200))]

    #[test]
    fn a_long_plan_gives_what_the_operations_in_order_give(seed in any::<u64>(), operations in plan_of(12)) {
        agreement(&workbook(seed).expect("a workbook"), &operations)?;
    }

    #[test]
    fn a_plan_of_deletions_only_gives_what_the_operations_in_order_give(
        seed in any::<u64>(),
        operations in prop::collection::vec(
            prop_oneof![
                (sheet(), 0..9u32, 1..3u32).prop_map(|(sheet, first, count)| {
                    Operation::delete_rows(&sheet, first..first + count)
                }),
                (sheet(), 0..6u32, 1..3u32).prop_map(|(sheet, first, count)| {
                    Operation::delete_columns(&sheet, first..first + count)
                }),
            ],
            1..=8,
        ),
    ) {
        agreement(&workbook(seed).expect("a workbook"), &operations)?;
    }
}

proptest! {
    #![proptest_config(cases(300))]

    #[test]
    fn a_plan_of_deletions_among_sheet_and_name_operations_gives_what_in_order_gives(
        seed in any::<u64>(),
        operations in prop::collection::vec(
            prop_oneof![
                3 => (sheet(), 0..9u32, 1..3u32).prop_map(|(sheet, first, count)| {
                    Operation::delete_rows(&sheet, first..first + count)
                }),
                1 => (prop::sample::select(vec!["T1", "S1"]), 0..4usize).prop_map(|(name, position)| {
                    Operation::AddSheet { name: name.to_owned(), position }
                }),
                1 => (sheet(), 0..4usize).prop_map(|(sheet, position)| {
                    Operation::MoveSheet { sheet, position }
                }),
                1 => (sheet(), any::<bool>()).prop_map(|(sheet, hide)| shown(&sheet, hide)),
                1 => Just(Operation::RenameName {
                    target: sheetrs_ops::NameRef { name: "tot".to_owned(), sheet: None },
                    new_name: "sum_a".to_owned(),
                }),
            ],
            1..=6,
        ),
    ) {
        agreement(&workbook(seed).expect("a workbook"), &operations)?;
    }
}

/// Hides the sheet, or shows it.
fn shown(sheet: &str, hide: bool) -> Operation {
    let target = sheetrs_ops::SheetRef {
        sheet: sheet.to_owned(),
    }
    .into();
    if hide {
        Operation::Hide { target }
    } else {
        Operation::Show { target }
    }
}

fn rows(sheet: &str, first: u32, count: u32) -> Operation {
    Operation::delete_rows(sheet, first..first + count)
}

fn columns(sheet: &str, first: u32, count: u32) -> Operation {
    Operation::delete_columns(sheet, first..first + count)
}

fn convert(sheet: &str, first: (u32, u32), last: (u32, u32)) -> Operation {
    Operation::to_values(
        sheet,
        CellPos {
            row: first.0,
            col: first.1,
        },
        CellPos {
            row: last.0,
            col: last.1,
        },
    )
}

fn planned(base: &Workbook, operations: &[Operation]) -> Vec<Operation> {
    optimize(base, operations).operations().to_vec()
}

/// A workbook that caches what its formulas calculate and has none stale.
fn fresh() -> Result<Workbook, Box<dyn std::error::Error>> {
    workbook(3)
}

/// Three sheets with numbers in `A` to `C` and, in `D` and `E`, formulas that read only the
/// cells of their own rows in `A` and `B`, except `D1`, which adds up `A1:A8`; calculated.
fn simple() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    for name in SHEETS {
        let mut sheet = workbook.sheet_builder(name);
        for row in 0..8 {
            for col in 0..3 {
                sheet.set(
                    CellPos { row, col },
                    &cell(Value::Number(f64::from(row + col)), None, false),
                )?;
            }
            let own = format!("A{}+B{}", row + 1, row + 1);
            let sum = if row == 0 { "SUM(A1:A8)" } else { own.as_str() };
            sheet.set(
                CellPos { row, col: 3 },
                &cell(Value::Number(0.0), Some(sum), false),
            )?;
            sheet.set(
                CellPos { row, col: 4 },
                &cell(Value::Number(0.0), Some(&format!("D{}*2", row + 1)), false),
            )?;
        }
        sheet.finish();
    }
    sheetrs_calc::recalculate(
        &mut workbook,
        sheetrs_calc::Options {
            now: NOW,
            all: true,
        },
    )?;
    Ok(workbook)
}

fn hide_s1(first: u32, count: u32) -> Operation {
    Operation::hide_rows("S1", first..first + count)
}

fn show_s1(first: u32, count: u32) -> Operation {
    Operation::show_rows("S1", first..first + count)
}

fn hide_columns_s1(first: u32, count: u32) -> Operation {
    Operation::hide_columns("S1", first..first + count)
}

fn show_columns_s1(first: u32, count: u32) -> Operation {
    Operation::show_columns("S1", first..first + count)
}

/// A selection of a sheet is an operation whose references come from reading the workbook.
fn select_s3() -> Operation {
    Operation::Clear {
        target: Refs::find(
            SheetRef {
                sheet: "S3".to_owned(),
            },
            search(),
        ),
        notes: Notes::Keep,
    }
}

fn clear_cell(sheet: &str, row: u32) -> Operation {
    Operation::Clear {
        target: (Reference::Cells(CellsRef {
            sheet: sheet.to_owned(),
            first: CellPos { row, col: 0 },
            last: CellPos { row, col: 0 },
        }))
        .into(),
        notes: Notes::Keep,
    }
}

fn unicode_sheet() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut base = Workbook::new();
    let mut sheet = base.sheet_builder("Ñandú");
    for row in 0..6 {
        sheet.set(
            CellPos { row, col: 0 },
            &cell(Value::Number(f64::from(row)), None, false),
        )?;
    }
    sheet.finish();
    Ok(base)
}

/// The workbooks and plans whose planned run is checked for its shape and for what it leaves.
const EXAMPLES: [&str; 22] = [
    "same_sheet_deletes",
    "deletions_of_two_sheets",
    "deletes_past_other_sheet",
    "disjoint_deletes",
    "hidden_rows",
    "hidden_columns",
    "column_insertions",
    "calculations",
    "selection_between_deletions",
    "unicode_same_case",
    "unicode_other_case",
    "hiding_by_dependents",
    "hiding_past_other_sheet_deletion",
    "find_past_read_sheet_delete",
    "find_past_hiding_it_reads",
    "find_between_deletes",
    "find_between_hidings",
    "conversions",
    "conversions_apart",
    "conversion_of_a_reader",
    "deletes_beside_an_array",
    "delete_covering_an_array",
];

fn example(name: &str) -> Result<(Workbook, Vec<Operation>), Box<dyn std::error::Error>> {
    let calculate = Operation::Calculate { now: NOW };
    Ok(match name {
        "same_sheet_deletes" => (fresh()?, vec![rows("S1", 3, 1), rows("S1", 3, 1)]),
        "deletions_of_two_sheets" => (
            fresh()?,
            vec![rows("S3", 2, 1), rows("S1", 0, 1), rows("S3", 1, 1)],
        ),
        "deletes_past_other_sheet" => (
            fresh()?,
            vec![rows("S1", 3, 1), columns("S2", 0, 1), rows("S1", 3, 1)],
        ),
        "disjoint_deletes" => (fresh()?, vec![rows("S1", 5, 1), rows("S1", 0, 1)]),
        "hidden_rows" => (fresh()?, vec![hide_s1(1, 2), hide_s1(3, 1), show_s1(2, 1)]),
        "hidden_columns" => (
            fresh()?,
            vec![
                hide_columns_s1(1, 2),
                hide_columns_s1(3, 1),
                show_columns_s1(2, 1),
            ],
        ),
        "column_insertions" => (
            fresh()?,
            vec![
                Operation::insert_columns("S1", 1..2),
                Operation::insert_columns("S1", 1..3),
            ],
        ),
        "calculations" => (
            fresh()?,
            vec![
                calculate.clone(),
                calculate.clone(),
                rows("S1", 0, 1),
                calculate,
            ],
        ),
        "selection_between_deletions" => (
            fresh()?,
            vec![rows("S1", 3, 1), select_s3(), rows("S1", 3, 1)],
        ),
        "unicode_same_case" => (
            unicode_sheet()?,
            vec![
                rows("Ñandú", 1, 1),
                clear_cell("Ñandú", 4),
                rows("Ñandú", 1, 1),
            ],
        ),
        "unicode_other_case" => (
            unicode_sheet()?,
            vec![
                rows("Ñandú", 1, 1),
                clear_cell("ñandú", 4),
                rows("Ñandú", 1, 1),
            ],
        ),
        other => return example_found_by_search(other),
    })
}

/// The examples of hiding and showing, of the search and of the conversions.
fn example_found_by_search(
    name: &str,
) -> Result<(Workbook, Vec<Operation>), Box<dyn std::error::Error>> {
    Ok(match name {
        // Found by the random search. In this workbook some formulas depend on the hidden rows and
        // the caches are not the calculated ones, so hiding and showing rows that were shown marks
        // formulas stale, which showing alone would not.
        "hiding_by_dependents" => (
            workbook(70484)?,
            vec![
                Operation::hide_rows("S3", [5..7, 5..6]),
                Operation::show_rows("S3", [6..8, 4..6]),
            ],
        ),
        // Past a deletion of another sheet the formulas that depend on hidden rows are found in a
        // different workbook.
        "hiding_past_other_sheet_deletion" => (
            workbook(18535)?,
            vec![
                Operation::hide_rows("S1", 5..7),
                rows("S3", 0, 2),
                Operation::show_rows("S1", [5..7, 8..9]),
            ],
        ),
        // The formula of `S1` adds up cells of `S2`: the search sees it after the first deletion
        // only, which the second deletion would change if it went before the search.
        "find_past_read_sheet_delete" => (
            text_result("SUM(S2!B2:B5)>6")?,
            vec![rows("S2", 1, 1), find_in("S1"), rows("S2", 1, 1)],
        ),
        "find_past_hiding_it_reads" => (
            text_result("SUBTOTAL(103,B1:B4)>2")?,
            vec![hide_s1(0, 1), find_in("S1"), hide_s1(1, 1)],
        ),
        // No formula of `S1` reads `S2`, but a selection is a boundary of the plan, so no deletion
        // crosses the search.
        "find_between_deletes" => (
            text_result("SUM(B1:B4)>3")?,
            vec![rows("S2", 1, 1), find_in("S1"), rows("S2", 1, 1)],
        ),
        "find_between_hidings" => (
            text_result("SUM(B1:B4)>3")?,
            vec![hide_s1(0, 1), find_in("S1"), hide_s1(1, 1)],
        ),
        // The formulas of D5:D8 read the cells of their own rows in A and B, which D1:D4 does not hold.
        "conversions" => (
            simple()?,
            vec![convert("S1", (0, 3), (3, 3)), convert("S1", (4, 3), (7, 3))],
        ),
        "conversions_apart" => (
            simple()?,
            vec![convert("S1", (2, 3), (3, 3)), convert("S1", (6, 4), (7, 4))],
        ),
        // E1:E4 read D1:D4: the calculation between the two conversions gives them what D holds
        // once converted.
        "conversion_of_a_reader" => (
            simple()?,
            vec![convert("S1", (0, 3), (3, 3)), convert("S1", (0, 4), (3, 4))],
        ),
        "deletes_beside_an_array" => (
            array_sheet()?,
            vec![rows("S1", 6, 1), rows("S1", 6, 1), rows("S1", 6, 1)],
        ),
        "delete_covering_an_array" => (array_sheet()?, vec![rows("S1", 6, 1), rows("S1", 0, 3)]),
        other => return Err(format!("no example {other}").into()),
    })
}

/// The plan of the example `name`.
fn plan_of_example(
    name: &str,
) -> Result<(Vec<Operation>, Vec<Operation>), Box<dyn std::error::Error>> {
    let (base, operations) = example(name)?;
    Ok((planned(&base, &operations), operations))
}

#[test]
fn every_planned_example_gives_what_the_operations_in_order_give() -> TestResult {
    for name in EXAMPLES {
        let (base, operations) = example(name)?;
        assert!(agrees(&base, &operations), "{name}");
    }
    Ok(())
}

#[test]
fn same_sheet_deletes_fuse() -> TestResult {
    let (plan, _) = plan_of_example("same_sheet_deletes")?;
    assert_eq!(plan, vec![rows("S1", 3, 2)]);
    Ok(())
}

#[test]
fn deletions_of_two_sheets_keep_their_order_when_a_range_of_sheets_is_read() -> TestResult {
    let (plan, operations) = plan_of_example("deletions_of_two_sheets")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn deletes_fuse_past_other_sheet() -> TestResult {
    let (plan, _) = plan_of_example("deletes_past_other_sheet")?;
    assert_eq!(plan, vec![rows("S1", 3, 2), columns("S2", 0, 1)]);
    Ok(())
}

#[test]
fn disjoint_deletes_make_runs() -> TestResult {
    let (plan, _) = plan_of_example("disjoint_deletes")?;
    assert_eq!(plan, vec![Operation::delete_rows("S1", [0..1, 5..6])]);
    Ok(())
}

#[test]
fn runs_equal_deletes_one_by_one() -> TestResult {
    let base = fresh()?;
    let at_once = [Operation::delete_rows("S2", [1..3, 5..6])];
    let by_one = [rows("S2", 5, 1), rows("S2", 1, 2)];
    let (mut left, mut right) = (base.clone(), base.clone());
    execute_with(&mut left, &at_once, NOW, &Clipboard::new())?;
    execute_with(&mut right, &by_one, NOW, &Clipboard::new())?;
    assert_eq!(left.fingerprint(), right.fingerprint());
    Ok(())
}

#[test]
fn runs_of_deletions_in_any_order_that_overlap_or_are_empty_give_their_union() -> TestResult {
    let base = fresh()?;
    let loose = [Operation::delete_rows("S2", [5..6, 2..3, 9..9, 1..3, 2..4])];
    let by_one = [rows("S2", 5, 1), rows("S2", 1, 3)];
    let (mut left, mut right) = (base.clone(), base.clone());
    execute_with(&mut left, &loose, NOW, &Clipboard::new())?;
    execute_with(&mut right, &by_one, NOW, &Clipboard::new())?;
    assert_eq!(left.fingerprint(), right.fingerprint());
    Ok(())
}

type RunPastTheLines = (Workbook, Workbook, Result<Stats, sheetrs_ops::Error>);

fn run_past_the_lines() -> Result<RunPastTheLines, Box<dyn std::error::Error>> {
    let base = fresh()?;
    let mut book = base.clone();
    let result = execute_with(
        &mut book,
        &[Operation::Delete {
            target: Refs::of(vec![
                RowsRef {
                    sheet: "S2".to_owned(),
                    first: 1,
                    count: 1,
                }
                .into(),
                RowsRef {
                    sheet: "S2".to_owned(),
                    first: u32::MAX,
                    count: 2,
                }
                .into(),
            ]),
        }],
        NOW,
        &Clipboard::new(),
    );
    Ok((base, book, result))
}

#[test]
fn runs_past_the_lines_are_refused() -> TestResult {
    let (_, _, result) = run_past_the_lines()?;
    assert!(
        matches!(&result, Err(sheetrs_ops::Error::Operation(0, cause)) if matches!(**cause, sheetrs_ops::Error::SpanBeyondSheet)),
        "{result:?}"
    );
    Ok(())
}

#[test]
fn runs_past_the_lines_change_nothing() -> TestResult {
    let (base, book, _) = run_past_the_lines()?;
    assert_eq!(book.fingerprint(), base.fingerprint());
    Ok(())
}

#[test]
fn insertion_stops_fusion() -> TestResult {
    let base = fresh()?;
    let insert = Operation::insert_rows("S1", 0..1);
    let operations = [rows("S1", 3, 1), insert, rows("S1", 3, 1)];
    assert_eq!(planned(&base, &operations), operations.to_vec());
    Ok(())
}

#[test]
fn hidden_runs_fuse() -> TestResult {
    let (plan, _) = plan_of_example("hidden_rows")?;
    assert_eq!(plan, vec![hide_s1(1, 3), show_s1(2, 1)]);
    Ok(())
}

#[test]
fn hidden_columns_fuse() -> TestResult {
    let (plan, _) = plan_of_example("hidden_columns")?;
    // What is left is the last state of each column: column 2 shown, columns 1 and 3 hidden.
    assert_eq!(
        plan,
        vec![
            show_columns_s1(2, 1),
            Operation::hide_columns("S1", [1..2, 3..4])
        ]
    );
    Ok(())
}

#[test]
fn consecutive_column_insertions_keep_their_order() -> TestResult {
    let (plan, operations) = plan_of_example("column_insertions")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn calculations_fuse() -> TestResult {
    let (plan, _) = plan_of_example("calculations")?;
    // The one that ends the plan stays: it carries its own clock, which can differ from the one
    // the final calculation of the run uses.
    assert_eq!(
        plan,
        vec![
            Operation::Calculate { now: NOW },
            rows("S1", 0, 1),
            Operation::Calculate { now: NOW }
        ]
    );
    Ok(())
}

#[test]
fn a_selection_blocks_the_moving_of_deletions() -> TestResult {
    let (plan, operations) = plan_of_example("selection_between_deletions")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn a_clear_of_the_same_unicode_sheet_name_keeps_order() -> TestResult {
    let (plan, operations) = plan_of_example("unicode_same_case")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn a_clear_of_a_unicode_sheet_name_in_another_case_keeps_order() -> TestResult {
    let (plan, operations) = plan_of_example("unicode_other_case")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn find_keeps_order_with_deleted_sheet() -> TestResult {
    let base = fresh()?;
    let operations = [rows("S1", 3, 1), find_in("S1"), rows("S1", 3, 1)];
    assert_eq!(planned(&base, &operations), operations.to_vec());
    Ok(())
}

/// Three sheets: `S1` has in `A1` a formula whose text result depends on `condition`, and `S2`
/// has the number 3 in `B2:B5`; calculated.
fn text_result(condition: &str) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut first = workbook.sheet_builder("S1");
    first.set(
        CellPos { row: 0, col: 0 },
        &cell(
            Value::Number(0.0),
            Some(&format!("IF({condition},\"x\",\"y\")")),
            true,
        ),
    )?;
    for row in 0..4 {
        first.set(
            CellPos { row, col: 1 },
            &cell(Value::Number(1.0), None, false),
        )?;
    }
    first.finish();
    let mut second = workbook.sheet_builder("S2");
    for row in 1..5 {
        second.set(
            CellPos { row, col: 1 },
            &cell(Value::Number(3.0), None, false),
        )?;
    }
    second.finish();
    workbook.sheet_builder("S3").finish();
    sheetrs_calc::recalculate(
        &mut workbook,
        sheetrs_calc::Options {
            now: NOW,
            all: true,
        },
    )?;
    Ok(workbook)
}

/// A search of a sheet whose cells are emptied: an operation whose references come from reading the sheet.
fn find_in(sheet: &str) -> Operation {
    Operation::Clear {
        target: Refs::find(
            SheetRef {
                sheet: sheet.to_owned(),
            },
            search(),
        ),
        notes: Notes::Keep,
    }
}

#[test]
fn hiding_keeps_order_when_formulas_read_it() -> TestResult {
    let (plan, operations) = plan_of_example("hiding_by_dependents")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn hiding_keeps_order_past_a_deletion_of_another_sheet() -> TestResult {
    let (plan, operations) = plan_of_example("hiding_past_other_sheet_deletion")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn find_keeps_order_past_read_sheet_delete() -> TestResult {
    let (plan, operations) = plan_of_example("find_past_read_sheet_delete")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn find_keeps_order_past_hiding_it_reads() -> TestResult {
    let (plan, operations) = plan_of_example("find_past_hiding_it_reads")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn find_keeps_order_past_hiding_through_indirect() -> TestResult {
    let base = text_result("SUM(INDIRECT(\"B1:B4\"))>3")?;
    let hide = |first| Operation::hide_rows("S1", first..first + 1);
    let operations = [hide(0), find_in("S1"), hide(1)];
    assert_eq!(planned(&base, &operations), operations.to_vec());
    Ok(())
}

#[test]
fn find_blocks_delete_moves() -> TestResult {
    let (plan, operations) = plan_of_example("find_between_deletes")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn find_blocks_hiding_moves() -> TestResult {
    let (plan, operations) = plan_of_example("find_between_hidings")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn calculations_kept_when_iterating() -> TestResult {
    let mut base = fresh()?;
    let mut settings = base.settings().clone();
    settings.iteration.enabled = true;
    base.set_settings(settings);
    let calculate = Operation::Calculate { now: NOW };
    let all = Operation::CalculateAll { now: NOW };
    for operations in [
        vec![calculate.clone(), calculate.clone(), rows("S1", 0, 1)],
        vec![all.clone(), all.clone()],
        vec![calculate.clone(), all],
        vec![rows("S1", 0, 1), calculate],
    ] {
        assert_eq!(planned(&base, &operations), operations);
    }
    Ok(())
}

#[test]
fn a_failure_names_the_operation_in_the_order_it_was_written() -> TestResult {
    let mut base = fresh()?;
    let operations = [rows("S1", 3, 1), rows("S2", 3, 1), rows("Nope", 0, 1)];
    let failed = execute_with(&mut base, &operations, NOW, &Clipboard::new());
    assert!(
        matches!(&failed, Err(sheetrs_ops::Error::Operation(2, cause)) if matches!(&**cause, sheetrs_ops::Error::NoSuchSheet(sheet) if sheet == "Nope")),
        "{failed:?}"
    );
    Ok(())
}

#[test]
fn conversions_fuse_into_one_operation() -> TestResult {
    let (plan, _) = plan_of_example("conversions")?;
    assert_eq!(
        plan,
        vec![Operation::to_values_ranges(
            "S1",
            &[
                (CellPos { row: 0, col: 3 }, CellPos { row: 3, col: 3 }),
                (CellPos { row: 4, col: 3 }, CellPos { row: 7, col: 3 })
            ]
        )]
    );
    Ok(())
}

#[test]
fn conversions_apart_fuse_too() -> TestResult {
    let (plan, _) = plan_of_example("conversions_apart")?;
    assert_eq!(
        plan,
        vec![Operation::to_values_ranges(
            "S1",
            &[
                (CellPos { row: 2, col: 3 }, CellPos { row: 3, col: 3 }),
                (CellPos { row: 6, col: 4 }, CellPos { row: 7, col: 4 })
            ]
        )]
    );
    Ok(())
}

#[test]
fn conversion_of_a_reader_keeps_order() -> TestResult {
    let (plan, operations) = plan_of_example("conversion_of_a_reader")?;
    assert_eq!(plan, operations);
    Ok(())
}

#[test]
fn conversions_with_a_boundary_between_keep_order() -> TestResult {
    let base = simple()?;
    let operations = [
        convert("S1", (2, 3), (3, 3)),
        Operation::Calculate { now: NOW },
        convert("S1", (6, 3), (7, 3)),
    ];
    assert_eq!(planned(&base, &operations), operations.to_vec());
    Ok(())
}

fn array_sheet() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.fill_array(
        CellPos { row: 0, col: 0 },
        CellPos { row: 2, col: 0 },
        "ROW(1:3)",
    )?;
    for row in 5..12 {
        builder.set(
            CellPos { row, col: 0 },
            &cell(Value::Number(f64::from(row)), None, false),
        )?;
    }
    builder.finish();
    Ok(workbook)
}

#[test]
fn deletes_fuse_beside_an_array_formula() -> TestResult {
    let (plan, _) = plan_of_example("deletes_beside_an_array")?;
    assert_eq!(plan, vec![rows("S1", 6, 3)]);
    Ok(())
}

#[test]
fn deletes_cutting_an_array_formula_keep_order() -> TestResult {
    let base = array_sheet()?;
    // Neither deletion covers the array formula alone, and together they would.
    let operations = [rows("S1", 0, 1), rows("S1", 0, 2)];
    assert_eq!(planned(&base, &operations), operations.to_vec());
    Ok(())
}

#[test]
fn deletes_cutting_an_array_formula_give_what_the_operations_in_order_give() -> TestResult {
    let base = array_sheet()?;
    let operations = [rows("S1", 0, 1), rows("S1", 0, 2)];
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn a_deletion_that_covers_an_array_formula_whole_fuses_with_one_beside_it() -> TestResult {
    let (plan, _) = plan_of_example("delete_covering_an_array")?;
    assert_eq!(plan, vec![Operation::delete_rows("S1", [0..3, 6..7])]);
    Ok(())
}

fn formula_of(workbook: &Workbook, sheet: &str, row: u32, col: u32) -> Option<String> {
    workbook
        .sheet(sheet)?
        .get(CellPos { row, col })
        .and_then(|found| match found.formula? {
            sheetrs_core::FormulaRef::Text(text) => Some(text.to_owned()),
            sheetrs_core::FormulaRef::Shared { .. } => None,
        })
}

#[test]
fn second_delete_keeps_ref_error() -> TestResult {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(
        CellPos { row: 0, col: 0 },
        &cell(Value::Number(1.0), Some("A2+1"), false),
    )?;
    sheet.set(
        CellPos { row: 1, col: 0 },
        &cell(Value::Number(2.0), None, false),
    )?;
    sheet.set(
        CellPos { row: 5, col: 0 },
        &cell(Value::Number(3.0), None, false),
    )?;
    sheet.finish();
    execute_with(
        &mut workbook,
        &[rows("S1", 1, 1), rows("S1", 4, 1)],
        NOW,
        &Clipboard::new(),
    )?;
    assert_eq!(
        formula_of(&workbook, "S1", 0, 0).as_deref(),
        Some("#REF!+1")
    );
    Ok(())
}

#[test]
fn moved_name_marks_readers_stale() -> TestResult {
    let mut workbook = Workbook::new();
    let mut first = workbook.sheet_builder("S1");
    for row in 0..6 {
        first.set(
            CellPos { row, col: 0 },
            &cell(Value::Number(1.0), None, false),
        )?;
    }
    first.finish();
    let mut second = workbook.sheet_builder("S2");
    second.set(
        CellPos { row: 0, col: 0 },
        &cell(Value::Number(4.0), Some("SUM(tot)"), false),
    )?;
    second.finish();
    workbook.define_name(NamedExpression {
        name: "tot".to_owned(),
        scope: None,
        expression: "S1!$A$1:$A$4".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    sheetrs_ops::apply(&mut workbook, &rows("S1", 3, 1))?;
    let stale = workbook
        .sheet("S2")
        .and_then(|view| view.get(CellPos { row: 0, col: 0 }))
        .map(|found| found.stale);
    assert_eq!(stale, Some(true));
    Ok(())
}

/// What running `operations` one by one leaves when the formulas that are marked stale are calculated before each
/// operation, so that no operation reads a result that is out of date.
fn run_calculating_before_each_operation(
    base: &Workbook,
    operations: &[Operation],
) -> Option<(u64, usize)> {
    use sheetrs_calc::{Options, recalculate};
    let mut workbook = base.clone();
    let clipboard = Clipboard::new();
    let everything = Options {
        now: NOW,
        all: false,
    };
    let mut circular = 0;
    for operation in operations {
        circular += recalculate(&mut workbook, everything).ok()?.circular;
        sheetrs_ops::apply_with(&mut workbook, operation, &clipboard).ok()?;
    }
    circular += recalculate(&mut workbook, everything).ok()?.circular;
    Some((workbook.fingerprint(), circular))
}

proptest! {
    #![proptest_config(cases(500))]

    /// Calculating the stale formulas before each operation leaves what the run leaves, which calculates only what the
    /// operations that read results need.
    #[test]
    fn a_plan_leaves_what_calculating_before_each_operation_leaves(seed in any::<u64>(), operations in plan_of(12)) {
        let base = workbook(seed).expect("a workbook");
        let kept = outcome(&base, &operations, false);
        let alone = run_calculating_before_each_operation(&base, &operations);
        match (kept, alone) {
            (Some((left, order)), Some((right, circular))) => {
                // Where a formula reads itself, what it holds depends on how often it was calculated.
                if order.circular == 0 && circular == 0 {
                    prop_assert!(left == right, "{operations:#?}");
                }
            }
            (None, None) => {}
            _ => prop_assert!(false, "one of them fails\n{operations:#?}"),
        }
    }
}

/// How many operations the plan of two deletions of a row of `S1` with `between` them has, on a
/// workbook whose formula is `formula`.
fn planned_around(between: Operation, formula: &str) -> usize {
    let mut workbook = Workbook::new();
    for name in SHEETS {
        workbook.sheet_builder(name).finish();
    }
    workbook.define_name(NamedExpression {
        name: "tot".to_owned(),
        scope: None,
        expression: formula.to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    let plan = [rows("S1", 0, 1), between, rows("S1", 0, 1)];
    sheetrs_ops::optimize(&workbook, &plan).operations().len()
}

fn add_sheet() -> Operation {
    Operation::AddSheet {
        name: "T1".to_owned(),
        position: 0,
    }
}

#[test]
fn deletions_fuse_past_an_added_sheet() {
    assert_eq!(planned_around(add_sheet(), "S2!$A$1"), 2);
}

#[test]
fn deletions_fuse_past_a_moved_sheet() {
    let moved = Operation::MoveSheet {
        sheet: "S2".to_owned(),
        position: 0,
    };
    assert_eq!(planned_around(moved, "S2!$A$1"), 2);
}

#[test]
fn deletions_fuse_after_a_sheet_rename_that_is_not_taken() {
    let mut workbook = Workbook::new();
    for name in SHEETS {
        workbook.sheet_builder(name).finish();
    }
    let refused = Operation::RenameSheet {
        sheet: "S1".to_owned(),
        name: "S2".to_owned(),
    };
    let plan = [refused, rows("S1", 0, 1), rows("S1", 0, 1)];
    assert_eq!(
        sheetrs_ops::optimize(&workbook, &plan).operations().len(),
        2
    );
}

#[test]
fn deletions_fuse_past_a_renamed_name() {
    let renamed = Operation::RenameName {
        target: sheetrs_ops::NameRef {
            name: "tot".to_owned(),
            sheet: None,
        },
        new_name: "sum_a".to_owned(),
    };
    assert_eq!(planned_around(renamed, "S2!$A$1"), 2);
}

#[test]
fn deletions_fuse_past_a_hidden_sheet() {
    assert_eq!(planned_around(shown("S2", true), "S2!$A$1"), 2);
}

#[test]
fn deletions_fuse_past_a_shown_sheet() {
    assert_eq!(planned_around(shown("S1", false), "S2!$A$1"), 2);
}

#[test]
fn deletions_keep_their_order_around_a_new_sheet_when_a_range_of_sheets_is_read() {
    assert_eq!(planned_around(add_sheet(), "SUM(S1:S3!$A$1)"), 3);
}

#[test]
fn deletions_keep_their_order_around_a_moved_sheet_when_a_name_reads_the_first_one() {
    let moved = Operation::MoveSheet {
        sheet: "S2".to_owned(),
        position: 0,
    };
    assert_eq!(planned_around(moved, "$A$5"), 3);
}
