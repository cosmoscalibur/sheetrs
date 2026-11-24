//! The lazy plan against running the operations in order, on random plans over workbooks with
//! several sheets, formulas, defined names, hidden rows and stale caches.

use sheetrs_calc::Clock;
use sheetrs_core::{
    Cell, CellPos, Formula, LineAttrs, LineVisibility, NamedExpression, Value, Workbook,
};
use sheetrs_ops::{
    Caches, CellsRef, Clipboard, ColumnsRef, Frame, Matching, Needle, Operation, Reference,
    RowsRef, Search, SearchIn, Selection, SheetRef, Stats, execute_in, execute_planned_in,
    optimize,
};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const SHEETS: [&str; 3] = ["S1", "S2", "S3"];
const NOW: Clock = Clock::Fixed(45_000.5);

/// A small generator of numbers, so that a failing plan can be run again from its seed.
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

    fn sheet(&mut self) -> String {
        SHEETS[self.below(3) as usize].to_owned()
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

fn runs(rng: &mut Rng, limit: u32) -> Vec<(u32, u32)> {
    let mut found = vec![(rng.below(limit), 1 + rng.below(2))];
    if rng.below(3) == 0 {
        found.push((rng.below(limit), 1 + rng.below(2)));
    }
    found
}

fn reference(rng: &mut Rng) -> Reference {
    let sheet = rng.sheet();
    match rng.below(4) {
        0 => Reference::Sheet(SheetRef { sheet }),
        1 => Reference::Rows(RowsRef {
            sheet,
            first: rng.below(8),
            count: 1 + rng.below(2),
        }),
        2 => Reference::Columns(ColumnsRef {
            sheet,
            first: rng.below(6),
            count: 1 + rng.below(2),
        }),
        _ => {
            let (row, col) = (rng.below(8), rng.below(6));
            Reference::Cells(CellsRef {
                sheet,
                first: CellPos { row, col },
                last: CellPos {
                    row: row + rng.below(3),
                    col: col + rng.below(3),
                },
            })
        }
    }
}

fn search(needle: Needle) -> Search {
    Search {
        text: "x".to_owned(),
        matching: Matching::Whole,
        case_sensitive: false,
        by_row: false,
        needle,
    }
}

fn operation(rng: &mut Rng, counter: &mut u32) -> Operation {
    let sheet = rng.sheet();
    match rng.below(24) {
        0..=3 => Operation::DeleteRows {
            sheet,
            first: rng.below(9),
            count: 1 + rng.below(2),
        },
        4..=6 => Operation::DeleteColumns {
            sheet,
            first: rng.below(6),
            count: 1 + rng.below(2),
        },
        7 => Operation::AddRows {
            sheet,
            first: rng.below(8),
            count: 1 + rng.below(2),
        },
        8 => Operation::AddColumns {
            sheet,
            first: rng.below(6),
            count: 1,
        },
        9 | 10 => Operation::HideRows {
            sheet,
            runs: runs(rng, 9),
        },
        11 => Operation::ShowRows {
            sheet,
            runs: runs(rng, 9),
        },
        12 => Operation::HideColumns {
            sheet,
            runs: runs(rng, 6),
        },
        13 => Operation::ShowColumns {
            sheet,
            runs: runs(rng, 6),
        },
        14..=16 => {
            let (row, col) = (rng.below(8), rng.below(6));
            Operation::ToValues {
                sheet,
                first: CellPos { row, col },
                last: CellPos {
                    row: row + rng.below(3),
                    col: col + rng.below(3),
                },
            }
        }
        17 => Operation::Clear {
            target: reference(rng),
        },
        18 => Operation::Select {
            references: vec![reference(rng), reference(rng)],
        },
        19 => Operation::Find {
            target: Reference::Sheet(SheetRef { sheet }),
            search: search(if rng.below(4) == 0 {
                Needle::Computed
            } else {
                Needle::Constant
            }),
            scope: None,
        },
        20 => {
            if rng.below(2) == 0 {
                Operation::ClearSelected
            } else {
                Operation::ToValuesSelected
            }
        }
        21 => {
            if rng.below(2) == 0 {
                Operation::Calculate { now: NOW }
            } else {
                Operation::CalculateAll { now: NOW }
            }
        }
        22 => {
            *counter += 1;
            Operation::AddName {
                target: sheetrs_ops::NameRef {
                    name: format!("n{counter}"),
                    sheet: None,
                },
                expression: "S1!$B$1:$B$3".to_owned(),
            }
        }
        _ => Operation::FindReplace {
            target: Reference::Sheet(SheetRef { sheet }),
            search: Search {
                text: "1".to_owned(),
                ..search(Needle::Constant)
            },
            replacement: "2".to_owned(),
            scope: None,
            mode: SearchIn::Formulas,
        },
    }
}

fn plan_of(seed: u64, length: u32) -> Vec<Operation> {
    let mut rng = Rng(seed.wrapping_mul(0x9E37_79B9_7F4A_7C15) | 1);
    let mut counter = 0;
    (0..length)
        .map(|_| operation(&mut rng, &mut counter))
        .collect()
}

/// What running `operations` leaves: the workbook, the selection and the counts, or that it
/// failed.
fn outcome(
    base: &Workbook,
    operations: &[Operation],
    lazy: bool,
) -> Option<(u64, Selection, Stats)> {
    let mut workbook = base.clone();
    let mut selection = Selection::new();
    let clipboard = Clipboard::new();
    let stats = if lazy {
        execute_planned_in(
            &mut workbook,
            operations,
            Frame::Sequential,
            Caches::Verified,
            NOW,
            &clipboard,
            &mut selection,
        )
    } else {
        execute_in(&mut workbook, operations, NOW, &clipboard, &mut selection)
    }
    .ok()?;
    Some((workbook.fingerprint(), selection, stats))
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
    let _ = execute_in(
        &mut left,
        operations,
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
    );
    let _ = execute_planned_in(
        &mut right,
        operations,
        Frame::Sequential,
        Caches::Verified,
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
    );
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
        (Some((left, selected, order)), Some((right, kept, planned))) => {
            // Where a formula reads itself, what it holds depends on how often it was calculated.
            order.circular > 0 || planned.circular > 0 || (left == right && selected == kept)
        }
        (None, None) => true,
        _ => false,
    }
}

/// The shortest plan, by dropping operations, that still disagrees.
fn shrink(base: &Workbook, mut operations: Vec<Operation>) -> Vec<Operation> {
    let mut index = 0;
    while index < operations.len() {
        let mut shorter = operations.clone();
        shorter.remove(index);
        if agrees(base, &shorter) {
            index += 1;
        } else {
            operations = shorter;
        }
    }
    operations
}

fn check(seeds: std::ops::Range<u64>, length: u32) -> TestResult {
    for seed in seeds {
        let base = workbook(seed)?;
        let operations = plan_of(seed, length);
        if !agrees(&base, &operations) {
            let small = shrink(&base, operations);
            let plan = optimize(&base, &small, Frame::Sequential, Caches::Verified)?;
            return Err(format!(
                "seed {seed} disagrees\nin order: {small:#?}\nplanned: {:#?}\n{}",
                plan.operations(),
                difference(&base, &small)
            )
            .into());
        }
    }
    Ok(())
}

/// How many plans each test tries: `SHEETRS_LAZY_SEEDS` raises it for a longer search.
fn seeds(default: u64) -> u64 {
    std::env::var("SHEETRS_LAZY_SEEDS")
        .ok()
        .and_then(|text| text.parse().ok())
        .unwrap_or(default)
}

/// The first seed of a longer search, `SHEETRS_LAZY_FROM`, to run a failing seed again.
fn first(default: u64) -> u64 {
    std::env::var("SHEETRS_LAZY_FROM")
        .ok()
        .and_then(|text| text.parse().ok())
        .unwrap_or(default)
}

#[test]
fn short_plans_match_order() -> TestResult {
    let from = first(0);
    check(from..from + seeds(300), 4)
}

#[test]
fn long_plans_match_order() -> TestResult {
    let from = first(1000);
    check(from..from + seeds(200), 12)
}

#[test]
fn rules_fire_on_random_plans() -> TestResult {
    let (mut shorter, mut lifted) = (0, 0);
    for seed in 0..200 {
        let base = workbook(seed)?;
        let operations = plan_of(seed, 12);
        let plan = optimize(&base, &operations, Frame::Sequential, Caches::Verified)?;
        shorter += usize::from(plan.operations().len() < operations.len());
        lifted += usize::from(plan.operations().iter().zip(&operations).any(
            |(planned, written)| {
                matches!(planned, Operation::ToValues { .. })
                    && !matches!(written, Operation::ToValues { .. })
            },
        ));
    }
    assert!(shorter > 20, "{shorter} plans got shorter");
    assert!(lifted > 5, "{lifted} plans moved a conversion");
    Ok(())
}

#[test]
fn deletions_only_match_order() -> TestResult {
    for seed in 0..150 {
        let base = workbook(seed)?;
        let mut rng = Rng(seed | 1);
        let operations: Vec<Operation> = (0..8)
            .map(|_| {
                let sheet = rng.sheet();
                if rng.below(2) == 0 {
                    Operation::DeleteRows {
                        sheet,
                        first: rng.below(9),
                        count: 1 + rng.below(2),
                    }
                } else {
                    Operation::DeleteColumns {
                        sheet,
                        first: rng.below(6),
                        count: 1 + rng.below(2),
                    }
                }
            })
            .collect();
        if !agrees(&base, &operations) {
            let small = shrink(&base, operations);
            return Err(format!("seed {seed}: {small:#?}\n{}", difference(&base, &small)).into());
        }
    }
    Ok(())
}

fn rows(sheet: &str, first: u32, count: u32) -> Operation {
    Operation::DeleteRows {
        sheet: sheet.to_owned(),
        first,
        count,
    }
}

fn columns(sheet: &str, first: u32, count: u32) -> Operation {
    Operation::DeleteColumns {
        sheet: sheet.to_owned(),
        first,
        count,
    }
}

fn convert(sheet: &str, first: (u32, u32), last: (u32, u32)) -> Operation {
    Operation::ToValues {
        sheet: sheet.to_owned(),
        first: CellPos {
            row: first.0,
            col: first.1,
        },
        last: CellPos {
            row: last.0,
            col: last.1,
        },
    }
}

fn planned(
    base: &Workbook,
    operations: &[Operation],
) -> Result<Vec<Operation>, sheetrs_ops::Error> {
    Ok(
        optimize(base, operations, Frame::Sequential, Caches::Verified)?
            .operations()
            .to_vec(),
    )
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

#[test]
fn same_sheet_deletes_fuse() -> TestResult {
    let base = fresh()?;
    let operations = [rows("S1", 3, 1), rows("S1", 3, 1)];
    assert_eq!(planned(&base, &operations)?, vec![rows("S1", 3, 2)]);
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn deletes_fuse_past_other_sheet() -> TestResult {
    let base = fresh()?;
    let operations = [rows("S1", 3, 1), columns("S2", 0, 1), rows("S1", 3, 1)];
    assert_eq!(
        planned(&base, &operations)?,
        vec![rows("S1", 3, 2), columns("S2", 0, 1)]
    );
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn disjoint_deletes_make_runs() -> TestResult {
    let base = fresh()?;
    let operations = [rows("S1", 5, 1), rows("S1", 0, 1)];
    assert_eq!(
        planned(&base, &operations)?,
        vec![Operation::DeleteRowRuns {
            sheet: "S1".to_owned(),
            runs: vec![(0, 1), (5, 1)],
        }]
    );
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn runs_equal_deletes_one_by_one() -> TestResult {
    let base = fresh()?;
    let at_once = [Operation::DeleteRowRuns {
        sheet: "S2".to_owned(),
        runs: vec![(1, 2), (5, 1)],
    }];
    let by_one = [rows("S2", 5, 1), rows("S2", 1, 2)];
    let (mut left, mut right) = (base.clone(), base.clone());
    execute_in(
        &mut left,
        &at_once,
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
    )?;
    execute_in(
        &mut right,
        &by_one,
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
    )?;
    assert_eq!(left.fingerprint(), right.fingerprint());
    Ok(())
}

#[test]
fn runs_any_order_overlap_empty_delete_union() -> TestResult {
    let base = fresh()?;
    let loose = [Operation::DeleteRowRuns {
        sheet: "S2".to_owned(),
        runs: vec![(5, 1), (2, 1), (9, 0), (1, 2), (2, 2)],
    }];
    let by_one = [rows("S2", 5, 1), rows("S2", 1, 3)];
    let (mut left, mut right) = (base.clone(), base.clone());
    execute_in(
        &mut left,
        &loose,
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
    )?;
    execute_in(
        &mut right,
        &by_one,
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
    )?;
    assert_eq!(left.fingerprint(), right.fingerprint());
    Ok(())
}

#[test]
fn runs_past_the_lines_change_nothing() -> TestResult {
    let base = fresh()?;
    let mut book = base.clone();
    let result = execute_in(
        &mut book,
        &[Operation::DeleteRowRuns {
            sheet: "S2".to_owned(),
            runs: vec![(1, 1), (u32::MAX, 2)],
        }],
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
    );
    assert!(result.is_err());
    assert_eq!(book.fingerprint(), base.fingerprint());
    Ok(())
}

#[test]
fn insertion_stops_fusion() -> TestResult {
    let base = fresh()?;
    let insert = Operation::AddRows {
        sheet: "S1".to_owned(),
        first: 0,
        count: 1,
    };
    let operations = [rows("S1", 3, 1), insert, rows("S1", 3, 1)];
    assert_eq!(planned(&base, &operations)?, operations.to_vec());
    Ok(())
}

#[test]
fn conversion_goes_before_deletion() -> TestResult {
    let base = simple()?;
    // The formulas of S1 read only cells of S1 that the deletions leave, so the cone of what is
    // converted is out of reach of both.
    let operations = [
        rows("S2", 0, 1),
        columns("S1", 2, 1),
        convert("S1", (1, 2), (3, 3)),
    ];
    let plan = planned(&base, &operations)?;
    assert!(matches!(plan[0], Operation::ToValues { .. }), "{plan:?}");
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn conversion_stays_after_read_deleted() -> TestResult {
    let base = simple()?;
    let operations = [rows("S1", 2, 1), convert("S1", (0, 3), (0, 3))];
    assert_eq!(planned(&base, &operations)?, operations.to_vec());
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn conversion_stays_with_stale_caches() -> TestResult {
    let base = workbook(1)?;
    let operations = [
        rows("S2", 0, 1),
        columns("S1", 0, 1),
        convert("S1", (0, 2), (3, 4)),
    ];
    assert_eq!(planned(&base, &operations)?, operations.to_vec());
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn hidden_runs_fuse() -> TestResult {
    let base = fresh()?;
    let hide = |first, count| Operation::HideRows {
        sheet: "S1".to_owned(),
        runs: vec![(first, count)],
    };
    let show = |first, count| Operation::ShowRows {
        sheet: "S1".to_owned(),
        runs: vec![(first, count)],
    };
    let operations = [hide(1, 2), hide(3, 1), show(2, 1)];
    assert!(planned(&base, &operations)?.len() < operations.len());
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn calculations_fuse_and_trailing_goes() -> TestResult {
    let base = fresh()?;
    let calculate = Operation::Calculate { now: NOW };
    let operations = [
        calculate.clone(),
        calculate.clone(),
        rows("S1", 0, 1),
        calculate,
    ];
    assert_eq!(
        planned(&base, &operations)?,
        vec![Operation::Calculate { now: NOW }, rows("S1", 0, 1)]
    );
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn select_blocks_delete_moves() -> TestResult {
    let base = fresh()?;
    let select = Operation::Select {
        references: vec![Reference::Sheet(SheetRef {
            sheet: "S3".to_owned(),
        })],
    };
    let operations = [rows("S1", 3, 1), select, rows("S1", 3, 1)];
    assert_eq!(planned(&base, &operations)?, operations.to_vec());
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn unicode_sheet_names_keep_order() -> TestResult {
    let mut base = Workbook::new();
    let mut sheet = base.sheet_builder("Ñandú");
    for row in 0..6 {
        sheet.set(
            CellPos { row, col: 0 },
            &cell(Value::Number(f64::from(row)), None, false),
        )?;
    }
    sheet.finish();
    for cleared in ["Ñandú", "ñandú"] {
        let clear = Operation::Clear {
            target: Reference::Cells(CellsRef {
                sheet: cleared.to_owned(),
                first: CellPos { row: 4, col: 0 },
                last: CellPos { row: 4, col: 0 },
            }),
        };
        let operations = [rows("Ñandú", 1, 1), clear, rows("Ñandú", 1, 1)];
        assert_eq!(
            planned(&base, &operations)?,
            operations.to_vec(),
            "{cleared}"
        );
        assert!(agrees(&base, &operations));
    }
    Ok(())
}

#[test]
fn find_keeps_order_with_deleted_sheet() -> TestResult {
    let base = fresh()?;
    let find = Operation::Find {
        target: Reference::Sheet(SheetRef {
            sheet: "S1".to_owned(),
        }),
        search: search(Needle::Constant),
        scope: None,
    };
    let operations = [rows("S1", 3, 1), find, rows("S1", 3, 1)];
    assert_eq!(planned(&base, &operations)?, operations.to_vec());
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

fn find_in(sheet: &str) -> Operation {
    Operation::Find {
        target: Reference::Sheet(SheetRef {
            sheet: sheet.to_owned(),
        }),
        search: search(Needle::Constant),
        scope: None,
    }
}

#[test]
fn hiding_keeps_order_when_formulas_read_it() -> TestResult {
    // Found by the random search. In this workbook some formulas depend on the hidden rows and
    // the caches are not the calculated ones, so hiding and showing rows that were shown marks
    // formulas stale, which showing alone would not.
    let base = workbook(70484)?;
    let hide = Operation::HideRows {
        sheet: "S3".to_owned(),
        runs: vec![(5, 2), (5, 1)],
    };
    let show = Operation::ShowRows {
        sheet: "S3".to_owned(),
        runs: vec![(6, 2), (4, 2)],
    };
    let operations = [hide, show];
    assert_eq!(planned(&base, &operations)?, operations.to_vec());
    assert!(agrees(&base, &operations));
    // Past a deletion of another sheet the formulas that depend on hidden rows are found in a
    // different workbook, so the order is kept too.
    let operations = [
        Operation::HideRows {
            sheet: "S1".to_owned(),
            runs: vec![(5, 2)],
        },
        rows("S3", 0, 2),
        Operation::ShowRows {
            sheet: "S1".to_owned(),
            runs: vec![(5, 2), (8, 1)],
        },
    ];
    assert_eq!(
        planned(&workbook(18535)?, &operations)?,
        operations.to_vec()
    );
    assert!(agrees(&workbook(18535)?, &operations));
    Ok(())
}

#[test]
fn find_keeps_order_past_read_sheet_delete() -> TestResult {
    // The formula of `S1` adds up cells of `S2`: the search sees it after the first deletion
    // only, which the second deletion would change if it went before the search.
    let base = text_result("SUM(S2!B2:B5)>6")?;
    let operations = [rows("S2", 1, 1), find_in("S1"), rows("S2", 1, 1)];
    assert_eq!(planned(&base, &operations)?, operations.to_vec());
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn find_keeps_order_past_hiding_it_reads() -> TestResult {
    let base = text_result("SUBTOTAL(103,B1:B4)>2")?;
    let hide = |first| Operation::HideRows {
        sheet: "S1".to_owned(),
        runs: vec![(first, 1)],
    };
    let operations = [hide(0), find_in("S1"), hide(1)];
    assert_eq!(planned(&base, &operations)?, operations.to_vec());
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn find_keeps_order_past_hiding_through_indirect() -> TestResult {
    let base = text_result("SUM(INDIRECT(\"B1:B4\"))>3")?;
    let hide = |first| Operation::HideRows {
        sheet: "S1".to_owned(),
        runs: vec![(first, 1)],
    };
    let operations = [hide(0), find_in("S1"), hide(1)];
    assert_eq!(planned(&base, &operations)?, operations.to_vec());
    Ok(())
}

#[test]
fn find_blocks_delete_moves() -> TestResult {
    // No formula of `S1` reads `S2`, but a selection is valid only for the operation that
    // follows it, so no deletion crosses the search.
    let base = text_result("SUM(B1:B4)>3")?;
    let operations = [rows("S2", 1, 1), find_in("S1"), rows("S2", 1, 1)];
    assert_eq!(planned(&base, &operations)?, operations.to_vec());
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn find_blocks_hiding_moves() -> TestResult {
    let base = text_result("SUM(B1:B4)>3")?;
    let hide = |first| Operation::HideRows {
        sheet: "S1".to_owned(),
        runs: vec![(first, 1)],
    };
    let operations = [hide(0), find_in("S1"), hide(1)];
    assert_eq!(planned(&base, &operations)?, operations.to_vec());
    assert!(agrees(&base, &operations));
    Ok(())
}

#[test]
fn original_frame_numbers_first_book() -> TestResult {
    let base = fresh()?;
    let sequential = optimize(
        &base,
        &[rows("S1", 3, 1), rows("S1", 3, 1)],
        Frame::Sequential,
        Caches::Verified,
    )?;
    let original = optimize(
        &base,
        &[rows("S1", 3, 2)],
        Frame::Original,
        Caches::Verified,
    )?;
    assert_eq!(sequential.operations(), original.operations());
    let twice = optimize(
        &base,
        &[rows("S1", 3, 1), rows("S1", 3, 1)],
        Frame::Original,
        Caches::Verified,
    )?;
    assert_eq!(twice.operations(), [rows("S1", 3, 1)]);
    Ok(())
}

#[test]
fn original_frame_matches_sequential() -> TestResult {
    let base = fresh()?;
    let hide = |first, count| Operation::HideRows {
        sheet: "S1".to_owned(),
        runs: vec![(first, count)],
    };
    let original = [rows("S1", 2, 1), hide(5, 1), convert("S1", (4, 3), (6, 4))];
    let sequential = [rows("S1", 2, 1), hide(4, 1), convert("S1", (3, 3), (5, 4))];
    let (mut left, mut right) = (base.clone(), base.clone());
    execute_planned_in(
        &mut left,
        &original,
        Frame::Original,
        Caches::Verified,
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
    )?;
    execute_in(
        &mut right,
        &sequential,
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
    )?;
    assert_eq!(left.fingerprint(), right.fingerprint());
    Ok(())
}

#[test]
fn original_frame_refuses_cell_find() -> TestResult {
    let base = fresh()?;
    let find = Operation::Find {
        target: Reference::Rows(RowsRef {
            sheet: "S1".to_owned(),
            first: 1,
            count: 1,
        }),
        search: search(Needle::Constant),
        scope: None,
    };
    assert!(matches!(
        optimize(&base, &[find], Frame::Original, Caches::Verified),
        Err(sheetrs_ops::Error::FrameUnsupported(0))
    ));
    Ok(())
}

#[test]
fn original_frame_refuses_what_it_cannot_translate() -> TestResult {
    let base = fresh()?;
    let refused =
        |operations: &[Operation]| optimize(&base, operations, Frame::Original, Caches::Verified);
    let paste_special = Operation::PasteSpecial {
        target: Reference::Rows(RowsRef {
            sheet: "S1".to_owned(),
            first: 1,
            count: 1,
        }),
        what: sheetrs_ops::PasteWhat::ALL,
        skip_empty: false,
        operation: None,
        transpose: false,
        shift: None,
    };
    assert!(matches!(
        refused(&[paste_special]),
        Err(sheetrs_ops::Error::FrameUnsupported(0))
    ));
    // The expression of a name holds coordinates, which are those of the original frame only
    // until a line is deleted or inserted.
    let name = Operation::AddName {
        target: sheetrs_ops::NameRef {
            name: "later".to_owned(),
            sheet: None,
        },
        expression: "S1!$B$1:$B$3".to_owned(),
    };
    assert!(refused(&[name.clone(), rows("S1", 0, 1)]).is_ok());
    assert!(matches!(
        refused(&[rows("S1", 0, 1), name]),
        Err(sheetrs_ops::Error::FrameUnsupported(1))
    ));
    Ok(())
}

#[test]
fn original_frame_refuses_numbers_past_u32() -> TestResult {
    let base = fresh()?;
    let insert = Operation::AddRows {
        sheet: "S1".to_owned(),
        first: 0,
        count: u32::MAX,
    };
    // Row 10 of the workbook that was read is, after the insertion, a row that no operation can
    // name.
    let operations = [insert, convert("S1", (10, 0), (10, 0))];
    assert!(matches!(
        optimize(&base, &operations, Frame::Original, Caches::Verified),
        Err(sheetrs_ops::Error::FrameUnsupported(1))
    ));
    let hide = Operation::HideRows {
        sheet: "S1".to_owned(),
        runs: vec![(10, 1)],
    };
    let operations = [
        Operation::AddRows {
            sheet: "S1".to_owned(),
            first: 0,
            count: u32::MAX,
        },
        hide,
    ];
    assert!(matches!(
        optimize(&base, &operations, Frame::Original, Caches::Verified),
        Err(sheetrs_ops::Error::FrameUnsupported(1))
    ));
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
        assert_eq!(planned(&base, &operations)?, operations);
    }
    Ok(())
}

#[test]
fn failure_names_written_operation() -> TestResult {
    let mut base = fresh()?;
    let operations = [rows("S1", 3, 1), rows("S2", 3, 1), rows("Nope", 0, 1)];
    let failed = execute_planned_in(
        &mut base,
        &operations,
        Frame::Sequential,
        Caches::Verified,
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
    );
    assert!(matches!(failed, Err(sheetrs_ops::Error::Operation(2, _))));
    Ok(())
}

#[test]
fn conversions_fuse() -> TestResult {
    let base = simple()?;
    let operations = [convert("S1", (0, 3), (3, 3)), convert("S1", (0, 4), (3, 4))];
    assert_eq!(
        planned(&base, &operations)?,
        vec![convert("S1", (0, 3), (3, 4))]
    );
    assert!(agrees(&base, &operations));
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
    execute_in(
        &mut workbook,
        &[rows("S1", 1, 1), rows("S1", 4, 1)],
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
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

/// What running `operations` one by one leaves, each applied alone and each calculation reading
/// every formula again, as `execute` does without keeping what the formulas read.
fn stepwise(base: &Workbook, operations: &[Operation]) -> Option<(u64, Selection, usize)> {
    use sheetrs_calc::{Options, recalculate};
    let mut workbook = base.clone();
    let (mut selection, clipboard) = (Selection::new(), Clipboard::new());
    let options = Options {
        now: NOW,
        all: false,
    };
    let (mut calculated, mut circular) = (false, 0);
    for operation in operations {
        if matches!(
            operation,
            Operation::ToValues { .. }
                | Operation::ToValuesSelected
                | Operation::Find { .. }
                | Operation::FindReplace { .. }
        ) && !calculated
        {
            circular += recalculate(&mut workbook, options).ok()?.circular;
            calculated = true;
        }
        sheetrs_ops::apply_in(&mut workbook, operation, &mut selection, &clipboard).ok()?;
        // What changes the cells the formulas read, or marks them stale, makes the next conversion
        // calculate again, and so does a conversion.
        if matches!(
            operation,
            Operation::DeleteRows { .. }
                | Operation::DeleteColumns { .. }
                | Operation::DeleteRowRuns { .. }
                | Operation::DeleteColumnRuns { .. }
                | Operation::AddRows { .. }
                | Operation::AddColumns { .. }
                | Operation::Clear { .. }
                | Operation::ClearSelected
                | Operation::FindReplace { .. }
                | Operation::Cut { .. }
                | Operation::Paste { .. }
                | Operation::PasteSpecial { .. }
                | Operation::HideRows { .. }
                | Operation::ShowRows { .. }
                | Operation::DeleteName { .. }
                | Operation::AddName { .. }
                | Operation::RenameName { .. }
                | Operation::AddSheet { .. }
                | Operation::DuplicateSheet { .. }
                | Operation::MoveSheet { .. }
                | Operation::DeleteSheet { .. }
                | Operation::ToValues { .. }
                | Operation::ToValuesSelected
        ) {
            calculated = false;
        }
        if matches!(
            operation,
            Operation::Calculate { .. } | Operation::CalculateAll { .. }
        ) {
            calculated = true;
        }
    }
    circular += recalculate(&mut workbook, options).ok()?.circular;
    Some((workbook.fingerprint(), selection, circular))
}

fn matches_stepwise(seeds: std::ops::Range<u64>, length: u32) -> TestResult {
    for seed in seeds {
        let base = workbook(seed)?;
        let operations = plan_of(seed, length);
        let kept = outcome(&base, &operations, false);
        let alone = stepwise(&base, &operations);
        match (kept, alone) {
            (Some((left, selected, order)), Some((right, chosen, circular))) => {
                // Where a formula reads itself, what it holds depends on how often it was calculated.
                if order.circular == 0 && circular == 0 {
                    assert!(
                        left == right && selected == chosen,
                        "seed {seed}\n{operations:#?}"
                    );
                }
            }
            (None, None) => {}
            _ => return Err(format!("seed {seed} fails in one of them\n{operations:#?}").into()),
        }
    }
    Ok(())
}

#[test]
fn kept_reads_match_stepwise() -> TestResult {
    matches_stepwise(0..seeds(300), 4)?;
    matches_stepwise(1000..1000 + seeds(200), 12)
}
