//! The inverse of a matrix, and the regressions of several variables, against the oracle on matrices
//! of pseudo-random numbers: the distance in units of the last place, by the order of the matrix, is
//! the measured cap that `docs/numeric-exceptions.md` states for the functions whose algorithm is not
//! the oracle's.

use std::collections::BTreeMap;
use std::fmt::Write as _;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};
use sheetrs_testkit::case::{Case, CellInput, CellValue, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;
use sheetrs_testkit::tolerance::ulps;

type TestResult = Result<(), Box<dyn std::error::Error>>;

/// The matrices of each order.
const PER_ORDER: usize = 12;
const ORDERS: [usize; 5] = [2, 3, 4, 5, 6];

/// A generator of numbers between -9 and 9 with up to six decimals, the same on every run.
struct Numbers(u64);

impl Numbers {
    fn next(&mut self) -> f64 {
        self.0 = self
            .0
            .wrapping_mul(6_364_136_223_846_793_005)
            .wrapping_add(1_442_695_040_888_963_407);
        let whole = f64::from(u32::try_from(self.0 >> 40).unwrap_or(0) % 18_000_000) / 1_000_000.0;
        ((whole - 9.0) * 1e6).round() / 1e6
    }
}

fn letter(column: usize) -> char {
    char::from(b'A' + u8::try_from(column).unwrap_or(0))
}

/// What the engine gives for `call` at the cells that follow the matrix of order `n`, with the matrix
/// in the first `n` rows and columns: the cell of each position of a result of `shape` rows and columns.
fn engine_results(
    matrix: &[f64],
    n: usize,
    call: &str,
    (rows, columns): (usize, usize),
) -> Result<Vec<Vec<Option<Value>>>, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (i, v) in matrix.iter().enumerate() {
        let pos = CellPos {
            row: u32::try_from(i / n)?,
            col: u32::try_from(i % n)?,
        };
        let value = Value::Number(*v);
        sheet.set(
            pos,
            &Cell {
                value,
                formula: None,
                stale: false,
            },
        )?;
    }
    for row in 0..rows {
        for column in 0..columns {
            let pos = CellPos {
                row: u32::try_from(n + 1 + row)?,
                col: u32::try_from(column)?,
            };
            let text = format!("INDEX({call},{},{})", row + 1, column + 1);
            let formula = Some(Formula::Text(text));
            sheet.set(
                pos,
                &Cell {
                    value: Value::Empty,
                    formula,
                    stale: true,
                },
            )?;
        }
    }
    sheet.finish();
    let now = Clock::Fixed(45_000.0);
    recalculate(&mut workbook, Options { now, all: true })?;
    let view = workbook.sheets().next().ok_or("no sheet")?;
    let mut found = Vec::new();
    for row in 0..rows {
        let mut line = Vec::new();
        for column in 0..columns {
            let pos = CellPos {
                row: u32::try_from(n + 1 + row)?,
                col: u32::try_from(column)?,
            };
            line.push(view.get(pos).map(|cell| cell.to_cell().value));
        }
        found.push(line);
    }
    Ok(found)
}

/// The distances between the engine and the oracle for the matrices of order `n`, whatever `formula`
/// makes of the matrix at `A1`: it gets the range of the matrix and the number of its rows.
fn distances(
    n: usize,
    formula: impl Fn(&str, usize) -> String,
    shape: (usize, usize),
) -> Result<Vec<Option<u64>>, Box<dyn std::error::Error>> {
    let mut numbers = Numbers(0x5eed ^ u64::try_from(n)?);
    let mut found = Vec::new();
    for _ in 0..PER_ORDER {
        let matrix: Vec<f64> = (0..n * n).map(|_| numbers.next()).collect();
        let range = format!("A1:{}{n}", letter(n - 1));
        let (rows, columns) = shape;
        let at = format!("A{}:{}{}", n + 2, letter(columns - 1), n + 1 + rows);
        let cells: BTreeMap<String, CellInput> = matrix
            .iter()
            .enumerate()
            .map(|(i, v)| {
                (
                    format!("{}{}", letter(i % n), i / n + 1),
                    CellInput::Number(*v),
                )
            })
            .collect();
        let call = formula(&range, n);
        let case = Case {
            name: "matrices".to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells,
            }],
            ops: vec![
                Op::SetArray {
                    sheet: "S1".to_owned(),
                    range: at.clone(),
                    formula: format!("={}", call.replace(',', ";")),
                },
                Op::RecalculateHard,
            ],
            reads: vec![Read {
                sheet: "S1".to_owned(),
                range: at,
            }],
        };
        let observed = oracle::run(&[case])?.into_observed()?.remove(0);
        let ours = engine_results(&matrix, n, &call, shape)?;
        for (row, line) in observed.reads[0].cells.iter().enumerate() {
            for (column, theirs) in line.iter().enumerate() {
                found.push(match (&ours[row][column], theirs) {
                    (Some(Value::Number(a)), CellValue::Number { v, .. }) => ulps(*a, *v),
                    (Some(Value::Error(kind)), CellValue::Error { text, .. })
                        if kind.as_text() == text =>
                    {
                        Some(0)
                    }
                    _ => None,
                });
            }
        }
    }
    Ok(found)
}

/// The order of the matrix, its number of cells, how many are the oracle's to the bit and the most
/// units of the last place by which one differs.
type Measured = (usize, usize, usize, u64);

/// The most units of the last place by which a result differs, and how many cells are the oracle's to
/// the bit, for the matrices of each order.
fn measured(
    orders: &[usize],
    formula: impl Fn(&str, usize) -> String + Copy,
    shape: impl Fn(usize) -> (usize, usize),
) -> Result<Vec<Measured>, Box<dyn std::error::Error>> {
    let mut out = Vec::new();
    for &n in orders {
        let found = distances(n, formula, shape(n))?;
        let worst = found
            .iter()
            .map(|d| d.unwrap_or(u64::MAX))
            .max()
            .unwrap_or(0);
        let exact = found.iter().filter(|d| **d == Some(0)).count();
        out.push((n, found.len(), exact, worst));
    }
    Ok(out)
}

/// `MINVERSE` and `MDETERM` give the bits of the oracle: the elimination updates an entry as the pivot
/// times it minus the entry under the pivot times the one over it, over the pivot, and the two
/// substitutions add the entry of the right side and the products with compensation, in that order.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn minverse_distance_by_order() -> TestResult {
    let found = measured(&ORDERS, |range, _| format!("MINVERSE({range})"), |n| (n, n))?;
    assert_eq!(
        found
            .iter()
            .map(|row| (row.1, row.2, row.3))
            .collect::<Vec<_>>(),
        ORDERS.map(|n| (n * n * PER_ORDER, n * n * PER_ORDER, 0))
    );
    let determinants = measured(
        &ORDERS,
        |range, _| format!("TRANSPOSE(MDETERM({range}))"),
        |_| (1, 1),
    )?;
    eprintln!("MDETERM (order, cells, exact, worst): {determinants:?}");
    assert_eq!(
        determinants
            .iter()
            .map(|row| (row.1, row.2, row.3))
            .collect::<Vec<_>>(),
        ORDERS.map(|_| (PER_ORDER, PER_ORDER, 0))
    );
    Ok(())
}

/// `LINEST` with its statistics and `TREND` of several variables: the columns of the matrix but the
/// last two are the variables, the next one is the dependent variable, so the regression has one degree
/// of freedom.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn regression_distance_by_order() -> TestResult {
    let variables = |range: &str, n: usize| {
        let last = format!("{}{n}", letter(n - 3));
        let dependent = format!("{}1:{}{n}", letter(n - 2), letter(n - 2));
        (
            range.split(':').next().unwrap_or("A1").to_owned() + ":" + &last,
            dependent,
        )
    };
    let linest = measured(
        &[4, 5, 6],
        |range, n| {
            let (x, y) = variables(range, n);
            format!("LINEST({y},{x},TRUE,TRUE)")
        },
        |n| (5, n - 1),
    )?;
    let trend = measured(
        &[4, 5, 6],
        |range, n| {
            let (x, y) = variables(range, n);
            format!("TREND({y},{x})")
        },
        |n| (n, 1),
    )?;
    eprintln!("LINEST (order, cells, exact, worst): {linest:?}");
    eprintln!("TREND (order, cells, exact, worst): {trend:?}");
    assert_eq!(
        linest.iter().map(|row| row.3).collect::<Vec<_>>(),
        [101, 19, 90]
    );
    assert_eq!(
        trend.iter().map(|row| row.3).collect::<Vec<_>>(),
        [165, 52, 87]
    );
    Ok(())
}

/// Writes pairs of a matrix and the inverse that the oracle gives, in the order and with the bits that
/// the oracle gives them, to the file that `SHEETRS_DUMP` names, so that an order of operations can be
/// tried against them offline. Not a test of the engine.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn dump_oracle_inverses() -> TestResult {
    use proptest::strategy::{Strategy, ValueTree};
    use proptest::test_runner::{Config, RngAlgorithm, TestRng, TestRunner};
    let Ok(path) = std::env::var("SHEETRS_DUMP") else {
        return Ok(());
    };
    let rng = TestRng::from_seed(RngAlgorithm::ChaCha, &[7; 32]);
    let mut runner = TestRunner::new_with_rng(Config::default(), rng);
    let mut lines = String::new();
    for n in [2_usize, 3, 4, 5, 6, 8] {
        let strategy = proptest::collection::vec(
            proptest::collection::vec(-9_000_000_i32..9_000_000, n * n),
            120,
        );
        let matrices: Vec<Vec<f64>> = strategy
            .new_tree(&mut runner)
            .map_err(|e| e.to_string())?
            .current()
            .into_iter()
            .map(|m| m.into_iter().map(|v| f64::from(v) / 1e6).collect())
            .collect();
        let stride = 2 * n + 2;
        let mut cells = BTreeMap::new();
        let mut ops = Vec::new();
        for (index, matrix) in matrices.iter().enumerate() {
            let top = index * stride;
            for (i, v) in matrix.iter().enumerate() {
                cells.insert(
                    format!("{}{}", letter(i % n), top + i / n + 1),
                    CellInput::Number(*v),
                );
            }
            let range = format!("A{}:{}{}", top + 1, letter(n - 1), top + n);
            let at = format!("{}{}:{}{}", letter(n + 1), top + 1, letter(2 * n), top + n);
            ops.push(Op::SetArray {
                sheet: "S1".to_owned(),
                range: at,
                formula: format!("=MINVERSE({range})"),
            });
        }
        ops.push(Op::RecalculateHard);
        let reads = vec![Read {
            sheet: "S1".to_owned(),
            range: format!(
                "{}1:{}{}",
                letter(n + 1),
                letter(2 * n),
                matrices.len() * stride
            ),
        }];
        let case = Case {
            name: "inverses".to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells,
            }],
            ops,
            reads,
        };
        let observed = oracle::run(&[case])?.into_observed()?.remove(0);
        for (index, matrix) in matrices.iter().enumerate() {
            let top = index * stride;
            let mut inverse = Vec::new();
            for r in 0..n {
                for c in 0..n {
                    match &observed.reads[0].cells[top + r][c] {
                        CellValue::Number { v, .. } => {
                            inverse.push(format!("{:016x}", v.to_bits()));
                        }
                        _ => inverse.push("err".to_owned()),
                    }
                }
            }
            let bits: Vec<String> = matrix
                .iter()
                .map(|v| format!("{:016x}", v.to_bits()))
                .collect();
            writeln!(lines, "{n} {} {}", bits.join(","), inverse.join(","))?;
        }
    }
    std::fs::write(path, lines)?;
    Ok(())
}

/// The cells of the area of `rows` by `columns` at `D1` where the engine differs from the oracle for the array
/// formula `engine_text` (`oracle_text` in the grammar of the oracle).
fn extent_differences(
    engine_text: &str,
    oracle_text: &str,
    (rows, columns): (usize, usize),
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    use sheetrs_testkit::stale::{model_cell, oracle_cell};
    let data = [1.0, 2.0, 3.0, 4.0];
    let mut cells: BTreeMap<String, CellInput> = BTreeMap::new();
    for (row, value) in data.into_iter().enumerate() {
        cells.insert(format!("A{}", row + 1), CellInput::Number(value));
        cells.insert(format!("B{}", row + 1), CellInput::Number(value * 10.0));
    }
    let area = format!("D1:{}{rows}", letter(3 + columns - 1));
    let case = Case {
        name: "extent".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells,
        }],
        ops: vec![
            Op::SetArray {
                sheet: "S1".to_owned(),
                range: area.clone(),
                formula: format!("={oracle_text}"),
            },
            Op::RecalculateHard,
        ],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: area,
        }],
    };
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, value) in data.into_iter().enumerate() {
        for (col, scale) in [(0_u32, 1.0), (1, 10.0)] {
            let cell = Cell {
                value: Value::Number(value * scale),
                formula: None,
                stale: false,
            };
            sheet.set(
                CellPos {
                    row: u32::try_from(row)?,
                    col,
                },
                &cell,
            )?;
        }
    }
    let last = CellPos {
        row: u32::try_from(rows - 1)?,
        col: u32::try_from(3 + columns - 1)?,
    };
    sheet.fill_array(CellPos { row: 0, col: 3 }, last, engine_text)?;
    sheet.finish();
    let now = Clock::Fixed(45_000.0);
    recalculate(&mut workbook, Options { now, all: true })?;
    let mut found = Vec::new();
    for (row, line) in observed.reads[0].cells.iter().enumerate() {
        for (column, theirs) in line.iter().enumerate() {
            let pos = CellPos {
                row: u32::try_from(row)?,
                col: u32::try_from(3 + column)?,
            };
            let (ours, theirs) = (model_cell(&workbook, "S1", pos), oracle_cell(theirs));
            if ours != theirs {
                found.push(format!(
                    "{engine_text} over {rows}x{columns} at {row},{column}: oracle {theirs}, model {ours}"
                ));
            }
        }
    }
    Ok(found)
}

/// An array formula over an area that is bigger or smaller than its result, or of another shape: every
/// cell of the area is the oracle's, the `#N/A` of the cells that the result does not reach included.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn array_formula_extent() -> TestResult {
    // The formulas in the grammar of XLSX.
    let formulas = [
        "{1;2}",
        "{1,2}",
        "{1,2,3;4,5,6}",
        "5",
        "ROW(A1:A2)",
        "_xlfn.MUNIT(2)",
        "TRANSPOSE({1;2;3})",
        "A1:B2",
        "A1:A3*2",
        "{1;2;3}*{1,2}",
        "1/0",
        "\"a\"",
    ];
    // The grammar of the oracle: `;` between arguments, and `;` and `|` between the columns and the
    // rows of an array.
    let to_oracle = |text: &str| {
        text.replace("_xlfn.", "")
            .replace(';', "|")
            .replace(',', ";")
    };
    let shapes = [
        (1, 1),
        (1, 3),
        (3, 1),
        (2, 2),
        (3, 3),
        (2, 4),
        (4, 2),
        (1, 5),
        (5, 1),
    ];
    let mut found = Vec::new();
    for engine_text in formulas {
        for shape in shapes {
            found.extend(extent_differences(
                engine_text,
                &to_oracle(engine_text),
                shape,
            )?);
        }
    }
    assert!(
        found.is_empty(),
        "{} differ\n{}",
        found.len(),
        found.join("\n")
    );
    Ok(())
}
