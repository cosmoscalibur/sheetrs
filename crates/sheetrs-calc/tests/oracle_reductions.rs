//! The sums, products and statistics over random numbers, which each add in an order of their own, give
//! the bits that the oracle gives, in arguments that mix two references and two numbers.

use std::collections::BTreeMap;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};
use sheetrs_testkit::case::{Case, CellInput, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;
use sheetrs_testkit::stale::{model_cell, oracle_cell};

type TestResult = Result<(), Box<dyn std::error::Error>>;

/// Calls over `A1:B3`, `D1:D3` and two numbers; `$`, `$` stand for the numbers.
const MIXED: &[&str] = &[
    "SUM", "SUMSQ", "PRODUCT", "AVERAGE", "COUNT", "MAX", "MIN", "VAR", "VARP", "STDEV", "STDEVP",
    "DEVSQ", "AVEDEV", "SKEW", "KURT",
];

/// Calls over one reference of the column `A` and one of the column `B`.
const PAIRED: &[&str] = &["COVAR", "SLOPE", "INTERCEPT", "RSQ", "CORREL"];

/// The cells of the regression of one variable with an intercept, as (row, column) of `LINEST`.
const REGRESSION: &[(u32, u32)] = &[
    (1, 1),
    (1, 2),
    (2, 1),
    (2, 2),
    (3, 1),
    (3, 2),
    (4, 1),
    (4, 2),
    (5, 1),
    (5, 2),
];

/// The magnitudes of the numbers of the second kind of data.
const SCALES: [f64; 9] = [1e-3, 1e-2, 1e-1, 1.0, 1e1, 1e2, 1e3, 1e4, 1e5];

/// A generator of numbers that the oracle and the model both read: the same seed, the same data.
struct Numbers(u64);

impl Numbers {
    fn next(&mut self) -> u64 {
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 7;
        self.0 ^= self.0 << 17;
        self.0
    }

    /// A number in `[0, 1)` of 53 bits.
    fn unit(&mut self) -> f64 {
        f64::from(u32::try_from(self.next() >> 32).unwrap_or(0)) / 4_294_967_296.0
    }

    fn value(&mut self, kind: usize) -> f64 {
        match kind % 3 {
            0 => (self.unit() * 200.0 - 100.0).round() / 100.0,
            1 => self.unit() * SCALES[usize::try_from(self.next() % 9).unwrap_or(0)],
            _ => 1000.0 + (self.unit() - 0.5) * 6.0,
        }
    }
}

struct Data {
    first: Vec<f64>,
    second: Vec<f64>,
    numbers: [f64; 2],
    count: usize,
    xs: Vec<f64>,
    ys: Vec<f64>,
}

fn data_sets() -> Vec<Data> {
    let mut random = Numbers(0x9e37_79b9_7f4a_7c15);
    (0..120)
        .map(|index| {
            let count = 3 + usize::try_from(random.next() % 8).unwrap_or(0);
            Data {
                first: (0..6).map(|_| random.value(index)).collect(),
                second: (0..3).map(|_| random.value(index)).collect(),
                numbers: [random.value(index), random.value(index)],
                count,
                xs: (0..count).map(|_| random.value(index + 1)).collect(),
                ys: (0..count).map(|_| random.value(index + 2)).collect(),
            }
        })
        .collect()
}

/// The formulas of a data set in the grammar of the oracle and in the grammar of XLSX.
fn formulas(data: &Data) -> Vec<(String, String)> {
    let [a, b] = data.numbers;
    let n = data.count;
    let mut found = Vec::new();
    for name in MIXED {
        found.push((
            format!("={name}(A1:B3;D1:D3;{a:?};{b:?})"),
            format!("{name}(A1:B3,D1:D3,{a:?},{b:?})"),
        ));
    }
    for name in PAIRED {
        found.push((
            format!("={name}(H1:H{n};I1:I{n})"),
            format!("{name}(H1:H{n},I1:I{n})"),
        ));
    }
    for (row, column) in REGRESSION {
        found.push((
            format!("=INDEX(LINEST(I1:I{n};H1:H{n};1;1);{row};{column})"),
            format!("INDEX(LINEST(I1:I{n},H1:H{n},TRUE,TRUE),{row},{column})"),
        ));
    }
    found
}

fn address(row: usize, column: &str) -> String {
    format!("{column}{}", row + 1)
}

fn model_of(
    data: &Data,
    list: &[(String, String)],
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    let number = |value: f64| Cell {
        value: Value::Number(value),
        formula: None,
        stale: false,
    };
    for (at, value) in data.first.iter().enumerate() {
        let (row, col) = (u32::try_from(at / 2)?, u32::try_from(at % 2)?);
        sheet.set(CellPos { row, col }, &number(*value))?;
    }
    for (row, value) in data.second.iter().enumerate() {
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: 3,
            },
            &number(*value),
        )?;
    }
    for (row, (x, y)) in data.xs.iter().zip(&data.ys).enumerate() {
        let row = u32::try_from(row)?;
        sheet.set(CellPos { row, col: 7 }, &number(*x))?;
        sheet.set(CellPos { row, col: 8 }, &number(*y))?;
    }
    for (row, (_, text)) in list.iter().enumerate() {
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: 10,
            },
            &Cell {
                value: Value::Number(0.0),
                formula: Some(Formula::Text(text.clone())),
                stale: true,
            },
        )?;
    }
    sheet.finish();
    Ok(workbook)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn reductions_over_random_data_match_the_oracle_to_the_bit() -> TestResult {
    let sets = data_sets();
    let mut cases = Vec::new();
    for (index, data) in sets.iter().enumerate() {
        let mut cells: BTreeMap<String, CellInput> = BTreeMap::new();
        for (at, value) in data.first.iter().enumerate() {
            let (row, column) = (at / 2, if at % 2 == 0 { "A" } else { "B" });
            cells.insert(address(row, column), CellInput::Number(*value));
        }
        for (row, value) in data.second.iter().enumerate() {
            cells.insert(address(row, "D"), CellInput::Number(*value));
        }
        for (row, (x, y)) in data.xs.iter().zip(&data.ys).enumerate() {
            cells.insert(address(row, "H"), CellInput::Number(*x));
            cells.insert(address(row, "I"), CellInput::Number(*y));
        }
        let list = formulas(data);
        for (row, (oracle_text, _)) in list.iter().enumerate() {
            cells.insert(address(row, "K"), CellInput::Text(oracle_text.clone()));
        }
        cases.push(Case {
            name: format!("set_{index}"),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells,
            }],
            ops: vec![Op::RecalculateHard],
            reads: vec![Read {
                sheet: "S1".to_owned(),
                range: format!("K1:K{}", list.len()),
            }],
        });
    }
    let observed = oracle::run(&cases)?.into_observed()?;
    let mut found = Vec::new();
    for ((data, case), result) in sets.iter().zip(&cases).zip(&observed) {
        let list = formulas(data);
        let mut workbook = model_of(data, &list)?;
        recalculate(
            &mut workbook,
            Options {
                now: Clock::Fixed(45_000.0),
                all: true,
            },
        )?;
        for (row, line) in result.reads[0].cells.iter().enumerate() {
            let pos = CellPos {
                row: u32::try_from(row)?,
                col: 10,
            };
            let (ours, theirs) = (model_cell(&workbook, "S1", pos), oracle_cell(&line[0]));
            if ours != theirs {
                found.push(format!(
                    "{} {}: oracle {theirs}, model {ours}",
                    case.name, list[row].1
                ));
            }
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
