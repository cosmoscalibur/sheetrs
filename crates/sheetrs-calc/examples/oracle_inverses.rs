//! A tool to ask the oracle for the inverse of pseudo-random matrices: `oracle_inverses <output>` writes, for each
//! order, a line with the matrix and the inverse that the oracle gives, in the order and with the bits that the
//! oracle gives them (needs `LibreOffice` 26.8 and the Python UNO bridge), so that an order of operations can be
//! tried against them offline. It checks nothing of the engine.

use std::collections::BTreeMap;
use std::fmt::Write as _;

use sheetrs_testkit::case::{Case, CellInput, CellValue, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;

fn letter(column: usize) -> char {
    char::from(b'A' + u8::try_from(column).unwrap_or(0))
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    use proptest::strategy::{Strategy, ValueTree};
    use proptest::test_runner::{Config, RngAlgorithm, TestRng, TestRunner};
    let path = std::env::args()
        .nth(1)
        .ok_or("usage: oracle_inverses <output>")?;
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
                for cell in &observed.reads[0].cells[top + r][..n] {
                    match cell {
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
