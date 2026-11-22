//! Compares `keeps_cached_result` with what the oracle observed: `loaded_check <observations> [all]`
//! reads the lines that `compile_check.py` writes, prints those the function does not reproduce
//! (every line with `all`) and the rate of them.

use sheetrs_formula::{Grammar, keeps_cached_result};

/// The prefixes that the documents of `compile_check.py` declare for a formula grammar.
const PREFIXES: [(&str, Grammar); 4] = [
    ("of", Grammar::OpenFormula),
    ("oooc", Grammar::Calc),
    ("msoxl", Grammar::Excel),
    ("ff", Grammar::OpenFormula),
];

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let path = std::env::args().nth(1).ok_or("the file of observations")?;
    let all = std::env::args().nth(2).as_deref() == Some("all");
    let text = std::fs::read_to_string(path)?;
    let (mut total, mut different) = (0_u32, 0_u32);
    for line in text.lines() {
        let mut fields = line.split('\t');
        let (Some(formula), Some(kept)) = (fields.next(), fields.next()) else {
            continue;
        };
        total += 1;
        let differs = keeps_cached_result(formula, &PREFIXES) != (kept == "1");
        different += u32::from(differs);
        if all {
            println!("{}\t{line}", if differs { "DIFF" } else { "ok" });
        } else if differs {
            println!("{line}");
        }
    }
    println!("{different} of {total} differ");
    Ok(())
}
