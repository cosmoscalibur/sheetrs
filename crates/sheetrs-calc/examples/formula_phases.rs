//! Measures the formulas of an XLSX workbook phase by phase: `formula_phases <workbook> [ignored]`.
//!
//! It prints one tab separated line, `phase<TAB>milliseconds<TAB>peak_kib<TAB>rss_kib`, for `read`,
//! `graph` (the formulas read and their dependencies found, as the calculation does first, then dropped),
//! `loops` (the circular references, `find_circular_references`), `calculate` (every formula of the
//! workbook calculated, `Options::all`), `parse` (the text of every formula, a cell of a shared group
//! shifted from its parsed anchor, all kept until the end) and `print`
//! (every parsed formula written again in the grammar of XLSX), then a `stats` line with counts only.
//! The peak of a phase is the high-water mark of the resident set, reset before the phase through
//! `/proc/self/clear_refs`, so it includes what earlier phases left in memory; the calculation goes
//! right after the read so that its peak holds no parsed formula. `FIXED_NOW=<serial>` sets the clock (46000.5
//! otherwise). A second argument is accepted and ignored, so that `scripts/profile.sh` can sample it.

use std::collections::HashMap;
use std::fs::File;
use std::time::Instant;

use sheetrs_calc::{Clock, Dependencies, Options, find_circular_references, recalculate};
use sheetrs_core::FormulaRef;
use sheetrs_formula::ast::Expr;
use sheetrs_formula::{Context, Dialect, parse, print, shift};

/// Reads a field of kibibytes of `/proc/self/status`.
fn status_kib(field: &str) -> u64 {
    std::fs::read_to_string("/proc/self/status")
        .ok()
        .and_then(|text| {
            text.lines()
                .find_map(|line| line.strip_prefix(field))
                .and_then(|rest| rest.trim_start_matches(':').split_whitespace().next())
                .and_then(|number| number.parse().ok())
        })
        .unwrap_or(0)
}

/// Starts a phase: the high-water mark of the resident set goes back to the current one.
fn start_phase() -> std::io::Result<Instant> {
    std::fs::write("/proc/self/clear_refs", "5")?;
    Ok(Instant::now())
}

/// Ends a phase and prints its line.
fn end_phase(name: &str, started: Instant) {
    println!(
        "{name}\t{}\t{}\t{}",
        started.elapsed().as_millis(),
        status_kib("VmHWM"),
        status_kib("VmRSS")
    );
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let path = std::env::args()
        .nth(1)
        .ok_or("usage: formula_phases <workbook>")?;
    let now = match std::env::var("FIXED_NOW") {
        Ok(serial) => serial.parse()?,
        Err(_) => 46_000.5,
    };

    let started = start_phase()?;
    let mut workbook = sheetrs_xlsx::read(File::open(path)?)?;
    end_phase("read", started);

    let started = start_phase()?;
    drop(Dependencies::of(&workbook));
    end_phase("graph", started);

    let started = start_phase()?;
    let loops = find_circular_references(&workbook);
    end_phase("loops", started);
    let in_loops: usize = loops.iter().map(Vec::len).sum();

    let started = start_phase()?;
    let report = recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(now),
            all: true,
        },
    )?;
    end_phase("calculate", started);

    let started = start_phase()?;
    let names: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let (mut texts, mut shared, mut unparsed) = (0_usize, 0_usize, 0_usize);
    let mut parsed: Vec<Expr> = Vec::new();
    for view in workbook.sheets() {
        let mut anchors: HashMap<u32, Option<Expr>> = HashMap::new();
        for (pos, cell) in view.cells() {
            let expression = match cell.formula {
                None => continue,
                Some(FormulaRef::Text(text)) => {
                    texts += 1;
                    parse(text, Dialect::Ooxml, context).ok()
                }
                Some(FormulaRef::Shared { index }) => {
                    shared += 1;
                    let Some(anchor) = view.shared_anchor(index) else {
                        unparsed += 1;
                        continue;
                    };
                    let base =
                        anchors
                            .entry(index)
                            .or_insert_with(|| match view.get(anchor)?.formula? {
                                FormulaRef::Text(text) => parse(text, Dialect::Ooxml, context).ok(),
                                FormulaRef::Shared { .. } => None,
                            });
                    base.as_ref().map(|base| {
                        shift(
                            base,
                            i64::from(pos.row) - i64::from(anchor.row),
                            i64::from(pos.col) - i64::from(anchor.col),
                        )
                    })
                }
            };
            match expression {
                Some(expression) => parsed.push(expression),
                None => unparsed += 1,
            }
        }
    }
    end_phase("parse", started);

    let started = start_phase()?;
    let printed: usize = parsed
        .iter()
        .map(|expression| print(expression, Dialect::Ooxml).len())
        .sum();
    end_phase("print", started);

    println!(
        "stats\tformulas={}\ttexts={texts}\tshared={shared}\tunparsed={unparsed}\tprinted_chars={printed}\tcalculated={}\tcircular={}\tunread={}\tloops={}\tin_loops={in_loops}",
        report.formulas,
        report.calculated,
        report.circular,
        report.unread,
        loops.len()
    );
    Ok(())
}
