//! Measures the linter on a workbook, rule by rule: `bench_lint <input.xlsx> [rule]`. With a rule (any of its
//! identifiers), only that rule runs (a second argument that is a path to a `.xlsx` file is ignored, for
//! `scripts/profile.sh`), and the formulas are walked only when it reads them, as `Linter::lint` does.
//!
//! It runs the rules as `Linter::lint` does, with one walk over the formulas for all of them, and prints one tab
//! separated line, `phase<TAB>milliseconds<TAB>peak_kib<TAB>rss_kib`, for `read`, for `formulas` (the walk without
//! the time spent in the rules: parsing and printing each formula once), for each rule (the identifier of the rule as
//! the phase: its `check`, its share of the walk and its `finish`) and for `total` (the wall time from the start of
//! `read` to the end of the last `finish`), the findings of each rule as a fifth column, and a `stats` line with counts only. The peak of a phase is the high-water mark of the resident set (`VmHWM`), reset before the phase through
//! `/proc/self/clear_refs`, so it is the peak that the phase reached by itself on top of what the earlier ones left;
//! the peak of a rule is the higher of those of its `check` and its `finish`, since its share of the walk is inside
//! the peak of `formulas`.

use std::fs::File;
use std::time::{Duration, Instant};

use sheetrs_lint::{Config, Rule, Violation, rules, visit_formulas};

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

/// Resets the high-water mark of the resident set.
fn reset_peak() {
    let _ = std::fs::write("/proc/self/clear_refs", "5");
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let Some(input) = std::env::args().nth(1) else {
        return Err("usage: bench_lint <input.xlsx>".into());
    };
    let workers = std::thread::available_parallelism().map_or(1, std::num::NonZero::get);
    reset_peak();
    let started = Instant::now();
    let workbook = sheetrs_xlsx::read_parallel(File::open(&input)?, workers).ok();
    let read = started.elapsed();
    println!(
        "read\t{}\t{}\t{}",
        read.as_millis(),
        status_kib("VmHWM"),
        status_kib("VmRSS")
    );
    let workbook = workbook.ok_or("the book cannot be read")?;
    let config = Config::default();
    let only = std::env::args().nth(2).filter(|argument| {
        std::path::Path::new(argument)
            .extension()
            .is_none_or(|e| e != "xlsx")
    });
    let mut rules: Vec<Box<dyn Rule>> = rules::all()
        .into_iter()
        .filter(|rule| {
            only.as_deref()
                .is_none_or(|only| rule.ids().contains(&only))
        })
        .collect();
    let mut found: Vec<Vec<Violation>> = vec![Vec::new(); rules.len()];
    let mut spent = vec![Duration::ZERO; rules.len()];
    let mut peaks = vec![0_u64; rules.len()];
    let started = Instant::now();
    for (index, rule) in rules.iter_mut().enumerate() {
        reset_peak();
        let begun = Instant::now();
        rule.check(&workbook, &config, &mut found[index]);
        spent[index] += begun.elapsed();
        peaks[index] = status_kib("VmHWM");
    }
    let before_walk: Duration = spent.iter().sum();
    reset_peak();
    let walk_started = Instant::now();
    if rules.iter().any(|rule| rule.reads_formulas()) {
        visit_formulas(&workbook, |formula| {
            // One reading of the clock per rule: the end of a rule is the start of the next.
            let mut begun = Instant::now();
            for (index, rule) in rules.iter_mut().enumerate() {
                rule.check_formula(formula, &config, &mut found[index]);
                let ended = Instant::now();
                spent[index] += ended.duration_since(begun);
                begun = ended;
            }
        });
    }
    let walk = walk_started.elapsed();
    let in_rules = spent.iter().sum::<Duration>().saturating_sub(before_walk);
    println!(
        "formulas\t{}\t{}\t{}",
        walk.saturating_sub(in_rules).as_millis(),
        status_kib("VmHWM"),
        status_kib("VmRSS")
    );
    for (index, rule) in rules.iter_mut().enumerate() {
        reset_peak();
        let begun = Instant::now();
        rule.finish(&workbook, &config, &mut found[index]);
        spent[index] += begun.elapsed();
        println!(
            "{}\t{}\t{}\t{}\t{}",
            rule.id(),
            spent[index].as_millis(),
            peaks[index].max(status_kib("VmHWM")),
            status_kib("VmRSS"),
            found[index].len()
        );
    }
    println!(
        "total\t{}\t{}\t{}",
        (read + started.elapsed()).as_millis(),
        status_kib("VmHWM"),
        status_kib("VmRSS")
    );
    println!(
        "stats\tsheets={}\tviolations={}",
        workbook.sheets().count(),
        found.iter().map(Vec::len).sum::<usize>()
    );
    Ok(())
}
