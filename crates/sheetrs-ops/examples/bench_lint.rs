//! Measures the linter on a workbook, rule by rule: `bench_lint <input.xlsx> [rule]`. With a rule, only that rule runs
//! (a second argument that is a path to a `.xlsx` file is ignored, for `scripts/profile.sh`).
//!
//! It prints one tab separated line, `phase<TAB>milliseconds<TAB>peak_kib<TAB>rss_kib`, for `read`, for each rule
//! (the identifier of the rule as the phase) and for `total`, and a `stats` line with counts only. The peak of a
//! phase is the high-water mark of the resident set (`VmHWM`), reset before the phase through
//! `/proc/self/clear_refs`, so it is the peak that the phase reached by itself on top of what the earlier ones left.

use std::fs::File;
use std::time::Instant;

use sheetrs_lint::{Config, rules};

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

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let Some(input) = std::env::args().nth(1) else {
        return Err("usage: bench_lint <input.xlsx>".into());
    };
    let phase = |name: &str, run: &mut dyn FnMut()| -> u128 {
        let _ = std::fs::write("/proc/self/clear_refs", "5");
        let started = Instant::now();
        run();
        let elapsed = started.elapsed().as_millis();
        println!(
            "{name}\t{elapsed}\t{}\t{}",
            status_kib("VmHWM"),
            status_kib("VmRSS")
        );
        elapsed
    };
    let workers = std::thread::available_parallelism().map_or(1, std::num::NonZero::get);
    let mut workbook = None;
    let mut total = phase("read", &mut || {
        workbook = sheetrs_xlsx::read_parallel(File::open(&input).expect("input"), workers).ok();
    });
    let workbook = workbook.ok_or("the book cannot be read")?;
    let config = Config::default();
    let mut violations = 0;
    let only = std::env::args().nth(2).filter(|argument| {
        !std::path::Path::new(argument)
            .extension()
            .is_some_and(|e| e == "xlsx")
    });
    for rule in rules::all() {
        if only.as_deref().is_some_and(|only| only != rule.id()) {
            continue;
        }
        let mut found = Vec::new();
        total += phase(rule.id(), &mut || {
            rule.check(&workbook, &config, &mut found)
        });
        violations += found.len();
    }
    println!(
        "total\t{total}\t{}\t{}",
        status_kib("VmHWM"),
        status_kib("VmRSS")
    );
    println!(
        "stats\tsheets={}\tviolations={violations}",
        workbook.sheets().count()
    );
    Ok(())
}
