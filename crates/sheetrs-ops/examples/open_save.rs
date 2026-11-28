//! Measures opening an XLSX workbook and saving it as XLSX and as ODS: `open_save <workbook> <directory>`.
//!
//! It prints one tab separated line, `phase<TAB>milliseconds<TAB>peak_kib<TAB>rss_kib`, for `read`,
//! `write_xlsx` and `write_ods`, which write `saved.xlsx` and `saved.ods` in the directory. The peak of a
//! phase is the high-water mark of the resident set, reset before the phase through `/proc/self/clear_refs`,
//! so it holds the workbook read.

use std::fs::File;
use std::io::BufWriter;
use std::path::Path;
use std::time::Instant;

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
    let mut arguments = std::env::args().skip(1);
    let (Some(input), Some(directory)) = (arguments.next(), arguments.next()) else {
        return Err("usage: open_save <workbook> <directory>".into());
    };
    let directory = Path::new(&directory);

    let started = start_phase()?;
    let workbook = sheetrs_xlsx::read(File::open(input)?)?;
    end_phase("read", started);

    let started = start_phase()?;
    sheetrs_xlsx::write(
        &workbook,
        BufWriter::new(File::create(directory.join("saved.xlsx"))?),
    )?;
    end_phase("write_xlsx", started);

    let started = start_phase()?;
    sheetrs_ods::write(
        &workbook,
        BufWriter::new(File::create(directory.join("saved.ods"))?),
    )?;
    end_phase("write_ods", started);
    Ok(())
}
