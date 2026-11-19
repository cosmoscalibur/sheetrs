//! Regenerates a table of observations on a workbook in the date system of 1904:
//! `observe_1904 <inputs> <table>`.

use std::fs;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let (Some(inputs), Some(table)) = (arguments.next(), arguments.next()) else {
        return Err("usage: observe_1904 <inputs> <table>".into());
    };
    let inputs: Vec<String> = fs::read_to_string(inputs)?
        .lines()
        .filter(|line| !line.trim().is_empty())
        .map(str::to_owned)
        .collect();
    let observations = sheetrs_testkit::formulas::observe_in(
        &std::env::temp_dir().to_string_lossy(),
        &inputs,
        true,
    )?;
    fs::write(table, sheetrs_testkit::formulas::table(&observations))?;
    Ok(())
}
