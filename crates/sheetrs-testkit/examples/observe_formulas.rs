//! Regenerates the table of observations of formulas: `observe_formulas <inputs> <table>`.

use std::fs;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let (Some(inputs), Some(table)) = (arguments.next(), arguments.next()) else {
        return Err("usage: observe_formulas <inputs> <table>".into());
    };
    let inputs: Vec<String> = fs::read_to_string(inputs)?
        .lines()
        .filter(|line| !line.trim().is_empty())
        .map(str::to_owned)
        .collect();
    let observations =
        sheetrs_testkit::formulas::observe(&std::env::temp_dir().to_string_lossy(), &inputs)?;
    fs::write(table, sheetrs_testkit::formulas::table(&observations))?;
    Ok(())
}
