//! Regenerates the tables of observations of formulas and of names:
//! `observe_formulas <inputs> <table> [<name inputs> <name table>]`.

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
    if let (Some(name_inputs), Some(name_table)) = (arguments.next(), arguments.next()) {
        let expressions: Vec<String> = fs::read_to_string(name_inputs)?
            .lines()
            .filter(|line| !line.trim().is_empty())
            .map(str::to_owned)
            .collect();
        let names = sheetrs_testkit::formulas::observe_names(
            &std::env::temp_dir().to_string_lossy(),
            &expressions,
        )?;
        fs::write(name_table, sheetrs_testkit::formulas::name_table(&names))?;
    }
    Ok(())
}
