//! Compares how the engine writes formulas with a table of the oracle (`observe_formulas` output):
//! `text_forms <table>` prints, for each input, the text the oracle saved in XLSX and in ODS and the
//! text the engine writes, with `ok` or `DIFF`.

use std::fs;

use sheetrs_formula::{Context, Dialect, loaded_ooxml, parse, print};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let table = fs::read_to_string(std::env::args().nth(1).ok_or("usage: text_forms <table>")?)?;
    for line in table.lines() {
        let mut fields = line.split('\t');
        let (Some(input), Some(xlsx), Some(ods)) = (fields.next(), fields.next(), fields.next())
        else {
            continue;
        };
        let loaded = loaded_ooxml(input);
        let Ok(expression) = parse(
            &loaded,
            Dialect::Ooxml,
            Context {
                names: &[],
                sheets: None,
            },
        ) else {
            println!("UNRD\t{input}\t{xlsx}\t{ods}");
            continue;
        };
        let ours_xlsx = print(&expression, Dialect::Ooxml);
        let ours_ods = format!("of:={}", print(&expression, Dialect::OpenFormula));
        let verdict = if ours_xlsx == xlsx && ours_ods == ods {
            "ok  "
        } else {
            "DIFF"
        };
        println!("{verdict}\t{input}\t{xlsx}\t{ours_xlsx}\t{ods}\t{ours_ods}");
    }
    Ok(())
}
