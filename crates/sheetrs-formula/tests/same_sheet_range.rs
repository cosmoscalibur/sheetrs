//! A range written from a sheet to the same sheet is a range of that sheet in XLSX, as the oracle
//! saves it (`Sheet1!A1:Sheet1!B2` is `Sheet1!A1:B2` and `Sheet1!A1:Sheet1!A1` is `Sheet1!A1`).

use sheetrs_formula::{Context, Dialect, parse, print};

#[test]
fn range_to_same_sheet_collapses() {
    for (input, written) in [
        ("Sheet1!A1:Sheet1!A1", "Sheet1!A1"),
        ("Sheet1!A1:Sheet1!B2", "Sheet1!A1:B2"),
        ("SUM(Sheet1!A1:Sheet1!B2)", "SUM(Sheet1!A1:B2)"),
        ("Sheet1:Sheet2!A1:B2", "Sheet1:Sheet2!A1:B2"),
    ] {
        let expression = parse(input, Dialect::Ooxml, Context::default()).expect("a formula");
        assert_eq!(print(&expression, Dialect::Ooxml), written, "{input}");
    }
}
