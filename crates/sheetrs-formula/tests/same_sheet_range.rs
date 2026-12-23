//! A range written from a sheet to the same sheet is a range of that sheet in XLSX, as the oracle
//! saves it (`Sheet1!A1:Sheet1!B2` is `Sheet1!A1:B2` and `Sheet1!A1:Sheet1!A1` is `Sheet1!A1`).

use sheetrs_formula::ast::Kind;
use sheetrs_formula::{Context, Dialect, Relocation, parse, print, relocate};

#[test]
fn range_to_same_sheet_collapses() {
    for (input, written) in [
        ("Sheet1!A1:Sheet1!A1", "Sheet1!A1"),
        ("Sheet1!A1:Sheet1!B2", "Sheet1!A1:B2"),
        ("SUM(Sheet1!A1:Sheet1!B2)", "SUM(Sheet1!A1:B2)"),
        ("Sheet1:Sheet2!A1:B2", "Sheet1:Sheet2!A1:B2"),
        // The name of the sheet spells a cell, so `B1:S2` is not read as a range before its `!`.
        ("S2!B1:S2!B3", "'S2'!B1:B3"),
    ] {
        let expression = parse(input, Dialect::Ooxml, Context::default()).expect("a formula");
        assert_eq!(print(&expression, Dialect::Ooxml), written, "{input}");
    }
}

/// A range to the same sheet, the dialect it is written in, and what `OpenFormula` writes for it.
const SAME_SHEET_RANGES: [(&str, Dialect, &str); 5] = [
    (
        "Sheet1!A1:Sheet1!B2",
        Dialect::Ooxml,
        "[$Sheet1.A1:$Sheet1.B2]",
    ),
    (
        "Sheet1!A1:Sheet1!A1",
        Dialect::Ooxml,
        "[$Sheet1.A1:$Sheet1.A1]",
    ),
    (
        "[$Sheet1.A1:$Sheet1.B2]",
        Dialect::OpenFormula,
        "[$Sheet1.A1:$Sheet1.B2]",
    ),
    ("Sheet1!A1:B2", Dialect::Ooxml, "[$Sheet1.A1:.B2]"),
    (
        "Sheet1!A1:sheet1!B2",
        Dialect::Ooxml,
        "[$Sheet1.A1:$Sheet1.B2]",
    ),
];

#[test]
fn range_to_same_sheet_is_one_sheet() {
    for (input, dialect, _) in SAME_SHEET_RANGES {
        let expression = parse(input, dialect, Context::default()).expect("a formula");
        let Kind::Reference(reference) = &expression.kind else {
            panic!("{input} is not a reference");
        };
        let sheets = reference.sheets.as_ref().expect("a sheet");
        assert_eq!(
            (sheets.first.as_str(), sheets.last.as_deref()),
            ("Sheet1", None),
            "{input}"
        );
    }
}

#[test]
fn range_to_same_sheet_is_written_by_ods_with_the_sheet_twice() {
    for (input, dialect, ods) in SAME_SHEET_RANGES {
        let expression = parse(input, dialect, Context::default()).expect("a formula");
        assert_eq!(print(&expression, Dialect::OpenFormula), ods, "{input}");
    }
}

#[test]
fn range_to_same_sheet_follows_the_cells_it_covers_in_xlsx() {
    let expression =
        parse("SUM(Data!A1:Data!B2)", Dialect::Ooxml, Context::default()).expect("a formula");
    let moved = Relocation {
        from_sheet: 0,
        rows: (0, 1),
        columns: (0, 1),
        to_sheet: 0,
        down: 2,
        right: 3,
    };
    let after = relocate(&expression, &["Data", "Other"], 1, 1, moved);
    assert_eq!(print(&after, Dialect::Ooxml), "SUM(Data!D3:E4)");
}

#[test]
fn range_to_same_sheet_follows_the_cells_it_covers_in_ods() {
    let expression =
        parse("SUM(Data!A1:Data!B2)", Dialect::Ooxml, Context::default()).expect("a formula");
    let moved = Relocation {
        from_sheet: 0,
        rows: (0, 1),
        columns: (0, 1),
        to_sheet: 0,
        down: 2,
        right: 3,
    };
    let after = relocate(&expression, &["Data", "Other"], 1, 1, moved);
    assert_eq!(
        print(&after, Dialect::OpenFormula),
        "SUM([$Data.D3:$Data.E4])"
    );
}
