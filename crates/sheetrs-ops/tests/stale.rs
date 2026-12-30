//! Which formulas an operation that moves or removes lines or sheets flags to be calculated again,
//! and what a calculation then gives. The flags are those that `formulas_are_stale_after_structure_edits_as_in_the_oracle` (an
//! oracle test) measures against `LibreOffice`.

use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;
use std::io::Cursor;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{CellPos, ErrorKind, Locale, Overrides, Value, ValueRef, Workbook};
use sheetrs_ops::Operation;
use sheetrs_testkit::stale::{Book, CACHED_NUMBER, Content, package};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const NUMBERS: &[(&str, Content<'static>)] = &[
    ("A1", Content::Number(1.0)),
    ("B1", Content::Number(2.0)),
    ("C1", Content::Number(3.0)),
    ("D1", Content::Number(4.0)),
    ("E1", Content::Number(5.0)),
    ("A2", Content::Number(6.0)),
    ("A3", Content::Number(7.0)),
];

fn book(
    generator: Option<&str>,
    formulas: &[(&'static str, Content<'static>)],
    other: &[(&'static str, Content<'static>)],
    names: &[(&str, &str)],
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let first: Vec<(&str, Content<'static>)> = NUMBERS.iter().chain(formulas).copied().collect();
    let bytes = package(&Book {
        generator,
        sheets: &[("S1", &first), ("S2", other)],
        names,
    })?;
    Ok(sheetrs_xlsx::read(Cursor::new(bytes))?)
}

fn formula(text: &'static str) -> Content<'static> {
    Content::Formula(text)
}

/// Whether the formula at `address` of `sheet` is flagged stale.
fn stale(
    workbook: &Workbook,
    sheet: &str,
    address: &str,
) -> Result<bool, Box<dyn std::error::Error>> {
    let reference = sheetrs_core::CellRef::from_a1(address)?;
    let pos = CellPos {
        row: reference.row.index,
        col: reference.col.index,
    };
    workbook
        .sheet(sheet)
        .and_then(|view| view.get(pos))
        .map(|view| view.stale)
        .ok_or_else(|| format!("no cell at {sheet}!{address}").into())
}

fn value(
    workbook: &Workbook,
    sheet: &str,
    address: &str,
) -> Result<Value, Box<dyn std::error::Error>> {
    let reference = sheetrs_core::CellRef::from_a1(address)?;
    let pos = CellPos {
        row: reference.row.index,
        col: reference.col.index,
    };
    let view = workbook
        .sheet(sheet)
        .and_then(|view| view.get(pos))
        .ok_or("no cell")?;
    Ok(match view.value {
        ValueRef::Number(number) => Value::Number(number),
        ValueRef::Text(text) => Value::Text(text.into()),
        ValueRef::Error(kind) => Value::Error(kind),
        ValueRef::Bool(flag) => Value::Bool(flag),
        ValueRef::Empty => Value::Empty,
    })
}

fn calculate(workbook: &mut Workbook, all: bool) -> TestResult {
    recalculate(
        workbook,
        Options {
            now: Clock::Fixed(45_000.0),
            all,
        },
    )?;
    Ok(())
}

fn deleted_column_book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = book(
        Some("Microsoft Excel"),
        &[
            ("K1", formula("C1+1")),
            ("K2", formula("D1+1")),
            ("K3", formula("SUM(A1:E1)")),
            ("K4", formula("SUM(D1:E1)")),
            ("K5", formula("SUM(A:A)")),
            ("K6", formula("SUM(C:C)")),
            ("K7", formula("SUM(1:1)")),
            ("K8", formula("SUM(A1:B1)+SUM(D1:E1)")),
            ("K9", formula("SUM(A1:A3)")),
        ],
        &[("A1", formula("S1!C1+1")), ("A2", formula("S1!D1+1"))],
        &[],
    )?;
    apply(&mut workbook, &ops::delete_columns("S1", 2..3))?;
    Ok(workbook)
}

#[test]
fn deletion_flags_readers_of_removed_cells() -> TestResult {
    let workbook = deleted_column_book()?;
    // Column K is column J now.
    for (address, expected) in [
        ("J1", true),
        ("J2", false),
        ("J3", true),
        ("J4", false),
        ("J5", false),
        ("J6", true),
        ("J7", true),
        ("J8", false),
        ("J9", false),
    ] {
        assert_eq!(stale(&workbook, "S1", address)?, expected, "{address}");
    }
    Ok(())
}

#[test]
fn deletion_flags_the_readers_of_removed_cells_on_other_sheets() -> TestResult {
    let workbook = deleted_column_book()?;
    assert!(stale(&workbook, "S2", "A1")?);
    Ok(())
}

#[test]
fn deletion_leaves_the_readers_of_other_cells_on_other_sheets_unflagged() -> TestResult {
    let workbook = deleted_column_book()?;
    assert!(!stale(&workbook, "S2", "A2")?);
    Ok(())
}

#[test]
fn insertion_flags_ranges_that_grow() -> TestResult {
    let mut workbook = book(
        Some("Microsoft Excel"),
        &[
            ("K1", formula("SUM(B1:D1)")),
            ("K2", formula("SUM(C1:E1)")),
            ("K3", formula("SUM(A1:B1)")),
            ("K4", formula("SUM(1:1)")),
            ("K5", formula("SUM(A:A)")),
            ("K6", formula("SUM(A:E)")),
            ("K7", formula("D1+1")),
        ],
        &[],
        &[],
    )?;
    apply(&mut workbook, &ops::insert_columns("S1", 2..3))?;
    for (address, expected) in [
        ("L1", true),
        ("L2", false),
        ("L3", false),
        ("L4", true),
        ("L5", false),
        ("L6", true),
        ("L7", false),
    ] {
        assert_eq!(stale(&workbook, "S1", address)?, expected, "{address}");
    }
    Ok(())
}

fn moved_position_book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = book(
        Some("Microsoft Excel"),
        &[
            ("K1", formula("ROW(A1)")),
            ("K2", formula("COLUMN(A1)")),
            ("K3", formula("ROWS(A1:A3)")),
            ("A10", formula("ROW()")),
        ],
        &[],
        &[],
    )?;
    apply(&mut workbook, &ops::delete_columns("S1", 2..3))?;
    Ok(workbook)
}

#[test]
fn moved_position_readers_flagged() -> TestResult {
    let workbook = moved_position_book()?;
    assert!(stale(&workbook, "S1", "J1")?);
    assert!(stale(&workbook, "S1", "J2")?);
    Ok(())
}

#[test]
fn a_moved_reader_of_a_size_is_not_flagged() -> TestResult {
    assert!(!stale(&moved_position_book()?, "S1", "J3")?);
    Ok(())
}

/// A formula to the left of the deleted column does not move.
#[test]
fn a_formula_that_does_not_move_is_not_flagged() -> TestResult {
    assert!(!stale(&moved_position_book()?, "S1", "A10")?);
    Ok(())
}

#[test]
fn moved_names_flag_their_readers_chain_only_when_cells_change() -> TestResult {
    let mut workbook = book(
        Some("Microsoft Excel"),
        &[
            ("K1", formula("N_moves+1")),
            ("K2", formula("N_left+1")),
            ("K3", formula("N_chain+1")),
            ("K4", formula("N_range+1")),
            ("K5", formula("N_range_chain+1")),
        ],
        &[],
        &[
            ("N_moves", "S1!$D$1"),
            ("N_left", "S1!$A$1"),
            ("N_chain", "N_moves+1"),
            ("N_range", "S1!$A$1:$E$1"),
            ("N_range_chain", "SUM(N_range)"),
        ],
    )?;
    apply(&mut workbook, &ops::delete_columns("S1", 2..3))?;
    for (address, expected) in [
        ("J1", true),
        ("J2", false),
        ("J3", false),
        ("J4", true),
        ("J5", true),
    ] {
        assert_eq!(stale(&workbook, "S1", address)?, expected, "{address}");
    }
    Ok(())
}

#[test]
fn sheet_changes_flag_every_formula_or_none() -> TestResult {
    let formulas = [("K1", formula("A1+1")), ("K2", formula("S2!A1+1"))];
    let other = [("A1", Content::Number(1.0)), ("A2", formula("A1+1"))];
    for (operation, flagged) in [
        (
            Operation::MoveSheet {
                sheet: "S1".to_owned(),
                position: 0,
            },
            false,
        ),
        (
            Operation::MoveSheet {
                sheet: "S2".to_owned(),
                position: 0,
            },
            true,
        ),
        (
            Operation::RenameSheet {
                sheet: "S2".to_owned(),
                name: "T2".to_owned(),
            },
            false,
        ),
        (
            Operation::AddSheet {
                name: "S3".to_owned(),
                position: 2,
            },
            true,
        ),
    ] {
        let mut workbook = book(Some("Microsoft Excel"), &formulas, &other, &[])?;
        apply(&mut workbook, &operation)?;
        let second = workbook
            .sheets()
            .map(|view| view.name().to_owned())
            .find(|name| name == "S2" || name == "T2")
            .ok_or("no second sheet")?;
        for (sheet, address) in [("S1", "K1"), ("S1", "K2"), (second.as_str(), "A2")] {
            assert_eq!(stale(&workbook, sheet, address)?, flagged, "{operation:?}");
        }
    }
    Ok(())
}

fn calculated_after_deletion() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = book(
        Some("Microsoft Excel"),
        &[],
        &[
            ("A1", formula("S1!B1+1")),
            ("A2", formula("A1+1")),
            ("A3", formula("A2*2")),
            ("A4", formula("S1!A1+1")),
        ],
        &[],
    )?;
    apply(&mut workbook, &ops::delete_columns("S1", 1..2))?;
    calculate(&mut workbook, false)?;
    Ok(workbook)
}

#[test]
fn flagged_formula_readers_calculate_after_deletion() -> TestResult {
    let workbook = calculated_after_deletion()?;
    for address in ["A1", "A2", "A3"] {
        assert_eq!(
            value(&workbook, "S2", address)?,
            Value::Error(ErrorKind::Ref),
            "{address}"
        );
    }
    Ok(())
}

/// What does not read a removed cell keeps the result that the file held.
#[test]
fn a_formula_that_reads_no_removed_cell_keeps_its_result() -> TestResult {
    let workbook = calculated_after_deletion()?;
    assert_eq!(value(&workbook, "S2", "A4")?, Value::Number(CACHED_NUMBER));
    Ok(())
}

/// A text that a program `LibreOffice` does not know cached is calculated again on load, and the
/// formula that reads it keeps the number the file held; the readers of a volatile formula are
/// calculated, through others too.
fn loaded_book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let bytes = package(&Book {
        generator: None,
        sheets: &[(
            "S1",
            &[
                ("A1", Content::Formula("NOW()")),
                ("A2", Content::Formula("A1+1")),
                ("B1", Content::Formula("A2*2")),
                ("C1", Content::TextFormula("\"x\"&\"y\"")),
                ("D1", Content::Formula("LEN(C1)")),
            ],
        )],
        names: &[],
    })?;
    Ok(sheetrs_xlsx::read(Cursor::new(bytes))?)
}

#[test]
fn a_text_cached_by_an_unknown_program_is_stale_on_load() -> TestResult {
    assert!(stale(&loaded_book()?, "S1", "C1")?);
    Ok(())
}

#[test]
fn a_text_cached_by_an_unknown_program_is_calculated_again() -> TestResult {
    let mut workbook = loaded_book()?;
    calculate(&mut workbook, false)?;
    assert_eq!(value(&workbook, "S1", "C1")?, Value::Text("xy".into()));
    Ok(())
}

#[test]
fn the_reader_of_a_text_cached_by_an_unknown_program_keeps_the_number_of_the_file() -> TestResult {
    let mut workbook = loaded_book()?;
    calculate(&mut workbook, false)?;
    assert_eq!(value(&workbook, "S1", "D1")?, Value::Number(CACHED_NUMBER));
    Ok(())
}

#[test]
fn the_readers_of_a_volatile_formula_are_calculated() -> TestResult {
    let mut workbook = loaded_book()?;
    calculate(&mut workbook, false)?;
    for address in ["A1", "A2", "B1"] {
        assert!(
            matches!(value(&workbook, "S1", address)?, Value::Number(n) if n != CACHED_NUMBER),
            "{address}"
        );
    }
    Ok(())
}

/// A workbook that Excel saved in `es_CO`: `A1` holds a date and `B1` caches its day name there.
fn day_name_book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let bytes = package(&Book {
        generator: Some("Microsoft Excel"),
        sheets: &[(
            "S1",
            &[
                ("A1", Content::Number(45_000.0)),
                ("C1", Content::TextFormula("TEXT(A1,\"dddd\")")),
                ("D1", Content::Number(1.0)),
            ],
        )],
        names: &[],
    })?;
    let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    workbook.set_result(
        0,
        CellPos { row: 0, col: 2 },
        &Value::Text("miércoles".into()),
    )?;
    Ok(workbook)
}

/// An operation that reads none of the cells leaves the text as the file held it.
#[test]
fn text_cached_in_other_locale_is_kept_by_a_calculation() -> TestResult {
    let mut workbook = day_name_book()?;
    apply(&mut workbook, &ops::delete_columns("S1", 3..4))?;
    calculate(&mut workbook, false)?;
    assert_eq!(
        value(&workbook, "S1", "C1")?,
        Value::Text("miércoles".into())
    );
    Ok(())
}

/// A forced calculation gives the day name of the locale in use.
#[test]
fn text_cached_in_other_locale_is_calculated_again_by_a_forced_calculation() -> TestResult {
    let mut workbook = day_name_book()?;
    apply(&mut workbook, &ops::delete_columns("S1", 3..4))?;
    calculate(&mut workbook, true)?;
    assert_eq!(
        value(&workbook, "S1", "C1")?,
        Value::Text("Wednesday".into())
    );
    Ok(())
}

fn es_co_book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = day_name_book()?;
    workbook.set_overrides(Overrides {
        locale: Some(Locale::from_tag("es_CO")?),
        ..Overrides::default()
    });
    Ok(workbook)
}

#[test]
fn text_cached_in_the_locale_in_use_is_kept_by_a_calculation() -> TestResult {
    let mut workbook = es_co_book()?;
    calculate(&mut workbook, false)?;
    assert_eq!(
        value(&workbook, "S1", "C1")?,
        Value::Text("miércoles".into())
    );
    Ok(())
}

#[test]
fn a_forced_calculation_in_the_locale_of_the_cache_gives_the_same_text() -> TestResult {
    let mut workbook = es_co_book()?;
    calculate(&mut workbook, true)?;
    assert_eq!(
        value(&workbook, "S1", "C1")?,
        Value::Text("miércoles".into())
    );
    Ok(())
}

#[test]
fn a_forced_calculation_after_a_change_of_locale_gives_its_day_name() -> TestResult {
    let mut workbook = es_co_book()?;
    workbook.set_overrides(Overrides {
        locale: Some(Locale::from_tag("en_US")?),
        ..Overrides::default()
    });
    calculate(&mut workbook, true)?;
    assert_eq!(
        value(&workbook, "S1", "C1")?,
        Value::Text("Wednesday".into())
    );
    Ok(())
}

fn converted_book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = book(
        Some("Microsoft Excel"),
        &[
            ("B1", formula("A1+1")),
            ("B2", formula("A1*2")),
            ("C1", formula("B1+1")),
            ("C2", formula("SUM(B1:B2)")),
            ("D1", formula("C1+1")),
            ("E1", Content::TextFormula("B1&\"z\"")),
            ("F1", formula("A1+1")),
        ],
        &[("A1", formula("S1!B1+1")), ("A2", formula("S1!F1+1"))],
        &[],
    )?;
    apply(
        &mut workbook,
        &ops::to_values("S1", CellPos { row: 0, col: 1 }, CellPos { row: 1, col: 1 }),
    )?;
    Ok(workbook)
}

#[test]
fn conversion_flags_readers_of_converted() -> TestResult {
    let workbook = converted_book()?;
    for (sheet, address, expected) in [
        ("S1", "C1", true),
        ("S1", "C2", true),
        ("S1", "E1", true),
        ("S1", "F1", false),
        ("S2", "A1", true),
        ("S2", "A2", false),
    ] {
        assert_eq!(
            stale(&workbook, sheet, address)?,
            expected,
            "{sheet}!{address}"
        );
    }
    Ok(())
}

#[test]
fn a_flagged_reader_of_a_converted_cell_is_calculated() -> TestResult {
    let mut workbook = converted_book()?;
    calculate(&mut workbook, false)?;
    assert_eq!(
        value(&workbook, "S1", "D1")?,
        Value::Number(CACHED_NUMBER + 2.0)
    );
    Ok(())
}

#[test]
fn a_formula_that_reads_no_converted_cell_keeps_its_result() -> TestResult {
    let mut workbook = converted_book()?;
    calculate(&mut workbook, false)?;
    assert_eq!(value(&workbook, "S1", "F1")?, Value::Number(CACHED_NUMBER));
    Ok(())
}
