//! Special paste against what `LibreOffice` did (`.uno:InsertContents`), recorded in
//! `sheetrs-testkit/data/paste_special_observations.tsv` by
//! `sheetrs-testkit/oracle/observe_paste_special.py`.

use std::collections::HashMap;

use sheetrs_calc::Clock;
use sheetrs_core::{Cell, CellPos, Formula, FormulaRef, Value, ValueRef, Workbook};
use sheetrs_ops::{CellsRef, Clipboard, Operation, PasteWhat, Reference, execute_with};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const OBSERVATIONS: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/paste_special_observations.tsv"
));

fn put(
    workbook: &mut Workbook,
    cells: &[(u32, u32, Value, Option<&str>)],
) -> Result<(), Box<dyn std::error::Error>> {
    let mut sheet = workbook.sheet_builder("S1");
    for (row, col, value, formula) in cells {
        sheet.set(
            CellPos {
                row: *row,
                col: *col,
            },
            &Cell {
                value: value.clone(),
                formula: formula.map(|text| Formula::Text(text.to_owned())),
                stale: false,
            },
        )?;
    }
    sheet.finish();
    Ok(())
}

fn number(value: f64) -> Value {
    Value::Number(value)
}

/// The sheet of the probe: numbers, a text, an empty cell and formulas to copy, and cells with
/// their own content to paste over.
fn probe_workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    put(
        &mut workbook,
        &[
            (0, 0, number(1.0), None),
            (0, 1, number(2.0), None),
            (0, 2, number(3.0), None),
            (1, 0, number(10.0), None),
            (1, 1, Value::Text("t".into()), None),
            (2, 0, number(3.0), Some("A1+B1")),
            (2, 1, number(11.0), Some("SUM(A1:A2)")),
            (2, 2, number(2.0), Some("A1*2")),
            (5, 0, number(100.0), None),
            (5, 1, number(200.0), None),
            (5, 2, number(300.0), None),
            (5, 3, number(55.0), None),
            (6, 0, number(400.0), None),
            (6, 1, Value::Text("dest".into()), None),
            (6, 2, number(600.0), None),
            (7, 0, number(7.0), None),
            (8, 0, number(8.0), None),
        ],
    )?;
    Ok(workbook)
}

fn cells(first: (u32, u32), last: (u32, u32)) -> Reference {
    Reference::Cells(CellsRef {
        sheet: "S1".to_owned(),
        first: CellPos {
            row: first.0,
            col: first.1,
        },
        last: CellPos {
            row: last.0,
            col: last.1,
        },
    })
}

/// What a cell holds as the probe writes it, and its formula.
fn observed(workbook: &Workbook, row: u32, col: u32) -> (String, String) {
    let Some(view) = workbook.sheet("S1") else {
        return (String::new(), String::new());
    };
    let Some(found) = view.get(CellPos { row, col }) else {
        return ("empty".to_owned(), String::new());
    };
    let value = match found.value {
        ValueRef::Empty => "empty".to_owned(),
        ValueRef::Number(number) => format!("n:{number:?}"),
        ValueRef::Text(text) => format!("s:{text}"),
        ValueRef::Bool(flag) => format!("n:{}", if flag { "1.0" } else { "0.0" }),
        ValueRef::Error(kind) => format!("e:{}", kind.as_text()),
    };
    let formula = match found.formula {
        Some(FormulaRef::Text(text)) => format!("={text}"),
        _ => String::new(),
    };
    (value, formula)
}

fn check(case: &str, chosen: PasteWhat, skip_empty: bool) -> TestResult {
    let mut table: HashMap<String, (String, String)> = HashMap::new();
    for line in OBSERVATIONS.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        if let [name, address, value, formula, _] = fields.as_slice()
            && *name == case
        {
            table.insert(
                (*address).to_owned(),
                ((*value).to_owned(), (*formula).to_owned()),
            );
        }
    }
    assert!(!table.is_empty(), "no observations of {case}");
    let mut workbook = probe_workbook()?;
    execute_with(
        &mut workbook,
        &[
            Operation::Copy {
                target: cells((0, 0), (2, 2)),
            },
            Operation::PasteSpecial {
                target: cells((5, 0), (5, 0)),
                what: chosen,
                skip_empty,
            },
        ],
        Clock::Fixed(45_000.5),
        &Clipboard::new(),
    )?;
    for row in 5..10 {
        for col in 0..6 {
            let address = format!("{}{}", char::from(b'A' + u8::try_from(col)?), row + 1);
            let expected = table.get(&address).cloned().unwrap_or_default();
            assert_eq!(observed(&workbook, row, col), expected, "{case} {address}");
        }
    }
    Ok(())
}

#[test]
fn everything_pastes_all() -> TestResult {
    check("all", PasteWhat::ALL, false)
}

#[test]
fn values_drop_formulas() -> TestResult {
    check("values", PasteWhat::STRINGS | PasteWhat::NUMBERS, false)
}

#[test]
fn values_formulas_both() -> TestResult {
    check(
        "values_formulas",
        PasteWhat::STRINGS | PasteWhat::NUMBERS | PasteWhat::FORMULAS,
        false,
    )
}

#[test]
fn formulas_only_keep_constants() -> TestResult {
    check("formulas", PasteWhat::FORMULAS, false)
}

#[test]
fn text_only() -> TestResult {
    check("text", PasteWhat::STRINGS, false)
}

#[test]
fn numbers_only_empty_cells() -> TestResult {
    check("numbers", PasteWhat::NUMBERS, false)
}

#[test]
fn dates_alone_paste_nothing() -> TestResult {
    check("dates", PasteWhat::NOTHING, false)
}

#[test]
fn formats_only_keep_values() -> TestResult {
    check("formats", PasteWhat::FORMATS, false)
}

#[test]
fn values_formats() -> TestResult {
    check(
        "values_formats",
        PasteWhat::STRINGS | PasteWhat::NUMBERS | PasteWhat::FORMATS,
        false,
    )
}

#[test]
fn skip_empty_keeps_cells() -> TestResult {
    check("skip_empty", PasteWhat::ALL, true)
}

#[test]
fn skip_empty_values() -> TestResult {
    check("skip_values", PasteWhat::STRINGS | PasteWhat::NUMBERS, true)
}
