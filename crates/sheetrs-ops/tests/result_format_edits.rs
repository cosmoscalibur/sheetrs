//! What an edit of the clipboard does with the number format that the result of a formula gave a
//! cell, against what `LibreOffice` did, recorded in
//! `sheetrs-testkit/data/result_format_edits_observations.tsv` by
//! `sheetrs-testkit/oracle/observe_result_format_edits.py`.

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};
use sheetrs_ops::{
    CellsRef, Clipboard, Operation, PasteSpecial, PasteWhat, Reference, execute_with,
};

const OBSERVED: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/result_format_edits_observations.tsv"
));

const OPTIONS: Options = Options {
    now: Clock::Fixed(46_000.5),
    all: true,
};

const B1: CellPos = CellPos { row: 0, col: 1 };
const D1: CellPos = CellPos { row: 0, col: 3 };

fn cells(pos: CellPos) -> Reference {
    Reference::Cells(CellsRef {
        sheet: "S1".into(),
        first: pos,
        last: pos,
    })
}

/// The operations of the edit `name` of the observations, and the cell that is read after it.
fn edit(name: &str) -> Option<(Vec<Operation>, CellPos)> {
    let copy = Operation::Copy {
        target: cells(B1).into(),
    };
    let paste = Operation::Paste {
        target: cells(D1).into(),
    };
    let special = |what| Operation::PasteSpecial {
        target: cells(D1).into(),
        options: PasteSpecial {
            what,
            operation: None,
            skip_empty: false,
            transpose: false,
            shift: None,
        },
    };
    let values = PasteWhat::STRINGS | PasteWhat::NUMBERS | PasteWhat::DATES;
    Some(match name {
        "paste" => (vec![copy, paste], D1),
        "values" => (vec![copy, special(values)], D1),
        "formats" => (vec![copy, special(PasteWhat::FORMATS)], D1),
        "cut" => (
            vec![
                Operation::Cut {
                    target: cells(B1).into(),
                },
                paste,
            ],
            D1,
        ),
        "to-values" => (
            vec![Operation::ToValues {
                target: cells(B1).into(),
            }],
            B1,
        ),
        _ => return None,
    })
}

#[test]
fn an_edit_takes_the_format_of_a_result_where_the_office_does()
-> Result<(), Box<dyn std::error::Error>> {
    for line in OBSERVED.lines() {
        let mut fields = line.split('\t');
        let name = fields.next().ok_or("no edit")?;
        let (operations, read) = edit(name).ok_or("an unknown edit")?;
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        for (col, value, formula) in [
            (0, Value::Number(1.0), None),
            (1, Value::Empty, Some("IF($A$1>0,TODAY(),0.5)")),
        ] {
            sheet.set(
                CellPos { row: 0, col },
                &Cell {
                    value,
                    formula: formula.map(|text: &str| Formula::Text(text.into())),
                    stale: false,
                },
            )?;
        }
        sheet.finish();
        recalculate(&mut workbook, OPTIONS)?;
        execute_with(&mut workbook, &operations, OPTIONS.now, &Clipboard::new())?;
        recalculate(&mut workbook, OPTIONS)?;
        let after = workbook.number_format_of(0, read).to_owned();
        workbook.set_result(0, CellPos { row: 0, col: 0 }, &Value::Number(0.0))?;
        recalculate(&mut workbook, OPTIONS)?;
        let later = workbook.number_format_of(0, read);
        assert_eq!(
            vec![after.as_str(), later],
            fields.collect::<Vec<_>>(),
            "{name}"
        );
    }
    Ok(())
}
