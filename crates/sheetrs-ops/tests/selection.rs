//! A selection is valid only for the operation that follows it; it is never adjusted.

use sheetrs_calc::Clock;
use sheetrs_core::{Cell, CellPos, Value, Workbook};
use sheetrs_ops::{
    CellsRef, Clipboard, Error, Operation, PasteShift, PasteWhat, Reference, Selection, SheetRef,
    apply_in, execute_with,
};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut first = workbook.sheet_builder("S1");
    for row in 0..9 {
        for col in 0..3 {
            first.set(
                CellPos { row, col },
                &Cell {
                    value: Value::Number(f64::from(row * 3 + col)),
                    formula: None,
                    stale: false,
                },
            )?;
        }
    }
    first.finish();
    workbook.sheet_builder("S2").finish();
    Ok(workbook)
}

fn cells(sheet: &str, first: (u32, u32), last: (u32, u32)) -> Reference {
    Reference::Cells(CellsRef {
        sheet: sheet.to_owned(),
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

fn select(references: Vec<Reference>) -> Operation {
    Operation::Select { references }
}

fn rows(sheet: &str, first: u32) -> Operation {
    Operation::DeleteRows {
        sheet: sheet.to_owned(),
        first,
        count: 1,
    }
}

fn run(operations: &[Operation]) -> Result<(Workbook, Selection), Error> {
    let mut book = workbook().map_err(|_| Error::LastSheet)?;
    let mut selection = Selection::new();
    let clipboard = Clipboard::new();
    for operation in operations {
        apply_in(&mut book, operation, &mut selection, &clipboard)?;
    }
    Ok((book, selection))
}

fn is_stale(result: &Result<(Workbook, Selection), Error>) -> bool {
    matches!(result, Err(Error::StaleSelection))
}

#[test]
fn select_acts_once() -> TestResult {
    let first = vec![
        select(vec![cells("S1", (0, 0), (0, 0))]),
        Operation::ClearSelected,
    ];
    let (_, selection) = run(&first)?;
    assert!(selection.is_stale());
    let twice = [first.clone(), vec![Operation::ClearSelected]].concat();
    assert!(is_stale(&run(&twice)));
    let again = [first, vec![select(vec![cells("S1", (1, 1), (1, 1))])]].concat();
    assert!(is_stale(&run(&again)));
    Ok(())
}

#[test]
fn selections_extend_each_other() -> TestResult {
    let (_, selection) = run(&[
        select(vec![cells("S1", (0, 0), (0, 0))]),
        select(vec![cells("S1", (1, 1), (1, 1))]),
        Operation::ToValuesSelected,
    ])?;
    assert!(selection.is_stale());
    assert_eq!(selection.references().len(), 2);
    Ok(())
}

#[test]
fn any_operation_between_stales() {
    let between = [
        rows("S2", 0),
        Operation::AddRows {
            sheet: "S2".to_owned(),
            first: 20,
            count: 1,
        },
        Operation::Calculate {
            now: Clock::Fixed(45_000.0),
        },
        Operation::Copy {
            target: cells("S2", (0, 0), (0, 0)),
        },
        Operation::HideRows {
            sheet: "S2".to_owned(),
            runs: vec![(0, 1)],
        },
        Operation::AddSheet {
            name: "S3".to_owned(),
            position: 2,
        },
        Operation::ToValues {
            sheet: "S2".to_owned(),
            first: CellPos { row: 0, col: 0 },
            last: CellPos { row: 0, col: 0 },
        },
        Operation::Clear {
            target: cells("S2", (0, 0), (0, 0)),
        },
    ];
    for operation in between {
        for after in [
            Operation::ClearSelected,
            Operation::ToValuesSelected,
            select(vec![cells("S1", (0, 0), (0, 0))]),
        ] {
            let result = run(&[
                select(vec![cells("S1", (5, 0), (5, 0))]),
                operation.clone(),
                after,
            ]);
            assert!(is_stale(&result), "{operation:?}");
        }
    }
}

#[test]
fn whole_sheet_and_distant_cells_stale_too() {
    let sheet = Reference::Sheet(SheetRef {
        sheet: "S1".to_owned(),
    });
    for reference in [sheet, cells("S1", (0, 0), (0, 0))] {
        let result = run(&[
            select(vec![reference]),
            rows("S1", 8),
            Operation::ClearSelected,
        ]);
        assert!(is_stale(&result));
    }
}

#[test]
fn empty_selection_stays_fresh() -> TestResult {
    let (_, selection) = run(&[rows("S1", 0), Operation::ClearSelected, rows("S1", 0)])?;
    assert!(!selection.is_stale());
    Ok(())
}

#[test]
fn stale_selection_changes_nothing() -> TestResult {
    let mut book = workbook()?;
    let mut selection = Selection::new();
    let clipboard = Clipboard::new();
    for operation in [select(vec![cells("S1", (0, 0), (0, 0))]), rows("S2", 0)] {
        apply_in(&mut book, &operation, &mut selection, &clipboard)?;
    }
    let before = book.fingerprint();
    let result = apply_in(
        &mut book,
        &Operation::ClearSelected,
        &mut selection,
        &clipboard,
    );
    assert!(matches!(result, Err(Error::StaleSelection)));
    assert_eq!(book.fingerprint(), before);
    assert_eq!(selection.references(), [cells("S1", (0, 0), (0, 0))]);
    let added = selection.extend([cells("S1", (1, 1), (1, 1))]);
    assert!(matches!(added, Err(Error::StaleSelection)));
    assert_eq!(selection.references().len(), 1);
    Ok(())
}

#[test]
fn extend_adds_while_fresh() -> TestResult {
    let mut selection = Selection::new();
    selection.extend([cells("S1", (0, 0), (0, 0))])?;
    selection.extend([cells("S1", (1, 1), (1, 1))])?;
    assert_eq!(selection.references().len(), 2);
    assert!(!selection.is_stale());
    Ok(())
}

#[test]
fn paste_shift_stales_selection() -> TestResult {
    let plan = [
        select(vec![cells("S1", (5, 0), (7, 2))]),
        Operation::Copy {
            target: cells("S1", (0, 0), (2, 2)),
        },
        Operation::PasteSpecial {
            target: cells("S1", (5, 0), (5, 0)),
            what: PasteWhat::ALL,
            skip_empty: false,
            operation: None,
            transpose: false,
            shift: Some(PasteShift::Down),
        },
        Operation::ClearSelected,
    ];
    assert!(is_stale(&run(&plan)));
    let mut book = workbook()?;
    let result = execute_with(&mut book, &plan, Clock::Fixed(45_000.0), &Clipboard::new());
    assert!(
        matches!(&result, Err(Error::Operation(3, cause)) if matches!(**cause, Error::StaleSelection)),
        "{result:?}"
    );
    Ok(())
}

#[test]
fn plan_direct_operations_stale() -> TestResult {
    for between in [
        Operation::HideRows {
            sheet: "S2".to_owned(),
            runs: vec![(0, 1)],
        },
        Operation::ToValues {
            sheet: "S2".to_owned(),
            first: CellPos { row: 0, col: 0 },
            last: CellPos { row: 0, col: 0 },
        },
    ] {
        let mut book = workbook()?;
        let plan = [
            select(vec![cells("S1", (0, 0), (0, 0))]),
            between,
            Operation::ClearSelected,
        ];
        let result = execute_with(&mut book, &plan, Clock::Fixed(45_000.0), &Clipboard::new());
        assert!(
            matches!(&result, Err(Error::Operation(2, cause)) if matches!(**cause, Error::StaleSelection)),
            "{result:?}"
        );
    }
    Ok(())
}
