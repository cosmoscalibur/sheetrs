//! A selection is one step: the references its sources build and the action done to them.

use sheetrs_calc::Clock;
use sheetrs_core::{Cell, CellPos, Value, Workbook};
use sheetrs_ops::{
    CellsRef, Clipboard, Error, Matching, Operation, Reference, Search, SelectedAction, SheetRef,
    Source, apply_in, execute_with,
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

fn named(references: Vec<Reference>) -> Source {
    Source::References(references)
}

fn selected(sources: Vec<Source>, action: SelectedAction) -> Operation {
    Operation::Selected { sources, action }
}

fn rows(sheet: &str, first: u32) -> Operation {
    Operation::DeleteRows {
        sheet: sheet.to_owned(),
        first,
        count: 1,
    }
}

fn number(book: &Workbook, row: u32, col: u32) -> Option<f64> {
    match book.sheet("S1")?.get(CellPos { row, col })?.to_cell().value {
        Value::Number(number) => Some(number),
        _ => None,
    }
}

#[test]
fn sources_add_up_in_one_step() -> TestResult {
    let mut book = workbook()?;
    apply_in(
        &mut book,
        &selected(
            vec![
                named(vec![cells("S1", (0, 0), (0, 0))]),
                named(vec![
                    cells("S1", (1, 1), (1, 1)),
                    cells("S1", (2, 2), (2, 2)),
                ]),
            ],
            SelectedAction::Clear,
        ),
        &Clipboard::new(),
    )?;
    assert_eq!(number(&book, 0, 0), None);
    assert_eq!(number(&book, 1, 1), None);
    assert_eq!(number(&book, 2, 2), None);
    assert_eq!(number(&book, 3, 0), Some(9.0));
    Ok(())
}

#[test]
fn find_source_adds_the_cells_it_finds() -> TestResult {
    let mut book = workbook()?;
    let search = Search {
        text: "4".to_owned(),
        matching: Matching::Whole,
        case_sensitive: false,
        by_row: false,
    };
    // The cells hold numbers, so a search for a text finds none of them.
    apply_in(
        &mut book,
        &selected(
            vec![
                named(vec![cells("S1", (0, 0), (0, 0))]),
                Source::Find {
                    target: Reference::Sheet(SheetRef {
                        sheet: "S1".to_owned(),
                    }),
                    search,
                    scope: None,
                },
            ],
            SelectedAction::Clear,
        ),
        &Clipboard::new(),
    )?;
    assert_eq!(number(&book, 0, 0), None);
    assert_eq!(number(&book, 1, 1), Some(4.0));
    Ok(())
}

#[test]
fn empty_selection_changes_nothing() -> TestResult {
    let mut book = workbook()?;
    let before = book.fingerprint();
    for action in [SelectedAction::Clear, SelectedAction::ToValues] {
        apply_in(&mut book, &selected(Vec::new(), action), &Clipboard::new())?;
    }
    assert_eq!(book.fingerprint(), before);
    Ok(())
}

#[test]
fn a_source_that_fails_leaves_the_workbook_as_it_was() -> TestResult {
    let mut book = workbook()?;
    let before = book.fingerprint();
    let missing = Reference::Sheet(SheetRef {
        sheet: "Other".to_owned(),
    });
    for action in [SelectedAction::Clear, SelectedAction::ToValues] {
        let result = apply_in(
            &mut book,
            &selected(
                vec![
                    named(vec![cells("S1", (0, 0), (0, 0))]),
                    named(vec![missing.clone()]),
                ],
                action,
            ),
            &Clipboard::new(),
        );
        assert!(matches!(result, Err(Error::NoSuchSheet(_))), "{result:?}");
        assert_eq!(book.fingerprint(), before);
    }
    Ok(())
}

#[test]
fn the_step_that_fails_is_named_in_a_plan() -> TestResult {
    let mut book = workbook()?;
    let plan = [
        rows("S1", 0),
        selected(
            vec![named(vec![Reference::Sheet(SheetRef {
                sheet: "Other".to_owned(),
            })])],
            SelectedAction::Clear,
        ),
    ];
    let result = execute_with(&mut book, &plan, Clock::Fixed(45_000.0), &Clipboard::new());
    assert!(
        matches!(&result, Err(Error::Operation(1, cause)) if matches!(**cause, Error::NoSuchSheet(_))),
        "{result:?}"
    );
    Ok(())
}

#[test]
fn selection_in_a_plan_reads_the_sheet_after_the_deletions_before_it() -> TestResult {
    let mut book = workbook()?;
    let plan = [
        rows("S1", 0),
        selected(
            vec![named(vec![cells("S1", (0, 0), (0, 0))])],
            SelectedAction::Clear,
        ),
    ];
    execute_with(&mut book, &plan, Clock::Fixed(45_000.0), &Clipboard::new())?;
    // Row 1 moved up to the first row, and was emptied there.
    assert_eq!(number(&book, 0, 0), None);
    assert_eq!(number(&book, 0, 1), Some(4.0));
    Ok(())
}
