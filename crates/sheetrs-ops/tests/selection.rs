//! Where the selection goes when the cells under it move.

use sheetrs_core::{CellPos, Workbook};
use sheetrs_ops::{
    CellsRef, Clipboard, Operation, Reference, RowsRef, Selection, SheetRef, apply_in,
};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn workbook() -> Workbook {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    workbook.sheet_builder("S2").finish();
    workbook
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

fn selected(
    references: Vec<Reference>,
    then: &Operation,
) -> Result<Vec<Reference>, sheetrs_ops::Error> {
    let mut book = workbook();
    let mut selection = Selection::new();
    let clipboard = Clipboard::new();
    apply_in(
        &mut book,
        &Operation::Select { references },
        &mut selection,
        &clipboard,
    )?;
    apply_in(&mut book, then, &mut selection, &clipboard)?;
    Ok(selection.references().to_vec())
}

#[test]
fn selection_follows_insertion() -> TestResult {
    let insert = Operation::AddRows {
        sheet: "S1".to_owned(),
        first: 3,
        count: 2,
    };
    let kept = selected(
        vec![
            cells("S1", (0, 0), (1, 1)),
            cells("S1", (3, 0), (4, 1)),
            cells("S1", (2, 0), (5, 1)),
            cells("S2", (3, 0), (4, 1)),
            Reference::Rows(RowsRef {
                sheet: "S1".to_owned(),
                first: 2,
                count: 3,
            }),
            Reference::Sheet(SheetRef {
                sheet: "S1".to_owned(),
            }),
        ],
        &insert,
    )?;
    assert_eq!(kept[0], cells("S1", (0, 0), (1, 1)));
    assert_eq!(kept[1], cells("S1", (5, 0), (6, 1)));
    assert_eq!(kept[2], cells("S1", (2, 0), (7, 1)));
    assert_eq!(kept[3], cells("S2", (3, 0), (4, 1)));
    assert_eq!(
        kept[4],
        Reference::Rows(RowsRef {
            sheet: "S1".to_owned(),
            first: 2,
            count: 5,
        })
    );
    Ok(())
}

#[test]
fn selection_follows_column_insertion() -> TestResult {
    let insert = Operation::AddColumns {
        sheet: "S1".to_owned(),
        first: 1,
        count: 1,
    };
    let kept = selected(vec![cells("S1", (0, 1), (0, 2))], &insert)?;
    assert_eq!(kept, vec![cells("S1", (0, 2), (0, 3))]);
    Ok(())
}

#[test]
fn selection_follows_cut_cells() -> TestResult {
    let mut book = workbook();
    let mut selection = Selection::new();
    let clipboard = Clipboard::new();
    let step = |book: &mut Workbook, selection: &mut Selection, operation: Operation| {
        apply_in(book, &operation, selection, &clipboard)
    };
    step(
        &mut book,
        &mut selection,
        Operation::Select {
            references: vec![
                cells("S1", (0, 0), (0, 0)),
                cells("S1", (0, 0), (2, 2)),
                cells("S2", (0, 0), (0, 0)),
            ],
        },
    )?;
    step(
        &mut book,
        &mut selection,
        Operation::Cut {
            target: cells("S1", (0, 0), (1, 1)),
        },
    )?;
    step(
        &mut book,
        &mut selection,
        Operation::Paste {
            target: cells("S2", (4, 3), (4, 3)),
        },
    )?;
    assert_eq!(
        selection.references(),
        [
            cells("S2", (4, 3), (4, 3)),
            cells("S1", (0, 0), (2, 2)),
            cells("S2", (0, 0), (0, 0)),
        ]
    );
    Ok(())
}
