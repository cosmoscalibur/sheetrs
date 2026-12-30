//! The notes of the cells of a workbook that holds them in the model, as one of ODS does.

use std::io::Cursor;

use sheetrs_core::{CellNote, CellPos, CellRef, Workbook};
use sheetrs_ops::{CellsRef, Clipboard, Notes, Operation, RowsRef};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn at(cell: &str) -> CellPos {
    let reference = CellRef::from_a1(cell).expect("a cell");
    CellPos {
        row: reference.row.index,
        col: reference.col.index,
    }
}

/// A workbook read from an ODS package that has one note, at `A2`.
fn noted() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    workbook.add_sheet("S", 0);
    let note = CellNote {
        author: "Ana".to_owned(),
        date: "2020-01-02T00:00:00".to_owned(),
        paragraphs: vec!["a < b".to_owned(), "second".to_owned()],
        shown: false,
    };
    workbook.set_note(0, at("A2"), Some(note.into()));
    written(&workbook)
}

fn written(workbook: &Workbook) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut package = Cursor::new(Vec::new());
    sheetrs_ods::write(workbook, &mut package)?;
    Ok(sheetrs_ods::read(Cursor::new(package.into_inner()))?)
}

/// The row of the sheet at index `row`.
fn rows(row: u32) -> RowsRef {
    RowsRef {
        sheet: "S".to_owned(),
        first: row,
        count: 1,
    }
}

/// The cells that have a note after `operations` and a write of the workbook.
fn noted_cells(operations: &[Operation]) -> Result<Vec<CellPos>, Box<dyn std::error::Error>> {
    let mut workbook = noted()?;
    let clipboard = Clipboard::new();
    for operation in operations {
        sheetrs_ops::apply(
            &mut workbook,
            operation,
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
    }
    let read = written(&workbook)?;
    let sheet = read.sheets().next().ok_or("a sheet")?;
    Ok(sheet.notes().map(|(pos, _)| pos).collect())
}

fn range(cells: &str) -> CellsRef {
    let (first, last) = cells.split_once(':').unwrap_or((cells, cells));
    CellsRef {
        sheet: "S".to_owned(),
        first: at(first),
        last: at(last),
    }
}

#[test]
fn a_note_is_read_back_as_it_was_written() -> TestResult {
    let read = noted()?;
    let sheet = read.sheets().next().ok_or("a sheet")?;
    let note = sheet.note(at("A2")).ok_or("a note")?;
    assert_eq!(
        (note.author.as_str(), note.paragraphs.clone()),
        ("Ana", vec!["a < b".to_owned(), "second".to_owned()])
    );
    Ok(())
}

#[test]
fn a_note_moves_with_the_rows_inserted_above_it() -> TestResult {
    let insert = Operation::Insert {
        target: rows(0).into(),
    };
    assert_eq!(noted_cells(&[insert])?, [at("A3")]);
    Ok(())
}

#[test]
fn a_note_goes_with_its_deleted_row() -> TestResult {
    let delete = Operation::Delete {
        target: rows(1).into(),
    };
    assert_eq!(noted_cells(&[delete])?, Vec::<CellPos>::new());
    Ok(())
}

#[test]
fn a_copied_cell_takes_its_note() -> TestResult {
    let copy = Operation::Copy {
        target: range("A2").into(),
    };
    let paste = Operation::Paste {
        target: range("C3").into(),
    };
    assert_eq!(noted_cells(&[copy, paste])?, [at("A2"), at("C3")]);
    Ok(())
}

#[test]
fn a_copy_of_a_sheet_keeps_its_notes() -> TestResult {
    let copy = Operation::DuplicateSheet {
        sheet: "S".to_owned(),
        name: Some("T".to_owned()),
        position: 1,
    };
    let mut workbook = noted()?;
    sheetrs_ops::apply(
        &mut workbook,
        &copy,
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    )?;
    let read = written(&workbook)?;
    let copied = read.sheets().nth(1).ok_or("the copy")?;
    assert!(copied.note(at("A2")).is_some());
    Ok(())
}

#[test]
fn clearing_cells_with_their_notes_removes_the_notes() -> TestResult {
    let clear = Operation::Clear {
        target: range("A2").into(),
        notes: Notes::Delete,
    };
    assert_eq!(noted_cells(&[clear])?, Vec::<CellPos>::new());
    Ok(())
}

#[test]
fn clearing_cells_without_their_notes_keeps_the_notes() -> TestResult {
    let clear = Operation::Clear {
        target: range("A2").into(),
        notes: Notes::Keep,
    };
    assert_eq!(noted_cells(&[clear])?, [at("A2")]);
    Ok(())
}
