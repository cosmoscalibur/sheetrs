//! The areas of a sheet follow the lines that are deleted and inserted.

use sheetrs_core::{CellPos, Line, MAX_ROWS, Workbook};

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

/// The merged areas of a sheet with the area `B3:C5` after `edit`.
fn areas_after(edit: impl FnOnce(&mut Workbook)) -> Vec<(CellPos, CellPos)> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    assert!(builder.add_merged_area(at(2, 1), at(4, 2)));
    builder.finish();
    edit(&mut workbook);
    workbook
        .sheets()
        .next()
        .expect("a sheet")
        .merged_areas()
        .to_vec()
}

#[test]
fn rows_deleted_above_an_area_move_it_up() {
    let areas = areas_after(|book| book.delete_lines(0, Line::Rows, 0, 2).expect("delete"));
    assert_eq!(areas, [(at(0, 1), at(2, 2))]);
}

#[test]
fn rows_deleted_across_the_start_of_an_area_shrink_it() {
    let areas = areas_after(|book| book.delete_lines(0, Line::Rows, 1, 2).expect("delete"));
    assert_eq!(areas, [(at(1, 1), at(2, 2))]);
}

#[test]
fn rows_deleted_across_the_end_of_an_area_shrink_it() {
    let areas = areas_after(|book| book.delete_lines(0, Line::Rows, 4, 3).expect("delete"));
    assert_eq!(areas, [(at(2, 1), at(3, 2))]);
}

#[test]
fn an_area_whose_lines_are_all_deleted_is_gone() {
    let areas = areas_after(|book| book.delete_lines(0, Line::Columns, 1, 2).expect("delete"));
    assert_eq!(areas, []);
}

#[test]
fn a_column_inserted_inside_an_area_widens_it() {
    let areas = areas_after(|book| book.insert_lines(0, Line::Columns, 2, 1).expect("insert"));
    assert_eq!(areas, [(at(2, 1), at(4, 3))]);
}

/// The merged areas of a sheet with the whole column `B` merged after `edit`.
fn whole_column_after(edit: impl FnOnce(&mut Workbook)) -> Vec<(CellPos, CellPos)> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    assert!(builder.add_merged_area(at(0, 1), at(MAX_ROWS - 1, 1)));
    builder.finish();
    edit(&mut workbook);
    workbook
        .sheets()
        .next()
        .expect("a sheet")
        .merged_areas()
        .to_vec()
}

#[test]
fn an_area_of_a_whole_column_stays_whole_when_rows_are_inserted() {
    let areas = whole_column_after(|book| book.insert_lines(0, Line::Rows, 0, 1).expect("insert"));
    assert_eq!(areas, [(at(0, 1), at(MAX_ROWS - 1, 1))]);
}

#[test]
fn an_area_of_a_whole_column_stays_whole_when_rows_are_deleted() {
    let areas = whole_column_after(|book| book.delete_lines(0, Line::Rows, 4, 2).expect("delete"));
    assert_eq!(areas, [(at(0, 1), at(MAX_ROWS - 1, 1))]);
}
