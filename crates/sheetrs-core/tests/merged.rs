//! The merged areas that a sheet keeps.

use sheetrs_core::{CellPos, Workbook};

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

#[test]
fn first_of_overlapping_areas_stays() {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    assert!(sheet.add_merged_area(at(0, 0), at(1, 1)));
    assert!(!sheet.add_merged_area(at(1, 1), at(2, 2)));
    assert!(!sheet.add_merged_area(at(5, 5), at(5, 5)));
    // An area that crosses several bands of the index meets one far below its first row.
    assert!(sheet.add_merged_area(at(10, 3), at(500, 3)));
    assert!(!sheet.add_merged_area(at(400, 0), at(400, 4)));
    assert!(sheet.add_merged_area(at(400, 4), at(400, 5)));
    sheet.finish();
    let view = workbook.sheets().next().expect("a sheet");
    assert_eq!(
        view.merged_areas(),
        [
            (at(0, 0), at(1, 1)),
            (at(10, 3), at(500, 3)),
            (at(400, 4), at(400, 5))
        ]
    );
}

#[test]
fn many_areas_are_checked_against_their_neighbours() {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for row in 0..100_000 {
        assert!(sheet.add_merged_area(at(row, 0), at(row, 1)));
    }
    sheet.finish();
    assert_eq!(
        workbook
            .sheets()
            .next()
            .expect("a sheet")
            .merged_areas()
            .len(),
        100_000
    );
}
