//! The merged areas that a sheet keeps.

use sheetrs_core::{CellPos, Workbook};

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

/// What `sheet` returns after it adds areas to a sheet, and the areas that the sheet keeps.
fn areas_after(
    sheet: impl FnOnce(&mut sheetrs_core::SheetBuilder<'_>) -> bool,
) -> (bool, Vec<(CellPos, CellPos)>) {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    let last = sheet(&mut builder);
    builder.finish();
    let view = workbook.sheets().next().expect("a sheet");
    (last, view.merged_areas().to_vec())
}

fn overlapping(sheet: &mut sheetrs_core::SheetBuilder<'_>) -> bool {
    assert!(sheet.add_merged_area(at(0, 0), at(1, 1)));
    sheet.add_merged_area(at(1, 1), at(2, 2))
}

#[test]
fn an_area_that_overlaps_an_earlier_one_is_refused() {
    let (added, _) = areas_after(overlapping);
    assert!(!added);
}

#[test]
fn an_area_that_overlaps_an_earlier_one_is_not_kept() {
    let (_, kept) = areas_after(overlapping);
    assert_eq!(kept, [(at(0, 0), at(1, 1))]);
}

#[test]
fn an_area_of_one_cell_is_refused() {
    let (added, _) = areas_after(|sheet| sheet.add_merged_area(at(5, 5), at(5, 5)));
    assert!(!added);
}

#[test]
fn an_area_of_one_cell_is_not_kept() {
    let (_, kept) = areas_after(|sheet| sheet.add_merged_area(at(5, 5), at(5, 5)));
    assert_eq!(kept, []);
}

/// The area of the column 3 that spans several bands of the index, and an area across it far below its first row.
fn spanning(sheet: &mut sheetrs_core::SheetBuilder<'_>) {
    assert!(sheet.add_merged_area(at(10, 3), at(500, 3)));
}

#[test]
fn an_area_that_crosses_several_bands_of_the_index_meets_one_far_below_its_first_row() {
    let (added, _) = areas_after(|sheet| {
        spanning(sheet);
        sheet.add_merged_area(at(400, 0), at(400, 4))
    });
    assert!(!added);
}

#[test]
fn an_area_beside_one_that_spans_several_bands_of_the_index_is_added() {
    let (added, _) = areas_after(|sheet| {
        spanning(sheet);
        sheet.add_merged_area(at(400, 4), at(400, 5))
    });
    assert!(added);
}

#[test]
fn a_refused_area_is_not_kept_among_those_of_several_bands_of_the_index() {
    let (_, kept) = areas_after(|sheet| {
        spanning(sheet);
        assert!(!sheet.add_merged_area(at(400, 0), at(400, 4)));
        sheet.add_merged_area(at(400, 4), at(400, 5))
    });
    assert_eq!(kept, [(at(10, 3), at(500, 3)), (at(400, 4), at(400, 5))]);
}

fn many_distant(sheet: &mut sheetrs_core::SheetBuilder<'_>) {
    for row in 0..100_000 {
        assert!(sheet.add_merged_area(at(row, 0), at(row, 1)));
    }
}

fn over_many_distant(sheet: &mut sheetrs_core::SheetBuilder<'_>) -> bool {
    many_distant(sheet);
    sheet.add_merged_area(at(10, 1), at(99_990, 3))
}

fn beside_many_distant(sheet: &mut sheetrs_core::SheetBuilder<'_>) -> bool {
    many_distant(sheet);
    sheet.add_merged_area(at(10, 2), at(99_990, 3))
}

#[test]
fn an_area_over_many_distant_ones_is_refused() {
    let (added, _) = areas_after(over_many_distant);
    assert!(!added);
}

#[test]
fn an_area_over_many_distant_ones_is_not_kept() {
    let (_, kept) = areas_after(over_many_distant);
    assert_eq!(kept.len(), 100_000);
}

#[test]
fn an_area_beside_many_distant_ones_is_added() {
    let (added, _) = areas_after(beside_many_distant);
    assert!(added);
}

#[test]
fn an_area_beside_many_distant_ones_stays() {
    let (_, kept) = areas_after(beside_many_distant);
    assert_eq!(kept.len(), 100_001);
}
