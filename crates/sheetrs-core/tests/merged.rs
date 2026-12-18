//! The merged areas that a sheet keeps.

use sheetrs_core::{CellPos, Workbook};

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

fn areas(sheet: impl FnOnce(&mut sheetrs_core::SheetBuilder<'_>)) -> Vec<(CellPos, CellPos)> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    sheet(&mut builder);
    builder.finish();
    let view = workbook.sheets().next().expect("a sheet");
    view.merged_areas().to_vec()
}

#[test]
fn an_area_that_overlaps_an_earlier_one_is_refused() {
    let kept = areas(|sheet| {
        assert!(sheet.add_merged_area(at(0, 0), at(1, 1)));
        assert!(!sheet.add_merged_area(at(1, 1), at(2, 2)));
    });
    assert_eq!(kept, [(at(0, 0), at(1, 1))]);
}

#[test]
fn an_area_of_one_cell_is_refused() {
    let kept = areas(|sheet| assert!(!sheet.add_merged_area(at(5, 5), at(5, 5))));
    assert_eq!(kept, []);
}

#[test]
fn an_area_that_crosses_several_bands_of_the_index_meets_one_far_below_its_first_row() {
    let kept = areas(|sheet| {
        assert!(sheet.add_merged_area(at(10, 3), at(500, 3)));
        assert!(!sheet.add_merged_area(at(400, 0), at(400, 4)));
        assert!(sheet.add_merged_area(at(400, 4), at(400, 5)));
    });
    assert_eq!(kept, [(at(10, 3), at(500, 3)), (at(400, 4), at(400, 5))]);
}

fn many_distant(sheet: &mut sheetrs_core::SheetBuilder<'_>) {
    for row in 0..100_000 {
        assert!(sheet.add_merged_area(at(row, 0), at(row, 1)));
    }
}

#[test]
fn an_area_over_many_distant_ones_is_refused() {
    let kept = areas(|sheet| {
        many_distant(sheet);
        assert!(!sheet.add_merged_area(at(10, 1), at(99_990, 3)));
    });
    assert_eq!(kept.len(), 100_000);
}

#[test]
fn an_area_beside_many_distant_ones_stays() {
    let kept = areas(|sheet| {
        many_distant(sheet);
        assert!(sheet.add_merged_area(at(10, 2), at(99_990, 3)));
    });
    assert_eq!(kept.len(), 100_001);
}
