//! What the model holds of the layout of a sheet is what the reader gets from the package the
//! writer makes of it.

use std::error::Error as StdError;
use std::io::Cursor;

use sheetrs_core::{Cell, CellPos, LineAttrs, LineVisibility, Size, Value, Workbook};

type TestResult = Result<(), Box<dyn StdError>>;

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

fn number(value: f64) -> Cell {
    Cell {
        value: Value::Number(value),
        formula: None,
        stale: false,
    }
}

fn written_and_read(workbook: &Workbook) -> Result<Workbook, Box<dyn StdError>> {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(workbook, &mut bytes)?;
    Ok(sheetrs_ods::read(Cursor::new(bytes.into_inner()))?)
}

fn line(visibility: LineVisibility, size: Option<Size>, custom: bool) -> LineAttrs {
    LineAttrs {
        visibility,
        size,
        custom,
        ..LineAttrs::default()
    }
}

#[test]
fn sizes_and_hidden_columns_come_back() -> TestResult {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(0, 0), &number(1.0))?;
    sheet.set_column_attrs(
        1,
        1,
        &line(LineVisibility::Shown, Some(Size::Points(72.0)), true),
    );
    sheet.set_column_attrs(3, 4, &line(LineVisibility::Hidden, None, false));
    sheet.finish();
    let again = written_and_read(&workbook)?;
    let sheet = again.sheet("S1").ok_or("sheet")?;
    let columns: Vec<_> = sheet
        .column_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.visibility, attrs.size, attrs.custom))
        .collect();
    assert_eq!(
        columns,
        [
            (1, 1, LineVisibility::Shown, Some(Size::Points(72.0)), true),
            (3, 4, LineVisibility::Hidden, None, false),
        ]
    );
    Ok(())
}

#[test]
fn sizes_and_hidden_rows_come_back() -> TestResult {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(0, 0), &number(1.0))?;
    sheet.set_row_attrs(
        2,
        &line(LineVisibility::Shown, Some(Size::Points(36.0)), true),
    );
    sheet.set_row_attrs(5, &line(LineVisibility::Hidden, None, false));
    sheet.set_row_attrs(6, &line(LineVisibility::Filtered, None, false));
    sheet.finish();
    let again = written_and_read(&workbook)?;
    let sheet = again.sheet("S1").ok_or("sheet")?;
    let rows: Vec<_> = sheet
        .row_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.visibility, attrs.size, attrs.custom))
        .collect();
    assert_eq!(
        rows,
        [
            (2, 2, LineVisibility::Shown, Some(Size::Points(36.0)), true),
            (5, 5, LineVisibility::Hidden, None, false),
            (6, 6, LineVisibility::Filtered, None, false),
        ]
    );
    Ok(())
}

#[test]
fn the_number_format_of_a_cell_comes_back() -> TestResult {
    let mut workbook = Workbook::new();
    let percent = workbook.style_for_format("0.00%");
    let date = workbook.style_for_format("YYYY-MM-DD");
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(0, 0), &number(0.25))?;
    sheet.set(at(1, 0), &number(44_000.0))?;
    sheet.set(at(2, 0), &number(3.0))?;
    sheet.set_cell_style(at(0, 0), percent);
    sheet.set_cell_style(at(1, 0), date);
    sheet.finish();
    let again = written_and_read(&workbook)?;
    let formats: Vec<_> = (0..3)
        .map(|row| again.number_format_of(0, at(row, 0)).to_owned())
        .collect();
    assert_eq!(formats, ["0.00%", "YYYY-MM-DD", "General"]);
    Ok(())
}

#[test]
fn the_colors_of_a_number_format_come_back_with_the_marks_of_the_oracle() -> TestResult {
    // The marks that the oracle gives the colors of each code after it saves and loads it.
    let cases = [
        ("[COLOR3]0", "[COLOR3]0"),
        ("[COLOR56]0", "[COLOR56]0"),
        ("[GREEN]0", "[GREEN]0"),
        ("[GREY]0", "[GREY]0"),
        ("[COLOR1]0", "[BLACK]0"),
        ("[COLOR6]0", "[GREY]0"),
        ("[COLOR17]0", "[RED]0"),
    ];
    let mut workbook = Workbook::new();
    let styles = cases.map(|(code, _)| workbook.style_for_format(code));
    let mut sheet = workbook.sheet_builder("S1");
    for (row, style) in (0..).zip(styles) {
        sheet.set(at(row, 0), &number(1.0))?;
        sheet.set_cell_style(at(row, 0), style);
    }
    sheet.finish();
    let again = written_and_read(&workbook)?;
    for (row, (code, read)) in (0..).zip(cases) {
        assert_eq!(again.number_format_of(0, at(row, 0)), read, "{code}");
    }
    Ok(())
}

#[test]
fn merged_areas_come_back_with_what_their_cells_hold() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_core::Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    let pos = |row, col| sheetrs_core::CellPos { row, col };
    let areas = [(pos(0, 0), pos(1, 2)), (pos(4, 1), pos(6, 1))];
    for (first, last) in areas {
        sheet.add_merged_area(first, last);
    }
    let number = |value| sheetrs_core::Cell {
        value: sheetrs_core::Value::Number(value),
        formula: None,
        stale: false,
    };
    // The first cell, one under the merge and one after it.
    for (at, value) in [(pos(0, 0), 1.0), (pos(1, 1), 2.0), (pos(1, 3), 3.0)] {
        sheet.set(at, &number(value))?;
    }
    sheet.finish();
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let read = sheetrs_ods::read(std::io::Cursor::new(bytes.into_inner()))?;
    let sheet = read.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.merged_areas(), areas);
    for (at, value) in [(pos(0, 0), 1.0), (pos(1, 1), 2.0), (pos(1, 3), 3.0)] {
        let held = sheet.get(at).map(|cell| cell.to_cell().value);
        assert_eq!(held, Some(sheetrs_core::Value::Number(value)), "{at:?}");
    }
    Ok(())
}

#[test]
fn a_merged_area_too_large_to_write_cell_by_cell_comes_back() -> TestResult {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    let area = (at(0, 0), at(69_999, 0));
    sheet.add_merged_area(area.0, area.1);
    sheet.set(at(1, 0), &number(2.0))?;
    sheet.finish();
    let read = written_and_read(&workbook)?;
    let sheet = read.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.merged_areas(), [area]);
    let held = sheet.get(at(1, 0)).map(|cell| cell.to_cell().value);
    assert_eq!(held, Some(Value::Number(2.0)));
    Ok(())
}

#[test]
fn a_table_comes_back_with_the_columns_that_its_first_row_names() -> TestResult {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S 1");
    for (row, col, text) in [(0, 0, "Name"), (0, 1, "Val")] {
        sheet.set(
            at(row, col),
            &Cell {
                value: Value::Text(text.into()),
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.set(at(1, 1), &number(2.0))?;
    sheet.finish();
    for (header, totals) in [(true, false), (false, false), (true, true)] {
        let table = sheetrs_core::Table {
            name: "Sales".to_owned(),
            area: (at(0, 0), at(1, 1)),
            header,
            totals,
            columns: vec!["Name".to_owned(), "Val".to_owned()],
        };
        let mut workbook = workbook.clone();
        workbook.add_table(0, table.clone());
        let read = written_and_read(&workbook)?;
        let sheet = read.sheet("S 1").ok_or("no sheet")?;
        assert_eq!(sheet.named_tables(), [table]);
    }
    Ok(())
}

#[test]
fn the_protection_and_colors_of_cells_and_the_protection_of_a_sheet_come_back()
-> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_core::Workbook::new();
    let pos = |row| sheetrs_core::CellPos { row, col: 0 };
    let mut styles = Vec::new();
    for (locked, formula_hidden, font_color, background) in [
        (false, false, None, Some(0x00FF_FF00)),
        (true, true, Some(0x00FF_0000), None),
        (false, true, Some(0x0000_00FF), Some(0x0000_FF00)),
    ] {
        let mut style = sheetrs_core::CellStyle::with_format("0.00");
        style.protection = sheetrs_core::CellProtection {
            locked,
            formula_hidden,
        };
        style.font_color = font_color.map(sheetrs_core::Rgb);
        style.background = background.map(sheetrs_core::Rgb);
        styles.push(style);
    }
    let numbers: Vec<u32> = styles
        .iter()
        .map(|style| workbook.add_cell_style(style.clone()))
        .collect();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set_protected(true);
    for (row, style) in (0..).zip(&numbers) {
        let value = sheetrs_core::Value::Number(1.0);
        let cell = sheetrs_core::Cell {
            value,
            formula: None,
            stale: false,
        };
        sheet.set(pos(row), &cell)?;
        sheet.set_cell_style(pos(row), *style);
    }
    sheet.finish();
    let read = written_and_read(&workbook)?;
    let found: Vec<_> = (0..3)
        .map(|row| read.cell_style_of(0, pos(row)).clone())
        .collect();
    assert_eq!(found, styles);
    assert!(read.sheet("S1").ok_or("no sheet")?.is_protected());
    Ok(())
}
