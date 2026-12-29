//! What the model of a workbook that was built in memory holds is what the reader gets from the
//! package that the writer makes of it: the values, the formulas and the arrays, the number
//! formats, the sizes and the hidden state of the rows and columns, the names, the visibility of the
//! sheets and the date system.

use std::error::Error as StdError;
use std::io::{Cursor, Read};

mod common;
use common::single_sheet_package_with;

use sheetrs_core::{
    Cell, CellPos, DateSystem, ErrorKind, Formula, FormulaRef, LineAttrs, LineVisibility,
    NamedExpression, SharedMember, Size, Value, ValueRef, Visibility, Workbook,
};

type TestResult = Result<(), Box<dyn StdError>>;

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

fn constant(value: Value) -> Cell {
    Cell {
        value,
        formula: None,
        stale: false,
    }
}

fn written_and_read(workbook: &Workbook) -> Result<Workbook, Box<dyn StdError>> {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut bytes)?;
    Ok(sheetrs_xlsx::read(Cursor::new(bytes.into_inner()))?)
}

fn value_at(workbook: &Workbook, sheet: &str, row: u32, col: u32) -> Option<Value> {
    workbook
        .sheet(sheet)
        .and_then(|sheet| sheet.get(at(row, col)))
        .map(|view| view.to_cell().value)
}

#[test]
fn values_come_back() -> TestResult {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    let values = [
        Value::Number(1.5),
        Value::Number(-0.1),
        Value::Text("text & <more>".into()),
        Value::Text("  padded\nlines\ttabs ".into()),
        Value::Bool(true),
        Value::Bool(false),
        Value::Error(ErrorKind::DivZero),
        Value::Error(ErrorKind::Na),
    ];
    for (row, value) in (0..).zip(&values) {
        sheet.set(at(row, 0), &constant(value.clone()))?;
    }
    sheet.finish();
    let again = written_and_read(&workbook)?;
    for (row, value) in (0..).zip(&values) {
        // An error is a formula that is that error, which the reader gives its text.
        let found = value_at(&again, "S1", row, 0);
        match value {
            Value::Error(kind) => assert!(
                matches!(&found, Some(Value::Error(found)) if found == kind)
                    || matches!(&found, Some(Value::Text(text)) if &**text == kind.as_text()),
                "row {row}: {found:?}"
            ),
            _ => assert_eq!(found.as_ref(), Some(value), "row {row}"),
        }
    }
    Ok(())
}

fn formulas_and_arrays_written_and_read() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(0, 0), &constant(Value::Number(4.0)))?;
    sheet.set(
        at(1, 0),
        &Cell {
            value: Value::Number(8.0),
            formula: Some(Formula::Text("A1*2".to_owned())),
            stale: false,
        },
    )?;
    sheet.fill_array(at(0, 2), at(1, 3), "1+1")?;
    sheet.finish();
    written_and_read(&workbook)
}

fn formula_at(book: &Workbook, pos: CellPos) -> Option<Formula> {
    book.sheet("S1")
        .and_then(|sheet| sheet.get(pos))
        .and_then(|view| view.to_cell().formula)
}

#[test]
fn a_formula_comes_back_with_its_text() -> TestResult {
    let again = formulas_and_arrays_written_and_read()?;
    assert_eq!(
        formula_at(&again, at(1, 0)),
        Some(Formula::Text("A1*2".to_owned()))
    );
    Ok(())
}

#[test]
fn a_formula_comes_back_with_its_result() -> TestResult {
    let again = formulas_and_arrays_written_and_read()?;
    assert_eq!(value_at(&again, "S1", 1, 0), Some(Value::Number(8.0)));
    Ok(())
}

#[test]
fn an_array_comes_back_with_its_area() -> TestResult {
    let again = formulas_and_arrays_written_and_read()?;
    let sheet = again.sheet("S1").ok_or("sheet")?;
    assert_eq!(sheet.array_areas(), [(at(0, 2), at(1, 3))]);
    Ok(())
}

#[test]
fn an_array_comes_back_with_its_formula() -> TestResult {
    let again = formulas_and_arrays_written_and_read()?;
    assert_eq!(
        formula_at(&again, at(0, 2)),
        Some(Formula::Text("1+1".to_owned()))
    );
    Ok(())
}

#[test]
fn a_shared_formula_is_written_as_the_text_of_each_cell() -> TestResult {
    let package = single_sheet_package_with(
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">B1+$C$1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>3</v></c></row>"#,
        None,
        "",
    )?;
    let again = written_and_read(&sheetrs_xlsx::read(package)?)?;
    assert_eq!(
        formula_at(&again, at(1, 0)),
        Some(Formula::Text("B2+$C$1".to_owned()))
    );
    Ok(())
}

#[test]
fn a_shared_formula_that_cannot_be_read_is_written_for_each_cell() -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    let anchor = at(0, 3);
    let number = ValueRef::Number(0.0);
    for (pos, formula, anchor_covers_itself) in [
        (anchor, FormulaRef::Text("SUM(A1+$B$1+"), Some(true)),
        (at(2, 4), FormulaRef::Shared { index: 0 }, None),
    ] {
        let member = SharedMember {
            group: 0,
            anchor_covers_itself,
        };
        builder.load_view(pos, &number, Some(formula), false, Some(member))?;
    }
    builder.set_shared_anchor(0, anchor);
    builder.finish_loaded();
    let again = written_and_read(&workbook)?;
    assert_eq!(
        formula_at(&again, at(2, 4)),
        Some(Formula::Text("SUM(B3+$B$1+)".to_owned()))
    );
    Ok(())
}

#[test]
fn number_formats_come_back() -> TestResult {
    let mut workbook = Workbook::new();
    let percent = workbook.style_for_format("0.00%");
    let date = workbook.style_for_format("YYYY-MM-DD");
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(0, 0), &constant(Value::Number(0.25)))?;
    sheet.set(at(1, 0), &constant(Value::Number(44_000.0)))?;
    sheet.set(at(2, 0), &constant(Value::Number(3.0)))?;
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

/// A workbook with columns and rows that are sized, hidden or both, written and read again.
fn lines_written_and_read() -> Result<Workbook, Box<dyn StdError>> {
    let line = |visibility, size, custom| LineAttrs {
        visibility,
        size,
        custom,
        ..LineAttrs::default()
    };
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(0, 0), &constant(Value::Number(1.0)))?;
    sheet.set_column_attrs(
        1,
        1,
        &line(LineVisibility::Shown, Some(Size::Points(72.0)), true),
    );
    sheet.set_column_attrs(3, 4, &line(LineVisibility::Hidden, None, false));
    sheet.set_row_attrs(
        2,
        &line(LineVisibility::Shown, Some(Size::Points(36.0)), true),
    );
    sheet.set_row_attrs(5, &line(LineVisibility::Hidden, None, false));
    sheet.finish();
    written_and_read(&workbook)
}

#[test]
fn hidden_and_custom_columns_come_back() -> TestResult {
    let again = lines_written_and_read()?;
    let sheet = again.sheet("S1").ok_or("sheet")?;
    let columns: Vec<_> = sheet
        .column_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.visibility, attrs.custom))
        .collect();
    assert_eq!(
        columns,
        [
            (1, 1, LineVisibility::Shown, true),
            (3, 4, LineVisibility::Hidden, false),
        ]
    );
    Ok(())
}

#[test]
fn the_width_of_a_column_comes_back_in_points() -> TestResult {
    let again = lines_written_and_read()?;
    let sheet = again.sheet("S1").ok_or("sheet")?;
    let width = sheet.column_width_at(1).in_points();
    assert!((width - 72.0).abs() < 0.5, "{width}");
    Ok(())
}

#[test]
fn sizes_and_hidden_rows_come_back() -> TestResult {
    let again = lines_written_and_read()?;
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
        ]
    );
    Ok(())
}

/// A workbook of three sheets, the second hidden and the third very hidden, with names of the
/// workbook and of a sheet, written and read again.
fn names_and_sheets_written_and_read() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    for (name, visibility) in [
        ("S1", Visibility::Visible),
        ("S2", Visibility::Hidden),
        ("S3", Visibility::VeryHidden),
    ] {
        let mut sheet = workbook.sheet_builder(name);
        sheet.set_visibility(visibility);
        sheet.set(at(0, 0), &constant(Value::Number(1.0)))?;
        sheet.finish();
    }
    for (name, scope, expression) in [
        ("Global", None, "S1!$A$1"),
        ("Local", Some(1), "S2!$A$1:$B$2"),
        ("Twice", None, "SUM(S1!$A$1)*2"),
    ] {
        workbook.define_name_replacing(NamedExpression {
            name: name.to_owned(),
            scope,
            expression: expression.to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
    }
    written_and_read(&workbook)
}

#[test]
fn sheet_visibility_comes_back() -> TestResult {
    let again = names_and_sheets_written_and_read()?;
    let states: Vec<_> = again.sheets().map(|sheet| sheet.visibility()).collect();
    // The office writes a sheet that is very hidden as hidden.
    assert_eq!(
        states,
        [Visibility::Visible, Visibility::Hidden, Visibility::Hidden]
    );
    Ok(())
}

#[test]
fn names_come_back() -> TestResult {
    let again = names_and_sheets_written_and_read()?;
    let mut names: Vec<_> = again
        .names()
        .iter()
        .map(|name| (name.name.clone(), name.scope, name.expression.clone()))
        .collect();
    names.sort();
    // The writer prints a name as the office does, with the name of the sheet between quotes.
    assert_eq!(
        names,
        [
            ("Global".to_owned(), None, "'S1'!$A$1".to_owned()),
            ("Local".to_owned(), Some(1), "'S2'!$A$1:$B$2".to_owned()),
            ("Twice".to_owned(), None, "SUM('S1'!$A$1)*2".to_owned()),
        ]
    );
    Ok(())
}

#[test]
fn the_date_system_comes_back() -> TestResult {
    for system in [DateSystem::Date1900, DateSystem::Date1904] {
        let mut workbook = Workbook::new();
        workbook.set_date_system(system);
        workbook.sheet_builder("S1").finish();
        assert_eq!(written_and_read(&workbook)?.date_system(), system);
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
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    let read = sheetrs_xlsx::read(std::io::Cursor::new(bytes.into_inner()))?;
    let sheet = read.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.merged_areas(), areas);
    for (at, value) in [(pos(0, 0), 1.0), (pos(1, 1), 2.0), (pos(1, 3), 3.0)] {
        let held = sheet.get(at).map(|cell| cell.to_cell().value);
        assert_eq!(held, Some(sheetrs_core::Value::Number(value)), "{at:?}");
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
        (false, false, None, None),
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
    let found: Vec<_> = (0..4)
        .map(|row| read.cell_style_of(0, pos(row)).clone())
        .collect();
    assert_eq!(found, styles);
    assert!(read.sheet("S1").ok_or("no sheet")?.is_protected());
    Ok(())
}

#[test]
fn a_table_of_the_model_comes_back_in_its_part() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_core::Workbook::new();
    workbook.sheet_builder("S1").finish();
    let pos = |row, col| sheetrs_core::CellPos { row, col };
    let table = |name: &str, area, header, totals| sheetrs_core::Table {
        name: name.to_owned(),
        area,
        header,
        totals,
        columns: vec!["A & <b>".to_owned(), "Val".to_owned()],
    };
    let tables = [
        table("Sales", (pos(0, 0), pos(3, 1)), true, true),
        table("Plain", (pos(5, 0), pos(6, 1)), false, false),
    ];
    for table in &tables {
        workbook.add_table(0, table.clone());
    }
    let read = written_and_read(&workbook)?;
    assert_eq!(read.sheet("S1").ok_or("no sheet")?.named_tables(), tables);

    // A column without a name takes none that another has.
    let mut unnamed = table("Gaps", (pos(8, 0), pos(9, 2)), true, false);
    unnamed.columns = vec![String::new(), "Column1".to_owned(), "column1".to_owned()];
    workbook.add_table(0, unnamed);
    let read = written_and_read(&workbook)?;
    let columns = &read.sheet("S1").ok_or("no sheet")?.named_tables()[2].columns;
    assert_eq!(columns, &["Column2", "Column1", "Column3"]);

    // A table without a row of data has no part.
    workbook.add_table(0, table("Bare", (pos(11, 0), pos(11, 1)), true, false));
    workbook.add_table(0, table("Ends", (pos(13, 0), pos(14, 1)), true, true));
    let read = written_and_read(&workbook)?;
    assert_eq!(read.sheet("S1").ok_or("no sheet")?.named_tables().len(), 3);
    Ok(())
}

#[test]
fn a_name_written_from_another_cell_is_saved_from_a1_as_the_oracle_saves_it() -> TestResult {
    // The expressions that the oracle saves for names written from C3, but for the error of a
    // reference that leaves the sheet, which it writes after the name of the sheet.
    let cases = [
        ("after", "Sheet1!E5", "Sheet1!C3"),
        ("before", "Sheet1!A1", "#REF!"),
        ("call", "SUM(Sheet1!E5)", "SUM(Sheet1!E5)"),
        (
            "mix",
            "Sheet1!E5*SUM(Sheet1!E5)",
            "Sheet1!C3*SUM(Sheet1!E5)",
        ),
    ];
    let mut workbook = Workbook::new();
    workbook.sheet_builder("Sheet1").finish();
    for (name, expression, _) in cases {
        workbook.define_name(NamedExpression {
            name: name.to_owned(),
            scope: None,
            expression: expression.to_owned(),
            hidden: false,
            base: at(2, 2),
            base_sheet: 0,
        });
    }
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    let mut package = zip::ZipArchive::new(Cursor::new(bytes.into_inner()))?;
    let mut xml = String::new();
    package
        .by_name("xl/workbook.xml")?
        .read_to_string(&mut xml)?;
    for (name, _, saved) in cases {
        let element = format!(r#"<definedName name="{name}">{saved}</definedName>"#);
        assert!(xml.contains(&element), "{name}: {xml}");
    }
    Ok(())
}

#[test]
fn the_default_style_is_written_for_the_cells_without_a_style() -> TestResult {
    let mut default = sheetrs_core::CellStyle::with_format("0.00");
    default.protection.locked = false;
    default.background = Some(sheetrs_core::Rgb(0x00FF_0000));
    default.font_color = Some(sheetrs_core::Rgb(0x0000_00FF));
    let mut workbook = Workbook::new();
    workbook.set_default_cell_style(default.clone());
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(0, 0), &constant(Value::Number(5.0)))?;
    sheet.finish();
    let again = written_and_read(&workbook)?;
    assert_eq!(again.default_cell_style(), &default);
    assert_eq!(again.cell_style_of(0, at(0, 0)), &default);
    Ok(())
}

#[test]
fn a_style_given_to_a_cell_replaces_the_one_it_has() {
    let mut workbook = Workbook::new();
    let first = workbook.style_for_format("0.00");
    let second = workbook.style_for_format("0%");
    workbook.sheet_builder("S1").finish();
    workbook.set_cell_style(0, at(0, 0), first);
    workbook.set_cell_style(0, at(0, 0), second);
    assert_eq!(workbook.number_format_of(0, at(0, 0)), "0%");
}

#[test]
fn a_name_without_a_sheet_is_written_with_the_sheets_the_office_writes() -> TestResult {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    workbook.sheet_builder("Hoja 2").finish();
    for (name, scope, expression) in [
        ("place", None, "$A$1"),
        ("sum", None, "SUM(A1:B2)"),
        ("local", Some(1), "$C$3*2"),
        ("own", None, "$A$1"),
        ("Own", Some(0), "S1!$C$3"),
        ("tail", None, "A1+S1!$B$2"),
        ("lost", None, "S1!#REF!"),
        ("later", None, "1+A1"),
    ] {
        workbook.define_name_replacing(NamedExpression {
            name: name.to_owned(),
            scope,
            expression: expression.to_owned(),
            hidden: false,
            base: CellPos { row: 0, col: 0 },
            base_sheet: 0,
        });
    }
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    let again = sheetrs_xlsx::read(std::io::Cursor::new(bytes.into_inner()))?;
    let mut written: Vec<_> = again
        .names()
        .iter()
        .map(|name| (name.name.as_str(), name.scope, name.expression.as_str()))
        .collect();
    written.sort_unstable();
    assert_eq!(
        written,
        [
            ("Own", Some(0), "'S1'!$C$3"),
            ("later", None, "1+'S1'!A1"),
            ("local", Some(1), "'Hoja 2'!$C$3*2"),
            ("lost", Some(0), "#ref!"),
            ("lost", Some(1), "#ref!"),
            ("own", Some(1), "'Hoja 2'!$A$1"),
            ("place", Some(0), "'S1'!$A$1"),
            ("place", Some(1), "'Hoja 2'!$A$1"),
            ("sum", None, "SUM('S1'!A1:B2)"),
            ("tail", Some(0), "'S1'!A1+'S1'!$B$2"),
            ("tail", Some(1), "'Hoja 2'!A1+'S1'!$B$2"),
        ]
    );
    Ok(())
}

#[test]
fn only_a_leading_reference_without_cells_of_its_own_sheet_makes_a_name_one_of_each_sheet() {
    let context = sheetrs_formula::Context {
        names: &[],
        sheets: Some(&["S1"]),
    };
    let per_sheet = |text| sheetrs_formula::starts_with_reference_without_sheet(text, context);
    assert!(
        ["A1+1", "A1%", "A1,S1!B1", "S1!#REF!"]
            .into_iter()
            .all(per_sheet)
    );
    assert!(
        !["S1!A1", "1+A1", "-A1", "(A1)", "#REF!", "NoSuch!#REF!"]
            .into_iter()
            .any(per_sheet)
    );
}
